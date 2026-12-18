// One typed error for everything that can go wrong when talking to Work IQ,
// plus a plain-language explanation the UI can show.

/**
 * @typedef {'network'|'http'|'auth'|'forbidden'|'session'|'rpc'|'tool'|'protocol'} WorkIqErrorKind
 */

export class WorkIqError extends Error {
  /**
   * @param {string} message
   * @param {object} [info]
   * @param {WorkIqErrorKind} [info.kind]
   * @param {number} [info.status]        HTTP status, when there was one.
   * @param {string} [info.code]          Error code from Work IQ or Graph.
   * @param {boolean} [info.retryable]
   * @param {string} [info.upstream]      Work IQ upstream code, for example "9001" or "8501".
   * @param {string} [info.category]
   * @param {string} [info.correlationId]
   * @param {string} [info.requestId]
   * @param {string} [info.sessionId]     For a lost MCP session: the id that expired.
   * @param {number} [info.retryAfterSec]
   * @param {unknown} [info.details]      The raw error payload, for the Developer view.
   */
  constructor(message, info = {}) {
    super(message);
    this.name = 'WorkIqError';
    this.kind = info.kind ?? 'http';
    this.status = info.status;
    this.code = info.code;
    this.retryable = info.retryable ?? false;
    this.upstream = info.upstream;
    this.category = info.category;
    this.correlationId = info.correlationId;
    this.requestId = info.requestId;
    this.sessionId = info.sessionId;
    this.retryAfterSec = info.retryAfterSec;
    this.details = info.details;
  }

  /** Tenant policy blocked the request (a governance decision, not a transient failure). */
  get isPolicyDenied() {
    const text = `${this.code ?? ''} ${this.category ?? ''} ${this.message}`.toLowerCase();
    return /policy/.test(text) && /(den|block|not allowed|disallow|forbid)/.test(text);
  }

  /** Build an error from a non-2xx HTTP response (Graph-style `{ error: { code, message, innerError } }`). */
  static async fromResponse(res) {
    const text = await res.text().catch(() => '');
    let body;
    try { body = JSON.parse(text); } catch { body = text || undefined; }
    const error = body?.error ?? {};
    const kind = res.status === 401 ? 'auth' : res.status === 403 ? 'forbidden' : 'http';
    return new WorkIqError(error.message ?? `Work IQ returned HTTP ${res.status}.`, {
      kind,
      status: res.status,
      code: error.code,
      retryable: res.status === 429 || res.status >= 500,
      requestId: error.innerError?.['request-id'] ?? res.headers.get('request-id') ?? undefined,
      correlationId: error.innerError?.['client-request-id'] ?? res.headers.get('client-request-id') ?? undefined,
      retryAfterSec: Number(res.headers.get('retry-after')) || undefined,
      details: body,
    });
  }

  /** Build an error from a JSON-RPC error object. */
  static fromRpcError(error) {
    return new WorkIqError(error?.message ?? 'The MCP server returned an error.', {
      kind: 'rpc',
      code: String(error?.code ?? ''),
      details: error,
    });
  }

  /**
   * Build an error from a tool result with `isError: true`.
   * Work IQ puts `{ code, message, retryable, upstream, category, correlationId, requestId }` in the result — usually under
   * `error`, together with the tool's own `statusCode`. A path the service doesn't route answers with a plain string instead:
   * `{ statusCode: 404, data: null, error: "The requested resource is not available." }`.
   */
  static fromToolResult(result) {
    let payload = result?.structuredContent;
    if (!payload) {
      const text = result?.content?.find((part) => part.type === 'text')?.text;
      try { payload = JSON.parse(text); } catch { payload = { message: text }; }
    }
    const raw = payload?.error ?? payload ?? {};
    const e = typeof raw === 'string' ? { message: raw } : raw;
    return new WorkIqError(e.message ?? 'The Work IQ tool call failed.', {
      kind: 'tool',
      status: Number.isInteger(payload?.statusCode) ? payload.statusCode : undefined,
      code: e.code,
      retryable: Boolean(e.retryable),
      upstream: e.upstream === undefined || e.upstream === null ? undefined : String(e.upstream),
      category: e.category,
      correlationId: e.correlationId,
      requestId: e.requestId ?? payload?.requestId,
      details: payload,
    });
  }
}

/**
 * Who has to act next: the user, an admin, or nobody (one click recovers).
 * @typedef {'you'|'admin'|'auto'} NextActor
 */

/**
 * Turn any error into a message a person can act on.
 * @param {unknown} err
 * @returns {{ title: string, message: string, who: NextActor, code?: string, upstream?: string, status?: number, correlationId?: string, requestId?: string, details?: unknown }}
 */
export function explain(err) {
  const e = err instanceof WorkIqError ? err : new WorkIqError(String(err?.message ?? err), { kind: 'protocol' });
  const ids = { code: e.code, upstream: e.upstream, status: e.status, correlationId: e.correlationId, requestId: e.requestId, details: e.details };

  if (e.upstream === '9001') {
    return { ...ids, who: 'you', title: 'The meeting isn’t live, or transcription isn’t running',
      message: 'Start the meeting, join it, then in Teams choose More → Record and transcribe → Start transcription. Retry in a few seconds.' };
  }
  if (e.upstream === '8501') {
    return { ...ids, who: 'you', title: 'We couldn’t find that meeting',
      message: 'Check the meeting ID and passcode (spaces are ignored) and make sure the meeting is live.' };
  }
  if (e.isPolicyDenied) {
    return { ...ids, who: 'admin', title: 'Your tenant’s Work IQ policy blocked this action',
      message: 'This is a governance decision, so the app won’t retry. Ask an admin to allow subscription operations (Microsoft 365 admin center → Agents → Tools → Work IQ MCP → Policy). Changes can take up to 24 hours.' };
  }
  if (e.kind === 'auth') {
    return { ...ids, who: 'you', title: 'Your sign-in expired', message: 'Sign in again to continue.' };
  }
  if (e.kind === 'forbidden') {
    return { ...ids, who: 'admin', title: 'Work IQ isn’t covered for your account yet',
      message: 'Ask an admin to check three things: usage-based billing covers you for Work IQ API, an admin has consented to WorkIQAgent.Ask, and any Copilot license your tenant requires is assigned. Changes can take a while to apply.' };
  }
  if (e.kind === 'session') {
    return { ...ids, who: 'auto', title: 'The Work IQ session expired', message: 'The connection to Work IQ timed out. Nothing was lost — try again and the app opens a fresh session.' };
  }
  if (e.kind === 'network') {
    if (e.code === 'timeout') return { ...ids, who: 'auto', title: 'Work IQ took too long to answer', message: e.message };
    return { ...ids, who: 'auto', title: 'Couldn’t reach Work IQ', message: e.message };
  }
  if (e.status === 429) {
    return { ...ids, who: 'auto', title: 'Work IQ is asking us to slow down',
      message: `Try again${e.retryAfterSec ? ` in about ${e.retryAfterSec} seconds` : ' in a moment'}.` };
  }
  return { ...ids, who: e.retryable ? 'auto' : 'you', title: 'Something went wrong', message: e.message };
}
