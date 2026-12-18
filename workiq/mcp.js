// Step 2 — Connect to the Work IQ MCP server.
//
// A minimal MCP "streamable HTTP" client: JSON-RPC messages are POSTed to /mcp, and the server may
// answer with plain JSON or with a one-shot text/event-stream. Every HTTP exchange is reported to
// `onTrace` (secrets redacted) so the app can show exactly what went over the wire.
//
// Learn: https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/real-time-transcripts#step-1-connect-to-the-work-iq-mcp-server

import { WorkIqError } from './errors.js';
import { parseSse } from './sse.js';
import { maskStreamTokens, maskStreamUrl, redactHeaders, toTraceBody } from './redact.js';

export const WORKIQ_BASE_URL = 'https://workiq.svc.cloud.microsoft';
export const MCP_PROTOCOL_VERSION = '2025-06-18';

const DEFAULT_CLIENT_INFO = { name: 'wiq-live-meeting-transcripts', version: '0.1.0' };

/**
 * One recorded HTTP exchange.
 * @typedef {object} TraceEntry
 * @property {number} id
 * @property {number | string} step            Which documented step this belongs to (2–7), or a label such as "notes".
 * @property {string} label                    Short name, for example "tools/call create_entity".
 * @property {string} startedAt                ISO time.
 * @property {number} [ms]                     Time to response headers.
 * @property {{ method: string, url: string, headers: Record<string,string>, body?: unknown }} request
 * @property {{ status: number, headers: Record<string,string>, body?: unknown }} [response]
 * @property {string} [error]                  Set when the request never got a response.
 */

/**
 * @param {object} options
 * @param {() => Promise<string>} options.getToken      Returns a fresh Work IQ access token (injected so this file knows nothing about MSAL).
 * @param {string} [options.baseUrl]
 * @param {typeof fetch} [options.fetch]                Injectable for tests.
 * @param {(entry: TraceEntry) => void} [options.onTrace]
 * @param {{ name: string, version: string }} [options.clientInfo]
 * @param {number} [options.timeoutMs]                  Longest an ordinary request may take, reply included (the live stream has no limit).
 */
export function createMcpClient({ getToken, baseUrl = WORKIQ_BASE_URL, fetch: fetchImpl = globalThis.fetch, onTrace = () => {}, clientInfo = DEFAULT_CLIENT_INFO, timeoutMs = 120_000 }) {
  let sessionId = null;     // value of the Mcp-Session-Id header, when the server issues one
  let handshake = null;     // promise for initialize + notifications/initialized
  let nextRpcId = 1;
  let nextTraceId = 1;

  // ── HTTP, with tracing ────────────────────────────────────────────────────────────────────────

  async function send(url, init, { step, label, stream = false, id }) {
    const entry = {
      id,
      step,
      label,
      startedAt: new Date().toISOString(),
      request: { method: init.method, url: maskStreamUrl(url), headers: redactHeaders(init.headers), body: toTraceBody(init.body) },
    };
    const started = performance.now();
    const unreachable = (cause) => {
      const timedOut = cause?.name === 'TimeoutError';
      emit({ ...entry, ms: Math.round(performance.now() - started), error: timedOut ? `no answer within ${timeoutMs / 1000} s` : String(cause?.message ?? cause) });
      if (timedOut) {
        return new WorkIqError(`Work IQ did not answer within ${timeoutMs / 1000} seconds. It may still have processed the request, so check the Developer view before sending it again.`, { kind: 'network', code: 'timeout', retryable: true });
      }
      return new WorkIqError(`Could not reach Work IQ (${cause?.cause?.code ?? cause?.message ?? cause}).`, { kind: 'network', retryable: true });
    };

    let res;
    let text;
    try {
      res = await fetchImpl(url, stream ? init : { ...init, signal: AbortSignal.timeout(timeoutMs) });
      // A live stream never ends, so only read the body of ordinary responses.
      if (!(stream && res.ok)) text = await res.clone().text();
    } catch (cause) {
      throw unreachable(cause);
    }
    emit({
      ...entry,
      ms: Math.round(performance.now() - started),
      response: { status: res.status, headers: Object.fromEntries(res.headers), body: text === undefined ? '(streaming — see Raw stream)' : toTraceBody(maskStreamTokens(text)) },
    });
    return res;
  }

  function emit(entry) {
    try { onTrace(entry); } catch { /* a broken listener must never break the call */ }
  }

  async function jsonHeaders() {
    return {
      Authorization: `Bearer ${await getToken()}`,
      'Content-Type': 'application/json',
      Accept: 'application/json, text/event-stream',
      'MCP-Protocol-Version': MCP_PROTOCOL_VERSION,
      ...(sessionId && { 'Mcp-Session-Id': sessionId }),
    };
  }

  // ── JSON-RPC ──────────────────────────────────────────────────────────────────────────────────

  async function post(message, meta) {
    const id = nextTraceId++;        // claimed before anything is awaited (the token may take a moment), so ids follow the order calls were made
    const headers = await jsonHeaders();
    const used = headers['Mcp-Session-Id'] ?? null;     // the session this request really belongs to, even if another call replaces it meanwhile
    const res = await send(`${baseUrl}/mcp`, { method: 'POST', headers, body: JSON.stringify(message) }, { ...meta, id });
    if (!res.ok) {
      // HTTP 404 on a request that carries a session id means the *session* is gone (not a missing entity).
      if (res.status === 404 && used && message.method !== 'initialize') {
        throw new WorkIqError('The MCP session has expired.', { kind: 'session', status: 404, sessionId: used });
      }
      throw await WorkIqError.fromResponse(res);
    }
    return res;
  }

  /** The reply to a POST is either one JSON document or a short text/event-stream; handle both. */
  async function readReply(res, id) {
    try {
      if ((res.headers.get('content-type') ?? '').includes('text/event-stream')) {
        for await (const frame of parseSse(res.body)) {
          if (!frame.data) continue;
          const message = JSON.parse(frame.data);
          if (message.id === id) return message;
        }
        throw new Error('the stream ended before the reply arrived');
      }
      return await res.json();
    } catch (cause) {
      throw new WorkIqError(`Unreadable MCP reply (${cause.message}).`, { kind: 'protocol' });
    }
  }

  async function request(method, params, meta = {}) {
    const message = { jsonrpc: '2.0', id: nextRpcId++, method, ...(params && { params }) };
    const res = await post(message, { step: meta.step ?? 2, label: meta.label ?? method });
    const reply = await readReply(res, message.id);
    if (reply.error) throw WorkIqError.fromRpcError(reply.error);
    return { result: reply.result, res };
  }

  // ── Public API ────────────────────────────────────────────────────────────────────────────────

  /** `initialize`, then `notifications/initialized`. Safe to call repeatedly: the handshake runs once. */
  function initialize() {
    handshake ??= (async () => {
      const { res } = await request('initialize', { protocolVersion: MCP_PROTOCOL_VERSION, capabilities: {}, clientInfo });
      sessionId = res.headers.get('mcp-session-id');
      await post({ jsonrpc: '2.0', method: 'notifications/initialized' }, { step: 2, label: 'notifications/initialized' });
    })().catch((err) => {
      sessionId = null;          // a half-finished handshake leaves no session behind
      handshake = null;
      throw err;
    });
    return handshake;
  }

  /**
   * Forget the session so the next call performs a fresh handshake. Pass the id that expired: if another call has
   * already replaced it with a newer session, that newer session is left alone.
   */
  function reset(expired = sessionId) {
    if (expired !== sessionId) return;
    sessionId = null;
    handshake = null;
  }

  /** Run a request; if the session turns out to have expired, start a new one and — only when `idempotent`, and not cancelled meanwhile — try once more. */
  async function withSession(call, { idempotent, signal }) {
    await initialize();
    try {
      return await call();
    } catch (err) {
      if (err.kind !== 'session') throw err;
      reset(err.sessionId);
      if (!idempotent || signal?.aborted) throw err;      // never re-send a write blindly; reads are safe to repeat once, unless whoever asked has since given up
      await initialize();
      return call();
    }
  }

  /**
   * Call a Work IQ tool and return its unwrapped result.
   * @param {string} name                      Tool name, for example "create_entity".
   * @param {Record<string, unknown>} args
   * @param {object} [options]
   * @param {boolean} [options.idempotent]     Pass true only for calls that are safe to repeat (reads, and deleting something twice): they are retried once after a lost session.
   * @param {AbortSignal} [options.signal]     If it is aborted before the retry would be sent, the call is not retried.
   * @param {number | string} [options.step]
   * @param {string} [options.label]
   */
  async function callTool(name, args, { idempotent = false, signal, step, label } = {}) {
    const { result } = await withSession(() => request('tools/call', { name, arguments: args }, { step, label: label ?? `tools/call ${name}` }), { idempotent, signal });
    return unwrapToolResult(result);
  }

  /** Lists the tools (and their input schemas) the server offers — handy for checking payload shapes. */
  async function listTools() {
    const { result } = await withSession(() => request('tools/list', undefined, { step: 2, label: 'tools/list' }), { idempotent: true });
    return result?.tools ?? [];
  }

  /**
   * Open a Server-Sent Events stream such as the transcript stream URL returned by `create_entity`.
   * The access token is only ever sent to the Work IQ host: a stream URL that points anywhere else is refused.
   *
   * Note: Node's built-in fetch gives up on a response body that stays completely silent for five minutes.
   * Work IQ sends keep-alive heartbeats, so that should not happen; if it does in your tenant the stream is
   * reported as dropped and Reconnect (subscribe again + back-fill) recovers.
   *
   * @param {string} streamUrl   Relative ("/mcp/streams?t=…") or absolute.
   * @param {{ signal?: AbortSignal }} [options]
   * @returns {Promise<Response>}
   */
  async function openStream(streamUrl, { signal } = {}) {
    const url = new URL(streamUrl, baseUrl);
    if (url.origin !== new URL(baseUrl).origin) {
      throw new WorkIqError('The stream URL points at a different host than Work IQ, so the access token was not sent.', { kind: 'protocol' });
    }
    const id = nextTraceId++;        // claimed before the token is awaited, as for every other request
    const headers = {
      Authorization: `Bearer ${await getToken()}`,
      Accept: 'text/event-stream',
      'MCP-Protocol-Version': MCP_PROTOCOL_VERSION,
    };
    const res = await send(url.toString(), { method: 'GET', headers, signal }, { step: 5, label: 'GET /mcp/streams', stream: true, id });
    if (!res.ok) throw await WorkIqError.fromResponse(res);
    return res;
  }

  return {
    initialize, reset, callTool, listTools, openStream,
    get sessionId() { return sessionId; },
    /** The id of the request most recently made, counted from the moment it was asked for (0 before the first). Ids follow the order calls were made, so "made before" and "made after" need no clock. */
    get lastRequestId() { return nextTraceId - 1; },
  };
}

/** @typedef {ReturnType<typeof createMcpClient>} McpClient */

/** Tool results arrive as `structuredContent`, or as JSON text inside `content`. Errors have `isError: true`. */
function unwrapToolResult(result) {
  if (result?.isError) throw WorkIqError.fromToolResult(result);
  if (result?.structuredContent !== undefined) return result.structuredContent;
  const text = result?.content?.find((part) => part.type === 'text')?.text;
  if (text === undefined) return result;
  try {
    return JSON.parse(text);
  } catch {
    return text;
  }
}
