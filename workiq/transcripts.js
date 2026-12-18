// Steps 3–7 — the Work IQ real-time transcript operations.
//
// Each function below is one documented step. Nothing here knows about web servers, MSAL or the UI,
// so you can lift this file into an agent, a bot or a console app.
//
// Learn: https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/real-time-transcripts

import { WorkIqError } from './errors.js';
import { parseSse } from './sse.js';

export const SUBSCRIPTIONS_PATH = '/copilot/communications/realtimeActivityFeed/multiActivitySubscriptions';

/**
 * One line of the transcript, in the same shape whether it arrived live or was back-filled.
 * @typedef {object} Segment
 * @property {string} time          When the audio was captured (ISO 8601).
 * @property {string} speaker       Display name ("Room <id>" for a Teams Rooms device).
 * @property {string} [speakerId]   Teams identifier of the speaker.
 * @property {string} text
 * @property {string} [language]    For example "en-us".
 * @property {'live' | 'backfill'} source
 * @property {string} [receivedAt]  When this app received a live segment (ISO 8601).
 */

/**
 * @typedef {object} Meeting
 * @property {string} id
 * @property {string} subject
 * @property {string} start          ISO 8601 (UTC)
 * @property {string} end            ISO 8601 (UTC)
 * @property {boolean} isOnline
 * @property {string} [joinMeetingId] Numeric meeting ID, when it could be found.
 * @property {string} [passcode]
 * @property {boolean} live          Now is between start and end.
 */

// ── Step 3 · Identify the meeting ───────────────────────────────────────────────────────────────

/**
 * Read the signed-in user's calendar with the `fetch` tool.
 *
 *   tools/call fetch  { entityUrls: ["/me/calendarView?startDateTime=…&endDateTime=…&$select=…&$top=25"] }
 *
 * `calendarView` expands recurring meetings into the day's occurrences. The guide's own example reads `/me/events`,
 * so if the service turns `calendarView` down, the same window is read from `/me/events` instead (a recurring
 * meeting then appears once, as its series).
 *
 * @param {import('./mcp.js').McpClient} mcp
 * @param {{ from: Date, to: Date, top?: number }} range
 * @returns {Promise<Meeting[]>}
 */
export async function findMeetings(mcp, { from, to, top = 25 }) {
  const select = '$select=subject,start,end,isOnlineMeeting,onlineMeeting,body';
  const between = `start/dateTime ge '${from.toISOString()}' and start/dateTime lt '${to.toISOString()}'`;
  const attempts = [
    `/me/calendarView?startDateTime=${from.toISOString()}&endDateTime=${to.toISOString()}&${select}&$orderby=start/dateTime&$top=${top}`,
    `/me/events?${select}&$filter=${encodeURIComponent(between)}&$orderby=start/dateTime&$top=${top}`,
  ];

  let failure;
  for (const url of attempts) {
    try {
      const { results } = await mcp.callTool('fetch', { entityUrls: [url] }, { idempotent: true, step: 3 });
      const first = results?.[0];
      if (!first || first.statusCode >= 400) throw toolStatusError(`fetch ${url.split('?')[0]}`, first);
      return (first.data?.value ?? []).map((event) => toMeeting(event, Date.now()));
    } catch (err) {
      failure = err;
      if (err.kind !== 'tool' || err.isPolicyDenied) throw err;     // sign-in, billing, network and policy problems won't be fixed by another path
    }
  }
  throw failure;
}

function toMeeting(event, now) {
  const start = asUtc(event.start);
  const end = asUtc(event.end);
  const info = parseJoinInfo({ joinUrl: event.onlineMeeting?.joinUrl, body: event.body?.content });
  return {
    id: event.id,
    subject: event.subject ?? '(no subject)',
    start,
    end,
    isOnline: Boolean(event.isOnlineMeeting || event.onlineMeeting?.joinUrl),
    joinMeetingId: info?.joinMeetingId,
    passcode: info?.passcode,
    live: Date.parse(start) <= now && now <= Date.parse(end),
  };
}

/**
 * Find the meeting ID and passcode of a scheduled Teams meeting.
 *   - join URL  https://teams.microsoft.com/meet/264556145032712?p=Em3VJ7sB
 *   - or the "Meeting ID: 264 556 145 032 7" / "Passcode: Em3VJ7sB" lines of the invitation body
 *
 * @param {{ joinUrl?: string, body?: string }} source
 * @returns {{ joinMeetingId: string, passcode?: string } | null}
 */
export function parseJoinInfo({ joinUrl, body } = {}) {
  const fromUrl = parseJoinUrl(joinUrl);
  const fromBody = body ? parseInvitation(body) : null;
  if (!fromUrl) return fromBody;
  // A link without ?p= may still have the passcode in the invitation text — but only if that text is about the same meeting.
  const sameMeeting = fromBody?.joinMeetingId === fromUrl.joinMeetingId;
  return { joinMeetingId: fromUrl.joinMeetingId, passcode: fromUrl.passcode ?? (sameMeeting ? fromBody.passcode : undefined) };
}

function parseInvitation(body) {
  const text = stripHtml(body);
  const id = /Meeting ID:?\s*([\d\s]{9,})/i.exec(text)?.[1];
  if (!id) return null;
  const passcode = /Passcode:?\s*([A-Za-z0-9]+)/i.exec(text)?.[1];
  return { joinMeetingId: id.replace(/\s+/g, ''), passcode };
}

/**
 * For meetings that are not on the calendar ("Meet now"): accept a pasted join link, a pasted invitation,
 * or a bare meeting ID (spaces allowed) plus a separate passcode.
 *
 * @param {string} text
 * @param {string} [passcode]
 * @returns {{ joinMeetingId: string, passcode?: string } | null}
 */
export function parseMeetingInput(text, passcode) {
  const value = String(text ?? '').trim();
  const joinUrl = /https?:\/\/[^\s<>"']+/.exec(value)?.[0];           // a pasted invitation can hold the link and the "Meeting ID / Passcode" lines
  const found = parseJoinInfo({ joinUrl, body: value });
  if (found) return { joinMeetingId: found.joinMeetingId, passcode: found.passcode ?? (passcode || undefined) };
  const digits = value.replace(/\s+/g, '');
  return /^\d{6,}$/.test(digits) ? { joinMeetingId: digits, passcode: passcode || undefined } : null;
}

function parseJoinUrl(joinUrl) {
  const match = /\/meet\/(\d{6,})/.exec(joinUrl ?? '');
  if (!match) return null;
  let passcode;
  try { passcode = new URL(joinUrl).searchParams.get('p') ?? undefined; } catch { /* no passcode in the link */ }
  return { joinMeetingId: match[1], passcode };
}

function stripHtml(html) {
  return String(html)
    .replace(/<(br|\/p|\/div|\/tr|\/li)[^>]*>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;|&#160;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/[ \t]+/g, ' ');
}

/** Graph returns UTC wall-clock times without an offset, such as "2026-09-01T10:00:00.0000000". */
function asUtc({ dateTime }) {
  return new Date(/Z|[+-]\d\d:\d\d$/.test(dateTime) ? dateTime : `${dateTime}Z`).toISOString();
}

// ── Step 4 · Subscribe to the transcript ────────────────────────────────────────────────────────

/**
 * Subscribe to the live transcript of a meeting.
 *
 *   tools/call create_entity
 *     parentUrl: /copilot/communications/realtimeActivityFeed/multiActivitySubscriptions
 *     jsonBody : { "@odata.type": "#microsoft.graph.multiActivitySubscription",
 *                  "userId": "<your object id (oid)>",
 *                  "meetingInfo": { "@odata.type": "#microsoft.graph.joinMeetingIdMeetingInfo",
 *                                   "joinMeetingId": "…", "passcode": "…" },
 *                  "activities": { "transcript": { "@odata.type": "#microsoft.graph.transcriptActivity" } } }
 *   → { statusCode: 201, data: { id, activities: { transcript: { status, transport: { url } } } } }
 *
 * `userId` must be the `oid` claim of the token. The stream URL is single-use and expires about five minutes
 * after it is issued, so open it right away (step 5).
 *
 * @param {import('./mcp.js').McpClient} mcp
 * @param {{ userId: string, joinMeetingId: string, passcode?: string }} meeting
 * @returns {Promise<{ id: string, streamUrl: string, status?: string }>}
 */
export async function subscribe(mcp, { userId, joinMeetingId, passcode }) {
  const result = await mcp.callTool('create_entity', {
    parentUrl: SUBSCRIPTIONS_PATH,
    jsonBody: {
      '@odata.type': '#microsoft.graph.multiActivitySubscription',
      userId,
      meetingInfo: {
        '@odata.type': '#microsoft.graph.joinMeetingIdMeetingInfo',
        joinMeetingId,
        ...(passcode && { passcode }),
      },
      activities: { transcript: { '@odata.type': '#microsoft.graph.transcriptActivity' } },
    },
  }, { step: 4 });

  if (result?.statusCode >= 400) throw toolStatusError('create_entity', result);
  const subscription = result?.data ?? result;
  const transcript = subscription?.activities?.transcript;
  if (!subscription?.id || !transcript?.transport?.url) {
    throw new WorkIqError('Work IQ did not return a subscription ID and a stream URL.', { kind: 'protocol', details: result });
  }
  return { id: subscription.id, streamUrl: transcript.transport.url, status: transcript.status };
}

// ── Step 5 · Read the stream ────────────────────────────────────────────────────────────────────

/**
 * Open the stream URL and yield its server-sent events as they arrive.
 *
 *   GET https://workiq.svc.cloud.microsoft/mcp/streams?t=…     Accept: text/event-stream
 *
 *   event: status    data: {"state":"connected"}
 *   event: segment   data: {"kind":"LiveCaptionDataV2","liveCaptionDataV2":{ … "transcriptData":{ … } }}
 *   event: terminated data: {"reason":"stream_ended"}
 *   event: error     data: { "code": … }
 *   : keep-alive                      (heartbeat comment — yielded as event "comment")
 *
 * The stream does not replay: if it drops, subscribe again and use `getArtifacts` to fill the gap.
 *
 * @param {import('./mcp.js').McpClient} mcp
 * @param {string} streamUrl
 * @param {{ signal?: AbortSignal }} [options]
 * @returns {AsyncGenerator<import('./sse.js').SseFrame & { receivedAt: string }>}
 */
export async function* readStream(mcp, streamUrl, { signal } = {}) {
  const res = await mcp.openStream(streamUrl, { signal });
  for await (const frame of parseSse(res.body)) {
    yield { ...frame, receivedAt: new Date().toISOString() };
  }
}

/**
 * Turn a live `segment` frame into a Segment (or null when the frame holds no text).
 * @param {import('./sse.js').SseFrame & { receivedAt?: string }} frame
 * @returns {Segment | null}
 */
export function liveSegment(frame) {
  let payload;
  try { payload = JSON.parse(frame.data); } catch { return null; }
  const t = payload?.liveCaptionDataV2?.transcriptData;
  if (!t?.text || !t.audioCaptureTime) return null;
  return {
    time: t.audioCaptureTime,
    speaker: speakerName(t.speaker),
    speakerId: t.speaker?.user?.rawId ?? t.speaker?.room?.rawId ?? undefined,
    text: t.text,
    language: t.spokenLanguage,
    source: 'live',
    receivedAt: frame.receivedAt,
  };
}

// ── Step 6 · Back-fill with getArtifacts (optional) ─────────────────────────────────────────────

// The guide writes the action as ".../microsoft.graph.getArtifacts"; the live path registry lists ".../getArtifacts".
// Measured on 16 December 2026: the plain form reaches the transcript backend, while the documented form answers
// 404 "The requested resource is not available." — so the plain form goes first and the other is the fallback.
// Whichever works is remembered per connection.
const ARTIFACT_ACTIONS = ['getArtifacts', 'microsoft.graph.getArtifacts'];
const preferredAction = new WeakMap();

/** A path the service does not route is a bare 404; a backend refusal always carries an `upstream` code. */
const isUnroutedPath = (err) => err?.kind === 'tool' && err.status === 404 && !err.upstream;

/** The service's own schema: "a 9001-class backend error means the meeting is not live / has no transcript artifacts available for the requested window." */
const isNoArtifacts = (err) => err?.kind === 'tool' && err.upstream === '9001';

/**
 * The guide calls the request window "around the seed time" and the service's schema says "payloads within rangeInSec
 * around it", but neither says exactly how it is placed. Seeding half a window in the past makes a centred window cover
 * the last `rangeInSec` seconds (and still returns something if it turns out to run only before or only after the seed).
 * Pass `seedDateTime` yourself once you have measured how your tenant behaves.
 */
const recentSeed = (rangeInSec) => new Date(Date.now() - Math.min(rangeInSec, 300) * 500).toISOString();

/**
 * Retrieve segments recorded around a point in time — to catch up a late joiner or fill a gap after a dropped stream.
 *
 *   tools/call do_action
 *     actionUrl: …/multiActivitySubscriptions/{id}/getArtifacts
 *     jsonBody : { "artifactTypes": ["Transcript"], "seedDateTime": "…", "rangeInSec": 300, "userId": "…", "maxResults": 50 }
 *   → { payloads: [ { audioCaptureDateTime, speaker, text, spokenLanguage } … ], nextLink }
 *
 * `rangeInSec` is at most 300 per request, and the action only works while the meeting is in progress.
 * A window with nothing in it is reported by the service as a 9001-class error rather than an empty list; this function
 * throws it like any other error (`artifactWindows` below turns it into an empty window). The one exception is a later page:
 * if the first page held lines and the next answers "nothing", the lines already read are kept rather than thrown away.
 * A window that needs more than `maxPages` pages (1,000 segments at the defaults) is an anomaly, so it is reported rather than silently cut short.
 * With a `signal`, no further page is requested once it is aborted (the lines read so far are returned).
 *
 * @param {import('./mcp.js').McpClient} mcp
 * @param {{ subscriptionId: string, userId: string, seedDateTime?: string, rangeInSec?: number, maxResults?: number, maxPages?: number, signal?: AbortSignal }} options
 * @returns {Promise<Segment[]>}
 */
export async function getArtifacts(mcp, { subscriptionId, userId, rangeInSec = 300, seedDateTime = recentSeed(rangeInSec), maxResults = 50, maxPages = 20, signal }) {
  const jsonBody = { artifactTypes: ['Transcript'], seedDateTime, rangeInSec: Math.min(rangeInSec, 300), userId, maxResults };
  const segments = [];
  let skipToken;

  for (let page = 0; page < maxPages; page += 1) {
    if (page > 0 && signal?.aborted) return segments;
    let data;
    try {
      data = await callArtifacts(mcp, subscriptionId, jsonBody, skipToken, signal);
    } catch (err) {
      if (page > 0 && isNoArtifacts(err)) return segments;
      throw err;
    }
    segments.push(...(data.payloads ?? []).map(backfillSegment));
    skipToken = data.nextLink;          // opaque: pass it back URL-encoded, unchanged
    if (!skipToken) return segments;
  }
  throw new WorkIqError(`The back-fill window has more than ${maxPages} pages of segments, so it was not read in full.`, { kind: 'protocol' });
}

async function callArtifacts(mcp, subscriptionId, jsonBody, skipToken, signal) {
  const first = preferredAction.get(mcp) ?? 0;
  const order = [first, ...ARTIFACT_ACTIONS.keys()].filter((v, i, all) => all.indexOf(v) === i);
  let firstError;
  for (const index of order) {
    const query = skipToken ? `?skipToken=${encodeURIComponent(skipToken)}` : '';
    const actionUrl = `${SUBSCRIPTIONS_PATH}/${subscriptionId}/${ARTIFACT_ACTIONS[index]}${query}`;
    try {
      const result = await mcp.callTool('do_action', { actionUrl, jsonBody }, { step: 6, idempotent: true, signal });   // getArtifacts only reads, so a lost session may be retried (unless the walk was cancelled meanwhile)
      if (result?.statusCode >= 400) throw toolStatusError('do_action getArtifacts', result);
      preferredAction.set(mcp, index);
      return result?.data ?? result;
    } catch (err) {
      if (!isUnroutedPath(err) || signal?.aborted) throw err;        // a real answer (even a refusal) is reported as it is; only a missing path tries the other name, and not once the walk is over
      firstError ??= err;
    }
  }
  throw firstError;
}

/**
 * Walk backwards through the meeting, newest first, one window of `rangeInSec` per request, and yield what each holds.
 * This is how a late joiner gets the whole meeting: the stream never replays, so everything said before the
 * subscription exists is read from here, five minutes at a time.
 *
 * Windows are placed exactly one window apart, starting with a seed of `from` (now). However the service positions a
 * window around its seed — centred on it, before it or after it — consecutive windows then tile the timeline with no
 * gap; the overlap this can cause is removed by the caller with `dedupeKey`. A window with nothing in it comes back as a
 * 9001-class error ("no transcript artifacts available for the requested window"); it is yielded as an empty window.
 * Every other error is thrown. The caller decides when to stop (for example after a few empty windows in a row);
 * the walk itself ends at `maxWindows`, once a window's seed reaches `until`, or when `signal` is aborted.
 *
 * @param {import('./mcp.js').McpClient} mcp
 * @param {object} options
 * @param {string} options.subscriptionId
 * @param {string} options.userId
 * @param {number} [options.from]         Seed of the first window (ms since the epoch). Default: now.
 * @param {number} [options.until]        Stop after the window whose seed is at or before this time (ms), for example just before the last line you already have.
 * @param {number} [options.rangeInSec]   Window size, at most 300.
 * @param {number} [options.maxWindows]
 * @param {AbortSignal} [options.signal]
 * @returns {AsyncGenerator<{ index: number, seed: number, segments: Segment[] }>}
 */
export async function* artifactWindows(mcp, { subscriptionId, userId, from = Date.now(), until, rangeInSec = 300, maxWindows = 48, signal }) {
  const range = Math.min(rangeInSec, 300);
  for (let index = 0; index < maxWindows; index += 1) {
    if (signal?.aborted) return;
    const seed = from - index * range * 1000;
    let segments;
    try {
      segments = await getArtifacts(mcp, { subscriptionId, userId, rangeInSec: range, seedDateTime: new Date(seed).toISOString(), signal });
    } catch (err) {
      if (!isNoArtifacts(err)) throw err;
      segments = [];
    }
    yield { index, seed, segments };
    if (until !== undefined && seed <= until) return;
  }
}

function backfillSegment(payload) {
  return {
    time: payload.audioCaptureDateTime,
    speaker: speakerName(payload.speaker),
    speakerId: payload.speaker?.user?.rawId ?? payload.speaker?.room?.rawId ?? undefined,
    text: payload.text,
    language: payload.spokenLanguage,
    source: 'backfill',
  };
}

/**
 * Live segments carry millisecond timestamps and back-filled ones carry seconds, so compare the first 19
 * characters ("YYYY-MM-DDTHH:MM:SS") together with the speaker and text.
 * @param {Segment} segment
 */
export function dedupeKey(segment) {
  return `${segment.time.slice(0, 19)}|${segment.speaker}|${segment.text}`;
}

// ── Step 7 · Unsubscribe ────────────────────────────────────────────────────────────────────────

/**
 * Delete the subscription when you no longer need the transcript.
 *
 *   tools/call delete_entity  { entityUrl: ".../multiActivitySubscriptions/{id}" }   → 204
 *
 * A 404 *result* means the subscription already ended (for example because the meeting ended) and can be ignored.
 * Any other failure is thrown, so the caller never claims a subscription was deleted when it may not have been.
 * An expired MCP session also answers HTTP 404, but that is not the same thing: the delete never ran, so the call is
 * retried once on a fresh session (deleting twice is harmless).
 *
 * @param {import('./mcp.js').McpClient} mcp
 * @param {string} subscriptionId
 * @returns {Promise<{ status: number }>}
 */
export async function unsubscribe(mcp, subscriptionId) {
  const result = await mcp.callTool('delete_entity', { entityUrl: `${SUBSCRIPTIONS_PATH}/${subscriptionId}` }, { step: 7, idempotent: true });
  const status = result?.statusCode ?? 204;
  if (status >= 400 && status !== 404) throw toolStatusError('delete_entity', result);
  return { status };
}

// ── Shared helpers ──────────────────────────────────────────────────────────────────────────────

function speakerName(speaker) {
  return speaker?.user?.displayName ?? (speaker?.room?.rawId ? `Room ${speaker.room.rawId}` : 'Unknown speaker');
}

/** Tool results carry their own `statusCode`; turn a failing one into a WorkIqError. */
function toolStatusError(what, result) {
  const raw = result?.data?.error ?? result?.error ?? {};
  const error = typeof raw === 'string' ? { message: raw } : raw;
  return new WorkIqError(error.message ?? `${what} returned status ${result?.statusCode ?? 'unknown'}.`, {
    kind: 'tool',
    status: result?.statusCode,
    code: error.code,
    upstream: error.upstream === undefined || error.upstream === null ? undefined : String(error.upstream),
    details: result,
  });
}
