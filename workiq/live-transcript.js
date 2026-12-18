// The whole documented flow behind one small class:
//   connect (2) → find the meeting (3) → subscribe (4) → read the stream (5) → back-fill (6) → unsubscribe (7)
//
// This is the file other developers copy. Listen to `segment` and do whatever your use case needs.
//
//   const live = new LiveTranscript({ getToken, userId });
//   live.on('segment', (segment) => console.log(`${segment.speaker}: ${segment.text}`));
//   await live.start({ joinMeetingId, passcode });
//   await live.catchUp();            // optional: everything said before you subscribed, back to the start of the meeting
//   …
//   await live.stop();

import { EventEmitter } from 'node:events';
import { WorkIqError } from './errors.js';
import { createMcpClient } from './mcp.js';
import { artifactWindows, dedupeKey, findMeetings, liveSegment, readStream, subscribe, unsubscribe } from './transcripts.js';

/** How far before the newest line already received a gap fill starts looking, to allow for lines that arrive out of order. */
const GAP_MARGIN_MS = 30_000;

/**
 * Events
 *   'status'      { state, ... }       idle → connecting → subscribed → streaming → ended | dropped
 *   'segment'     Segment              one new transcript line (live or back-filled), never repeated
 *   'backfill'    BackfillProgress     progress of catchUp(): after every window, then once more when it ends
 *   'frame'       SseFrame             every frame of the stream exactly as received, heartbeats included
 *   'trace'       TraceEntry           every HTTP exchange with Work IQ (secrets redacted)
 *   'terminated'  { reason }           the transcript feed ended, for example because the meeting ended
 *   'error'       WorkIqError          something failed (only emitted when you listen for it)
 *
 * start(), reconnect() and stop() run one at a time, so stopping while a subscribe is still in flight waits for it
 * and then deletes the subscription it created. catchUp() runs beside them, so a Stop is never kept waiting behind it;
 * results that arrive after a capture ended are discarded.
 *
 * @typedef {object} BackfillProgress
 * @property {'running' | 'done' | 'cancelled' | 'failed'} phase
 * @property {number} windows      Five-minute windows asked for so far.
 * @property {number} added        New lines emitted as 'segment'.
 * @property {number} duplicates   Lines Work IQ returned that had already arrived.
 * @property {number} total        added + duplicates.
 * @property {string | null} earliest   Time of the oldest line Work IQ has returned in this run.
 * @property {'quiet' | 'limit' | 'until' | 'cancelled'} [stopped]   Why the walk ended (not set while running).
 * @property {boolean} [resumable]   Set when it ended: `catchUp({ resume: true })` can carry on from where this one stopped.
 */
export class LiveTranscript extends EventEmitter {
  #mcp;
  #userId;
  #now;
  #meeting = null;
  #subscription = null;
  #abort = null;
  #walk = null;             // the catch-up in progress: { controller, done }
  #seen = new Set();
  #latest = 0;              // time of the newest line received so far (ms)
  #gapFrom = 0;             // where the transcript stood when the stream went down (ms), so a gap fill starts there even after the new stream has delivered newer lines
  #cursor = null;           // seed (ms) of the next window a resumed catch-up would read
  #state = 'idle';
  #lock = Promise.resolve();
  #generation = 0;          // bumped whenever a subscription begins or ends, so late results can be recognised

  /**
   * @param {object} options
   * @param {() => Promise<string>} options.getToken  Returns a fresh Work IQ access token.
   * @param {string} options.userId                   The signed-in user's object ID (the token's `oid` claim).
   * @param {string} [options.baseUrl]
   * @param {typeof fetch} [options.fetch]
   * @param {() => number} [options.now]              The clock, in milliseconds since the epoch (replaceable for tests).
   */
  constructor({ getToken, userId, baseUrl, fetch, now = Date.now }) {
    super();
    this.#userId = userId;
    this.#now = now;
    this.#mcp = createMcpClient({ getToken, baseUrl, fetch, onTrace: (entry) => this.emit('trace', entry) });
  }

  /** The underlying MCP client, for other tool calls such as `ask`. */
  get mcp() { return this.#mcp; }
  get state() { return this.#state; }
  get subscriptionId() { return this.#subscription?.id ?? null; }
  /** Is a catch-up walk running? */
  get catchingUp() { return this.#walk !== null; }

  /** Step 2 — connect to the MCP server (safe to call more than once). */
  connect() {
    return this.#mcp.initialize();
  }

  /** Step 3 — list the meetings in a time window from the user's calendar. */
  async findMeetings(range) {
    await this.connect();
    return findMeetings(this.#mcp, range);
  }

  /**
   * Steps 2, 4 and 5 — connect, subscribe, and start reading the stream straight away.
   * Resolves once the subscription exists; segments then arrive as 'segment' events.
   */
  start(meeting, options) {
    return this.#exclusive(() => this.#start(meeting, options));
  }

  /**
   * Step 6 — load what was said before the stream began, back to the start of the meeting.
   *
   * The stream never replays, so a late joiner (or a reconnect) would otherwise only see the meeting from now on.
   * `getArtifacts` returns at most five minutes per request, so this walks backwards through the meeting one window
   * at a time, newest first, emitting each new line as a 'segment' (never one that already arrived) and reporting
   * progress as 'backfill' events. It stops at the first of:
   *   • `quietStop` empty windows in a row (the start of the meeting, or a long silence) — 3, or 12 when resuming,
   *   • `maxWindows` windows (48 × 5 minutes = four hours),
   *   • the point `until` (or, with `gap`, just before where the transcript stood when the stream went down),
   *   • cancelCatchUp(), or the capture ending.
   * A walk that stopped for the first, second or last reason can be carried on with `resume: true`, which starts at the
   * window after the last one it read instead of at now. Asking again while a walk is running returns the walk in progress.
   *
   * @param {object} [options]
   * @param {boolean} [options.gap]         Only fill the gap since the stream went down (what a reconnect needs).
   * @param {boolean} [options.resume]      Carry on further back from where the last walk stopped.
   * @param {number} [options.until]        Stop after the window that reaches this time (ms since the epoch).
   * @param {number} [options.rangeInSec]   Window size, at most 300.
   * @param {number} [options.maxWindows]
   * @param {number} [options.quietStop]
   * @returns {Promise<{ added: number, duplicates: number, total: number, windows: number, earliest: string | null, stopped: string, resumable?: boolean, stale?: true }>}
   */
  catchUp(options) {
    if (this.#walk) return this.#walk.done;
    const walk = { controller: new AbortController(), done: null };
    this.#walk = walk;
    walk.done = this.#walkBack(walk, options);
    return walk.done;
  }

  /** Stop a catch-up early (it ends after the request in flight). Everything loaded so far is kept. */
  cancelCatchUp() {
    this.#walk?.controller.abort();
    return this.#walk !== null;
  }

  /** Step 7 — stop reading and delete the subscription (a 404 just means it had already ended). Forgets the meeting. */
  stop() {
    return this.#exclusive(() => this.#stop());
  }

  /**
   * Recovery after a dropped stream (the stream never replays): unsubscribe and subscribe again.
   * Then call `catchUp({ gap: true })` to read what was said while the stream was down.
   * If the new subscription cannot be made the capture stays "dropped", so Reconnect can be tried again.
   */
  reconnect() {
    return this.#exclusive(async () => {
      if (!this.#meeting) throw new Error('Nothing to reconnect to.');
      const meeting = this.#meeting;
      const feedEnded = this.#state === 'ended';       // the meeting itself ended: a failed reconnect doesn't make that "dropped"
      if (this.#latest) this.#gapFrom = this.#gapFrom ? Math.min(this.#gapFrom, this.#latest) : this.#latest;
      await this.#teardown().catch(() => {});
      try {
        return await this.#start(meeting, { keepSeen: true });
      } catch (err) {
        this.#setState(feedEnded ? 'ended' : 'dropped');
        throw err;
      }
    });
  }

  // ── internals ──────────────────────────────────────────────────────────────────────────────────

  /** Run `task` after everything queued before it has finished (whether that succeeded or not). */
  #exclusive(task) {
    const run = this.#lock.then(task);
    this.#lock = run.catch(() => {});
    return run;
  }

  async #start({ joinMeetingId, passcode }, { keepSeen = false } = {}) {
    if (this.#subscription) throw new Error('Already subscribed. Call stop() first.');
    if (!keepSeen) this.#forget();
    this.#setState('connecting');
    let subscription;
    try {
      await this.connect();
      subscription = await subscribe(this.#mcp, { userId: this.#userId, joinMeetingId, passcode });
    } catch (err) {
      this.#setState('idle');
      throw err;
    }
    this.#subscription = subscription;
    this.#meeting = { joinMeetingId, passcode };
    const generation = ++this.#generation;
    this.#setState('subscribed', { subscriptionId: subscription.id });
    void this.#pump(subscription.streamUrl, generation);   // the stream URL is single-use and short-lived: open it now
    return { subscriptionId: subscription.id };
  }

  async #walkBack(walk, { gap = false, resume = false, until, rangeInSec = 300, maxWindows = 48, quietStop = resume ? 12 : 3 } = {}) {
    const result = { added: 0, duplicates: 0, total: 0, windows: 0, earliest: null };
    const subscription = this.#subscription;
    const generation = this.#generation;
    const stale = () => generation !== this.#generation;
    const report = (phase, extra = {}) => this.emit('backfill', { phase, ...result, ...extra });
    const range = Math.min(rangeInSec, 300);
    let earliest = Infinity;
    let quiet = 0;
    let lastSeed = null;
    let stopped = 'limit';

    try {
      if (!subscription) throw new Error('Not subscribed.');
      const gapFrom = this.#gapFrom || this.#latest;
      const stopAfter = gap && gapFrom ? gapFrom - GAP_MARGIN_MS : until;
      const from = resume && !gap && this.#cursor !== null ? this.#cursor : this.#now();
      report('running');
      const windows = artifactWindows(this.#mcp, { subscriptionId: subscription.id, userId: this.#userId, from, until: stopAfter, rangeInSec: range, maxWindows, signal: walk.controller.signal });
      for await (const { seed, segments } of windows) {
        if (stale()) break;                                   // the capture ended while Work IQ was answering: say nothing more about it
        result.windows += 1;
        result.total += segments.length;
        lastSeed = seed;
        for (const segment of [...segments].sort(byTime)) {
          earliest = Math.min(earliest, Date.parse(segment.time) || Infinity);
          if (this.#remember(segment)) {
            result.added += 1;
            this.emit('segment', segment);
          } else {
            result.duplicates += 1;
          }
        }
        result.earliest = Number.isFinite(earliest) ? new Date(earliest).toISOString() : null;
        quiet = segments.length === 0 ? quiet + 1 : 0;
        if (quiet >= quietStop) { stopped = 'quiet'; break; }
        if (stopAfter !== undefined && seed <= stopAfter) { stopped = 'until'; break; }
        report('running');
      }
      if (stale()) return { ...result, stopped: 'stale', stale: true };
      if (walk.controller.signal.aborted) stopped = 'cancelled';           // a Cancel wins, even if the walk was just about to end by itself
      let resumable = false;
      if (!gap && lastSeed !== null && stopped !== 'until') {
        this.#cursor = stopped === 'cancelled' ? lastSeed : lastSeed - range * 1000;       // a window cut short by Cancel is read again; one read in full is not
        resumable = true;
      }
      if (gap && stopped === 'until') this.#gapFrom = 0;                  // the gap is filled
      report(stopped === 'cancelled' ? 'cancelled' : 'done', { stopped, resumable });
      return { ...result, stopped, resumable };
    } catch (err) {
      if (stale()) return { ...result, stopped: 'stale', stale: true };      // stopping deleted the subscription this request was reading
      if (subscription) report('failed');
      throw err;
    } finally {
      if (this.#walk === walk) this.#walk = null;
    }
  }

  async #stop() {
    try {
      return await this.#teardown();
    } finally {
      this.#forget();                   // the de-dupe keys hold line text; nothing from the meeting is kept once it is stopped
      this.#meeting = null;
      this.#setState('ended');
    }
  }

  async #teardown() {
    this.#generation += 1;
    this.#abort?.abort();
    this.#walk?.controller.abort();
    this.#walk = null;
    const id = this.#subscription?.id;
    this.#subscription = null;
    return id ? unsubscribe(this.#mcp, id) : { status: 204 };
  }

  #forget() {
    this.#seen.clear();
    this.#latest = 0;
    this.#gapFrom = 0;
    this.#cursor = null;
  }

  async #pump(streamUrl, generation) {
    const controller = new AbortController();
    this.#abort = controller;
    const { signal } = controller;
    const current = () => generation === this.#generation && !signal.aborted;
    let finished = false;
    try {
      for await (const frame of readStream(this.#mcp, streamUrl, { signal })) {
        if (!current()) return;
        this.emit('frame', frame);
        if (frame.event === 'status') {
          this.#setState('streaming');
        } else if (frame.event === 'segment') {
          const segment = liveSegment(frame);
          if (segment && this.#remember(segment)) this.emit('segment', segment);
        } else if (frame.event === 'terminated') {
          finished = true;
          this.emit('terminated', parseJson(frame.data) ?? {});
          this.#setState('ended');
        } else if (frame.event === 'error') {
          const details = parseJson(frame.data) ?? frame.data;
          this.#setState('dropped');
          this.#fail(new WorkIqError('The transcript stream reported an error.', { kind: 'tool', code: details?.code === undefined ? undefined : String(details.code), details }));
          controller.abort();            // a failed feed is over: stop reading, so a later frame cannot flip the state back to "streaming"
          return;
        }
      }
      if (!finished && current() && this.#state !== 'dropped') this.#setState('dropped');
    } catch (err) {
      if (!current()) return;
      this.#setState('dropped');
      this.#fail(err instanceof WorkIqError ? err : new WorkIqError(`The stream failed: ${err.message}`, { kind: 'network', retryable: true }));
    }
  }

  #remember(segment) {
    const key = dedupeKey(segment);
    if (this.#seen.has(key)) return false;
    this.#seen.add(key);
    this.#latest = Math.max(this.#latest, Date.parse(segment.time) || 0);
    return true;
  }

  #setState(state, detail = {}) {
    this.#state = state;
    this.emit('status', { state, ...detail });
  }

  #fail(err) {
    if (this.listenerCount('error') > 0) this.emit('error', err);
    else console.error(`[LiveTranscript] ${err.message}`);
  }
}

const byTime = (a, b) => (Date.parse(a.time) || 0) - (Date.parse(b.time) || 0);

function parseJson(text) {
  try { return JSON.parse(text); } catch { return undefined; }
}
