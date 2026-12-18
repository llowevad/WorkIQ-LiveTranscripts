// Server-sent events (SSE) frame parser — just enough for the Work IQ transcript stream.
// Reference: https://html.spec.whatwg.org/multipage/server-sent-events.html#parsing-an-event-stream

/**
 * @typedef {object} SseFrame
 * @property {string} event    Event name ("message" when the frame did not name one; "comment" for heartbeats).
 * @property {string} data     The data lines joined with "\n".
 * @property {string} [id]     Last event ID, when the frame carried one.
 * @property {string} [comment] Text of a ":" comment line (Work IQ sends these as keep-alive heartbeats).
 * @property {string} raw      The frame exactly as received, without the trailing blank line.
 */

/**
 * Turn a stream of byte chunks (or strings) into SSE frames.
 * Handles chunk boundaries anywhere, CRLF line endings, multi-line data and comment-only frames.
 *
 * @param {AsyncIterable<Uint8Array | string>} chunks
 * @returns {AsyncGenerator<SseFrame>}
 */
export async function* parseSse(chunks) {
  const decoder = new TextDecoder();
  let buffer = '';

  for await (const chunk of chunks) {
    buffer += typeof chunk === 'string' ? chunk : decoder.decode(chunk, { stream: true });
    buffer = buffer.replace(/\r\n/g, '\n');

    let boundary;
    while ((boundary = buffer.indexOf('\n\n')) !== -1) {
      const raw = buffer.slice(0, boundary);
      buffer = buffer.slice(boundary + 2);
      const frame = toFrame(raw);
      if (frame) yield frame;
    }
  }

  // A well-behaved server ends with a blank line; be forgiving if it does not.
  const rest = (buffer + decoder.decode()).trim();
  if (rest) {
    const frame = toFrame(rest);
    if (frame) yield frame;
  }
}

/** @param {string} raw @returns {SseFrame | null} */
function toFrame(raw) {
  if (!raw.trim()) return null;

  let event = '';
  let id;
  const data = [];
  const comments = [];

  for (const line of raw.split('\n')) {
    if (line.startsWith(':')) {
      comments.push(line.slice(1).trim());
      continue;
    }
    const colon = line.indexOf(':');
    const field = colon === -1 ? line : line.slice(0, colon);
    const value = colon === -1 ? '' : line.slice(colon + 1).replace(/^ /, '');
    if (field === 'event') event = value;
    else if (field === 'data') data.push(value);
    else if (field === 'id') id = value;
  }

  if (!event && data.length === 0 && comments.length > 0) {
    return { event: 'comment', data: '', comment: comments.join('\n'), raw };
  }
  return { event: event || 'message', data: data.join('\n'), ...(id !== undefined && { id }), raw };
}
