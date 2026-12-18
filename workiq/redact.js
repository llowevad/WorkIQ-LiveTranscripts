// Helpers that keep secrets out of anything the app shows or logs.

/** Longest body kept in a trace entry (characters). Longer bodies are cut with a note. */
export const MAX_TRACE_BODY = 12_000;

/**
 * Copy of the headers that is safe to display: bearer tokens keep only their length.
 * @param {Record<string, string>} [headers]
 * @returns {Record<string, string>}
 */
export function redactHeaders(headers) {
  const out = {};
  for (const [name, value] of Object.entries(headers ?? {})) {
    out[name] = name.toLowerCase() === 'authorization'
      ? String(value).replace(/^(\S+)\s+(.+)$/, (_, scheme, token) => `${scheme} …[redacted · ${token.length} chars]`)
      : value;
  }
  return out;
}

/**
 * The stream URL carries a single-use token (`?t=`). Show only its first characters.
 * @param {string} url
 */
export function maskStreamUrl(url) {
  return String(url).replace(/([?&]t=)([^&]+)/, (_, prefix, token) => `${prefix}${token.slice(0, 6)}…[masked]`);
}

/**
 * The same masking for a stream URL that appears inside a response body (the `create_entity` result carries it).
 * @param {string} text
 */
export function maskStreamTokens(text) {
  return String(text).replace(/(\/mcp\/streams\?(?:[^"\s\\]*?&)?t=)([^"&\s\\]+)/g, (_, prefix, token) => `${prefix}${token.slice(0, 6)}…[masked]`);
}

/**
 * Parse JSON when possible, and cap the size so a trace entry can never grow without bound.
 * @param {string | undefined} text
 * @returns {unknown}
 */
export function toTraceBody(text) {
  if (text === undefined || text === '') return undefined;
  if (text.length > MAX_TRACE_BODY) {
    return { _truncated: true, totalChars: text.length, preview: text.slice(0, MAX_TRACE_BODY) };
  }
  try {
    return JSON.parse(text);
  } catch {
    return text;
  }
}
