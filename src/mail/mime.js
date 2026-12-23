// Prepare a message taken from Thunderbird's Outbox for submission to Exchange.
// Works on binary strings (one char per byte), so the body is never re-encoded.

// Headers Thunderbird adds to its local Outbox copy. They must not leave the
// machine: Bcc would expose hidden recipients, the rest is internal state.
const LOCAL_HEADERS = /^(bcc|fcc|x-identity-key|x-account-key|x-mozilla-[^:]*|x-template)$/i;

/**
 * Split a raw message into its transmittable form and the local headers.
 * @param {string} raw  binary string, any line endings
 * @returns {{mime: string, local: Record<string,string>}}  `local` keys are lower-case
 */
export function prepareMime(raw) {
  const text = raw.replace(/\r\n|\r|\n/g, "\r\n");
  const end = text.indexOf("\r\n\r\n");
  const head = end < 0 ? text : text.slice(0, end);
  const rest = end < 0 ? "\r\n\r\n" : text.slice(end);

  const local = {};
  const kept = [];
  // A header is one line plus its folded continuation lines.
  for (const header of head.split(/\r\n(?![ \t])/)) {
    const colon = header.indexOf(":");
    const name = header.slice(0, colon).trim();
    if (colon > 0 && LOCAL_HEADERS.test(name)) {
      local[name.toLowerCase()] = header.slice(colon + 1).replace(/\r\n/g, "").trim();
    } else {
      kept.push(header);
    }
  }
  return { mime: kept.join("\r\n") + rest, local };
}
