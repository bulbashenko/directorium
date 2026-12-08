// Turn a normalised Exchange event (see owaCalendar.js toEvent) into an
// iCalendar VCALENDAR string that the calendar experiment can store.
//
// Timed events are written in UTC (the provider declares UTC support), so no
// VTIMEZONE needs to be shipped. All-day events use DATE values taken from the
// mailbox-local date Exchange returns, so they don't shift across midnight.

/** Escape a TEXT value (RFC 5545 §3.3.11). */
export function escapeText(value) {
  return String(value)
    .replace(/\\/g, "\\\\")
    .replace(/\r?\n/g, "\\n")
    .replace(/[,;]/g, (c) => "\\" + c);
}

/** Fold a content line at 75 octets (RFC 5545 §3.1). */
export function foldLine(line) {
  const bytes = new TextEncoder().encode(line);
  if (bytes.length <= 75) return line;
  const out = [];
  let chunk = "";
  let size = 0;
  for (const ch of line) {
    const len = new TextEncoder().encode(ch).length;
    // The first line holds 75 octets, continuation lines 74 after their space.
    if (size + len > (out.length ? 74 : 75)) {
      out.push(chunk);
      chunk = "";
      size = 0;
    }
    chunk += ch;
    size += len;
  }
  out.push(chunk);
  return out.join("\r\n ");
}

/** Date → "YYYYMMDDTHHMMSSZ". */
export function utcStamp(date) {
  return date.toISOString().replace(/\.\d{3}Z$/, "Z").replace(/[-:]/g, "");
}

/** "2026-12-08T00:00:00+01:00" → "20261208" (the date as Exchange wrote it). */
export function localDate(isoString) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(isoString);
  if (!m) throw new Error(`Unparseable date: ${isoString}`);
  return `${m[1]}${m[2]}${m[3]}`;
}

const TRANSP = { Free: "TRANSPARENT", WorkingElsewhere: "TRANSPARENT" };
const CLASS = { Private: "PRIVATE", Confidential: "CONFIDENTIAL" };

/**
 * @param {ReturnType<import("./owaCalendar.js").toEvent>} ev
 * @param {string} uid  stable UID for this occurrence
 * @param {Date} [now]  DTSTAMP, injectable for tests
 */
export function eventToIcal(ev, uid, now = new Date()) {
  const lines = [
    "BEGIN:VCALENDAR",
    "VERSION:2.0",
    "PRODID:-//Directorium//Exchange calendar//EN",
    "BEGIN:VEVENT",
    `UID:${uid}`,
    `DTSTAMP:${utcStamp(now)}`,
  ];
  if (ev.allDay) {
    lines.push(`DTSTART;VALUE=DATE:${localDate(ev.start)}`);
    lines.push(`DTEND;VALUE=DATE:${localDate(ev.end)}`);
  } else {
    lines.push(`DTSTART:${utcStamp(new Date(ev.start))}`);
    lines.push(`DTEND:${utcStamp(new Date(ev.end))}`);
  }
  lines.push(`SUMMARY:${escapeText(ev.subject || "(no subject)")}`);
  if (ev.location) lines.push(`LOCATION:${escapeText(ev.location)}`);
  if (ev.preview) lines.push(`DESCRIPTION:${escapeText(ev.preview)}`);
  // ORGANIZER's value must be a URI, so an organizer with no address is left out.
  if (ev.organizer?.email) {
    const cn = ev.organizer.name ? `;CN=${quoteParam(ev.organizer.name)}` : "";
    lines.push(`ORGANIZER${cn}:mailto:${ev.organizer.email}`);
  }
  lines.push(`TRANSP:${TRANSP[ev.freeBusy] || "OPAQUE"}`);
  if (CLASS[ev.sensitivity]) lines.push(`CLASS:${CLASS[ev.sensitivity]}`);
  if (ev.cancelled) lines.push("STATUS:CANCELLED");
  else if (ev.freeBusy === "Tentative") lines.push("STATUS:TENTATIVE");
  else lines.push("STATUS:CONFIRMED");
  lines.push("END:VEVENT", "END:VCALENDAR");
  return lines.map(foldLine).join("\r\n") + "\r\n";
}

/** Quote a parameter value; DQUOTE is not allowed inside, so drop it. */
function quoteParam(value) {
  return `"${String(value).replace(/"/g, "")}"`;
}
