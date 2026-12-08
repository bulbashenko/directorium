// One-way, read-only calendar sync: Exchange → Thunderbird.
//
// Each OWA account gets one calendar of Directorium's own provider type
// ("ext-<add-on id>", registered by the bundled calendar experiment), named
// "Calendar — <account label>". The provider declares itself immutable, so the
// calendar is read-only in Thunderbird. Its events live in the provider's
// offline cache ("<calendar id>#cache"), which we fill from Outlook on the
// web's CalendarView for a rolling window around today.
//
// Sync is a diff, not a wipe: each cached item carries the Exchange ChangeKey
// in its metadata, so unchanged events are left alone, changed ones replaced
// and ones gone from Exchange (or from the window) removed.

import { getConfig, getAccounts } from "../lib/storage.js";
import { fetchCalendarView } from "./owaCalendar.js";
import { eventToIcal } from "./ical.js";
import { parseExp } from "../owa/owaClient.js";

const lightning = messenger.calendar;

/** Days before / after today that are synced. */
export const WINDOW_PAST_DAYS = 30;
export const WINDOW_FUTURE_DAYS = 180;

// Bump when eventToIcal's output changes, so existing items get rewritten.
const ICAL_VERSION = 1;

const URL_PREFIX = "directorium://calendar/";

export const providerType = () => `ext-${messenger.runtime.id}`;
export const calendarUrl = (accountId) => URL_PREFIX + encodeURIComponent(accountId);
export const calendarName = (account) => `Calendar — ${account.label}`;

/** The account id a calendar of ours belongs to, or null. */
export function accountIdOf(calendar) {
  if (!calendar?.url?.startsWith(URL_PREFIX)) return null;
  return decodeURIComponent(calendar.url.slice(URL_PREFIX.length));
}

/** All calendars of Directorium's provider type. */
async function ownCalendars() {
  return lightning.calendars.query({ type: providerType() });
}

/** Find an account's calendar, creating it if needed, and keep its name current. */
export async function ensureCalendar(account) {
  const url = calendarUrl(account.id);
  const name = calendarName(account);
  const existing = (await ownCalendars()).find((c) => c.url === url);
  if (existing) {
    if (existing.name !== name) {
      await lightning.calendars.update(existing.id, { name });
      existing.name = name;
    }
    return existing;
  }
  const created = await lightning.calendars.create({
    type: providerType(),
    url,
    name,
    readOnly: true,
  });
  console.debug(`[Directorium] Created calendar "${name}".`);
  return created;
}

/**
 * Make the set of calendars match the OWA accounts: one per account, and none
 * for accounts that were removed. Not in OWA mode → no calendars are created
 * (existing ones are kept, so switching modes back and forth loses nothing).
 */
export async function reconcileCalendars() {
  const cfg = await getConfig();
  const accounts = await getAccounts();
  const wanted = new Set(accounts.map((a) => a.id));
  for (const c of await ownCalendars()) {
    const id = accountIdOf(c);
    if (!id || !wanted.has(id)) {
      await lightning.calendars.remove(c.id);
      console.debug(`[Directorium] Removed calendar "${c.name}" (account gone).`);
    }
  }
  if (cfg.authMode !== "owa") return;
  for (const account of accounts) await ensureCalendar(account);
}

/** Stable, URI-safe UID for an Exchange item id (occurrence ids included). */
export async function uidFor(exchangeId) {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(exchangeId));
  const hex = [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, "0")).join("");
  return `${hex.slice(0, 40)}@directorium`;
}

export function syncWindow(now = new Date()) {
  const day = 24 * 3600 * 1000;
  const start = new Date(now.getTime() - WINDOW_PAST_DAYS * day);
  start.setUTCHours(0, 0, 0, 0);
  const end = new Date(now.getTime() + WINDOW_FUTURE_DAYS * day);
  end.setUTCHours(0, 0, 0, 0);
  return { start, end };
}

/** In-flight syncs by account id, so overlapping triggers share one run. */
const inFlight = new Map();

/**
 * Sync one account's calendar.
 * @returns {Promise<{calendarName:string, count:number, created:number, updated:number, removed:number}>}
 */
export function syncAccountCalendar(account) {
  if (inFlight.has(account.id)) return inFlight.get(account.id);
  const run = doSync(account).finally(() => inFlight.delete(account.id));
  inFlight.set(account.id, run);
  return run;
}

async function doSync(account) {
  const calendar = await ensureCalendar(account);
  const { start, end } = syncWindow();
  const { events, complete } = await fetchCalendarView(account, start, end);

  const cached = await lightning.items.query({ calendarId: calendar.cacheId, type: "event" });
  const have = new Map(cached.map((it) => [it.id, it.metadata || {}]));

  const keep = new Set();
  let created = 0;
  let updated = 0;
  for (const ev of events) {
    const id = await uidFor(ev.exchangeId);
    if (keep.has(id)) continue; // Exchange listed the same item twice
    keep.add(id);
    const meta = have.get(id);
    if (meta && meta.changeKey === ev.changeKey && meta.v === ICAL_VERSION) continue;
    try {
      // On the cache, create replaces an item with the same id.
      await lightning.items.create(calendar.cacheId, {
        type: "event",
        format: "ical",
        item: eventToIcal(ev, id),
        metadata: { changeKey: ev.changeKey, v: ICAL_VERSION },
      });
      if (meta) updated++;
      else created++;
    } catch (err) {
      console.warn("[Directorium] calendar item write failed:", err.message, ev.subject);
    }
  }

  // A truncated view doesn't prove anything is gone, so only remove on a full one.
  let removed = 0;
  if (complete) {
    for (const id of have.keys()) {
      if (keep.has(id)) continue;
      await lightning.items.remove(calendar.cacheId, id).catch(() => {});
      removed++;
    }
  }

  console.debug(
    `[Directorium] Calendar "${calendar.name}": ${events.length} events, ` +
      `+${created} ~${updated} -${removed}`
  );
  return { calendarName: calendar.name, count: keep.size, created, updated, removed };
}

/** Sync the calendar of the account a Thunderbird calendar belongs to. */
export async function syncCalendarById(calendar) {
  const id = accountIdOf(calendar);
  const account = (await getAccounts()).find((a) => a.id === id);
  if (!account) throw new Error(`No Directorium account for calendar "${calendar.name}".`);
  return syncAccountCalendar(account);
}

/** True when the account's token is known to have expired. */
function tokenExpired(account) {
  const exp = parseExp(account.token?.auth || "");
  return exp !== null && exp <= Date.now();
}

/**
 * Sync one account (by id) or, with no id, every account. OWA mode only.
 * Background runs (`scheduled`) skip accounts whose token has expired: a 401
 * would open a refresh tab every time, and the hourly owaRefresh alarm already
 * takes care of renewing tokens.
 */
export async function syncCalendars(accountId, { scheduled = false } = {}) {
  const cfg = await getConfig();
  if (cfg.authMode !== "owa") {
    if (scheduled) return { results: [] };
    throw new Error("Calendar sync currently requires the OWA web login mode.");
  }
  const accounts = await getAccounts();
  if (scheduled && !accounts.length) return { results: [] };
  const targets = accountId ? accounts.filter((a) => a.id === accountId) : accounts;
  if (!targets.length) throw new Error("No OWA account yet — click Sign in (OWA) first.");
  const results = [];
  for (const account of targets) {
    if (!account.token?.auth) continue; // nothing to sync with until signed in
    if (scheduled && tokenExpired(account)) continue;
    results.push(await syncAccountCalendar(account));
  }
  return { results };
}
