// Read an account's Exchange calendar through Outlook on the web's own
// service.svc API, with the same captured first-party token the GAL uses.
//
// FindItem with a CalendarView expands recurring series into their individual
// occurrences for the requested window, so every returned item is a single,
// concrete event: no recurrence rules to translate.

import { owaServiceCall } from "../owa/owaClient.js";

// Exchange caps a CalendarView; 1000 covers a busy mailbox over ~7 months.
const MAX_ENTRIES = 1000;

function calendarViewBody(start, end) {
  return {
    __type: "FindItemJsonRequest:#Exchange",
    Header: { __type: "JsonRequestHeaders:#Exchange", RequestServerVersion: "Exchange2013" },
    Body: {
      __type: "FindItemRequest:#Exchange",
      ItemShape: { __type: "ItemResponseShape:#Exchange", BaseShape: "AllProperties" },
      ParentFolderIds: [{ __type: "DistinguishedFolderId:#Exchange", Id: "calendar" }],
      Traversal: "Shallow",
      // The JSON type is the server's class name, CalendarPageView, not the
      // EWS XML element name CalendarView (cf. IndexedPageView in FindPeople).
      Paging: {
        __type: "CalendarPageView:#Exchange",
        StartDate: start.toISOString(),
        EndDate: end.toISOString(),
        MaxEntriesReturned: MAX_ENTRIES,
      },
    },
  };
}

/** The action Outlook on the web itself uses for its calendar views. */
function getCalendarViewBody(start, end) {
  return {
    __type: "GetCalendarViewJsonRequest:#Exchange",
    Header: { __type: "JsonRequestHeaders:#Exchange", RequestServerVersion: "Exchange2013" },
    Body: {
      __type: "GetCalendarViewRequest:#Exchange",
      CalendarId: {
        __type: "TargetFolderId:#Exchange",
        BaseFolderId: { __type: "DistinguishedFolderId:#Exchange", Id: "calendar" },
      },
      RangeStart: start.toISOString(),
      RangeEnd: end.toISOString(),
    },
  };
}

/** Pull the RootFolder out of a FindItem response, or throw Exchange's error. */
function rootFolder(json) {
  const msg = json?.Body?.ResponseMessages?.Items?.[0];
  if (!msg) throw new Error("OWA FindItem returned no response message.");
  if (msg.ResponseClass && msg.ResponseClass !== "Success") {
    throw new Error(`OWA FindItem: ${msg.ResponseCode || msg.ResponseClass} ${msg.MessageText || ""}`.trim());
  }
  return msg.RootFolder || {};
}

function mailboxOf(x) {
  const m = x?.Mailbox || x;
  if (!m) return null;
  const email = m.EmailAddress && m.EmailAddress.includes("@") ? m.EmailAddress : "";
  const name = m.Name || "";
  return email || name ? { name, email } : null;
}

/**
 * Normalise one Exchange CalendarItem into a plain event.
 * @returns {null | {
 *   exchangeId: string, changeKey: string, subject: string, start: string,
 *   end: string, allDay: boolean, location: string, organizer: object|null,
 *   freeBusy: string, cancelled: boolean, sensitivity: string, preview: string,
 *   webLink: string
 * }}
 */
export function toEvent(item) {
  const exchangeId = item?.ItemId?.Id;
  if (!exchangeId || !item.Start || !item.End) return null;
  const location =
    typeof item.Location === "string" ? item.Location : item.Location?.DisplayName || "";
  return {
    exchangeId,
    changeKey: item.ItemId.ChangeKey || "",
    subject: item.Subject || "",
    start: item.Start,
    end: item.End,
    allDay: !!item.IsAllDayEvent,
    location,
    organizer: mailboxOf(item.Organizer),
    freeBusy: item.LegacyFreeBusyStatus || item.FreeBusyType || "",
    cancelled: !!item.IsCancelled,
    sensitivity: item.Sensitivity || "",
    preview: item.Preview || "",
    webLink: item.WebClientReadFormQueryString || "",
  };
}

/**
 * Fetch every event (occurrences expanded) in [start, end) for one account.
 * @returns {Promise<{events: ReturnType<typeof toEvent>[], complete: boolean}>}
 */
export async function fetchCalendarView(account, start, end) {
  let items;
  let complete;
  try {
    const { json } = await owaServiceCall(
      account,
      "FindItem",
      calendarViewBody(start, end),
      "FindItem CalendarView"
    );
    const folder = rootFolder(json);
    items = folder.Items || [];
    // Exchange says whether the window was cut short by MaxEntriesReturned.
    complete = folder.IncludesLastItemInRange !== false;
  } catch (err) {
    // A server that rejects the FindItem shape answers 500; try OWA's own action.
    if (err.status !== 500) throw err;
    console.warn("[Directorium] FindItem CalendarView rejected; trying GetCalendarView.");
    const { json } = await owaServiceCall(
      account,
      "GetCalendarView",
      getCalendarViewBody(start, end),
      "GetCalendarView"
    );
    const body = json?.Body || json;
    if (body.ResponseClass && body.ResponseClass !== "Success") {
      throw new Error(`OWA GetCalendarView: ${body.ResponseCode || body.ResponseClass} ${body.MessageText || ""}`.trim());
    }
    items = body.Items || body.CalendarItems || [];
    if (!Array.isArray(items)) throw new Error("OWA GetCalendarView returned no item list.");
    complete = true;
  }
  const events = items.map(toEvent).filter(Boolean);
  if (!complete) {
    console.warn(
      `[Directorium] Calendar view for "${account.label}" truncated at ${events.length} events.`
    );
  }
  console.debug(`[Directorium] Fetched ${events.length} calendar events for "${account.label}"`);
  return { events, complete };
}
