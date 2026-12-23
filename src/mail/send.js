// Send mail through Exchange instead of SMTP, for the identities the user chose.
//
// A WebExtension can't be an outgoing server, so we take over at the Send button:
//
//   1. onBeforeSend cancels the normal (SMTP) send of a routed identity.
//   2. The same compose window is told to "send later": Thunderbird builds the
//      final MIME (attachments, inline images, signatures, reply flags) and puts
//      it in the Outbox.
//   3. We submit that MIME through OWA and delete it from the Outbox only once
//      Exchange confirmed it. On any failure it stays there, to be retried.
//
// The permissions this needs are optional, so users who don't use it never grant
// access to their mail.

import { getAccounts, getSendRoutes } from "../lib/storage.js";
import { prepareMime } from "./mime.js";
import { sendMime } from "./owaMail.js";

const NOTIFICATION_ID = "directorium-send-failed";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/** Compose tabs we are moving to the Outbox ourselves right now. */
const queueing = new Set();
/** Message-IDs being submitted, so a retry can't send the same one twice. */
const inFlight = new Set();

let listening = false;

/**
 * Attach the listeners, if the permissions were granted. Called once at startup:
 * the add-on is reloaded after a grant (see restartForPermissions).
 */
export function registerMailSending() {
  if (!messenger.compose?.onBeforeSend) return;
  messenger.compose.onBeforeSend.addListener(onBeforeSend);
  messenger.notifications?.onClicked.addListener((id) => {
    if (id === NOTIFICATION_ID) sendOutbox().catch((e) => notifyFailure("", e));
  });
  listening = true;
}

async function accountForIdentity(identityId) {
  const accountId = (await getSendRoutes())[identityId];
  if (!accountId) return null;
  return (await getAccounts()).find((a) => a.id === accountId) || null;
}

async function onBeforeSend(tab, details) {
  // Never throw here: Thunderbird would leave the compose window locked.
  try {
    if (queueing.has(tab.id)) return {}; // our own "send later" below
    const account = await accountForIdentity(details.identityId);
    if (!account) return {};
    keepAlive(sendFromCompose(tab.id, account, details.subject));
    return { cancel: true };
  } catch (err) {
    console.error("[Directorium] onBeforeSend failed:", err);
    return {};
  }
}

/** MV3 suspends an idle background; hold it awake while a message is sent. */
async function keepAlive(promise) {
  const timer = setInterval(() => messenger.runtime.getPlatformInfo(), 10_000);
  try {
    return await promise;
  } finally {
    clearInterval(timer);
  }
}

async function sendFromCompose(tabId, account, subject) {
  let queued;
  queueing.add(tabId);
  try {
    queued = await moveToOutbox(tabId);
  } catch (err) {
    // Usually the user backing out (e.g. of the "no subject" prompt). The
    // compose window is still open and Thunderbird has shown any error itself.
    console.warn("[Directorium] Message was not queued:", err.message);
    return;
  } finally {
    queueing.delete(tabId);
  }
  try {
    const message = queued.messages?.[0];
    if (!message) throw new Error("the message was not found in the Outbox.");
    await submit(message, account);
  } catch (err) {
    await notifyFailure(subject, err);
  }
}

async function moveToOutbox(tabId) {
  for (let attempt = 0; ; attempt++) {
    // The window needs a moment to unlock after the cancelled send.
    await sleep(100);
    try {
      return await messenger.compose.sendMessage(tabId, { mode: "sendLater" });
    } catch (err) {
      if (attempt >= 20 || !/not ready/i.test(err.message)) throw err;
    }
  }
}

/**
 * Submit one Outbox message and remove it once Exchange accepted it.
 * @param {object} [account]  defaults to the route of the message's identity
 * @returns {Promise<boolean>} false if the message isn't ours to send
 */
async function submit(message, account) {
  const key = message.headerMessageId;
  if (inFlight.has(key)) return false;
  inFlight.add(key);
  try {
    const raw = await messenger.messages.getRaw(message.id, { data_format: "BinaryString" });
    const { mime, local } = prepareMime(raw);
    account ||= await accountForIdentity(local["x-identity-key"]);
    if (!account) return false;

    await sendMime(account, mime, await bccOf(message, local));
    console.debug(`[Directorium] Message sent through "${account.label}".`);

    try {
      // Permanently. The options object that replaced this boolean isn't
      // understood by Thunderbird 128.
      await messenger.messages.delete([message.id], true);
    } catch (err) {
      const e = new Error(
        `Exchange sent it, but it could not be removed from the Outbox (${err.message}). Delete it there yourself; sending it again would duplicate it.`
      );
      e.alreadySent = true;
      throw e;
    }
    return true;
  } finally {
    inFlight.delete(key);
  }
}

async function bccOf(message, local) {
  const bcc = [];
  for (const entry of message.bccList || []) {
    bcc.push(...(await messenger.messengerUtilities.parseMailboxString(entry)));
  }
  const valid = bcc.filter((r) => r.email);
  if (local.bcc && (!valid.length || valid.length !== bcc.length)) {
    throw new Error("the Bcc recipients could not be read.");
  }
  return valid;
}

/**
 * Send every Outbox message whose identity is routed through Exchange.
 * @returns {Promise<{sent: number, failed: string[]}>}
 */
export function sendOutbox() {
  return keepAlive(
    (async () => {
      if (!listening) throw new Error("Sending through Exchange is not enabled.");
      const failed = [];
      let sent = 0;
      for (const folder of await messenger.folders.query({ specialUse: ["outbox"] })) {
        let page = await messenger.messages.query({ folderId: folder.id });
        const messages = [...page.messages];
        while (page.id) {
          page = await messenger.messages.continueList(page.id);
          messages.push(...page.messages);
        }
        for (const message of messages) {
          try {
            if (await submit(message)) sent++;
          } catch (err) {
            failed.push(`“${message.subject}”: ${err.message}`);
            await notifyFailure(message.subject, err);
          }
        }
      }
      return { sent, failed };
    })()
  );
}

async function notifyFailure(subject, err) {
  console.error(`[Directorium] Sending through Exchange failed:`, err);
  // A dropped connection or a server fault doesn't tell whether Exchange had
  // already taken the message, so a blind retry could send it twice.
  const uncertain = err instanceof TypeError || err.status >= 500;
  const advice = err.alreadySent
    ? ""
    : "\n" +
      (uncertain ? "Check Sent Items in Outlook before retrying. " : "") +
      "The message is in the Outbox. Click to retry.";
  await messenger.notifications
    .create(err.alreadySent ? undefined : NOTIFICATION_ID, {
      type: "basic",
      iconUrl: messenger.runtime.getURL("icons/directorium-96.svg"),
      title: err.alreadySent ? "Message sent, but still in the Outbox" : "Message not sent through Exchange",
      message: (subject ? `“${subject}”: ` : "") + err.message + advice,
    })
    .catch((e) => console.warn("[Directorium] notification failed:", e));
}
