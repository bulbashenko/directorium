import {
  getConfig,
  setConfig,
  getAccounts,
  getSendRoutes,
  setSendRoute,
  DEFAULT_CONFIG,
} from "../lib/storage.js";
import { discoverEwsUrl } from "../autodiscover/autodiscover.js";
import { httpsUrl, httpsOrigin } from "../lib/url.js";

const $ = (id) => document.getElementById(id);

const fields = [
  "authMode",
  "ewsUrl",
  "owaUrl",
  "exchangeVersion",
  "addressBookName",
  "clientId",
  "tenant",
  "scopes",
  "username",
  "password",
  "email",
];

function setMsg(text, kind = "") {
  const el = $("msg");
  el.textContent = text;
  el.className = `msg ${kind}`;
}

function applyAuthModeVisibility() {
  const mode = $("authMode").value;
  const isEwsOauth = mode === "oauth" || mode === "oauth-interactive";
  const isOwa = mode === "owa";
  const isBasic = mode === "basic" || mode === "ntlm";
  const needsOwnApp = mode === "oauth-interactive";

  $("oauthSection").classList.toggle("hidden", !isEwsOauth);
  $("owaSection").classList.toggle("hidden", !isOwa);
  $("basicSection").classList.toggle("hidden", !isBasic);
  $("redirectBox").classList.toggle("hidden", !needsOwnApp);
  // In OWA mode the address-book names come from the accounts, not this field.
  $("addressBookNameRow").classList.toggle("hidden", isOwa);
  if (needsOwnApp) showRedirectUrl();
  if (isOwa) renderAccounts();
}

// ---------------------------------------------------------------------------
// OWA accounts list (one address book per signed-in mailbox)
// ---------------------------------------------------------------------------
function fmtTimeLeft(s) {
  if (s == null) return "unknown expiry";
  if (s <= 0) return "expired";
  return `${Math.floor(s / 3600)}h ${Math.floor((s % 3600) / 60)}m left`;
}

async function renderAccounts() {
  renderSendRoutes().catch((err) => console.warn("[Directorium] send routes:", err));
  const box = $("accountList");
  if (!box) return;
  let accounts = [];
  let statusById = {};
  try {
    const listResp = await messenger.runtime.sendMessage({ type: "listAccounts" });
    if (listResp.ok) accounts = listResp.result.accounts || [];
    const statResp = await messenger.runtime.sendMessage({ type: "owaTokenStatus" });
    if (statResp.ok) {
      for (const s of statResp.result.accounts || []) statusById[s.id] = s;
    }
  } catch (_) {/* ignore */}

  box.textContent = "";
  if (!accounts.length) {
    const empty = document.createElement("p");
    empty.style.cssText = "color:var(--muted);font-size:13px";
    empty.textContent = "No accounts yet. Click “Add account (sign in)” above.";
    box.appendChild(empty);
    return;
  }

  for (const acct of accounts) {
    const st = statusById[acct.id] || {};
    const row = document.createElement("div");
    row.className = "account-row";

    const name = document.createElement("input");
    name.type = "text";
    name.value = acct.label;
    name.title = "Address book name";
    name.className = "account-name";

    const status = document.createElement("span");
    status.className = "account-status";
    const who = acct.email || acct.anchor || "";
    status.textContent = st.hasToken
      ? `● ${who} — token OK, ${fmtTimeLeft(st.expiresInSeconds)}`
      : `○ ${who} — no token (sign in)`;
    status.style.color = st.hasToken ? "var(--ok)" : "var(--err)";

    const rename = document.createElement("button");
    rename.type = "button";
    rename.textContent = "Rename";
    rename.addEventListener("click", async () => {
      const resp = await messenger.runtime.sendMessage({
        type: "renameAccount", id: acct.id, label: name.value.trim(),
      });
      setMsg(resp.ok
        ? "Renamed. Restart Thunderbird to see the new address-book name."
        : `Rename failed: ${resp.error}`, resp.ok ? "ok" : "err");
    });

    const sync = document.createElement("button");
    sync.type = "button";
    sync.textContent = "Sync contacts";
    sync.addEventListener("click", () => syncContacts(acct.id));

    const syncCal = document.createElement("button");
    syncCal.type = "button";
    syncCal.textContent = "Sync calendar";
    syncCal.addEventListener("click", () => syncCalendar(acct.id));

    const remove = document.createElement("button");
    remove.type = "button";
    remove.textContent = "Remove";
    remove.addEventListener("click", async () => {
      const resp = await messenger.runtime.sendMessage({ type: "removeAccount", id: acct.id });
      if (resp.ok) {
        setMsg(`Removed “${acct.label}”.`, "ok");
        renderAccounts();
      } else {
        setMsg(`Remove failed: ${resp.error}`, "err");
      }
    });

    const top = document.createElement("div");
    top.className = "row";
    top.append(name, rename);
    const actions = document.createElement("div");
    actions.className = "row";
    actions.append(sync, syncCal, remove);

    row.append(top, status, actions);
    box.appendChild(row);
  }
}

// ---------------------------------------------------------------------------
// Sending mail: one row per Thunderbird identity
// ---------------------------------------------------------------------------
const SEND_PERMISSIONS = {
  permissions: messenger.runtime
    .getManifest()
    .optional_permissions.filter((p) => !p.includes("://")),
};

async function renderSendRoutes() {
  const enabled = await messenger.permissions.contains(SEND_PERMISSIONS);
  $("enableSendBtn").classList.toggle("hidden", enabled);
  $("sendOutboxBtn").classList.toggle("hidden", !enabled);
  const rows = [];
  if (enabled) {
    const accounts = await getAccounts();
    const routes = await getSendRoutes();
    for (const identity of await messenger.identities.list()) {
      const row = document.createElement("label");
      row.className = "send-route";
      const name = document.createElement("span");
      name.textContent = identity.email;
      const select = document.createElement("select");
      select.add(new Option("Normal (SMTP)", ""));
      for (const a of accounts) {
        select.add(new Option(`Exchange — ${a.email || a.label}`, a.id));
      }
      select.value = routes[identity.id] || "";
      select.addEventListener("change", async () => {
        await setSendRoute(identity.id, select.value || null);
        setMsg(
          select.value
            ? `${identity.email} now sends through Exchange.`
            : `${identity.email} now sends normally (SMTP).`,
          "ok"
        );
      });
      row.append(name, select);
      rows.push(row);
    }
    if (!rows.length) {
      rows.push("Add a mail account to Thunderbird first: messages are written from its identity.");
    }
  }
  $("sendRoutes").replaceChildren(...rows);
}

async function enableSending() {
  try {
    // Must come first: the prompt is only allowed directly from a click.
    if (!(await messenger.permissions.request(SEND_PERMISSIONS))) {
      setMsg("Sending was not enabled: the permissions were declined.", "err");
      return;
    }
    // Thunderbird wires up message access only while an add-on starts, so the
    // new permissions work fully only after a restart of the add-on.
    setMsg("Enabled. Reopening the settings…", "ok");
    const tab = await messenger.tabs.getCurrent();
    // Not awaited: this page is closed before a reply could arrive.
    messenger.runtime.sendMessage({ type: "restartForPermissions", tabId: tab?.id }).catch(() => {});
  } catch (err) {
    setMsg(`Could not enable sending: ${err.message}`, "err");
  }
}

async function sendOutbox() {
  $("sendOutboxBtn").disabled = true;
  setMsg("Sending…");
  try {
    const resp = await messenger.runtime.sendMessage({ type: "sendOutbox" });
    if (!resp.ok) throw new Error(resp.error);
    const { sent, failed } = resp.result;
    if (failed.length) throw new Error(failed.join("; "));
    setMsg(sent ? `✓ Sent ${sent} message(s).` : "Nothing to send for the chosen identities.", "ok");
  } catch (err) {
    setMsg(`Sending failed: ${err.message}`, "err");
  } finally {
    $("sendOutboxBtn").disabled = false;
  }
}

async function showRedirectUrl() {
  try {
    const resp = await messenger.runtime.sendMessage({ type: "getRedirectUrl" });
    if (resp.ok) $("redirectUrl").textContent = resp.result.redirectUrl;
  } catch (_) {/* ignore */}
}

async function load() {
  const cfg = await getConfig();
  for (const id of fields) {
    if ($(id)) $(id).value = cfg[id] ?? "";
  }
  applyAuthModeVisibility();
}

// Server addresses that receive credentials or tokens: stored as https only.
// http:// is upgraded (and shown upgraded in the form); other schemes are refused.
const httpsFields = {
  ewsUrl: (v) => httpsUrl(v, "EWS URL"),
  owaUrl: (v) => httpsOrigin(v, "OWA URL"),
};

/** Save the form. Throws (without saving) if a server URL is not usable over https. */
async function save() {
  const patch = {};
  for (const id of fields) {
    if ($(id)) patch[id] = $(id).value.trim();
  }
  let upgraded = false;
  for (const [id, toHttps] of Object.entries(httpsFields)) {
    if (!patch[id]) {
      patch[id] = DEFAULT_CONFIG[id];
      continue;
    }
    upgraded ||= /^http:\/\//i.test(patch[id]);
    patch[id] = toHttps(patch[id]);
  }
  for (const id of Object.keys(httpsFields)) {
    if ($(id)) $(id).value = patch[id];
  }
  await setConfig(patch);
  setMsg(
    (upgraded ? "Saved — http:// was changed to https://, the only scheme Directorium uses. " : "Saved. ") +
      "(Address-book name changes apply after restarting Thunderbird.)",
    "ok"
  );
}

/**
 * NTLM needs access to the Exchange server's address. Must be called first in a
 * click handler: the permission prompt is only allowed directly from a click.
 */
async function requestNtlmHost() {
  if ($("authMode").value !== "ntlm") return;
  const { hostname } = new URL(httpsUrl($("ewsUrl").value, "EWS URL"));
  if (!(await messenger.permissions.request({ origins: [`https://${hostname}/*`] }))) {
    throw new Error(`access to ${hostname} was declined.`);
  }
}

async function saveClicked() {
  try {
    await requestNtlmHost();
    await save();
  } catch (err) {
    setMsg(`Not saved: ${err.message}`, "err");
  }
}

// ---------------------------------------------------------------------------
// Autodiscover
// ---------------------------------------------------------------------------
async function autoDiscover() {
  const email = $("email").value.trim();
  if (!email || !email.includes("@")) {
    setMsg("Enter your email address first.", "err");
    return;
  }

  $("discoverBtn").disabled = true;
  setMsg("Detecting server…");

  try {
    const domain = email.split("@")[1];

    // Request optional host permissions for the target domain so the extension
    // can reach autodiscover.{domain} (already covered for outlook.office365.com).
    const extraOrigins = [
      `https://autodiscover.${domain}/*`,
      `https://${domain}/*`,
    ];
    try {
      await browser.permissions.request({ origins: extraOrigins });
    } catch (_) {
      // User denied or API unavailable — proceed anyway; O365 path needs no
      // extra permission and is already covered by host_permissions.
    }

    const { ewsUrl, method } = await discoverEwsUrl(email);

    $("ewsUrl").value = ewsUrl;

    // Auto-set auth mode based on which path found the URL.
    if (method === "autodiscover-v2-o365" || ewsUrl.includes("office365.com")) {
      $("authMode").value = "oauth";
    } else {
      if ($("authMode").value !== "ntlm") $("authMode").value = "basic";
      // Pre-fill username with the full email (works for UPN-style logins).
      if (!$("username").value) $("username").value = email;
    }
    applyAuthModeVisibility();

    await save();
    setMsg(`✓ Found: ${ewsUrl}`, "ok");
  } catch (err) {
    setMsg(`Auto-detect failed: ${err.message}`, "err");
  } finally {
    $("discoverBtn").disabled = false;
  }
}

// ---------------------------------------------------------------------------
// Sign in (OAuth device code)
// ---------------------------------------------------------------------------
async function signIn() {
  setMsg("");
  $("signInBtn").disabled = true;
  try {
    await save();

    const mode = $("authMode").value;
    if (mode === "oauth-interactive") {
      // One await — the browser sign-in window/tab handles everything.
      setMsg("Opening Microsoft sign-in…");
      const resp = await messenger.runtime.sendMessage({ type: "startInteractiveSignIn" });
      if (!resp.ok) throw new Error(resp.error);
      setMsg("✓ Signed in successfully.", "ok");
      $("signInBtn").disabled = false;
      return;
    }

    // Device code flow.
    const resp = await messenger.runtime.sendMessage({ type: "startSignIn" });
    if (!resp.ok) throw new Error(resp.error);

    const { userCode, verificationUri } = resp.result;
    $("deviceCode").textContent = userCode;
    const link = $("deviceUri");
    link.href = verificationUri;
    link.textContent = verificationUri;
    $("deviceBox").classList.remove("hidden");
    $("signInStatus").textContent = "Waiting for you to sign in…";
  } catch (err) {
    setMsg(`Sign-in failed: ${err.message}`, "err");
    $("signInBtn").disabled = false;
  }
}

// Background notifies us when polling resolves.
messenger.runtime.onMessage.addListener((msg) => {
  if (msg?.type !== "signInComplete") return;
  $("signInBtn").disabled = false;
  if (msg.ok) {
    $("signInStatus").textContent = "✓ Signed in. GAL is ready.";
    setMsg("Signed in successfully.", "ok");
  } else {
    $("signInStatus").textContent = `✗ ${msg.error}`;
    setMsg(`Sign-in failed: ${msg.error}`, "err");
  }
});

// ---------------------------------------------------------------------------
// Test & sync
// ---------------------------------------------------------------------------
async function owaSignIn() {
  setMsg("");
  $("owaSignInBtn").disabled = true;
  setMsg("Opening webmail sign-in… complete the login in the new tab.");
  try {
    await save();
    const resp = await messenger.runtime.sendMessage({ type: "startOwaSignIn" });
    if (!resp.ok) throw new Error(resp.error);
    const label = resp.result?.account?.label;
    setMsg(
      `✓ Signed in${label ? ` to “${label}”` : ""}. A new address book will appear (restart Thunderbird if it doesn't show immediately).`,
      "ok"
    );
    renderAccounts();
  } catch (err) {
    setMsg(`OWA sign-in failed: ${err.message}`, "err");
  } finally {
    $("owaSignInBtn").disabled = false;
  }
}

async function owaInspect() {
  $("owaInspectBtn").disabled = true;
  try {
    const resp = await messenger.runtime.sendMessage({ type: "owaTokenStatus" });
    if (!resp.ok) throw new Error(resp.error);
    const accounts = resp.result.accounts || [];
    await renderAccounts();
    const withToken = accounts.filter((a) => a.hasToken).length;
    if (accounts.length) {
      setMsg(`${withToken}/${accounts.length} account(s) have a live token. Auto-refreshes in the background.`, "ok");
    } else {
      setMsg("No accounts yet — click Add account (sign in).", "err");
    }
  } catch (err) {
    setMsg(`Status check failed: ${err.message}`, "err");
  } finally {
    $("owaInspectBtn").disabled = false;
  }
}

async function syncContacts(accountId) {
  setMsg("Syncing your personal contacts…");
  try {
    const resp = await messenger.runtime.sendMessage({ type: "syncPersonalContacts", accountId });
    if (!resp.ok) throw new Error(resp.error);
    setMsg(`✓ Synced ${resp.result.count} contacts into "${resp.result.bookName}".`, "ok");
  } catch (err) {
    setMsg(`Contacts sync failed: ${err.message}`, "err");
  }
}

async function syncCalendar(accountId) {
  setMsg("Syncing your calendar…");
  try {
    const resp = await messenger.runtime.sendMessage({ type: "syncCalendar", accountId });
    if (!resp.ok) throw new Error(resp.error);
    const results = resp.result.results || [];
    if (!results.length) throw new Error("No signed-in account to sync — sign in (OWA) first.");
    setMsg("✓ " + results
      .map((r) => `${r.count} events in "${r.calendarName}"`)
      .join("; ") + ".", "ok");
  } catch (err) {
    setMsg(`Calendar sync failed: ${err.message}`, "err");
  }
}

async function test() {
  setMsg("Testing…");
  try {
    await requestNtlmHost();
    await save();
    const resp = await messenger.runtime.sendMessage({ type: "testConnection" });
    if (!resp.ok) throw new Error(resp.error);
    setMsg("✓ Connection OK — GAL is reachable.", "ok");
  } catch (err) {
    setMsg(`Test failed: ${err.message}`, "err");
  }
}

async function syncFull() {
  setMsg("Syncing full GAL (this can take a while)…");
  try {
    const resp = await messenger.runtime.sendMessage({ type: "enumerateGal" });
    if (!resp.ok) throw new Error(resp.error);
    setMsg(`✓ Retrieved ${resp.result.count} directory entries.`, "ok");
  } catch (err) {
    setMsg(`Sync failed: ${err.message}`, "err");
  }
}

// ---------------------------------------------------------------------------
// Wire up
// ---------------------------------------------------------------------------
async function diagSearch() {
  const query = $("diagQuery").value.trim() || "a";
  $("diagBtn").disabled = true;
  $("diagResult").classList.add("hidden");
  setMsg("Searching…");

  try {
    await save();
    const resp = await messenger.runtime.sendMessage({ type: "searchGal", query });
    const result = $("diagResult");
    const summary = $("diagSummary");
    const xmlPre = $("diagXml");

    if (resp.ok) {
      summary.textContent = `✓ Got ${resp.result.count} contact(s) for "${query}".`;
      summary.style.color = resp.result.count > 0 ? "var(--ok)" : "var(--err)";
      if (resp.result.contacts?.length > 0) {
        summary.textContent += ` First: ${resp.result.contacts[0].DisplayName} <${resp.result.contacts[0].PrimaryEmail}>`;
      }
    } else {
      summary.textContent = `✗ Error: ${resp.error}`;
      summary.style.color = "var(--err)";
    }

    xmlPre.textContent = formatXml(resp.result?.rawXml || resp.rawXml || "(no XML)");
    result.classList.remove("hidden");
    setMsg("");
  } catch (err) {
    setMsg(`Diagnostics failed: ${err.message}`, "err");
  } finally {
    $("diagBtn").disabled = false;
  }
}

function formatXml(xml) {
  if (!xml || xml === "(no XML)") return xml;
  try {
    // Pretty-print by adding newlines after tags
    return xml
      .replace(/></g, ">\n<")
      .replace(/(<[^/][^>]*>)\n(<\/)/g, "$1$2")
      .slice(0, 8000);
  } catch {
    return xml.slice(0, 8000);
  }
}

$("authMode").addEventListener("change", applyAuthModeVisibility);
$("discoverBtn").addEventListener("click", autoDiscover);
$("saveBtn").addEventListener("click", saveClicked);
$("signInBtn").addEventListener("click", signIn);
$("owaSignInBtn").addEventListener("click", owaSignIn);
$("owaInspectBtn").addEventListener("click", owaInspect);
$("enableSendBtn").addEventListener("click", enableSending);
$("sendOutboxBtn").addEventListener("click", sendOutbox);
$("testBtn").addEventListener("click", test);
$("syncBtn").addEventListener("click", syncFull);
$("syncContactsBtn").addEventListener("click", () => syncContacts());
$("syncCalendarBtn").addEventListener("click", () => syncCalendar());
$("diagBtn").addEventListener("click", diagSearch);

$("ewsUrl").placeholder = DEFAULT_CONFIG.ewsUrl;
$("clientId").placeholder = DEFAULT_CONFIG.clientId;
$("scopes").placeholder = DEFAULT_CONFIG.scopes;

load();
