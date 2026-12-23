// EXPERIMENTAL: NTLM (Windows domain) authentication for on-premise Exchange.
//
// NTLM authenticates a connection through a three-step handshake, which a script
// can't drive itself, but Thunderbird's network stack can. We hand it the login
// (experiments/ntlm) before each request. If it still has to ask for one, the
// login was refused: onAuthRequired then stops the request, so that Thunderbird
// shows no password prompt.

/** Endpoint of the requests we make. */
let endpoint = null;
/** Why the last request was stopped; fetch() itself only says "NetworkError". */
let failure = null;
let listening = false;

function onAuthRequired(details) {
  const ours = details.originUrl?.startsWith(messenger.runtime.getURL(""));
  if (!ours || details.isProxy || details.url !== endpoint) return {};
  failure = new Error(
    details.scheme?.toLowerCase() === "ntlm"
      ? "The server rejected the NTLM login. Check the username (DOMAIN\\user) and password. If they are correct, the server may require Extended Protection, which may not be supported on your system."
      : `The server does not offer NTLM (it asked for "${details.scheme}"). Try the username / password account type.`
  );
  return { cancel: true };
}

/** "DOMAIN\user" → its parts; "user@domain" and plain names have no domain part. */
function splitLogin(login) {
  const i = login.indexOf("\\");
  return i < 0 ? ["", login] : [login.slice(0, i), login.slice(i + 1)];
}

/**
 * fetch() with an NTLM login.
 * @param {string} url  https EWS endpoint
 * @param {RequestInit} options
 * @param {{username: string, password: string}} login
 */
export async function ntlmFetch(url, options, { username, password }) {
  if (!username) throw new Error("NTLM selected but no username is configured.");
  const { href, hostname } = new URL(url);
  if (!(await messenger.permissions.contains({ origins: [`https://${hostname}/*`] }))) {
    throw new Error(`Directorium has no access to ${hostname} yet. Click Save in its settings to allow it.`);
  }
  if (!listening) {
    messenger.webRequest.onAuthRequired.addListener(
      onAuthRequired,
      { urls: ["https://*/*"] },
      ["blocking"]
    );
    listening = true;
  }
  await messenger.ntlm.setLogin(href, ...splitLogin(username), password);
  endpoint = href;
  failure = null;
  try {
    // Without credentials: "include", authentication challenges are ignored.
    return await fetch(href, { ...options, credentials: "include" });
  } catch (err) {
    throw failure || err;
  }
}
