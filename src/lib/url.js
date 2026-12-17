// Every server Directorium talks to receives credentials (a Basic password or a
// Bearer token) or directory data, so it must be reached over TLS. These helpers
// upgrade a plain http:// address to https:// and refuse any other scheme, so
// nothing is ever sent unencrypted, whatever URL the user typed or an older
// version stored.

/**
 * Parse a user- or server-supplied endpoint as an https URL.
 * A missing scheme is taken as https, http:// is upgraded to https://, and any
 * other scheme (ftp:, ws:, file:, …) is refused.
 * @param {string} value
 * @param {string} [what]  name of the setting, for error messages
 * @returns {URL}
 */
export function toHttpsUrl(value, what = "URL") {
  const raw = String(value ?? "").trim();
  if (!raw) throw new Error(`${what} is not set.`);
  let url;
  try {
    url = new URL(/^[a-z][a-z0-9+.-]*:\/\//i.test(raw) ? raw : `https://${raw}`);
  } catch {
    throw new Error(`${what} "${raw}" is not a valid URL.`);
  }
  if (url.protocol === "http:") url.protocol = "https:";
  if (url.protocol !== "https:") {
    throw new Error(`${what} must use https:// — "${url.protocol}" connections are not allowed.`);
  }
  return url;
}

/** An EWS (or other endpoint) URL as an https:// string. */
export function httpsUrl(value, what) {
  return toHttpsUrl(value, what).href;
}

/** The https:// origin of an OWA address (path, query and trailing slash dropped). */
export function httpsOrigin(value, what) {
  return toHttpsUrl(value, what).origin;
}
