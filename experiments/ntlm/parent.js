/* globals ExtensionAPI, Cc, Ci, Services */
"use strict";

// WebExtensions can answer a login request with a username and password, but not
// with a Windows domain, so "DOMAIN\user" logins need this.

this.ntlm = class extends ExtensionAPI {
  getAPI() {
    return {
      ntlm: {
        async setLogin(url, domain, username, password) {
          const uri = Services.io.newURI(url);
          Cc["@mozilla.org/network/http-auth-manager;1"]
            .getService(Ci.nsIHttpAuthManager)
            .setAuthIdentity(
              "https",
              uri.asciiHost,
              uri.port === -1 ? 443 : uri.port,
              "ntlm",
              "", // NTLM has no realm
              "", // valid for the whole server
              domain,
              username,
              password
            );
        },
      },
    };
  }
};
