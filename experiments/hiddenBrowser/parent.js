/* globals ExtensionAPI, ExtensionCommon, ExtensionUtils, Services, ChromeUtils */
"use strict";

// Thunderbird can't hide a tab, so the page that renews the sign-in token is
// loaded in a windowless browser instead. It shares cookies with normal tabs and
// runs in an ordinary sandboxed web content process.

this.hiddenBrowser = class extends ExtensionAPI {
  getAPI(context) {
    const pages = new Map(); // id → { browser, release }
    let nextId = 1;

    const close = (id) => {
      pages.get(id)?.release();
      pages.delete(id);
    };
    // Also covers the background being suspended and the add-on being disabled.
    context.callOnClose({ close: () => [...pages.keys()].forEach(close) });

    return {
      hiddenBrowser: {
        async open(url) {
          const { HiddenBrowserManager } = ChromeUtils.importESModule(
            "resource://gre/modules/HiddenFrame.sys.mjs"
          );
          const id = nextId++;
          await new Promise((resolve, reject) => {
            HiddenBrowserManager.withHiddenBrowser(async (browser) => {
              if (context.unloaded) return;
              const released = new Promise((release) => pages.set(id, { browser, release }));
              browser.loadURI(Services.io.newURI(url), {
                triggeringPrincipal: Services.scriptSecurityManager.createNullPrincipal({}),
              });
              resolve();
              await released;
            }).catch(reject);
          });
          return id;
        },
        async getUrl(id) {
          return pages.get(id)?.browser.currentURI?.spec ?? null;
        },
        async close(id) {
          close(id);
        },
      },
    };
  }
};
