# Directorium

A **free** Thunderbird add-on that brings the Microsoft Exchange / Office 365
**Global Address List (GAL)** and your **personal contacts** into Thunderbird —
**even on locked-down tenants** where third-party apps are blocked.

A free alternative to the paid **Owl for Exchange**, focused on the directory.

**Install from [addons.thunderbird.net](https://addons.thunderbird.net/thunderbird/addon/directorium/)**
· 📖 **New here? Read the [User Guide](GUIDE.md).**

> *directorium* (Latin): a directory or guide — also the Church's liturgical
> Ordo. Fitting for an address directory and a calendar.

## Why it exists

Thunderbird 145+ added native Exchange **email** for free — but **not** the
address book / GAL, and it isn't on the near-term roadmap. Directorium fills
that gap, and goes further: it works on tenants whose Conditional Access blocks
device-code and third-party EWS OAuth apps (where most free tools fail).

## Features

- **GAL search** — type a name in any recipient field or search the
  organization's address book; results come live from Exchange. Each book is
  **named after the organization** it belongs to (e.g. `contoso.com`), not a
  generic "Exchange GAL", and you can rename it.
- **Multiple accounts** — sign into more than one mailbox (e.g. work + a second
  tenant) and each gets its **own named GAL** that coexist side by side.
- **Personal contacts sync** — one-way copy of your Exchange Contacts folder
  into a normal, browsable Thunderbird address book ("Contacts — &lt;your org&gt;").
- **Calendar (read-only)** — each account's Exchange calendar appears in
  Thunderbird as "Calendar — &lt;your org&gt;" (30 days back, 180 ahead,
  refreshed every 15 minutes). OWA web login mode.
- **Sending mail without SMTP** *(optional)* — for tenants where SMTP is
  disabled: messages written in Thunderbird go out through the same Outlook on
  the web channel. OWA web login mode.
- **Three ways to connect:**
  - **OWA web login** *(recommended for Office 365, works like Owl)* — sign in
    to webmail once; Directorium reuses the first-party token your Outlook tab
    already uses. **No admin approval, no app registration**, and it passes the
    Conditional Access policies that block other tools.
  - **EWS + OAuth** (device code or your own Azure app) — for lenient tenants.
  - **Basic auth** — for on-premise Exchange. *NTLM (Windows domain login) is
    available as an experimental mode.*
- **Background token auto-refresh** — once signed in (OWA mode), the token is
  refreshed out of sight; a sign-in tab opens only when Microsoft asks you to
  sign in again.

## Install

**Recommended:** install the signed add-on from
[addons.thunderbird.net](https://addons.thunderbird.net/thunderbird/addon/directorium/)
— in Thunderbird, **Tools → Add-ons and Themes**, search for *Directorium*, or
open that page and click **Add to Thunderbird**. It updates automatically.

Requires Thunderbird 128 to 164.

### From source (development)

1. **Tools → Developer Tools → Debug Add-ons** → **Load Temporary Add-on…**
2. Pick `manifest.json` in this folder.
3. Open **Directorium settings** (Add-ons Manager → Directorium → Options).

A packaged (unsigned) `.xpi` is also attached to each
[GitHub Release](https://github.com/bulbashenko/directorium/releases).

## Configure (Office 365, locked tenant — the Owl-style path)

1. Account type → **OWA web login**.
2. Click **Add account (sign in)**, complete the normal Microsoft login and
   wait for the mailbox to load. The tab then closes by itself.
3. **Refresh status** should show the account with a live token.
4. Search the address book named after your organization, and/or click
   **Sync contacts**. To add another mailbox, click **Add account (sign in)** again.

## How it works

```
You sign in to Outlook on the web (first-party login → passes Conditional Access)
        │
        ▼
webRequest captures the Bearer token from the page's own API calls
        │
        ▼
Directorium calls Outlook's own people API (/owa/service.svc FindPeople)
        │
        ├──► GAL search   → addressBooks.provider results (vCard)
        ├──► Contacts sync → a real local address book
        ├──► Sending mail  → CreateItem with the MIME Thunderbird built (optional)
        └──► Calendar      → FindItem CalendarView → read-only calendar
                             (bundled Thunderbird calendar Experiment API)
```

The token is your own, used for your own directory access, and never leaves your
machine. See [src/owa/owaClient.js](src/owa/owaClient.js).

| File | Role |
|------|------|
| `src/background.js` | GAL provider, OWA token capture (`webRequest`), auto-refresh, RPC |
| `src/owa/owaClient.js` | OWA token reuse + FindPeople (GAL + personal contacts) |
| `src/ews/` | EWS SOAP backend (ResolveNames / FindPeople) for OAuth/Basic modes |
| `src/auth/` | OAuth device-code and interactive (PKCE) flows |
| `src/contacts/` | EWS/persona → vCard mapping, personal contacts sync |
| `src/calendar/` | OWA CalendarView → iCalendar, read-only calendar sync |
| `src/mail/` | Sending through OWA instead of SMTP (Outbox → `CreateItem`) |
| `experiments/calendar/` | Thunderbird calendar Experiment API, vendored unchanged from [thunderbird/webext-experiments](https://github.com/thunderbird/webext-experiments/tree/main/calendar) |
| `experiments/ntlm/` | Hands an NTLM domain login to Thunderbird's network stack (experimental) |
| `experiments/hiddenBrowser/` | Loads the mailbox out of sight to renew the token (Thunderbird can't hide tabs) |
| `src/options/` | Settings + diagnostics UI |

## Roadmap

- [x] GAL search
- [x] Personal contacts sync (one-way)
- [ ] Two-way contact sync (push local edits)
- [x] **Calendar**, read-only (via a Thunderbird Experiment API + calendar provider)
- [ ] Two-way calendar (create/edit events, answer invitations)

> *Reading* mail is out of scope — Thunderbird 145+ does Exchange email
> natively, and a WebExtension can't provide a mail account anyway.

## Security

Directorium stores its captured token only in the extension's local storage on
your device. It talks only to your Exchange/Office 365 server and Microsoft
login endpoints. No telemetry, no third-party servers.

## License

[MPL-2.0](LICENSE).
