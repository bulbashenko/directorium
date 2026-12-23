# Privacy Policy — Directorium for Exchange

_Last updated: 2026-12-23_

Directorium is a Thunderbird add-on that connects **directly** to your own
Microsoft Exchange / Office 365 (or on-premise Exchange) server to provide the
Global Address List (GAL), your contacts and your calendar. Your privacy model
is simple:

## What Directorium does NOT do
- It does **not** collect, transmit, or share any of your data with the
  developer or any third party.
- It contains **no analytics, no telemetry, and no tracking**.
- It uses **no servers of its own.** There is no backend.

## What data Directorium handles, and where it stays
All of the following is stored **only** in Thunderbird's local extension
storage on your own device, and is never sent anywhere except your own
Exchange / Microsoft 365 server and Microsoft's sign-in endpoints:

- **Connection settings** you enter (server URL, account type, email).
- **Credentials**: for Basic auth (on-premise), the username/password you enter
  are stored locally and sent only to your Exchange server.
- **Access token**: in "OWA web login" mode, Directorium reuses the OAuth
  bearer token that your own signed-in Outlook-on-the-web session already uses.
  This is *your* token, for *your* access to *your* directory. It is read from
  your local browser session, kept in local extension storage, and sent only
  back to your Microsoft 365 server to look up directory entries.
- **Directory / contact results** returned by your server are shown in
  Thunderbird and, for the contacts sync, saved into a local Thunderbird
  address book on your device.
- **Calendar events** (in OWA web login mode) are read from your server and
  cached in a local, read-only Thunderbird calendar on your device. Nothing is
  written back to your server.
- **Messages you send** (only if you enable *Sending mail*, and only from the
  addresses you choose): read from Thunderbird's local Outbox, sent to your
  Microsoft 365 server, and removed from the Outbox once it accepted them.
  Directorium does not read your other messages.

## Network connections
Directorium communicates only with:
- your Exchange / Microsoft 365 server (e.g. `outlook.office365.com`, or your
  organisation's server), and
- Microsoft's sign-in endpoints (`login.microsoftonline.com`)
for authentication, directory, contact and calendar lookups, and sending mail if
you enabled it.

## Permissions
Each requested permission is used solely to deliver the features above
(directory provider, reusing your session token, opening the sign-in tab,
background token refresh, OAuth). Access to compose windows, messages, accounts
and notifications is optional: it is requested only when you enable *Sending
mail*. The calendar uses a Thunderbird *Experiment*
API (bundled, open source) because Thunderbird has no built-in calendar API for
add-ons yet. Details are in the README and the source code.

## Source code
Directorium is open source: <https://github.com/bulbashenko/directorium>

## Contact
Questions: open an issue at the repository above.
