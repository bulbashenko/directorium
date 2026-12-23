# Directorium — User Guide

Directorium brings your Microsoft Exchange / Office 365 **Global Address List
(GAL)** and **personal contacts** into Thunderbird — including on locked-down
corporate/university tenants where other free tools fail.

- **GAL search** — start typing a name in any **To:/Cc:** field, or search your
  organization's address book, and matching colleagues appear with email,
  phone, job title, company and department. The book is **named after your
  organization** (e.g. `contoso.com`), and you can rename it.
- **Multiple accounts** — sign into more than one mailbox and each gets its own
  named GAL (and its own contacts book), side by side.
- **Contacts sync** — copy your Exchange *Contacts* folder into a normal,
  browsable Thunderbird address book.

- **Sending mail without SMTP** — optional, for organizations that disabled SMTP.

It's a free alternative to *Owl for Exchange* for the directory. (Reading email
is handled by Thunderbird itself; Directorium can only take over *sending*.)

---

## 1. Requirements

- **Thunderbird 128 to 164.**
- A **Microsoft Exchange / Office 365** account (work or university), or an
  on-premise Exchange server.

---

## 2. Install

### From addons.thunderbird.net (recommended)
1. Thunderbird → **Tools → Add-ons and Themes**, search for **Directorium**,
   and click **Add to Thunderbird**.
   Or open the [add-on page](https://addons.thunderbird.net/thunderbird/addon/directorium/)
   and install it from there.
2. Confirm the permissions prompt. The add-on updates automatically.

### From the packaged add-on (.xpi)
1. Download the latest `directorium-x.y.z.xpi` from the
   [Releases page](https://github.com/bulbashenko/directorium/releases).
2. Thunderbird → **Tools → Add-ons and Themes**.
3. Gear icon ⚙️ → **Install Add-on From File…** → choose the `.xpi`.

> The GitHub `.xpi` is unsigned, so Thunderbird may only keep it until restart.
> For a permanent install, use the add-on page above.

### Temporary (for development / testing)
1. **Tools → Developer Tools → Debug Add-ons**.
2. **Load Temporary Add-on…** → select `manifest.json` from the source folder.

---

## 3. Set up — Office 365 (recommended)

This mode works even when your organisation blocks third-party apps.

1. Open **Add-ons → Directorium → Options** (or Preferences).
2. **Account type** → **Office 365 — OWA web login** (selected by default).
3. Leave **OWA URL** as `https://outlook.office365.com`.
4. Click **Add account (sign in)**. A tab opens to Microsoft webmail.
5. Sign in with your normal account and password (and MFA if asked).
6. **Wait for your mailbox to load.** The tab then closes by itself.
7. Click **Refresh status** — your account should appear under **Accounts**
   with a live token, and a new address book named after your organization.

That's it. Directorium now uses the same secure session your browser does.

> **More than one mailbox?** Click **Add account (sign in)** again and sign in
> with the other account (if the first mailbox opens instead, switch accounts in
> that tab; it stays open for this). Each mailbox gets its own named address book. Use the
> **Rename** button to give a book a friendlier name (takes effect after a
> Thunderbird restart), or **Remove** to drop an account.

### Set up — On-premise Exchange
1. **Account type** → **On-premise Exchange**.
2. Enter your email and click **Auto-detect** (or set the **EWS URL** manually,
   e.g. `https://mail.yourcompany.com/EWS/Exchange.asmx`). The server must
   support HTTPS: an `http://` address is changed to `https://` on save, since
   your password and the directory are never sent unencrypted.
3. Enter your username (`DOMAIN\user` or your email) and password.

#### NTLM (experimental)
If your server doesn't accept Basic authentication, choose **On-premise
Exchange — NTLM, Windows domain login (experimental)** instead. Enter the
username as `DOMAIN\user` or `user@domain`, click **Save**, allow access to the
server's address, then **Test connection**.

This mode is new and hasn't been tried on a real Exchange server yet. A server
that *requires* Extended Protection (the default since Exchange 2019 CU14) may
reject the login. Kerberos is not supported.

### Set up — EWS over OAuth (lenient tenants / your own Azure app)
Use **Office 365 — EWS device code** for tenants that allow it, or
**EWS interactive, your own app** if you registered an Azure application.
(Most Office 365 users should just use **OWA web login** above.)

---

## 4. Daily use

### Search the directory (GAL)
- In the **address book** (Tools → Address Book), click the book named after
  your organization and type in the search box.
- Or just start typing a name in the **To:** field when composing — matches
  appear automatically.

### Sync your personal contacts
- Options → **Sync contacts** (next to the account), or the **Sync my contacts**
  button for the first account.
- A new address book **Contacts — &lt;your org&gt;** is created/updated with that
  account's Exchange Contacts folder. Re-run it any time to refresh.

### See your Exchange calendar *(OWA web login mode)*
- Each signed-in account gets a **read-only** calendar named
  **Calendar — &lt;your org&gt;** in Thunderbird's Calendar tab. It appears
  automatically after sign-in.
- It covers **30 days back to 180 days ahead** and refreshes every 15 minutes.
  To refresh now: Options → **Sync calendar** (next to the account), the
  **Sync my calendar** button, or the calendar's **Synchronize** in Thunderbird.
- It's **one-way**: you can't create or edit events in it. Create, edit and
  answer meetings in Outlook on the web; they show up in Thunderbird at the
  next sync. Recurring meetings appear as their individual occurrences.

### Send mail when SMTP is disabled *(OWA web login mode)*
1. The mailbox needs to be set up as an account in Thunderbird, since you write
   from its identity. Its SMTP server setting is not used, so it needn't work.
2. Options → **Sending mail** → **Enable sending…** and accept the permissions.
   Directorium restarts itself and reopens its settings.
3. Next to your address, choose **Exchange — &lt;your mailbox&gt;**.
4. Write and send as usual.

Good to know:
- The message passes through the **Outbox** and leaves it once Exchange accepts
  it. If sending fails you get a notification and the message **stays in the
  Outbox**: click the notification, or Options → **Send messages waiting in
  Outbox**, to retry. (Thunderbird's own *Send Unsent Messages* uses SMTP.)
- Exchange saves the copy in **Sent Items**; Thunderbird doesn't add its own.
- *Send Later* also sends right away for these addresses.
- Exchange only lets you send from addresses your mailbox may use.

---

## 5. Keeping it working

- In **OWA web login** mode the add-on renews its token by itself, without
  showing anything, for as long as your Microsoft session is valid (usually days).
- When Microsoft asks you to sign in again, a normal sign-in tab opens. If you
  close it, it isn't opened again until Thunderbird restarts; sign in later with
  **Add account (sign in)**.

---

## 6. Troubleshooting

| Symptom | Fix |
|--------|-----|
| **Contacts show as empty/grey cards** | Update to the latest version; reload the add-on. |
| **"No OWA token yet"** | Click **Add account (sign in)** and wait for the mailbox to load; then **Refresh status**. |
| **Search returns an "expired" error** | Click **Add account (sign in)** again with that mailbox. |
| **"ErrorSendAsDenied" when sending** | The From address isn't one your mailbox may send as — check the address chosen under **Sending mail**. |
| **Renamed book still shows the old name** | Restart Thunderbird — address-book name changes apply on restart. |
| **No "Calendar — &lt;org&gt;" calendar** | Make sure the account type is **OWA web login** and the account has a token (**Refresh status**), then click **Sync calendar**. |
| **Validator error: "privileged manifest fields" / experiment_apis** | Expected — the calendar uses a Thunderbird *Experiment* API that the Firefox validator doesn't know. |
| **Error 53003 on device-code sign-in** | Your tenant blocks device code — use **OWA web login** instead. |
| **"Need admin approval" on your own app** | Your tenant blocks third-party apps — use **OWA web login** instead. |
| **Validator warning: "Invalid permission addressBooks"** | Harmless — it's a Firefox-validator quirk; Thunderbird needs and supports this permission. |
| **Auto-detect can't find the server** | Ask IT for the EWS URL and enter it manually. |

Detailed logs: **Debug Add-ons → Inspect** (under Directorium) opens the
background console, where lines are tagged `[Directorium]`.

---

## 7. Privacy & security

Directorium talks only to your Exchange / Microsoft 365 server and Microsoft's
sign-in endpoints. In OWA mode it reuses **your own** session token, kept only
in Thunderbird's local storage on your device. There is **no telemetry** and
**no third-party server**. Source code: <https://github.com/bulbashenko/directorium>.

---

## 8. FAQ

**Why does it open Outlook on the web to sign in?**
Many organisations block third-party mail apps and the "device code" login. The
normal webmail login is a trusted first-party flow that those policies allow, so
this is the only reliable way to reach the directory without an administrator.

**Is this like Owl for Exchange?**
For the address book / GAL, contacts and viewing your calendar — yes, and
free. Owl also does mail and two-way calendar; Directorium focuses on the
directory and a read-only calendar.

**What about email?**
Use Thunderbird's built-in Exchange support (Thunderbird 145+) to add your
mailbox. Add-ons can't provide mail accounts. If only *sending* is blocked
because SMTP is disabled, see *Send mail when SMTP is disabled*.

**Calendar?**
Yes, read-only, in OWA web login mode (see *See your Exchange calendar*).
Creating and editing events from Thunderbird is on the roadmap.
