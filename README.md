# AZS Mail v2.1.0

Windows bulk email sender by **Ahmed Zarea** — send personalised email to many
recipients from your own Gmail, Outlook / Microsoft 365, or custom SMTP
account, with a blue glass dashboard, real local sending history (no fake
stats), and the glossy AZS icon everywhere: app, installer, uninstaller and
shortcuts.

## Download

**[Download AZS-Mail-Setup-2.1.0.exe](https://github.com/zarea1/AZS-Mail/releases/download/v2.1.0/AZS-Mail-Setup-2.1.0.exe)**

Run `AZS-Mail-Setup-2.1.0.exe` (Windows, 64-bit) and follow the installer.
You can choose the install folder; Desktop and Start Menu shortcuts are
created, and uninstalling does not delete your app data/history.

This build is **unsigned** (no code-signing certificate), so Windows
SmartScreen may warn on first run: click **More info**, then **Run anyway**.
Only do this for the installer downloaded from the official release above.

## Activation and lock

AZS Mail opens locked, before any feature or data is shown. Unlock it with
**Ahmed's activation code** (the code is not printed in this README or the
release notes — Ahmed provides it directly).

- After entry, you may **optionally set your own personal lock code** in
  Settings and use that day to day.
- The activation code remains the **recovery/master entry**: if you forget
  your personal code, the activation code still opens the app, so keep it
  somewhere safe and private.
- Wrong attempts are rate-limited with a persistent lockout, and you can use
  **Lock now** plus an **auto-lock** timer in Settings.
- Only salted hashes of codes are stored (encrypted at rest when Windows
  secure storage is available) — never the codes themselves.

## Recipients and importing

- Import recipient lists from **CSV, XLSX, TSV or TXT** files, **paste** a
  list, add recipients **manually**, or **drag and drop** a file onto the app.
- **Column mapping**: match your file's columns (email, name, and any extra
  fields) to AZS Mail fields before importing — extra columns become
  placeholders you can use in the subject/body, e.g. `{{name}}`.
- **Preview before you send**: duplicate rows are detected/deduped and invalid
  email addresses are flagged in the preview, so you fix the list first
  instead of discovering failures mid-send.
- **Templates**: save and reuse subject/body templates with placeholders.
- **Draft/resume**: an unfinished campaign is kept as a draft so you can
  close the app and resume where you left off.

## Attachments

- **Shared attachments** sent to everyone, **per-row attachments** (a file
  column in your import gives each recipient their own file), a whole
  **folder** of attachments, or a **ZIP** archive.
- Attachments are validated before sending so missing files are reported up
  front, not after half the campaign has gone out.

## Accounts and sending routes

### Work/school accounts such as `@edf.edu.eg` — you do not need to be Admin

An “admin approval required” message does **not** mean the mailbox is invalid
or that Ahmed must become an administrator. The built-in app is a
multi-tenant registration from an unverified publisher; Microsoft risk-based
step-up consent and tenant user-consent policy can therefore require tenant
approval for delegated `Mail.Send`. AZS Mail v2.1.0 offers ordered routes:

1. **Outlook Classic on this PC (COM) — fastest, no Admin and no Azure.**
   If classic Outlook is installed and the `@edf.edu.eg` account is signed in
   there, AZS Mail detects the profile/accounts, tests the selected account
   without sending, and sends through that mailbox with per-recipient
   attachments, CC/BCC/Reply-To, Sent Items saving, 30/minute pacing,
   stop/resume, and uncertain-result protection. New Outlook does not support
   COM; classic Outlook is required. Programmatic Access/antivirus prompts
   depend on device/tenant policy and are never bypassed.
2. **Single-tenant app registration inside the organisation.** The in-app
   Arabic wizard explains how to register **AZS Mail** as *Accounts in this
   organizational directory only*, add public-client redirect URIs
   `http://localhost/` and `http://localhost:8765/`, enable public client
   flows, and add only delegated Microsoft Graph `User.Read` + `Mail.Send`
   (plus `Mail.Send.Shared` only for an IT-granted shared mailbox). No client
   secret. This works without Ahmed being Admin only if tenant policy allows
   user app registration and user consent; otherwise IT approval is required.
3. **IT admin-consent package.** The app generates Arabic/English request
   text and the official `/v2.0/adminconsent` URL with least-privilege scopes.
   Copy/export it and send it yourself; AZS Mail never sends it automatically.
   IT can instead enable the admin consent workflow or create the
   single-tenant registration.
4. **Microsoft Graph / device code.** Enter the work email optionally so the
   app selects `organizations` and sends `login_hint` + `domain_hint`.
   AADSTS errors are classified precisely (admin consent, unverified
   publisher, assignment required, Conditional Access, tenant mismatch,
   redirect mismatch, app registration) with a repair/alternative button.
5. **Fallbacks.** Shared mailbox with IT-granted **Send As**; SMTP AUTH/app
   password only if an admin enabled it (Basic authentication is restricted
   in Exchange Online); or an alternate account with Reply-To, clearly marked
   as not actually sending from `edf.edu.eg` and not satisfying that domain's
   SPF/DKIM/DMARC.

Honest limit: AZS Mail cannot bypass Microsoft or tenant policy. Real
`@edf.edu.eg` Graph consent and real Outlook Classic COM sending still require
testing on Ahmed's account/device or IT approval.

### Gmail and custom SMTP

- **Gmail**: use a Google **app password** (with 2-Step Verification on);
  settings are pre-filled.
- **Custom SMTP**: enter your provider's host, port, security mode and
  credentials; use **Test connection** before a big send.

Passwords are never saved to disk. Microsoft sign-in tokens are encrypted
with Windows secure storage when available (if encryption is unavailable, the
refresh token is not persisted and you simply sign in again).

## Sending limits to know

- **Microsoft Graph route:** inline attachments are limited to about
  **3 MB total** per message. For larger attachments use the SMTP route or
  split the files — the app tells you clearly instead of failing silently.
- **Exchange Online (Outlook/Microsoft 365):** about **10,000 recipients per
  24 hours** and **30 messages per minute**. AZS Mail paces Graph, Outlook Classic COM and Outlook
  SMTP sending to at most 30 messages/minute by default.
- **Gmail / custom SMTP:** your provider's own daily and rate limits apply.
- If a connection drops after a message may already have been accepted, the
  result is marked **uncertain** and is **not** auto-resent, so recipients do
  not get duplicates; check History and decide yourself.

## Privacy

- Campaigns, history, templates, contacts and settings are stored **locally
  on your PC**; history/statistics shown in the app come only from your real
  sends, with empty states when there is nothing yet.
- The app only connects to the mail/Microsoft endpoints needed for the
  account you configure. Your recipient lists are not uploaded anywhere else.
- Export or clear your history from inside the app at any time.

## Build and test (developers)

Requirements: **Node.js 20** (Windows recommended for the installer build).

```powershell
npm install     # install dependencies (nodemailer; Electron + electron-builder)
npm test        # run the test suite, including CSV/XLSX/TSV/TXT/ZIP import fixtures
npm start       # run the app in development
npm run dist    # build dist/AZS-Mail-Setup-2.1.0.exe (NSIS, x64)
```

Icon assets (`assets/logo.png`, `build/icon.ico`) also ship as base64 text
carriers (`assets/logo.b64.txt`, `build/icon.b64.txt`) so they survive
text-only snapshot pushes. The GitHub Actions workflow
(`.github/workflows/build.yml`, Windows runner, Node 20) syntax-checks
`main.js`, `preload.js`, `lib/` and `test/`, runs the tests, decodes the icon
assets from base64 and verifies their SHA-256 hashes, sizes and dimensions,
builds the NSIS installer, uploads it as a workflow artifact, and publishes
the **v2.1.0** GitHub Release with `AZS-Mail-Setup-2.1.0.exe` attached.

The AZS logo was extracted from Ahmed's dashboard reference image and cleaned
into a rounded-square glossy icon (1024×1024 PNG, 512×512 PNG, and a
multi-size `.ico`: 16–256 px).
