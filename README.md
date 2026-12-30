# AZS Mail

**AZS Mail** is a professional Windows desktop app for personalized email via SMTP or Microsoft Graph.

## Download

**[Download AZS-Mail-Setup-1.4.0.exe](https://github.com/zarea1/AZS-Mail/releases/download/v1.4.0/AZS-Mail-Setup-1.4.0.exe)**

## What's new in 1.4.0

- **Microsoft OAuth2 sign-in inside the app** and sending through **Microsoft Graph** from personal Outlook accounts and Microsoft 365 work/school accounts such as **@edf.edu.eg** and **@*.onmicrosoft.com** - **no app password and no SMTP AUTH required**.
- Authorization Code flow with PKCE and a loopback redirect, encrypted token storage (Windows DPAPI via Electron safeStorage), automatic token refresh, account display, sign-out, and Graph retries with `Retry-After` handling on throttling.
- Per-row CSV attachments, CC/BCC/Reply-To, HTML or text bodies, progress/ETA and Stop all work the same in Graph mode (inline attachments up to ~3.5 MB total per message, the Microsoft Graph limit).
- The full codebase is reviewed and smoke-tested in CI (`test/smoke.js`) before packaging: syntax of every script, the complete IPC contract, OAuth2/Graph requirements, personalization and attachment-splitting logic, and icon/version wiring.

## Microsoft sign-in setup (one time)

AZS Mail is a public client, so it needs your own Azure app registration Client ID (no client secret):

1. Go to the [Azure Portal](https://portal.azure.com) -> **Microsoft Entra ID** -> **App registrations** -> **New registration**.
2. Name it e.g. `AZS Mail`. For supported account types choose the option matching your accounts (for @edf.edu.eg / onmicrosoft.com plus personal Outlook, choose the multitenant + personal option).
3. Redirect URI: platform **Mobile and desktop applications**, URI exactly `http://localhost:8765/`.
4. After registering, open **Authentication** and set **Allow public client flows** to **Yes**.
5. Open **API permissions** -> **Add a permission** -> **Microsoft Graph** -> **Delegated permissions** -> add `User.Read` and `Mail.Send` (offline_access/openid/profile/email are requested by the app).
6. Copy the **Application (client) ID** from the Overview page.
7. In AZS Mail step 1, paste the Client ID, choose the tenant (`common`, `organizations`, `consumers`, or `edf.edu.eg`), click **Sign in with Microsoft**, and complete sign-in in your browser. Then choose **Microsoft Graph** as the sending method.

> For @edf.edu.eg and other organisation tenants, an administrator may need to grant consent for `Mail.Send` (API permissions -> Grant admin consent). If sign-in says approval is required, ask your IT admin to approve the app.

## CSV format

```csv
name,email,company,city,Attachment
Sara Ahmed,sara@example.com,Acme Ltd,Cairo,invoice-sara.pdf
Omar Ali,omar@example.com,Globex,Dubai,invoice-omar.pdf
```

Put the files next to the CSV, or choose their folder in step 4. Placeholders such as `{{name}}` and `{{company}}` work in the subject and body.

## Also included

Gmail/Outlook SMTP auto-tuning, Education Development Fund colours (gold, red, black, white), the glossy AZS icon everywhere, toast notifications, and resilience for 2,000+ message campaigns.

## Build and test

GitHub Actions reviews and tests the code (`node test/smoke.js`), builds the Windows installer on every push to `main`, and publishes it to Releases. Locally: `npm install`, `npm test`, then `npm run dist`.

> The installer is unsigned, so Windows SmartScreen may ask you to confirm (More info -> Run anyway). Passwords and tokens are never saved in plain text.
