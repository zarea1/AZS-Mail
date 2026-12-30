# AZS Mail

**AZS Mail** is a professional Windows desktop app for personalized email via SMTP or Microsoft Graph.

## Download

**[Download AZS-Mail-Setup-1.4.1.exe](https://github.com/zarea1/AZS-Mail/releases/download/v1.4.1/AZS-Mail-Setup-1.4.1.exe)**

## Fixed in 1.4.1

- **EADDRINUSE on port 8765 during Microsoft sign-in is fixed.** If a sign-in is already in progress, its listener is reused instead of opening a second one. If port 8765 is taken by another app, AZS Mail automatically falls back to 8766, then 8767, then an OS-assigned free port, and uses the actual port in the redirect URI.
- Tip: register `http://localhost/` as the redirect URI in Azure so any local port is accepted (registering `http://localhost:8765/` also keeps working for the normal case).
- CI now includes a live EADDRINUSE simulation test that occupies port 8765 and proves the fallback finds a free port.

## Microsoft sign-in (from 1.4.0)

Sign in inside the app and send through Microsoft Graph from personal Outlook and Microsoft 365 accounts such as **@edf.edu.eg** and **@*.onmicrosoft.com** - no app password and no SMTP AUTH required. Authorization Code + PKCE, encrypted token storage, automatic refresh, Graph throttling retries, and per-row CSV attachments.

One-time Azure setup: App registrations -> New registration -> redirect URI platform **Mobile and desktop applications**, URI `http://localhost/` -> enable **Allow public client flows** -> delegated Microsoft Graph permissions `User.Read` and `Mail.Send` -> copy the Application (client) ID into AZS Mail step 1 and click **Sign in with Microsoft**. Organisation tenants may need admin consent for `Mail.Send`.

## CSV format

```csv
name,email,company,city,Attachment
Sara Ahmed,sara@example.com,Acme Ltd,Cairo,invoice-sara.pdf
Omar Ali,omar@example.com,Globex,Dubai,invoice-omar.pdf
```

## Build and test

GitHub Actions reviews and tests the code (`node test/smoke.js`), builds the Windows installer on every push to `main`, and publishes it to Releases. Locally: `npm install`, `npm test`, then `npm run dist`.

> The installer is unsigned, so Windows SmartScreen may ask you to confirm (More info -> Run anyway).
