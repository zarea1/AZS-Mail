# AZS Mail

**AZS Mail** is a professional Windows desktop app for personalised SMTP email, built with Electron and a modern glassmorphism interface featuring the AZS logo.

## Download

Get the Windows installer from the latest release:

**[Download AZS-Mail-Setup-1.0.0.exe](https://github.com/zarea1/AZS-Mail/releases/download/v1.0.0/AZS-Mail-Setup-1.0.0.exe)**

Run the installer, choose an installation folder, and launch **AZS Mail** from the desktop or Start menu shortcut.

## Features

- Modern glass UI with gradient backdrop, frosted panels and live statistics
- SMTP sending with provider presets (Gmail, Outlook / Microsoft 365, Yahoo, Zoho, custom)
- STARTTLS and SSL/TLS, connection testing, CC, BCC and Reply-To
- CSV recipients with personalisation placeholders such as `{{name}}`, `{{company}}` and `{{city}}` in the subject and body
- Manual recipient lists, plus a downloadable sample CSV
- Multiple attachments of any type (PDF, images, documents, ZIP, ...)
- Plain-text or HTML message bodies, adjustable delay between emails
- Live progress bar, sent/failed counters and a full activity log
- Settings are remembered locally; your password is never saved

## CSV format

```csv
name,email,company,city
Sara Ahmed,sara@example.com,Acme Ltd,Cairo
Omar Ali,omar@example.com,Globex,Dubai
```

Any column can be used as a placeholder: `Hello {{name}} from {{company}}`.

## Build from source

The Windows installer is built automatically by GitHub Actions (`.github/workflows/build.yml`) on every push to `main`, and published to GitHub Releases.

Locally:

```bash
npm install
npm run dist
```

The installer is written to `dist/AZS-Mail-Setup-1.0.0.exe`.

> Note: Gmail and Outlook require an **app password** rather than your normal account password. The installer is unsigned, so Windows SmartScreen may ask you to confirm before running it (More info -> Run anyway).
