# AZS Mail

**AZS Mail** is a professional Windows desktop app for personalised SMTP email, built with Electron and a modern glassmorphism interface featuring the AZS logo.

## Download

**[Download AZS-Mail-Setup-1.1.0.exe](https://github.com/zarea1/AZS-Mail/releases/download/v1.1.0/AZS-Mail-Setup-1.1.0.exe)**

Run the installer, choose an installation folder, and launch **AZS Mail** from the desktop or Start menu shortcut.

## What's new in 1.1.0

- **Per-row CSV attachments (fixed):** add an `Attachment` column and every row sends its own file. Values may be a file name, a path relative to the CSV, a full path, or several files separated by `;`.
- Files are resolved next to the CSV, in an `attachments` folder beside it, or in any folder you choose in the app (matched by name, including sub-folders).
- A preview table shows **Ready / Missing** for every row before you send; rows with a missing file are skipped and reported, never sent silently without their attachment.
- Redesigned human-centred sidebar interface with a calm five-step flow and live statistics.
- New Illustrator-style AZS app icon (gradient squircle, glass ring and highlight) used for the app, installer and shortcuts.

## Features

- SMTP sending with provider presets (Gmail, Outlook / Microsoft 365, Yahoo, Zoho, custom), STARTTLS and SSL/TLS, connection testing, CC, BCC and Reply-To
- CSV recipients with personalisation placeholders such as `{{name}}`, `{{company}}` and `{{city}}`
- Manual recipient lists, downloadable sample CSV, shared attachments for everyone
- Plain-text or HTML bodies, adjustable pause between emails, live progress and activity log
- Settings remembered locally; your password is never saved

## CSV format

```csv
name,email,company,city,Attachment
Sara Ahmed,sara@example.com,Acme Ltd,Cairo,invoice-sara.pdf
Omar Ali,omar@example.com,Globex,Dubai,invoice-omar.pdf
Lina Samy,lina@example.com,Initech,Alexandria,certificate-lina.pdf
```

Put `invoice-sara.pdf`, `invoice-omar.pdf`, ... next to the CSV file, or choose their folder in step 4 of the app.

## Build from source

The Windows installer is built automatically by GitHub Actions (`.github/workflows/build.yml`) on every push to `main` and published to GitHub Releases. Locally: `npm install` then `npm run dist`.

> Note: Gmail and Outlook require an **app password**. The installer is unsigned, so Windows SmartScreen may ask you to confirm (More info -> Run anyway).
