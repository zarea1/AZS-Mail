# AZS Mail

**AZS Mail** is a professional Windows desktop app for personalised SMTP email.

## Download

**[Download AZS-Mail-Setup-1.3.0.exe](https://github.com/zarea1/AZS-Mail/releases/download/v1.3.0/AZS-Mail-Setup-1.3.0.exe)**

## What's new in 1.3.0

- **New glossy AZS icon everywhere:** the silver envelope and paper-plane AZS icon is now the app window icon, the in-app logo, the installer and uninstaller icon, and the desktop / Start-menu shortcut icon.
- **Education Development Fund colours:** the whole interface now wears the fund emblem palette - gold, red, black and white - across the sidebar, cards, buttons, inputs, progress bar, notifications and log.
- Everything from 1.2.0 included: Gmail/Outlook auto-tuning with app-password guidance and provider-safe pacing, on-screen toast notifications, resilience for 2,000+ message campaigns with automatic retries and a Stop button, and per-row CSV attachments from the `Attachment` column with Ready/Missing preview.

## CSV format

```csv
name,email,company,city,Attachment
Sara Ahmed,sara@example.com,Acme Ltd,Cairo,invoice-sara.pdf
Omar Ali,omar@example.com,Globex,Dubai,invoice-omar.pdf
```

Put the files next to the CSV, or choose their folder in step 4. Placeholders such as `{{name}}` and `{{company}}` work in the subject and body.

## Gmail / Outlook notes

- **Gmail:** use a 16-character App Password. Standard accounts allow roughly 500 recipients/day; Google Workspace up to 2,000/day.
- **Outlook / Microsoft 365:** STARTTLS on port 587; use an app password with two-step verification, and ensure SMTP AUTH is enabled.

## Build from source

GitHub Actions builds the Windows installer on every push to `main` and publishes it to Releases. Locally: `npm install` then `npm run dist`.

> The installer is unsigned, so Windows SmartScreen may ask you to confirm (More info -> Run anyway). Your password is never saved.
