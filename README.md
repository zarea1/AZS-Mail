# AZS Mail

**AZS Mail** is a professional Windows desktop app for personalised SMTP email, with a modern glassmorphism interface and the AZS logo.

## Download

**[Download AZS-Mail-Setup-1.2.0.exe](https://github.com/zarea1/AZS-Mail/releases/download/v1.2.0/AZS-Mail-Setup-1.2.0.exe)**

## What's new in 1.2.0

- **Gmail & Outlook tuned automatically:** type your address and AZS Mail recognises the provider, sets host/port/STARTTLS, strips spaces from app passwords, paces sending to provider-safe rates (Gmail ~90/min over 3 pooled connections; Outlook ~45/min over 2), and explains app-password / SMTP AUTH problems in plain language.
- **Smaller, smoother, human design:** compact cards and inputs, a slim sidebar, gentle motion and a distinctive modern glass look.
- **On-screen notifications:** errors, warnings, milestones and completion appear as elegant toast notifications (click to dismiss), not just log lines.
- **Built for 2,000+ messages under continuous load:** pooled connections, a provider-tuned worker pool, automatic retries with backoff on throttling/transient errors, transport recycling, crash guards so the app does not close mid-campaign, a Stop button, live ETA, and a log/preview that stay light at any scale.
- Per-row CSV attachments from the `Attachment` column remain fully supported, with Ready/Missing preview.

## CSV format

```csv
name,email,company,city,Attachment
Sara Ahmed,sara@example.com,Acme Ltd,Cairo,invoice-sara.pdf
Omar Ali,omar@example.com,Globex,Dubai,invoice-omar.pdf
```

Put the files next to the CSV, or choose their folder in step 4. Placeholders such as `{{name}}` and `{{company}}` work in the subject and body.

## Gmail / Outlook notes

- **Gmail:** use a 16-character App Password (Google Account -> Security -> App passwords). Standard accounts allow roughly 500 recipients/day; Google Workspace up to 2,000/day.
- **Outlook / Microsoft 365:** STARTTLS on port 587; use an app password with two-step verification, and ensure SMTP AUTH is enabled for the mailbox.

## Build from source

GitHub Actions (`.github/workflows/build.yml`) builds the Windows installer on every push to `main` and publishes it to Releases. Locally: `npm install` then `npm run dist`.

> The installer is unsigned, so Windows SmartScreen may ask you to confirm (More info -> Run anyway). Your password is never saved.
