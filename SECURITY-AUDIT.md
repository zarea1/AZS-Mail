# AZS Mail v2.1.0 — Security audit

Scope: activation lock, Electron/IPC, external links/files, CSV/XLSX/ZIP and
attachments, HTML preview, OAuth/tokens, enterprise consent routes, Outlook
Classic COM bridge, SMTP credentials, dependencies, data leakage/logs,
sending limits and duplicate prevention. No activation
code is recorded here. Real Outlook sign-in/send still requires Ahmed's own
`@edf.edu.eg` account test; tenant/admin-consent policy cannot be bypassed.

## Fixed in this audit

| Severity | Finding | Fix |
|---|---|---|
| High | HTML message preview injected user/recipient HTML into the app DOM, where script/event handlers could reach the preload IPC bridge. | Preview now renders in a sandboxed iframe with no script permission; CSP kept strict. |
| High | Contacts, templates and drafts were kept in renderer `localStorage`, outside the main-process lock/encryption boundary. | Moved to main-process settings/draft stores (encrypted with Electron `safeStorage` when available); legacy local copies are migrated once and erased. |
| High | A malicious recipient file could point a per-row attachment at sensitive local files (for example credential/key files) and have them emailed. | Sensitive paths/extensions are blocked as attachments; preview/validation reports them instead of sending. |
| Medium | CC/BCC/Reply-To were collected in the UI but not actually sent, and header values were not centrally sanitised. | CC/BCC/Reply-To are validated, de-duplicated and sent via SMTP and Graph; subject/display-name CRLF header injection is stripped. |
| Medium | Outlook SMTP from the UI could miss the 30/minute pacing because the provider kind was not recognised by core. | Provider is explicit and also inferred from the Microsoft host; Outlook pacing is enforced in core. |
| Medium | Custom SMTP could authenticate over plaintext if “None” was selected for a remote host. | Remote SMTP now requires implicit TLS or STARTTLS; plaintext is only possible to localhost test servers. TLS 1.2+ and certificate validation remain on. |
| Medium | Renderer-side XLSX/ZIP handling bypassed core safety caps, and ZIP matching could reference entries that were never extracted. | Electron import/ZIP matching now uses the main-process parser/extractor with size, row/column, zip-slip, symlink, duplicate, Windows-name/ADS and zip-bomb limits. |
| Medium | XLSX XML could carry DOCTYPE/ENTITY declarations; numeric entities could be invalid. | DOCTYPE/ENTITY (XXE) is rejected and entity decoding is range-checked. |
| Medium | IPC accepted calls without verifying the sender frame; webview/permission requests were not explicitly denied. | IPC is accepted only from the main window main frame; window-open, external navigation, webview attach and permission requests are denied. |
| Low | Personal lock code minimum differed between UI and core. | Minimum is 6 characters in both; scrypt salted hashing and persistent rate-limited lockout remain. |
| Low | Draft/settings/import payloads and campaign size had no hard caps. | Caps added for data files, pasted data, ZIP, draft/settings, recipients, body and attachment totals. |
| Low | CSV formula-injection helper was missing for future CSV exports. | `csvSafeCell` neutralises leading `= + - @` tab/CR cells and is covered by tests. History export is JSON. |

| High | Email validation rejected valid subdomain mailboxes such as `@edf.edu.eg`, making the work account appear unacceptable. | Validator now accepts valid multi-label domains while rejecting malformed labels; covered by v2.1 tests. |
| Medium | A multi-tenant unverified-publisher app could be blocked by risk-based step-up/user-consent policy, with only a generic “ask admin” outcome. | Precise AADSTS classification, work-email `organizations` + `login_hint`/`domain_hint`, single-tenant setup wizard, IT consent package, and Outlook Classic alternative; no policy bypass. |
| Medium | Outlook COM automation could become command injection if user data were interpolated into PowerShell. | Fixed bridge script, fixed argv, user data only as JSON on stdin, validated addresses/attachments, sensitive-file block, no `Invoke-Expression`, uncertain send never resent. |

## Verified controls

- Lock screen renders before app data; feature/data IPC is gated in the main
  process until unlock. Activation is verified by hash only, with input
  normalisation, constant-time comparison, persistent attempt lockout,
  auto-lock and lock-now. Password/code inputs are cleared on lock.
- Electron: `contextIsolation: true`, `nodeIntegration: false`,
  `sandbox: true`, strict CSP, no remote script/connect sources.
- External links: HTTPS allowlist only, no URL credentials, no non-443 ports.
- OAuth: Authorization Code + PKCE (S256), random state, loopback bound to
  `127.0.0.1`, GET-only callback with no-store headers, duplicate-click reuse,
  busy-port fallback. Device code and tokens never reach the renderer.
- Tokens: refresh tokens persist only encrypted via `safeStorage`; without
  encryption they stay in memory for the run. SMTP passwords are never saved.
- Sending: core de-duplicates recipients, rejects invalid addresses, paces
  Microsoft routes, respects Graph `Retry-After`, and never auto-resends an
  uncertain SMTP DATA / Graph network outcome. Resume skips accepted and
  uncertain recipients.
- Enterprise routes: admin-consent URL is built only for a validated tenant/domain and registered localhost redirect URI, with least-privilege delegated scopes. IT package export is user-initiated and never sent automatically.
- Outlook COM: bridge script is a fixed constant written to a private temp file; recipients/subject/body/paths travel as JSON stdin, never command-line/script interpolation. Account must exist in the classic Outlook profile; attachments must be existing absolute non-sensitive files. Timeout/cancel/Send failure is uncertain and excluded from resume.
- Dependencies: the v2.0 audit reported 0 known vulnerabilities for the then-pinned set; v2.1 adds no runtime dependency. A fresh registry audit was unavailable in the build environment and should be checked in CI.

## Residual risks / honest limits

- **Medium:** Outlook Classic COM and real `@edf.edu.eg` consent were tested with mocks/local fixtures, not Ahmed's Windows profile or tenant. New Outlook does not support COM; Programmatic Access, antivirus, Conditional Access, assignment-required and tenant consent policy can still block a route.

- **Medium:** the fixed activation code is verified against an embedded
  SHA-256 hash in a public repository. Online guessing is rate-limited, but
  anyone with the source can brute-force a weak/short code offline. Strength
  depends entirely on the code's entropy; a long random code is essential.
  The optional personal code uses salted scrypt and is not exposed this way.
- **Medium:** the Windows installer is unsigned, so SmartScreen warns and
  users must verify they downloaded it from the official GitHub Release.
  There is no auto-updater; updates are manual downloads.
- **Low:** if Windows `safeStorage` encryption is unavailable, history,
  settings, contacts, templates and drafts fall back to plain local JSON
  (tokens still are not persisted). Anyone with the Windows user profile can
  read or tamper with local state, including lockout counters.
- **Low:** per-row attachments intentionally allow files the user points to;
  sensitive credential/key paths are blocked, but the ready/missing preview
  should still be checked before sending a list received from someone else.
- **Low:** HTML email itself is sent as authored; the app preview is
  sandboxed, but recipients' mail clients apply their own HTML policies.
