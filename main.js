const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const nodemailer = require('nodemailer');

// Never let a stray error close the app during a long campaign.
process.on('uncaughtException', err => console.error('[AZS] uncaught:', err));
process.on('unhandledRejection', err => console.error('[AZS] unhandled:', err));
if (!app.requestSingleInstanceLock()) app.quit();

let mainWindow = null;
function createWindow() {
  const iconPath = path.join(__dirname, 'assets', 'logo.png');
  mainWindow = new BrowserWindow({
    width: 1280, height: 860, minWidth: 1020, minHeight: 680,
    title: 'AZS Mail', backgroundColor: '#0b1026', autoHideMenuBar: true,
    icon: fs.existsSync(iconPath) ? iconPath : undefined,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true, nodeIntegration: false,
      backgroundThrottling: false
    }
  });
  mainWindow.loadFile(path.join(__dirname, 'renderer', 'index.html'));
  // If the renderer ever crashes under load, bring it straight back.
  mainWindow.webContents.on('render-process-gone', (_e, details) => {
    console.error('[AZS] renderer gone:', details.reason);
    if (mainWindow && !mainWindow.isDestroyed()) mainWindow.reload();
  });
  mainWindow.on('unresponsive', () => console.error('[AZS] window unresponsive'));
  mainWindow.on('closed', () => { mainWindow = null; });
}
app.whenReady().then(createWindow);
app.on('second-instance', () => { if (mainWindow) { mainWindow.focus(); } });
app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) createWindow(); });

// ---- Provider tuning, especially Gmail and Outlook -----------------------
// Gmail: pooled connections, gentle rate; app password required.
// Outlook/Microsoft 365: STARTTLS is mandatory, fewer parallel connections
// and a slower rate to respect Microsoft throttling.
function providerOf(cfg) {
  const host = String(cfg.host || '').toLowerCase();
  const user = String(cfg.user || '').toLowerCase();
  if (cfg.provider === 'gmail' || host.includes('gmail') || host.includes('google') ||
      /@(gmail|googlemail)\.com$/.test(user)) return 'gmail';
  if (cfg.provider === 'outlook' || host.includes('office365') || host.includes('outlook') ||
      host.includes('hotmail') || /@(outlook|hotmail|live|msn)\./.test(user)) return 'outlook';
  return cfg.provider || 'custom';
}
const PROVIDER = {
  gmail:   { host: 'smtp.gmail.com', port: 587, maxConnections: 3, maxMessages: 100, rateDelta: 60000, rateLimit: 90,  concurrency: 3, minDelay: 350 },
  outlook: { host: 'smtp.office365.com', port: 587, maxConnections: 2, maxMessages: 50, rateDelta: 60000, rateLimit: 45, concurrency: 2, minDelay: 700 },
  yahoo:   { maxConnections: 2, maxMessages: 50, rateDelta: 60000, rateLimit: 45, concurrency: 2, minDelay: 700 },
  zoho:    { maxConnections: 3, maxMessages: 100, rateDelta: 60000, rateLimit: 60, concurrency: 3, minDelay: 500 },
  custom:  { maxConnections: 3, maxMessages: 100, rateDelta: 60000, rateLimit: 120, concurrency: 3, minDelay: 200 }
};
function makeTransport(cfg, pooled) {
  const provider = providerOf(cfg);
  const tune = PROVIDER[provider] || PROVIDER.custom;
  const port = Number(cfg.port) || tune.port || 587;
  const secure = cfg.secure === true || port === 465;
  return nodemailer.createTransport({
    host: String(cfg.host || tune.host || '').trim(), port, secure,
    requireTLS: !secure, // Gmail and Outlook both require STARTTLS on 587
    auth: cfg.user ? { user: cfg.user, pass: String(cfg.pass || '').replace(/\s+/g, '') } : undefined,
    tls: { rejectUnauthorized: cfg.rejectUnauthorized !== false, minVersion: 'TLSv1.2' },
    connectionTimeout: 30000, greetingTimeout: 30000, socketTimeout: 120000,
    pool: !!pooled,
    maxConnections: tune.maxConnections, maxMessages: tune.maxMessages,
    rateDelta: tune.rateDelta, rateLimit: tune.rateLimit
  });
}
function friendlyError(err, cfg) {
  const provider = providerOf(cfg || {});
  const msg = String((err && err.message) || err || 'Unknown error');
  const code = err && (err.code || err.responseCode);
  if (code === 'EAUTH' || /535|534|authentication|invalid login|username and password/i.test(msg)) {
    if (provider === 'gmail') return 'Gmail rejected the sign-in. Use a 16-character Google App Password (Google Account -> Security -> App passwords), not your normal password, and make sure the From address matches the signed-in account. (' + msg + ')';
    if (provider === 'outlook') return 'Outlook rejected the sign-in. Use an app password if two-step verification is on, make sure SMTP AUTH is enabled for the mailbox, and that the From address matches the signed-in account. (' + msg + ')';
    return 'The server rejected the username or password. (' + msg + ')';
  }
  if (/daily|quota|limit exceeded|too many|throttl|421|450|451|452/i.test(msg)) {
    return 'The provider is rate-limiting or the daily quota is reached. AZS Mail retries automatically; if it persists, wait and resume with the remaining recipients. (' + msg + ')';
  }
  if (code === 'ECONNREFUSED' || code === 'ETIMEDOUT' || code === 'ESOCKET' || code === 'ECONNECTION') {
    return 'Could not reach the SMTP server. Check the host, port (587 with STARTTLS for Gmail/Outlook) and your internet connection. (' + msg + ')';
  }
  return msg;
}
function isTransient(err) {
  const code = err && (err.code || err.responseCode);
  const msg = String((err && err.message) || '');
  return [421, 450, 451, 452, 454].includes(Number(code)) ||
    ['ECONNRESET','ETIMEDOUT','ESOCKET','ECONNECTION','EPIPE','ECONNREFUSED'].includes(code) ||
    /throttl|too many|try again|temporar|connection (closed|reset|lost)/i.test(msg);
}

function personalise(text, vars) {
  return String(text || '').replace(/\{\{\s*([\w.-]+)\s*\}\}/g, (m, key) => {
    const found = Object.keys(vars || {}).find(k => k.toLowerCase() === key.toLowerCase());
    return found ? String(vars[found]) : m;
  });
}
function escapeHtml(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
const sleep = ms => new Promise(r => setTimeout(r, ms));
function isFile(p) { try { return fs.statSync(p).isFile(); } catch (e) { return false; } }
function fileInfo(p) {
  let size = 0; try { size = fs.statSync(p).size; } catch (e) {}
  return { path: p, name: path.basename(p), size };
}
function splitSpecs(value) {
  if (Array.isArray(value)) return value.map(v => String(v).trim()).filter(Boolean);
  return String(value || '').split(/[;|]/).map(v => v.trim().replace(/^["']|["']$/g, '')).filter(Boolean);
}
function expandSpec(spec) {
  let s = String(spec).trim().replace(/^["']|["']$/g, '');
  if (s.startsWith('~/') || s.startsWith('~\\')) s = path.join(os.homedir(), s.slice(2));
  s = s.replace(/%([^%]+)%/g, (m, name) => process.env[name] || m);
  return s;
}
function resolveAttachment(spec, ctx) {
  const s = expandSpec(spec);
  const base = path.basename(s);
  const candidates = [s];
  if (ctx.csvDir) {
    candidates.push(path.join(ctx.csvDir, s));
    candidates.push(path.join(ctx.csvDir, 'attachments', base));
    candidates.push(path.join(ctx.csvDir, base));
  }
  if (ctx.folderDir) {
    candidates.push(path.join(ctx.folderDir, s));
    candidates.push(path.join(ctx.folderDir, base));
  }
  for (const c of candidates) if (isFile(c)) return path.resolve(c);
  const byName = (ctx.folderFiles || []).find(f => f.name.toLowerCase() === base.toLowerCase());
  if (byName && isFile(byName.path)) return byName.path;
  return null;
}
function recipientSpecs(r) {
  if (r.attachmentSpecs && r.attachmentSpecs.length) return splitSpecs(r.attachmentSpecs);
  const vars = r.vars || {};
  const key = Object.keys(vars).find(k => /^(attachment|attachments|file|files)$/i.test(k.trim()));
  return key ? splitSpecs(vars[key]) : [];
}
function resolveRecipientAttachments(r, ctx) {
  const resolved = [], missing = [];
  for (const spec of recipientSpecs(r)) {
    const found = resolveAttachment(spec, ctx);
    if (found) resolved.push(fileInfo(found)); else missing.push(spec);
  }
  return { resolved, missing };
}
function scanFolder(dir, depth, out) {
  if (depth < 0 || out.length > 10000) return out;
  let entries = [];
  try { entries = fs.readdirSync(dir, { withFileTypes: true }); } catch (e) { return out; }
  for (const e of entries) {
    const p = path.join(dir, e.name);
    if (e.isFile()) out.push(fileInfo(p));
    else if (e.isDirectory()) scanFolder(p, depth - 1, out);
  }
  return out;
}

ipcMain.handle('pick-attachments', async () => {
  const res = await dialog.showOpenDialog({ title: 'Choose shared attachments', properties: ['openFile', 'multiSelections'] });
  if (res.canceled) return [];
  return res.filePaths.map(fileInfo);
});
ipcMain.handle('pick-folder', async () => {
  const res = await dialog.showOpenDialog({ title: 'Choose the folder containing the per-row attachment files', properties: ['openDirectory'] });
  if (res.canceled || !res.filePaths.length) return null;
  const dir = res.filePaths[0];
  return { dir, name: path.basename(dir), files: scanFolder(dir, 3, []) };
});
ipcMain.handle('pick-csv', async () => {
  const res = await dialog.showOpenDialog({
    title: 'Choose recipients CSV', properties: ['openFile'],
    filters: [{ name: 'CSV files', extensions: ['csv', 'txt'] }]
  });
  if (res.canceled || !res.filePaths.length) return null;
  const p = res.filePaths[0];
  return { name: path.basename(p), path: p, dir: path.dirname(p), text: fs.readFileSync(p, 'utf8') };
});
ipcMain.handle('validate-attachments', async (_e, payload) => {
  const ctx = { csvDir: payload.csvDir || '', folderDir: payload.folderDir || '', folderFiles: payload.folderFiles || [] };
  return (payload.recipients || []).map(r => {
    const { resolved, missing } = resolveRecipientAttachments(r, ctx);
    return { email: r.email, specs: recipientSpecs(r), resolved: resolved.map(f => f.name), missing };
  });
});
ipcMain.handle('test-connection', async (_e, cfg) => {
  const transport = makeTransport(cfg, false);
  try {
    await transport.verify();
    const provider = providerOf(cfg);
    const label = provider === 'gmail' ? 'Gmail' : provider === 'outlook' ? 'Outlook / Microsoft 365' : 'SMTP';
    return { ok: true, provider, message: label + ' connection verified. You are ready to send.' };
  } catch (err) {
    return { ok: false, provider: providerOf(cfg), message: friendlyError(err, cfg) };
  } finally { try { transport.close(); } catch (e) {} }
});

let cancelRequested = false;
ipcMain.handle('cancel-send', async () => { cancelRequested = true; return true; });

// Built for 2,000+ messages under continuous load: pooled connections,
// a small worker pool tuned per provider, automatic retries with backoff
// on transient/throttling errors, transport recycling, and progress that
// never blocks the window.
ipcMain.handle('send-mail', async (event, payload) => {
  cancelRequested = false;
  const cfg = payload.config || {};
  const recipients = payload.recipients || [];
  const ctx = { csvDir: payload.csvDir || '', folderDir: payload.folderDir || '', folderFiles: payload.folderFiles || [] };
  const tune = PROVIDER[providerOf(cfg)] || PROVIDER.custom;
  const from = cfg.fromName ? cfg.fromName + ' <' + cfg.from + '>' : cfg.from;
  const shared = (payload.attachments || []).filter(a => isFile(a.path))
    .map(a => ({ filename: a.name, path: a.path }));
  const delay = Math.max(Number(payload.delayMs) || 0, 0);
  const minDelay = Math.max(delay, 0);
  let transport = makeTransport(cfg, true);
  let sent = 0, failed = 0, done = 0, next = 0;
  const results = [];
  const started = Date.now();
  function progress(email, ok, error, atts) {
    done++;
    try {
      event.sender.send('send-progress', {
        index: done, total: recipients.length, email, ok, error, sent, failed,
        attachments: atts || [], elapsedMs: Date.now() - started,
        etaMs: done ? Math.round((Date.now() - started) / done * (recipients.length - done)) : 0
      });
    } catch (e) { /* window reloading; keep sending */ }
  }
  async function sendOne(r) {
    const vars = Object.assign({}, r.vars || {}, { email: r.email, name: (r.vars && r.vars.name) || r.name || '' });
    const { resolved, missing } = resolveRecipientAttachments(r, ctx);
    if (missing.length) {
      failed++;
      const error = 'Attachment not found for this row: ' + missing.join(', ') +
        '. Put the file next to the CSV or choose its folder in AZS Mail.';
      results.push({ email: r.email, ok: false, error });
      progress(r.email, false, error, []);
      return;
    }
    const attachments = shared.concat(resolved.map(f => ({ filename: f.name, path: f.path })));
    const mail = {
      from, to: r.email, cc: cfg.cc || undefined, bcc: cfg.bcc || undefined,
      replyTo: cfg.replyTo || undefined,
      subject: personalise(payload.subject, vars),
      text: payload.isHtml ? undefined : personalise(payload.body, vars),
      html: payload.isHtml ? personalise(payload.body, vars)
        : escapeHtml(personalise(payload.body, vars)).replace(/\n/g, '<br>'),
      attachments
    };
    let lastErr = null;
    for (let attempt = 1; attempt <= 4; attempt++) {
      if (cancelRequested) break;
      try {
        const info = await transport.sendMail(mail);
        sent++;
        results.push({ email: r.email, ok: true, id: info.messageId, attachments: attachments.map(a => a.filename) });
        progress(r.email, true, null, resolved.map(f => f.name));
        return;
      } catch (err) {
        lastErr = err;
        if (!isTransient(err) || attempt === 4) break;
        // Back off and recycle the pool so a throttled/dead connection
        // can never stall or kill the campaign.
        await sleep(Math.min(30000, 2000 * Math.pow(2, attempt - 1)) + Math.random() * 1000);
        try { transport.close(); } catch (e) {}
        transport = makeTransport(cfg, true);
      }
    }
    failed++;
    const error = friendlyError(lastErr, cfg);
    results.push({ email: r.email, ok: false, error });
    progress(r.email, false, error, resolved.map(f => f.name));
  }
  async function worker() {
    while (!cancelRequested) {
      const i = next++;
      if (i >= recipients.length) return;
      try { await sendOne(recipients[i]); }
      catch (err) { // a single bad row must never stop the other 1,999
        failed++;
        progress(recipients[i].email, false, friendlyError(err, cfg), []);
      }
      if (minDelay) await sleep(minDelay);
    }
  }
  const workers = [];
  const concurrency = Math.max(1, Math.min(tune.concurrency, recipients.length || 1));
  for (let w = 0; w < concurrency; w++) workers.push(worker());
  await Promise.all(workers);
  try { transport.close(); } catch (e) {}
  return { sent, failed, total: recipients.length, cancelled: cancelRequested, results };
});


// =====================================================================
// Microsoft OAuth2 sign-in + Microsoft Graph sending (v1.4.0)
// Works with personal Outlook accounts and Microsoft 365 work/school
// accounts such as @edf.edu.eg and @*.onmicrosoft.com - no app
// password and no SMTP AUTH required. Authorization Code flow with
// PKCE and a loopback redirect (http://localhost:8765/), delegated
// scopes: openid profile email offline_access User.Read Mail.Send.
// The user supplies their Azure app registration Client ID in the app.
// =====================================================================
const crypto = require('crypto');
const http = require('http');
const { shell, safeStorage } = require('electron');
const MS_REDIRECT = 'http://localhost:8765/';
const MS_SCOPES = 'openid profile email offline_access User.Read Mail.Send';
let msAccount = null; // { clientId, tenant, accessToken, refreshToken, expiresAt, user }
function msStorePath() { return path.join(app.getPath('userData'), 'ms-account.json'); }
function msSave() {
  try {
    if (!msAccount) { try { fs.unlinkSync(msStorePath()); } catch (e) {} return; }
    const data = JSON.stringify(msAccount);
    const payload = (safeStorage && safeStorage.isEncryptionAvailable())
      ? { enc: safeStorage.encryptString(data).toString('base64') }
      : { plain: data };
    fs.writeFileSync(msStorePath(), JSON.stringify(payload), { mode: 0o600 });
  } catch (e) { console.error('[AZS] msSave', e); }
}
function msLoad() {
  try {
    const payload = JSON.parse(fs.readFileSync(msStorePath(), 'utf8'));
    const data = payload.enc
      ? safeStorage.decryptString(Buffer.from(payload.enc, 'base64'))
      : payload.plain;
    msAccount = JSON.parse(data);
  } catch (e) { msAccount = null; }
  return msAccount;
}
msLoad();
function b64url(buf) { return buf.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
async function msTokenRequest(tenant, params) {
  const res = await fetch('https://login.microsoftonline.com/' + encodeURIComponent(tenant || 'common') + '/oauth2/v2.0/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams(params).toString()
  });
  const json = await res.json().catch(() => ({}));
  if (!res.ok) {
    const hint = /AADSTS65001|consent/i.test(JSON.stringify(json))
      ? ' Your organisation (for example edf.edu.eg) may need an administrator to grant consent for Mail.Send.' : '';
    throw new Error((json.error_description || json.error || ('Microsoft sign-in failed (' + res.status + ')')) + hint);
  }
  return json;
}
async function msFetchMe(accessToken) {
  const res = await fetch('https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName', {
    headers: { Authorization: 'Bearer ' + accessToken }
  });
  if (!res.ok) throw new Error('Signed in, but Microsoft Graph could not read the account (' + res.status + ').');
  const me = await res.json();
  return { name: me.displayName || '', email: me.mail || me.userPrincipalName || '' };
}
async function msEnsureToken() {
  if (!msAccount) throw new Error('Not signed in to Microsoft. Use "Sign in with Microsoft" in step 1.');
  if (msAccount.accessToken && Date.now() < (msAccount.expiresAt || 0) - 120000) return msAccount.accessToken;
  if (!msAccount.refreshToken) throw new Error('Microsoft session expired. Please sign in again.');
  const tok = await msTokenRequest(msAccount.tenant, {
    client_id: msAccount.clientId, grant_type: 'refresh_token',
    refresh_token: msAccount.refreshToken, scope: MS_SCOPES
  });
  msAccount.accessToken = tok.access_token;
  if (tok.refresh_token) msAccount.refreshToken = tok.refresh_token;
  msAccount.expiresAt = Date.now() + (Number(tok.expires_in) || 3600) * 1000;
  msSave();
  return msAccount.accessToken;
}
ipcMain.handle('ms-status', async () => {
  if (!msAccount) return { signedIn: false };
  return { signedIn: true, clientId: msAccount.clientId, tenant: msAccount.tenant, user: msAccount.user };
});
ipcMain.handle('ms-logout', async () => { msAccount = null; msSave(); return { signedIn: false }; });
ipcMain.handle('ms-login', async (_e, opts) => {
  const clientId = String((opts && opts.clientId) || '').trim();
  const tenant = String((opts && opts.tenant) || 'common').trim() || 'common';
  if (!/^[0-9a-fA-F-]{36}$/.test(clientId)) {
    return { ok: false, message: 'Enter your Azure app registration Client ID (a GUID) first. In Azure Portal: App registrations -> New registration -> add redirect URI http://localhost:8765/ (Mobile and desktop applications), enable public client flows, and add delegated Microsoft Graph permissions User.Read and Mail.Send.' };
  }
  const verifier = b64url(crypto.randomBytes(48));
  const challenge = b64url(crypto.createHash('sha256').update(verifier).digest());
  const state = b64url(crypto.randomBytes(16));
  const authUrl = 'https://login.microsoftonline.com/' + encodeURIComponent(tenant) + '/oauth2/v2.0/authorize?' +
    new URLSearchParams({
      client_id: clientId, response_type: 'code', redirect_uri: MS_REDIRECT,
      response_mode: 'query', scope: MS_SCOPES, state,
      code_challenge: challenge, code_challenge_method: 'S256', prompt: 'select_account'
    }).toString();
  const code = await new Promise((resolve, reject) => {
    const server = http.createServer((req, res) => {
      try {
        const url = new URL(req.url, MS_REDIRECT);
        const err = url.searchParams.get('error');
        const gotCode = url.searchParams.get('code');
        const gotState = url.searchParams.get('state');
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        res.end('<html><body style="font-family:Segoe UI,Arial;text-align:center;padding:48px;background:#171208;color:#fbf7ec"><h2>AZS Mail</h2><p>' +
          (gotCode ? 'Microsoft sign-in complete. You can close this tab and return to AZS Mail.' : 'Sign-in was not completed. Return to AZS Mail and try again.') +
          '</p></body></html>');
        server.close();
        if (err) reject(new Error(url.searchParams.get('error_description') || err));
        else if (!gotCode) reject(new Error('Microsoft did not return an authorization code.'));
        else if (gotState !== state) reject(new Error('Sign-in state mismatch. Please try again.'));
        else resolve(gotCode);
      } catch (e) { try { server.close(); } catch (_) {} reject(e); }
    });
    server.on('error', e => reject(new Error('Could not open the local sign-in listener on port 8765 (' + e.message + '). Close anything using that port and try again.')));
    server.listen(8765, '127.0.0.1', () => { shell.openExternal(authUrl); });
    setTimeout(() => { try { server.close(); } catch (e) {} reject(new Error('Microsoft sign-in timed out after 5 minutes.')); }, 300000);
  }).catch(e => ({ __error: e }));
  if (code && code.__error) return { ok: false, message: code.__error.message };
  try {
    const tok = await msTokenRequest(tenant, {
      client_id: clientId, grant_type: 'authorization_code', code,
      redirect_uri: MS_REDIRECT, code_verifier: verifier, scope: MS_SCOPES
    });
    const user = await msFetchMe(tok.access_token);
    msAccount = {
      clientId, tenant, user,
      accessToken: tok.access_token, refreshToken: tok.refresh_token || '',
      expiresAt: Date.now() + (Number(tok.expires_in) || 3600) * 1000
    };
    msSave();
    if (mainWindow && !mainWindow.isDestroyed()) mainWindow.focus();
    return { ok: true, user, message: 'Signed in to Microsoft as ' + (user.email || user.name) + '. Sending will use Microsoft Graph - no app password or SMTP AUTH needed.' };
  } catch (e) { return { ok: false, message: e.message }; }
});
const MIME = { pdf:'application/pdf', png:'image/png', jpg:'image/jpeg', jpeg:'image/jpeg', gif:'image/gif', doc:'application/msword', docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document', xls:'application/vnd.ms-excel', xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', ppt:'application/vnd.ms-powerpoint', pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation', zip:'application/zip', txt:'text/plain', csv:'text/csv' };
function graphRecipients(list) {
  return String(list || '').split(/[;,]/).map(s => s.trim()).filter(Boolean)
    .map(address => ({ emailAddress: { address } }));
}
async function graphSendOne(token, payload, r, ctx, shared) {
  const vars = Object.assign({}, r.vars || {}, { email: r.email, name: (r.vars && r.vars.name) || r.name || '' });
  const { resolved, missing } = resolveRecipientAttachments(r, ctx);
  if (missing.length) throw new Error('Attachment not found for this row: ' + missing.join(', '));
  const files = shared.concat(resolved);
  const totalBytes = files.reduce((sum, f) => sum + (f.size || 0), 0);
  if (totalBytes > 3.5 * 1024 * 1024) {
    throw new Error('Attachments total ' + (totalBytes / 1048576).toFixed(1) + ' MB, above the Microsoft Graph inline limit (~3.5 MB). Reduce the files or send this row via SMTP.');
  }
  const message = {
    subject: personalise(payload.subject, vars),
    body: { contentType: payload.isHtml ? 'HTML' : 'Text', content: personalise(payload.body, vars) },
    toRecipients: [{ emailAddress: { address: r.email, name: r.name || undefined } }],
    attachments: files.map(f => ({
      '@odata.type': '#microsoft.graph.fileAttachment',
      name: f.name,
      contentType: MIME[path.extname(f.name).slice(1).toLowerCase()] || 'application/octet-stream',
      contentBytes: fs.readFileSync(f.path).toString('base64')
    }))
  };
  const cc = graphRecipients(payload.config && payload.config.cc);
  const bcc = graphRecipients(payload.config && payload.config.bcc);
  if (cc.length) message.ccRecipients = cc;
  if (bcc.length) message.bccRecipients = bcc;
  if (payload.config && payload.config.replyTo) message.replyTo = graphRecipients(payload.config.replyTo);
  let lastErr = null;
  for (let attempt = 1; attempt <= 4; attempt++) {
    if (cancelRequested) throw new Error('Cancelled');
    const res = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', {
      method: 'POST',
      headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
      body: JSON.stringify({ message, saveToSentItems: true })
    });
    if (res.status === 202) return resolved.map(f => f.name);
    const json = await res.json().catch(() => ({}));
    const msg = (json.error && (json.error.message || json.error.code)) || ('Microsoft Graph error ' + res.status);
    lastErr = new Error(msg);
    if (res.status === 401 && attempt === 1) { token = await msEnsureTokenForce(); continue; }
    if ((res.status === 429 || res.status >= 500) && attempt < 4) {
      const retryAfter = Number(res.headers.get('retry-after')) || 0;
      await sleep(Math.max(retryAfter * 1000, 2000 * Math.pow(2, attempt - 1)));
      continue;
    }
    break;
  }
  throw lastErr || new Error('Microsoft Graph send failed');
}
async function msEnsureTokenForce() {
  if (msAccount) msAccount.expiresAt = 0;
  return msEnsureToken();
}
ipcMain.handle('send-graph', async (event, payload) => {
  cancelRequested = false;
  const recipients = payload.recipients || [];
  const ctx = { csvDir: payload.csvDir || '', folderDir: payload.folderDir || '', folderFiles: payload.folderFiles || [] };
  const shared = (payload.attachments || []).filter(a => isFile(a.path));
  const delay = Math.max(Number(payload.delayMs) || 0, 0);
  let token = await msEnsureToken();
  let sent = 0, failed = 0, done = 0, next = 0;
  const results = [];
  const started = Date.now();
  function progress(email, ok, error, atts) {
    done++;
    try {
      event.sender.send('send-progress', {
        index: done, total: recipients.length, email, ok, error, sent, failed,
        attachments: atts || [], elapsedMs: Date.now() - started,
        etaMs: done ? Math.round((Date.now() - started) / done * (recipients.length - done)) : 0
      });
    } catch (e) {}
  }
  async function worker() {
    while (!cancelRequested) {
      const i = next++;
      if (i >= recipients.length) return;
      const r = recipients[i];
      try {
        if (Date.now() > (msAccount.expiresAt || 0) - 120000) token = await msEnsureToken();
        const atts = await graphSendOne(token, payload, r, ctx, shared);
        sent++; results.push({ email: r.email, ok: true, attachments: atts });
        progress(r.email, true, null, atts);
      } catch (err) {
        failed++; results.push({ email: r.email, ok: false, error: err.message });
        progress(r.email, false, err.message, []);
      }
      if (delay) await sleep(delay);
    }
  }
  const workers = [];
  for (let w = 0; w < Math.max(1, Math.min(3, recipients.length || 1)); w++) workers.push(worker());
  await Promise.all(workers);
  return { sent, failed, total: recipients.length, cancelled: cancelRequested, results, via: 'Microsoft Graph', account: msAccount && msAccount.user };
});


// =====================================================================
// v1.4.1 fix: EADDRINUSE on port 8765 during Microsoft sign-in.
// The sign-in listener now (a) is reused if a sign-in is already in
// progress instead of opening a second listener, and (b) automatically
// falls back to another free port (8766, 8767, then an OS-assigned
// ephemeral port) when 8765 is taken by another app or a leftover
// process. The actual port is used in the redirect URI; Microsoft
// Entra treats loopback redirect URIs as port-flexible when
// http://localhost/ is registered (registering http://localhost:8765/
// also keeps working for the normal case).
// =====================================================================
let msLoginPromise = null;
function msListen(handler) {
  const candidates = [8765, 8766, 8767, 0]; // 0 = any free port chosen by the OS
  return new Promise((resolve, reject) => {
    let index = 0;
    function attempt() {
      const server = http.createServer(handler);
      server.once('error', err => {
        if (err && err.code === 'EADDRINUSE' && index < candidates.length - 1) {
          index++; attempt(); // port busy: automatically try the next free one
        } else reject(err);
      });
      server.listen(candidates[index], '127.0.0.1', () => {
        resolve({ server, port: server.address().port });
      });
    }
    attempt();
  });
}
async function msLoginWithFreePort(opts) {
  const clientId = String((opts && opts.clientId) || '').trim();
  const tenant = String((opts && opts.tenant) || 'common').trim() || 'common';
  if (!/^[0-9a-fA-F-]{36}$/.test(clientId)) {
    return { ok: false, message: 'Enter your Azure app registration Client ID (a GUID) first. In Azure Portal: App registrations -> New registration -> add redirect URI http://localhost/ (Mobile and desktop applications; any local port is accepted), enable public client flows, and add delegated Microsoft Graph permissions User.Read and Mail.Send.' };
  }
  const verifier = b64url(crypto.randomBytes(48));
  const challenge = b64url(crypto.createHash('sha256').update(verifier).digest());
  const state = b64url(crypto.randomBytes(16));
  let redirectUri = MS_REDIRECT;
  let settle;
  const codePromise = new Promise((resolve, reject) => { settle = { resolve, reject }; });
  const handler = (req, res) => {
    try {
      const url = new URL(req.url, redirectUri);
      if (url.pathname !== '/' && !url.searchParams.get('code') && !url.searchParams.get('error')) {
        res.writeHead(404); res.end(); return; // ignore favicon etc., keep listening
      }
      const err = url.searchParams.get('error');
      const gotCode = url.searchParams.get('code');
      const gotState = url.searchParams.get('state');
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      res.end('<html><body style="font-family:Segoe UI,Arial;text-align:center;padding:48px;background:#171208;color:#fbf7ec"><h2>AZS Mail</h2><p>' +
        (gotCode ? 'Microsoft sign-in complete. You can close this tab and return to AZS Mail.' : 'Sign-in was not completed. Return to AZS Mail and try again.') +
        '</p></body></html>');
      if (err) settle.reject(new Error(url.searchParams.get('error_description') || err));
      else if (!gotCode) settle.reject(new Error('Microsoft did not return an authorization code.'));
      else if (gotState !== state) settle.reject(new Error('Sign-in state mismatch. Please try again.'));
      else settle.resolve(gotCode);
    } catch (e) { settle.reject(e); }
  };
  let server = null;
  let timer = null;
  try {
    const listening = await msListen(handler);
    server = listening.server;
    redirectUri = 'http://localhost:' + listening.port + '/';
    const authUrl = 'https://login.microsoftonline.com/' + encodeURIComponent(tenant) + '/oauth2/v2.0/authorize?' +
      new URLSearchParams({
        client_id: clientId, response_type: 'code', redirect_uri: redirectUri,
        response_mode: 'query', scope: MS_SCOPES, state,
        code_challenge: challenge, code_challenge_method: 'S256', prompt: 'select_account'
      }).toString();
    timer = setTimeout(() => settle.reject(new Error('Microsoft sign-in timed out after 5 minutes.')), 300000);
    await shell.openExternal(authUrl);
    const code = await codePromise;
    const tok = await msTokenRequest(tenant, {
      client_id: clientId, grant_type: 'authorization_code', code,
      redirect_uri: redirectUri, code_verifier: verifier, scope: MS_SCOPES
    });
    const user = await msFetchMe(tok.access_token);
    msAccount = {
      clientId, tenant, user,
      accessToken: tok.access_token, refreshToken: tok.refresh_token || '',
      expiresAt: Date.now() + (Number(tok.expires_in) || 3600) * 1000
    };
    msSave();
    if (mainWindow && !mainWindow.isDestroyed()) mainWindow.focus();
    return { ok: true, user, port: listening.port,
      message: 'Signed in to Microsoft as ' + (user.email || user.name) + '. Sending will use Microsoft Graph - no app password or SMTP AUTH needed.' };
  } catch (e) {
    const friendly = (e && e.code === 'EADDRINUSE')
      ? 'All local sign-in ports are busy. Close other apps using ports 8765-8767 and try again.'
      : e.message;
    return { ok: false, message: friendly };
  } finally {
    if (timer) clearTimeout(timer);
    if (server) { try { server.close(); } catch (e) {} }
  }
}
// Replace the original fixed-port handler with the resilient one.
ipcMain.removeHandler('ms-login');
ipcMain.handle('ms-login', async (_e, opts) => {
  if (msLoginPromise) return msLoginPromise; // reuse the listener already waiting
  msLoginPromise = msLoginWithFreePort(opts);
  try { return await msLoginPromise; }
  finally { msLoginPromise = null; }
});
