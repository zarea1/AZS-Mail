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
