const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const nodemailer = require('nodemailer');

function createWindow() {
  const iconPath = path.join(__dirname, 'assets', 'logo.png');
  const win = new BrowserWindow({
    width: 1400, height: 920, minWidth: 1120, minHeight: 720,
    title: 'AZS Mail', backgroundColor: '#0b1026', autoHideMenuBar: true,
    icon: fs.existsSync(iconPath) ? iconPath : undefined,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true, nodeIntegration: false
    }
  });
  win.loadFile(path.join(__dirname, 'renderer', 'index.html'));
}
app.whenReady().then(createWindow);
app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) createWindow(); });

function makeTransport(cfg) {
  const port = Number(cfg.port) || 587;
  return nodemailer.createTransport({
    host: String(cfg.host || '').trim(), port,
    secure: cfg.secure === true || port === 465,
    auth: cfg.user ? { user: cfg.user, pass: cfg.pass || '' } : undefined,
    tls: { rejectUnauthorized: cfg.rejectUnauthorized !== false }
  });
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
// Split an Attachment cell into individual file specs. Supports several
// files per row separated by ; or | (commas belong to the CSV itself).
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
// Resolve one Attachment value for one CSV row. Tries, in order: the path as
// written (absolute or relative), relative to the CSV file's folder, relative
// to the chosen attachments folder, an "attachments" sub-folder next to the
// CSV, and finally a file-name match inside the chosen folder (recursive).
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
  if (depth < 0 || out.length > 5000) return out;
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
  try { await makeTransport(cfg).verify(); return { ok: true, message: 'SMTP connection verified successfully.' }; }
  catch (err) { return { ok: false, message: err.message }; }
});
ipcMain.handle('send-mail', async (event, payload) => {
  const cfg = payload.config || {};
  const recipients = payload.recipients || [];
  const ctx = { csvDir: payload.csvDir || '', folderDir: payload.folderDir || '', folderFiles: payload.folderFiles || [] };
  const transport = makeTransport(cfg);
  const from = cfg.fromName ? cfg.fromName + ' <' + cfg.from + '>' : cfg.from;
  const shared = (payload.attachments || []).filter(a => isFile(a.path))
    .map(a => ({ filename: a.name, path: a.path }));
  let sent = 0, failed = 0; const results = [];
  for (let i = 0; i < recipients.length; i++) {
    const r = recipients[i];
    const vars = Object.assign({}, r.vars || {}, { email: r.email, name: (r.vars && r.vars.name) || r.name || '' });
    const subject = personalise(payload.subject, vars);
    const body = personalise(payload.body, vars);
    const { resolved, missing } = resolveRecipientAttachments(r, ctx);
    try {
      if (missing.length) {
        throw new Error('Attachment not found for this row: ' + missing.join(', ') +
          '. Put the file next to the CSV or choose its folder in AZS Mail.');
      }
      const attachments = shared.concat(resolved.map(f => ({ filename: f.name, path: f.path })));
      const info = await transport.sendMail({
        from, to: r.email, cc: cfg.cc || undefined, bcc: cfg.bcc || undefined,
        replyTo: cfg.replyTo || undefined, subject,
        text: payload.isHtml ? undefined : body,
        html: payload.isHtml ? body : escapeHtml(body).replace(/\n/g, '<br>'),
        attachments
      });
      sent++; results.push({ email: r.email, ok: true, id: info.messageId, attachments: attachments.map(a => a.filename) });
      event.sender.send('send-progress', { index: i + 1, total: recipients.length, email: r.email, ok: true, sent, failed, attachments: resolved.map(f => f.name) });
    } catch (err) {
      failed++; results.push({ email: r.email, ok: false, error: err.message });
      event.sender.send('send-progress', { index: i + 1, total: recipients.length, email: r.email, ok: false, error: err.message, sent, failed, attachments: resolved.map(f => f.name) });
    }
    const delay = Math.max(0, Number(payload.delayMs) || 0);
    if (delay && i < recipients.length - 1) await sleep(delay);
  }
  transport.close();
  return { sent, failed, total: recipients.length, results };
});
