const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs');
const nodemailer = require('nodemailer');

function createWindow() {
  const iconPath = path.join(__dirname, 'assets', 'logo.png');
  const win = new BrowserWindow({
    width: 1340, height: 900, minWidth: 1080, minHeight: 720,
    title: 'AZS Mail', backgroundColor: '#0a0f24', autoHideMenuBar: true,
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

ipcMain.handle('pick-attachments', async () => {
  const res = await dialog.showOpenDialog({ title: 'Choose attachments', properties: ['openFile', 'multiSelections'] });
  if (res.canceled) return [];
  return res.filePaths.map(p => {
    let size = 0; try { size = fs.statSync(p).size; } catch (e) {}
    return { path: p, name: path.basename(p), size };
  });
});
ipcMain.handle('pick-csv', async () => {
  const res = await dialog.showOpenDialog({
    title: 'Choose recipients CSV', properties: ['openFile'],
    filters: [{ name: 'CSV files', extensions: ['csv', 'txt'] }]
  });
  if (res.canceled || !res.filePaths.length) return null;
  const p = res.filePaths[0];
  return { name: path.basename(p), text: fs.readFileSync(p, 'utf8') };
});
ipcMain.handle('test-connection', async (_e, cfg) => {
  try { await makeTransport(cfg).verify(); return { ok: true, message: 'SMTP connection verified successfully.' }; }
  catch (err) { return { ok: false, message: err.message }; }
});
ipcMain.handle('send-mail', async (event, payload) => {
  const cfg = payload.config || {};
  const recipients = payload.recipients || [];
  const transport = makeTransport(cfg);
  const from = cfg.fromName ? cfg.fromName + ' <' + cfg.from + '>' : cfg.from;
  const attachments = (payload.attachments || []).map(a => ({ filename: a.name, path: a.path }));
  let sent = 0, failed = 0; const results = [];
  for (let i = 0; i < recipients.length; i++) {
    const r = recipients[i];
    const vars = Object.assign({}, r.vars || {}, { email: r.email, name: (r.vars && r.vars.name) || r.name || '' });
    const subject = personalise(payload.subject, vars);
    const body = personalise(payload.body, vars);
    try {
      const info = await transport.sendMail({
        from, to: r.email, cc: cfg.cc || undefined, bcc: cfg.bcc || undefined,
        replyTo: cfg.replyTo || undefined, subject,
        text: payload.isHtml ? undefined : body,
        html: payload.isHtml ? body : escapeHtml(body).replace(/\n/g, '<br>'),
        attachments
      });
      sent++; results.push({ email: r.email, ok: true, id: info.messageId });
      event.sender.send('send-progress', { index: i + 1, total: recipients.length, email: r.email, ok: true, sent, failed });
    } catch (err) {
      failed++; results.push({ email: r.email, ok: false, error: err.message });
      event.sender.send('send-progress', { index: i + 1, total: recipients.length, email: r.email, ok: false, error: err.message, sent, failed });
    }
    const delay = Math.max(0, Number(payload.delayMs) || 0);
    if (delay && i < recipients.length - 1) await sleep(delay);
  }
  transport.close();
  return { sent, failed, total: recipients.length, results };
});
