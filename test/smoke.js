'use strict';
/**
 * AZS Mail v2 core smoke tests. Run: node test/smoke.js
 * No real account, no real email: SMTP and Microsoft are local mock servers.
 * The real activation code is never used; a synthetic code/hash is injected.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const os = require('os');
const path = require('path');
const net = require('net');
const http = require('http');
const crypto = require('crypto');

const { LockManager, sha256Hex, normalizeActivation } = require('../lib/lock');
const data = require('../lib/data');
const { createZipBuffer, extractZipBuffer } = require('../lib/zip');
const { HistoryStore } = require('../lib/history');
const smtp = require('../lib/smtp');
const { MicrosoftManager, resolveTenant, DEFAULT_CLIENT_ID, explainMicrosoftError, buildLoginHints, buildAdminConsentUrl, buildItConsentPackage, enterpriseSetupGuide, fallbackRoutes } = require('../lib/microsoft');
const { OutlookComBridge, validateSendRequest, BRIDGE_SCRIPT } = require('../lib/outlook-com');
const { createHandlers } = require('../lib/ipc');
const { isAllowedExternalUrl } = require('../lib/util');

const tmp = () => fs.mkdtempSync(path.join(os.tmpdir(), 'azs-test-'));
const fakeEncryptor = {
  isAvailable: () => true,
  encrypt: (s) => Buffer.from('enc:' + Buffer.from(s).toString('base64')),
  decrypt: (b) => Buffer.from(b.toString().slice(4), 'base64').toString(),
};
const noEncryptor = { isAvailable: () => false, encrypt: () => { throw new Error('no'); }, decrypt: () => { throw new Error('no'); } };

/* ================= LOCK ================= */
const SYNTHETIC_CODE = 'TEST-CODE-1234';
const SYNTHETIC_HASH = sha256Hex(normalizeActivation(SYNTHETIC_CODE));

test('lock: activation normalization, personal code, recovery, change', () => {
  const dir = tmp();
  const lock = new LockManager({ file: path.join(dir, 'lock.json'), encryptor: fakeEncryptor, activationHash: SYNTHETIC_HASH });
  let st = lock.status();
  assert.equal(st.activationRequired, true);
  assert.equal(st.personalCodeConfigured, false);
  assert.equal(st.unlocked, false);
  // setup before activation is refused
  assert.equal(lock.setupLock({ code: '1234', confirmCode: '1234' }).ok, false);
  // wrong code rejected, attempts counted
  assert.equal(lock.unlock('WRONG-CODE').ok, false);
  assert.equal(lock.status().attemptsRemaining, 4);
  // normalization: whitespace removed, letters uppercased, hyphens preserved
  assert.equal(lock.unlock(' test-code-1234 ').ok, true);
  assert.equal(lock.status().activationRequired, false);
  // hyphen removal must NOT match
  lock.lockNow();
  assert.equal(lock.unlock('TESTCODE1234').ok, false);
  assert.equal(lock.unlock('TEST - CODE - 1234').ok, true);
  // set personal code, then unlock with it
  assert.equal(lock.setupLock({ code: 'my-pin-9', confirmCode: 'my-pin-9' }).ok, true);
  lock.lockNow();
  assert.equal(lock.unlock('my-pin-9').via, 'personal');
  // change code requires current (personal or activation)
  assert.equal(lock.changeLockCode({ currentCode: 'nope', newCode: 'new-pin-1', confirmCode: 'new-pin-1' }).ok, false);
  assert.equal(lock.changeLockCode({ currentCode: SYNTHETIC_CODE, newCode: 'new-pin-1', confirmCode: 'new-pin-1' }).ok, true);
  lock.lockNow();
  assert.equal(lock.unlock('my-pin-9').ok, false);
  // fixed activation still works as recovery/master and can reset personal code
  const rec = lock.unlockWithRecovery({ recoveryKey: 'test-code-1234', newCode: 'reset-pin', confirmCode: 'reset-pin' });
  assert.equal(rec.ok, true);
  lock.lockNow();
  assert.equal(lock.unlock('reset-pin').ok, true);
  // persisted file contains neither code nor personal code in plaintext
  const raw = fs.readFileSync(path.join(dir, 'lock.json'), 'utf8');
  assert.ok(!raw.includes(SYNTHETIC_CODE) && !raw.includes('reset-pin'));
});

test('lock: persistent rate limit / lockout and auto-lock', () => {
  const dir = tmp();
  let now = 1_000_000;
  const opts = () => ({
    file: path.join(dir, 'lock.json'), activationHash: SYNTHETIC_HASH,
    now: () => now, maxAttempts: 3, baseLockoutMs: 60_000,
  });
  const lock = new LockManager(opts());
  lock.unlock('bad1'); lock.unlock('bad2');
  const third = lock.unlock('bad3');
  assert.equal(third.ok, false);
  assert.ok(third.lockedUntil > now);
  // even the correct code is refused during lockout
  assert.equal(lock.unlock(SYNTHETIC_CODE).ok, false);
  // lockout persists across manager instances (app restart)
  const lock2 = new LockManager(opts());
  assert.equal(lock2.unlock(SYNTHETIC_CODE).ok, false);
  now += 61_000;
  assert.equal(lock2.unlock(SYNTHETIC_CODE).ok, true);
  // auto-lock after idle period
  assert.equal(lock2.setAutoLock(5).ok, true);
  now += 6 * 60_000;
  assert.equal(lock2.isUnlocked(), false);
  assert.equal(lock2.status().unlocked, false);
});

test('lock gate: IPC feature/data handlers blocked while locked', async () => {
  const dir = tmp();
  const lock = new LockManager({ file: path.join(dir, 'lock.json'), activationHash: SYNTHETIC_HASH });
  const history = new HistoryStore(dir, {});
  const microsoft = new MicrosoftManager({ tokenFile: path.join(dir, 'ms.json') });
  const { dispatch } = createHandlers({ lock, history, microsoft, userDataDir: dir });
  for (const name of ['getHistory', 'getSettings', 'saveSettings', 'msStatus', 'msLogin', 'msTestConnection', 'enterpriseGuide', 'itConsentPackage', 'exportItPackage', 'outlookDetect', 'outlookTest', 'sendOutlookCom',
    'sendMail', 'sendGraph', 'pickAttachments', 'pickFolder', 'pickDataFile',
    'parseDataFile', 'parsePastedData', 'getDraft', 'saveDraft', 'downloadTemplate',
    'extractZipAttachments', 'matchAttachments', 'resumeCampaign', 'setupLock',
    'changeLockCode', 'openExternal', 'exportHistory', 'clearHistory']) {
    await assert.rejects(() => dispatch(name, {}), /مقفل/, `${name} must be gated`);
  }
  assert.equal((await dispatch('lockStatus')).unlocked, false);
  assert.equal((await dispatch('unlock', { code: SYNTHETIC_CODE })).ok, true);
  const hist = await dispatch('getHistory');
  assert.equal(hist.stats.totalCampaigns, 0);
  assert.equal((await dispatch('msStatus')).connected, false);
});

/* ================= IMPORT ================= */
test('import: CSV/TSV/TXT/XLSX, paste table/emails, mapping, dedupe/invalid', () => {
  const csv = 'name,email,company,attachment\n"Zarea, Ahmed",AHMED@example.com,EDF,a.pdf\nMona,mona@example.com,,b.pdf\nDup,ahmed@example.com,,\nBad,not-an-email,,\n';
  const parsedCsv = data.parseDataText(csv, 'r.csv');
  assert.equal(parsedCsv.detectedMapping.email, 'email');
  assert.equal(parsedCsv.rows[0].name, 'Zarea, Ahmed');
  const preview = data.previewRecipients(parsedCsv.rows, parsedCsv.detectedMapping);
  assert.equal(preview.validCount, 2);
  assert.equal(preview.duplicateCount, 1);
  assert.equal(preview.invalidCount, 1);
  assert.equal(preview.recipients[0].email, 'ahmed@example.com');

  const tsv = data.parseDataText('الاسم\tالبريد الإلكتروني\nأحمد\tahmed@example.com\n', 'r.tsv');
  assert.equal(tsv.detectedMapping.email, 'البريد الإلكتروني');
  assert.equal(tsv.detectedMapping.name, 'الاسم');

  const txt = data.parseDataText('one@example.com\ntwo@example.com\n', 'r.txt');
  assert.equal(txt.rows.length, 2);
  assert.equal(txt.detectedMapping.email, 'email');

  // Excel-style XLSX with sharedStrings (fixture built locally)
  const xlsx = createZipBuffer([
    { name: '[Content_Types].xml', data: '<Types/>' },
    { name: 'xl/workbook.xml', data: '<workbook xmlns:r="urn:x"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>' },
    { name: 'xl/_rels/workbook.xml.rels', data: '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>' },
    { name: 'xl/sharedStrings.xml', data: '<sst><si><t>name</t></si><si><t>email</t></si><si><t>Ahmed</t></si><si><t>ahmed@example.com</t></si></sst>' },
    { name: 'xl/worksheets/sheet1.xml', data: '<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row><row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>3</v></c></row></sheetData></worksheet>' },
  ]);
  const parsedXlsx = data.parseDataBuffer(xlsx, 'r.xlsx');
  assert.deepEqual(parsedXlsx.headers, ['name', 'email']);
  assert.equal(parsedXlsx.rows[0].email, 'ahmed@example.com');

  // generated template round-trips for every format
  for (const fmt of ['csv', 'tsv', 'txt', 'xlsx']) {
    const tpl = data.generateTemplate(fmt);
    const back = data.parseDataBuffer(tpl.buffer, tpl.name);
    assert.ok(back.headers.includes('email'), fmt);
    assert.equal(back.rows[0].email, 'example@example.com', fmt);
  }

  const pasteEmails = data.parsePastedData('Ahmed Zarea <ahmed@example.com>\nmona@example.com\nbad-line');
  const pv = data.previewRecipients(pasteEmails.rows, pasteEmails.detectedMapping);
  assert.equal(pv.validCount, 2);
  assert.equal(pv.invalidCount, 1);
  assert.equal(pv.recipients[0].name, 'Ahmed Zarea');

  const pasteTable = data.parsePastedData('name\temail\tcity\nAhmed\tahmed@example.com\tCairo\n');
  assert.equal(pasteTable.detectedMapping.city, 'city');
  assert.equal(pasteTable.rows[0].city, 'Cairo');

  // manual mapping override + manual entries
  const manual = data.normalizeManualData([{ email: 'x@example.com', name: 'X' }, 'Y <y@example.com>']);
  assert.equal(data.previewRecipients(manual.rows, manual.detectedMapping).validCount, 2);
  const remapped = data.previewRecipients(
    [{ contact: 'z@example.com', person: 'Zed' }], { email: 'contact', name: 'person' });
  assert.equal(remapped.recipients[0].name, 'Zed');

  // personalisation
  assert.equal(
    data.renderTemplate('Hello {{name}} from {{company}} ({{missing}})',
      { email: 'a@b.co', name: 'Ahmed', company: 'EDF', fields: {} }),
    'Hello Ahmed from EDF ()');
});

test('attachments: per-row column, folder auto-match by email/local-part, validate', () => {
  const dir = tmp();
  const folder = path.join(dir, 'files'); fs.mkdirSync(folder);
  fs.writeFileSync(path.join(folder, 'report.pdf'), 'R');
  fs.writeFileSync(path.join(folder, 'ahmed.zarea.pdf'), 'A');
  fs.writeFileSync(path.join(folder, 'mona@example.com.pdf'), 'M');
  const folderFiles = fs.readdirSync(folder).map((n) => ({ path: path.join(folder, n), name: n }));
  const recipients = [
    { email: 'ahmed.zarea@example.com', attachment: 'report.pdf' },
    { email: 'mona@example.com', attachment: '' },
    { email: 'ghost@example.com', attachment: 'missing.pdf' },
  ];
  const matches = data.matchAttachments({ recipients, folderDir: folder, folderFiles, csvDir: dir });
  assert.deepEqual(matches[0].attachments.map((a) => a.name).sort(), ['ahmed.zarea.pdf', 'report.pdf']);
  assert.deepEqual(matches[1].attachments.map((a) => a.name), ['mona@example.com.pdf']);
  assert.equal(matches[2].missing.length, 1);
  const v = data.validateAttachments({ shared: [path.join(folder, 'report.pdf'), path.join(folder, 'nope.pdf')] });
  assert.equal(v.ok, false);
  assert.equal(v.problems.length, 1);
});

test('zip: safe extraction rejects slip/absolute/symlink/oversize', () => {
  const dir = tmp();
  const dest = path.join(dir, 'out');
  const zip = createZipBuffer([
    { name: 'good/file.txt', data: 'hello' },
    { name: '../evil.txt', data: 'evil' },
    { name: '/abs.txt', data: 'evil' },
    { name: 'C:\\win.txt', data: 'evil' },
    { name: 'link.txt', data: 'target', externalAttrs: (0o120777 << 16) >>> 0 },
    { name: 'big.bin', data: Buffer.alloc(2048, 1) },
  ]);
  const result = extractZipBuffer(zip, dest, { maxFileBytes: 1024 });
  assert.deepEqual(result.files.map((f) => f.relativePath), ['good/file.txt']);
  assert.equal(result.rejected.length, 5);
  assert.ok(!fs.existsSync(path.join(dir, 'evil.txt')));
  assert.equal(fs.readFileSync(path.join(dest, 'good', 'file.txt'), 'utf8'), 'hello');
  // count limit
  const many = createZipBuffer([1, 2, 3].map((i) => ({ name: `f${i}.txt`, data: 'x' })));
  const limited = extractZipBuffer(many, path.join(dir, 'out2'), { maxFiles: 2 });
  assert.equal(limited.files.length, 2);
  assert.equal(limited.rejected.length, 1);
});

/* ================= HISTORY / DRAFT / RESUME ================= */
test('history: stats, daily aggregation, draft strips secrets', () => {
  const dir = tmp();
  let now = Date.parse('2026-12-30T10:00:00Z');
  const history = new HistoryStore(dir, { now: () => now });
  const c1 = history.beginCampaign({
    via: 'smtp-gmail', account: 'a@example.com', subject: 'S1',
    recipients: [{ email: 'x@example.com' }, { email: 'y@example.com' }],
  });
  history.recordResult(c1.id, { email: 'x@example.com', ok: true, status: 'accepted', attachments: [] });
  history.recordResult(c1.id, { email: 'y@example.com', ok: false, status: 'failed', error: 'boom', attachments: [] });
  history.finishCampaign(c1.id, {});
  now = Date.parse('2026-12-31T10:00:00Z');
  const c2 = history.beginCampaign({ via: 'microsoft-graph', subject: 'S2', recipients: [{ email: 'z@example.com' }] });
  history.recordResult(c2.id, { email: 'z@example.com', ok: true, status: 'accepted', attachments: [] });
  history.finishCampaign(c2.id, {});
  const h = history.getHistory();
  assert.equal(h.stats.totalCampaigns, 2);
  assert.equal(h.stats.totalSent, 2);
  assert.equal(h.stats.totalFailed, 1);
  assert.equal(h.daily.length, 2);
  assert.equal(h.daily[1].date, '2026-12-31');
  assert.equal(h.events.length, 2);
  // resumable: only failed/pending
  const resumable = history.resumableRecipients(c1.id);
  assert.deepEqual(resumable.recipients.map((r) => r.email), ['y@example.com']);
  assert.equal(resumable.skippedAccepted, 1);
  // accepted record cannot be overwritten
  history.recordResult(c1.id, { email: 'x@example.com', ok: false, status: 'failed', error: 'late' });
  assert.equal(history.getCampaign(c1.id).recipientRecords[0].status, 'accepted');
  // draft never stores passwords/tokens
  history.saveDraft({ subject: 'Hi', config: { user: 'a@example.com', password: 'p', accessToken: 't' } });
  const draft = history.getDraft();
  assert.equal(draft.subject, 'Hi');
  assert.equal(draft.config.password, undefined);
  assert.equal(draft.config.accessToken, undefined);
  history.clearDraft();
  assert.equal(history.getDraft(), null);
  // settings strip secrets too
  const saved = history.saveSettings({ theme: 'light', smtpPassword: 'x' });
  assert.equal(saved.theme, 'light');
  assert.equal(saved.smtpPassword, undefined);
});

/* ================= SMTP (local mock server) ================= */
function startMockSmtp({ dropAfterData = false } = {}) {
  const received = [];
  const server = net.createServer((socket) => {
    socket.write('220 mock ESMTP\r\n');
    let buffer = '';
    let inData = false;
    let dataLines = [];
    socket.on('data', (chunk) => {
      buffer += chunk.toString();
      let idx;
      while ((idx = buffer.indexOf('\r\n')) >= 0) {
        const line = buffer.slice(0, idx);
        buffer = buffer.slice(idx + 2);
        if (inData) {
          if (line === '.') {
            inData = false;
            received.push(dataLines.join('\n'));
            dataLines = [];
            if (dropAfterData) { socket.destroy(); return; }
            socket.write('250 OK queued\r\n');
          } else dataLines.push(line);
          continue;
        }
        const cmd = line.split(' ')[0].toUpperCase();
        if (cmd === 'EHLO' || cmd === 'HELO') socket.write('250-mock\r\n250 AUTH PLAIN\r\n');
        else if (cmd === 'AUTH') socket.write('235 authenticated\r\n');
        else if (cmd === 'MAIL' || cmd === 'RCPT' || cmd === 'RSET' || cmd === 'NOOP') socket.write('250 OK\r\n');
        else if (cmd === 'DATA') { inData = true; socket.write('354 end with .\r\n'); }
        else if (cmd === 'QUIT') { socket.write('221 bye\r\n'); socket.end(); }
        else socket.write('502 unknown\r\n');
      }
    });
  });
  return new Promise((resolve) => {
    server.listen(0, '127.0.0.1', () => resolve({ server, port: server.address().port, received }));
  });
}
/** Test-only transport speaking real SMTP to the mock (nodemailer is the
 *  production transport; it is injected the same way). */
function mockSmtpTransportFactory(port) {
  return (options) => ({
    verify: async () => true,
    close: () => {},
    sendMail: (msg) => new Promise((resolve, reject) => {
      const socket = net.connect(port, '127.0.0.1');
      let step = 0;
      let buf = '';
      const fail = (message, command) => {
        const err = new Error(message); err.command = command; reject(err); socket.destroy();
      };
      const attachmentPart = (msg.attachments || []).map((a) =>
        `Content-Disposition: attachment; filename="${a.filename}"\r\n\r\n${fs.readFileSync(a.path).toString('base64')}`).join('\r\n');
      const raw = `From: ${msg.from}\r\nTo: ${msg.to}\r\nSubject: ${msg.subject}\r\n\r\n${msg.text || msg.html || ''}\r\n${attachmentPart}`;
      const steps = [
        null, // greeting
        `EHLO test\r\n`,
        `AUTH PLAIN ${Buffer.from(`\0${options.auth.user}\0${options.auth.pass}`).toString('base64')}\r\n`,
        `MAIL FROM:<${options.auth.user}>\r\n`,
        `RCPT TO:<${msg.to}>\r\n`,
        `DATA\r\n`,
        `${raw}\r\n.\r\n`,
        `QUIT\r\n`,
      ];
      const commands = ['CONN', 'EHLO', 'AUTH', 'MAIL FROM', 'RCPT TO', 'DATA', 'DATA', 'QUIT'];
      socket.on('data', (chunk) => {
        buf += chunk.toString();
        if (!/\r\n$/.test(buf)) return;
        const lines = buf.trim().split('\r\n');
        buf = '';
        const code = parseInt(lines[lines.length - 1].slice(0, 3), 10);
        if (code >= 400) return fail(lines.join(' '), commands[step]);
        step++;
        if (step >= steps.length) { socket.end(); return resolve({ messageId: 'mock' }); }
        socket.write(steps[step]);
      });
      socket.on('error', (e) => fail(e.message, commands[Math.min(step, commands.length - 1)]));
      socket.on('close', () => {
        if (step < steps.length - 1) fail('connection closed', commands[Math.min(step, commands.length - 1)]);
      });
    }),
  });
}

test('smtp: CSV per-row attachments + personalisation via mock server, pacing, cancel', async () => {
  const dir = tmp();
  fs.writeFileSync(path.join(dir, 'ahmed.pdf'), 'AHMED-FILE');
  fs.writeFileSync(path.join(dir, 'mona.pdf'), 'MONA-FILE');
  const mock = await startMockSmtp();
  try {
    const history = new HistoryStore(dir, {});
    const sleeps = [];
    const progressEvents = [];
    const result = await smtp.sendSmtpCampaign({
      config: { provider: 'outlook', user: 'sender@example.com', password: 'app-pass', host: '127.0.0.1', port: mock.port, secure: false },
      subject: 'Hello {{name}}',
      body: 'Dear {{name}} from {{company}}',
      rows: [
        { name: 'Ahmed', email: 'ahmed@example.com', company: 'EDF', attachment: 'ahmed.pdf' },
        { name: 'Mona', email: 'mona@example.com', company: 'Org', attachment: 'mona.pdf' },
        { name: 'Third', email: 'third@example.com', company: 'Org', attachment: '' },
      ],
      mapping: { email: 'email', name: 'name', company: 'company', attachment: 'attachment' },
      csvDir: dir, delayMs: 0,
    }, {
      history, transportFactory: mockSmtpTransportFactory(mock.port),
      sleep: async (ms) => { sleeps.push(ms); },
      onProgress: (e) => progressEvents.push(e),
    });
    assert.equal(result.sent, 3);
    assert.equal(result.failed, 0);
    assert.equal(mock.received.length, 3);
    assert.ok(mock.received[0].includes('Subject: Hello Ahmed'));
    assert.ok(mock.received[0].includes('Dear Ahmed from EDF'));
    assert.ok(mock.received[0].includes('filename="ahmed.pdf"'));
    assert.ok(mock.received[0].includes(Buffer.from('AHMED-FILE').toString('base64')));
    assert.ok(mock.received[1].includes('filename="mona.pdf"'));
    // Outlook pacing: <=30/min => ~2000ms between send starts (injected sleep;
    // real elapsed send time counts toward the interval)
    assert.equal(sleeps.length, 2);
    assert.ok(sleeps.every((ms) => ms > 1500 && ms <= 2000), JSON.stringify(sleeps));
    assert.equal(progressEvents.length, 3);
    assert.equal(progressEvents[2].sent, 3);
    // provider presets
    assert.equal(smtp.resolveSmtpConfig({ provider: 'gmail', user: 'a@gmail.com' }).host, 'smtp.gmail.com');
    assert.equal(smtp.resolveSmtpConfig({ provider: 'outlook', user: 'a@outlook.com' }).host, 'smtp.office365.com');
    assert.equal(smtp.resolveSmtpConfig({ provider: 'outlook', user: 'a@outlook.com' }).perMinute, 30);
    // cancel: stop after first progress event
    const cancelToken = { cancelled: false };
    const cancelled = await smtp.sendSmtpCampaign({
      config: { provider: 'custom', host: '127.0.0.1', port: mock.port, user: 's@example.com', password: 'x' },
      subject: 'S', body: 'B', delayMs: 0,
      recipients: [{ email: 'a@example.com' }, { email: 'b@example.com' }, { email: 'c@example.com' }],
    }, {
      transportFactory: mockSmtpTransportFactory(mock.port),
      cancelToken, onProgress: () => { cancelToken.cancelled = true; },
    });
    assert.equal(cancelled.cancelled, true);
    assert.equal(cancelled.sent, 1);
  } finally { mock.server.close(); }
});

test('smtp: uncertain DATA outcome is not retried and not resumed', async () => {
  const dir = tmp();
  const mock = await startMockSmtp({ dropAfterData: true });
  try {
    const history = new HistoryStore(dir, {});
    const result = await smtp.sendSmtpCampaign({
      config: { provider: 'custom', host: '127.0.0.1', port: mock.port, user: 's@example.com', password: 'x' },
      subject: 'S', body: 'B', delayMs: 0,
      recipients: [{ email: 'a@example.com' }],
    }, { history, transportFactory: mockSmtpTransportFactory(mock.port) });
    assert.equal(result.sent, 0);
    assert.equal(result.results[0].status, 'uncertain');
    assert.equal(mock.received.length, 1); // exactly one attempt
    const resumable = history.resumableRecipients(result.campaignId);
    assert.equal(resumable.recipients.length, 0);
    assert.equal(resumable.skippedUncertain, 1);
  } finally { mock.server.close(); }
});

/* ================= MICROSOFT (local mock HTTP) ================= */
function startMockMicrosoft(script = {}) {
  const state = {
    tokenForms: [], sendBodies: [], devicePolls: 0,
    sendScript: [...(script.sendScript || [])], // e.g. [{status:429,retryAfter:2},{status:202}]
    devicePending: script.devicePending || 0,
    dropSend: !!script.dropSend,
  };
  const server = http.createServer((req, res) => {
    const url = new URL(req.url, 'http://localhost');
    let body = '';
    req.on('data', (c) => { body += c; });
    req.on('end', () => {
      const json = (status, obj, headers = {}) => {
        res.writeHead(status, { 'Content-Type': 'application/json', ...headers });
        res.end(JSON.stringify(obj));
      };
      if (url.pathname.endsWith('/oauth2/v2.0/devicecode')) {
        return json(200, {
          device_code: 'SECRET-DEVICE-CODE', user_code: 'ABCD-EFGH',
          verification_uri: 'https://microsoft.com/devicelogin', expires_in: 900, interval: 1,
        });
      }
      if (url.pathname.endsWith('/oauth2/v2.0/token')) {
        const form = Object.fromEntries(new URLSearchParams(body));
        state.tokenForms.push({ path: url.pathname, form });
        if (form.grant_type === 'urn:ietf:params:oauth:grant-type:device_code') {
          state.devicePolls++;
          if (state.devicePolls <= state.devicePending) {
            return json(400, { error: 'authorization_pending' });
          }
        }
        return json(200, {
          access_token: 'ACCESS-' + state.tokenForms.length,
          refresh_token: 'REFRESH-SECRET', expires_in: 3600, token_type: 'Bearer',
        });
      }
      if (url.pathname === '/v1.0/me') {
        return json(200, { id: '1', displayName: 'Ahmed Zarea', mail: 'ahmed@example.com', userPrincipalName: 'ahmed@example.com' });
      }
      if (url.pathname === '/v1.0/me/sendMail' || url.pathname.startsWith('/v1.0/users/')) {
        state.sendBodies.push({ path: url.pathname, ...JSON.parse(body || '{}') });
        if (state.dropSend) { req.socket.destroy(); return; }
        const next = state.sendScript.shift() || { status: 202 };
        if (next.status === 202) { res.writeHead(202); return res.end(); }
        const headers = next.retryAfter ? { 'Retry-After': String(next.retryAfter) } : {};
        return json(next.status, { error: { code: next.code || 'Error', message: next.message || 'mock error' } }, headers);
      }
      return json(404, { error: { message: 'not found' } });
    });
  });
  return new Promise((resolve) => {
    server.listen(0, '127.0.0.1', () => resolve({
      server, state, base: `http://127.0.0.1:${server.address().port}`,
    }));
  });
}
function msManager(mock, dir, extra = {}) {
  return new MicrosoftManager({
    tokenFile: path.join(dir, 'ms.json'),
    encryptor: fakeEncryptor,
    authority: mock.base, graphBase: mock.base + '/v1.0',
    sleep: async () => {},
    ...extra,
  });
}
async function loginViaLoopback(manager, opts = {}) {
  let authUrl = null;
  manager.openExternal = async (url) => {
    authUrl = url;
    const u = new URL(url);
    const redirect = u.searchParams.get('redirect_uri');
    const state = u.searchParams.get('state');
    await fetch(`${redirect}?code=mock-auth-code&state=${encodeURIComponent(state)}`);
  };
  const result = await manager.login(opts);
  return { result, authUrl };
}

test('microsoft: PKCE loopback login, tenant handling, encrypted token storage', async () => {
  const dir = tmp();
  const mock = await startMockMicrosoft();
  try {
    assert.equal(resolveTenant({ accountType: 'personal' }), 'consumers');
    assert.equal(resolveTenant({ accountType: 'work' }), 'organizations');
    assert.equal(resolveTenant({}), 'common');
    assert.equal(resolveTenant({ tenant: 'contoso.onmicrosoft.com' }), 'contoso.onmicrosoft.com');
    const manager = msManager(mock, dir);
    const { result, authUrl } = await loginViaLoopback(manager, { accountType: 'work' });
    assert.equal(result.ok, true);
    assert.equal(result.account.email, 'ahmed@example.com');
    const u = new URL(authUrl);
    assert.ok(u.pathname.startsWith('/organizations/'));
    assert.equal(u.searchParams.get('client_id'), DEFAULT_CLIENT_ID);
    assert.equal(u.searchParams.get('code_challenge_method'), 'S256');
    assert.ok(u.searchParams.get('scope').includes('Mail.Send'));
    // PKCE: challenge in auth URL matches verifier sent to token endpoint
    const form = mock.state.tokenForms[0].form;
    const expectedChallenge = crypto.createHash('sha256').update(form.code_verifier).digest('base64')
      .replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
    assert.equal(u.searchParams.get('code_challenge'), expectedChallenge);
    assert.equal(form.grant_type, 'authorization_code');
    // refresh token persisted only encrypted
    const raw = fs.readFileSync(path.join(dir, 'ms.json'), 'utf8');
    assert.ok(!raw.includes('REFRESH-SECRET'));
    const reloaded = msManager(mock, dir);
    assert.equal(reloaded.status().connected, true);
    // logout clears
    reloaded.logout();
    assert.equal(reloaded.status().connected, false);
    assert.ok(!fs.existsSync(path.join(dir, 'ms.json')));
  } finally { mock.server.close(); }
});

test('microsoft: busy loopback port falls back; duplicate login clicks reuse', async () => {
  const dir = tmp();
  const mock = await startMockMicrosoft();
  const blocker = net.createServer();
  await new Promise((r) => blocker.listen(0, '127.0.0.1', r));
  try {
    const busyPort = blocker.address().port;
    const manager = msManager(mock, dir, { preferredPorts: [busyPort] });
    let opens = 0;
    manager.openExternal = async (url) => {
      opens++;
      const u = new URL(url);
      const redirect = u.searchParams.get('redirect_uri');
      assert.ok(!redirect.includes(`:${busyPort}/`), 'must fall back from busy port');
      await fetch(`${redirect}?code=mock-auth-code&state=${encodeURIComponent(u.searchParams.get('state'))}`);
    };
    const p1 = manager.login({});
    const p2 = manager.login({});
    assert.strictEqual(p1, p2);
    const result = await p1;
    assert.equal(result.ok, true);
    assert.equal(opens, 1);
  } finally { blocker.close(); mock.server.close(); }
});

test('microsoft: device-code flow events never expose device_code/tokens; cancel works', async () => {
  const dir = tmp();
  const mock = await startMockMicrosoft({ devicePending: 2 });
  try {
    const events = [];
    const manager = msManager(mock, dir, { onDeviceEvent: (e) => events.push(e) });
    const started = await manager.deviceStart({ accountType: 'personal' });
    assert.equal(started.ok, true);
    assert.equal(started.userCode, 'ABCD-EFGH');
    assert.ok(!JSON.stringify(started).includes('SECRET-DEVICE-CODE'));
    // wait for polling to finish (injected sleep is instant)
    for (let i = 0; i < 50 && !events.some((e) => e.type === 'success'); i++) {
      await new Promise((r) => setTimeout(r, 10));
    }
    assert.ok(events.some((e) => e.type === 'waiting'));
    assert.ok(events.some((e) => e.type === 'success'));
    assert.ok(!JSON.stringify(events).includes('SECRET'));
    assert.equal(manager.status().connected, true);
    assert.equal(manager.status().tenant, 'consumers');
    // cancel a fresh flow
    const again = await manager.deviceStart({});
    assert.equal(again.ok, true);
    manager.cancelDevice();
    assert.equal(manager.deviceFlow, null);
  } finally { mock.server.close(); }
});

test('microsoft: Graph send, Retry-After, 401 refresh-once, pacing, attachment limit', async () => {
  const dir = tmp();
  const mock = await startMockMicrosoft({
    sendScript: [
      { status: 429, retryAfter: 2 }, { status: 202 }, // first recipient: throttled then ok
      { status: 401 }, { status: 202 },                 // second: refresh once then ok
    ],
  });
  try {
    const sleeps = [];
    const manager = msManager(mock, dir, { sleep: async (ms) => { sleeps.push(ms); } });
    await loginViaLoopback(manager, {});
    const attach = path.join(dir, 'doc.txt');
    fs.writeFileSync(attach, 'hello graph');
    const history = new HistoryStore(dir, {});
    const result = await manager.sendGraphCampaign({
      subject: 'Hi {{name}}', body: 'Body {{name}}', delayMs: 0,
      recipients: [
        { email: 'a@example.com', name: 'A', attachment: 'doc.txt' },
        { email: 'b@example.com', name: 'B', attachment: '' },
      ],
      csvDir: dir,
    }, { history });
    assert.equal(result.sent, 2);
    assert.equal(mock.state.sendBodies.length, 4);
    assert.equal(mock.state.sendBodies[0].message.subject, 'Hi A');
    assert.equal(mock.state.sendBodies[0].message.attachments[0].name, 'doc.txt');
    assert.equal(
      Buffer.from(mock.state.sendBodies[0].message.attachments[0].contentBytes, 'base64').toString(),
      'hello graph');
    assert.ok(sleeps.includes(2000), 'Retry-After respected');
    assert.ok(sleeps.includes(2000), '30/min pacing between recipients');
    // a refresh_token grant happened for the 401
    assert.ok(mock.state.tokenForms.some((t) => t.form.grant_type === 'refresh_token'));
    // attachment limit >3MB total fails that recipient with clear error
    const big = path.join(dir, 'big.bin');
    fs.writeFileSync(big, Buffer.alloc(3 * 1024 * 1024 + 1, 1));
    const limited = await manager.sendGraphCampaign({
      subject: 'S', body: 'B', delayMs: 0,
      recipients: [{ email: 'c@example.com', attachment: 'big.bin' }], csvDir: dir,
    }, { history });
    assert.equal(limited.sent, 0);
    assert.ok(/3 MB/.test(limited.results[0].error));
  } finally { mock.server.close(); }
});

test('microsoft: uncertain Graph network outcome not resent; no-encryption = no token persistence', async () => {
  const dir = tmp();
  const mock = await startMockMicrosoft({ dropSend: true });
  try {
    const manager = msManager(mock, dir, { encryptor: noEncryptor });
    await loginViaLoopback(manager, {});
    // session works in memory, but nothing secret is persisted
    assert.equal(manager.status().connected, true);
    assert.equal(manager.status().persistent, false);
    const raw = fs.readFileSync(path.join(dir, 'ms.json'), 'utf8');
    assert.ok(!raw.includes('REFRESH') && !raw.includes('ACCESS'));
    const reloaded = msManager(mock, dir, { encryptor: noEncryptor });
    assert.equal(reloaded.status().connected, false);
    const history = new HistoryStore(dir, {});
    const result = await manager.sendGraphCampaign({
      subject: 'S', body: 'B', delayMs: 0, recipients: [{ email: 'a@example.com' }],
    }, { history });
    assert.equal(result.results[0].status, 'uncertain');
    assert.equal(mock.state.sendBodies.length, 1); // never auto-resent
    assert.equal(history.resumableRecipients(result.campaignId).recipients.length, 0);
  } finally { mock.server.close(); }
});

test('resumeCampaign via IPC: only failed/pending, never accepted duplicates', async () => {
  const dir = tmp();
  const lock = new LockManager({ file: path.join(dir, 'lock.json'), activationHash: SYNTHETIC_HASH });
  lock.unlock(SYNTHETIC_CODE);
  const history = new HistoryStore(dir, {});
  const campaign = history.beginCampaign({
    via: 'smtp-custom', subject: 'Original',
    recipients: [{ email: 'done@example.com' }, { email: 'fail@example.com' }, { email: 'wait@example.com' }],
  });
  history.recordResult(campaign.id, { email: 'done@example.com', ok: true, status: 'accepted', attachments: [] });
  history.recordResult(campaign.id, { email: 'fail@example.com', ok: false, status: 'failed', error: 'x', attachments: [] });
  history.finishCampaign(campaign.id, {});
  const mock = await startMockSmtp();
  try {
    const microsoft = new MicrosoftManager({ tokenFile: path.join(dir, 'ms.json') });
    const { dispatch } = createHandlers({
      lock, history, microsoft, userDataDir: dir,
      transportFactory: mockSmtpTransportFactory(mock.port),
    });
    const result = await dispatch('resumeCampaign', {
      campaignId: campaign.id, body: 'Resume body', delayMs: 0,
      config: { provider: 'custom', host: '127.0.0.1', port: mock.port, user: 's@example.com', password: 'x' },
    });
    assert.equal(result.sent, 2);
    assert.equal(result.skippedAccepted, 1);
    assert.equal(mock.received.length, 2);
    assert.ok(!mock.received.join(' ').includes('done@example.com'));
    // second resume sends nothing
    const again = await dispatch('resumeCampaign', {
      campaignId: campaign.id, body: 'Resume body', delayMs: 0,
      config: { provider: 'custom', host: '127.0.0.1', port: mock.port, user: 's@example.com', password: 'x' },
    });
    assert.equal(again.sent, 0);
    assert.equal(mock.received.length, 2);
  } finally { mock.server.close(); }
});

test('openExternal allowlist', () => {
  assert.equal(isAllowedExternalUrl('https://login.microsoftonline.com/common'), true);
  assert.equal(isAllowedExternalUrl('https://microsoft.com/devicelogin'), true);
  assert.equal(isAllowedExternalUrl('http://microsoft.com/'), false);
  assert.equal(isAllowedExternalUrl('https://evil-microsoft.com.example.com/'), false);
  assert.equal(isAllowedExternalUrl('https://user:pass@microsoft.com/'), false);
  assert.equal(isAllowedExternalUrl('file:///etc/passwd'), false);
});

test('security audit: header injection, CC validation, dedupe, sensitive attachments', async () => {
  const { sanitizeHeader, parseEmailList, csvSafeCell } = require('../lib/util');
  assert.equal(sanitizeHeader('Hi\r\nBcc: evil@example.com'), 'Hi Bcc: evil@example.com');
  assert.deepEqual(parseEmailList('a@example.com; B@example.com'), ['a@example.com', 'b@example.com']);
  assert.throws(() => parseEmailList('not-an-email'), /غير صالح/);
  assert.equal(csvSafeCell('=2+2'), '"\'=2+2"');
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "azs-sec-"));
  const secret = path.join(dir, '.env'); fs.writeFileSync(secret, 'x');
  const matched = data.matchRecipientAttachments({ email: 'a@example.com', attachment: secret }, {});
  assert.equal(matched.attachments.length, 0);
  assert.equal(matched.missing[0].blocked, true);
  const { runCampaign } = require('../lib/campaign');
  let calls = 0;
  const res = await runCampaign({
    via: 'test', subject: 'Hi {{name}}\r\nInjected: x', body: 'x', cc: 'cc@example.com',
    recipients: [{ email: 'A@example.com', name: 'A' }, { email: 'a@example.com', name: 'dup' }, { email: 'bad' }],
    sendOne: async (m) => { calls++; assert.ok(!/[\r\n]/.test(m.subject)); assert.deepEqual(m.cc, ['cc@example.com']); },
  });
  assert.equal(calls, 1); assert.equal(res.sent, 1);
});

test('security audit: XLSX XXE, ZIP duplicates/windows names, SMTP TLS policy', () => {
  const xxe = createZipBuffer([
    { name: 'xl/workbook.xml', data: '<!DOCTYPE x [<!ENTITY e SYSTEM "file:///etc/passwd">]><workbook/>' },
    { name: 'xl/worksheets/sheet1.xml', data: '<worksheet><sheetData/></worksheet>' },
  ]);
  assert.throws(() => data.parseXlsxBuffer(xxe), /XXE/);
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "azs-sec-"));
  const dup = createZipBuffer([{ name: 'a.txt', data: '1' }, { name: 'a.txt', data: '2' }, { name: 'CON.txt', data: '3' }, { name: 'x.txt:ads', data: '4' }]);
  const out = extractZipBuffer(dup, path.join(dir, 'out'), { maxFiles: 999999 });
  assert.equal(out.files.length, 1);
  assert.equal(out.rejected.length, 3);
  const outlook = smtp.resolveSmtpConfig({ kind: 'outlook', host: 'smtp.office365.com', port: 587, secure: false, user: 'a@edf.edu.eg', pass: 'x' });
  assert.equal(outlook.provider, 'outlook'); assert.equal(outlook.perMinute, 30); assert.equal(outlook.requireTLS, true);
  const custom = smtp.buildTransportOptions({ provider: 'custom', host: 'mail.example.com', port: 25, secure: false, user: 'a@example.com', pass: 'x' });
  assert.equal(custom.requireTLS, true); // password never sent over plaintext to a remote host
});


/* ================= v2.1 ENTERPRISE ROUTES ================= */
test('microsoft v2.1: work-email hints choose organizations and precise AADSTS actions', async () => {
  assert.deepEqual(buildLoginHints({ workEmail: 'Ahmed@EDF.EDU.EG' }), {
    loginHint: 'ahmed@edf.edu.eg', domainHint: 'edf.edu.eg', accountType: 'organizations', domain: 'edf.edu.eg',
  });
  const cases = [
    ['AADSTS90094 admin approval', 'admin_consent_required'],
    ['AADSTS65001 consent required', 'consent_required'],
    ['unverified publisher risky consent', 'unverified_publisher'],
    ['AADSTS50105 not assigned to a role', 'assignment_required'],
    ['AADSTS53003 conditional access', 'conditional_access'],
    ['AADSTS50011 redirect_uri does not match', 'redirect_mismatch'],
    ['AADSTS700016 application not found', 'app_registration'],
    ['AADSTS50020 does not exist in tenant', 'tenant_mismatch'],
  ];
  for (const [raw, category] of cases) {
    const explained = explainMicrosoftError(raw);
    assert.equal(explained.category, category, raw);
    assert.equal(explained.needsAdminAccount, false);
    assert.ok(explained.actions.includes('outlook-com'), raw);
  }
  assert.ok(/لا تحتاج أن تكون Admin/.test(explainMicrosoftError('AADSTS90094').message));

  const dir = tmp(); const mock = await startMockMicrosoft();
  try {
    const manager = msManager(mock, dir);
    const { authUrl } = await loginViaLoopback(manager, { workEmail: 'ahmed@edf.edu.eg', sharedMailbox: 'shared@edf.edu.eg' });
    const u = new URL(authUrl);
    assert.ok(u.pathname.startsWith('/organizations/'));
    assert.equal(u.searchParams.get('login_hint'), 'ahmed@edf.edu.eg');
    assert.equal(u.searchParams.get('domain_hint'), 'edf.edu.eg');
    assert.ok(u.searchParams.get('scope').includes('Mail.Send.Shared'));
    const tested = await manager.testConnection();
    assert.equal(tested.ok, true);
    const sent = await manager.sendGraphCampaign({
      subject: 'S', body: 'B', recipients: [{ email: 'a@example.com' }], sharedMailbox: 'shared@edf.edu.eg',
    }, { history: new HistoryStore(dir, {}) });
    assert.equal(sent.sent, 1);
    assert.equal(mock.state.sendBodies[0].path, '/v1.0/users/shared%40edf.edu.eg/sendMail');
  } finally { mock.server.close(); }
});

test('microsoft v2.1: admin consent URL, IT package, enterprise guide, fallbacks', () => {
  const url = new URL(buildAdminConsentUrl({ workEmail: 'ahmed@edf.edu.eg' }));
  assert.equal(url.hostname, 'login.microsoftonline.com');
  assert.equal(url.pathname, '/edf.edu.eg/v2.0/adminconsent');
  assert.equal(url.searchParams.get('client_id'), DEFAULT_CLIENT_ID);
  assert.equal(url.searchParams.get('redirect_uri'), 'http://localhost:8765/');
  assert.ok(url.searchParams.get('scope').includes('https://graph.microsoft.com/Mail.Send'));
  assert.throws(() => buildAdminConsentUrl({ tenant: 'common' }), /Tenant/);
  const pkg = buildItConsentPackage({ workEmail: 'ahmed@edf.edu.eg' });
  assert.ok(pkg.arabic.includes('User.Read') && pkg.arabic.includes('Mail.Send'));
  assert.ok(pkg.english.includes('least privilege'));
  assert.ok(!/password.*stored|كلمة مرور.*محفوظة/i.test(pkg.arabic + pkg.english) || /لا يخزن كلمة مرور|never.*stores/i.test(pkg.arabic + pkg.english));
  const guide = enterpriseSetupGuide({ workEmail: 'ahmed@edf.edu.eg' });
  assert.ok(guide.steps.some((x) => x.includes('single tenant')));
  assert.ok(guide.redirectUris.includes('http://localhost:8765/'));
  assert.ok(guide.links.every((l) => isAllowedExternalUrl(l.url)));
  const routes = fallbackRoutes();
  assert.equal(routes[0].id, 'outlook-com');
  assert.equal(routes[0].needsAdmin, false);
  assert.equal(routes.at(-1).sendsFromWorkMailbox, false);
});

function fakeOutlookRunner(script = {}) {
  const requests = [];
  const runner = ({ onLine, onExit }) => ({
    write(line) {
      const req = JSON.parse(line); requests.push(req);
      queueMicrotask(() => {
        if (req.action === 'detect') onLine(JSON.stringify({ ok: true, available: true, version: '16.0', profile: 'Outlook', accounts: [{ email: 'ahmed@edf.edu.eg', displayName: 'Ahmed Zarea' }] }));
        else if (req.action === 'test') onLine(JSON.stringify({ ok: true, available: true, accountFound: true, email: req.accountEmail, sentItemsFolder: 'Sent Items', message: 'found' }));
        else if (req.action === 'send') {
          if (script.hangSend) return;
          if (script.uncertainSend) onLine(JSON.stringify({ ok: false, uncertain: true, message: 'uncertain mock' }));
          else onLine(JSON.stringify({ ok: true, uncertain: false, message: 'queued' }));
        } else onLine(JSON.stringify({ ok: true }));
      });
    },
    kill() { if (script.exitOnKill) onExit(new Error('killed mock')); },
  });
  return { runner, requests };
}

test('outlook COM mock: detect/test/send, attachments, CC/BCC/Reply-To, pacing, no duplicates on uncertain', async () => {
  const dir = tmp();
  const attach = path.join(dir, 'cert.pdf'); fs.writeFileSync(attach, 'pdf');
  const fake = fakeOutlookRunner();
  const bridge = new OutlookComBridge({ runner: fake.runner, platform: 'win32' });
  const detected = await bridge.detect();
  assert.equal(detected.accounts[0].email, 'ahmed@edf.edu.eg');
  assert.equal((await bridge.test('ahmed@edf.edu.eg')).accountFound, true);
  const sleeps = [];
  const history = new HistoryStore(dir, {});
  const result = await bridge.sendCampaign({
    outlookAccount: 'ahmed@edf.edu.eg', subject: 'Hi {{name}}', body: 'Body', isHtml: false,
    cc: 'cc@example.com', bcc: 'bcc@example.com', replyTo: 'reply@example.com',
    recipients: [
      { email: 'a@example.com', name: 'A', attachment: 'cert.pdf' },
      { email: 'b@example.com', name: 'B' },
    ], csvDir: dir,
  }, { history, sleep: async (ms) => { sleeps.push(ms); } });
  assert.equal(result.sent, 2);
  assert.equal(result.via, 'outlook-classic-com');
  const sends = fake.requests.filter((r) => r.action === 'send');
  assert.equal(sends.length, 2);
  assert.equal(sends[0].cc, 'cc@example.com');
  assert.equal(sends[0].bcc, 'bcc@example.com');
  assert.deepEqual(sends[0].replyTo, ['reply@example.com']);
  assert.equal(sends[0].attachments[0].name, 'cert.pdf');
  assert.ok(sleeps.some((ms) => ms >= 1900 && ms <= 2000), '30/min pacing');

  const uncertainFake = fakeOutlookRunner({ uncertainSend: true });
  const uncertainBridge = new OutlookComBridge({ runner: uncertainFake.runner, platform: 'win32' });
  const uncertainHistory = new HistoryStore(tmp(), {});
  const uncertain = await uncertainBridge.sendCampaign({
    outlookAccount: 'ahmed@edf.edu.eg', subject: 'S', body: 'B', recipients: [{ email: 'a@example.com' }],
  }, { history: uncertainHistory, sleep: async () => {} });
  assert.equal(uncertain.results[0].status, 'uncertain');
  assert.equal(uncertainFake.requests.filter((r) => r.action === 'send').length, 1);
  assert.equal(uncertainHistory.resumableRecipients(uncertain.campaignId).recipients.length, 0);
});

test('outlook COM security: JSON stdin only, injection and sensitive attachments rejected, cancel uncertain', async () => {
  assert.ok(BRIDGE_SCRIPT.includes('ConvertFrom-Json'));
  assert.ok(!BRIDGE_SCRIPT.includes('Invoke-Expression'));
  assert.ok(!BRIDGE_SCRIPT.includes('Start-Process'));
  const dir = tmp();
  const secret = path.join(dir, '.env'); fs.writeFileSync(secret, 'x');
  assert.throws(() => validateSendRequest({
    recipient: { email: 'a@example.com' }, subject: 'x', body: 'y',
    attachments: [{ path: secret, name: '.env' }],
  }), /حساس/);
  assert.throws(() => validateSendRequest({
    recipient: { email: 'a@example.com; evil@example.com' }, subject: 'x', body: 'y', attachments: [],
  }), /غير صالح/);
  const ok = validateSendRequest({
    recipient: { email: 'a@example.com' }, subject: 'Hi\r\nBcc: evil@example.com', body: '$(Remove-Item C:\\)', attachments: [],
  });
  assert.ok(!ok.subject.includes('\n'));
  assert.equal(ok.body, '$(Remove-Item C:\\)'); // inert JSON data, never script text

  const fake = fakeOutlookRunner({ hangSend: true, exitOnKill: true });
  const bridge = new OutlookComBridge({ runner: fake.runner, platform: 'win32', timeoutMs: 5000 });
  const pending = bridge.sendOne('ahmed@edf.edu.eg', {
    recipient: { email: 'a@example.com' }, subject: 'S', body: 'B', attachments: [],
  });
  await new Promise((r) => setTimeout(r, 10));
  bridge.cancelCurrent();
  await assert.rejects(pending, (e) => e.uncertain === true);
});
