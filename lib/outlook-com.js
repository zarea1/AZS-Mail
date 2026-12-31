'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const crypto = require('crypto');
const { spawn } = require('child_process');
const { cleanStr, isValidEmail, sanitizeHeader, isSensitiveAttachmentPath } = require('./util');
const { runCampaign } = require('./campaign');

/*
 * Outlook Classic COM bridge.
 *
 * Security model:
 * - The PowerShell bridge script is a fixed constant in this file. It is
 *   written to a private temp file and executed with a fixed argument list.
 * - User data (recipients, subject, body, attachment paths) is NEVER placed
 *   on the command line or interpolated into the script. It travels as JSON
 *   lines on stdin and is read with ConvertFrom-Json.
 * - Only validated email addresses and existing, non-sensitive attachment
 *   files are accepted. The bridge refuses anything else before Outlook is
 *   touched.
 * - A send that times out, is cancelled, or fails inside Outlook's Send()
 *   is reported as uncertain and is never auto-resent or resumed.
 */

const BRIDGE_SCRIPT = String.raw`
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$script:outlook = $null
$script:namespace = $null

function Write-Result($obj) {
  [Console]::Out.WriteLine(($obj | ConvertTo-Json -Compress -Depth 8))
  [Console]::Out.Flush()
}
function Get-Outlook {
  if ($null -eq $script:outlook) {
    $script:outlook = New-Object -ComObject Outlook.Application
    $script:namespace = $script:outlook.GetNamespace('MAPI')
    try { $script:namespace.Logon($null, $null, $false, $false) } catch {}
  }
  return $script:outlook
}
function Get-Accounts {
  $app = Get-Outlook
  $list = @()
  foreach ($acct in $script:namespace.Accounts) {
    $smtp = ''
    try { $smtp = [string]$acct.SmtpAddress } catch {}
    if (-not $smtp) { try { $smtp = [string]$acct.CurrentUser.Address } catch {} }
    $list += [ordered]@{
      email = $smtp
      displayName = [string]$acct.DisplayName
      userName = [string]$acct.UserName
      accountType = [string]$acct.AccountType
    }
  }
  return $list
}
function Find-Account($email) {
  $app = Get-Outlook
  foreach ($acct in $script:namespace.Accounts) {
    $smtp = ''
    try { $smtp = [string]$acct.SmtpAddress } catch {}
    if ($smtp -and $smtp.ToLowerInvariant() -eq $email.ToLowerInvariant()) { return $acct }
  }
  return $null
}
function Invoke-Detect($req) {
  $classicPath = $null
  foreach ($key in @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE'
  )) {
    try {
      $v = (Get-ItemProperty -Path $key -ErrorAction Stop).'(default)'
      if ($v) { $classicPath = [string]$v; break }
    } catch {}
  }
  try {
    $app = Get-Outlook
    $accounts = @(Get-Accounts)
    $profile = ''
    try { $profile = [string]$script:namespace.CurrentProfileName } catch {}
    return [ordered]@{
      ok = $true; available = $true; classicPath = $classicPath
      version = [string]$app.Version; profile = $profile; accounts = $accounts
      message = 'Outlook Classic متاح عبر COM.'
    }
  } catch {
    return [ordered]@{
      ok = $true; available = $false; classicPath = $classicPath
      version = $null; profile = $null; accounts = @()
      message = 'تعذر الوصول إلى Outlook Classic عبر COM. تأكد من تثبيت Outlook الكلاسيكي (وليس Outlook الجديد) وتسجيل الحساب فيه، ثم حاول مرة أخرى.'
      detail = $_.Exception.Message
    }
  }
}
function Invoke-Test($req) {
  $email = [string]$req.accountEmail
  $acct = Find-Account $email
  if ($null -eq $acct) {
    return [ordered]@{ ok = $false; available = $true; accountFound = $false
      message = "الحساب $email غير موجود في ملف Outlook Classic الحالي. أضفه وسجّل الدخول إليه داخل Outlook أولاً."
      accounts = @(Get-Accounts) }
  }
  $sentFolder = $null
  try {
    $store = $acct.DeliveryStore
    if ($null -ne $store) { $sentFolder = [string]$store.GetDefaultFolder(5).Name }
  } catch {}
  return [ordered]@{ ok = $true; available = $true; accountFound = $true
    email = $email; displayName = [string]$acct.DisplayName; sentItemsFolder = $sentFolder
    message = 'تم العثور على الحساب في Outlook Classic. لم يتم إرسال أي رسالة في هذا الاختبار.' }
}
function Invoke-Send($req) {
  $email = [string]$req.accountEmail
  $acct = Find-Account $email
  if ($null -eq $acct) {
    return [ordered]@{ ok = $false; uncertain = $false
      message = "الحساب $email غير موجود في Outlook Classic." }
  }
  $app = Get-Outlook
  $mail = $app.CreateItem(0)
  try {
    $mail.SendUsingAccount = $acct
    $mail.To = [string]$req.to
    if ($req.cc) { $mail.CC = [string]$req.cc }
    if ($req.bcc) { $mail.BCC = [string]$req.bcc }
    if ($req.replyTo) {
      foreach ($addr in @($req.replyTo)) { [void]$mail.ReplyRecipients.Add([string]$addr) }
    }
    $mail.Subject = [string]$req.subject
    if ($req.isHtml) { $mail.HTMLBody = [string]$req.body } else { $mail.Body = [string]$req.body }
    foreach ($att in @($req.attachments)) {
      [void]$mail.Attachments.Add([string]$att.path, 1, 1, [string]$att.name)
    }
    $mail.DeleteAfterSubmit = $false
    try {
      $store = $acct.DeliveryStore
      if ($null -ne $store) { $mail.SaveSentMessageFolder = $store.GetDefaultFolder(5) }
    } catch {}
    # From this point a failure may mean Outlook already queued/sent the
    # message, so the caller must treat it as uncertain.
    try {
      $mail.Send()
    } catch {
      return [ordered]@{ ok = $false; uncertain = $true
        message = 'فشل أو توقف الإرسال داخل Outlook أثناء تنفيذ Send؛ قد تكون الرسالة في Outbox أو أُرسلت. تحقق من Outlook قبل أي إعادة إرسال.'
        detail = $_.Exception.Message }
    }
    return [ordered]@{ ok = $true; uncertain = $false
      message = 'قبل Outlook Classic الرسالة للإرسال وحفظ نسخة في Sent Items بحسب إعدادات الحساب.' }
  } finally {
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) } catch {}
  }
}

while ($true) {
  $line = [Console]::In.ReadLine()
  if ($null -eq $line) { break }
  if (-not $line.Trim()) { continue }
  try {
    $req = $line | ConvertFrom-Json
    switch ([string]$req.action) {
      'detect' { Write-Result (Invoke-Detect $req) }
      'test'   { Write-Result (Invoke-Test $req) }
      'send'   { Write-Result (Invoke-Send $req) }
      'quit'   { Write-Result ([ordered]@{ ok = $true }); break }
      default  { Write-Result ([ordered]@{ ok = $false; message = 'Unknown bridge action.' }) }
    }
  } catch {
    Write-Result ([ordered]@{ ok = $false; uncertain = $false; message = $_.Exception.Message })
  }
}
`;

function validateAccountEmail(v) {
  const email = cleanStr(v).toLowerCase();
  if (!isValidEmail(email)) throw new Error('أدخل بريد حساب Outlook Classic صحيحًا، مثل name@edf.edu.eg.');
  return email;
}

function validateSendRequest(msg = {}) {
  const to = cleanStr(msg.recipient && msg.recipient.email).toLowerCase();
  if (!isValidEmail(to)) throw new Error('بريد المستلم غير صالح.');
  const lists = {};
  for (const key of ['cc', 'bcc', 'replyTo']) {
    const arr = Array.isArray(msg[key]) ? msg[key] : [];
    if (arr.length > 50) throw new Error('عدد عناوين CC/BCC/Reply-To أكبر من الحد المسموح (50).');
    lists[key] = arr.map((a) => {
      const email = cleanStr(a).toLowerCase();
      if (!isValidEmail(email)) throw new Error(`بريد غير صالح في ${key}: ${email}`);
      return email;
    });
  }
  const attachments = (msg.attachments || []).map((a) => {
    const p = cleanStr(a && a.path);
    const name = path.basename(cleanStr(a && a.name) || p);
    if (!p || !path.isAbsolute(p)) throw new Error(`مسار مرفق غير صالح: ${name || p}`);
    if (isSensitiveAttachmentPath(p)) throw new Error(`ملف حساس محظور كمرفق: ${name}`);
    let st;
    try { st = fs.statSync(p); } catch { throw new Error(`مرفق غير موجود: ${name}`); }
    if (!st.isFile()) throw new Error(`المرفق ليس ملفًا: ${name}`);
    return { path: p, name, size: st.size };
  });
  const total = attachments.reduce((s, a) => s + a.size, 0);
  if (total > 25 * 1024 * 1024) throw new Error('إجمالي المرفقات أكبر من 25 MB.');
  return {
    to,
    cc: lists.cc.join('; '),
    bcc: lists.bcc.join('; '),
    replyTo: lists.replyTo,
    subject: sanitizeHeader(msg.subject || ''),
    body: String(msg.body || '').slice(0, 1024 * 1024),
    isHtml: !!msg.isHtml,
    attachments,
  };
}

/**
 * Persistent JSON-lines bridge. `runner` is injectable for tests; the default
 * runner spawns Windows PowerShell with a fixed script file and fixed args.
 */
class OutlookComBridge {
  constructor({ runner = null, platform = process.platform, timeoutMs = 120000, tempDir = null } = {}) {
    this.runner = runner;
    this.platform = platform;
    this.timeoutMs = timeoutMs;
    this.tempDir = tempDir;
    this.proc = null;
    this.buffer = '';
    this.pending = [];
    this.scriptFile = null;
    this.stderrTail = '';
  }

  _ensureProcess() {
    if (this.proc) return this.proc;
    if (this.runner) {
      this.proc = this.runner({
        onLine: (line) => this._onLine(line),
        onExit: (err) => this._onExit(err),
      });
      return this.proc;
    }
    if (this.platform !== 'win32') {
      throw new Error('إرسال Outlook Classic متاح على Windows فقط، حيث يكون Outlook الكلاسيكي مثبتًا ومسجلًا فيه الحساب.');
    }
    const dir = this.tempDir || fs.mkdtempSync(path.join(os.tmpdir(), 'azs-outlook-'));
    this.scriptFile = path.join(dir, `bridge-${crypto.randomBytes(6).toString('hex')}.ps1`);
    fs.writeFileSync(this.scriptFile, BRIDGE_SCRIPT, { mode: 0o600 });
    const child = spawn('powershell.exe', [
      '-NoLogo', '-NoProfile', '-NonInteractive', '-STA',
      '-ExecutionPolicy', 'RemoteSigned',
      '-File', this.scriptFile,
    ], { windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'] });
    child.stdout.setEncoding('utf8');
    child.stderr.setEncoding('utf8');
    child.stdout.on('data', (chunk) => {
      this.buffer += chunk;
      let idx;
      while ((idx = this.buffer.indexOf('\n')) >= 0) {
        const line = this.buffer.slice(0, idx).trim();
        this.buffer = this.buffer.slice(idx + 1);
        if (line) this._onLine(line);
      }
    });
    child.stderr.on('data', (chunk) => { this.stderrTail = (this.stderrTail + chunk).slice(-2000); });
    child.on('error', (err) => this._onExit(err));
    child.on('exit', (code) => this._onExit(code ? new Error(`توقف جسر Outlook (رمز ${code}). ${this.stderrTail}`.trim()) : null));
    this.proc = {
      write: (line) => child.stdin.write(line + '\n'),
      kill: () => { try { child.kill(); } catch {} },
      child,
    };
    return this.proc;
  }

  _onLine(line) {
    const pending = this.pending.shift();
    if (!pending) return;
    clearTimeout(pending.timer);
    try { pending.resolve(JSON.parse(line)); }
    catch { pending.reject(new Error('رد غير صالح من جسر Outlook Classic.')); }
  }

  _onExit(err) {
    const pending = this.pending.splice(0);
    this.proc = null;
    if (this.scriptFile) { try { fs.unlinkSync(this.scriptFile); } catch {} this.scriptFile = null; }
    for (const p of pending) {
      clearTimeout(p.timer);
      const e = err || new Error('توقف جسر Outlook Classic قبل اكتمال الطلب.');
      if (p.action === 'send') e.uncertain = true;
      p.reject(e);
    }
  }

  request(action, payload = {}, { timeoutMs } = {}) {
    const proc = this._ensureProcess();
    return new Promise((resolve, reject) => {
      const entry = { resolve, reject, action, timer: null };
      entry.timer = setTimeout(() => {
        this.pending = this.pending.filter((p) => p !== entry);
        const err = new Error(action === 'send'
          ? 'انتهت مهلة Outlook أثناء الإرسال؛ قد تكون الرسالة في Outbox أو أُرسلت. تحقق من Outlook قبل أي إعادة إرسال.'
          : 'انتهت مهلة الاتصال بـ Outlook Classic. افتح Outlook الكلاسيكي وتأكد أنه يعمل، ثم حاول مرة أخرى.');
        if (action === 'send') err.uncertain = true;
        // A hung COM call cannot be trusted; recycle the bridge process.
        this.cancelCurrent();
        reject(err);
      }, timeoutMs || this.timeoutMs);
      this.pending.push(entry);
      try {
        proc.write(JSON.stringify({ action, ...payload }));
      } catch (e) {
        this.pending = this.pending.filter((p) => p !== entry);
        clearTimeout(entry.timer);
        if (action === 'send') e.uncertain = true;
        reject(e);
      }
    });
  }

  cancelCurrent() {
    if (this.proc) {
      const proc = this.proc;
      this.proc = null;
      try { proc.kill(); } catch {}
    }
    // Pending entries are rejected by _onExit for real processes; for
    // injected runners, reject here if kill() did not trigger onExit.
    if (this.runner && this.pending.length) {
      this._onExit(new Error('تم إيقاف الإرسال بواسطة المستخدم أثناء عمل Outlook؛ قد تكون الرسالة الحالية في Outbox أو أُرسلت.'));
    }
  }

  async detect() {
    if (!this.runner && this.platform !== 'win32') {
      return {
        ok: true, available: false, accounts: [], classicPath: null,
        message: 'Outlook Classic COM متاح على Windows فقط. على جهاز Ahmed يجب تثبيت Outlook الكلاسيكي وتسجيل حساب edf.edu.eg فيه.',
      };
    }
    return this.request('detect', {}, { timeoutMs: 60000 });
  }

  async test(accountEmail) {
    const email = validateAccountEmail(accountEmail);
    const detected = await this.detect();
    if (!detected.available) return { ok: false, available: false, accountFound: false, message: detected.message, accounts: [] };
    return this.request('test', { accountEmail: email }, { timeoutMs: 60000 });
  }

  async sendOne(accountEmail, msg) {
    const email = validateAccountEmail(accountEmail);
    const req = validateSendRequest(msg);
    const res = await this.request('send', { accountEmail: email, ...req });
    if (!res || !res.ok) {
      const err = new Error((res && res.message) || 'رفض Outlook Classic الإرسال.');
      err.uncertain = !!(res && res.uncertain);
      throw err;
    }
    return res;
  }

  async sendCampaign(payload = {}, deps = {}) {
    const email = validateAccountEmail(payload.outlookAccount || payload.accountEmail || payload.account);
    const detected = await this.detect();
    if (!detected.available) throw new Error(detected.message);
    const tested = await this.request('test', { accountEmail: email }, { timeoutMs: 60000 });
    if (!tested.ok) throw new Error(tested.message);
    return runCampaign({
      ...payload,
      sharedAttachments: payload.sharedAttachments || payload.attachments || [],
      via: 'outlook-classic-com',
      account: email,
      perMinute: 30,
      history: deps.history || null,
      sleep: deps.sleep, now: deps.now,
      onProgress: deps.onProgress || payload.onProgress,
      cancelToken: deps.cancelToken || payload.cancelToken || { cancelled: false },
      sendOne: async (msg) => this.sendOne(email, msg),
    });
  }

  close() { this.cancelCurrent(); }
}

module.exports = { OutlookComBridge, validateAccountEmail, validateSendRequest, BRIDGE_SCRIPT };
