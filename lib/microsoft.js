'use strict';
const fs = require('fs');
const http = require('http');
const crypto = require('crypto');
const { JsonStore } = require('./store');
const { cleanStr, sleep: realSleep } = require('./util');
const { runCampaign } = require('./campaign');

const DEFAULT_CLIENT_ID = '6dfdba9f-7111-4c48-a5ad-1c0b60b40954';
const SCOPES = 'openid profile email offline_access User.Read Mail.Send';
const GRAPH_ATTACHMENT_LIMIT = 3 * 1024 * 1024; // conservative inline total

function validateClientId(v) { const id = cleanStr(v) || DEFAULT_CLIENT_ID; if (!/^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/.test(id)) throw new Error('Client ID غير صالح.'); return id; }
function resolveTenant({ tenant, accountType } = {}) {
  const t = cleanStr(tenant);
  if (t) {
    if (!/^[A-Za-z0-9][A-Za-z0-9.-]*$/.test(t)) throw new Error('معرّف المستأجر (Tenant) غير صالح.');
    return t;
  }
  switch (String(accountType || '').toLowerCase()) {
    case 'personal': case 'consumer': case 'consumers': return 'consumers';
    case 'work': case 'organization': case 'organizations': case 'school': return 'organizations';
    default: return 'common';
  }
}
function base64url(buf) {
  return buf.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
function createPkce() {
  const verifier = base64url(crypto.randomBytes(48));
  const challenge = base64url(crypto.createHash('sha256').update(verifier).digest());
  return { verifier, challenge };
}

/** Arabic-first explanation for consent/tenant errors; English detail kept secondary. */
function explainMicrosoftError(raw) {
  const text = String(raw || '');
  const codeMatch = text.match(/AADSTS\d+/);
  const code = codeMatch ? codeMatch[0] : null;
  let ar = 'حدث خطأ أثناء الاتصال بمايكروسوفت. حاول مرة أخرى.';
  if (/AADSTS65001|AADSTS90094|consent|admin/i.test(text)) {
    ar = 'حسابك يحتاج موافقة مسؤول الجهة (Admin Consent) على استخدام التطبيق. لا يمكن تجاوز سياسة الجهة من داخل التطبيق؛ اطلب من مسؤول تقنية المعلومات الموافقة، أو استخدم كلمة مرور التطبيق عبر SMTP إن كانت مسموحة.';
  } else if (/AADSTS50020|AADSTS50194|AADSTS50034|tenant/i.test(text)) {
    ar = 'هذا الحساب غير مقبول في نوع الحساب المختار. جرّب اختيار نوع الحساب الصحيح (شخصي أو عمل/جامعة).';
  } else if (/AADSTS70011|AADSTS700016|invalid_client|unauthorized_client/i.test(text)) {
    ar = 'إعدادات تسجيل التطبيق (Client ID) غير صحيحة أو غير مفعّلة لهذا النوع من الحسابات.';
  } else if (/access_denied|ErrorAccessDenied|403/i.test(text)) {
    ar = 'مايكروسوفت رفضت الإذن. قد تكون صلاحية إرسال البريد (Mail.Send) غير موافق عليها من مسؤول الجهة.';
  } else if (/invalid_grant|expired/i.test(text)) {
    ar = 'انتهت جلسة تسجيل الدخول. سجّل الدخول مرة أخرى.';
  }
  return { message: ar, messageAr: ar, detail: text, code };
}

class MicrosoftManager {
  constructor({
    tokenFile, encryptor = null, fetchFn = null, openExternal = null,
    authority = 'https://login.microsoftonline.com',
    graphBase = 'https://graph.microsoft.com/v1.0',
    now = () => Date.now(), sleep = realSleep,
    preferredPorts = [8765, 8766, 8767], onDeviceEvent = null,
    loginTimeoutMs = 5 * 60 * 1000, requestTimeoutMs = 60000,
  } = {}) {
    this.store = new JsonStore(tokenFile, { encryptor, defaultValue: null });
    this.encryptor = encryptor;
    this.fetchFn = fetchFn || ((...a) => fetch(...a));
    this.openExternal = openExternal;
    this.authority = authority.replace(/\/$/, '');
    this.graphBase = graphBase.replace(/\/$/, '');
    this.now = now;
    this.sleep = sleep;
    this.preferredPorts = preferredPorts;
    this.onDeviceEvent = onDeviceEvent;
    this.loginTimeoutMs = loginTimeoutMs;
    this.requestTimeoutMs = requestTimeoutMs;
    this.pendingLogin = null;
    this.deviceFlow = null;
    this.session = this._loadSession();
  }
  encryptionAvailable() {
    try { return !!(this.encryptor && this.encryptor.isAvailable()); } catch { return false; }
  }
  _loadSession() {
    const saved = this.store.read();
    if (!saved || !saved.account) return null;
    // Without safeStorage we never persisted a refresh token, so a saved
    // record can only be account metadata — treat as signed out.
    if (!saved.refreshToken && !saved.accessToken) return null;
    return saved;
  }
  _saveSession() {
    if (!this.session) { this.store.clear(); return; }
    if (this.encryptionAvailable()) {
      this.store.write(this.session, { requireEncryption: true });
    } else {
      // Persist only non-secret metadata; tokens stay in memory for this run.
      const { accessToken, refreshToken, ...meta } = this.session;
      this.store.write(meta);
    }
  }
  status() {
    if (!this.session) {
      return { connected: false, account: null, persistent: this.encryptionAvailable(), clientId: DEFAULT_CLIENT_ID };
    }
    return {
      connected: true,
      account: this.session.account,
      tenant: this.session.tenant,
      clientId: this.session.clientId,
      usingDefaultClientId: this.session.clientId === DEFAULT_CLIENT_ID,
      persistent: this.encryptionAvailable(),
      expiresAt: this.session.expiresAt || null,
    };
  }
  logout() {
    this.cancelDevice();
    this.session = null;
    this.store.clear();
    return { ok: true, connected: false };
  }

  async _fetch(url, options = {}, { timeoutMs } = {}) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs || this.requestTimeoutMs);
    try {
      return await this.fetchFn(url, { ...options, signal: controller.signal });
    } finally { clearTimeout(timer); }
  }
  async _tokenRequest(tenant, form) {
    const res = await this._fetch(`${this.authority}/${tenant}/oauth2/v2.0/token`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams(form).toString(),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok || data.error) {
      const raw = `${data.error || res.status} ${data.error_description || ''}`.trim();
      const explained = explainMicrosoftError(raw);
      const err = new Error(explained.message);
      err.detail = explained.detail; err.code = explained.code || data.error;
      err.oauthError = data.error;
      throw err;
    }
    return data;
  }
  async _fetchAccount(accessToken) {
    const res = await this._fetch(`${this.graphBase}/me`, {
      headers: { Authorization: `Bearer ${accessToken}` },
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(explainMicrosoftError(`${res.status} ${data.error?.message || ''}`).message);
    return {
      id: data.id || '', displayName: data.displayName || '',
      email: data.mail || data.userPrincipalName || '',
      userPrincipalName: data.userPrincipalName || '',
    };
  }
  async _adoptTokens(tokenData, { clientId, tenant }) {
    const account = await this._fetchAccount(tokenData.access_token);
    this.session = {
      clientId, tenant, account,
      accessToken: tokenData.access_token,
      refreshToken: tokenData.refresh_token || null,
      expiresAt: this.now() + (Number(tokenData.expires_in) || 3600) * 1000,
    };
    this._saveSession();
    return this.status();
  }
  async getAccessToken({ forceRefresh = false } = {}) {
    if (!this.session) throw new Error('سجّل الدخول بحساب مايكروسوفت أولاً.');
    if (!forceRefresh && this.session.accessToken && this.session.expiresAt > this.now() + 60000) {
      return this.session.accessToken;
    }
    if (!this.session.refreshToken) {
      throw new Error('انتهت جلسة مايكروسوفت. سجّل الدخول مرة أخرى.');
    }
    try {
      const data = await this._tokenRequest(this.session.tenant, {
        client_id: this.session.clientId, grant_type: 'refresh_token',
        refresh_token: this.session.refreshToken, scope: SCOPES,
      });
      this.session.accessToken = data.access_token;
      if (data.refresh_token) this.session.refreshToken = data.refresh_token;
      this.session.expiresAt = this.now() + (Number(data.expires_in) || 3600) * 1000;
      this._saveSession();
      return this.session.accessToken;
    } catch (e) {
      if (e.oauthError === 'invalid_grant') this.logout();
      throw e;
    }
  }

  /* -------- Authorization-code + PKCE with loopback redirect -------- */
  login(opts = {}) {
    if (this.pendingLogin) return this.pendingLogin; // duplicate-click reuse
    this.pendingLogin = this._login(opts).finally(() => { this.pendingLogin = null; });
    return this.pendingLogin;
  }
  async _startLoopback() {
    const portsToTry = [...this.preferredPorts, 0];
    let lastErr = null;
    for (const port of portsToTry) {
      try {
        const server = http.createServer();
        await new Promise((resolve, reject) => {
          server.once('error', reject);
          server.listen(port, '127.0.0.1', resolve);
        });
        return { server, port: server.address().port };
      } catch (e) { lastErr = e; }
    }
    throw lastErr || new Error('تعذر فتح منفذ محلي لتسجيل الدخول.');
  }
  async _login({ clientId, tenant, accountType, prompt } = {}) {
    const cid = validateClientId(clientId);
    const ten = resolveTenant({ tenant, accountType });
    const { verifier, challenge } = createPkce();
    const state = base64url(crypto.randomBytes(24));
    const { server, port } = await this._startLoopback();
    const redirectUri = `http://localhost:${port}/`;
    try {
      const authUrl = `${this.authority}/${ten}/oauth2/v2.0/authorize?` + new URLSearchParams({
        client_id: cid, response_type: 'code', redirect_uri: redirectUri,
        response_mode: 'query', scope: SCOPES, state,
        code_challenge: challenge, code_challenge_method: 'S256',
        ...(prompt ? { prompt } : {}),
      }).toString();
      const callbackPromise = new Promise((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error('انتهت مهلة تسجيل الدخول. حاول مرة أخرى.')), this.loginTimeoutMs);
        server.on('request', (req, res) => {
          if (req.method !== 'GET') { res.writeHead(405); res.end(); return; }
          const url = new URL(req.url, `http://localhost:${port}`);
          const done = (html) => {
            res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store', 'Referrer-Policy': 'no-referrer', 'X-Content-Type-Options': 'nosniff' });
            res.end(html);
          };
          if (url.searchParams.get('state') !== state) {
            done('<h2>AZS Mail</h2><p>طلب غير صالح.</p>');
            clearTimeout(timer);
            reject(new Error('رد تسجيل الدخول غير صالح (state mismatch).'));
            return;
          }
          const error = url.searchParams.get('error');
          if (error) {
            done('<h2>AZS Mail</h2><p>لم يكتمل تسجيل الدخول. يمكنك إغلاق هذه الصفحة.</p>');
            clearTimeout(timer);
            const raw = `${error} ${url.searchParams.get('error_description') || ''}`;
            const explained = explainMicrosoftError(raw);
            const err = new Error(explained.message);
            err.detail = explained.detail; err.code = explained.code;
            reject(err);
            return;
          }
          const code = url.searchParams.get('code');
          done('<h2>AZS Mail</h2><p>تم تسجيل الدخول بنجاح. يمكنك إغلاق هذه الصفحة والعودة إلى التطبيق.</p>');
          clearTimeout(timer);
          resolve(code);
        });
      });
      if (!this.openExternal) throw new Error('لا توجد وسيلة لفتح المتصفح.');
      await this.openExternal(authUrl);
      const code = await callbackPromise;
      if (!code) throw new Error('لم يصل رمز تسجيل الدخول من مايكروسوفت.');
      const tokenData = await this._tokenRequest(ten, {
        client_id: cid, grant_type: 'authorization_code', code,
        redirect_uri: redirectUri, code_verifier: verifier, scope: SCOPES,
      });
      const status = await this._adoptTokens(tokenData, { clientId: cid, tenant: ten });
      return { ok: true, ...status };
    } finally {
      server.close();
    }
  }
  async switchAccount(opts = {}) {
    this.logout();
    return this.login({ ...opts, prompt: 'select_account' });
  }

  /* -------- Device-code flow (device_code never leaves main process) -------- */
  async deviceStart({ clientId, tenant, accountType } = {}) {
    this.cancelDevice();
    const cid = validateClientId(clientId);
    const ten = resolveTenant({ tenant, accountType });
    const res = await this._fetch(`${this.authority}/${ten}/oauth2/v2.0/devicecode`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({ client_id: cid, scope: SCOPES }).toString(),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok || !data.device_code) {
      const explained = explainMicrosoftError(`${data.error || res.status} ${data.error_description || ''}`);
      return { ok: false, message: explained.message, detail: explained.detail };
    }
    const flow = {
      deviceCode: data.device_code, clientId: cid, tenant: ten,
      interval: Math.max(1, Number(data.interval) || 5),
      expiresAt: this.now() + (Number(data.expires_in) || 900) * 1000,
      cancelled: false,
    };
    this.deviceFlow = flow;
    // Poll in background; events carry no device_code or tokens.
    this._pollDevice(flow).catch(() => {});
    return {
      ok: true, userCode: data.user_code,
      verificationUri: /^https:\/\/([a-z0-9-]+\.)*(microsoft\.com|microsoftonline\.com)\//i.test(data.verification_uri || '') ? data.verification_uri : 'https://microsoft.com/devicelogin',
      expiresIn: Number(data.expires_in) || 900, interval: flow.interval,
      message: 'افتح رابط مايكروسوفت وأدخل الرمز الظاهر.',
    };
  }
  _emitDevice(event) { if (this.onDeviceEvent) this.onDeviceEvent(event); }
  async _pollDevice(flow) {
    this._emitDevice({ type: 'waiting', message: 'بانتظار إتمام تسجيل الدخول في المتصفح…' });
    while (!flow.cancelled && this.deviceFlow === flow) {
      if (this.now() > flow.expiresAt) {
        this._emitDevice({ type: 'expired', message: 'انتهت صلاحية رمز الجهاز. ابدأ من جديد.' });
        if (this.deviceFlow === flow) this.deviceFlow = null;
        return;
      }
      await this.sleep(flow.interval * 1000);
      if (flow.cancelled || this.deviceFlow !== flow) return;
      try {
        const data = await this._tokenRequest(flow.tenant, {
          client_id: flow.clientId,
          grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
          device_code: flow.deviceCode,
        });
        const status = await this._adoptTokens(data, { clientId: flow.clientId, tenant: flow.tenant });
        if (this.deviceFlow === flow) this.deviceFlow = null;
        this._emitDevice({ type: 'success', account: status.account, message: 'تم تسجيل الدخول بنجاح.' });
        return;
      } catch (e) {
        if (e.oauthError === 'authorization_pending') continue;
        if (e.oauthError === 'slow_down') { flow.interval += 5; continue; }
        if (e.oauthError === 'expired_token') {
          this._emitDevice({ type: 'expired', message: 'انتهت صلاحية رمز الجهاز. ابدأ من جديد.' });
        } else {
          this._emitDevice({ type: 'error', message: e.message, detail: e.detail || null });
        }
        if (this.deviceFlow === flow) this.deviceFlow = null;
        return;
      }
    }
  }
  cancelDevice() {
    if (this.deviceFlow) this.deviceFlow.cancelled = true;
    this.deviceFlow = null;
    return { ok: true };
  }

  /* -------- Graph sendMail -------- */
  _graphMessage({ recipient, subject, body, isHtml, attachments, cc = [], bcc = [], replyTo = [] }) {
    const total = attachments.reduce((s, a) => s + (a.size || 0), 0);
    if (total > GRAPH_ATTACHMENT_LIMIT) {
      throw new Error(`إجمالي المرفقات (${(total / 1048576).toFixed(1)} MB) أكبر من حد الإرسال المباشر عبر مايكروسوفت (3 MB). قلّل حجم المرفقات أو أرسل عبر SMTP.`);
    }
    return {
      message: {
        subject,
        body: { contentType: isHtml ? 'HTML' : 'Text', content: body },
        toRecipients: [{ emailAddress: { address: recipient.email, name: recipient.name || undefined } }],
        ...(cc.length ? { ccRecipients: cc.map((address) => ({ emailAddress: { address } })) } : {}),
        ...(bcc.length ? { bccRecipients: bcc.map((address) => ({ emailAddress: { address } })) } : {}),
        ...(replyTo.length ? { replyTo: replyTo.map((address) => ({ emailAddress: { address } })) } : {}),
        attachments: attachments.map((a) => ({
          '@odata.type': '#microsoft.graph.fileAttachment',
          name: a.name,
          contentBytes: fs.readFileSync(a.path).toString('base64'),
        })),
      },
      saveToSentItems: true,
    };
  }
  async _sendOneGraph(msg) {
    let refreshed = false;
    let retries = 0;
    for (;;) {
      const token = await this.getAccessToken({ forceRefresh: refreshed && retries === 0 });
      let res;
      try {
        res = await this._fetch(`${this.graphBase}/me/sendMail`, {
          method: 'POST',
          headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
          body: JSON.stringify(msg),
        });
      } catch (e) {
        // Network failure after the request may have reached Microsoft:
        // outcome uncertain, never auto-resend.
        const err = new Error(`انقطع الاتصال أثناء الإرسال عبر مايكروسوفت؛ قد تكون الرسالة وصلت. لن تتم إعادة إرسالها تلقائياً. (${e.message})`);
        err.uncertain = true;
        throw err;
      }
      if (res.status === 202 || res.ok) return;
      const data = await res.json().catch(() => ({}));
      const detail = data.error?.message || data.error?.code || `HTTP ${res.status}`;
      if (res.status === 401 && !refreshed) { refreshed = true; continue; }
      if ((res.status === 429 || res.status === 503) && retries < 3) {
        const retryAfter = Number(res.headers.get('retry-after'));
        const waitMs = Number.isFinite(retryAfter) && retryAfter > 0
          ? Math.min(retryAfter * 1000, 120000)
          : Math.min(2000 * Math.pow(2, retries), 30000);
        retries++;
        await this.sleep(waitMs); // server explicitly refused; safe to retry
        continue;
      }
      const explained = explainMicrosoftError(`${res.status} ${detail}`);
      throw new Error(res.status === 403 ? explained.message : `رفضت مايكروسوفت الإرسال: ${detail}`);
    }
  }
  async sendGraphCampaign(payload, deps = {}) {
    if (!this.session) throw new Error('سجّل الدخول بحساب مايكروسوفت أولاً.');
    // Fail fast on shared attachments above the inline limit.
    const sharedTotal = (payload.sharedAttachments || payload.attachments || [])
      .reduce((s, a) => s + (typeof a === 'string' ? 0 : a.size || 0), 0);
    if (sharedTotal > GRAPH_ATTACHMENT_LIMIT) {
      throw new Error('إجمالي المرفقات المشتركة أكبر من حد الإرسال المباشر عبر مايكروسوفت (3 MB).');
    }
    return runCampaign({
      ...payload,
      sharedAttachments: payload.sharedAttachments || payload.attachments || [],
      via: 'microsoft-graph',
      account: this.session.account.email || '',
      perMinute: 30, // Exchange pacing cap
      history: deps.history || null,
      sleep: deps.sleep || this.sleep, now: deps.now || this.now,
      onProgress: deps.onProgress || payload.onProgress,
      cancelToken: deps.cancelToken || payload.cancelToken || { cancelled: false },
      sendOne: async (msg) => this._sendOneGraph(this._graphMessage(msg)),
    });
  }
}

module.exports = {
  MicrosoftManager, DEFAULT_CLIENT_ID, SCOPES, GRAPH_ATTACHMENT_LIMIT,
  resolveTenant, createPkce, explainMicrosoftError,
};
