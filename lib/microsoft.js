'use strict';
const fs = require('fs');
const http = require('http');
const crypto = require('crypto');
const { JsonStore } = require('./store');
const { cleanStr, isValidEmail, sleep: realSleep } = require('./util');
const { runCampaign } = require('./campaign');

const DEFAULT_CLIENT_ID = '6dfdba9f-7111-4c48-a5ad-1c0b60b40954';
const SCOPES = 'openid profile email offline_access User.Read Mail.Send';
const GRAPH_ATTACHMENT_LIMIT = 3 * 1024 * 1024; // conservative inline total
const DEFAULT_REDIRECT_URI = 'http://localhost:8765/';
const ENTERPRISE_REDIRECT_URIS = ['http://localhost/', 'http://localhost:8765/'];
const GRAPH_SCOPES = ['openid', 'profile', 'email', 'offline_access', 'User.Read', 'Mail.Send'];
const SHARED_SCOPE = 'Mail.Send.Shared';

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

function parseWorkEmail(v) {
  const email = cleanStr(v).toLowerCase();
  if (!email) return null;
  if (!isValidEmail(email)) throw new Error('أدخل بريد عمل صحيحًا أو اترك الحقل فارغًا.');
  const domain = email.split('@')[1];
  const personal = ['outlook.com','hotmail.com','live.com','msn.com','gmail.com','yahoo.com'].includes(domain);
  return { email, domain, personal };
}
function buildLoginHints(opts = {}) {
  const parsed = parseWorkEmail(opts.workEmail || opts.email || opts.loginHint);
  if (!parsed) return {};
  return {
    loginHint: parsed.email,
    domainHint: parsed.personal ? undefined : parsed.domain,
    accountType: parsed.personal ? 'consumers' : 'organizations',
    domain: parsed.domain,
  };
}
function scopesFor(opts = {}) {
  return [...GRAPH_SCOPES, ...(opts.sharedMailbox || opts.includeSharedScope ? [SHARED_SCOPE] : [])].join(' ');
}

/**
 * Arabic-first, precise classification. The key distinction: an
 * @edf.edu.eg user does NOT need to be an admin. Admin-consent errors mean
 * the tenant has not approved this app (often because the built-in app is a
 * multi-tenant registration from an unverified publisher), not that the
 * user's mailbox is invalid.
 */
function explainMicrosoftError(raw) {
  const text = String(raw || '');
  const codeMatch = text.match(/AADSTS\d+/);
  const code = codeMatch ? codeMatch[0] : null;
  let category = 'unknown';
  let ar = 'حدث خطأ أثناء الاتصال بمايكروسوفت. جرّب مسار Outlook Classic أو أعد المحاولة.';
  let actions = ['outlook-com', 'retry'];
  const has = (re) => re.test(text);
  if (has(/AADSTS90094|needs permission to access resources|only an admin can grant|admin approval|need admin approval/i)) {
    category = 'admin_consent_required';
    ar = 'حسابك سليم ولا تحتاج أن تكون Admin. جهة العمل لم توافق بعد على هذا التطبيق الخارجي، أو أن التطبيق متعدد المستأجرين من ناشر غير موثّق فطلبت مايكروسوفت موافقة مسؤول. الحل العملي الآن: الإرسال عبر Outlook Classic المسجل فيه حسابك، أو إعداد تطبيق أحادي المستأجر داخل جهة العمل، أو إرسال حزمة طلب الموافقة إلى IT.';
    actions = ['outlook-com', 'enterprise-setup', 'it-package'];
  } else if (has(/AADSTS65001|consent.*required|user.*consent|not consented/i)) {
    category = 'consent_required';
    ar = 'لم تُمنح موافقة استخدام التطبيق بعد. هذا لا يعني أن حسابك مرفوض أو أنك تحتاج صلاحيات Admin؛ سياسة جهة العمل قد تمنع موافقة المستخدم على التطبيقات الخارجية. استخدم Outlook Classic الآن، أو أكمل إعداد التطبيق داخل جهة العمل، أو اطلب موافقة IT بالحزمة الجاهزة.';
    actions = ['outlook-com', 'enterprise-setup', 'it-package'];
  } else if (has(/unverified publisher|publisher.*not verified|risky.*consent|newly registered multitenant/i)) {
    category = 'unverified_publisher';
    ar = 'مايكروسوفت تعامل طلب الموافقة كطلب عالي المخاطر لأن التطبيق الخارجي متعدد المستأجرين وناشره غير موثّق. لا تحتاج أن تكون Admin؛ البديل الأسرع Outlook Classic، والحل المؤسسي تطبيق أحادي المستأجر داخل جهة العمل أو موافقة IT.';
    actions = ['outlook-com', 'enterprise-setup', 'it-package'];
  } else if (has(/AADSTS50105|not assigned to a role|assignment required|user assignment/i)) {
    category = 'assignment_required';
    ar = 'التطبيق موجود لكن حسابك غير مُسند إليه داخل جهة العمل. اطلب من IT إسناد حسابك أو مجموعة عملك إلى التطبيق، أو استخدم Outlook Classic الآن.';
    actions = ['outlook-com', 'it-package'];
  } else if (has(/AADSTS53003|AADSTS53000|AADSTS53001|conditional access|blocked by.*policy|compliant device/i)) {
    category = 'conditional_access';
    ar = 'سياسة الوصول المشروط في جهة العمل منعت تسجيل الدخول من هذا السياق. أكمل أي تحقق تطلبه مايكروسوفت، أو استخدم Outlook Classic على جهاز العمل، أو راجع IT.';
    actions = ['outlook-com', 'it-package'];
  } else if (has(/AADSTS50076|AADSTS50079|AADSTS50072|multi-factor|MFA/i)) {
    category = 'mfa_required';
    ar = 'جهة العمل تطلب تحققًا إضافيًا (MFA). أكمله في نافذة مايكروسوفت الرسمية؛ لا حاجة لصلاحيات Admin.';
    actions = ['retry', 'outlook-com'];
  } else if (has(/AADSTS50011|redirect_uri.*does not match|reply url/i)) {
    category = 'redirect_mismatch';
    ar = 'عنوان إعادة التوجيه Redirect URI غير مطابق لما هو مسجل في التطبيق. في الإعداد المؤسسي سجّل http://localhost/ وhttp://localhost:8765/ تحت Public client (mobile & desktop) ثم أعد الاختبار.';
    actions = ['enterprise-setup', 'outlook-com'];
  } else if (has(/AADSTS700016|AADSTS70011|AADSTS90002|application.*not found|invalid_client|unauthorized_client|client.*not.*found/i)) {
    category = 'app_registration';
    ar = 'تسجيل التطبيق أو Client ID أو Tenant غير صحيح، أو التطبيق غير موجود في مستأجر جهة العمل. راجع معالج الإعداد المؤسسي أو استخدم Outlook Classic.';
    actions = ['enterprise-setup', 'outlook-com'];
  } else if (has(/AADSTS50020|AADSTS50194|AADSTS50034|AADSTS50011|does not exist in tenant|user account.*does not exist|tenant/i)) {
    category = 'tenant_mismatch';
    ar = 'تم توجيه الحساب إلى مستأجر غير صحيح. أدخل بريد العمل كاملًا ليختار البرنامج organizations وdomain_hint تلقائيًا، أو حدّد Tenant الصحيح في الإعداد المؤسسي.';
    actions = ['retry-organizations', 'enterprise-setup', 'outlook-com'];
  } else if (has(/AADSTS65004|access_denied|declined|user canceled|cancelled/i)) {
    category = 'user_declined';
    ar = 'لم تكتمل الموافقة أو أُلغيت. يمكنك إعادة المحاولة، أو استخدام Outlook Classic دون أي موافقة تطبيق خارجي.';
    actions = ['retry', 'outlook-com'];
  } else if (has(/ErrorAccessDenied|insufficient.*privileges|403|Forbidden/i)) {
    category = 'permission_denied';
    ar = 'رفضت مايكروسوفت العملية لعدم كفاية إذن الإرسال أو عدم منح Send As للصندوق المشترك. تحقق من موافقة Mail.Send أو صلاحية الصندوق المشترك، أو استخدم Outlook Classic.';
    actions = ['outlook-com', 'it-package', 'shared-mailbox'];
  } else if (has(/invalid_grant|AADSTS700082|AADSTS50173|expired|revoked/i)) {
    category = 'session_expired';
    ar = 'انتهت جلسة مايكروسوفت أو أُلغيت. سجّل الدخول مرة أخرى؛ لا حاجة لصلاحيات Admin.';
    actions = ['retry', 'outlook-com'];
  } else if (has(/fetch failed|ENOTFOUND|ECONNRESET|ETIMEDOUT|network|abort/i)) {
    category = 'network';
    ar = 'تعذر الاتصال بمايكروسوفت بسبب الشبكة أو انتهاء المهلة. تحقق من الاتصال أو استخدم Outlook Classic.';
    actions = ['retry', 'outlook-com'];
  }
  return { message: ar, messageAr: ar, detail: text, code, category, actions, needsAdminAccount: false };
}

function buildAdminConsentUrl(opts = {}) {
  const clientId = validateClientId(opts.clientId);
  const parsed = opts.workEmail ? parseWorkEmail(opts.workEmail) : null;
  const tenant = cleanStr(opts.tenant) || (parsed && !parsed.personal ? parsed.domain : 'organizations');
  if (!/^[A-Za-z0-9][A-Za-z0-9.-]*$/.test(tenant) || tenant === 'common' || tenant === 'consumers') {
    throw new Error('Tenant موافقة المسؤول غير صالح؛ استخدم نطاق جهة العمل أو organizations.');
  }
  const redirectUri = cleanStr(opts.redirectUri) || DEFAULT_REDIRECT_URI;
  if (!ENTERPRISE_REDIRECT_URIS.includes(redirectUri)) {
    throw new Error('Redirect URI يجب أن يطابق المسجل في التطبيق: http://localhost:8765/ أو http://localhost/.');
  }
  const scope = [
    'openid', 'profile', 'email', 'offline_access',
    'https://graph.microsoft.com/User.Read',
    'https://graph.microsoft.com/Mail.Send',
    ...(opts.sharedMailbox || opts.includeSharedScope ? ['https://graph.microsoft.com/Mail.Send.Shared'] : []),
  ].join(' ');
  return `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/v2.0/adminconsent?` +
    new URLSearchParams({ client_id: clientId, scope, redirect_uri: redirectUri, state: 'azs-mail-it-consent' }).toString();
}

function buildItConsentPackage(opts = {}) {
  const clientId = validateClientId(opts.clientId);
  const parsed = opts.workEmail ? parseWorkEmail(opts.workEmail) : null;
  const domain = parsed ? parsed.domain : 'edf.edu.eg';
  const adminConsentUrl = buildAdminConsentUrl(opts);
  const shared = !!(opts.sharedMailbox || opts.includeSharedScope);
  const subject = 'طلب مراجعة وموافقة مسؤول على تطبيق AZS Mail لإرسال البريد باسم المستخدم';
  const arabic = [
    'السادة فريق تقنية المعلومات،',
    '',
    'أطلب مراجعة تطبيق AZS Mail والموافقة الإدارية عليه داخل مستأجر Microsoft Entra الخاص بالجهة، حتى أتمكن من إرسال رسائل بريد مخصصة من حسابي المؤسسي دون الحاجة إلى صلاحيات مسؤول.',
    '',
    `النطاق: ${domain}`,
    `Application (client) ID: ${clientId}`,
    `Redirect URI: ${DEFAULT_REDIRECT_URI}`,
    'الصلاحيات المفوضة المطلوبة فقط:',
    '- openid, profile, email, offline_access: تسجيل الدخول وتجديد الجلسة.',
    '- Microsoft Graph User.Read: قراءة اسم وبريد الحساب المسجل فقط.',
    '- Microsoft Graph Mail.Send: إرسال البريد باسم المستخدم المسجل فقط.',
    ...(shared ? ['- Microsoft Graph Mail.Send.Shared: الإرسال من صندوق مشترك فقط إذا منحتم حسابي صلاحية Send As عليه.'] : []),
    '',
    'لا يطلب التطبيق قراءة البريد أو حذفه أو الوصول إلى ملفات أو صلاحيات تطبيقية واسعة، ولا يخزن كلمة مرور المستخدم؛ تسجيل الدخول يتم في صفحة مايكروسوفت الرسمية مع PKCE، وتحفظ الرموز مشفرة على جهاز المستخدم عند توفر Windows safeStorage.',
    '',
    'رابط موافقة المسؤول الرسمي:',
    adminConsentUrl,
    '',
    'بدائل مقبولة من جانبكم: إنشاء App Registration أحادي المستأجر داخل الجهة بنفس الصلاحيات الدنيا وإرسال Client ID وTenant ID، أو تفعيل Admin consent workflow لطلبات المستخدمين، أو منح Send As على صندوق مشترك مخصص. أرجو إفادتي بالمسار المعتمد.',
    '',
    'شكرًا لكم.',
  ].join('\n');
  const english = [
    'Dear IT team,',
    '',
    'Please review AZS Mail and grant tenant admin consent in our Microsoft Entra tenant so I can send personalised email from my organisational mailbox without needing administrator privileges.',
    '',
    `Domain: ${domain}`,
    `Application (client) ID: ${clientId}`,
    `Redirect URI: ${DEFAULT_REDIRECT_URI}`,
    'Delegated permissions requested (least privilege): openid, profile, email, offline_access, Microsoft Graph User.Read, and Microsoft Graph Mail.Send' + (shared ? ', plus Mail.Send.Shared only if you grant my account Send As on the shared mailbox.' : '.'),
    'The app does not request mail reading/deletion, file access, or broad application permissions. Sign-in happens on Microsoft’s official page using PKCE; the app never receives or stores the user password, and refresh tokens are encrypted locally when Windows safeStorage is available.',
    '',
    'Official admin-consent URL:',
    adminConsentUrl,
    '',
    'Acceptable alternatives: create a single-tenant app registration in our tenant with the same least-privilege delegated permissions and share its Client ID/Tenant ID; enable the admin consent workflow; or grant Send As on a dedicated shared mailbox.',
    '',
    'Thank you.',
  ].join('\n');
  return { ok: true, subject, arabic, english, adminConsentUrl, clientId, domain, redirectUri: DEFAULT_REDIRECT_URI };
}

function enterpriseSetupGuide(opts = {}) {
  const parsed = opts.workEmail ? parseWorkEmail(opts.workEmail) : null;
  const domain = parsed ? parsed.domain : 'edf.edu.eg';
  return {
    ok: true, domain,
    redirectUris: ENTERPRISE_REDIRECT_URIS,
    permissions: ['openid', 'profile', 'email', 'offline_access', 'User.Read (delegated)', 'Mail.Send (delegated)'],
    links: [
      { label: 'Microsoft Entra admin center', url: 'https://entra.microsoft.com/' },
      { label: 'App registrations', url: 'https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade' },
      { label: 'Admin consent workflow — Microsoft Learn', url: 'https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/configure-admin-consent-workflow' },
      { label: 'Admin consent protocol — Microsoft Learn', url: 'https://learn.microsoft.com/en-us/entra/identity-platform/v2-admin-consent' },
    ],
    steps: [
      `افتح Microsoft Entra admin center وسجّل الدخول بحساب ${domain} نفسه؛ لست بحاجة أن تكون Admin إذا كانت سياسة الجهة تسمح للمستخدمين بتسجيل التطبيقات.`,
      'تأكد أن الدليل الحالي هو دليل جهة العمل الصحيح، ثم Identity ← Applications ← App registrations ← New registration.',
      'الاسم: AZS Mail. Supported account types: Accounts in this organizational directory only (single tenant).',
      'في Redirect URI اختر Public client (mobile & desktop) وأضف http://localhost/ ثم http://localhost:8765/، واضغط Register.',
      'انسخ Application (client) ID وDirectory (tenant) ID من صفحة Overview والصقهما في AZS Mail.',
      'Authentication ← Advanced settings: فعّل Allow public client flows = Yes ثم Save. لا تنشئ Client secret.',
      'API permissions ← Add a permission ← Microsoft Graph ← Delegated permissions، وأضف User.Read وMail.Send فقط. صلاحيات openid/profile/email/offline_access تُطلب وقت تسجيل الدخول.',
      'إذا ظهر Grant admin consent وكنت مخولًا، يمكن منحه؛ وإلا لا تحاول تجاوزه: أرسل حزمة طلب IT أو استخدم Outlook Classic. قد تحتاج الجهة أيضًا إسناد حسابك إذا كان Assignment required مفعّلًا.',
      'ارجع إلى AZS Mail واضغط «اختبار الإعداد المؤسسي»؛ سيفتح تسجيل دخول مايكروسوفت الرسمي ثم يتحقق من الحساب عبر Microsoft Graph دون إرسال رسالة.',
    ],
    warning: 'إذا منعت سياسة الجهة تسجيل التطبيقات أو موافقة المستخدم، فهذا قرار مؤسسي لا يمكن تجاوزه. استخدم Outlook Classic أو حزمة طلب موافقة IT.',
  };
}

function fallbackRoutes() {
  return [
    { id: 'outlook-com', title: 'Outlook Classic على جهازك', needsAdmin: false, sendsFromWorkMailbox: true,
      note: 'الأسرع بلا Azure وبلا موافقة تطبيق خارجي، إذا كان Outlook الكلاسيكي مثبتًا وحساب edf.edu.eg مسجلًا فيه.' },
    { id: 'enterprise-single-tenant', title: 'تطبيق أحادي المستأجر داخل جهة العمل', needsAdmin: false, sendsFromWorkMailbox: true,
      note: 'يعمل إذا سمحت سياسة الجهة بتسجيل التطبيقات وموافقة المستخدم؛ وإلا يحتاج موافقة IT مرة واحدة.' },
    { id: 'it-admin-consent', title: 'موافقة IT على التطبيق الحالي', needsAdmin: true, sendsFromWorkMailbox: true,
      note: 'أنت لا تصبح Admin؛ مسؤول الجهة يوافق مرة واحدة أو يفعّل Admin consent workflow.' },
    { id: 'shared-mailbox', title: 'صندوق مشترك مع Send As', needsAdmin: true, sendsFromWorkMailbox: true,
      note: 'يحتاج منح IT صلاحية Send As وموافقة Mail.Send.Shared عند استخدام Graph.' },
    { id: 'smtp-auth', title: 'SMTP AUTH / App Password', needsAdmin: true, sendsFromWorkMailbox: true,
      note: 'فقط إذا فعّله المسؤول؛ Basic authentication وApp Passwords مقيدة/موقوفة في كثير من المستأجرين.' },
    { id: 'alternate-reply-to', title: 'حساب بديل مع Reply-To', needsAdmin: false, sendsFromWorkMailbox: false,
      note: 'ليس إرسالًا فعليًا من edf.edu.eg ولا يحقق SPF/DKIM/DMARC لذلك النطاق؛ استخدمه كحل أخير فقط.' },
  ];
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
      scope: this.session.scope || null,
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
      err.detail = explained.detail; err.code = explained.code || data.error; err.category = explained.category; err.actions = explained.actions;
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
      scope: tokenData.scope || null,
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
        refresh_token: this.session.refreshToken, scope: this.session.scope || SCOPES,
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
  async _login(opts = {}) {
    const { clientId, tenant, prompt } = opts;
    const hints = buildLoginHints(opts);
    const cid = validateClientId(clientId);
    const ten = resolveTenant({ tenant, accountType: opts.accountType || hints.accountType });
    const scope = scopesFor(opts);
    const { verifier, challenge } = createPkce();
    const state = base64url(crypto.randomBytes(24));
    const { server, port } = await this._startLoopback();
    const redirectUri = `http://localhost:${port}/`;
    try {
      const authUrl = `${this.authority}/${ten}/oauth2/v2.0/authorize?` + new URLSearchParams({
        client_id: cid, response_type: 'code', redirect_uri: redirectUri,
        response_mode: 'query', scope, state,
        ...(hints.loginHint ? { login_hint: hints.loginHint } : {}),
        ...(hints.domainHint ? { domain_hint: hints.domainHint } : {}),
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
            err.detail = explained.detail; err.code = explained.code; err.category = explained.category; err.actions = explained.actions;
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
        redirect_uri: redirectUri, code_verifier: verifier, scope,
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
  async deviceStart(opts = {}) {
    this.cancelDevice();
    const hints = buildLoginHints(opts);
    const cid = validateClientId(opts.clientId);
    const ten = resolveTenant({ tenant: opts.tenant, accountType: opts.accountType || hints.accountType });
    const res = await this._fetch(`${this.authority}/${ten}/oauth2/v2.0/devicecode`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({ client_id: cid, scope: scopesFor(opts) }).toString(),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok || !data.device_code) {
      const explained = explainMicrosoftError(`${data.error || res.status} ${data.error_description || ''}`);
      return { ok: false, message: explained.message, detail: explained.detail, code: explained.code, category: explained.category, actions: explained.actions };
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
          this._emitDevice({ type: 'error', message: e.message, detail: e.detail || null, code: e.code || null, category: e.category || null, actions: e.actions || [] });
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

  async testConnection() {
    if (!this.session) return { ok: false, connected: false, message: 'سجّل الدخول بمايكروسوفت أولاً.', actions: ['outlook-com', 'enterprise-setup'] };
    try {
      const token = await this.getAccessToken();
      const account = await this._fetchAccount(token);
      return { ok: true, connected: true, account, tenant: this.session.tenant, clientId: this.session.clientId,
        message: `اتصال Microsoft Graph يعمل للحساب ${account.email || account.userPrincipalName}. لم يتم إرسال رسالة.` };
    } catch (e) {
      const explained = explainMicrosoftError(e.detail || e.message);
      return { ok: false, connected: true, message: explained.message, detail: explained.detail, code: explained.code, category: explained.category, actions: explained.actions };
    }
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
  async _sendOneGraph(msg, sharedMailbox = '') {
    let refreshed = false;
    let retries = 0;
    for (;;) {
      const token = await this.getAccessToken({ forceRefresh: refreshed && retries === 0 });
      let res;
      try {
        const endpoint = sharedMailbox ? `${this.graphBase}/users/${encodeURIComponent(sharedMailbox)}/sendMail` : `${this.graphBase}/me/sendMail`;
        res = await this._fetch(endpoint, {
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
    if (payload.sharedMailbox && !isValidEmail(cleanStr(payload.sharedMailbox))) throw new Error('بريد الصندوق المشترك غير صالح.');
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
      account: cleanStr(payload.sharedMailbox).toLowerCase() || this.session.account.email || '',
      perMinute: 30, // Exchange pacing cap
      history: deps.history || null,
      sleep: deps.sleep || this.sleep, now: deps.now || this.now,
      onProgress: deps.onProgress || payload.onProgress,
      cancelToken: deps.cancelToken || payload.cancelToken || { cancelled: false },
      sendOne: async (msg) => this._sendOneGraph(this._graphMessage(msg), cleanStr(payload.sharedMailbox).toLowerCase()),
    });
  }
}

module.exports = {
  MicrosoftManager, DEFAULT_CLIENT_ID, SCOPES, GRAPH_ATTACHMENT_LIMIT,
  DEFAULT_REDIRECT_URI, ENTERPRISE_REDIRECT_URIS, GRAPH_SCOPES, SHARED_SCOPE,
  resolveTenant, createPkce, explainMicrosoftError, parseWorkEmail,
  buildLoginHints, scopesFor, buildAdminConsentUrl, buildItConsentPackage,
  enterpriseSetupGuide, fallbackRoutes, validateClientId,
};
