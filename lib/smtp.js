'use strict';
const { cleanStr, isValidEmail, sanitizeHeader } = require('./util');
const { runCampaign } = require('./campaign');

const PROVIDERS = {
  gmail: { host: 'smtp.gmail.com', port: 465, secure: true, perMinute: 0, label: 'Gmail' },
  outlook: { host: 'smtp.office365.com', port: 587, secure: false, requireTLS: true, perMinute: 30, label: 'Outlook / Microsoft 365' },
  custom: { host: '', port: 587, secure: false, perMinute: 0, label: 'Custom SMTP' },
};

function resolveSmtpConfig(cfg = {}) {
  const kind = cfg.provider || cfg.kind;
  const provider = PROVIDERS[kind] ? kind : (String(cfg.host || '').toLowerCase() === 'smtp.office365.com' ? 'outlook' : String(cfg.host || '').toLowerCase() === 'smtp.gmail.com' ? 'gmail' : 'custom');
  const preset = PROVIDERS[provider];
  const host = cleanStr(cfg.host) || preset.host;
  const port = Number(cfg.port) || preset.port;
  const secure = cfg.secure != null ? !!cfg.secure : (port === 465 ? true : preset.secure);
  return {
    provider, host, port, secure,
    requireTLS: secure ? false : !['localhost', '127.0.0.1', '::1'].includes(host.toLowerCase()),
    user: cleanStr(cfg.user || cfg.email),
    pass: cfg.pass || cfg.password || cfg.appPassword || '',
    fromName: sanitizeHeader(cfg.fromName, 100),
    from: cleanStr(cfg.from),
    perMinute: provider === 'outlook' ? 30 : (Number(cfg.perMinute) || 0),
  };
}
function validateSmtpConfig(cfg) {
  const c = resolveSmtpConfig(cfg);
  if (!c.host) return 'أدخل خادم SMTP (Host).';
  if (!/^[A-Za-z0-9.-]+$/.test(c.host) || c.host.includes('..')) return 'خادم SMTP غير صالح.';
  if (!Number.isInteger(c.port) || c.port < 1 || c.port > 65535) return 'منفذ SMTP غير صالح.';
  if (c.from && !isValidEmail(c.from)) return 'بريد المرسل (From) غير صالح.';
  if (!isValidEmail(c.user)) return 'أدخل بريداً إلكترونياً صحيحاً لحساب الإرسال.';
  if (!c.pass) {
    return c.provider === 'outlook'
      ? 'أدخل كلمة مرور التطبيق (App Password) لحساب Outlook، أو استخدم تسجيل الدخول بمايكروسوفت.'
      : 'أدخل كلمة المرور أو كلمة مرور التطبيق.';
  }
  return null;
}
function buildTransportOptions(cfg) {
  const c = resolveSmtpConfig(cfg);
  return {
    host: c.host, port: c.port, secure: c.secure, requireTLS: c.requireTLS,
    auth: { user: c.user, pass: c.pass },
    pool: true, maxConnections: 1, maxMessages: Infinity,
    connectionTimeout: 30000, greetingTimeout: 30000, socketTimeout: 60000,
    tls: { minVersion: 'TLSv1.2' },
  };
}
function defaultTransportFactory(options) {
  let nodemailer;
  try { nodemailer = require('nodemailer'); }
  catch { throw new Error('حزمة nodemailer غير مثبّتة في هذا البناء.'); }
  return nodemailer.createTransport(options);
}

/**
 * Classify a nodemailer error. A server reply (responseCode) is a definite
 * outcome. A dropped connection during/after DATA is uncertain: the server
 * may have accepted the message, so it must never be auto-retried/resumed.
 */
function classifySmtpError(err) {
  if (!err) return { uncertain: false, message: 'فشل الإرسال.' };
  const message = cleanStr(err.response || err.message) || 'فشل الإرسال.';
  if (err.responseCode) return { uncertain: false, message };
  const command = String(err.command || '').toUpperCase();
  const definitePhases = ['CONN', 'EHLO', 'HELO', 'AUTH', 'MAIL FROM', 'RCPT TO', 'STARTTLS'];
  if (command === 'DATA' || /data/i.test(message) && !definitePhases.includes(command)) {
    return { uncertain: true, message: `انقطع الاتصال أثناء إرسال الرسالة؛ قد تكون وصلت. لن تتم إعادة إرسالها تلقائياً. (${message})` };
  }
  if (['EAUTH'].includes(err.code)) {
    return { uncertain: false, message: `فشل تسجيل الدخول إلى خادم البريد. تأكد من كلمة مرور التطبيق. (${message})` };
  }
  return { uncertain: false, message };
}

async function testConnection(cfg, deps = {}) {
  const err = validateSmtpConfig(cfg);
  if (err) return { ok: false, message: err };
  const factory = deps.transportFactory || defaultTransportFactory;
  const transporter = factory(buildTransportOptions(cfg));
  try {
    await transporter.verify();
    return { ok: true, message: 'تم الاتصال بخادم البريد بنجاح.' };
  } catch (e) {
    return { ok: false, message: classifySmtpError(e).message };
  } finally {
    if (transporter.close) transporter.close();
  }
}

async function sendSmtpCampaign(payload, deps = {}) {
  const cfg = payload.config || payload.cfg || {};
  const err = validateSmtpConfig(cfg);
  if (err) throw new Error(err);
  const resolved = resolveSmtpConfig(cfg);
  const factory = deps.transportFactory || defaultTransportFactory;
  const transporter = factory(buildTransportOptions(cfg));
  const fromAddress = resolved.from || resolved.user;
  const from = resolved.fromName ? `"${resolved.fromName.replace(/"/g, '')}" <${fromAddress}>` : fromAddress;
  try {
    return await runCampaign({
      ...payload,
      via: payload.via || `smtp-${resolved.provider}`,
      account: resolved.user,
      perMinute: resolved.perMinute,
      history: deps.history || null,
      sleep: deps.sleep, now: deps.now,
      onProgress: deps.onProgress || payload.onProgress,
      cancelToken: deps.cancelToken || payload.cancelToken || { cancelled: false },
      sendOne: async ({ recipient, subject, body, isHtml, attachments, cc, bcc, replyTo }) => {
        try {
          await transporter.sendMail({
            from, to: recipient.email, subject, cc, bcc, replyTo,
            ...(isHtml ? { html: body } : { text: body }),
            attachments: attachments.map((a) => ({ filename: a.name, path: a.path })),
          });
        } catch (e) {
          const c = classifySmtpError(e);
          const wrapped = new Error(c.message);
          wrapped.uncertain = c.uncertain;
          throw wrapped; // single attempt only — never auto-retry SMTP
        }
      },
    });
  } finally {
    if (transporter.close) transporter.close();
  }
}

module.exports = {
  PROVIDERS, resolveSmtpConfig, validateSmtpConfig, buildTransportOptions,
  classifySmtpError, testConnection, sendSmtpCampaign,
};
