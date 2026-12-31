'use strict';
const { newId, cleanStr, sanitizeHeader, parseEmailList, isValidEmail } = require('./util');
const { normalizeRecipients, renderTemplate, matchRecipientAttachments } = require('./data');
const { Pacer } = require('./pacing');

/**
 * Shared campaign runner for SMTP and Graph.
 * sendOne({recipient, subject, body, isHtml, attachments}) must resolve on
 * definite acceptance and throw on failure; set err.uncertain=true when the
 * message may already have been accepted (never auto-resent / never resumed).
 */
async function runCampaign(opts) {
  const {
    via, account = '', subject = '', body = '', isHtml = false,
    sharedAttachments = [], csvDir = '', folderDir = '', folderFiles = [], cc = '', bcc = '', replyTo = '',
    strategy = 'auto', delayMs = 0, perMinute = 0,
    sendOne, onProgress = null, cancelToken = { cancelled: false },
    history = null, sleep, now = () => Date.now(),
  } = opts;
  let recipients = opts.recipients;
  let invalid = []; let duplicates = [];
  if (!recipients && opts.rows) {
    const norm = normalizeRecipients(opts.rows, opts.mapping || {});
    recipients = norm.recipients; invalid = norm.invalid; duplicates = norm.duplicates;
  }
  recipients = recipients || [];
  if (!Array.isArray(recipients) || recipients.length > 10000) throw new Error('عدد المستلمين أكبر من الحد المسموح في الحملة الواحدة (10,000).');
  if (String(body || '').length > 1024 * 1024) throw new Error('نص الرسالة أكبر من الحد المسموح (1 MB).');
  const ccList = parseEmailList(cc); const bccList = parseEmailList(bcc); const replyToList = parseEmailList(replyTo);
  const seenEmails = new Set();
  recipients = recipients.filter((r) => {
    const email = cleanStr(r && r.email).toLowerCase();
    if (!isValidEmail(email) || seenEmails.has(email)) return false;
    seenEmails.add(email); r.email = email; r.fields = r.fields || r.vars || {};
    return true;
  });
  const campaignId = opts.campaignId || newId('campaign');
  const started = now();

  // Shared attachment problems abort before anything is sent.
  const sharedProbe = matchRecipientAttachments(
    { email: 'probe@example.com', attachment: '' },
    { shared: sharedAttachments, strategy: 'none' },
  );
  if (sharedProbe.missing.length) {
    const names = sharedProbe.missing.map((m) => m.name).join('، ');
    throw new Error(`مرفقات مشتركة غير موجودة: ${names}`);
  }

  if (history) history.beginCampaign({ id: campaignId, via, account, subject, recipients });

  const pacer = new Pacer({ delayMs, perMinute, sleep, now });
  const results = [];
  let sent = 0; let failed = 0; let cancelled = false;

  for (let i = 0; i < recipients.length; i++) {
    if (cancelToken.cancelled) { cancelled = true; break; }
    const recipient = recipients[i];
    const matched = matchRecipientAttachments(recipient, {
      csvDir, folderDir, folderFiles, shared: sharedAttachments, strategy,
    });
    const attachmentNames = matched.attachments.map((a) => a.name);
    let result;
    if (matched.missing.length) {
      result = {
        email: recipient.email, ok: false, status: 'failed',
        error: `مرفق غير موجود: ${matched.missing.map((m) => m.name).join('، ')}`,
        attachments: attachmentNames, at: new Date(now()).toISOString(),
      };
    } else if (matched.attachments.reduce((sum, a) => sum + (a.size || 0), 0) > 25 * 1024 * 1024) {
      result = { email: recipient.email, ok: false, status: 'failed', error: 'إجمالي المرفقات أكبر من 25 MB.', attachments: attachmentNames, at: new Date(now()).toISOString() };
    } else {
      await pacer.waitTurn();
      if (cancelToken.cancelled) { cancelled = true; break; }
      try {
        await sendOne({
          recipient,
          subject: sanitizeHeader(renderTemplate(subject, recipient)),
          cc: ccList, bcc: bccList, replyTo: replyToList,
          body: renderTemplate(body, recipient),
          isHtml, attachments: matched.attachments,
        });
        result = {
          email: recipient.email, ok: true, status: 'accepted', error: null,
          attachments: attachmentNames, at: new Date(now()).toISOString(),
        };
      } catch (err) {
        result = {
          email: recipient.email, ok: false,
          status: err && err.uncertain ? 'uncertain' : 'failed',
          error: cleanStr(err && err.message) || 'فشل الإرسال.',
          attachments: attachmentNames, at: new Date(now()).toISOString(),
        };
      }
    }
    if (result.ok) sent++; else failed++;
    results.push(result);
    if (history) history.recordResult(campaignId, result);
    if (onProgress) {
      const done = i + 1;
      const elapsedMs = now() - started;
      onProgress({
        campaignId, index: i, total: recipients.length, email: recipient.email,
        ok: result.ok, status: result.status, error: result.error,
        sent, failed, attachments: attachmentNames, elapsedMs,
        etaMs: done > 0 ? Math.round((elapsedMs / done) * (recipients.length - done)) : 0,
        via,
      });
    }
  }
  if (history) history.finishCampaign(campaignId, { cancelled });
  return {
    campaignId, sent, failed, total: recipients.length, cancelled,
    results, via, account, invalid, duplicates,
  };
}

module.exports = { runCampaign };
