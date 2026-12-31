'use strict';
const fs = require('fs');
const path = require('path');
const { ensureDir, isAllowedExternalUrl, fileInfo, listFolderFiles, newId, stripSecrets } = require('./util');
const data = require('./data');
const { extractZipBuffer } = require('./zip');
const smtp = require('./smtp');

// Only these may run while locked. Everything else — history, settings,
// Microsoft status/login, send, file pickers, import, draft, templates —
// is gated in the main process until unlock.
const LOCK_EXEMPT = new Set(['lockStatus', 'unlock', 'unlockWithRecovery']);

function createHandlers(deps) {
  const {
    lock, history, microsoft, userDataDir,
    dialog = null, shellOpenExternal = null, emit = () => {},
    transportFactory = null, sleep, now,
  } = deps;
  let currentCancelToken = null;

  const progress = (event) => emit('azs:progress', event);
  const deviceEvent = (event) => emit('azs:msDevice', event);
  if (microsoft && !microsoft.onDeviceEvent) microsoft.onDeviceEvent = deviceEvent;

  async function pickFiles(options) {
    if (!dialog) throw new Error('منتقي الملفات غير متاح.');
    const result = await dialog.showOpenDialog(options);
    if (result.canceled || !result.filePaths.length) return { ok: false, canceled: true, files: [] };
    return { ok: true, files: result.filePaths.map(fileInfo), paths: result.filePaths };
  }

  const handlers = {
    /* ---- lock ---- */
    lockStatus: async () => lock.status(),
    unlock: async (p = {}) => lock.unlock(p.code),
    unlockWithRecovery: async (p = {}) => lock.unlockWithRecovery(p),
    setupLock: async (p = {}) => lock.setupLock(p),
    changeLockCode: async (p = {}) => lock.changeLockCode(p),
    lockNow: async () => lock.lockNow(),
    setAutoLock: async (p = {}) => {
      const r = lock.setAutoLock(p.minutes);
      if (r.ok) history.saveSettings({ autoLockMinutes: r.autoLockMinutes });
      return r;
    },
    touchActivity: async () => lock.touch(),

    /* ---- files / import ---- */
    pickAttachments: async () => pickFiles({ properties: ['openFile', 'multiSelections'] }),
    pickFolder: async () => {
      if (!dialog) throw new Error('منتقي المجلدات غير متاح.');
      const result = await dialog.showOpenDialog({ properties: ['openDirectory'] });
      if (result.canceled || !result.filePaths.length) return { ok: false, canceled: true, files: [] };
      const dir = result.filePaths[0];
      return { ok: true, dir, path: dir, files: listFolderFiles(dir) };
    },
    pickCsv: async () => pickFiles({
      properties: ['openFile'],
      filters: [{ name: 'CSV', extensions: ['csv', 'tsv', 'txt', 'xlsx'] }],
    }),
    pickDataFile: async () => {
      const picked = await pickFiles({
        properties: ['openFile'],
        filters: [{ name: 'Recipients', extensions: ['csv', 'xlsx', 'tsv', 'txt'] }],
      });
      if (!picked.ok) return picked;
      const parsed = data.parseDataFile(picked.paths[0]);
      return { ok: true, path: picked.paths[0], ...parsed, preview: data.previewRecipients(parsed.rows, parsed.detectedMapping) };
    },
    parseDataFile: async (p = {}) => {
      let parsed;
      if (p.path) parsed = data.parseDataFile(p.path);
      else if (p.base64) { if (String(p.base64).length > 36 * 1024 * 1024) throw new Error('الملف أكبر من الحد المسموح.'); parsed = data.parseDataBuffer(Buffer.from(p.base64, 'base64'), p.name || 'data.csv', p.dir || ''); }
      else if (p.text != null) parsed = data.parseDataText(p.text, p.name || 'data.csv', p.dir || '');
      else if (Array.isArray(p.manual)) parsed = { name: 'manual', dir: '', warnings: [], ...data.normalizeManualData(p.manual) };
      else throw new Error('لا توجد بيانات لتحليلها.');
      return { ok: true, ...parsed, preview: data.previewRecipients(parsed.rows, p.mapping || parsed.detectedMapping) };
    },
    parsePastedData: async (p = {}) => {
      const parsed = data.parsePastedData(p.text || '');
      return { ok: true, ...parsed, preview: data.previewRecipients(parsed.rows, p.mapping || parsed.detectedMapping) };
    },
    previewRecipients: async (p = {}) => ({
      ok: true,
      ...data.previewRecipients(p.rows || [], p.mapping || {}, {
        csvDir: p.csvDir, folderDir: p.folderDir, folderFiles: p.folderFiles,
        shared: p.sharedAttachments || p.attachments || [], strategy: p.strategy,
      }),
    }),
    downloadTemplate: async (p = {}) => {
      const tpl = data.generateTemplate(p.format || 'csv');
      let target = null;
      if (dialog && dialog.showSaveDialog) {
        const result = await dialog.showSaveDialog({ defaultPath: tpl.name });
        if (result.canceled || !result.filePath) return { ok: false, canceled: true };
        target = result.filePath;
      } else {
        target = path.join(ensureDir(path.join(userDataDir, 'templates')), tpl.name);
      }
      fs.writeFileSync(target, tpl.buffer);
      return { ok: true, path: target, name: path.basename(target), format: tpl.format };
    },
    pickZipAttachments: async () => {
      const picked = await pickFiles({
        properties: ['openFile'],
        filters: [{ name: 'ZIP', extensions: ['zip'] }],
      });
      if (!picked.ok) return picked;
      return handlers.extractZipAttachments({ path: picked.paths[0] });
    },
    extractZipAttachments: async (p = {}) => {
      if (p.path && path.extname(p.path).toLowerCase() !== '.zip') throw new Error('اختر ملف ZIP صالحاً.');
      if (p.path && fs.statSync(p.path).size > 100 * 1024 * 1024) throw new Error('ملف ZIP أكبر من الحد المسموح (100 MB).');
      if (p.base64 && String(p.base64).length > 140 * 1024 * 1024) throw new Error('ملف ZIP أكبر من الحد المسموح.');
      const buffer = p.path ? fs.readFileSync(p.path)
        : p.base64 ? Buffer.from(p.base64, 'base64') : null;
      if (!buffer) throw new Error('اختر ملف ZIP أولاً.');
      const dest = path.join(ensureDir(path.join(userDataDir, 'zip-attachments')), newId('zip'));
      const result = extractZipBuffer(buffer, dest, p.limits || {});
      return { ok: true, dir: result.dir, files: result.files, rejected: result.rejected };
    },
    matchAttachments: async (p = {}) => ({ ok: true, matches: data.matchAttachments(p) }),
    validateAttachments: async (p = {}) => data.validateAttachments(p),

    /* ---- draft ---- */
    saveDraft: async (p = {}) => { const d = stripSecrets(p.draft || p); if (JSON.stringify(d).length > 5 * 1024 * 1024) throw new Error('المسودة أكبر من الحد المسموح.'); return history.saveDraft(d); },
    getDraft: async () => ({ ok: true, draft: history.getDraft() }),
    clearDraft: async () => history.clearDraft(),

    /* ---- sending ---- */
    testConnection: async (p = {}) => smtp.testConnection(p.config || p, { transportFactory }),
    sendMail: async (p = {}) => {
      currentCancelToken = { cancelled: false };
      try {
        return await smtp.sendSmtpCampaign(normalizeSendPayload(p), {
          history, transportFactory, sleep, now,
          onProgress: progress, cancelToken: currentCancelToken,
        });
      } finally { currentCancelToken = null; }
    },
    sendGraph: async (p = {}) => {
      currentCancelToken = { cancelled: false };
      try {
        return await microsoft.sendGraphCampaign(normalizeSendPayload(p), {
          history, sleep, now, onProgress: progress, cancelToken: currentCancelToken,
        });
      } finally { currentCancelToken = null; }
    },
    cancelSend: async () => {
      if (currentCancelToken) currentCancelToken.cancelled = true;
      return { ok: true, cancelling: !!currentCancelToken };
    },
    resumeCampaign: async (p = {}) => {
      const info = history.resumableRecipients(p.campaignId);
      if (!info) throw new Error('الحملة غير موجودة في السجل.');
      if (!info.recipients.length) {
        return {
          ok: true, campaignId: p.campaignId, sent: 0, failed: 0, total: 0,
          cancelled: false, results: [], via: info.campaign.via,
          skippedAccepted: info.skippedAccepted, skippedUncertain: info.skippedUncertain,
          message: 'لا يوجد مستلمون قابلون لإعادة الإرسال (تم إرسال الكل أو النتيجة غير مؤكدة).',
        };
      }
      const payload = normalizeSendPayload({
        ...p,
        subject: p.subject != null ? p.subject : info.campaign.subject,
        recipients: info.recipients,
        campaignId: p.campaignId,
      });
      currentCancelToken = { cancelled: false };
      try {
        const viaGraph = p.via === 'microsoft-graph' || info.campaign.via === 'microsoft-graph' ||
          (p.config && p.config.provider === 'microsoft');
        const result = viaGraph
          ? await microsoft.sendGraphCampaign(payload, {
            history, sleep, now, onProgress: progress, cancelToken: currentCancelToken,
          })
          : await smtp.sendSmtpCampaign(payload, {
            history, transportFactory, sleep, now, onProgress: progress, cancelToken: currentCancelToken,
          });
        return { ...result, skippedAccepted: info.skippedAccepted, skippedUncertain: info.skippedUncertain };
      } finally { currentCancelToken = null; }
    },

    /* ---- Microsoft ---- */
    msLogin: async (p = {}) => microsoft.login(p),
    msSwitchAccount: async (p = {}) => microsoft.switchAccount(p),
    msDeviceStart: async (p = {}) => microsoft.deviceStart(p),
    msDeviceCancel: async () => microsoft.cancelDevice(),
    msLogout: async () => microsoft.logout(),
    msStatus: async () => microsoft.status(),

    /* ---- history / settings ---- */
    getHistory: async () => history.getHistory(),
    clearHistory: async () => history.clearHistory(),
    exportHistory: async () => {
      const payload = JSON.stringify(history.getHistory(), null, 2);
      let target = null;
      if (dialog && dialog.showSaveDialog) {
        const result = await dialog.showSaveDialog({ defaultPath: 'azs-mail-history.json' });
        if (result.canceled || !result.filePath) return { ok: false, canceled: true };
        target = result.filePath;
      } else {
        target = path.join(ensureDir(path.join(userDataDir, 'exports')), 'azs-mail-history.json');
      }
      fs.writeFileSync(target, payload);
      return { ok: true, path: target };
    },
    getSettings: async () => history.getSettings(),
    saveSettings: async (p = {}) => {
      const clean = stripSecrets(p.settings || p); if (JSON.stringify(clean).length > 5 * 1024 * 1024) throw new Error('الإعدادات أكبر من الحد المسموح.');
      const saved = history.saveSettings(clean);
      if (typeof saved.autoLockMinutes === 'number') lock.setAutoLock(saved.autoLockMinutes);
      return { ok: true, settings: saved };
    },
    openExternal: async (p = {}) => {
      const url = typeof p === 'string' ? p : p.url;
      if (!isAllowedExternalUrl(url)) {
        return { ok: false, message: 'رابط خارجي غير مسموح به.' };
      }
      if (shellOpenExternal) await shellOpenExternal(url);
      return { ok: true, url };
    },
  };

  function normalizeSendPayload(p) {
    return {
      ...p,
      sharedAttachments: p.sharedAttachments || p.attachments || [],
      folderFiles: p.folderFiles || [],
    };
  }

  async function dispatch(name, payload) {
    const handler = handlers[name];
    if (!handler) throw new Error(`عملية غير معروفة: ${name}`);
    if (!LOCK_EXEMPT.has(name)) {
      if (!lock.isUnlocked()) {
        const err = new Error('التطبيق مقفل. أدخل كود التفعيل أو الكود الشخصي أولاً.');
        err.code = 'LOCKED';
        throw err;
      }
      lock.touch();
    }
    return handler(payload || {});
  }

  return { handlers, dispatch, LOCK_EXEMPT };
}

module.exports = { createHandlers, LOCK_EXEMPT };
