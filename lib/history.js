'use strict';
const path = require('path');
const { JsonStore } = require('./store');
const { newId, stripSecrets } = require('./util');

const DEFAULT_SETTINGS = {
  theme: 'dark', language: 'ar', delayMs: 1000, autoLockMinutes: 15,
  provider: 'outlook', fromName: 'Ahmed Zarea', saveToSentItems: true,
};

class HistoryStore {
  constructor(dir, { encryptor = null, now = () => Date.now() } = {}) {
    this.dir = dir;
    this.now = now;
    this.historyStore = new JsonStore(path.join(dir, 'history.json'), { encryptor, defaultValue: { campaigns: [] } });
    this.settingsStore = new JsonStore(path.join(dir, 'settings.json'), { encryptor, defaultValue: { ...DEFAULT_SETTINGS } });
    this.draftStore = new JsonStore(path.join(dir, 'draft.json'), { encryptor, defaultValue: null });
  }
  _history() {
    const h = this.historyStore.read();
    return h && Array.isArray(h.campaigns) ? h : { campaigns: [] };
  }
  _saveHistory(h) { this.historyStore.write(h); }

  /** Create campaign + pending per-recipient idempotency records before sending. */
  beginCampaign({ id, via, account = '', subject = '', recipients = [] }) {
    const campaignId = id || newId('campaign');
    const h = this._history();
    let campaign = h.campaigns.find((c) => c.id === campaignId);
    if (!campaign) {
      campaign = {
        id: campaignId, startedAt: new Date(this.now()).toISOString(), finishedAt: null,
        via, account, subject, total: recipients.length, sent: 0, failed: 0,
        cancelled: false, results: [], recipientRecords: [],
      };
      h.campaigns.unshift(campaign);
    }
    for (const r of recipients) {
      const recipientId = `${campaignId}:${String(r.email).toLowerCase()}`;
      if (!campaign.recipientRecords.some((x) => x.recipientId === recipientId)) {
        campaign.recipientRecords.push({
          recipientId, email: r.email, name: r.name || '', company: r.company || '',
          city: r.city || '', attachment: r.attachment || '', fields: r.fields || {},
          status: 'pending', ok: false, error: null, attachments: [], at: null, attempts: 0,
        });
      }
    }
    campaign.total = campaign.recipientRecords.length;
    this._saveHistory(h);
    return campaign;
  }
  recordResult(campaignId, result) {
    const h = this._history();
    const campaign = h.campaigns.find((c) => c.id === campaignId);
    if (!campaign) return null;
    const recipientId = `${campaignId}:${String(result.email).toLowerCase()}`;
    let rec = campaign.recipientRecords.find((x) => x.recipientId === recipientId);
    if (!rec) {
      rec = { recipientId, email: result.email, fields: {}, attempts: 0 };
      campaign.recipientRecords.push(rec);
    }
    // An accepted recipient is never overwritten by a later attempt.
    if (rec.status !== 'accepted') {
      rec.status = result.status || (result.ok ? 'accepted' : 'failed');
      rec.ok = !!result.ok;
      rec.error = result.error || null;
      rec.attachments = result.attachments || [];
      rec.at = result.at || new Date(this.now()).toISOString();
      rec.attempts = (rec.attempts || 0) + 1;
    }
    campaign.results = campaign.recipientRecords
      .filter((x) => x.at)
      .map((x) => ({ email: x.email, ok: x.ok, status: x.status, error: x.error, attachments: x.attachments, at: x.at }));
    campaign.sent = campaign.recipientRecords.filter((x) => x.status === 'accepted').length;
    campaign.failed = campaign.recipientRecords.filter((x) => ['failed', 'uncertain'].includes(x.status)).length;
    campaign.total = campaign.recipientRecords.length;
    this._saveHistory(h);
    return campaign;
  }
  finishCampaign(campaignId, { cancelled = false } = {}) {
    const h = this._history();
    const campaign = h.campaigns.find((c) => c.id === campaignId);
    if (!campaign) return null;
    campaign.finishedAt = new Date(this.now()).toISOString();
    campaign.cancelled = !!cancelled;
    campaign.sent = campaign.recipientRecords.filter((x) => x.status === 'accepted').length;
    campaign.failed = campaign.recipientRecords.filter((x) => ['failed', 'uncertain'].includes(x.status)).length;
    this._saveHistory(h);
    return campaign;
  }
  getCampaign(campaignId) {
    return this._history().campaigns.find((c) => c.id === campaignId) || null;
  }
  /** Recipients safe to (re)send: failed/pending only — never accepted/uncertain. */
  resumableRecipients(campaignId) {
    const campaign = this.getCampaign(campaignId);
    if (!campaign) return null;
    const resumable = [];
    let skippedAccepted = 0; let skippedUncertain = 0;
    for (const rec of campaign.recipientRecords) {
      if (rec.status === 'accepted') { skippedAccepted++; continue; }
      if (rec.status === 'uncertain') { skippedUncertain++; continue; }
      resumable.push({
        email: rec.email, name: rec.name || '', company: rec.company || '',
        city: rec.city || '', attachment: rec.attachment || '', fields: rec.fields || {},
      });
    }
    return { campaign, recipients: resumable, skippedAccepted, skippedUncertain };
  }
  getHistory() {
    const { campaigns } = this._history();
    const stats = {
      totalCampaigns: campaigns.length, totalRecipients: 0, totalSent: 0,
      totalFailed: 0, successRate: 0, lastCampaignAt: campaigns[0] ? campaigns[0].startedAt : null,
    };
    const dailyMap = new Map();
    const events = [];
    for (const c of campaigns) {
      stats.totalRecipients += c.total || 0;
      stats.totalSent += c.sent || 0;
      stats.totalFailed += c.failed || 0;
      const date = String(c.startedAt || '').slice(0, 10);
      if (date) {
        const d = dailyMap.get(date) || { date, campaigns: 0, sent: 0, failed: 0, total: 0 };
        d.campaigns++; d.sent += c.sent || 0; d.failed += c.failed || 0; d.total += c.total || 0;
        dailyMap.set(date, d);
      }
      events.push({
        id: c.id, at: c.finishedAt || c.startedAt, type: 'campaign', via: c.via,
        account: c.account, subject: c.subject, sent: c.sent, failed: c.failed, total: c.total,
      });
    }
    const attempted = stats.totalSent + stats.totalFailed;
    stats.successRate = attempted ? Math.round((stats.totalSent / attempted) * 1000) / 10 : 0;
    const daily = [...dailyMap.values()].sort((a, b) => a.date.localeCompare(b.date));
    return { campaigns, events, stats, daily };
  }
  clearHistory() { this._saveHistory({ campaigns: [] }); return { ok: true }; }

  getSettings() { return { ...DEFAULT_SETTINGS, ...(this.settingsStore.read() || {}) }; }
  saveSettings(settings) {
    const merged = { ...this.getSettings(), ...stripSecrets(settings || {}) };
    this.settingsStore.write(merged);
    return merged;
  }
  saveDraft(draft) {
    const clean = { ...stripSecrets(draft || {}), savedAt: new Date(this.now()).toISOString() };
    this.draftStore.write(clean);
    return { ok: true, savedAt: clean.savedAt };
  }
  getDraft() { return this.draftStore.read() || null; }
  clearDraft() { this.draftStore.clear(); return { ok: true }; }
}

module.exports = { HistoryStore, DEFAULT_SETTINGS };
