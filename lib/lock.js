'use strict';
const crypto = require('crypto');
const { JsonStore } = require('./store');

// SHA-256 of Ahmed's fixed activation code (normalized). The code itself is
// never present in source, tests, or reports.
const ACTIVATION_HASH = '992b06c6536f3066421c2b0fcd08d05ff951673d632cfabb86069131f365564a';

function normalizeActivation(input) {
  return String(input == null ? '' : input).replace(/\s+/g, '').toUpperCase();
}
function sha256Hex(s) { return crypto.createHash('sha256').update(s, 'utf8').digest('hex'); }
function timingSafeHexEqual(aHex, bHex) {
  const a = Buffer.from(String(aHex), 'hex');
  const b = Buffer.from(String(bHex), 'hex');
  if (a.length !== b.length || a.length === 0) return false;
  return crypto.timingSafeEqual(a, b);
}
function hashPersonalCode(code) {
  const salt = crypto.randomBytes(16).toString('hex');
  const params = { N: 16384, r: 8, p: 1, keylen: 64 };
  const hash = crypto.scryptSync(String(code), Buffer.from(salt, 'hex'), params.keylen,
    { N: params.N, r: params.r, p: params.p }).toString('hex');
  return { salt, hash, params, createdAt: new Date().toISOString() };
}
function verifyPersonalCode(code, record) {
  if (!record || !record.salt || !record.hash) return false;
  const params = record.params || { N: 16384, r: 8, p: 1, keylen: 64 };
  const derived = crypto.scryptSync(String(code), Buffer.from(record.salt, 'hex'),
    params.keylen || 64, { N: params.N, r: params.r, p: params.p });
  const expected = Buffer.from(record.hash, 'hex');
  return derived.length === expected.length && crypto.timingSafeEqual(derived, expected);
}
function validatePersonalCode(code, confirmCode) {
  const c = String(code == null ? '' : code);
  if (c.length < 6) return 'الكود الشخصي يجب أن يكون 6 أحرف أو أرقام على الأقل.';
  if (c.length > 128) return 'الكود الشخصي طويل جداً.';
  if (confirmCode != null && String(confirmCode) !== c) return 'الكودان غير متطابقين.';
  return null;
}

class LockManager {
  constructor({
    file, encryptor = null, activationHash = ACTIVATION_HASH,
    now = () => Date.now(), maxAttempts = 5,
    baseLockoutMs = 30 * 1000, maxLockoutMs = 15 * 60 * 1000,
    defaultAutoLockMinutes = 15,
  } = {}) {
    this.store = new JsonStore(file, { encryptor, defaultValue: null });
    this.activationHash = activationHash;
    this.now = now;
    this.maxAttempts = maxAttempts;
    this.baseLockoutMs = baseLockoutMs;
    this.maxLockoutMs = maxLockoutMs;
    this.unlocked = false;
    this.lastActivityAt = 0;
    this.state = this.store.read() || {
      activated: false, personal: null, failedAttempts: 0,
      lockoutCount: 0, lockedUntil: 0, autoLockMinutes: defaultAutoLockMinutes,
    };
    if (typeof this.state.autoLockMinutes !== 'number') this.state.autoLockMinutes = defaultAutoLockMinutes;
  }
  persist() { this.store.write(this.state); }
  isLockedOut() { return this.state.lockedUntil > this.now(); }
  attemptsRemaining() {
    if (this.isLockedOut()) return 0;
    return Math.max(0, this.maxAttempts - (this.state.failedAttempts || 0));
  }
  status() {
    this.checkAutoLock();
    return {
      configured: true, // fixed activation code is always configured
      activationRequired: !this.state.activated,
      personalCodeConfigured: !!this.state.personal,
      unlocked: this.unlocked,
      lockedUntil: this.isLockedOut() ? this.state.lockedUntil : null,
      attemptsRemaining: this.attemptsRemaining(),
      autoLockMinutes: this.state.autoLockMinutes,
    };
  }
  checkAutoLock() {
    const mins = this.state.autoLockMinutes;
    if (this.unlocked && mins > 0 && this.lastActivityAt &&
        this.now() - this.lastActivityAt > mins * 60 * 1000) {
      this.unlocked = false;
      return true;
    }
    return false;
  }
  touch() { if (this.unlocked) this.lastActivityAt = this.now(); return { ok: this.unlocked }; }
  isUnlocked() { this.checkAutoLock(); return this.unlocked; }

  _matchesActivation(code) {
    return timingSafeHexEqual(sha256Hex(normalizeActivation(code)), this.activationHash);
  }
  _registerFailure() {
    this.state.failedAttempts = (this.state.failedAttempts || 0) + 1;
    let lockedUntil = null;
    if (this.state.failedAttempts >= this.maxAttempts) {
      const wait = Math.min(this.baseLockoutMs * Math.pow(2, this.state.lockoutCount || 0), this.maxLockoutMs);
      this.state.lockedUntil = this.now() + wait;
      this.state.lockoutCount = (this.state.lockoutCount || 0) + 1;
      this.state.failedAttempts = 0;
      lockedUntil = this.state.lockedUntil;
    }
    this.persist();
    return lockedUntil;
  }
  _registerSuccess(viaActivation) {
    this.unlocked = true;
    this.lastActivityAt = this.now();
    this.state.failedAttempts = 0;
    this.state.lockoutCount = 0;
    this.state.lockedUntil = 0;
    if (viaActivation) this.state.activated = true;
    this.persist();
  }
  _lockoutResult() {
    const secs = Math.ceil((this.state.lockedUntil - this.now()) / 1000);
    return {
      ok: false, lockedUntil: this.state.lockedUntil, attemptsRemaining: 0,
      message: `تم إيقاف المحاولات مؤقتاً بسبب تكرار الخطأ. حاول بعد ${secs} ثانية.`,
    };
  }
  unlock(code) {
    if (String(code || '').length > 256) return { ok: false, message: 'الكود طويل جداً.', attemptsRemaining: this.attemptsRemaining() };
    if (this.isLockedOut()) return this._lockoutResult();
    if (code == null || String(code).trim() === '') {
      return { ok: false, message: 'أدخل الكود.', attemptsRemaining: this.attemptsRemaining() };
    }
    if (this._matchesActivation(code)) {
      this._registerSuccess(true);
      return { ok: true, via: 'activation', message: 'تم فتح التطبيق.' };
    }
    if (this.state.personal && verifyPersonalCode(String(code), this.state.personal)) {
      this._registerSuccess(false);
      return { ok: true, via: 'personal', message: 'تم فتح التطبيق.' };
    }
    const lockedUntil = this._registerFailure();
    return {
      ok: false, lockedUntil, attemptsRemaining: this.attemptsRemaining(),
      message: lockedUntil ? this._lockoutResult().message : 'الكود غير صحيح.',
    };
  }
  /** Fixed activation code doubles as recovery/master entry. */
  unlockWithRecovery({ recoveryKey, newCode, confirmCode } = {}) {
    if (this.isLockedOut()) return this._lockoutResult();
    if (!this._matchesActivation(recoveryKey)) {
      const lockedUntil = this._registerFailure();
      return {
        ok: false, lockedUntil, attemptsRemaining: this.attemptsRemaining(),
        message: lockedUntil ? this._lockoutResult().message : 'كود التفعيل غير صحيح.',
      };
    }
    if (newCode != null && String(newCode) !== '') {
      const err = validatePersonalCode(newCode, confirmCode);
      if (err) return { ok: false, message: err };
      this.state.personal = hashPersonalCode(newCode);
    }
    this._registerSuccess(true);
    return { ok: true, via: 'activation', message: 'تم فتح التطبيق.' };
  }
  /** Set/change the optional personal code. Only after activation/unlock. */
  setupLock({ code, confirmCode } = {}) {
    if (!this.isUnlocked()) return { ok: false, message: 'افتح التطبيق بكود التفعيل أولاً.' };
    const err = validatePersonalCode(code, confirmCode);
    if (err) return { ok: false, message: err };
    this.state.personal = hashPersonalCode(code);
    this.persist();
    this.touch();
    return { ok: true, personalCodeConfigured: true, message: 'تم حفظ الكود الشخصي. كود التفعيل الأصلي يظل صالحاً للفتح والاسترداد.' };
  }
  changeLockCode({ currentCode, newCode, confirmCode } = {}) {
    if (!this.isUnlocked()) return { ok: false, message: 'التطبيق مقفل.' };
    const currentOk = this._matchesActivation(currentCode) ||
      (this.state.personal && verifyPersonalCode(String(currentCode == null ? '' : currentCode), this.state.personal));
    if (!currentOk) {
      const lockedUntil = this._registerFailure();
      return { ok: false, lockedUntil, attemptsRemaining: this.attemptsRemaining(), message: 'الكود الحالي غير صحيح.' };
    }
    const err = validatePersonalCode(newCode, confirmCode);
    if (err) return { ok: false, message: err };
    this.state.personal = hashPersonalCode(newCode);
    this.state.failedAttempts = 0;
    this.persist();
    this.touch();
    return { ok: true, personalCodeConfigured: true, message: 'تم تغيير الكود الشخصي.' };
  }
  lockNow() { this.unlocked = false; return { ok: true }; }
  setAutoLock(minutes) {
    if (!this.isUnlocked()) return { ok: false, message: 'التطبيق مقفل.' };
    const m = Number(minutes);
    if (!Number.isFinite(m) || m < 0 || m > 1440) return { ok: false, message: 'قيمة غير صحيحة.' };
    this.state.autoLockMinutes = Math.round(m);
    this.persist();
    this.touch();
    return { ok: true, autoLockMinutes: this.state.autoLockMinutes };
  }
}

module.exports = {
  LockManager, ACTIVATION_HASH, normalizeActivation, sha256Hex,
  hashPersonalCode, verifyPersonalCode,
};
