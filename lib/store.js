'use strict';
const fs = require('fs');
const { atomicWriteFile, readJsonSafe } = require('./util');

/**
 * JSON file store. When an encryptor (Electron safeStorage adapter) reports
 * encryption available, the whole payload is encrypted at rest; otherwise it
 * is stored as plain JSON (callers decide whether that is acceptable — e.g.
 * Microsoft refresh tokens are never persisted without encryption).
 * encryptor: { isAvailable():boolean, encrypt(string)->Buffer, decrypt(Buffer)->string }
 */
class JsonStore {
  constructor(file, { encryptor = null, defaultValue = null } = {}) {
    this.file = file;
    this.encryptor = encryptor;
    this.defaultValue = defaultValue;
  }
  encryptionAvailable() {
    try { return !!(this.encryptor && this.encryptor.isAvailable()); } catch { return false; }
  }
  read() {
    const raw = readJsonSafe(this.file, null);
    if (raw == null) return this.defaultValue;
    if (raw && raw.__azs_encrypted === true) {
      if (!this.encryptionAvailable()) return this.defaultValue;
      try {
        return JSON.parse(this.encryptor.decrypt(Buffer.from(raw.data, 'base64')));
      } catch { return this.defaultValue; }
    }
    if (raw && Object.prototype.hasOwnProperty.call(raw, '__azs_plain')) return raw.__azs_plain;
    return raw;
  }
  write(value, { requireEncryption = false } = {}) {
    if (this.encryptionAvailable()) {
      const data = this.encryptor.encrypt(JSON.stringify(value)).toString('base64');
      atomicWriteFile(this.file, JSON.stringify({ __azs_encrypted: true, data }));
      return { encrypted: true };
    }
    if (requireEncryption) return { encrypted: false, skipped: true };
    atomicWriteFile(this.file, JSON.stringify({ __azs_plain: value }));
    return { encrypted: false };
  }
  clear() { try { fs.unlinkSync(this.file); } catch { /* already gone */ } }
}

module.exports = { JsonStore };
