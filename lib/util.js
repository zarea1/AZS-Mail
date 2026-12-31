'use strict';
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const sleep = (ms) => new Promise((r) => setTimeout(r, Math.max(0, ms)));
const nowMs = () => Date.now();
function newId(prefix = 'id') {
  return `${prefix}_${Date.now().toString(36)}_${crypto.randomBytes(6).toString('hex')}`;
}
function ensureDir(dir) { fs.mkdirSync(dir, { recursive: true }); return dir; }
function atomicWriteFile(file, data) {
  ensureDir(path.dirname(file));
  const tmp = `${file}.tmp-${process.pid}-${crypto.randomBytes(4).toString('hex')}`;
  fs.writeFileSync(tmp, data, { mode: 0o600 });
  fs.renameSync(tmp, file);
}
function readJsonSafe(file, fallback) {
  try {
    const raw = fs.readFileSync(file, 'utf8');
    if (!raw.trim()) return fallback;
    return JSON.parse(raw);
  } catch { return fallback; }
}
const EMAIL_RE = /^[^\s@<>()[\]\\.,;:"']+@(?:[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?\.)+[A-Za-z]{2,}$/;
function isValidEmail(v) { return typeof v === 'string' && EMAIL_RE.test(v.trim()); }
function cleanStr(v) { return v == null ? '' : String(v).trim(); }
function sanitizeHeader(v, max = 998) { return cleanStr(v).replace(/[\r\n]+/g, ' ').slice(0, max); }
function parseEmailList(v) {
  const list = Array.isArray(v) ? v : String(v || '').split(/[;,]/);
  const out = [];
  for (const item of list) {
    const m = String(item || '').match(/<([^<>]+)>/) ;
    const email = cleanStr(m ? m[1] : item).toLowerCase();
    if (!email) continue;
    if (!isValidEmail(email)) throw new Error(`بريد غير صالح في CC/BCC/Reply-To: ${email}`);
    if (!out.includes(email)) out.push(email);
  }
  if (out.length > 50) throw new Error('عدد عناوين CC/BCC أكبر من الحد المسموح (50).');
  return out;
}
function csvSafeCell(v) {
  let s = String(v == null ? '' : v);
  if (/^[=+\-@\t\r]/.test(s)) s = "'" + s;
  return '"' + s.replace(/"/g, '""') + '"';
}
function isSensitiveAttachmentPath(p) {
  const norm = String(p || '').replace(/\\/g, '/').toLowerCase();
  const base = norm.split('/').pop() || '';
  return /(^|\/)(\.ssh|\.aws|\.gnupg)(\/|$)/.test(norm) ||
    ['.env', 'id_rsa', 'id_ed25519', '.npmrc', '.netrc', 'credentials', 'credentials.json'].includes(base) ||
    /\.(pem|key|pfx|p12|keystore)$/.test(base) || /(^|[-_.])(secret|credential|private[-_.]?key)([-_.]|$)/.test(base);
}

const SECRET_KEY_RE = /(pass(word)?|token|secret|credential|api[_-]?key|auth|device[_-]?code|refresh|access[_-]?token)/i;
function stripSecrets(value, depth = 0) {
  if (depth > 8 || value == null) return value;
  if (Array.isArray(value)) return value.map((v) => stripSecrets(v, depth + 1));
  if (typeof value === 'object') {
    const out = {};
    for (const [k, v] of Object.entries(value)) {
      if (SECRET_KEY_RE.test(k)) continue;
      out[k] = stripSecrets(v, depth + 1);
    }
    return out;
  }
  return value;
}

const ALLOWED_EXTERNAL_SUFFIXES = [
  'microsoft.com', 'microsoftonline.com', 'office.com', 'live.com', 'entra.microsoft.com', 'learn.microsoft.com',
  'github.com', 'google.com', 'support.google.com',
];
function isAllowedExternalUrl(url) {
  try {
    const u = new URL(String(url));
    if (u.protocol !== 'https:') return false;
    if (u.username || u.password) return false;
    if (u.port && u.port !== '443') return false;
    const host = u.hostname.toLowerCase();
    return ALLOWED_EXTERNAL_SUFFIXES.some((s) => host === s || host.endsWith('.' + s));
  } catch { return false; }
}

function fileInfo(p) {
  try {
    const st = fs.statSync(p);
    return { path: p, name: path.basename(p), size: st.size, exists: st.isFile(), isFile: st.isFile() };
  } catch { return { path: p, name: path.basename(String(p || '')), size: 0, exists: false, isFile: false }; }
}
function listFolderFiles(dir, { recursive = true, maxFiles = 5000 } = {}) {
  const out = [];
  if (!dir) return out;
  const walk = (d, depth) => {
    if (depth > 6 || out.length >= maxFiles) return;
    let entries = [];
    try { entries = fs.readdirSync(d, { withFileTypes: true }); } catch { return; }
    for (const e of entries) {
      if (out.length >= maxFiles) break;
      const p = path.join(d, e.name);
      if (e.isDirectory()) { if (recursive) walk(p, depth + 1); }
      else if (e.isFile()) out.push(fileInfo(p));
    }
  };
  walk(dir, 0);
  return out;
}

module.exports = {
  sleep, nowMs, newId, ensureDir, atomicWriteFile, readJsonSafe,
  isValidEmail, cleanStr, sanitizeHeader, parseEmailList, csvSafeCell, isSensitiveAttachmentPath,
  stripSecrets, isAllowedExternalUrl, fileInfo, listFolderFiles,
};
