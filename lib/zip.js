'use strict';
/**
 * Minimal, safe ZIP reader/extractor + writer (store/deflate only).
 * Chosen over a dependency so extraction policy (zip-slip, absolute paths,
 * symlinks, count/size/ratio limits) is fully under our control and testable
 * offline. ZIP64 archives are rejected with a clear error.
 */
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const { ensureDir } = require('./util');

const CRC_TABLE = (() => {
  const t = new Int32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c;
  }
  return t;
})();
function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function readCentralDirectory(buffer) {
  if (!Buffer.isBuffer(buffer) || buffer.length < 22) throw new Error('ملف ZIP غير صالح.');
  let eocd = -1;
  const minPos = Math.max(0, buffer.length - 22 - 65536);
  for (let i = buffer.length - 22; i >= minPos; i--) {
    if (buffer.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('ملف ZIP غير صالح (لا توجد نهاية أرشيف).');
  const count = buffer.readUInt16LE(eocd + 10);
  const cdSize = buffer.readUInt32LE(eocd + 12);
  const cdOffset = buffer.readUInt32LE(eocd + 16);
  if (count === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    throw new Error('أرشيف ZIP64 غير مدعوم. أعد ضغط الملفات بحجم أصغر.');
  }
  const entries = [];
  let p = cdOffset;
  for (let i = 0; i < count; i++) {
    if (p + 46 > buffer.length || buffer.readUInt32LE(p) !== 0x02014b50) {
      throw new Error('ملف ZIP تالف.');
    }
    const method = buffer.readUInt16LE(p + 10);
    const compressedSize = buffer.readUInt32LE(p + 20);
    const size = buffer.readUInt32LE(p + 24);
    const nameLen = buffer.readUInt16LE(p + 28);
    const extraLen = buffer.readUInt16LE(p + 30);
    const commentLen = buffer.readUInt16LE(p + 32);
    const externalAttrs = buffer.readUInt32LE(p + 38);
    const localOffset = buffer.readUInt32LE(p + 42);
    const name = buffer.toString('utf8', p + 46, p + 46 + nameLen);
    entries.push({ name, method, compressedSize, size, externalAttrs, localOffset });
    p += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

function extractEntryData(buffer, entry, maxOutput) {
  const p = entry.localOffset;
  if (p + 30 > buffer.length || buffer.readUInt32LE(p) !== 0x04034b50) throw new Error('ملف ZIP تالف.');
  const nameLen = buffer.readUInt16LE(p + 26);
  const extraLen = buffer.readUInt16LE(p + 28);
  const start = p + 30 + nameLen + extraLen;
  const comp = buffer.subarray(start, start + entry.compressedSize);
  if (entry.method === 0) return Buffer.from(comp);
  if (entry.method === 8) {
    return zlib.inflateRawSync(comp, { maxOutputLength: maxOutput });
  }
  throw new Error(`طريقة ضغط غير مدعومة (${entry.method}).`);
}

function entryProblem(entry, limits, running) {
  const raw = entry.name;
  const normalized = raw.replace(/\\/g, '/');
  if (!normalized || normalized.endsWith('/')) return 'directory';
  if (normalized.startsWith('/') || /^[a-zA-Z]:/.test(normalized) || normalized.startsWith('//')) {
    return 'مسار مطلق مرفوض';
  }
  if (normalized.includes(':')) return 'اسم ملف غير آمن لنظام Windows مرفوض';
  const parts = normalized.split('/');
  if (parts.some((seg) => seg === '..' || /[. ]$/.test(seg) || /^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\..*)?$/i.test(seg))) return 'اسم ملف غير آمن مرفوض';
  if (parts.some((seg) => seg === '..')) return 'مسار يخرج خارج مجلد الاستخراج (zip-slip) مرفوض';
  const unixMode = (entry.externalAttrs >>> 16) & 0xffff;
  if ((unixMode & 0o170000) === 0o120000) return 'رابط رمزي (symlink) مرفوض';
  if (entry.size > limits.maxFileBytes) return 'الملف أكبر من الحد المسموح';
  if (running.total + entry.size > limits.maxTotalBytes) return 'إجمالي الحجم أكبر من الحد المسموح';
  if (entry.compressedSize > 0 && entry.size / entry.compressedSize > limits.maxRatio) {
    return 'نسبة ضغط مريبة (zip bomb) مرفوضة';
  }
  return null;
}

const DEFAULT_LIMITS = {
  maxFiles: 500, maxTotalBytes: 100 * 1024 * 1024,
  maxFileBytes: 25 * 1024 * 1024, maxRatio: 100,
};

function extractZipBuffer(buffer, destDir, limits = {}) {
  const lim = { ...DEFAULT_LIMITS };
  for (const k of Object.keys(DEFAULT_LIMITS)) {
    const v = Number(limits[k]);
    if (Number.isFinite(v) && v > 0) lim[k] = Math.min(v, DEFAULT_LIMITS[k]); // renderer cannot raise safety caps
  }
  ensureDir(destDir);
  const destRoot = path.resolve(destDir);
  const entries = readCentralDirectory(buffer);
  const files = [];
  const rejected = [];
  const running = { total: 0 };
  let fileCount = 0;
  const seenTargets = new Set();
  for (const entry of entries) {
    const problem = entryProblem(entry, lim, running);
    if (problem === 'directory') continue;
    if (problem) { rejected.push({ name: entry.name, reason: problem }); continue; }
    if (fileCount >= lim.maxFiles) {
      rejected.push({ name: entry.name, reason: 'عدد الملفات أكبر من الحد المسموح' });
      continue;
    }
    const rel = entry.name.replace(/\\/g, '/').split('/').filter((s) => s && s !== '.').join(path.sep);
    const target = path.resolve(destRoot, rel);
    if (target !== destRoot && !target.startsWith(destRoot + path.sep)) {
      rejected.push({ name: entry.name, reason: 'مسار يخرج خارج مجلد الاستخراج مرفوض' });
      continue;
    }
    if (seenTargets.has(target.toLowerCase())) { rejected.push({ name: entry.name, reason: 'اسم مكرر داخل ZIP مرفوض' }); continue; }
    seenTargets.add(target.toLowerCase());
    let data;
    try {
      data = extractEntryData(buffer, entry, lim.maxFileBytes + 1);
    } catch (e) {
      rejected.push({ name: entry.name, reason: e.message });
      continue;
    }
    if (data.length > lim.maxFileBytes || running.total + data.length > lim.maxTotalBytes) {
      rejected.push({ name: entry.name, reason: 'الحجم بعد فك الضغط أكبر من الحد المسموح' });
      continue;
    }
    ensureDir(path.dirname(target));
    fs.writeFileSync(target, data);
    running.total += data.length;
    fileCount++;
    files.push({ path: target, name: path.basename(target), size: data.length, relativePath: rel.split(path.sep).join('/') });
  }
  return { dir: destRoot, files, rejected };
}

function readZipEntries(buffer) {
  if (!Buffer.isBuffer(buffer) || buffer.length > 50 * 1024 * 1024) throw new Error('ملف XLSX/ZIP أكبر من الحد المسموح (50 MB).');
  const entries = readCentralDirectory(buffer);
  if (entries.length > 2000) throw new Error('عدد ملفات الأرشيف أكبر من الحد المسموح.');
  for (const e of entries) {
    if (e.size > 64 * 1024 * 1024) throw new Error('أحد أجزاء XLSX أكبر من الحد المسموح.');
    if (e.compressedSize > 0 && e.size / e.compressedSize > 200) throw new Error('نسبة ضغط مريبة داخل XLSX.');
  }
  const map = new Map();
  for (const e of entries) {
    if (e.name.endsWith('/')) continue;
    map.set(e.name.replace(/\\/g, '/'), e);
  }
  return {
    names: [...map.keys()],
    has: (n) => map.has(n),
    read: (n, max = 64 * 1024 * 1024) => { max = Math.min(max, 64 * 1024 * 1024);
      const e = map.get(n);
      return e ? extractEntryData(buffer, e, max) : null;
    },
    readText: (n) => {
      const b = map.has(n) ? extractEntryData(buffer, map.get(n), 64 * 1024 * 1024) : null;
      return b ? b.toString('utf8') : null;
    },
  };
}

/** Store-only ZIP writer (templates + test fixtures). */
function createZipBuffer(files) {
  const chunks = [];
  const central = [];
  let offset = 0;
  for (const f of files) {
    const nameBuf = Buffer.from(f.name.replace(/\\/g, '/'), 'utf8');
    const data = Buffer.isBuffer(f.data) ? f.data : Buffer.from(String(f.data), 'utf8');
    const crc = crc32(data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6); // UTF-8 names
    local.writeUInt16LE(0, 8);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    chunks.push(local, nameBuf, data);
    const cd = Buffer.alloc(46);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(20, 4);
    cd.writeUInt16LE(20, 6);
    cd.writeUInt16LE(0x0800, 8);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(data.length, 20);
    cd.writeUInt32LE(data.length, 24);
    cd.writeUInt16LE(nameBuf.length, 28);
    cd.writeUInt32LE((f.externalAttrs || 0) >>> 0, 38);
    cd.writeUInt32LE(offset, 42);
    central.push(cd, nameBuf);
    offset += 30 + nameBuf.length + data.length;
  }
  const cdSize = central.reduce((s, b) => s + b.length, 0);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(files.length, 8);
  eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(cdSize, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...chunks, ...central, eocd]);
}

module.exports = { extractZipBuffer, readZipEntries, createZipBuffer, crc32, DEFAULT_LIMITS };
