'use strict';
const fs = require('fs');
const path = require('path');
const { isValidEmail, cleanStr, fileInfo, isSensitiveAttachmentPath } = require('./util');
const { readZipEntries, createZipBuffer } = require('./zip');

/* ---------------- delimited text ---------------- */
function detectDelimiter(text) {
  const firstLines = text.split(/\r?\n/).slice(0, 5).join('\n');
  const counts = { '\t': 0, ',': 0, ';': 0, '|': 0 };
  let inQ = false;
  for (const ch of firstLines) {
    if (ch === '"') inQ = !inQ;
    else if (!inQ && Object.prototype.hasOwnProperty.call(counts, ch)) counts[ch]++;
  }
  let best = ','; let bestN = 0;
  for (const [d, n] of Object.entries(counts)) if (n > bestN) { best = d; bestN = n; }
  return best;
}
function parseDelimited(text, delimiter) {
  const rows = [];
  let row = []; let cell = ''; let inQ = false;
  const s = String(text).replace(/^\uFEFF/, '');
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (inQ) {
      if (ch === '"') {
        if (s[i + 1] === '"') { cell += '"'; i++; } else inQ = false;
      } else cell += ch;
    } else if (ch === '"') inQ = true;
    else if (ch === delimiter) { row.push(cell); cell = ''; }
    else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && s[i + 1] === '\n') i++;
      row.push(cell); cell = '';
      if (row.some((c) => c.trim() !== '')) rows.push(row);
      row = [];
    } else cell += ch;
  }
  row.push(cell);
  if (row.some((c) => c.trim() !== '')) rows.push(row);
  return rows;
}

/* ---------------- column mapping ---------------- */
const HEADER_ALIASES = {
  email: ['email', 'e-mail', 'mail', 'email address', 'البريد', 'البريد الإلكتروني', 'الايميل', 'الإيميل'],
  name: ['name', 'full name', 'fullname', 'الاسم', 'اسم', 'الاسم بالكامل'],
  company: ['company', 'organization', 'organisation', 'الشركة', 'الجهة', 'المؤسسة'],
  city: ['city', 'المدينة', 'المحافظة'],
  phone: ['phone', 'mobile', 'الهاتف', 'الموبايل', 'رقم الهاتف'],
  attachment: ['attachment', 'attachments', 'file', 'filename', 'المرفق', 'المرفقات', 'الملف', 'اسم الملف'],
};
function normalizeHeader(h) { return cleanStr(h).toLowerCase().replace(/[_-]+/g, ' '); }
function detectMapping(headers, rows = []) {
  const mapping = {};
  headers.forEach((h) => {
    const nh = normalizeHeader(h);
    for (const [field, aliases] of Object.entries(HEADER_ALIASES)) {
      if (!mapping[field] && aliases.some((a) => normalizeHeader(a) === nh)) mapping[field] = h;
    }
  });
  if (!mapping.email && rows.length) {
    // Fall back to the column whose values mostly look like emails.
    let best = null; let bestScore = 0;
    for (const h of headers) {
      const vals = rows.map((r) => cleanStr(r[h])).filter(Boolean);
      if (!vals.length) continue;
      const score = vals.filter(isValidEmail).length / vals.length;
      if (score > bestScore) { bestScore = score; best = h; }
    }
    if (best && bestScore >= 0.5) mapping.email = best;
  }
  return mapping;
}
function looksLikeHeader(cells) {
  return cells.some((c) => {
    const nc = normalizeHeader(c);
    return Object.values(HEADER_ALIASES).flat().some((a) => normalizeHeader(a) === nc);
  }) || (cells.length > 1 && cells.every((c) => !isValidEmail(cleanStr(c))) &&
    cells.some((c) => /[A-Za-z\u0600-\u06FF]/.test(c)));
}
function tableToResult(matrix, name, dir) {
  if (!Array.isArray(matrix) || matrix.length > 50001) throw new Error('عدد الصفوف أكبر من الحد المسموح (50,000).');
  for (const row of matrix) {
    if (!Array.isArray(row) || row.length > 100) throw new Error('عدد الأعمدة أكبر من الحد المسموح (100).');
    for (const cell of row) if (String(cell || '').length > 10000) throw new Error('إحدى الخلايا طويلة جداً.');
  }
  const warnings = [];
  const cleaned = matrix.filter((r) => r.some((c) => cleanStr(c) !== ''));
  if (!cleaned.length) return { name, dir, headers: [], rows: [], detectedMapping: {}, warnings: ['الملف فارغ.'] };
  let headers; let dataRows;
  if (looksLikeHeader(cleaned[0])) {
    const seen = {};
    headers = cleaned[0].map((h, i) => {
      let base = cleanStr(h) || `column${i + 1}`;
      if (seen[base]) base = `${base} (${++seen[base]})`; else seen[base] = 1;
      return base;
    });
    dataRows = cleaned.slice(1);
  } else if (cleaned[0].length === 1) {
    headers = ['email'];
    dataRows = cleaned;
  } else {
    headers = cleaned[0].map((_, i) => `column${i + 1}`);
    dataRows = cleaned;
    warnings.push('لم يتم العثور على صف عناوين؛ تم إنشاء أسماء أعمدة تلقائياً.');
  }
  const rows = dataRows.map((cells) => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = cleanStr(cells[i]); });
    return obj;
  });
  return { name, dir, headers, rows, detectedMapping: detectMapping(headers, rows), warnings };
}

/* ---------------- XLSX (safe local parser over ZIP/XML) ---------------- */
function assertSafeXml(xml) {
  if (/<!DOCTYPE|<!ENTITY/i.test(String(xml || ''))) throw new Error('ملف XLSX يحتوي تعريفات XML غير مسموحة (XXE).');
}
function xmlDecode(s) {
  return String(s)
    .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'").replace(/&#x([0-9a-fA-F]+);/g, (_, h) => { const n = parseInt(h, 16); return n <= 0x10ffff ? String.fromCodePoint(n) : ''; })
    .replace(/&#(\d+);/g, (_, d) => { const n = parseInt(d, 10); return n <= 0x10ffff ? String.fromCodePoint(n) : ''; })
    .replace(/&amp;/g, '&');
}
function colLettersToIndex(letters) {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}
function parseXlsxBuffer(buffer, name = 'data.xlsx', dir = '') {
  const zip = readZipEntries(buffer);
  const shared = [];
  const ssXml = zip.readText('xl/sharedStrings.xml'); assertSafeXml(ssXml);
  if (ssXml) {
    for (const si of ssXml.match(/<si\b[\s\S]*?<\/si>/g) || []) {
      const parts = [...si.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((m) => xmlDecode(m[1]));
      shared.push(parts.join(''));
    }
  }
  let sheetPath = 'xl/worksheets/sheet1.xml';
  const workbook = zip.readText('xl/workbook.xml'); assertSafeXml(workbook);
  const rels = zip.readText('xl/_rels/workbook.xml.rels'); assertSafeXml(rels);
  if (workbook && rels) {
    const firstSheet = workbook.match(/<sheet\b[^>]*r:id="([^"]+)"/);
    if (firstSheet) {
      const relRe = new RegExp(`<Relationship\\b[^>]*Id="${firstSheet[1]}"[^>]*Target="([^"]+)"`);
      const relRe2 = new RegExp(`<Relationship\\b[^>]*Target="([^"]+)"[^>]*Id="${firstSheet[1]}"`);
      const m = rels.match(relRe) || rels.match(relRe2);
      if (m) {
        let target = m[1].replace(/^\//, '');
        if (!target.startsWith('xl/')) target = 'xl/' + target.replace(/^\.\//, '');
        if (zip.has(target)) sheetPath = target;
      }
    }
  }
  const sheetXml = zip.readText(sheetPath); assertSafeXml(sheetXml);
  if (!sheetXml) throw new Error('ملف XLSX غير صالح: لم يتم العثور على ورقة بيانات.');
  const matrix = [];
  for (const rowMatch of sheetXml.matchAll(/<row\b[^>]*>([\s\S]*?)<\/row>/g)) {
    const cells = [];
    for (const c of rowMatch[1].matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>|<c\b([^>]*)\/>/g)) {
      const attrs = c[1] || c[3] || '';
      const inner = c[2] || '';
      const ref = (attrs.match(/\br="([A-Z]+)\d+"/) || [])[1];
      const idx = ref ? colLettersToIndex(ref) : cells.length;
      const type = (attrs.match(/\bt="([^"]+)"/) || [])[1] || 'n';
      let value = '';
      if (type === 'inlineStr') {
        value = [...inner.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((m) => xmlDecode(m[1])).join('');
      } else {
        const v = (inner.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
        if (v != null) {
          if (type === 's') value = shared[parseInt(v, 10)] || '';
          else if (type === 'b') value = v === '1' ? 'true' : 'false';
          else value = xmlDecode(v);
        }
      }
      while (cells.length < idx) cells.push('');
      cells[idx] = value;
    }
    matrix.push(cells);
  }
  return tableToResult(matrix, name, dir);
}
function xmlEscape(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function createXlsxBuffer(headers, rows) {
  const colName = (i) => {
    let s = ''; let n = i + 1;
    while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
    return s;
  };
  const sheetRows = [headers, ...rows].map((cells, ri) =>
    `<row r="${ri + 1}">` + cells.map((v, ci) =>
      `<c r="${colName(ci)}${ri + 1}" t="inlineStr"><is><t xml:space="preserve">${xmlEscape(v)}</t></is></c>`).join('') + '</row>').join('');
  return createZipBuffer([
    { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>' },
    { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
    { name: 'xl/workbook.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Recipients" sheetId="1" r:id="rId1"/></sheets></workbook>' },
    { name: 'xl/_rels/workbook.xml.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>' },
    { name: 'xl/worksheets/sheet1.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${sheetRows}</sheetData></worksheet>` },
  ]);
}

/* ---------------- import entry points ---------------- */
function parseDataBuffer(buffer, name = 'data.csv', dir = '') {
  if (!Buffer.isBuffer(buffer) || buffer.length > 25 * 1024 * 1024) throw new Error('ملف البيانات أكبر من الحد المسموح (25 MB).');
  const ext = path.extname(name).toLowerCase();
  if (ext === '.xlsx') return parseXlsxBuffer(buffer, name, dir);
  const text = buffer.toString('utf8');
  return parseDataText(text, name, dir);
}
function parseDataText(text, name = 'data.csv', dir = '') {
  if (String(text || '').length > 25 * 1024 * 1024) throw new Error('البيانات الملصقة أكبر من الحد المسموح.');
  const ext = path.extname(name).toLowerCase();
  const clean = String(text || '').replace(/^\uFEFF/, '');
  if (ext === '.txt' && !/[\t,;|]/.test(clean.split(/\r?\n/)[0] || '')) {
    return parsePastedData(clean, name, dir);
  }
  const delimiter = ext === '.tsv' ? '\t' : detectDelimiter(clean);
  return tableToResult(parseDelimited(clean, delimiter), name, dir);
}
function parsePastedData(text, name = 'pasted', dir = '') {
  const clean = String(text || '').replace(/^\uFEFF/, '').trim();
  if (!clean) return { name, dir, headers: [], rows: [], detectedMapping: {}, warnings: ['لا توجد بيانات.'] };
  const lines = clean.split(/\r?\n/).filter((l) => l.trim());
  const first = lines[0];
  const hasTableShape = lines.length > 1 && /[\t;|]/.test(first) ||
    (lines.length > 1 && (first.match(/,/g) || []).length >= 1 && looksLikeHeader(parseDelimited(first, detectDelimiter(clean))[0] || []));
  if (hasTableShape) return tableToResult(parseDelimited(clean, detectDelimiter(clean)), name, dir);
  // Emails list: "Name <a@b.com>", "a@b.com", "Name, a@b.com", separated by , ; or lines.
  const rows = [];
  for (const rawLine of lines) {
    const segments = rawLine.includes('@') && !rawLine.includes('<')
      ? rawLine.split(/[;]/) : [rawLine];
    for (const seg of segments) {
      const s = seg.trim();
      if (!s) continue;
      const angle = s.match(/^(.*?)\s*<\s*([^<>\s]+@[^<>\s]+)\s*>$/);
      if (angle) { rows.push({ name: angle[1].replace(/^"|"$/g, '').trim(), email: angle[2].trim() }); continue; }
      const emailMatch = s.match(/[^\s,;<>]+@[^\s,;<>]+/);
      if (emailMatch) {
        const namePart = s.replace(emailMatch[0], '').replace(/[,;]+/g, ' ').trim();
        rows.push({ name: namePart, email: emailMatch[0].trim() });
      } else {
        rows.push({ name: '', email: s }); // kept so preview can report it invalid
      }
    }
  }
  const headers = ['name', 'email'];
  return { name, dir, headers, rows, detectedMapping: { name: 'name', email: 'email' }, warnings: [] };
}
function parseDataFile(filePath) {
  const st = fs.statSync(filePath);
  if (!st.isFile() || st.size > 25 * 1024 * 1024) throw new Error('ملف البيانات أكبر من الحد المسموح (25 MB).');
  const buffer = fs.readFileSync(filePath);
  return parseDataBuffer(buffer, path.basename(filePath), path.dirname(path.resolve(filePath)));
}

/* ---------------- recipient normalisation / preview ---------------- */
function normalizeRecipients(rows, mapping = {}) {
  const recipients = [];
  const invalid = [];
  const duplicates = [];
  const seen = new Set();
  const emailKey = mapping.email || 'email';
  (rows || []).forEach((row, index) => {
    if (!row || typeof row !== 'object') return;
    // Manual entries may be plain strings.
    const fields = {};
    for (const [k, v] of Object.entries(row)) fields[k] = cleanStr(v);
    const email = cleanStr(fields[emailKey] || fields.email || '').toLowerCase();
    if (!email && Object.values(fields).every((v) => !v)) return;
    if (!isValidEmail(email)) { invalid.push({ index, email: email || fields[emailKey] || '', row: fields }); return; }
    if (seen.has(email)) { duplicates.push({ index, email }); return; }
    seen.add(email);
    const pick = (field) => (mapping[field] ? cleanStr(fields[mapping[field]]) : cleanStr(fields[field]));
    recipients.push({
      email,
      name: pick('name'),
      company: pick('company'),
      city: pick('city'),
      phone: pick('phone'),
      attachment: pick('attachment'),
      fields,
      index,
    });
  });
  return { recipients, invalid, duplicates };
}
function normalizeManualData(entries) {
  const rows = (entries || []).map((e) => {
    if (typeof e === 'string') {
      const parsed = parsePastedData(e);
      return parsed.rows[0] || { email: e };
    }
    return e;
  });
  return { headers: ['name', 'email', 'company', 'city', 'attachment'], rows, detectedMapping: { email: 'email', name: 'name', company: 'company', city: 'city', attachment: 'attachment' } };
}
function previewRecipients(rows, mapping, attachOpts = null) {
  const { recipients, invalid, duplicates } = normalizeRecipients(rows, mapping);
  let missingAttachments = [];
  let matched = recipients;
  if (attachOpts) {
    matched = recipients.map((r) => {
      const m = matchRecipientAttachments(r, attachOpts);
      if (m.missing.length) missingAttachments.push({ email: r.email, missing: m.missing });
      return { ...r, attachments: m.attachments, missingAttachments: m.missing };
    });
  }
  return {
    recipients: matched, invalid, duplicates, missingAttachments,
    total: (rows || []).length, validCount: recipients.length,
    invalidCount: invalid.length, duplicateCount: duplicates.length,
  };
}

/* ---------------- personalisation ---------------- */
function renderTemplate(template, recipient) {
  const fields = { ...(recipient.fields || {}) };
  const lookup = {};
  for (const [k, v] of Object.entries(fields)) lookup[normalizeHeader(k)] = v;
  lookup.email = recipient.email || lookup.email || '';
  lookup.name = recipient.name || lookup.name || '';
  lookup.company = recipient.company || lookup.company || '';
  lookup.city = recipient.city || lookup.city || '';
  return String(template == null ? '' : template).replace(/\{\{\s*([^{}]+?)\s*\}\}/g, (_, key) => {
    const v = lookup[normalizeHeader(key)];
    return v == null ? '' : String(v);
  });
}

/* ---------------- attachment matching ---------------- */
function splitAttachmentCell(cell) {
  return cleanStr(cell).split(/[;|]/).map((s) => s.trim()).filter(Boolean);
}
function resolveAttachmentRef(ref, { csvDir = '', folderDir = '', folderFiles = [] } = {}) {
  const candidates = [];
  if (path.isAbsolute(ref)) candidates.push(ref);
  else {
    if (csvDir) candidates.push(path.join(csvDir, ref));
    if (folderDir) candidates.push(path.join(folderDir, ref));
    candidates.push(path.resolve(ref));
  }
  for (const c of candidates) {
    const info = fileInfo(c);
    if (info.exists) return { ...info, source: 'column' };
  }
  const base = path.basename(ref).toLowerCase();
  const inFolder = (folderFiles || []).find((f) => path.basename(f.path || f.name || '').toLowerCase() === base);
  if (inFolder) return { ...fileInfo(inFolder.path), source: 'folder' };
  return { path: candidates[0] || ref, name: path.basename(ref), size: 0, exists: false, source: 'column' };
}
function baseNoExt(name) { return path.basename(name, path.extname(name)).toLowerCase(); }
function matchRecipientAttachments(recipient, opts = {}) {
  const {
    csvDir = '', folderDir = '', folderFiles = [], shared = [], strategy = 'auto',
  } = opts;
  const attachments = [];
  const missing = [];
  const seenPaths = new Set();
  const add = (info) => {
    const key = (info.path || '').toLowerCase();
    if (seenPaths.has(key)) return;
    seenPaths.add(key);
    if (info.exists && isSensitiveAttachmentPath(info.path)) missing.push({ ...info, exists: false, blocked: true, error: 'ملف حساس محظور كمرفق' });
    else if (info.exists) attachments.push(info); else missing.push(info);
  };
  for (const s of shared || []) {
    add(typeof s === 'string' ? { ...fileInfo(s), source: 'shared' } : { ...fileInfo(s.path), source: 'shared' });
  }
  if (strategy !== 'none' && recipient.attachment) {
    for (const ref of splitAttachmentCell(recipient.attachment)) {
      add(resolveAttachmentRef(ref, { csvDir, folderDir, folderFiles }));
    }
  }
  const wantFolderMatch = ['auto', 'filename', 'email', 'local-part'].includes(strategy);
  if (wantFolderMatch && folderFiles && folderFiles.length) {
    const email = (recipient.email || '').toLowerCase();
    const local = email.split('@')[0];
    const localNorm = local.replace(/[^a-z0-9]/g, '');
    for (const f of folderFiles) {
      const info = typeof f === 'string' ? fileInfo(f) : f;
      const base = baseNoExt(info.name || info.path || '');
      const baseNorm = base.replace(/[^a-z0-9]/g, '');
      const hit =
        (strategy !== 'local-part' && (base === email || base === local)) ||
        (strategy !== 'email' && (base === local || (localNorm && baseNorm === localNorm)));
      if (hit) add({ ...fileInfo(info.path), source: 'folder-match' });
    }
  }
  return { attachments, missing };
}
function matchAttachments({ recipients = [], rows = null, mapping = {}, ...opts } = {}) {
  const list = rows ? normalizeRecipients(rows, mapping).recipients : recipients;
  return list.map((r) => {
    const m = matchRecipientAttachments(r, opts);
    return { email: r.email, attachments: m.attachments, missing: m.missing };
  });
}
function validateAttachments(payload = {}) {
  const shared = payload.shared || payload.attachments || [];
  const problems = [];
  let totalBytes = 0;
  for (const s of shared) {
    const info = fileInfo(typeof s === 'string' ? s : s.path);
    if (!info.exists) problems.push({ path: info.path, name: info.name, error: 'الملف غير موجود' });
    else totalBytes += info.size;
  }
  let perRecipient = [];
  if (payload.recipients || payload.rows) {
    perRecipient = matchAttachments(payload);
    for (const m of perRecipient) {
      for (const miss of m.missing) {
        problems.push({ email: m.email, path: miss.path, name: miss.name, error: 'مرفق غير موجود' });
      }
    }
  }
  return { ok: problems.length === 0, problems, totalBytes, perRecipient };
}

/* ---------------- templates ---------------- */
const TEMPLATE_HEADERS = ['name', 'email', 'company', 'city', 'attachment'];
const TEMPLATE_EXAMPLE = ['Ahmed Zarea', 'example@example.com', 'Example Company', 'Cairo', 'file.pdf'];
function generateTemplate(format = 'csv') {
  const fmt = String(format).toLowerCase().replace('.', '');
  if (fmt === 'xlsx') {
    return { name: 'azs-mail-recipients-template.xlsx', format: fmt, buffer: createXlsxBuffer(TEMPLATE_HEADERS, [TEMPLATE_EXAMPLE]) };
  }
  const delim = fmt === 'tsv' ? '\t' : ',';
  const ext = fmt === 'txt' ? 'txt' : fmt === 'tsv' ? 'tsv' : 'csv';
  const text = '\uFEFF' + [TEMPLATE_HEADERS.join(delim), TEMPLATE_EXAMPLE.join(delim)].join('\r\n') + '\r\n';
  return { name: `azs-mail-recipients-template.${ext}`, format: ext, buffer: Buffer.from(text, 'utf8') };
}

module.exports = {
  parseDelimited, detectDelimiter, detectMapping, tableToResult,
  parseXlsxBuffer, createXlsxBuffer, parseDataBuffer, parseDataText,
  parsePastedData, parseDataFile, normalizeRecipients, normalizeManualData,
  previewRecipients, renderTemplate, splitAttachmentCell,
  resolveAttachmentRef, matchRecipientAttachments, matchAttachments,
  validateAttachments, generateTemplate, TEMPLATE_HEADERS,
};
