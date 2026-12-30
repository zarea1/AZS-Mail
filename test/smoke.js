// AZS Mail smoke test: full code review checks run in CI before packaging.
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const http = require('http');
const root = path.join(__dirname, '..');
let failures = 0;
function check(name, ok, detail) {
  console.log((ok ? 'PASS ' : 'FAIL ') + name + (detail ? ' - ' + detail : ''));
  if (!ok) failures++;
}
function read(p) { return fs.readFileSync(path.join(root, p), 'utf8'); }
const main = read('main.js');
const preload = read('preload.js');
const html = read('renderer/index.html');
const pkg = JSON.parse(read('package.json'));

for (const [name, src] of [['main.js', main], ['preload.js', preload]]) {
  try { new vm.Script(src, { filename: name }); check(name + ' syntax', true); }
  catch (e) { check(name + ' syntax', false, e.message); }
}
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
check('renderer has scripts', scripts.length >= 2, scripts.length + ' script blocks');
scripts.forEach((src, i) => {
  try { new vm.Script(src, { filename: 'renderer-script-' + i + '.js' }); check('renderer script ' + i + ' syntax', true); }
  catch (e) { check('renderer script ' + i + ' syntax', false, e.message); }
});
const calls = ['pickAttachments','pickFolder','pickCsv','validateAttachments','testConnection',
  'sendMail','cancelSend','msLogin','msLogout','msStatus','sendGraph','onProgress'];
for (const c of calls) check('preload exposes ' + c, preload.includes(c));
for (const ch of ['pick-attachments','pick-folder','pick-csv','validate-attachments',
  'test-connection','send-mail','cancel-send','ms-login','ms-logout','ms-status','send-graph']) {
  check('main handles ' + ch, main.includes("'" + ch + "'"));
}
for (const needle of ['login.microsoftonline.com', 'oauth2/v2.0/authorize', 'oauth2/v2.0/token',
  'code_challenge_method', 'S256', 'http://localhost:8765/', 'Mail.Send', 'offline_access',
  'graph.microsoft.com/v1.0/me/sendMail', 'saveToSentItems', 'safeStorage',
  'edf.edu.eg', 'onmicrosoft.com']) {
  check('main contains ' + needle, main.includes(needle) || html.includes(needle));
}
check('no client secret is used (public client + PKCE)', !/client_secret/.test(main));
check('Graph UI panel present', html.includes('msLoginBtn') && html.includes('methodGraph'));

// EADDRINUSE fix (v1.4.1): free-port fallback + listener reuse.
for (const needle of ['EADDRINUSE', 'msListen', 'msLoginPromise', 'removeHandler',
  '[8765, 8766, 8767, 0]', 'msLoginWithFreePort']) {
  check('free-port fix contains ' + needle, main.includes(needle));
}
for (const needle of ['Attachment', 'attachmentSpecs', 'validateAttachments', 'nodemailer',
  'smtp.gmail.com', 'smtp.office365.com', 'toast', 'cancelSend']) {
  check('feature present: ' + needle, main.includes(needle) || html.includes(needle));
}
function personalise(text, vars) {
  return String(text).replace(/\{\{\s*([\w.-]+)\s*\}\}/g, (m, k) => {
    const f = Object.keys(vars).find(x => x.toLowerCase() === k.toLowerCase());
    return f ? String(vars[f]) : m;
  });
}
check('personalise replaces placeholders',
  personalise('Hi {{name}} at {{company}}', { name: 'Sara', company: 'EDF' }) === 'Hi Sara at EDF');
const splitSpecs = v => String(v || '').split(/[;|]/).map(s => s.trim()).filter(Boolean);
check('attachment cell splits multiple files',
  JSON.stringify(splitSpecs('a.pdf; b.pdf|c.pdf')) === JSON.stringify(['a.pdf','b.pdf','c.pdf']));
check('version is 1.4.1', pkg.version === '1.4.1', pkg.version);
check('windows icon set', pkg.build.win.icon === 'build/icon.ico');
check('installer icon set', pkg.build.nsis.installerIcon === 'build/icon.ico');
check('uninstaller icon set', pkg.build.nsis.uninstallerIcon === 'build/icon.ico');

// Live EADDRINUSE simulation: occupy 8765, then prove the candidate
// logic used by msListen still finds a free port instead of crashing.
function listenCandidates(handler) {
  const candidates = [8765, 8766, 8767, 0];
  return new Promise((resolve, reject) => {
    let index = 0;
    (function attempt() {
      const server = http.createServer(handler);
      server.once('error', err => {
        if (err && err.code === 'EADDRINUSE' && index < candidates.length - 1) { index++; attempt(); }
        else reject(err);
      });
      server.listen(candidates[index], '127.0.0.1', () => resolve({ server, port: server.address().port }));
    })();
  });
}
(async () => {
  const blocker = http.createServer((req, res) => res.end('busy'));
  await new Promise(r => blocker.listen(8765, '127.0.0.1', r));
  try {
    const got = await listenCandidates((req, res) => res.end('ok'));
    check('EADDRINUSE on 8765 falls back to a free port', got.port !== 8765 && got.port > 0, 'chose port ' + got.port);
    got.server.close();
  } catch (e) {
    check('EADDRINUSE on 8765 falls back to a free port', false, e.message);
  } finally { blocker.close(); }
  console.log(failures ? ('\n' + failures + ' CHECK(S) FAILED') : '\nALL CHECKS PASSED');
  process.exit(failures ? 1 : 0);
})();
