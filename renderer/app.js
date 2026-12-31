"use strict";
/* AZS Mail v2.1.0 renderer. All privileged work goes through window.azs (preload IPC).
   No activation code, hash, password or token is stored in this file. */
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = (v) => String(v ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
const isEmail = (v) => EMAIL_RE.test(String(v || "").trim());
const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };
const fmtDate = (v) => { const d = new Date(v); return isNaN(d) ? String(v || "") : d.toLocaleString(undefined, { dateStyle: "medium", timeStyle: "short" }); };
const fmtBytes = (n) => { if (!n && n !== 0) return ""; const u = ["B", "KB", "MB", "GB"]; let i = 0; while (n >= 1024 && i < 3) { n /= 1024; i++; } return `${n.toFixed(i ? 1 : 0)} ${u[i]}`; };
const baseName = (p) => String(p || "").split(/[\\/]/).pop();

/* ---------- Browser-preview fallback (ONLY when Electron preload is absent) ----------
   Shows the lock screen first, with empty data. Entering the demo is an explicit
   local preview action; it cannot affect the Electron app, where window.azs exists
   and the real activation code is verified by the main process. */
const IS_PREVIEW = !window.azs;
if (IS_PREVIEW) {
  let previewUnlocked = false, progressCb = null, deviceCb = null;
  const previewSettings = { profileName: "Ahmed Zarea", theme: "light", delayMs: 2000, pacePerMinute: 30, autoLockMinutes: 0, customClientId: "", tenant: "", workEmail: "", outlookComAccount: "", sharedMailbox: "" };
  const demoSend = async (payload) => {
    const list = payload.recipients || []; let sent = 0;
    for (let i = 0; i < list.length; i++) {
      await new Promise((r) => setTimeout(r, 120));
      sent++;
      if (progressCb) progressCb({ campaignId: "preview", index: i + 1, total: list.length, email: list[i].email, ok: true, sent, failed: 0, via: "preview-demo" });
    }
    return { campaignId: "preview", sent, failed: 0, total: list.length, cancelled: false, via: "preview-demo", results: list.map((r) => ({ email: r.email, ok: true })) };
  };
  window.azs = {
    __preview: true,
    lockStatus: async () => ({ configured: true, unlocked: previewUnlocked, lockedUntil: null, attemptsRemaining: 5, autoLockMinutes: 0 }),
    unlock: async () => ({ ok: false, message: "Browser preview: the real activation code is only checked inside the Electron app. Use the preview button below to view the empty demo UI.", attemptsRemaining: 5 }),
    __previewEnter: () => { previewUnlocked = true; },
    lockNow: async () => { previewUnlocked = false; return { ok: true }; },
    changeLockCode: async () => ({ ok: true, message: "Preview only — no code was changed." }),
    setupLock: async () => ({ ok: true, message: "Preview only — no code was set." }),
    setAutoLock: async ({ minutes }) => ({ ok: true, autoLockMinutes: minutes }),
    touchActivity: async () => ({ ok: true }),
    pickAttachments: async () => [], pickFolder: async () => null, pickCsv: async () => null,
    validateAttachments: async (p) => ({ ok: true, demo: true, results: (p.recipients || []).map((r) => ({ email: r.email, attachment: r.attachment, ok: !!r.attachment })) }),
    testConnection: async () => ({ ok: false, message: "Browser preview: connection tests run inside the Electron app." }),
    sendMail: demoSend, sendGraph: demoSend, sendOutlookCom: demoSend, cancelSend: async () => ({ ok: true }),
    onProgress: (cb) => { progressCb = cb; },
    msLogin: async () => ({ ok: false, message: "Browser preview: Microsoft sign-in runs inside the Electron app." }),
    msDeviceStart: async () => ({ ok: true, userCode: "DEMO-ONLY", verificationUri: "https://microsoft.com/devicelogin", expiresIn: 900, interval: 5, message: "Preview only — this is not a real Microsoft code." }),
    msDeviceCancel: async () => ({ ok: true }), msLogout: async () => ({ ok: true }),
    msStatus: async () => ({ connected: false }),
    msTestConnection: async () => ({ ok: false, message: "Browser preview: Microsoft test runs inside the Electron app.", actions: ["outlook-com"] }),
    msDiagnoseError: async () => ({ ok: true, message: "Preview diagnosis.", actions: ["outlook-com"] }),
    enterpriseGuide: async () => ({ ok: true, steps: ["Preview only."], links: [] }),
    itConsentPackage: async () => ({ ok: true, subject: "Preview", arabic: "Preview only.", english: "Preview only.", adminConsentUrl: "https://login.microsoftonline.com/organizations/v2.0/adminconsent" }),
    exportItPackage: async () => ({ ok: false, message: "Browser preview: export runs inside the Electron app." }),
    fallbackRoutes: async () => ({ ok: true, routes: [] }),
    outlookDetect: async () => ({ ok: true, available: false, accounts: [], message: "Browser preview: Outlook Classic detection runs inside the Electron app on Windows." }),
    outlookTest: async () => ({ ok: false, available: false, message: "Browser preview: Outlook Classic test runs inside the Electron app on Windows." }),
    onMsDevice: (cb) => { deviceCb = cb; },
    getHistory: async () => ({ campaigns: [], events: [], stats: { sent: 0, failed: 0, campaigns: 0 }, daily: [] }),
    clearHistory: async () => ({ ok: true }), exportHistory: async () => ({ ok: false, message: "Browser preview: nothing to export." }),
    getSettings: async () => ({ ...previewSettings }), saveDraft: async () => ({ ok: true }), getDraft: async () => ({ ok: true, draft: null }), clearDraft: async () => ({ ok: true }),
    saveSettings: async (s) => { Object.assign(previewSettings, s); return { ok: true }; },
    openExternal: async (url) => { window.open(url, "_blank", "noopener"); return { ok: true }; },
  };
}
const api = window.azs;
async function call(fn, ...args) {
  try { return await api[fn](...args); }
  catch (e) { return { ok: false, message: (e && e.message) || String(e) }; }
}

/* ---------- State (populated only after unlock) ---------- */
const state = {
  unlocked: false, settings: {}, history: { campaigns: [], events: [], stats: {}, daily: [] },
  ms: { connected: false }, recipients: [], headers: [], rawRows: [], csvDir: '', folderFiles: [], mapping: { email: "", name: "", attachment: "" },
  cleanup: { total: 0, duplicates: 0 }, sharedAttachments: [], contacts: [], templates: [],
  notifications: [], unseenNotifs: 0, sending: false, step: 1, editingTemplateId: null,
  deviceUri: "", lockTimer: null, pollTimer: null, draftRestored: false, outlookAccounts: [], itPackage: null,
};
const PAGE_META = {
  dashboard: ["Dashboard", "Your real sending activity at a glance"],
  bulk: ["Bulk Email", "A simple 4-step wizard: recipients → message → attachments → review"],
  accounts: ["Accounts", "Microsoft, Outlook, Gmail and custom SMTP"],
  contacts: ["Contacts", "Saved on this device — import, search, reuse"],
  templates: ["Templates", "Reusable subjects and message bodies"],
  history: ["History", "Your real campaigns and per-recipient results"],
  settings: ["Settings", "Profile, theme, lock and sending pace"],
  about: ["About", "AZS Mail v2.1.0"],
};

/* ---------- Toasts & notifications ---------- */
function toast(message, type = "", notify = true) {
  const el = document.createElement("div");
  el.className = "toast " + type; el.textContent = message;
  $("#toasts").appendChild(el);
  setTimeout(() => el.remove(), 5200);
  if (notify && state.unlocked) addNotification(message, type);
}
function addNotification(text, type = "", at = Date.now()) {
  state.notifications.unshift({ text, type, at });
  state.notifications = state.notifications.slice(0, 50);
  state.unseenNotifs++;
  renderNotifications();
}
function renderNotifications() {
  const badge = $("#notifBadge");
  badge.hidden = state.unseenNotifs === 0;
  badge.textContent = state.unseenNotifs > 9 ? "9+" : String(state.unseenNotifs);
  $("#notifList").innerHTML = state.notifications.length
    ? state.notifications.map((n) => `<div class="notif-item">${esc(n.text)}<time>${esc(fmtDate(n.at))}</time></div>`).join("")
    : `<div class="empty-state compact"><span aria-hidden="true">🔔</span><strong>No notifications</strong><p>Real campaign results and alerts will appear here.</p></div>`;
}
let confirmResolve = null;
function confirmDialog(title, text, yesLabel = "Yes, continue") {
  $("#confirmTitle").textContent = title; $("#confirmText").textContent = text; $("#confirmYes").textContent = yesLabel;
  $("#confirmModal").hidden = false; $("#confirmYes").focus();
  return new Promise((res) => { confirmResolve = res; });
}
function closeConfirm(v) { $("#confirmModal").hidden = true; if (confirmResolve) confirmResolve(v); confirmResolve = null; }
function downloadText(filename, text, type = "text/plain") {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([text], { type })); a.download = filename; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

/* ---------- Theme ---------- */
function applyTheme(theme) {
  document.documentElement.dataset.theme = theme === "dark" ? "dark" : "light";
  try { localStorage.setItem("azs.theme", document.documentElement.dataset.theme); } catch {}
  const sel = $("#setTheme"); if (sel) sel.value = document.documentElement.dataset.theme;
  drawChart();
}

/* ---------- Lock screen ---------- */
function showLockView() {
  $("#appShell").hidden = true; $("#lockScreen").hidden = false;
  $("#lockLoading").hidden = true; $("#unlockView").hidden = false;
  $("#lockDemoBanner").hidden = !IS_PREVIEW;
  $("#previewEnterBtn").hidden = !IS_PREVIEW;
  setTimeout(() => $("#unlockCode").focus(), 60);
}
function updateLockFeedback(status) {
  const att = $("#attemptsInfo"), lock = $("#lockoutInfo"), btn = $("#unlockBtn"), input = $("#unlockCode");
  clearInterval(state.lockTimer);
  const until = status && status.lockedUntil ? new Date(status.lockedUntil).getTime() : 0;
  if (until && until > Date.now()) {
    btn.disabled = true; input.disabled = true; att.hidden = true; lock.hidden = false;
    const tick = () => {
      const left = Math.ceil((until - Date.now()) / 1000);
      if (left <= 0) { clearInterval(state.lockTimer); lock.hidden = true; btn.disabled = false; input.disabled = false; refreshLockStatus(); return; }
      const m = Math.floor(left / 60), s = left % 60;
      lock.textContent = `Too many incorrect attempts. Try again in ${m}:${String(s).padStart(2, "0")}. · محاولات كثيرة خاطئة، انتظر قليلًا ثم حاول مجددًا.`;
    };
    tick(); state.lockTimer = setInterval(tick, 500);
  } else {
    lock.hidden = true; btn.disabled = false; input.disabled = false;
    if (status && typeof status.attemptsRemaining === "number") {
      att.hidden = false;
      att.textContent = `Attempts remaining before a temporary lockout: ${status.attemptsRemaining} · المحاولات المتبقية قبل الإيقاف المؤقت: ${status.attemptsRemaining}`;
    } else att.hidden = true;
  }
}
async function refreshLockStatus() {
  const st = await call("lockStatus");
  if (st && st.unlocked && !state.unlocked) { enterApp(); return st; }
  if (st && !st.unlocked && state.unlocked) { forceLock("The app was locked (auto-lock). Enter the activation or your personal code to continue."); return st; }
  if (!state.unlocked) updateLockFeedback(st);
  return st;
}
async function tryUnlock() {
  const input = $("#unlockCode"), err = $("#unlockError"), btn = $("#unlockBtn");
  const code = input.value.trim(); // hyphens and case preserved exactly as typed
  err.hidden = true;
  if (!code) { err.textContent = "Please enter the activation code. · من فضلك أدخل كود التفعيل."; err.hidden = false; input.focus(); return; }
  btn.disabled = true; btn.textContent = "Checking…";
  const res = await call("unlock", { code });
  btn.disabled = false; btn.textContent = "Unlock AZS Mail · فتح التطبيق";
  if (res && res.ok) { input.value = ""; enterApp(); return; }
  err.textContent = (res && res.message) || "Incorrect code. Check the hyphens and try again. · الكود غير صحيح، تأكد من الشرطات وحاول مجددًا.";
  err.hidden = false; input.select();
  updateLockFeedback(res || {});
  if (!res || (res.attemptsRemaining === undefined && !res.lockedUntil)) refreshLockStatus();
}
function forceLock(message) {
  state.unlocked = false;
  ["#outlookPass", "#gmailPass", "#customPass", "#curCode", "#newCode", "#newCodeConfirm", "#unlockCode"].forEach((s) => { const el = $(s); if (el) el.value = ""; });
  $("#notifPanel").hidden = true; $("#paletteModal").hidden = true;
  showLockView();
  if (message) { const e = $("#unlockError"); e.textContent = message; e.hidden = false; }
  refreshLockStatus();
}
async function enterApp() {
  if (state.unlocked) return;
  state.unlocked = true;
  $("#lockScreen").hidden = true; $("#appShell").hidden = false;
  $("#demoBanner").hidden = !IS_PREVIEW;
  await loadSettings(); loadLocalData(); checkDraft();
  await Promise.all([refreshHistory(), refreshMsStatus()]);
  renderAll(); gotoPage("dashboard"); gotoStep(1);
  clearInterval(state.pollTimer);
  state.pollTimer = setInterval(() => { if (state.unlocked && !state.sending) refreshLockStatus(); }, 20000);
}

/* ---------- Navigation ---------- */
function gotoPage(page) {
  if (!PAGE_META[page]) page = "dashboard";
  $$(".nav-item").forEach((b) => { b.classList.toggle("active", b.dataset.page === page); if (b.dataset.page === page) b.setAttribute("aria-current", "page"); else b.removeAttribute("aria-current"); });
  $$(".page").forEach((p) => { const on = p.id === "page-" + page; p.hidden = !on; p.classList.toggle("active", on); });
  $("#pageTitle").textContent = PAGE_META[page][0];
  $("#pageSubtitle").textContent = PAGE_META[page][1];
  if (page === "dashboard") { drawChart(); }
  if (page === "bulk") { updateBulkAccountHint(); }
  window.scrollTo({ top: 0 });
}
function gotoStep(step) {
  state.step = Math.min(4, Math.max(1, step));
  $$(".wstep").forEach((b) => {
    const n = Number(b.dataset.step);
    b.classList.toggle("active", n === state.step);
    b.classList.toggle("done", n < state.step);
    if (n === state.step) b.setAttribute("aria-current", "step"); else b.removeAttribute("aria-current");
  });
  [1, 2, 3, 4].forEach((n) => { $("#wstep-" + n).hidden = n !== state.step; });
  if (state.step === 3) renderAttachPreview();
  if (state.step === 4) renderReview();
}

/* ---------- Settings & local data (loaded only after unlock) ---------- */
async function loadSettings() {
  const s = await call("getSettings");
  state.settings = (s && typeof s === "object" && !s.ok === false) ? s : {};
  if (!state.settings.profileName) state.settings.profileName = "Ahmed Zarea";
  $("#setProfileName").value = state.settings.profileName;
  $("#profileNameTop").textContent = state.settings.profileName;
  $("#dashGreeting").textContent = `Hello, ${state.settings.profileName} 👋`;
  if (state.settings.theme) applyTheme(state.settings.theme);
  const delay = Number(state.settings.delayMs ?? 2000);
  $("#setDelay").value = delay; $("#delayInput").value = delay;
  $("#setPace").value = Number(state.settings.pacePerMinute ?? 30);
  $("#setClientId").value = state.settings.customClientId || state.settings.clientId || "";
  $("#setTenant").value = state.settings.tenant || "";
  $("#workEmail").value = state.settings.workEmail || "";
  $("#outlookComAccount").value = state.settings.outlookComAccount || state.settings.workEmail || "";
  $("#enterpriseClientId").value = state.settings.customClientId || "";
  $("#enterpriseTenant").value = state.settings.tenant || "";
  $("#sharedMailbox").value = state.settings.sharedMailbox || "";
  const st = await call("lockStatus");
  if (st && typeof st.autoLockMinutes === "number") $("#setAutoLock").value = String(st.autoLockMinutes);
  else if (typeof state.settings.autoLockMinutes === "number") $("#setAutoLock").value = String(state.settings.autoLockMinutes);
}
async function persistSettings(patch) {
  Object.assign(state.settings, patch);
  const { profileName, theme, delayMs, pacePerMinute, customClientId, tenant, autoLockMinutes, contacts, templates, workEmail, outlookComAccount, sharedMailbox } = state.settings;
  return call("saveSettings", { profileName, theme, delayMs, pacePerMinute, customClientId, tenant, autoLockMinutes, contacts, templates, workEmail, outlookComAccount, sharedMailbox });
}
function loadLocalData() {
  // Contacts/templates live in the main-process settings store (encrypted when
  // safeStorage is available), never in renderer localStorage. Migrate+erase legacy copies.
  state.contacts = Array.isArray(state.settings.contacts) ? state.settings.contacts : [];
  state.templates = Array.isArray(state.settings.templates) ? state.settings.templates : [];
  let migrated = false;
  try {
    if (!state.contacts.length) { const old = JSON.parse(localStorage.getItem("azs.contacts.v2") || "[]"); if (Array.isArray(old) && old.length) { state.contacts = old; migrated = true; } }
    if (!state.templates.length) { const old = JSON.parse(localStorage.getItem("azs.templates.v2") || "[]"); if (Array.isArray(old) && old.length) { state.templates = old; migrated = true; } }
    localStorage.removeItem("azs.contacts.v2"); localStorage.removeItem("azs.templates.v2");
  } catch {}
  if (migrated) persistSettings({ contacts: state.contacts, templates: state.templates });
}
const saveContacts = () => persistSettings({ contacts: state.contacts });
const saveTemplates = () => persistSettings({ templates: state.templates });

/* ---------- History / dashboard (real data only) ---------- */
async function refreshHistory() {
  const h = await call("getHistory");
  state.history = {
    campaigns: Array.isArray(h?.campaigns) ? h.campaigns : [],
    events: Array.isArray(h?.events) ? h.events : [],
    stats: h?.stats || {}, daily: Array.isArray(h?.daily) ? h.daily : [],
  };
  renderDashboard(); renderHistory();
}
function historyTotals() {
  const s = state.history.stats || {};
  const camps = state.history.campaigns;
  const sent = Number(s.sent ?? s.totalSent ?? camps.reduce((a, c) => a + (c.sent || 0), 0));
  const failed = Number(s.failed ?? s.totalFailed ?? camps.reduce((a, c) => a + (c.failed || 0), 0));
  const campaigns = Number(s.campaigns ?? s.totalCampaigns ?? camps.length);
  return { sent, failed, campaigns, rate: sent + failed ? Math.round((sent / (sent + failed)) * 100) : null };
}
function renderDashboard() {
  const t = historyTotals();
  $("#statSent").textContent = t.sent.toLocaleString();
  $("#statFailed").textContent = t.failed.toLocaleString();
  $("#statCampaigns").textContent = t.campaigns.toLocaleString();
  $("#statRate").textContent = t.rate === null ? "—" : t.rate + "%";
  const items = [];
  for (const ev of state.history.events.slice(0, 8)) items.push({ icon: "🔔", title: ev.title || ev.message || ev.type || "Event", sub: fmtDate(ev.at || ev.time || ev.createdAt) });
  if (!items.length) for (const c of state.history.campaigns.slice(0, 8)) items.push({
    icon: c.failed ? "⚠️" : "✉️", title: c.subject || "(no subject)",
    sub: `${fmtDate(c.startedAt)} · ${c.sent || 0} sent · ${c.failed || 0} failed${c.cancelled ? " · cancelled" : ""} · ${esc(c.via || "")}`,
  });
  $("#recentList").innerHTML = items.map((i) => `<div class="recent-item"><span class="recent-ic" aria-hidden="true">${i.icon}</span><div><strong>${esc(i.title)}</strong><small>${i.sub}</small></div></div>`).join("");
  $("#recentEmpty").hidden = items.length > 0;
  drawChart();
}
function drawChart() {
  const canvas = $("#chartCanvas"); if (!canvas || !state.unlocked) return;
  const daily = (state.history.daily || []).filter((d) => d && (d.date || d.day));
  const hasData = daily.some((d) => (d.sent || 0) + (d.failed || 0) > 0);
  $("#chartEmpty").hidden = hasData; canvas.style.visibility = hasData ? "visible" : "hidden";
  if (!hasData) return;
  const dpr = window.devicePixelRatio || 1, W = canvas.clientWidth || 640, H = 260;
  canvas.width = W * dpr; canvas.height = H * dpr;
  const ctx = canvas.getContext("2d"); ctx.scale(dpr, dpr); ctx.clearRect(0, 0, W, H);
  const dark = document.documentElement.dataset.theme === "dark";
  const data = daily.slice(-14), max = Math.max(1, ...data.map((d) => Math.max(d.sent || 0, d.failed || 0)));
  const padL = 38, padB = 30, padT = 14, chartW = W - padL - 12, chartH = H - padB - padT;
  ctx.strokeStyle = dark ? "rgba(147,197,253,.25)" : "rgba(37,99,235,.18)"; ctx.fillStyle = dark ? "#a7bcd9" : "#5b6f8c";
  ctx.font = "11px system-ui"; ctx.textAlign = "right";
  for (let i = 0; i <= 4; i++) { const y = padT + chartH - (chartH * i) / 4; ctx.beginPath(); ctx.moveTo(padL, y); ctx.lineTo(W - 12, y); ctx.stroke(); ctx.fillText(String(Math.round((max * i) / 4)), padL - 6, y + 4); }
  const slot = chartW / data.length, bw = Math.max(5, Math.min(20, slot / 3));
  data.forEach((d, i) => {
    const x = padL + slot * i + slot / 2;
    const hs = ((d.sent || 0) / max) * chartH, hf = ((d.failed || 0) / max) * chartH;
    ctx.fillStyle = "#2563eb"; ctx.beginPath(); ctx.roundRect(x - bw - 1, padT + chartH - hs, bw, hs, 3); ctx.fill();
    ctx.fillStyle = "#f43f5e"; ctx.beginPath(); ctx.roundRect(x + 1, padT + chartH - hf, bw, hf, 3); ctx.fill();
    ctx.fillStyle = dark ? "#a7bcd9" : "#5b6f8c"; ctx.textAlign = "center";
    ctx.fillText(String(d.date || d.day).slice(5), x, H - 10);
  });
}
function renderHistory() {
  const q = ($("#historySearch").value || "").toLowerCase(), f = $("#historyFilter").value;
  const all = state.history.campaigns;
  const list = all.filter((c) => {
    if (f === "microsoft" && !/graph|microsoft/i.test(c.via || "")) return false;
    if (f === "smtp" && !/smtp/i.test(c.via || "")) return false;
    if (f === "outlook-com" && !/outlook-classic/i.test(c.via || "")) return false;
    if (f === "failed" && !(c.failed > 0)) return false;
    if (f === "cancelled" && !c.cancelled) return false;
    if (!q) return true;
    return [c.subject, c.account, c.via, ...(c.results || []).map((r) => r.email)].join(" ").toLowerCase().includes(q);
  });
  const t = historyTotals();
  $("#historySummary").textContent = all.length ? `${t.campaigns} campaign(s) · ${t.sent} sent · ${t.failed} failed` : "";
  $("#historyEmpty").hidden = list.length > 0;
  $("#historyList").innerHTML = list.map((c) => {
    const failed = (c.results || []).filter((r) => !r.ok);
    const pending = Math.max(0, (c.total || 0) - (c.results || []).length);
    return `<div class="list-row"><div class="grow">
      <strong>${esc(c.subject || "(no subject)")}</strong>
      <small>${esc(fmtDate(c.startedAt))} · via ${esc(c.via || "—")}${c.account ? " · " + esc(c.account) : ""} · ${c.sent || 0}/${c.total || 0} sent · ${c.failed || 0} failed${pending ? ` · ${pending} not attempted` : ""}${c.cancelled ? " · cancelled" : ""}</small>
      ${failed.length ? `<small class="status-bad">Failed: ${failed.slice(0, 6).map((r) => esc(r.email)).join(", ")}${failed.length > 6 ? "…" : ""}</small>` : ""}
    </div>
    ${(failed.length || pending) ? `<button type="button" class="secondary-btn" data-resume="${esc(c.id)}">↩ Resume ${failed.length ? "failed" : "pending"}</button>` : ""}
    </div>`;
  }).join("");
  $$("[data-resume]").forEach((b) => b.addEventListener("click", () => resumeCampaign(b.dataset.resume)));
}
function resumeCampaign(id) {
  const c = state.history.campaigns.find((x) => String(x.id) === String(id));
  if (!c) return;
  const sentSet = new Set((c.results || []).filter((r) => r.ok).map((r) => String(r.email).toLowerCase()));
  const failed = (c.results || []).filter((r) => !r.ok && !sentSet.has(String(r.email).toLowerCase()));
  const seen = new Set(); const recips = [];
  for (const r of failed) { const k = String(r.email).toLowerCase(); if (seen.has(k) || !isEmail(r.email)) continue; seen.add(k); recips.push({ email: r.email, name: r.name || "", vars: { email: r.email, name: r.name || "" }, attachment: (r.attachments && r.attachments[0]) || "", attachStatus: r.attachments?.length ? "unknown" : "none" }); }
  if (!recips.length) { toast("No failed recipients with valid emails to resume. Pending recipients without a recorded email cannot be resumed automatically.", "bad"); return; }
  state.recipients = recips; state.cleanup = { total: recips.length, duplicates: 0 };
  if (c.subject) $("#subjectInput").value = c.subject;
  const pending = Math.max(0, (c.total || 0) - (c.results || []).length);
  $("#resumeInfo").textContent = `Loaded ${recips.length} failed recipient(s) from “${c.subject || "campaign"}”. ${sentSet.size} already-sent recipient(s) were excluded, so nobody gets a duplicate.${pending ? ` ${pending} recipient(s) were never attempted and have no recorded email here — re-import the original file if you need them.` : ""}`;
  $("#resumeBanner").hidden = false;
  renderRecipients(); saveDraft(); gotoPage("bulk"); gotoStep(1);
  toast(`Resumed ${recips.length} failed recipient(s) — review, then send.`, "good");
}

/* ---------- Contacts ---------- */
function renderContacts() {
  const q = ($("#contactSearch").value || "").toLowerCase();
  const list = state.contacts.filter((c) => !q || `${c.name} ${c.email}`.toLowerCase().includes(q));
  $("#contactsCount").textContent = `${state.contacts.length} contact${state.contacts.length === 1 ? "" : "s"}`;
  $("#contactsEmpty").hidden = list.length > 0;
  $("#contactsList").innerHTML = list.map((c) => `<div class="list-row">
    <input type="checkbox" data-contact-check="${esc(c.email)}" ${c.selected ? "checked" : ""} aria-label="Select ${esc(c.email)}">
    <span class="avatar" aria-hidden="true">${esc((c.name || c.email || "?").trim().slice(0, 2).toUpperCase())}</span>
    <div class="grow"><strong>${esc(c.name || c.email)}</strong><small>${esc(c.email)}</small></div>
    <button type="button" class="ghost-btn" data-contact-use="${esc(c.email)}">Use</button>
    <button type="button" class="icon-small-btn" data-contact-del="${esc(c.email)}" aria-label="Delete ${esc(c.email)}">✕</button>
  </div>`).join("");
  $$("[data-contact-check]").forEach((cb) => cb.addEventListener("change", () => { const c = state.contacts.find((x) => x.email === cb.dataset.contactCheck); if (c) { c.selected = cb.checked; saveContacts(); } }));
  $$("[data-contact-del]").forEach((b) => b.addEventListener("click", () => { state.contacts = state.contacts.filter((x) => x.email !== b.dataset.contactDel); saveContacts(); renderContacts(); toast("Contact deleted."); }));
  $$("[data-contact-use]").forEach((b) => b.addEventListener("click", () => useContacts([state.contacts.find((x) => x.email === b.dataset.contactUse)].filter(Boolean))));
}
function addContacts(rows, sourceLabel) {
  const seen = new Set(state.contacts.map((c) => c.email.toLowerCase())); let added = 0, dup = 0, invalid = 0;
  for (const r of rows) {
    const email = String(r.email || "").trim();
    if (!isEmail(email)) { invalid++; continue; }
    if (seen.has(email.toLowerCase())) { dup++; continue; }
    seen.add(email.toLowerCase()); state.contacts.push({ name: String(r.name || "").trim(), email, selected: true }); added++;
  }
  saveContacts(); renderContacts();
  toast(`${sourceLabel}: ${added} added${dup ? `, ${dup} duplicate(s) skipped` : ""}${invalid ? `, ${invalid} invalid skipped` : ""}.`, added ? "good" : "");
  return added;
}
function useContacts(list) {
  if (!list.length) { toast("Select at least one contact first.", "bad"); return; }
  mergeRecipients(list.map((c) => ({ email: c.email, name: c.name || "", vars: { email: c.email, name: c.name || "" }, attachment: "", attachStatus: "none" })), "Contacts");
  gotoPage("bulk"); gotoStep(1);
}

/* ---------- Templates ---------- */
function renderTemplates() {
  $("#tplEmpty").hidden = state.templates.length > 0;
  $("#tplList").innerHTML = state.templates.map((t) => `<div class="list-row"><div class="grow">
    <strong>${esc(t.name)}</strong><small>${esc(t.subject || "(no subject)")}${t.isHtml ? " · HTML" : ""}</small></div>
    <button type="button" class="primary-btn" data-tpl-apply="${esc(t.id)}">Apply</button>
    <button type="button" class="ghost-btn" data-tpl-edit="${esc(t.id)}">Edit</button>
    <button type="button" class="icon-small-btn" data-tpl-del="${esc(t.id)}" aria-label="Delete template ${esc(t.name)}">✕</button></div>`).join("");
  $$("[data-tpl-apply]").forEach((b) => b.addEventListener("click", () => {
    const t = state.templates.find((x) => String(x.id) === b.dataset.tplApply); if (!t) return;
    $("#subjectInput").value = t.subject || ""; $("#bodyInput").value = t.body || ""; $("#htmlToggle").checked = !!t.isHtml;
    saveDraft(); gotoPage("bulk"); gotoStep(2); toast(`Template “${t.name}” applied.`, "good");
  }));
  $$("[data-tpl-edit]").forEach((b) => b.addEventListener("click", () => {
    const t = state.templates.find((x) => String(x.id) === b.dataset.tplEdit); if (!t) return;
    state.editingTemplateId = t.id; $("#tplEditorTitle").textContent = "Edit template";
    $("#tplName").value = t.name; $("#tplSubject").value = t.subject || ""; $("#tplBody").value = t.body || ""; $("#tplHtml").checked = !!t.isHtml;
  }));
  $$("[data-tpl-del]").forEach((b) => b.addEventListener("click", async () => {
    if (!(await confirmDialog("Delete template?", "This template will be removed from this device.", "Delete"))) return;
    state.templates = state.templates.filter((x) => String(x.id) !== b.dataset.tplDel); saveTemplates(); renderTemplates(); toast("Template deleted.");
  }));
}
function renderAll() { renderDashboard(); renderHistory(); renderContacts(); renderTemplates(); renderRecipients(); renderShared(); renderNotifications(); updateConnectionUI(); }

/* ---------- File parsing: CSV / TSV / TXT / XLSX / ZIP (renderer-side, no uploads) ---------- */
function parseDelimited(text) {
  text = String(text || "").replace(/^\uFEFF/, "");
  const firstLine = text.split(/\r?\n/)[0] || "";
  const counts = { "\t": (firstLine.match(/\t/g) || []).length, ";": (firstLine.match(/;/g) || []).length, ",": (firstLine.match(/,/g) || []).length };
  const delim = Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0];
  const rows = []; let row = [], cell = "", inQ = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQ) {
      if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; }
      else if (ch === '"') inQ = false;
      else cell += ch;
    } else if (ch === '"') inQ = true;
    else if (ch === delim) { row.push(cell.trim()); cell = ""; }
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(cell.trim()); cell = "";
      if (row.some((c) => c !== "")) rows.push(row);
      row = [];
    } else cell += ch;
  }
  row.push(cell.trim());
  if (row.some((c) => c !== "")) rows.push(row);
  return rows;
}
function zipEntries(buffer) {
  const dv = new DataView(buffer), u8 = new Uint8Array(buffer);
  let eocd = -1;
  for (let i = buffer.byteLength - 22; i >= Math.max(0, buffer.byteLength - 66000); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error("Not a valid ZIP/XLSX file.");
  const count = dv.getUint16(eocd + 10, true); let off = dv.getUint32(eocd + 16, true);
  const entries = [];
  for (let n = 0; n < count; n++) {
    if (dv.getUint32(off, true) !== 0x02014b50) break;
    const method = dv.getUint16(off + 10, true), compSize = dv.getUint32(off + 20, true), size = dv.getUint32(off + 24, true);
    const nameLen = dv.getUint16(off + 28, true), extraLen = dv.getUint16(off + 30, true), commentLen = dv.getUint16(off + 32, true);
    const localOff = dv.getUint32(off + 42, true);
    const name = new TextDecoder().decode(u8.slice(off + 46, off + 46 + nameLen));
    entries.push({ name, method, compSize, size, localOff });
    off += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}
async function zipExtract(buffer, entry) {
  const dv = new DataView(buffer), u8 = new Uint8Array(buffer);
  if (dv.getUint32(entry.localOff, true) !== 0x04034b50) throw new Error("Corrupt ZIP entry: " + entry.name);
  const nameLen = dv.getUint16(entry.localOff + 26, true), extraLen = dv.getUint16(entry.localOff + 28, true);
  const start = entry.localOff + 30 + nameLen + extraLen;
  const data = u8.slice(start, start + entry.compSize);
  if (entry.method === 0) return data;
  if (entry.method === 8 && typeof DecompressionStream !== "undefined") {
    const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }
  throw new Error("Unsupported ZIP compression in " + entry.name);
}
async function parseXlsx(file) {
  const buffer = await file.arrayBuffer();
  const entries = zipEntries(buffer);
  const byName = Object.fromEntries(entries.map((e) => [e.name, e]));
  const xml = async (name) => byName[name] ? new DOMParser().parseFromString(new TextDecoder().decode(await zipExtract(buffer, byName[name])), "text/xml") : null;
  const shared = [];
  const ss = await xml("xl/sharedStrings.xml");
  if (ss) for (const si of ss.getElementsByTagName("si")) shared.push([...si.getElementsByTagName("t")].map((t) => t.textContent).join(""));
  let sheetName = "xl/worksheets/sheet1.xml";
  const wb = await xml("xl/workbook.xml"), rels = await xml("xl/_rels/workbook.xml.rels");
  if (wb && rels) {
    const firstSheet = wb.getElementsByTagName("sheet")[0];
    const rid = firstSheet && (firstSheet.getAttribute("r:id") || firstSheet.getAttribute("id"));
    for (const rel of rels.getElementsByTagName("Relationship")) if (rel.getAttribute("Id") === rid) {
      const target = rel.getAttribute("Target") || "";
      sheetName = target.startsWith("/") ? target.slice(1) : "xl/" + target.replace(/^\.\//, "");
    }
  }
  const sheet = await xml(sheetName) || await xml("xl/worksheets/sheet1.xml");
  if (!sheet) throw new Error("No worksheet found in this Excel file.");
  const colIdx = (ref) => { let n = 0; for (const ch of String(ref).replace(/[0-9]/g, "")) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; };
  const rows = [];
  for (const rowEl of sheet.getElementsByTagName("row")) {
    const cells = [];
    for (const c of rowEl.getElementsByTagName("c")) {
      const idx = colIdx(c.getAttribute("r") || "A1"), t = c.getAttribute("t");
      const v = c.getElementsByTagName("v")[0]?.textContent ?? "";
      let val = v;
      if (t === "s") val = shared[Number(v)] ?? "";
      else if (t === "inlineStr") val = [...c.getElementsByTagName("t")].map((x) => x.textContent).join("");
      cells[idx] = String(val).trim();
    }
    const row = Array.from({ length: cells.length }, (_, i) => cells[i] ?? "");
    if (row.some((c) => c !== "")) rows.push(row);
  }
  return rows;
}
async function readRecipientFile(file) {
  const name = (file.name || "").toLowerCase();
  if (name.endsWith(".xlsx")) return parseXlsx(file);
  if (name.endsWith(".xls")) throw new Error("Old .xls files are not supported — please save as .xlsx or CSV in Excel, then import again.");
  return parseDelimited(await file.text());
}

/* ---------- Recipients: mapping, cleanup, preview ---------- */
const HEADER_HINTS = {
  email: /e-?mail|بريد|mail/i, name: /^(full\s*)?name$|الاسم|recipient|student|الطالب/i,
  attachment: /attach|file|path|مرفق|ملف|certificate|شهادة/i,
};
function looksLikeHeader(row) {
  return row.some((c) => HEADER_HINTS.email.test(c) || HEADER_HINTS.name.test(c) || HEADER_HINTS.attachment.test(c)) && !row.some((c) => isEmail(c));
}
function importRows(rows, sourceLabel, replace = true) {
  if (!rows || !rows.length) { toast("That file/paste looks empty — no rows found.", "bad"); return false; }
  let headers, dataRows;
  if (looksLikeHeader(rows[0])) { headers = rows[0].map((h, i) => h || `column${i + 1}`); dataRows = rows.slice(1); }
  else {
    const width = Math.max(...rows.map((r) => r.length));
    headers = ["email", "name", "attachment", ...Array.from({ length: Math.max(0, width - 3) }, (_, i) => `field${i + 4}`)].slice(0, width);
    dataRows = rows;
  }
  state.headers = headers; state.rawRows = dataRows;
  const guess = (re) => headers.find((h) => re.test(h)) || "";
  state.mapping = { email: guess(HEADER_HINTS.email) || headers[0] || "", name: guess(HEADER_HINTS.name), attachment: guess(HEADER_HINTS.attachment) };
  renderMapping();
  applyMapping(sourceLabel, replace);
  return true;
}
function renderMapping() {
  const box = $("#mappingBox"); box.hidden = !state.headers.length;
  const fill = (sel, value, allowNone) => {
    sel.innerHTML = (allowNone ? `<option value="">— none —</option>` : "") + state.headers.map((h) => `<option value="${esc(h)}">${esc(h)}</option>`).join("");
    sel.value = value || "";
  };
  fill($("#mapEmail"), state.mapping.email, false);
  fill($("#mapName"), state.mapping.name, true);
  fill($("#mapAttachment"), state.mapping.attachment, true);
}
function applyMapping(sourceLabel = "Import", replace = true) {
  state.mapping = { email: $("#mapEmail").value || state.mapping.email, name: $("#mapName").value, attachment: $("#mapAttachment").value };
  const idx = (h) => state.headers.indexOf(h);
  const built = state.rawRows.map((row) => {
    const vars = {}; state.headers.forEach((h, i) => { vars[h] = row[i] ?? ""; });
    const email = String(row[idx(state.mapping.email)] ?? "").trim();
    const name = state.mapping.name ? String(row[idx(state.mapping.name)] ?? "").trim() : "";
    const attachment = state.mapping.attachment ? String(row[idx(state.mapping.attachment)] ?? "").trim() : "";
    vars.email = email; if (name && !vars.name) vars.name = name;
    return { email, name, vars, attachment, attachStatus: attachment ? "unknown" : "none" };
  }).filter((r) => r.email || r.name || r.attachment);
  if (replace) { state.recipients = []; state.cleanup = { total: 0, duplicates: 0 }; }
  mergeRecipients(built, sourceLabel);
}
function mergeRecipients(list, sourceLabel) {
  const seen = new Set(state.recipients.map((r) => r.email.toLowerCase()).filter(Boolean));
  let added = 0, dup = 0;
  for (const r of list) {
    const key = String(r.email || "").trim().toLowerCase();
    if (key && seen.has(key)) { dup++; continue; }
    if (key) seen.add(key);
    state.recipients.push({ ...r, email: String(r.email || "").trim() }); added++;
  }
  state.cleanup.duplicates += dup;
  state.cleanup.total = state.recipients.length + state.cleanup.duplicates;
  renderRecipients(); renderPlaceholderChips(); saveDraft();
  const valid = state.recipients.filter((r) => isEmail(r.email)).length;
  const invalid = state.recipients.length - valid;
  toast(`${sourceLabel}: ${added} row(s) added · ${valid} valid · ${dup} duplicate(s) removed${invalid ? ` · ${invalid} invalid (see list)` : ""}.`, invalid ? "" : "good");
}
function recipientStats() {
  const valid = state.recipients.filter((r) => isEmail(r.email));
  const invalid = state.recipients.filter((r) => !isEmail(r.email));
  return { valid, invalid, duplicates: state.cleanup.duplicates, total: state.recipients.length + state.cleanup.duplicates };
}
function renderRecipients() {
  const s = recipientStats();
  $("#recipientCount").textContent = `${s.valid.length} valid recipient${s.valid.length === 1 ? "" : "s"}`;
  $("#sumValid").textContent = s.valid.length; $("#sumDuplicates").textContent = s.duplicates;
  $("#sumInvalid").textContent = s.invalid.length; $("#sumTotal").textContent = s.total;
  $("#invalidBox").hidden = s.invalid.length === 0;
  $("#invalidList").innerHTML = s.invalid.map((r) => `<li>${esc(r.email || "(empty email)")}${r.name ? " — " + esc(r.name) : ""}</li>`).join("");
  $("#recipientsEmpty").hidden = state.recipients.length > 0;
  $("#recipientTableWrap").hidden = state.recipients.length === 0;
  const statusOf = (r) => !isEmail(r.email) ? `<span class="status-bad">Invalid email</span>`
    : r.attachment ? (r.attachStatus === "ready" ? `<span class="status-ok">✓ Attachment ready</span>` : r.attachStatus === "missing" ? `<span class="status-bad">Attachment missing</span>` : `<span class="status-warn">Attachment set — validate</span>`)
    : `<span class="status-ok">✓ Ready</span>`;
  $("#recipientTableBody").innerHTML = state.recipients.map((r, i) => `<tr class="${isEmail(r.email) ? "" : "row-invalid"}">
    <td>${i + 1}</td>
    <td><input data-row-email="${i}" value="${esc(r.email)}" aria-label="Email row ${i + 1}" spellcheck="false"></td>
    <td><input data-row-name="${i}" value="${esc(r.name)}" aria-label="Name row ${i + 1}"></td>
    <td><input data-row-attach="${i}" value="${esc(r.attachment)}" aria-label="Attachment row ${i + 1}" spellcheck="false" placeholder="—"></td>
    <td>${statusOf(r)}</td>
    <td><button type="button" class="icon-small-btn" data-row-del="${i}" aria-label="Remove row ${i + 1}">✕</button></td></tr>`).join("");
  const bind = (attr, fn) => $$(`[${attr}]`).forEach((el) => el.addEventListener("change", () => { fn(Number(el.getAttribute(attr)), el.value.trim()); renderRecipients(); saveDraft(); }));
  bind("data-row-email", (i, v) => { state.recipients[i].email = v; state.recipients[i].vars.email = v; });
  bind("data-row-name", (i, v) => { state.recipients[i].name = v; state.recipients[i].vars.name = v; });
  bind("data-row-attach", (i, v) => { const r = state.recipients[i]; r.attachment = v; r.zipEntry = ""; r.attachStatus = v ? "unknown" : "none"; });
  $$("[data-row-del]").forEach((b) => b.addEventListener("click", () => { state.recipients.splice(Number(b.dataset.rowDel), 1); renderRecipients(); saveDraft(); }));
  renderAttachPreview();
}
function renderPlaceholderChips() {
  const keys = new Set(["name", "email"]);
  state.headers.forEach((h) => keys.add(h));
  state.recipients.slice(0, 20).forEach((r) => Object.keys(r.vars || {}).forEach((k) => keys.add(k)));
  $("#placeholderChips").innerHTML = [...keys].slice(0, 14).map((k) => `<button type="button" class="chip" data-chip="${esc(k)}" title="Insert into subject/body">{{${esc(k)}}}</button>`).join("");
  $$("[data-chip]").forEach((b) => b.addEventListener("click", () => {
    const target = document.activeElement === $("#subjectInput") ? $("#subjectInput") : $("#bodyInput");
    target.value += `{{${b.dataset.chip}}}`; target.focus(); saveDraft();
  }));
}
function fillPlaceholders(text, recipient) {
  return String(text || "").replace(/\{\{\s*([\w\u0600-\u06FF -]+?)\s*\}\}/g, (m, key) => {
    const vars = recipient?.vars || {};
    if (key in vars) return vars[key];
    const found = Object.keys(vars).find((k) => k.toLowerCase() === key.toLowerCase());
    if (found) return vars[found];
    if (key.toLowerCase() === "name") return recipient?.name || "";
    if (key.toLowerCase() === "email") return recipient?.email || "";
    return m;
  });
}
async function importRecipientFile(file) {
  if (!file) return;
  $("#csvInfo").textContent = `Reading ${file.name}…`;
  try {
    if (file.size > 25 * 1024 * 1024) throw new Error("File is larger than 25 MB.");
    if (!IS_PREVIEW && api.parseDataFile) {
      // Main-process parser: size/row/column caps, safe XLSX (no XXE), csvDir for relative attachments.
      const payload = file.path ? { path: file.path } : { name: file.name, base64: arrayBufferToBase64(await file.arrayBuffer()) };
      const res = await call("parseDataFile", payload);
      if (!res || res.ok === false || !Array.isArray(res.rows)) throw new Error((res && res.message) || "Could not parse file.");
      state.csvDir = res.dir || "";
      const matrix = [res.headers, ...res.rows.map((r) => res.headers.map((h) => r[h] ?? ""))];
      if (importRows(matrix, file.name, true)) $("#csvInfo").textContent = `Imported ${file.name} — check the cleanup summary and preview below, then continue.`;
      return;
    }
    const rows = await readRecipientFile(file);
    if (importRows(rows, file.name, true)) $("#csvInfo").textContent = `Imported ${file.name} — check the cleanup summary and preview below, then continue.`;
  } catch (e) { $("#csvInfo").textContent = ""; toast(`Could not read ${file.name}: ${e.message}`, "bad"); }
}
function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer); let binary = "";
  for (let i = 0; i < bytes.length; i += 32768) binary += String.fromCharCode(...bytes.subarray(i, i + 32768));
  return btoa(binary);
}
function importPastedText(text, sourceLabel) {
  const rows = parseDelimited(text);
  if (rows.length && (looksLikeHeader(rows[0]) || rows[0].length > 1)) return importRows(rows, sourceLabel, false);
  const list = [];
  for (const line of String(text).split(/\r?\n/)) {
    const m = line.match(/[^\s,;<>]+@[^\s,;<>]+/);
    if (!m) { if (line.trim()) list.push({ email: line.trim(), name: "", vars: {}, attachment: "", attachStatus: "none" }); continue; }
    const name = line.replace(m[0], "").replace(/[<>,;"]/g, " ").trim();
    list.push({ email: m[0], name, vars: { email: m[0], name }, attachment: "", attachStatus: "none" });
  }
  if (!list.length) { toast("Nothing to add — paste at least one email.", "bad"); return false; }
  mergeRecipients(list, sourceLabel); return true;
}

/* ---------- Attachments: shared, folder/ZIP auto-match, validation ---------- */
function renderShared() {
  $("#sharedAttachList").innerHTML = state.sharedAttachments.map((a, i) => `<li><span>📎 ${esc(a.name)}${a.size ? ` <small class="muted">(${fmtBytes(a.size)})</small>` : ""}</span>
    <button type="button" class="icon-small-btn" data-shared-del="${i}" aria-label="Remove ${esc(a.name)}">✕</button></li>`).join("");
  $$("[data-shared-del]").forEach((b) => b.addEventListener("click", () => { state.sharedAttachments.splice(Number(b.dataset.sharedDel), 1); renderShared(); saveDraft(); }));
}
function addSharedFiles(files) {
  let added = 0;
  for (const f of files) {
    const path = f.path || f.name;
    if (state.sharedAttachments.some((a) => a.path === path)) continue;
    state.sharedAttachments.push({ path, name: f.name || baseName(path), size: f.size }); added++;
  }
  renderShared(); saveDraft();
  if (added) toast(`${added} shared attachment(s) added — they will go to every recipient.`, "good");
}
const normKey = (s) => String(s || "").toLowerCase().replace(/\.[^.]+$/, "").replace(/[^a-z0-9\u0600-\u06FF]+/g, "");
function matchFilesToRecipients(files, sourceLabel, zipPath = "") {
  // files: [{name, path, size}]
  let matched = 0;
  const byBase = new Map(), byKey = new Map();
  for (const f of files) {
    byBase.set(baseName(f.name).toLowerCase(), f);
    const k = normKey(baseName(f.name)); if (k && !byKey.has(k)) byKey.set(k, f);
  }
  for (const r of state.recipients) {
    if (!isEmail(r.email)) continue;
    const candidates = [
      r.attachment ? byBase.get(baseName(r.attachment).toLowerCase()) : null,
      byKey.get(normKey(r.email)), byKey.get(normKey(r.email.split("@")[0])),
      r.name ? byKey.get(normKey(r.name)) : null,
      files.find((f) => { const fn = baseName(f.name).toLowerCase(); return fn.includes(r.email.toLowerCase()) || (r.name && fn.includes(r.name.toLowerCase())); }),
    ].filter(Boolean);
    if (candidates.length) {
      const f = candidates[0];
      r.attachment = f.path || f.name; r.attachName = f.name; r.attachSize = f.size;
      r.zipPath = zipPath || ""; r.zipEntry = zipPath ? f.name : "";
      r.attachStatus = "ready"; matched++;
    } else if (r.attachment && r.attachStatus !== "ready") r.attachStatus = "missing";
  }
  $("#matchInfo").textContent = `${sourceLabel}: matched ${matched} of ${recipientStats().valid.length} valid recipient(s). Check the ready/missing preview below.`;
  renderRecipients(); saveDraft();
  toast(`${sourceLabel}: ${matched} attachment(s) matched.`, matched ? "good" : "");
  return matched;
}
async function matchZipFile(file) {
  if (!file) return;
  try {
    if (file.size > 100 * 1024 * 1024) throw new Error("ZIP is larger than 100 MB.");
    if (!IS_PREVIEW && api.extractZipAttachments) {
      // Safe main-process extraction (zip-slip/symlink/bomb caps), then match real extracted paths.
      const payload = file.path ? { path: file.path } : { base64: arrayBufferToBase64(await file.arrayBuffer()) };
      const res = await call("extractZipAttachments", payload);
      if (!res || res.ok === false || !Array.isArray(res.files)) throw new Error((res && res.message) || "Could not extract ZIP.");
      if (res.rejected && res.rejected.length) toast(`${res.rejected.length} unsafe/oversize ZIP entr${res.rejected.length === 1 ? "y was" : "ies were"} rejected.`, "bad");
      if (!res.files.length) { toast("That ZIP appears to be empty.", "bad"); return; }
      state.folderFiles = res.files;
      matchFilesToRecipients(res.files, `ZIP “${file.name}” (${res.files.length} file(s) extracted safely)`, "");
      return;
    }
    const buffer = await file.arrayBuffer();
    const entries = zipEntries(buffer).filter((e) => !e.name.endsWith("/") && !baseName(e.name).startsWith("."));
    if (entries.length > 500 || entries.some((e) => e.size > 25 * 1024 * 1024)) throw new Error("ZIP exceeds safe preview limits.");
    if (!entries.length) { toast("That ZIP appears to be empty.", "bad"); return; }
    matchFilesToRecipients(entries.map((e) => ({ name: e.name, path: e.name, size: e.size })), `ZIP “${file.name}” (${entries.length} file(s) inside)`, file.path || file.name);
  } catch (e) { toast(`Could not read ZIP: ${e.message}`, "bad"); }
}
function attachStats() {
  const valid = recipientStats().valid;
  return {
    ready: valid.filter((r) => r.attachment && r.attachStatus === "ready").length,
    missing: valid.filter((r) => r.attachment && r.attachStatus === "missing").length,
    unknown: valid.filter((r) => r.attachment && r.attachStatus === "unknown").length,
    none: valid.filter((r) => !r.attachment).length,
  };
}
function renderAttachPreview() {
  const a = attachStats();
  $("#attachReady").textContent = a.ready; $("#attachMissing").textContent = a.missing + a.unknown; $("#attachNone").textContent = a.none;
  const valid = recipientStats().valid;
  $("#attachPreviewWrap").hidden = valid.length === 0;
  $("#attachPreviewBody").innerHTML = valid.map((r) => `<tr><td>${esc(r.email)}</td><td>${esc(r.attachName || r.attachment || "—")}${r.zipEntry ? ` <small class="muted">(in ZIP)</small>` : ""}</td>
    <td>${!r.attachment ? `<span class="muted">No personal file</span>` : r.attachStatus === "ready" ? `<span class="status-ok">✓ Ready</span>` : r.attachStatus === "missing" ? `<span class="status-bad">✕ Missing — fix path or match a folder/ZIP</span>` : `<span class="status-warn">? Not validated yet</span>`}</td></tr>`).join("");
}
async function validateAttachmentsUI() {
  const withAttach = state.recipients.filter((r) => r.attachment);
  if (!withAttach.length && !state.sharedAttachments.length) { $("#validationSummary").textContent = "No attachments to validate."; toast("No attachments to validate."); return; }
  $("#validationSummary").textContent = "Validating…";
  const res = await call("validateAttachments", {
    recipients: withAttach.map((r) => ({ email: r.email, attachment: r.attachment, zipPath: r.zipPath || "", zipEntry: r.zipEntry || "" })),
    attachments: [...withAttach.map((r) => r.attachment), ...state.sharedAttachments.map((a) => a.path)],
    sharedAttachments: state.sharedAttachments.map((a) => a.path), csvDir: state.csvDir || "", folderFiles: state.folderFiles || [],
  });
  let okCount = 0, badCount = 0;
  const results = res?.results || res?.items || res?.files;
  if (Array.isArray(results)) {
    for (const item of results) {
      const r = withAttach.find((x) => (item.email && x.email === item.email) || (item.attachment && x.attachment === item.attachment) || (item.path && x.attachment === item.path));
      const ok = item.ok ?? item.exists ?? item.valid;
      if (r && typeof ok === "boolean") { r.attachStatus = ok ? "ready" : "missing"; ok ? okCount++ : badCount++; }
    }
  } else if (res && res.ok) { withAttach.forEach((r) => { if (r.attachStatus === "unknown") r.attachStatus = "ready"; }); okCount = withAttach.length; }
  else { $("#validationSummary").textContent = (res && res.message) || "Validation is unavailable right now — attachment paths were not checked."; renderRecipients(); return; }
  $("#validationSummary").textContent = `Validation: ${okCount} ready${badCount ? `, ${badCount} missing (highlighted in the preview)` : ""}.${IS_PREVIEW ? " (Preview demo — real file checks run in the app.)" : ""}`;
  renderRecipients(); saveDraft();
  toast(badCount ? `${badCount} attachment(s) missing — see preview.` : "All attachments validated ✓", badCount ? "bad" : "good");
}

/* ---------- Draft autosave / restore ---------- */
const draftSave = debounce(() => {
  if (!state.unlocked) return;
  const draft = {
    recipients: state.recipients, cleanup: state.cleanup, headers: state.headers, sharedAttachments: state.sharedAttachments,
    subject: $("#subjectInput").value, body: $("#bodyInput").value, isHtml: $("#htmlToggle").checked,
    cc: $("#ccInput").value, bcc: $("#bccInput").value, replyTo: $("#replyToInput").value,
    delayMs: Number($("#delayInput").value || 2000), account: $("#bulkAccount").value, savedAt: Date.now(),
  };
  const meaningful = draft.recipients.length || draft.subject || draft.body;
  if (meaningful) call("saveDraft", { draft }); else call("clearDraft");
}, 600);
function saveDraft() { draftSave(); }
async function checkDraft() {
  let draft = null;
  const res = await call("getDraft"); draft = res && res.draft ? res.draft : null;
  try { const old = JSON.parse(localStorage.getItem("azs.draft.v2") || "null"); if (!draft && old) draft = old; localStorage.removeItem("azs.draft.v2"); } catch {}
  if (draft && (draft.recipients?.length || draft.subject || draft.body)) {
    $("#draftInfo").textContent = `Saved ${fmtDate(draft.savedAt)} · ${draft.recipients?.length || 0} recipient(s)${draft.subject ? ` · “${draft.subject}”` : ""}. Restore it or discard it. · مسودة محفوظة تلقائيًا.`;
    $("#draftBanner").hidden = false;
    $("#draftRestoreBtn").onclick = () => {
      state.recipients = draft.recipients || []; state.cleanup = draft.cleanup || { total: state.recipients.length, duplicates: 0 };
      state.headers = draft.headers || []; state.sharedAttachments = draft.sharedAttachments || [];
      $("#subjectInput").value = draft.subject || ""; $("#bodyInput").value = draft.body || ""; $("#htmlToggle").checked = !!draft.isHtml;
      $("#ccInput").value = draft.cc || ""; $("#bccInput").value = draft.bcc || ""; $("#replyToInput").value = draft.replyTo || "";
      if (draft.delayMs) $("#delayInput").value = draft.delayMs;
      if (draft.account) $("#bulkAccount").value = draft.account;
      $("#draftBanner").hidden = true; state.draftRestored = true;
      renderRecipients(); renderShared(); renderPlaceholderChips(); updateBulkAccountHint();
      toast("Draft restored ✓", "good");
    };
    $("#draftDiscardBtn").onclick = () => { call("clearDraft"); $("#draftBanner").hidden = true; toast("Draft discarded."); };
  }
}

/* ---------- Accounts ---------- */
function smtpCfg(kind) {
  if (kind === "outlook") return { kind, provider: "outlook", host: "smtp.office365.com", port: 587, secure: false, starttls: true, user: $("#outlookEmail").value.trim(), pass: $("#outlookPass").value, from: $("#outlookEmail").value.trim() };
  if (kind === "gmail") return { kind, provider: "gmail", host: "smtp.gmail.com", port: 465, secure: true, user: $("#gmailEmail").value.trim(), pass: $("#gmailPass").value, from: $("#gmailEmail").value.trim() };
  const sec = $("#customSecure").value;
  return { kind, provider: "custom", host: $("#customHost").value.trim(), port: Number($("#customPort").value || 587), secure: sec === "ssl", starttls: sec === "starttls", user: $("#customUser").value.trim(), pass: $("#customPass").value, from: $("#customFrom").value.trim() || $("#customUser").value.trim() };
}
function consentExplanation(message) {
  const m = String(message || "");
  if (/admin|consent|AADSTS65001|AADSTS90094|approval/i.test(m))
    return "يلزم موافقة مسؤول النظام في جهتك على التطبيق — هذا قرار من إدارة جهتك ولا يمكن تجاوزه. اطلب من مسؤول تقنية المعلومات الموافقة، أو جرّب طريقة كلمة مرور التطبيقات (SMTP) إن كانت مفعّلة. ";
  if (/AADSTS|invalid_grant|interaction_required/i.test(m))
    return "لم تكتمل عملية تسجيل الدخول لدى مايكروسوفت. حاول مرة أخرى، وتأكد من اختيار الحساب الصحيح. ";
  return "";
}
async function refreshMsStatus() {
  const st = await call("msStatus");
  state.ms = st && typeof st === "object" ? st : { connected: false };
  updateConnectionUI();
}
function msAccountLabel() { const a = state.ms.account; if (a && typeof a === "object") return a.email || a.userPrincipalName || a.displayName || ""; return a || state.ms.email || state.ms.userPrincipalName || state.ms.name || ""; }
function updateConnectionUI() {
  const connected = !!state.ms.connected, label = msAccountLabel();
  $("#connDot").className = "dot " + (connected ? "dot-on" : "dot-off");
  $("#connText").textContent = connected ? `Microsoft: ${label || "connected"}` : "Microsoft not connected";
  $("#dashConnStatus").textContent = connected ? "✓ Microsoft connected" : "Not connected yet";
  $("#dashConnDetail").textContent = connected ? label : "Connect in Accounts to send via Microsoft, or use SMTP.";
  const box = $("#msStatusBox");
  box.className = "status-box" + (connected ? " connected" : "");
  box.innerHTML = connected
    ? `<strong>✓ Connected${label ? " as " + esc(label) : ""}</strong><br><span class="muted">You can send via Microsoft (Graph) from the Bulk Email wizard.</span>`
    : `<strong>Not connected</strong><br><span class="muted">Sign in once with Microsoft — no password is typed into AZS Mail.</span>`;
  $("#msLogoutBtn").hidden = !connected;
  $("#msLoginBtn").textContent = connected ? "Sign in with a different Microsoft account" : "Sign in with Microsoft";
  updateBulkAccountHint();
}
function updateBulkAccountHint() {
  const kind = $("#bulkAccount").value, hint = $("#bulkAccountHint");
  if (kind === "outlook-com") hint.textContent = $("#outlookComAccount").value.trim() ? `Outlook Classic: ${$("#outlookComAccount").value.trim()} · بلا Admin وبلا Azure · حد أقصى 30 رسالة/دقيقة.` : "⚠ افحص Outlook Classic في Accounts واختر حساب edf.edu.eg المسجل فيه.";
  else if (kind === "microsoft") hint.textContent = state.ms.connected ? `✓ Connected${msAccountLabel() ? " as " + msAccountLabel() : ""}. Sending is paced to about 30 messages/minute.` : "⚠ Microsoft is not connected yet — go to Accounts. If admin consent blocks it, use Outlook Classic.";
  else {
    const cfg = smtpCfg(kind);
    hint.textContent = cfg.user && cfg.pass ? `SMTP ready: ${cfg.host}:${cfg.port} as ${cfg.user}.` : `Enter your ${kind === "custom" ? "SMTP" : kind} email and app password in Accounts first. Passwords are never saved.`;
  }
}
async function testSmtp(kind, msgEl) {
  const cfg = smtpCfg(kind);
  if (!cfg.host || !cfg.user || !cfg.pass) { msgEl.textContent = "Please fill in the email/username and app password first."; return; }
  msgEl.textContent = "Testing connection…";
  const res = await call("testConnection", cfg);
  msgEl.textContent = res?.ok ? "✓ Connection works — you can send with this account." : `✕ ${(res && res.message) || "Connection failed. Check the app password and settings."}`;
  toast(msgEl.textContent, res?.ok ? "good" : "bad");
}
function useSmtp(kind) {
  const cfg = smtpCfg(kind);
  if (!cfg.user || !cfg.pass) { toast("Enter the email and app password first (Accounts page).", "bad"); return; }
  $("#bulkAccount").value = kind; updateBulkAccountHint(); saveDraft();
  gotoPage("bulk"); gotoStep(2);
  toast(`${kind === "custom" ? "Custom SMTP" : kind[0].toUpperCase() + kind.slice(1)} selected for sending.`, "good");
}

/* ---------- Review & sending ---------- */
function effectivePace() {
  const kind = $("#bulkAccount").value;
  const delay = Math.max(0, Number($("#delayInput").value || 0));
  const paceCap = Math.max(1, Number(state.settings.pacePerMinute || 30));
  const minGap = (kind === "microsoft" || kind === "outlook" || kind === "outlook-com") ? Math.max(2000, 60000 / paceCap) : 60000 / Math.max(paceCap, 60);
  return { delay, gap: Math.max(delay, minGap), paceCap, kind };
}
function renderReview() {
  const s = recipientStats(), a = attachStats(), p = effectivePace();
  const kindLabel = { "outlook-com": `Outlook Classic · ${$("#outlookComAccount").value || "—"}`, microsoft: `Microsoft (Graph)${msAccountLabel() ? " · " + msAccountLabel() : ""}`, outlook: `Outlook SMTP · ${$("#outlookEmail").value || "—"}`, gmail: `Gmail SMTP · ${$("#gmailEmail").value || "—"}`, custom: `Custom SMTP · ${$("#customHost").value || "—"}` }[p.kind];
  $("#revAccount").textContent = kindLabel;
  $("#revValid").textContent = s.valid.length;
  $("#revInvalidDup").textContent = `${s.invalid.length} / ${s.duplicates}`;
  $("#revAttach").textContent = `${a.ready + state.sharedAttachments.length} ready / ${a.missing + a.unknown} missing`;
  $("#revSubject").textContent = $("#subjectInput").value || "(no subject)";
  const etaSec = Math.round((s.valid.length * p.gap) / 1000);
  $("#revEta").textContent = s.valid.length ? `~${etaSec < 60 ? etaSec + " sec" : Math.ceil(etaSec / 60) + " min"} (${Math.round(60000 / p.gap)}/min pace)` : "—";
  const warnings = [];
  if (!s.valid.length) warnings.push("No valid recipients yet — go back to Step 1 and add recipients.");
  if (s.invalid.length) warnings.push(`${s.invalid.length} invalid email(s) will be skipped. Fix them in Step 1 if they matter.`);
  if (a.missing) warnings.push(`${a.missing} personal attachment(s) are missing — those recipients will be skipped. Fix in Step 3.`);
  if (a.unknown) warnings.push(`${a.unknown} attachment(s) have not been validated yet — use “Validate attachments” in Step 1 or 3.`);
  if (!$("#subjectInput").value.trim()) warnings.push("Subject is empty — emails without a subject often land in spam.");
  if (p.kind === "microsoft" && !state.ms.connected) warnings.push("Microsoft is not connected — sign in from Accounts before sending.");
  if ((p.kind === "microsoft" || p.kind === "outlook" || p.kind === "outlook-com") && p.delay < 2000) warnings.push(`Your delay (${p.delay} ms) is faster than the Microsoft/Outlook limit of ~30 messages/minute, so AZS Mail will pace sending to ~30/minute automatically.`);
  if (s.valid.length > 500) warnings.push("Large campaign: check your provider's daily sending limit before starting, or split the list.");
  $("#reviewWarnings").innerHTML = warnings.length ? `<div class="warn-box">⚠ ${warnings.map(esc).join("<br>⚠ ")}</div>` : `<div class="status-box connected"><strong>✓ Everything looks ready.</strong> Send a test to yourself, then press the big Send button.</div>`;
  $("#sendBtn").disabled = state.sending || !s.valid.length;
}
function buildPayload(recipients) {
  const kind = $("#bulkAccount").value, p = effectivePace();
  const subject = $("#subjectInput").value, body = $("#bodyInput").value, isHtml = $("#htmlToggle").checked;
  return {
    via: kind === "microsoft" ? "microsoft-graph" : kind === "outlook-com" ? "outlook-classic-com" : `smtp-${kind}`,
    account: kind === "outlook-com" ? $("#outlookComAccount").value.trim() : kind,
    outlookAccount: kind === "outlook-com" ? $("#outlookComAccount").value.trim() : undefined,
    sharedMailbox: kind === "microsoft" ? ($("#sharedMailbox").value.trim() || undefined) : undefined,
    cfg: (kind === "microsoft" || kind === "outlook-com") ? undefined : smtpCfg(kind),
    subject, body, html: isHtml ? body : undefined, isHtml,
    cc: $("#ccInput").value.trim() || undefined, bcc: $("#bccInput").value.trim() || undefined,
    replyTo: $("#replyToInput").value.trim() || undefined,
    delayMs: p.gap, pacePerMinute: Math.round(60000 / p.gap),
    sharedAttachments: state.sharedAttachments.map((a) => a.path), csvDir: state.csvDir || "", folderFiles: state.folderFiles || [],
    recipients: recipients.map((r) => ({
      email: r.email, name: r.name || "", vars: r.vars || {}, fields: r.vars || {}, company: r.vars?.company || "", city: r.vars?.city || "",
      subject: fillPlaceholders(subject, r),
      body: fillPlaceholders(body, r), html: isHtml ? fillPlaceholders(body, r) : undefined,
      attachment: r.attachment || "", zipPath: r.zipPath || "", zipEntry: r.zipEntry || "",
      attachments: [...(r.attachment ? [r.attachment] : []), ...state.sharedAttachments.map((a) => a.path)],
    })),
  };
}
function logLine(text, cls = "") {
  const el = document.createElement("div"); el.className = "log-line " + cls; el.textContent = text;
  const log = $("#sendLog"); log.appendChild(el); log.scrollTop = log.scrollHeight;
}
async function sendPayload(payload) {
  const kind = $("#bulkAccount").value; return kind === "microsoft" ? call("sendGraph", payload) : kind === "outlook-com" ? call("sendOutlookCom", payload) : call("sendMail", payload);
}
async function sendTest() {
  const email = $("#testEmail").value.trim();
  if (!isEmail(email)) { $("#testSendMsg").textContent = "Enter a valid test email address first."; return; }
  if ($("#bulkAccount").value === "microsoft" && !state.ms.connected) { $("#testSendMsg").textContent = "Connect Microsoft in Accounts first, or choose Outlook Classic."; return; }
  if ($("#bulkAccount").value === "outlook-com" && !isEmail($("#outlookComAccount").value.trim())) { $("#testSendMsg").textContent = "اختر حساب Outlook Classic في Accounts أولاً."; return; }
  $("#testSendBtn").disabled = true; $("#testSendMsg").textContent = "Sending test…";
  const sample = recipientStats().valid[0] || { email, name: state.settings.profileName || "Ahmed Zarea", vars: { name: state.settings.profileName || "Ahmed Zarea", email } };
  const payload = buildPayload([{ ...sample, email }]);
  payload.subject = "[TEST] " + payload.subject; payload.recipients[0].subject = "[TEST] " + payload.recipients[0].subject;
  const res = await sendPayload(payload);
  $("#testSendBtn").disabled = false;
  const ok = res && (res.ok || res.sent > 0);
  $("#testSendMsg").textContent = ok ? `✓ Test sent to ${email} — check your inbox (and spam).${IS_PREVIEW ? " (Preview demo)" : ""}` : `✕ Test failed: ${(res && (res.message || res.results?.[0]?.error)) || "unknown error"}`;
  toast($("#testSendMsg").textContent, ok ? "good" : "bad");
  if (!IS_PREVIEW) refreshHistory();
}
async function sendCampaign() {
  const s = recipientStats();
  if (!s.valid.length) { toast("Add at least one valid recipient first (Step 1).", "bad"); gotoStep(1); return; }
  if (!$("#subjectInput").value.trim() && !(await confirmDialog("Empty subject", "Send with an empty subject? Such emails often land in spam.", "Send anyway"))) return;
  if ($("#bulkAccount").value === "microsoft" && !state.ms.connected) { toast("Connect Microsoft in Accounts first, or choose Outlook Classic.", "bad"); gotoPage("accounts"); return; }
  if ($("#bulkAccount").value === "outlook-com" && !isEmail($("#outlookComAccount").value.trim())) { toast("اختر حساب Outlook Classic في Accounts أولاً.", "bad"); gotoPage("accounts"); return; }
  if (!["microsoft", "outlook-com"].includes($("#bulkAccount").value)) { const cfg = smtpCfg($("#bulkAccount").value); if (!cfg.user || !cfg.pass) { toast("Enter your SMTP email and app password in Accounts first.", "bad"); gotoPage("accounts"); return; } }
  const a = attachStats();
  if (!(await confirmDialog("Send campaign?", `Send to ${s.valid.length} valid recipient(s) via ${$("#bulkAccount").selectedOptions[0].textContent}?${s.invalid.length ? ` ${s.invalid.length} invalid will be skipped.` : ""}${a.missing ? ` ${a.missing} missing attachment(s) — those recipients will be skipped.` : ""}`, "🚀 Send now"))) return;
  state.sending = true; $("#sendBtn").disabled = true; $("#stopBtn").disabled = false;
  $("#sendLog").innerHTML = ""; $("#sendProgressBar").style.width = "0%";
  logLine(`Starting campaign to ${s.valid.length} recipient(s)…`);
  const payload = buildPayload(s.valid);
  const res = await sendPayload(payload);
  state.sending = false; $("#stopBtn").disabled = true; renderReview();
  if (res && typeof res.sent === "number") {
    $("#sendProgressBar").style.width = "100%"; $("#sendProgress").setAttribute("aria-valuenow", "100");
    $("#sendProgressText").textContent = `Done: ${res.sent} sent · ${res.failed || 0} failed${res.cancelled ? " · stopped by you" : ""} of ${res.total ?? s.valid.length}.`;
    logLine($("#sendProgressText").textContent, res.failed ? "log-bad" : "log-ok");
    (res.results || []).filter((r) => !r.ok).slice(0, 20).forEach((r) => logLine(`✕ ${r.email}: ${r.error || "failed"}`, "log-bad"));
    toast(`Campaign finished: ${res.sent} sent, ${res.failed || 0} failed.${IS_PREVIEW ? " (Preview demo — nothing was really sent.)" : ""}`, res.failed ? "" : "good");
    if (!res.cancelled && !res.failed) { call("clearDraft"); $("#draftBanner").hidden = true; }
  } else {
    const msg = consentExplanation(res?.message) + ((res && res.message) || "Sending failed for an unknown reason.");
    $("#sendProgressText").textContent = "Sending failed.";
    logLine("✕ " + msg, "log-bad"); toast(msg, "bad");
  }
  if (!IS_PREVIEW) { await refreshHistory(); }
}
function onSendProgress(ev) {
  if (!ev || !state.unlocked) return;
  const pct = ev.total ? Math.round(((ev.index || 0) / ev.total) * 100) : 0;
  $("#sendProgressBar").style.width = pct + "%"; $("#sendProgress").setAttribute("aria-valuenow", String(pct));
  const eta = ev.etaMs ? ` · ~${Math.ceil(ev.etaMs / 1000)}s left` : "";
  $("#sendProgressText").textContent = `Sending ${ev.index || 0}/${ev.total || "?"} · ${ev.sent || 0} sent · ${ev.failed || 0} failed${eta}`;
  if (ev.email) logLine(`${ev.ok ? "✓" : "✕"} ${ev.email}${ev.ok ? "" : ": " + (ev.error || "failed")}`, ev.ok ? "log-ok" : "log-bad");
}

/* ---------- Search palette (Ctrl+K) ---------- */
let paletteItems = [], paletteIndex = 0;
function paletteData() {
  const items = [];
  for (const [page, [title, sub]] of Object.entries(PAGE_META)) items.push({ label: title, sub, action: () => gotoPage(page) });
  items.push({ label: "New bulk email campaign", sub: "Wizard step 1", action: () => { gotoPage("bulk"); gotoStep(1); } });
  items.push({ label: "Download recipients template", sub: "CSV template", action: downloadTemplate });
  items.push({ label: "Lock now", sub: "Security", action: lockNowUI });
  items.push({ label: "Toggle theme", sub: "Light / dark", action: toggleTheme });
  for (const c of state.contacts) items.push({ label: c.name || c.email, sub: `Contact · ${c.email}`, action: () => useContacts([c]) });
  for (const t of state.templates) items.push({ label: t.name, sub: `Template · ${t.subject || ""}`, action: () => { gotoPage("templates"); } });
  for (const c of state.history.campaigns) items.push({ label: c.subject || "(no subject)", sub: `History · ${fmtDate(c.startedAt)} · ${c.sent || 0} sent`, action: () => gotoPage("history") });
  return items;
}
function renderPalette() {
  const q = $("#paletteInput").value.toLowerCase();
  paletteItems = paletteData().filter((i) => !q || `${i.label} ${i.sub}`.toLowerCase().includes(q)).slice(0, 12);
  paletteIndex = Math.min(paletteIndex, Math.max(0, paletteItems.length - 1));
  $("#paletteResults").innerHTML = paletteItems.length
    ? paletteItems.map((i, n) => `<button type="button" class="palette-item ${n === paletteIndex ? "selected" : ""}" data-palette="${n}" role="option" aria-selected="${n === paletteIndex}"><span>${esc(i.label)}</span><small>${esc(i.sub)}</small></button>`).join("")
    : `<div class="empty-state compact"><strong>No matches</strong><p>Try a page name, contact, template or subject.</p></div>`;
  $$("[data-palette]").forEach((b) => b.addEventListener("click", () => runPalette(Number(b.dataset.palette))));
}
function runPalette(n) { const item = paletteItems[n]; $("#paletteModal").hidden = true; if (item) item.action(); }
function openPalette() { if (!state.unlocked) return; $("#paletteModal").hidden = false; $("#paletteInput").value = ""; paletteIndex = 0; renderPalette(); $("#paletteInput").focus(); }
function downloadTemplate() {
  downloadText("azs-mail-recipients-template.csv",
    "email,name,attachment,course\nahmed@example.com,Ahmed Zarea,C:\\Files\\ahmed-certificate.pdf,Excel Basics\nsara@example.com,Sara Ali,C:\\Files\\sara-certificate.pdf,Excel Basics\n", "text/csv");
  toast("Template downloaded — fill it in Excel, save, then drop it into Step 1.", "good");
}
function toggleTheme() {
  const next = document.documentElement.dataset.theme === "dark" ? "light" : "dark";
  applyTheme(next); state.settings.theme = next; if (state.unlocked) persistSettings({ theme: next });
}
async function lockNowUI() { await call("lockNow"); forceLock("Locked. Enter the activation code or your personal code to continue."); }

/* ---------- Bindings ---------- */

/* ---------- Enterprise routes: no Admin account required ---------- */
function workEmailValue() { return $("#workEmail").value.trim().toLowerCase(); }
function msPayload(extra = {}) {
  const payload = { accountType: $("#msAccountType").value, ...extra };
  const workEmail = workEmailValue();
  if (workEmail) payload.workEmail = workEmail;
  const clientId = $("#enterpriseClientId").value.trim() || state.settings.customClientId;
  const tenant = $("#enterpriseTenant").value.trim() || state.settings.tenant;
  if (clientId) payload.clientId = clientId;
  if (tenant) payload.tenant = tenant;
  if ($("#sharedMailbox").value.trim()) { payload.sharedMailbox = $("#sharedMailbox").value.trim(); payload.includeSharedScope = true; }
  return payload;
}
function showDiagnosis(message, actions = []) {
  const box = $("#routeDiagnosis");
  const labels = { "outlook-com": "استخدام Outlook Classic", "enterprise-setup": "إعداد داخل جهة العمل", "it-package": "حزمة طلب IT", retry: "إعادة المحاولة", "retry-organizations": "إعادة المحاولة بحساب عمل", "shared-mailbox": "صندوق مشترك Send As" };
  box.innerHTML = `<strong>${esc(message)}</strong>` + (actions.length ? `<div class="btn-row">${actions.map((a) => `<button type="button" class="secondary-btn" data-route-action="${esc(a)}">${esc(labels[a] || a)}</button>`).join("")}</div>` : "");
  $$("[data-route-action]", box).forEach((b) => b.addEventListener("click", () => routeAction(b.dataset.routeAction)));
}
function routeAction(action) {
  gotoPage("accounts");
  const target = { "outlook-com": "#outlookComCard", "enterprise-setup": "#enterpriseCard", "it-package": "#itPackageCard", "shared-mailbox": "#fallbackCard" }[action];
  if (action === "retry" || action === "retry-organizations") { $("#msLoginBtn").click(); return; }
  if (target) document.querySelector(target).scrollIntoView({ behavior: "smooth", block: "start" });
  if (action === "outlook-com") detectOutlook();
  if (action === "enterprise-setup") loadEnterpriseGuide();
  if (action === "it-package") prepareItPackage();
}
async function detectOutlook() {
  const msg = $("#outlookComMsg"); msg.textContent = "جارٍ فحص Outlook Classic والحسابات…";
  const res = await call("outlookDetect");
  state.outlookAccounts = res?.accounts || [];
  const sel = $("#outlookComSelect");
  sel.innerHTML = state.outlookAccounts.length
    ? state.outlookAccounts.map((a) => `<option value="${esc(a.email)}">${esc(a.displayName || a.email)} · ${esc(a.email)}</option>`).join("")
    : `<option value="">لم يتم العثور على حسابات</option>`;
  const preferred = state.outlookAccounts.find((a) => /@edf\.edu\.eg$/i.test(a.email || "")) || state.outlookAccounts[0];
  if (preferred?.email) {
    sel.value = preferred.email;
    $("#outlookComAccount").value = preferred.email;
    if (!workEmailValue()) $("#workEmail").value = preferred.email;
    await persistSettings({ outlookComAccount: preferred.email, workEmail: $("#workEmail").value.trim() });
  }
  msg.textContent = res?.message || "تعذر فحص Outlook Classic.";
  showDiagnosis(res?.available && preferred ? `Outlook Classic جاهز والحساب ${preferred.email} مسجل فيه. يمكنك الإرسال بلا Admin وبلا Azure.` : (res?.message || "Outlook Classic غير متاح."), res?.available ? ["outlook-com"] : ["enterprise-setup", "it-package"]);
  updateBulkAccountHint();
  return res;
}
async function testOutlook() {
  const email = $("#outlookComAccount").value.trim();
  if (!isEmail(email)) { $("#outlookComMsg").textContent = "أدخل أو اختر حساب Outlook Classic أولاً."; return; }
  $("#outlookComMsg").textContent = "جارٍ اختبار الحساب دون إرسال…";
  const res = await call("outlookTest", { accountEmail: email });
  $("#outlookComMsg").textContent = res?.message || "تعذر اختبار الحساب.";
  toast($("#outlookComMsg").textContent, res?.ok ? "good" : "bad");
  if (res?.ok) await persistSettings({ outlookComAccount: email, workEmail: workEmailValue() || email });
}
async function loadEnterpriseGuide() {
  const res = await call("enterpriseGuide", { workEmail: workEmailValue() || undefined });
  $("#enterpriseSteps").innerHTML = (res?.steps || []).map((step) => `<li>${esc(step)}</li>`).join("");
  $("#enterpriseLinks").innerHTML = (res?.links || []).map((l) => `<button type="button" class="ghost-btn" data-ext="${esc(l.url)}">${esc(l.label)}</button>`).join("");
  $$("#enterpriseLinks [data-ext]").forEach((b) => b.addEventListener("click", () => call("openExternal", b.dataset.ext)));
  if (res?.warning) $("#enterpriseMsg").textContent = res.warning;
  return res;
}
async function prepareItPackage() {
  const payload = msPayload();
  const res = await call("itConsentPackage", payload);
  if (!res?.ok) { $("#itMsg").textContent = res?.message || "تعذر تجهيز حزمة IT."; return res; }
  state.itPackage = res;
  $("#itPackageText").value = `${res.subject}\n\n${res.arabic}\n\n---\n\n${res.english}`;
  $("#itMsg").textContent = "الحزمة جاهزة. راجعها ثم انسخها أو صدّرها وأرسلها بنفسك إلى IT؛ لن يتم إرسالها تلقائيًا.";
  return res;
}
async function loadFallbackRoutes() {
  const res = await call("fallbackRoutes");
  $("#fallbackList").innerHTML = (res?.routes || []).map((r) => `<div class="list-row"><div><strong>${esc(r.title)}</strong><small>${esc(r.note)}</small></div><span class="pill">${r.needsAdmin ? "يحتاج IT" : "بلا Admin"}</span></div>`).join("");
}
async function diagnoseRoutes() {
  $("#diagnoseMsg").textContent = "جارٍ التشخيص…";
  const outlook = await detectOutlook();
  await loadEnterpriseGuide(); await loadFallbackRoutes();
  if (state.ms.connected) {
    const test = await call("msTestConnection");
    $("#diagnoseMsg").textContent = test?.message || "تعذر اختبار Microsoft Graph.";
    if (!test?.ok) showDiagnosis(test?.message || "Microsoft Graph غير جاهز.", test?.actions || ["outlook-com", "enterprise-setup", "it-package"]);
  } else {
    $("#diagnoseMsg").textContent = outlook?.available ? "Outlook Classic هو المسار الجاهز الآن؛ Microsoft Graph اختياري إذا وافقت الجهة." : "Outlook Classic غير جاهز؛ أكمل الإعداد المؤسسي أو حزمة IT.";
  }
}

function bindUI() {
  // Lock
  $("#unlockBtn").addEventListener("click", tryUnlock);
  $("#unlockCode").addEventListener("keydown", (e) => { if (e.key === "Enter") tryUnlock(); });
  $("#previewEnterBtn").addEventListener("click", () => { if (IS_PREVIEW && api.__previewEnter) { api.__previewEnter(); enterApp(); } });
  $$(".toggle-pass").forEach((b) => b.addEventListener("click", () => {
    const input = document.getElementById(b.dataset.target); if (!input) return;
    input.type = input.type === "password" ? "text" : "password";
    b.textContent = input.type === "password" ? "Show" : "Hide"; input.focus();
  }));
  // Nav / topbar
  $$(".nav-item").forEach((b) => b.addEventListener("click", () => gotoPage(b.dataset.page)));
  document.addEventListener("click", (e) => { const g = e.target.closest("[data-goto]"); if (g) gotoPage(g.dataset.goto); });
  $("#themeBtn").addEventListener("click", toggleTheme);
  $("#globalSearchBtn").addEventListener("click", openPalette);
  $("#notifBtn").addEventListener("click", () => {
    const panel = $("#notifPanel"); panel.hidden = !panel.hidden;
    $("#notifBtn").setAttribute("aria-expanded", String(!panel.hidden));
    if (!panel.hidden) { state.unseenNotifs = 0; renderNotifications(); }
  });
  document.addEventListener("click", (e) => { if (!e.target.closest(".notif-wrap")) $("#notifPanel").hidden = true; });
  $("#notifClearBtn").addEventListener("click", () => { state.notifications = []; state.unseenNotifs = 0; renderNotifications(); });
  $("#sidebarLockBtn").addEventListener("click", lockNowUI);
  $("#dashRefreshBtn").addEventListener("click", async () => { await Promise.all([refreshHistory(), refreshMsStatus()]); toast("Dashboard refreshed from your real local history.", "good"); });
  // Palette + confirm + keyboard
  $("#paletteInput").addEventListener("input", () => { paletteIndex = 0; renderPalette(); });
  $("#paletteInput").addEventListener("keydown", (e) => {
    if (e.key === "ArrowDown") { e.preventDefault(); paletteIndex = Math.min(paletteItems.length - 1, paletteIndex + 1); renderPalette(); }
    if (e.key === "ArrowUp") { e.preventDefault(); paletteIndex = Math.max(0, paletteIndex - 1); renderPalette(); }
    if (e.key === "Enter") runPalette(paletteIndex);
  });
  $("#paletteModal").addEventListener("click", (e) => { if (e.target === e.currentTarget) e.currentTarget.hidden = true; });
  $("#confirmYes").addEventListener("click", () => closeConfirm(true));
  $("#confirmNo").addEventListener("click", () => closeConfirm(false));
  document.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") { e.preventDefault(); openPalette(); }
    if (e.key === "Escape") { $("#paletteModal").hidden = true; $("#notifPanel").hidden = true; if (!$("#confirmModal").hidden) closeConfirm(false); }
  });
  const touch = debounce(() => { if (state.unlocked) call("touchActivity"); }, 30000);
  ["click", "keydown", "input"].forEach((ev) => document.addEventListener(ev, touch, { passive: true }));
  window.addEventListener("resize", debounce(drawChart, 200));

  // Wizard steps & sources
  $$(".wstep").forEach((b) => b.addEventListener("click", () => gotoStep(Number(b.dataset.step))));
  $$("[data-next-step]").forEach((b) => b.addEventListener("click", () => {
    const next = Number(b.dataset.nextStep);
    if (next === 2 && !recipientStats().valid.length) toast("Tip: add at least one valid recipient in Step 1 before sending.", "");
    gotoStep(next);
  }));
  $$(".source-tab").forEach((b) => b.addEventListener("click", () => {
    $$(".source-tab").forEach((x) => { x.classList.toggle("active", x === b); x.setAttribute("aria-selected", String(x === b)); });
    ["file", "paste", "manual"].forEach((s) => { $("#source-" + s).hidden = s !== b.dataset.source; });
  }));
  $("#templateDownloadBtn").addEventListener("click", downloadTemplate);
  $("#importCsvBtn").addEventListener("click", async (e) => {
    e.stopPropagation();
    // Native picker (when available) can also return parsed content; file input is the reliable cross-check.
    $("#csvFileInput").click();
  });
  $("#csvFileInput").addEventListener("change", (e) => { importRecipientFile(e.target.files[0]); e.target.value = ""; });
  $("#pasteParseBtn").addEventListener("click", () => { if (importPastedText($("#pasteText").value, "Pasted recipients")) $("#pasteText").value = ""; });
  $("#manualAddBtn").addEventListener("click", () => {
    const email = $("#manualEmail").value.trim(), name = $("#manualName").value.trim(), attachment = $("#manualAttachment").value.trim();
    if (!email) { toast("Enter an email address first.", "bad"); return; }
    mergeRecipients([{ email, name, vars: { email, name }, attachment, attachStatus: attachment ? "unknown" : "none" }], "Manual entry");
    $("#manualEmail").value = ""; $("#manualName").value = ""; $("#manualAttachment").value = ""; $("#manualEmail").focus();
  });
  $("#manualParseBtn").addEventListener("click", () => { if (importPastedText($("#recipientsText").value, "Typed recipients")) $("#recipientsText").value = ""; });
  $("#applyMappingBtn").addEventListener("click", () => applyMapping("Column matching", true));
  $("#clearRecipientsBtn").addEventListener("click", async () => {
    if (!state.recipients.length) return;
    if (!(await confirmDialog("Clear recipients?", "All recipients in this campaign will be removed. Contacts and history are not affected.", "Clear"))) return;
    state.recipients = []; state.cleanup = { total: 0, duplicates: 0 }; state.headers = []; state.rawRows = [];
    $("#mappingBox").hidden = true; $("#csvInfo").textContent = ""; renderRecipients(); saveDraft();
  });
  $("#validateAttachBtn").addEventListener("click", validateAttachmentsUI);
  $("#validateAttachBtn2").addEventListener("click", validateAttachmentsUI);
  $("#resumeDismissBtn").addEventListener("click", () => { $("#resumeBanner").hidden = true; });

  // Drag & drop: zones + anywhere on the Bulk page
  const wireDrop = (el, handler) => {
    if (!el) return;
    ["dragenter", "dragover"].forEach((ev) => el.addEventListener(ev, (e) => { e.preventDefault(); el.classList.add("drag-over"); }));
    ["dragleave", "drop"].forEach((ev) => el.addEventListener(ev, (e) => { e.preventDefault(); el.classList.remove("drag-over"); }));
    el.addEventListener("drop", (e) => { e.stopPropagation(); handler([...(e.dataTransfer?.files || [])]); });
    el.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); el.querySelector("button")?.click(); } });
    el.addEventListener("click", (e) => { if (e.target === el) el.querySelector("button")?.click(); });
  };
  wireDrop($("#recipientDropzone"), (files) => importRecipientFile(files[0]));
  wireDrop($("#sharedDropzone"), (files) => addSharedFiles(files));
  document.addEventListener("dragover", (e) => e.preventDefault());
  document.addEventListener("drop", (e) => {
    e.preventDefault();
    if (!state.unlocked || $("#page-bulk").hidden) return;
    const files = [...(e.dataTransfer?.files || [])]; if (!files.length) return;
    const first = files[0], name = first.name.toLowerCase();
    if (/\.(csv|xlsx|tsv|txt)$/.test(name)) { gotoStep(1); importRecipientFile(first); }
    else if (name.endsWith(".zip")) { gotoStep(3); matchZipFile(first); }
    else { gotoStep(3); addSharedFiles(files); }
  });

  // Message step
  $("#bulkAccount").addEventListener("change", () => { updateBulkAccountHint(); saveDraft(); });
  ["subjectInput", "bodyInput", "ccInput", "bccInput", "replyToInput", "delayInput"].forEach((id) =>
    document.getElementById(id).addEventListener("input", saveDraft));
  $("#htmlToggle").addEventListener("change", saveDraft);
  $("#previewBtn").addEventListener("click", () => {
    const r = recipientStats().valid[0] || { email: "recipient@example.com", name: "Ahmed Zarea", vars: { name: "Ahmed Zarea", email: "recipient@example.com" } };
    const box = $("#previewBox"); box.hidden = false;
    box.innerHTML = `<div class="pv-subject">${esc(fillPlaceholders($("#subjectInput").value || "(no subject)", r))}</div><div class="muted small">To: ${esc(r.email)}${state.sharedAttachments.length ? " · Shared: " + esc(state.sharedAttachments.map((a) => a.name).join(", ")) : ""}${r.attachment ? " · Personal: " + esc(baseName(r.attachment)) : ""}</div><hr>`;
    const frame = document.createElement("iframe");
    frame.setAttribute("sandbox", ""); frame.style.cssText = "width:100%;min-height:260px;border:0;background:#fff;border-radius:10px";
    frame.srcdoc = $("#htmlToggle").checked ? fillPlaceholders($("#bodyInput").value, r) : `<pre style="white-space:pre-wrap;font-family:inherit">${esc(fillPlaceholders($("#bodyInput").value, r))}</pre>`;
    box.appendChild(frame);
  });

  // Attachments step
  $("#sharedAttachBtn").addEventListener("click", async (e) => {
    e.stopPropagation();
    if (!IS_PREVIEW && api.pickAttachments) {
      const picked = await call("pickAttachments");
      const files = normalizePickedFiles(picked);
      if (files.length) { addSharedFiles(files); return; }
      if (picked && picked.ok === false) { /* fall through to file input */ }
      else if (Array.isArray(picked) || picked?.ok) return; // user cancelled native dialog
    }
    $("#sharedFileInput").click();
  });
  $("#sharedFileInput").addEventListener("change", (e) => { addSharedFiles([...e.target.files]); e.target.value = ""; });
  $("#folderMatchBtn").addEventListener("click", () => $("#folderInput").click());
  $("#folderInput").addEventListener("change", (e) => {
    const files = [...e.target.files].map((f) => ({ name: f.name, path: f.path || f.webkitRelativePath || f.name, size: f.size }));
    if (files.length) { state.folderFiles = files; matchFilesToRecipients(files, `Folder (${files.length} file(s))`); }
    e.target.value = "";
  });
  $("#zipMatchBtn").addEventListener("click", () => $("#zipFileInput").click());
  $("#zipFileInput").addEventListener("change", (e) => { matchZipFile(e.target.files[0]); e.target.value = ""; });

  // Review / send
  $("#reviewRefreshBtn").addEventListener("click", renderReview);
  $("#testSendBtn").addEventListener("click", sendTest);
  $("#sendBtn").addEventListener("click", sendCampaign);
  $("#stopBtn").addEventListener("click", async () => { await call("cancelSend"); logLine("Stopping after the current email…"); toast("Stop requested — sending will halt after the current email."); });
  if (api.onProgress) api.onProgress(onSendProgress);

  // Accounts
  $("#msLoginBtn").addEventListener("click", async () => {
    const btn = $("#msLoginBtn"), msg = $("#msLoginMsg");
    btn.disabled = true; msg.innerHTML = `<span class="spinner"></span> Opening Microsoft sign-in… أكمل تسجيل الدخول في نافذة مايكروسوفت.`;
    const payload = msPayload();
    const res = await call("msLogin", payload);
    btn.disabled = false;
    await refreshMsStatus();
    msg.textContent = state.ms.connected ? `✓ Connected${msAccountLabel() ? " as " + msAccountLabel() : ""}.` : ((res && res.message) || "Sign-in did not complete.");
    if (!state.ms.connected) showDiagnosis(msg.textContent, res?.actions || ["outlook-com", "enterprise-setup", "it-package"]);
    toast(msg.textContent, state.ms.connected ? "good" : "bad");
  });
  $("#msLogoutBtn").addEventListener("click", async () => { await call("msLogout"); await refreshMsStatus(); toast("Signed out of Microsoft."); });
  $("#deviceStartBtn").addEventListener("click", async () => {
    const msg = $("#deviceMsg"); msg.textContent = "Requesting a device code from Microsoft…";
    const payload = msPayload();
    const res = await call("msDeviceStart", payload);
    if (res && res.ok && res.userCode) {
      state.deviceUri = res.verificationUri || "https://microsoft.com/devicelogin";
      $("#deviceCodeText").textContent = res.userCode;
      $("#devicePanel").hidden = false;
      $("#deviceStatus").innerHTML = `<span class="spinner"></span> Waiting for you to finish signing in on Microsoft's page… بانتظار إتمام تسجيل الدخول.`;
      msg.textContent = res.message || "";
    } else { msg.textContent = (res && res.message) || "Could not start device-code sign-in."; showDiagnosis(msg.textContent, res?.actions || ["outlook-com", "enterprise-setup", "it-package"]); }
  });
  $("#deviceCopyBtn").addEventListener("click", async () => {
    try { await navigator.clipboard.writeText($("#deviceCodeText").textContent.trim()); toast("Device code copied ✓", "good"); }
    catch { toast("Copy failed — select the code and copy it manually.", "bad"); }
  });
  $("#deviceOpenBtn").addEventListener("click", () => call("openExternal", state.deviceUri || "https://microsoft.com/devicelogin"));
  $("#deviceCancelBtn").addEventListener("click", async () => { await call("msDeviceCancel"); $("#devicePanel").hidden = true; $("#deviceMsg").textContent = "Device-code sign-in cancelled."; });
  if (api.onMsDevice) api.onMsDevice(async (ev) => {
    if (!ev || !state.unlocked) return;
    const status = $("#deviceStatus");
    if (ev.type === "waiting" || ev.status === "waiting") status.innerHTML = `<span class="spinner"></span> Waiting for you to finish signing in…`;
    else if (ev.type === "success" || ev.status === "success" || ev.ok) {
      $("#devicePanel").hidden = true; await refreshMsStatus();
      $("#deviceMsg").textContent = `✓ Connected${msAccountLabel() ? " as " + msAccountLabel() : ""}.`;
      toast($("#deviceMsg").textContent, "good");
    } else {
      $("#devicePanel").hidden = true;
      $("#deviceMsg").textContent = ev.message || (ev.type === "expired" ? "The device code expired — request a new one." : "Device-code sign-in failed."); showDiagnosis($("#deviceMsg").textContent, ev.actions || ["outlook-com", "enterprise-setup", "it-package"]);
      toast($("#deviceMsg").textContent, "bad");
    }
  });
  $("#outlookTestBtn").addEventListener("click", () => testSmtp("outlook", $("#outlookMsg")));
  $("#gmailTestBtn").addEventListener("click", () => testSmtp("gmail", $("#gmailMsg")));
  $("#customTestBtn").addEventListener("click", () => testSmtp("custom", $("#customMsg")));
  $("#outlookUseBtn").addEventListener("click", () => useSmtp("outlook"));
  $("#gmailUseBtn").addEventListener("click", () => useSmtp("gmail"));
  $("#customUseBtn").addEventListener("click", () => useSmtp("custom"));
  ["outlookEmail", "outlookPass", "gmailEmail", "gmailPass", "customHost", "customUser", "customPass"].forEach((id) =>
    document.getElementById(id).addEventListener("input", updateBulkAccountHint));


  // Enterprise routes
  $("#routeOutlookBtn").addEventListener("click", () => routeAction("outlook-com"));
  $("#routeEnterpriseBtn").addEventListener("click", () => routeAction("enterprise-setup"));
  $("#routeItBtn").addEventListener("click", () => routeAction("it-package"));
  $("#routeFallbackBtn").addEventListener("click", async () => { await loadFallbackRoutes(); routeAction("shared-mailbox"); });
  $("#diagnoseBtn").addEventListener("click", diagnoseRoutes);
  $("#msTestBtn").addEventListener("click", async () => {
    const res = await call("msTestConnection");
    $("#diagnoseMsg").textContent = res?.message || "تعذر اختبار Microsoft Graph.";
    showDiagnosis($("#diagnoseMsg").textContent, res?.ok ? [] : (res?.actions || ["outlook-com", "enterprise-setup", "it-package"]));
  });
  $("#workEmail").addEventListener("change", async () => {
    const email = workEmailValue();
    if (email && !$("#outlookComAccount").value.trim()) $("#outlookComAccount").value = email;
    await persistSettings({ workEmail: email, outlookComAccount: $("#outlookComAccount").value.trim() });
  });
  $("#outlookDetectBtn").addEventListener("click", detectOutlook);
  $("#outlookComTestBtn").addEventListener("click", testOutlook);
  $("#outlookComSelect").addEventListener("change", async (e) => {
    if (e.target.value) { $("#outlookComAccount").value = e.target.value; await persistSettings({ outlookComAccount: e.target.value }); updateBulkAccountHint(); }
  });
  $("#outlookComUseBtn").addEventListener("click", async () => {
    const email = $("#outlookComAccount").value.trim();
    if (!isEmail(email)) { toast("اختر حساب Outlook Classic أولاً.", "bad"); return; }
    await persistSettings({ outlookComAccount: email, workEmail: workEmailValue() || email });
    $("#bulkAccount").value = "outlook-com"; updateBulkAccountHint(); saveDraft(); gotoPage("bulk"); gotoStep(2);
    toast(`Outlook Classic selected: ${email}`, "good");
  });
  $("#enterpriseGuideBtn").addEventListener("click", loadEnterpriseGuide);
  $("#enterpriseSaveBtn").addEventListener("click", async () => {
    await persistSettings({ customClientId: $("#enterpriseClientId").value.trim(), tenant: $("#enterpriseTenant").value.trim(), sharedMailbox: $("#sharedMailbox").value.trim(), workEmail: workEmailValue() });
    $("#setClientId").value = $("#enterpriseClientId").value.trim(); $("#setTenant").value = $("#enterpriseTenant").value.trim();
    $("#enterpriseMsg").textContent = "تم حفظ الإعداد المؤسسي. اضغط اختبار الإعداد لتسجيل الدخول والتحقق دون إرسال.";
  });
  $("#enterpriseTestBtn").addEventListener("click", async () => {
    await persistSettings({ customClientId: $("#enterpriseClientId").value.trim(), tenant: $("#enterpriseTenant").value.trim(), sharedMailbox: $("#sharedMailbox").value.trim(), workEmail: workEmailValue() });
    $("#enterpriseMsg").textContent = "جارٍ فتح تسجيل دخول مايكروسوفت الرسمي…";
    const res = await call("msLogin", msPayload({ accountType: "organizations" }));
    await refreshMsStatus();
    if (state.ms.connected) {
      const test = await call("msTestConnection");
      $("#enterpriseMsg").textContent = test?.message || `✓ Connected as ${msAccountLabel()}`;
      showDiagnosis($("#enterpriseMsg").textContent, []);
    } else {
      $("#enterpriseMsg").textContent = res?.message || "لم يكتمل الإعداد المؤسسي.";
      showDiagnosis($("#enterpriseMsg").textContent, res?.actions || ["outlook-com", "it-package"]);
    }
  });
  $("#itPrepareBtn").addEventListener("click", prepareItPackage);
  $("#itCopyBtn").addEventListener("click", async () => {
    if (!$("#itPackageText").value.trim()) await prepareItPackage();
    try { await navigator.clipboard.writeText($("#itPackageText").value); $("#itMsg").textContent = "تم نسخ حزمة طلب IT ✓"; }
    catch { $("#itMsg").textContent = "تعذر النسخ التلقائي؛ حدّد النص وانسخه يدويًا."; }
  });
  $("#itExportBtn").addEventListener("click", async () => {
    const res = await call("exportItPackage", msPayload());
    $("#itMsg").textContent = res?.ok ? `تم تصدير الحزمة إلى ${res.path}` : (res?.canceled ? "أُلغي التصدير." : (res?.message || "تعذر تصدير الحزمة."));
    if (res?.ok) { state.itPackage = res; $("#itPackageText").value = `${res.subject}\n\n${res.arabic}\n\n---\n\n${res.english}`; }
  });
  $("#itOpenConsentBtn").addEventListener("click", async () => {
    const pkg = state.itPackage || await prepareItPackage();
    if (pkg?.adminConsentUrl) await call("openExternal", pkg.adminConsentUrl);
  });
  loadEnterpriseGuide(); loadFallbackRoutes();

  // Contacts
  $("#contactSearch").addEventListener("input", renderContacts);
  $("#addContactBtn").addEventListener("click", () => {
    const email = $("#contactEmail").value.trim(), name = $("#contactName").value.trim();
    if (!isEmail(email)) { toast("Enter a valid email for the contact.", "bad"); return; }
    if (addContacts([{ name, email }], "Contact")) { $("#contactEmail").value = ""; $("#contactName").value = ""; }
  });
  $("#contactsImportBtn").addEventListener("click", () => $("#contactsFileInput").click());
  $("#contactsFileInput").addEventListener("change", async (e) => {
    const file = e.target.files[0]; e.target.value = ""; if (!file) return;
    try {
      const rows = await readRecipientFile(file);
      const before = { headers: state.headers, rawRows: state.rawRows, recipients: state.recipients, cleanup: state.cleanup };
      // Reuse mapping logic without disturbing the campaign: parse headers manually.
      let headers, data;
      if (looksLikeHeader(rows[0])) { headers = rows[0]; data = rows.slice(1); } else { headers = ["email", "name"]; data = rows; }
      const ei = Math.max(0, headers.findIndex((h) => HEADER_HINTS.email.test(h)));
      const ni = headers.findIndex((h) => HEADER_HINTS.name.test(h));
      addContacts(data.map((r) => ({ email: r[ei], name: ni >= 0 ? r[ni] : "" })), `Imported ${file.name}`);
      Object.assign(state, before);
    } catch (err) { toast(`Could not import contacts: ${err.message}`, "bad"); }
  });
  $("#contactsExportBtn").addEventListener("click", () => {
    if (!state.contacts.length) { toast("No contacts to export yet."); return; }
    const csv = "email,name\n" + state.contacts.map((c) => `"${c.email.replace(/"/g, '""')}","${(c.name || "").replace(/"/g, '""')}"`).join("\n");
    downloadText("azs-mail-contacts.csv", csv, "text/csv"); toast("Contacts exported ✓", "good");
  });
  $("#contactsUseBtn").addEventListener("click", () => useContacts(state.contacts.filter((c) => c.selected)));
  $("#contactsSelectAllBtn").addEventListener("click", () => {
    const q = ($("#contactSearch").value || "").toLowerCase();
    const shown = state.contacts.filter((c) => !q || `${c.name} ${c.email}`.toLowerCase().includes(q));
    const target = !shown.every((c) => c.selected);
    shown.forEach((c) => { c.selected = target; }); saveContacts(); renderContacts();
  });

  // Templates
  $("#tplNewBtn").addEventListener("click", () => {
    state.editingTemplateId = null; $("#tplEditorTitle").textContent = "New template";
    ["tplName", "tplSubject", "tplBody"].forEach((id) => { document.getElementById(id).value = ""; }); $("#tplHtml").checked = false;
  });
  $("#tplSaveBtn").addEventListener("click", () => {
    const name = $("#tplName").value.trim();
    if (!name) { toast("Give the template a name first.", "bad"); return; }
    const data = { name, subject: $("#tplSubject").value, body: $("#tplBody").value, isHtml: $("#tplHtml").checked };
    if (state.editingTemplateId) Object.assign(state.templates.find((t) => String(t.id) === String(state.editingTemplateId)) || {}, data);
    else state.templates.unshift({ id: Date.now().toString(36), ...data });
    saveTemplates(); renderTemplates(); toast(`Template “${name}” saved ✓`, "good");
  });

  // History
  $("#historySearch").addEventListener("input", renderHistory);
  $("#historyFilter").addEventListener("change", renderHistory);
  const exportHistoryUI = async () => {
    const res = await call("exportHistory");
    if (res && res.ok) { toast(`History exported${res.path ? " to " + res.path : ""} ✓`, "good"); return; }
    if (state.history.campaigns.length) { downloadText("azs-mail-history.json", JSON.stringify(state.history, null, 2), "application/json"); toast("History downloaded as JSON ✓", "good"); }
    else toast((res && res.message) || "No history to export yet.");
  };
  const clearHistoryUI = async () => {
    if (!state.history.campaigns.length) { toast("History is already empty."); return; }
    if (!(await confirmDialog("Clear history?", "All campaign history on this device will be deleted. This cannot be undone.", "Clear history"))) return;
    const res = await call("clearHistory");
    if (res && res.ok === false) { toast(res.message || "Could not clear history.", "bad"); return; }
    await refreshHistory(); toast("History cleared.", "good");
  };
  $("#historyExportBtn").addEventListener("click", exportHistoryUI);
  $("#settingsExportBtn").addEventListener("click", exportHistoryUI);
  $("#historyClearBtn").addEventListener("click", clearHistoryUI);
  $("#settingsClearBtn").addEventListener("click", clearHistoryUI);

  // Settings
  $("#settingsSaveBtn").addEventListener("click", async () => {
    const profileName = $("#setProfileName").value.trim() || "Ahmed Zarea";
    const theme = $("#setTheme").value, delayMs = Math.max(0, Number($("#setDelay").value || 2000)), pacePerMinute = Math.min(120, Math.max(1, Number($("#setPace").value || 30)));
    await persistSettings({ profileName, theme, delayMs, pacePerMinute });
    $("#profileNameTop").textContent = profileName; $("#dashGreeting").textContent = `Hello, ${profileName} 👋`;
    $("#delayInput").value = delayMs; applyTheme(theme); saveDraft();
    $("#settingsMsg").textContent = "✓ Settings saved.";
    toast("Settings saved ✓", "good");
  });
  $("#setTheme").addEventListener("change", (e) => applyTheme(e.target.value));
  $("#setAutoLock").addEventListener("change", async (e) => {
    const minutes = Number(e.target.value);
    const res = await call("setAutoLock", { minutes });
    state.settings.autoLockMinutes = minutes; persistSettings({ autoLockMinutes: minutes });
    toast(res?.ok === false ? (res.message || "Could not set auto-lock.") : minutes ? `Auto-lock after ${minutes} minute(s) of inactivity.` : "Auto-lock off.", res?.ok === false ? "bad" : "good");
  });
  $("#lockNowBtn").addEventListener("click", lockNowUI);
  $("#changeCodeBtn").addEventListener("click", async () => {
    const currentCode = $("#curCode").value.trim(), newCode = $("#newCode").value, confirmCode = $("#newCodeConfirm").value, msg = $("#changeCodeMsg");
    if (!currentCode) { msg.textContent = "Enter your current code (activation or personal) first."; return; }
    if (newCode.length < 6) { msg.textContent = "Choose a personal code of at least 6 characters — longer is stronger."; return; }
    if (newCode !== confirmCode) { msg.textContent = "The new code and its confirmation do not match."; return; }
    let res = await call("changeLockCode", { currentCode, newCode, confirmCode });
    if ((!res || !res.ok) && /not configured|no personal|not set/i.test(res?.message || "") && api.setupLock)
      res = await call("setupLock", { code: newCode, confirmCode });
    if (res && res.ok) {
      ["curCode", "newCode", "newCodeConfirm"].forEach((id) => { document.getElementById(id).value = ""; });
      msg.textContent = "✓ Personal lock code saved. The fixed activation code still works as the master / recovery entry.";
      toast("Personal lock code saved ✓", "good");
    } else msg.textContent = (res && res.message) || "Could not save the personal code — check the current code.";
  });
  $("#advancedSaveBtn").addEventListener("click", async () => {
    await persistSettings({ customClientId: $("#setClientId").value.trim(), tenant: $("#setTenant").value.trim() });
    $("#advancedMsg").textContent = $("#setClientId").value.trim() ? "✓ Custom Client ID saved — it will be used for Microsoft sign-in." : "✓ Using the built-in Microsoft app registration.";
    toast("Advanced settings saved ✓", "good");
  });
}
function normalizePickedFiles(picked) {
  if (!picked) return [];
  const list = Array.isArray(picked) ? picked : picked.files || picked.filePaths || picked.paths || [];
  return list.map((f) => typeof f === "string" ? { name: baseName(f), path: f } : { name: f.name || baseName(f.path || ""), path: f.path || f.name, size: f.size }).filter((f) => f.path);
}

/* ---------- Init: lock first, nothing fetched/rendered before unlock ---------- */
(function init() {
  try { const t = localStorage.getItem("azs.theme"); if (t) document.documentElement.dataset.theme = t; } catch {}
  bindUI();
  renderNotifications();
  const params = new URLSearchParams(location.search);
  refreshLockStatus().then((st) => {
    if (state.unlocked) return;
    showLockView(); updateLockFeedback(st);
    // Browser-preview screenshot helpers (mock only; impossible in Electron).
    if (IS_PREVIEW && params.get("preview")) {
      const target = params.get("preview");
      if (target === "dashboard" || target === "wizard") {
        api.__previewEnter();
        enterApp().then(() => { if (target === "wizard") { gotoPage("bulk"); gotoStep(1); } });
      }
    }
  });
})();

/* ---------- Preview-only synthetic test hooks (absent in Electron) ---------- */
if (IS_PREVIEW) {
  const crcTable = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
  const crc32 = (bytes) => { let c = 0xFFFFFFFF; for (const b of bytes) c = crcTable[(c ^ b) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  const makeZip = (files) => { // stored (uncompressed) ZIP, for synthetic tests
    const enc = new TextEncoder(); const chunks = [], central = []; let offset = 0;
    for (const [name, text] of Object.entries(files)) {
      const nameB = enc.encode(name), data = enc.encode(text), crc = crc32(data);
      const local = new DataView(new ArrayBuffer(30));
      local.setUint32(0, 0x04034b50, true); local.setUint16(4, 20, true); local.setUint32(14, crc, true);
      local.setUint32(18, data.length, true); local.setUint32(22, data.length, true); local.setUint16(26, nameB.length, true);
      chunks.push(new Uint8Array(local.buffer), nameB, data);
      const cen = new DataView(new ArrayBuffer(46));
      cen.setUint32(0, 0x02014b50, true); cen.setUint16(4, 20, true); cen.setUint16(6, 20, true);
      cen.setUint32(16, crc, true); cen.setUint32(20, data.length, true); cen.setUint32(24, data.length, true);
      cen.setUint16(28, nameB.length, true); cen.setUint32(42, offset, true);
      central.push(new Uint8Array(cen.buffer), nameB);
      offset += 30 + nameB.length + data.length;
    }
    const centralSize = central.reduce((a, c) => a + c.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, Object.keys(files).length, true); end.setUint16(10, Object.keys(files).length, true);
    end.setUint32(12, centralSize, true); end.setUint32(16, offset, true);
    return new Blob([...chunks, ...central, new Uint8Array(end.buffer)], { type: "application/zip" });
  };
  window.__azsPreviewTest = {
    state, gotoPage, gotoStep, importRecipientFile, importPastedText, matchZipFile, matchFilesToRecipients, addSharedFiles,
    recipientStats, attachStats, renderReview,
    async syntheticXlsx() {
      const sheet = `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
        <row r="1"><c r="A1" t="inlineStr"><is><t>email</t></is></c><c r="B1" t="inlineStr"><is><t>name</t></is></c><c r="C1" t="inlineStr"><is><t>attachment</t></is></c></row>
        <row r="2"><c r="A2" t="inlineStr"><is><t>xlsx.user@example.com</t></is></c><c r="B2" t="inlineStr"><is><t>Xlsx User</t></is></c><c r="C2" t="inlineStr"><is><t>xlsx.user.pdf</t></is></c></row>
        <row r="3"><c r="A3" t="inlineStr"><is><t>bad-email</t></is></c><c r="B3" t="inlineStr"><is><t>Bad Row</t></is></c><c r="C3" t="inlineStr"><is><t></t></is></c></row>
        </sheetData></worksheet>`;
      const blob = makeZip({ "xl/workbook.xml": `<?xml version="1.0"?><workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        "xl/_rels/workbook.xml.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>`,
        "xl/worksheets/sheet1.xml": sheet });
      return new File([blob], "synthetic.xlsx");
    },
    syntheticZip() {
      const blob = makeZip({ "xlsx.user.pdf": "synthetic pdf", "sara@example.com.pdf": "synthetic pdf 2", "unrelated.txt": "x" });
      return new File([blob], "synthetic-attachments.zip");
    },
  };
}
