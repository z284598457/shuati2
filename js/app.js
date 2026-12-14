import { kv } from './db.js';
import { parseText, parseCSV, parseJSON, rowsToQuestions, normalizeQuestion, TYPE_NAMES, TYPE_ORDER, LETTERS } from './parser.js';

const APP_VERSION = '1.0.0';
const XLSX_URL = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';

/* ============ 工具函数 ============ */
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const view = $('#view');
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
function md(s) {
  let h = esc(s);
  h = h.replace(/!\[([^\]]*)\]\(([^)\s]+)\)/g, (m, alt, url) =>
    /^(https?:|data:image\/|\.{0,2}\/|[\w-]+\/)/i.test(url) ? `<img src="${url}" alt="${alt}" loading="lazy">` : m);
  h = h.replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/`([^`]+)`/g, '<code>$1</code>');
  return h.replace(/\n/g, '<br>');
}
const plain = (s) => String(s ?? '').replace(/!\[[^\]]*\]\([^)]*\)/g, '[图片]').replace(/\s+/g, ' ');
const pad = (n) => String(n).padStart(2, '0');
const dayKey = (d = new Date()) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const shuffle = (a) => { a = [...a]; for (let i = a.length - 1; i > 0; i--) { const j = (Math.random() * (i + 1)) | 0; [a[i], a[j]] = [a[j], a[i]]; } return a; };
const fmtDur = (s) => { s = Math.max(0, Math.round(s)); const h = (s / 3600) | 0, m = ((s % 3600) / 60) | 0, x = s % 60; return h ? `${h}:${pad(m)}:${pad(x)}` : `${pad(m)}:${pad(x)}`; };
const fmtTime = (s) => (s < 60 ? `${Math.round(s)}秒` : s < 3600 ? `${Math.round(s / 60)}分钟` : `${(s / 3600).toFixed(1)}小时`);
const fmtDate = (t) => { const d = new Date(t); return `${d.getMonth() + 1}月${d.getDate()}日 ${pad(d.getHours())}:${pad(d.getMinutes())}`; };
const pct = (a, b) => (b ? Math.round((a * 100) / b) : 0);
function debounce(fn, ms) {
  let t = null;
  const d = () => { clearTimeout(t); t = setTimeout(() => { t = null; fn(); }, ms); };
  d.flush = () => { if (t) { clearTimeout(t); t = null; fn(); } };
  return d;
}
function saveFile(name, content, type = 'application/json') {
  const blob = content instanceof Blob ? content : new Blob([content], { type });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}
async function readText(file) {
  const buf = await file.arrayBuffer();
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); }
  catch { return new TextDecoder('gbk').decode(buf); } // 兼容 Windows Excel 导出的 GBK CSV
}
let xlsxP = null;
function loadXLSX() {
  if (window.XLSX) return Promise.resolve(window.XLSX);
  if (!xlsxP) xlsxP = new Promise((res, rej) => {
    const s = document.createElement('script');
    s.src = XLSX_URL;
    s.onload = () => res(window.XLSX);
    s.onerror = () => { xlsxP = null; rej(new Error('Excel 组件加载失败，请检查网络')); };
    document.head.appendChild(s);
  });
  return xlsxP;
}

/* ============ 图标 ============ */
const I = {
  home: '<path d="M3 10.5 12 3l9 7.5"/><path d="M5 9.5V21h14V9.5"/><path d="M9.5 21v-6h5v6"/>',
  book: '<path d="M4 19.5V5a2 2 0 0 1 2-2h14v18H6.5A2.5 2.5 0 0 1 4 18.5"/><path d="M4 18.5A2.5 2.5 0 0 1 6.5 16H20"/>',
  chart: '<path d="M3 21h18"/><rect x="5" y="11" width="3" height="7" rx="1"/><rect x="10.5" y="6" width="3" height="12" rx="1"/><rect x="16" y="13" width="3" height="5" rx="1"/>',
  user: '<circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/>',
  back: '<path d="m15 18-6-6 6-6"/>',
  chev: '<path d="m9 6 6 6-6 6"/>',
  star: '<path d="m12 3 2.8 5.7 6.2.9-4.5 4.4 1.1 6.2L12 17.3l-5.6 2.9 1.1-6.2L3 9.6l6.2-.9z"/>',
  grid: '<rect x="3" y="3" width="7" height="7" rx="1.5"/><rect x="14" y="3" width="7" height="7" rx="1.5"/><rect x="3" y="14" width="7" height="7" rx="1.5"/><rect x="14" y="14" width="7" height="7" rx="1.5"/>',
  list: '<path d="M9 6h12M9 12h12M9 18h12"/><circle cx="4" cy="6" r="1"/><circle cx="4" cy="12" r="1"/><circle cx="4" cy="18" r="1"/>',
  shuffle: '<path d="M16 3h5v5"/><path d="M4 20 21 3"/><path d="M21 16v5h-5"/><path d="m15 15 6 6"/><path d="M4 4l5 5"/>',
  folder: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
  layers: '<path d="m12 3 9 5-9 5-9-5z"/><path d="m3 13 9 5 9-5"/>',
  xcircle: '<circle cx="12" cy="12" r="9"/><path d="m15 9-6 6M9 9l6 6"/>',
  circle: '<circle cx="12" cy="12" r="9" stroke-dasharray="3.5 3"/>',
  refresh: '<path d="M21 12a9 9 0 1 1-3-6.7L21 8"/><path d="M21 3v5h-5"/>',
  eye: '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/>',
  clock: '<circle cx="12" cy="13" r="8"/><path d="M12 9v4l2.5 2.5M9 2h6"/>',
  note: '<path d="M4 4h16v12l-4 4H4z"/><path d="M16 20v-4h4M8 9h8M8 13h5"/>',
  search: '<circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  more: '<circle cx="5" cy="12" r="1.4"/><circle cx="12" cy="12" r="1.4"/><circle cx="19" cy="12" r="1.4"/>',
  edit: '<path d="M4 20h4L19 9l-4-4L4 16z"/><path d="m13.5 6.5 4 4"/>',
  trash: '<path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/>',
  check: '<path d="m5 12.5 4.5 4.5L19 7.5"/>',
  x: '<path d="M6 6l12 12M18 6 6 18"/>',
  upload: '<path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 16v4h16v-4"/>',
  download: '<path d="M12 4v12M7 11l5 5 5-5"/><path d="M4 16v4h16v-4"/>',
  fire: '<path d="M12 3c1 4 5 5.5 5 10a5 5 0 0 1-10 0c0-2 1-3.5 2-4.5.3 1.5 1 2.5 2 2.5 0-3-1-5 1-8z"/>',
  file: '<path d="M14 3H6a1 1 0 0 0-1 1v16a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V8z"/><path d="M14 3v5h5"/>',
  text: '<path d="M4 6h16M4 12h16M4 18h10"/>',
  globe: '<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a14 14 0 0 1 0 18M12 3a14 14 0 0 0 0 18"/>',
  trophy: '<path d="M8 21h8M12 17v4M7 4h10v5a5 5 0 0 1-10 0z"/><path d="M7 6H4v2a3 3 0 0 0 3 3M17 6h3v2a3 3 0 0 1-3 3"/>',
  help: '<circle cx="12" cy="12" r="9"/><path d="M9.5 9.5a2.5 2.5 0 1 1 3.5 2.3c-.6.3-1 .9-1 1.6V14M12 17.5v.01"/>',
};
const icon = (n, cls = '') => `<svg class="ic ${cls}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${I[n] || ''}</svg>`;

/* ============ 状态 & 持久化 ============ */
const DEFAULTS = {
  theme: 'auto', fontSize: 17, autoNext: true, autoNextDelay: 700, shuffleOptions: false,
  vibrate: true, sound: false, dailyGoal: 50, wrongRemove: 3,
  examCount: 50, examMinutes: 60, examMultiPartial: true,
};
const S = {
  banks: [], bankId: null, qs: [], qmap: new Map(), rec: {}, settings: { ...DEFAULTS },
  daily: {}, exams: [], session: null, resume: null, builtins: null, route: '', lastHash: '',
  installEvt: null, listLimit: 100, listType: '', listIds: [], listKind: '', importTab: 'file', pending: null,
  editing: null, qShownAt: Date.now(), lastQid: null, frozen: false, cleanup: null,
};
const put = (k, v) => (S.frozen ? Promise.resolve() : kv.set(k, v));
const saveRec = debounce(() => { if (S.bankId) put('rec:' + S.bankId, S.rec); }, 400);
const saveDaily = debounce(() => put('daily', S.daily), 800);
const saveBanks = debounce(() => put('banks', S.banks), 300);
const saveSessionD = debounce(() => { if (S.frozen) return; S.resume ? kv.set('session', S.resume) : kv.del('session'); }, 300);
function saveSession() { const s = S.session; if (s && !s.readonly) { S.resume = s; saveSessionD(); } }
function clearResume() { S.resume = null; saveSessionD(); }
function flushAll() { saveRec.flush(); saveDaily.flush(); saveBanks.flush(); saveSessionD.flush(); }
const curBank = () => S.banks.find((b) => b.id === S.bankId);
const curQ = () => S.qmap.get(S.session.qids[S.session.idx]);
const today = () => { const k = dayKey(); return S.daily[k] || (S.daily[k] = { n: 0, c: 0, t: 0 }); };

async function selectBank(id) {
  saveRec.flush();
  const b = S.banks.find((x) => x.id === id);
  if (!b) { S.bankId = null; S.qs = []; S.qmap = new Map(); S.rec = {}; return; }
  S.bankId = id;
  S.qs = (await kv.get('bank:' + id)) || [];
  S.qmap = new Map(S.qs.map((q) => [q.id, q]));
  S.rec = (await kv.get('rec:' + id)) || {};
  put('currentBank', id);
}
function setQs(qs) {
  S.qs = qs;
  S.qmap = new Map(qs.map((q) => [q.id, q]));
  const b = curBank();
  if (b) { b.count = qs.length; b.updatedAt = Date.now(); saveBanks(); }
  return put('bank:' + S.bankId, qs);
}
function dedupe(qs, existing = new Set()) {
  const seen = new Set(existing), out = [];
  let dup = 0;
  for (const q of qs) {
    if (seen.has(q.id)) { dup++; continue; }
    seen.add(q.id); out.push(q);
  }
  return { list: out, dup };
}
async function addBank({ name, desc = '', questions, src = '' }) {
  const id = 'b' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  const { list, dup } = dedupe(questions);
  await kv.set('bank:' + id, list);
  S.banks.push({ id, name: name || '未命名题库', desc, count: list.length, src, createdAt: Date.now(), updatedAt: Date.now(), seqIdx: 0 });
  await kv.set('banks', S.banks);
  return { id, count: list.length, dup };
}
async function appendToBank(id, questions) {
  const old = id === S.bankId ? S.qs : (await kv.get('bank:' + id)) || [];
  const { list, dup } = dedupe(questions, new Set(old.map((q) => q.id)));
  const merged = old.concat(list);
  if (id === S.bankId) await setQs(merged);
  else {
    await kv.set('bank:' + id, merged);
    const b = S.banks.find((x) => x.id === id);
    b.count = merged.length; b.updatedAt = Date.now(); saveBanks();
  }
  return { count: list.length, dup };
}

/* ============ UI 基础组件 ============ */
function toast(msg, opt = {}) {
  const el = document.createElement('div');
  el.className = 'toast';
  el.innerHTML = `<span>${esc(msg)}</span>${opt.action ? `<button>${esc(opt.action)}</button>` : ''}`;
  if (opt.action) el.querySelector('button').onclick = () => { opt.onAction(); el.remove(); };
  $('#toast-root').appendChild(el);
  requestAnimationFrame(() => el.classList.add('show'));
  setTimeout(() => { el.classList.remove('show'); setTimeout(() => el.remove(), 300); }, opt.duration || 2200);
}
function openSheet(html, { onClose } = {}) {
  const root = $('#sheet-root');
  if (root.classList.contains('open') && S.sheetOnClose) { const f = S.sheetOnClose; S.sheetOnClose = null; f(); }
  root.innerHTML = `<div class="sheet-mask" data-act="closeSheet"></div><div class="sheet" role="dialog" aria-modal="true"><div class="sheet-handle"></div>${html}</div>`;
  root.classList.add('open');
  S.sheetOnClose = onClose || null;
  return root.querySelector('.sheet');
}
function closeSheet() {
  const root = $('#sheet-root');
  if (!root.classList.contains('open')) return;
  root.classList.remove('open');
  root.innerHTML = '';
  const f = S.sheetOnClose; S.sheetOnClose = null;
  if (f) f();
}
function confirmBox(msg, { ok = '确定', danger = false, title = '提示' } = {}) {
  return new Promise((res) => {
    openSheet(`<h3>${esc(title)}</h3><p class="muted">${esc(msg)}</p>
      <div class="btn-row"><button class="btn" data-act="sheetNo">取消</button><button class="btn ${danger ? 'danger' : 'primary'}" data-act="sheetYes">${esc(ok)}</button></div>`,
    { onClose: () => res(false) });
    S.sheetYes = () => { S.sheetOnClose = null; closeSheet(); res(true); };
  });
}
function promptBox(title, value = '', { placeholder = '', multiline = false, ok = '保存' } = {}) {
  return new Promise((res) => {
    const sh = openSheet(`<h3>${esc(title)}</h3>
      ${multiline ? `<textarea id="prompt-in" class="inp" rows="5" placeholder="${esc(placeholder)}">${esc(value)}</textarea>` : `<input id="prompt-in" class="inp" value="${esc(value)}" placeholder="${esc(placeholder)}">`}
      <div class="btn-row"><button class="btn" data-act="sheetNo">取消</button><button class="btn primary" data-act="sheetYes">${esc(ok)}</button></div>`,
    { onClose: () => res(null) });
    const inp = $('#prompt-in', sh);
    setTimeout(() => inp.focus(), 250);
    S.sheetYes = () => { const v = inp.value; S.sheetOnClose = null; closeSheet(); res(v); };
  });
}
const head = (title, back = '#/home', right = '') =>
  `<header class="topbar">${back ? `<button class="icon-btn" data-act="go" data-to="${back}" aria-label="返回">${icon('back')}</button>` : '<span class="icon-ph"></span>'}
   <div class="topbar-title">${esc(title)}</div>${right || '<span class="icon-ph"></span>'}</header>`;
const empty = (msg, extra = '') => `<div class="empty">${icon('book', 'big')}<p>${esc(msg)}</p>${extra}</div>`;
function go(h) { if (location.hash === h) route(); else location.hash = h; }

/* ============ 答题逻辑 ============ */
const normFill = (s) => String(s ?? '').trim().toLowerCase().replace(/[\s　]+/g, '').replace(/[，。；：！？“”‘’、（）]/g, '').replace(/[,;:!?"'()]+$/g, '');
function check(q, v) {
  if (v == null) return false;
  switch (q.type) {
    case 'single': case 'multi': case 'judge': return v === q.answer;
    case 'fill': return Array.isArray(v) && q.answer.every((ans, i) => ans.split('|').some((alt) => normFill(alt) === normFill(v[i])));
    default: return false;
  }
}
const multiPartial = (q, v) => (v && v.length < q.answer.length && [...v].every((c) => q.answer.includes(c)) ? 0.5 : 0);
const isAnswered = (a) => !!a && a.v != null && (Array.isArray(a.v) ? a.v.some((x) => String(x ?? '').trim()) : a.v !== '');

function fmtAns(q, v, s) {
  if (v == null || v === '' || (Array.isArray(v) && !v.some((x) => String(x ?? '').trim()))) return '未作答';
  if (q.type === 'single' || q.type === 'multi') {
    const order = s?.opt?.[q.id];
    return [...v].map((L) => (order ? LETTERS[order.indexOf(LETTERS.indexOf(L))] : L)).sort().join('');
  }
  if (q.type === 'judge') return v ? '正确' : '错误';
  if (q.type === 'fill') return v.map((x) => esc(String(x ?? '').split('|').join(' / ')) || '—').join('；');
  return md(v);
}

let actx;
function beep(ok) {
  try {
    actx = actx || new (window.AudioContext || window.webkitAudioContext)();
    const o = actx.createOscillator(), g = actx.createGain(), t = actx.currentTime;
    o.connect(g); g.connect(actx.destination);
    o.frequency.setValueAtTime(ok ? 660 : 220, t);
    if (ok) o.frequency.setValueAtTime(880, t + 0.08);
    g.gain.setValueAtTime(0.0001, t);
    g.gain.exponentialRampToValueAtTime(0.15, t + 0.01);
    g.gain.exponentialRampToValueAtTime(0.0001, t + 0.25);
    o.start(t); o.stop(t + 0.26);
  } catch { /* ignore */ }
}
function feedback(ok) {
  if (S.settings.vibrate && navigator.vibrate) navigator.vibrate(ok ? 12 : [30, 50, 30]);
  if (S.settings.sound) beep(ok);
}

function record(q, ok, silent = false) {
  const r = S.rec[q.id] || (S.rec[q.id] = {});
  const now = Date.now();
  r.a = (r.a || 0) + 1; r.l = now; r.r = ok ? 1 : 0;
  if (ok) {
    r.c = (r.c || 0) + 1; r.s = (r.s || 0) + 1;
    const th = S.settings.wrongRemove;
    if (r.wb && th > 0 && r.s >= th) { r.wb = false; if (!silent) toast(`连续答对 ${th} 次，已移出错题本`); }
  } else { r.w = (r.w || 0) + 1; r.s = 0; r.wb = true; }
  // 间隔重复（简化版 SM-2）
  r.e = r.e || 2.5;
  if (ok) { r.i = !r.i ? 1 : r.i < 3 ? 3 : Math.round(r.i * r.e); r.e = Math.min(3, r.e + 0.1); r.d = now + r.i * 864e5; }
  else { r.i = 0; r.e = Math.max(1.3, r.e - 0.2); r.d = now + 10 * 60e3; }
  const D = today();
  D.n++; if (ok) D.c++;
  if (!silent && D.n === S.settings.dailyGoal) setTimeout(() => toast(`🎉 今日目标 ${D.n} 题已完成！`), 400);
  saveRec(); saveDaily();
}

function startSession({ mode, title, qids, memorize = false, exam = null, startIdx = 0, readonly = false, ans = null, opt = null }) {
  if (!qids.length) { toast('没有可练习的题目'); return; }
  const s = {
    id: Date.now().toString(36), bankId: S.bankId, mode, title, qids,
    idx: Math.max(0, Math.min(startIdx, qids.length - 1)), ans: ans || {}, memorize, exam, readonly,
    startedAt: Date.now(), opt: opt || {}, returnTo: location.hash.startsWith('#/quiz') ? (S.session?.returnTo || '#/home') : (location.hash || '#/home'),
  };
  if (!opt && S.settings.shuffleOptions && !readonly) {
    for (const id of qids) {
      const q = S.qmap.get(id);
      if (q && (q.type === 'single' || q.type === 'multi')) s.opt[id] = shuffle(q.options.map((_, i) => i));
    }
  }
  closeSheet();
  S.session = s; S.lastQid = null;
  saveSession();
  go('#/quiz');
}

function answer(q, v) {
  const s = S.session;
  const ok = check(q, v);
  s.ans[q.id] = { v, ok, done: true };
  today().t += Math.min(300, (Date.now() - S.qShownAt) / 1000);
  record(q, ok);
  feedback(ok);
  renderQuiz();
  saveSession();
  if (ok && S.settings.autoNext && s.idx < s.qids.length - 1) {
    const id = q.id;
    clearTimeout(S.autoT);
    S.autoT = setTimeout(() => { if (S.route === 'quiz' && S.session === s && curQ()?.id === id) nextQ(); }, S.settings.autoNextDelay);
  }
}
function nextQ() {
  const s = S.session;
  if (!s) return;
  if (s.idx < s.qids.length - 1) { s.idx++; afterNav(); }
  else if (!s.exam) A.finishSession();
}
function prevQ() { const s = S.session; if (s && s.idx > 0) { s.idx--; afterNav(); } }
function afterNav() {
  const s = S.session;
  clearTimeout(S.autoT);
  if (s.mode === 'seq') { const b = curBank(); if (b) { b.seqIdx = s.idx; saveBanks(); } }
  if (s.mode === 'memo') { const b = curBank(); if (b) { b.memoIdx = s.idx; saveBanks(); } }
  renderQuiz();
  saveSession();
  window.scrollTo(0, 0);
}

/* ============ 视图：答题 ============ */
function vQuiz() {
  if (!S.session && S.resume && S.resume.bankId === S.bankId) S.session = S.resume;
  const s = S.session;
  if (!s) return go('#/home');
  s.qids = s.qids.filter((id) => S.qmap.has(id));
  if (!s.qids.length) { S.session = null; clearResume(); return go('#/home'); }
  s.idx = Math.min(s.idx, s.qids.length - 1);
  renderQuiz();
  const tick = () => {
    const ss = S.session;
    if (!ss || S.route !== 'quiz') return;
    const el = $('#timer');
    if (ss.exam) {
      if (ss.exam.endAt) {
        const left = (ss.exam.endAt - Date.now()) / 1000;
        if (el) { el.textContent = fmtDur(left); el.classList.toggle('warn', left < 300); }
        if (left <= 0) submitExam(true);
      } else if (el) el.textContent = fmtDur((Date.now() - ss.startedAt) / 1000);
    }
  };
  tick();
  const t = setInterval(tick, 1000);
  S.cleanup = () => { clearInterval(t); clearTimeout(S.autoT); };
}

function renderQuiz() {
  const s = S.session;
  const q = curQ();
  if (!q) return;
  if (S.lastQid !== q.id) { S.lastQid = q.id; S.qShownAt = Date.now(); }
  const total = s.qids.length, last = s.idx === total - 1;
  const a = s.ans[q.id];
  const r = S.rec[q.id] || {};
  const examLive = !!s.exam;
  const reveal = !examLive && (s.memorize || s.readonly || !!a?.done || !!a?.shown);

  let primary;
  if (examLive) primary = last ? `<button class="primary" data-act="submitExam">交卷</button>` : `<button class="primary" data-act="nextQ">下一题</button>`;
  else if (!reveal && (q.type === 'multi' || q.type === 'fill')) primary = `<button class="primary" data-act="submitQ">提交</button>`;
  else if (!reveal && q.type === 'short') primary = `<button class="primary" data-act="submitQ">看答案</button>`;
  else primary = last ? `<button class="primary" data-act="finishSession">完成</button>` : `<button class="primary" data-act="nextQ">下一题</button>`;

  view.innerHTML = `
  <header class="topbar">
    <button class="icon-btn" data-act="quizBack" aria-label="返回">${icon('back')}</button>
    <div class="topbar-title">${esc(s.title)}</div>
    ${examLive ? `<span class="timer" id="timer">--:--</span>`
      : s.readonly ? '<span class="icon-ph"></span>'
      : `<button class="icon-btn ${s.memorize ? 'on' : ''}" data-act="toggleMemorize" aria-label="背题模式">${icon('eye')}</button>`}
  </header>
  <div class="qprogress"><i style="width:${((s.idx + 1) * 100) / total}%"></i></div>
  <section class="qwrap">
    <div class="qmeta"><span class="badge t-${q.type}">${TYPE_NAMES[q.type]}</span>${q.chapter ? `<span class="chip">${esc(q.chapter)}</span>` : ''}${s.memorize ? '<span class="chip pri">背题</span>' : ''}<span class="qnum"><b>${s.idx + 1}</b> / ${total}</span></div>
    <div class="stem">${md(q.stem)}</div>
    ${answerArea(q, s, a, reveal)}
    ${reveal ? explainBox(q, a, r, s) : ''}
    ${r.n ? `<div class="note-box" data-act="editNote"><b>${icon('note')} 我的笔记</b><div>${md(r.n)}</div></div>` : ''}
  </section>
  <footer class="qbar">
    <button data-act="prevQ" ${s.idx === 0 ? 'disabled' : ''}>${icon('back')}<span>上一题</span></button>
    <button data-act="toggleFav" class="${r.f ? 'on' : ''}">${icon('star')}<span>${r.f ? '已收藏' : '收藏'}</span></button>
    <button data-act="editNote">${icon('note')}<span>笔记</span></button>
    <button data-act="openCard">${icon('grid')}<span>答题卡</span></button>
    ${primary}
  </footer>`;
}

function answerArea(q, s, a, reveal) {
  const v = a?.v;
  if (q.type === 'single' || q.type === 'multi') {
    const order = s.opt[q.id] || q.options.map((_, i) => i);
    const answered = a && (a.done || s.readonly);
    return `<div class="options ${q.type}">${order.map((oi, di) => {
      const L = LETTERS[oi];
      const sel = typeof v === 'string' && v.includes(L);
      const isAns = q.answer.includes(L);
      let cls = '';
      if (reveal) {
        if (isAns) cls = !answered || sel ? 'right' : 'missed';
        else if (sel) cls = 'wrong';
      } else if (sel) cls = 'sel';
      return `<button class="opt ${cls}" data-act="pick" data-v="${L}" ${reveal ? 'disabled' : ''}><span class="opt-l">${LETTERS[di]}</span><span class="opt-t">${md(q.options[oi])}</span></button>`;
    }).join('')}</div>${q.type === 'multi' && !reveal ? `<p class="hint">多选题：选择全部正确选项后点击“${s.exam ? '下一题' : '提交'}”</p>` : ''}`;
  }
  if (q.type === 'judge') {
    const answered = a && (a.done || s.readonly);
    return `<div class="options judge">${[[true, '正确', 'check'], [false, '错误', 'x']].map(([val, label, ic]) => {
      const sel = v === val;
      let cls = '';
      if (reveal) { if (q.answer === val) cls = !answered || sel ? 'right' : 'missed'; else if (sel) cls = 'wrong'; }
      else if (sel) cls = 'sel';
      return `<button class="opt ${cls}" data-act="pick" data-v="${val ? 1 : 0}" ${reveal ? 'disabled' : ''}><span class="opt-l">${icon(ic)}</span><span class="opt-t">${label}</span></button>`;
    }).join('')}</div>`;
  }
  if (q.type === 'fill') {
    const n = Math.max(1, q.answer.length);
    return `<div class="fills">${Array.from({ length: n }, (_, i) => {
      let cls = '';
      if (reveal && a && (a.done || s.readonly)) {
        const okI = (q.answer[i] || '').split('|').some((alt) => normFill(alt) === normFill(v?.[i]));
        cls = okI ? 'right' : 'wrong';
      }
      return `<label class="fill"><span>${n > 1 ? `第 ${i + 1} 空` : '答案'}</span><input class="fill-in ${cls}" data-i="${i}" value="${esc(v?.[i] ?? '')}" ${reveal ? 'disabled' : ''} autocomplete="off" enterkeyhint="done" placeholder="请输入答案"></label>`;
    }).join('')}</div>`;
  }
  return `<textarea id="short-in" class="inp short-in" rows="5" placeholder="可以先写下你的答案（选填），再点击“看答案”自评" ${reveal ? 'disabled' : ''}>${esc(v ?? '')}</textarea>`;
}

function explainBox(q, a, r, s) {
  const analysis = q.analysis ? `<div class="analysis"><b>解析</b><div>${md(q.analysis)}</div></div>` : '';
  if (q.type === 'short') {
    const ref = `<div class="ref"><b>参考答案</b><div>${md(q.answer) || '（无）'}</div></div>`;
    if (a?.shown && !a.done && !s.readonly) {
      return `<div class="explain">${ref}${analysis}<p class="muted sm">对照参考答案，给自己判个分吧：</p>
        <div class="btn-row"><button class="btn bad-soft" data-act="selfGrade" data-ok="0">${icon('x')} 没答对</button><button class="btn ok-soft" data-act="selfGrade" data-ok="1">${icon('check')} 答对了</button></div></div>`;
    }
    const verdict = a?.done ? (a.ok ? `<div class="verdict ok">${icon('check')} 自评：答对</div>` : `<div class="verdict bad">${icon('x')} 自评：答错</div>`) : '';
    return `<div class="explain">${verdict}${ref}${analysis}${qstat(r)}</div>`;
  }
  const answered = a && (a.done || s.readonly);
  let verdict = '';
  if (answered) {
    verdict = a.ok ? `<div class="verdict ok">${icon('check')} 回答正确</div>`
      : !isAnswered(a) ? `<div class="verdict bad">${icon('x')} 未作答</div>`
      : `<div class="verdict bad">${icon('x')} 回答错误</div>`;
  }
  return `<div class="explain">${verdict}
    <div class="ans-line"><span>正确答案</span><b class="okc">${fmtAns(q, q.answer, s)}</b></div>
    ${answered && isAnswered(a) ? `<div class="ans-line"><span>你的答案</span><b class="${a.ok ? 'okc' : 'badc'}">${fmtAns(q, a.v, s)}</b></div>` : ''}
    ${analysis}${qstat(r)}</div>`;
}
const qstat = (r) => `<div class="qstat">本题累计作答 ${r.a || 0} 次${r.a ? `，答错 ${r.w || 0} 次，正确率 ${pct(r.c || 0, r.a)}%` : ''}</div>`;

async function submitExam(auto = false) {
  const s = S.session;
  if (!s?.exam || s.exam.submitting) return;
  if (!auto) {
    const un = s.qids.filter((id) => !isAnswered(s.ans[id])).length;
    const ok = await confirmBox(un ? `还有 ${un} 题未作答，确定交卷吗？` : '已全部作答，确定交卷吗？', { ok: '交卷', title: '交卷' });
    if (!ok || S.session !== s) return;
  }
  s.exam.submitting = true;
  let score = 0, correct = 0;
  const byType = {}, wrongIds = [], ansOut = {};
  for (const id of s.qids) {
    const q = S.qmap.get(id);
    const a = s.ans[id];
    const T = byType[q.type] || (byType[q.type] = { n: 0, c: 0 });
    T.n++;
    let ok = false, pts = 0;
    if (isAnswered(a)) {
      ok = check(q, a.v);
      pts = ok ? 1 : q.type === 'multi' && S.settings.examMultiPartial ? multiPartial(q, a.v) : 0;
      record(q, ok, true);
    }
    if (ok) { correct++; T.c++; } else wrongIds.push(id);
    score += pts;
    ansOut[id] = a?.v ?? null;
  }
  const total = s.qids.length;
  const used = Math.round((Date.now() - s.startedAt) / 1000);
  const limit = s.exam.endAt ? s.exam.minutes * 60 : 0;
  today().t += Math.min(used, limit || used);
  const e = {
    id: 'e' + Date.now().toString(36), bankId: s.bankId, bankName: curBank()?.name || '', title: s.title, at: Date.now(),
    used: limit ? Math.min(used, limit) : used, limit, total, correct, score: Math.round((score * 1000) / total) / 10,
    byType, qids: s.qids, ans: ansOut, wrongIds, opt: s.opt, auto,
  };
  S.exams.unshift(e);
  if (S.exams.length > 100) S.exams.length = 100;
  await put('exams', S.exams);
  S.session = null;
  clearResume();
  if (auto) toast('考试时间到，已自动交卷');
  go('#/result/' + e.id);
}

/* ============ 视图：首页 ============ */
function bankStats() {
  let done = 0, a = 0, c = 0, wrong = 0, fav = 0, notes = 0, due = 0, mastered = 0;
  const now = Date.now();
  for (const q of S.qs) {
    const r = S.rec[q.id];
    if (!r) continue;
    if (r.a) { done++; a += r.a; c += r.c || 0; if ((r.d || 0) <= now) due++; if (r.r === 1) mastered++; }
    if (r.wb) wrong++;
    if (r.f) fav++;
    if (r.n) notes++;
  }
  return { total: S.qs.length, done, acc: pct(c, a), wrong, fav, notes, due, mastered, undone: S.qs.length - done };
}
function streak() {
  let n = 0;
  const d = new Date();
  if (!S.daily[dayKey(d)]?.n) d.setDate(d.getDate() - 1);
  while (S.daily[dayKey(d)]?.n) { n++; d.setDate(d.getDate() - 1); }
  return n;
}
function ring(p, size = 80, sw = 8, label = '') {
  const r = (size - sw) / 2, c = 2 * Math.PI * r, h = size / 2;
  return `<div class="ring" style="width:${size}px;height:${size}px"><svg viewBox="0 0 ${size} ${size}"><circle cx="${h}" cy="${h}" r="${r}" stroke-width="${sw}" class="ring-bg"/><circle cx="${h}" cy="${h}" r="${r}" stroke-width="${sw}" class="ring-fg" stroke-dasharray="${c}" stroke-dashoffset="${c * (1 - Math.min(1, Math.max(0, p)))}" transform="rotate(-90 ${h} ${h})"/></svg><div class="ring-label">${label}</div></div>`;
}
function greeting() {
  const h = new Date().getHours();
  return h < 5 ? '夜深了，注意休息' : h < 11 ? '早上好' : h < 14 ? '中午好' : h < 18 ? '下午好' : '晚上好';
}

function vHome() {
  const b = curBank();
  const top = `<header class="page-head"><div><div class="hello">${greeting()}</div><h1>刷题宝</h1></div><button class="icon-btn" data-act="go" data-to="#/search" aria-label="搜索">${icon('search')}</button></header>`;
  if (!b) {
    view.innerHTML = top + `<div class="page">${empty('还没有题库，先导入一个吧', `<button class="btn primary" data-act="go" data-to="#/import">${icon('upload')} 导入题库</button><button class="btn" data-act="go" data-to="#/banks">查看内置题库</button>`)}</div>`;
    return;
  }
  const st = bankStats();
  const D = S.daily[dayKey()] || { n: 0, c: 0, t: 0 };
  const goal = S.settings.dailyGoal || 50;
  const rs = S.resume;
  const rsBank = rs && S.banks.find((x) => x.id === rs.bankId);
  const MODES = [
    ['seq', '顺序练习', 'list', '#4f46e5', b.seqIdx ? `${b.seqIdx + 1}/${st.total}` : ''],
    ['random', '随机练习', 'shuffle', '#0284c7'],
    ['chapter', '章节练习', 'folder', '#059669'],
    ['type', '题型练习', 'layers', '#d97706'],
    ['wrong', '错题本', 'xcircle', '#dc2626', st.wrong],
    ['fav', '我的收藏', 'star', '#ca8a04', st.fav],
    ['undone', '未做题', 'circle', '#64748b', st.undone],
    ['srs', '智能复习', 'refresh', '#7c3aed', st.due],
    ['memo', '背题模式', 'eye', '#0891b2'],
    ['exam', '模拟考试', 'clock', '#e11d48'],
    ['notes', '我的笔记', 'note', '#0d9488', st.notes],
    ['manage', '题目管理', 'edit', '#475569'],
  ];
  view.innerHTML = top + `<div class="page">
    <div class="bank-card" data-act="switchBank">
      <div class="bank-card-top"><div><div class="label">当前题库</div><div class="bank-name">${esc(b.name)}</div></div><span class="switch-tag">切换 ${icon('chev')}</span></div>
      <div class="bank-nums">
        <div><b>${st.total}</b><span>总题数</span></div><div><b>${st.done}</b><span>已做</span></div>
        <div><b>${st.acc}%</b><span>正确率</span></div><div><b>${st.wrong}</b><span>错题</span></div>
      </div>
      <div class="bar"><i style="width:${pct(st.done, st.total)}%"></i></div>
      <div class="bar-label">完成度 ${pct(st.done, st.total)}% · 已掌握 ${st.mastered} 题</div>
    </div>
    ${rs && rsBank ? `<div class="card resume" data-act="resume"><div class="resume-ic">${icon(rs.exam ? 'clock' : 'refresh')}</div>
      <div class="grow"><b>继续${esc(rs.title)}</b><small>${esc(rsBank.name)} · 第 ${rs.idx + 1}/${rs.qids.length} 题${rs.exam?.endAt ? ' · 剩余 ' + fmtDur((rs.exam.endAt - Date.now()) / 1000) : ''}</small></div>${icon('chev')}</div>` : ''}
    <div class="card today">
      ${ring(D.n / goal, 84, 9, `<b>${D.n}</b><small>/${goal}</small>`)}
      <div class="today-stats">
        <div class="ts-title">今日学习</div>
        <div class="ts-grid">
          <div><b>${pct(D.c, D.n)}%</b><span>正确率</span></div>
          <div><b>${streak()}</b><span>连续天数</span></div>
          <div><b>${fmtTime(D.t || 0)}</b><span>学习时长</span></div>
        </div>
      </div>
    </div>
    <h2 class="sec">刷题模式</h2>
    <div class="modes">${MODES.map(([m, n, ic, c, badge]) => `<button class="mode" data-act="mode" data-m="${m}" style="--c:${c}"><span class="mode-ic">${icon(ic)}</span><span>${n}</span>${badge ? `<span class="mode-badge">${badge}</span>` : ''}</button>`).join('')}</div>
  </div>`;
}

/* ============ 视图：题库 ============ */
async function loadBuiltins() {
  try {
    const r = await fetch('banks/index.json', { cache: 'no-cache' });
    if (!r.ok) throw new Error(r.status);
    const j = await r.json();
    S.builtins = Array.isArray(j) ? j : j.banks || [];
  } catch { S.builtins = S.builtins || []; }
  return S.builtins;
}
async function parseByName(name, getText, getBuf) {
  const ext = (name.split(/[?#]/)[0].split('.').pop() || '').toLowerCase();
  if (ext === 'xlsx' || ext === 'xls') {
    const XLSX = await loadXLSX();
    const wb = XLSX.read(await getBuf(), { type: 'array' });
    const qs = [], errs = [];
    for (const sn of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '', raw: false });
      if (!rows.length) continue;
      const r = rowsToQuestions(rows, wb.SheetNames.length > 1 ? sn : '');
      qs.push(...r.questions);
      errs.push(...r.errors.map((e) => (wb.SheetNames.length > 1 ? `[${sn}] ` : '') + e));
    }
    return { questions: qs, errors: errs };
  }
  const text = await getText();
  const t = text.trim();
  if (ext === 'json' || /^[[{]/.test(t)) {
    const j = JSON.parse(t.replace(/^﻿/, ''));
    if (j && j.app === 'shuatibao-backup') throw new Error('这是备份文件，请到“我的 → 恢复备份”中导入');
    return parseJSON(t);
  }
  if (ext === 'csv' || ext === 'tsv' || /^[^\n]*题干[^\n]*[,\t]/.test(t)) return parseCSV(text);
  return parseText(text);
}
async function fetchBuiltin(item) {
  const url = 'banks/' + item.file.split('/').map(encodeURIComponent).join('/');
  const r = await fetch(url, { cache: 'no-cache' });
  if (!r.ok) throw new Error('下载失败 ' + r.status);
  return parseByName(item.file, () => r.text(), () => r.arrayBuffer());
}
function builtinsHtml() {
  if (!S.builtins) return '<p class="muted">加载中…</p>';
  if (!S.builtins.length) return '<p class="muted sm">暂无。把题库文件放进仓库的 banks/ 目录，并登记到 banks/index.json 即可出现在这里。</p>';
  return `<div class="list">${S.builtins.map((it, i) => {
    const has = S.banks.find((b) => b.src === 'builtin:' + it.file);
    return `<div class="item"><div class="item-ic alt">${icon('folder')}</div><div class="grow"><b>${esc(it.name || it.file)}</b><small>${esc(it.desc || it.file)}</small></div>
      <button class="btn sm ${has ? '' : 'primary'}" data-act="addBuiltin" data-i="${i}">${has ? '更新' : '添加'}</button></div>`;
  }).join('')}</div>`;
}
async function vBanks() {
  view.innerHTML = `<header class="page-head"><h1>题库</h1><button class="btn sm primary" data-act="go" data-to="#/import">${icon('plus')} 导入</button></header>
  <div class="page">
    <h2 class="sec">我的题库</h2>
    ${S.banks.length ? `<div class="list">${S.banks.map((b) => `<div class="item ${b.id === S.bankId ? 'on' : ''}" data-act="useBank" data-id="${b.id}">
      <div class="item-ic">${icon(b.id === S.bankId ? 'check' : 'book')}</div>
      <div class="grow"><b>${esc(b.name)}</b><small>${b.count} 题${b.id === S.bankId ? ' · 当前使用' : ''}${b.desc ? ' · ' + esc(b.desc) : ''}</small></div>
      <button class="icon-btn" data-act="bankMenu" data-id="${b.id}" aria-label="更多">${icon('more')}</button></div>`).join('')}</div>`
      : empty('还没有题库', `<button class="btn primary" data-act="go" data-to="#/import">导入题库</button>`)}
    <h2 class="sec">仓库内置题库</h2>
    <div id="builtin-box">${builtinsHtml()}</div>
    <div class="card tip">${icon('help')}<div>支持 <b>Excel / CSV / TXT / Word 复制文本 / JSON</b> 导入，也可以从网址（如 GitHub 文件链接）导入。<a href="#/help">查看题库格式说明 →</a></div></div>
  </div>`;
  if (!S.builtins) { await loadBuiltins(); if (S.route === 'banks') $('#builtin-box').innerHTML = builtinsHtml(); }
}

/* ============ 视图：导入 ============ */
function vImport() {
  const tab = S.importTab;
  view.innerHTML = head('导入题库', '#/banks') + `<div class="page">
    <div class="seg tabs">${[['file', '文件'], ['paste', '粘贴文本'], ['url', '网址']].map(([k, n]) => `<button class="${tab === k ? 'on' : ''}" data-act="importTab" data-t="${k}">${n}</button>`).join('')}</div>
    ${tab === 'file' ? `<label class="drop">${icon('upload', 'big')}<b>选择题库文件</b><small>支持 .xlsx .xls .csv .txt .json</small>
        <input type="file" accept=".xlsx,.xls,.csv,.tsv,.txt,.md,.json,text/*,application/json" data-change="importFile" hidden></label>`
    : tab === 'paste' ? `<textarea id="paste-in" class="inp" rows="12" placeholder="把题目文本粘贴到这里，例如：\n\n1. HTTP 默认端口是？\nA. 21\nB. 80\nC. 443\nD. 8080\n答案：B\n解析：HTTP 默认使用 80 端口。">${esc(S.pasteDraft || '')}</textarea>
        <button class="btn primary block" data-act="parsePaste">识别题目</button>`
    : `<input id="url-in" class="inp" type="url" placeholder="https://… 题库文件地址（json/csv/txt/xlsx）" value="${esc(S.urlDraft || '')}">
        <p class="muted sm">支持 GitHub 文件页链接（会自动转换为 raw 地址），目标网站需允许跨域访问。</p>
        <button class="btn primary block" data-act="fetchUrl">获取并识别</button>`}
    <div id="import-preview"></div>
    <div class="card">
      <h3 class="card-title">下载模板</h3>
      <p class="muted sm">按模板整理题目后导入最省心。Excel 模板第一行是表头，每行一道题。</p>
      <div class="btn-wrap">
        <button class="btn sm" data-act="downloadTemplate" data-k="xlsx">${icon('download')} Excel 模板</button>
        <button class="btn sm" data-act="downloadTemplate" data-k="csv">${icon('download')} CSV 模板</button>
        <button class="btn sm" data-act="downloadTemplate" data-k="txt">${icon('download')} TXT 模板</button>
        <button class="btn sm" data-act="downloadTemplate" data-k="json">${icon('download')} JSON 模板</button>
      </div>
      <a class="link-row" href="#/help">完整格式说明 ${icon('chev')}</a>
    </div>
  </div>`;
}
function showPreview(res, name) {
  S.pending = { ...res, name: res.name || name || '新题库' };
  const box = $('#import-preview');
  if (!box) return;
  const counts = {};
  res.questions.forEach((q) => (counts[q.type] = (counts[q.type] || 0) + 1));
  const errs = res.errors?.length ? `<details class="errs"><summary>${res.errors.length} 处无法识别（点击查看）</summary><ul>${res.errors.slice(0, 50).map((e) => `<li>${esc(e)}</li>`).join('')}${res.errors.length > 50 ? '<li>……</li>' : ''}</ul></details>` : '';
  if (!res.questions.length) { box.innerHTML = `<div class="card warn-card"><b>没有识别到题目</b>${errs}<p class="muted sm">请检查格式，或下载下方模板参考。</p></div>`; box.scrollIntoView({ behavior: 'smooth' }); return; }
  const chapters = new Set(res.questions.map((q) => q.chapter).filter(Boolean));
  box.innerHTML = `<div class="card">
    <h3 class="card-title">${icon('check')} 识别成功</h3>
    <p>共 <b>${res.questions.length}</b> 道题：${TYPE_ORDER.filter((t) => counts[t]).map((t) => `${TYPE_NAMES[t]} ${counts[t]}`).join(' · ')}${chapters.size ? `，${chapters.size} 个章节` : ''}</p>
    ${errs}
    <label class="field"><span>导入到</span><select id="imp-target" data-change="impTarget"><option value="new">新建题库</option>${S.banks.map((b) => `<option value="${b.id}">追加到「${esc(b.name)}」</option>`).join('')}</select></label>
    <label class="field" id="imp-name-wrap"><span>题库名称</span><input id="imp-name" value="${esc(S.pending.name)}"></label>
    <details class="pv"><summary>预览前 3 题</summary>${res.questions.slice(0, 3).map((q) => `<div class="pv-q"><span class="badge t-${q.type}">${TYPE_NAMES[q.type]}</span> ${esc(plain(q.stem))}
      ${q.options.length ? `<ol type="A">${q.options.map((o) => `<li>${esc(plain(o))}</li>`).join('')}</ol>` : ''}<div class="okc">答案：${fmtAns(q, q.answer)}</div></div>`).join('')}</details>
    <button class="btn primary block" data-act="confirmImport">确认导入</button>
  </div>`;
  box.scrollIntoView({ behavior: 'smooth' });
}
const TPL_ROWS = [
  ['题型', '题干', '选项A', '选项B', '选项C', '选项D', '选项E', '答案', '解析', '章节'],
  ['单选', 'HTTP 协议默认使用的端口号是？', '21', '80', '443', '8080', '', 'B', 'HTTP 默认端口 80，HTTPS 默认 443。', '计算机网络'],
  ['多选', '下列属于输入设备的有？', '键盘', '鼠标', '显示器', '扫描仪', '', 'ABD', '显示器是输出设备。', '计算机基础'],
  ['判断', 'TCP 是面向连接的传输协议。', '', '', '', '', '', '对', '', '计算机网络'],
  ['填空', 'IPv4 地址由 ____ 位二进制数组成。', '', '', '', '', '', '32', '多个空用 ; 分隔，同一空的多个可接受答案用 | 分隔', '计算机网络'],
  ['简答', '简述 TCP 三次握手的过程。', '', '', '', '', '', '客户端发 SYN；服务端回 SYN+ACK；客户端再发 ACK。', '简答题靠自评打分', '计算机网络'],
];
const TPL_TXT = `# 第一章 计算机网络
一、单选题
1. HTTP 协议默认使用的端口号是？
A. 21
B. 80
C. 443
D. 8080
答案：B
解析：HTTP 默认端口 80，HTTPS 默认 443。

二、多选题
1. 下列属于输入设备的有？
A. 键盘  B. 鼠标  C. 显示器  D. 扫描仪
答案：ABD

三、判断题
1. TCP 是面向连接的传输协议。
答案：对

四、填空题
1. IPv4 地址由 ____ 位二进制数组成。
答案：32

五、简答题
1. 简述 TCP 三次握手的过程。
答案：客户端发 SYN；服务端回 SYN+ACK；客户端再发 ACK。
`;
const TPL_JSON = {
  name: '我的题库', desc: '题库说明（可选）',
  questions: [
    { type: 'single', stem: 'HTTP 协议默认使用的端口号是？', options: ['21', '80', '443', '8080'], answer: 'B', analysis: 'HTTP 默认端口 80。', chapter: '计算机网络' },
    { type: 'multi', stem: '下列属于输入设备的有？', options: ['键盘', '鼠标', '显示器', '扫描仪'], answer: 'ABD', chapter: '计算机基础' },
    { type: 'judge', stem: 'TCP 是面向连接的传输协议。', answer: true },
    { type: 'fill', stem: 'IPv4 地址由 ____ 位二进制数组成。', answer: ['32'] },
    { type: 'short', stem: '简述 TCP 三次握手的过程。', answer: '客户端发 SYN；服务端回 SYN+ACK；客户端再发 ACK。' },
  ],
};
const csvCell = (v) => { const s = String(v ?? ''); return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
const toCSV = (rows) => '﻿' + rows.map((r) => r.map(csvCell).join(',')).join('\r\n');
function questionsToRows(qs) {
  const maxOpt = Math.max(4, ...qs.map((q) => q.options.length));
  const rows = [['题型', '题干', ...Array.from({ length: maxOpt }, (_, i) => '选项' + LETTERS[i]), '答案', '解析', '章节']];
  for (const q of qs) {
    const ans = q.type === 'judge' ? (q.answer ? '对' : '错') : q.type === 'fill' ? q.answer.join(';') : q.answer;
    rows.push([TYPE_NAMES[q.type], q.stem, ...Array.from({ length: maxOpt }, (_, i) => q.options[i] || ''), ans, q.analysis, q.chapter]);
  }
  return rows;
}
async function exportXlsx(name, rows) {
  try {
    const XLSX = await loadXLSX();
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), '题库');
    XLSX.writeFile(wb, name);
  } catch (e) { toast(e.message + '，已改为导出 CSV'); saveFile(name.replace(/\.xlsx$/, '.csv'), toCSV(rows), 'text/csv'); }
}
const bankJSON = (name, desc, qs) => JSON.stringify({ name, desc, questions: qs.map(({ id, ...q }) => ({ id, ...q })) }, null, 1);

/* ============ 视图：列表（错题/收藏/笔记/管理） ============ */
const LISTS = {
  wrong: { title: '错题本', filter: (r) => r.wb, empty: '还没有错题，继续保持！' },
  fav: { title: '我的收藏', filter: (r) => r.f, empty: '答题时点底部的“收藏”即可收藏题目' },
  note: { title: '我的笔记', filter: (r) => r.n, empty: '答题时点底部的“笔记”记录心得' },
  all: { title: '题目管理', filter: () => true, empty: '题库里还没有题目，点右上角 + 添加' },
};
function vList(kind) {
  const D = LISTS[kind];
  if (!D) return go('#/home');
  if (!curBank()) return go('#/banks');
  let items = S.qs.filter((q) => D.filter(S.rec[q.id] || {}));
  const types = TYPE_ORDER.filter((t) => items.some((q) => q.type === t));
  if (S.listType && !types.includes(S.listType)) S.listType = '';
  if (S.listType) items = items.filter((q) => q.type === S.listType);
  if (kind === 'wrong') items.sort((a, b) => (S.rec[b.id].w || 0) - (S.rec[a.id].w || 0) || (S.rec[b.id].l || 0) - (S.rec[a.id].l || 0));
  S.listIds = items.map((q) => q.id);
  S.listKind = kind;
  const shown = items.slice(0, S.listLimit);
  view.innerHTML = head(D.title, '#/home', kind === 'all' ? `<button class="icon-btn" data-act="go" data-to="#/edit/new" aria-label="添加题目">${icon('plus')}</button>` : '') + `<div class="page">
    ${types.length > 1 ? `<div class="chips">${['', ...types].map((t) => `<button class="chip-btn ${S.listType === t ? 'on' : ''}" data-act="listType" data-t="${t}">${t ? TYPE_NAMES[t] : '全部'}</button>`).join('')}</div>` : ''}
    <div class="list-actions"><span class="muted">共 ${items.length} 题</span><span class="grow"></span>
      ${items.length ? `<button class="btn sm" data-act="exportList">${icon('download')}导出</button>` : ''}
      ${kind !== 'all' && items.length ? `<button class="btn sm" data-act="clearList">清空</button>` : ''}
      ${items.length ? `<button class="btn sm primary" data-act="practiceList">${kind === 'all' ? '浏览' : '开始练习'}</button>` : ''}</div>
    ${items.length ? `<div class="qlist">${shown.map((q, i) => qItem(q, i, kind)).join('')}</div>
      ${items.length > shown.length ? `<button class="btn block" data-act="listMore">加载更多（还有 ${items.length - shown.length} 题）</button>` : ''}` : empty(D.empty)}
  </div>`;
}
function qItem(q, i, kind) {
  const r = S.rec[q.id] || {};
  return `<div class="qitem" data-act="openItem" data-i="${i}">
    <div class="qitem-top"><span class="badge t-${q.type}">${TYPE_NAMES[q.type]}</span>${q.chapter ? `<span class="chip">${esc(q.chapter)}</span>` : ''}
      ${r.w ? `<span class="tag bad">错 ${r.w} 次</span>` : ''}${r.f && kind !== 'fav' ? '<span class="tag star">★</span>' : ''}<span class="grow"></span>
      ${kind === 'all' ? `<button class="icon-btn sm" data-act="editQ" data-id="${esc(q.id)}" aria-label="编辑">${icon('edit')}</button>` : ''}
      ${kind === 'wrong' ? `<button class="icon-btn sm" data-act="unWrong" data-id="${esc(q.id)}" aria-label="移出错题本">${icon('x')}</button>` : ''}
      ${kind === 'fav' ? `<button class="icon-btn sm" data-act="unFav" data-id="${esc(q.id)}" aria-label="取消收藏">${icon('x')}</button>` : ''}</div>
    <div class="qitem-stem">${esc(plain(q.stem).slice(0, 100))}</div>
    ${kind === 'note' ? `<div class="qitem-note">${icon('note')} ${esc(r.n)}</div>` : ''}
  </div>`;
}

/* ============ 视图：搜索 ============ */
function vSearch() {
  view.innerHTML = head('搜索题目') + `<div class="page"><div class="search-box">${icon('search')}<input id="search-in" type="search" placeholder="搜索题干 / 选项 / 解析，多个关键词用空格分隔" value="${esc(S.searchQ || '')}" enterkeyhint="search"></div><div id="search-res"></div></div>`;
  const inp = $('#search-in');
  inp.addEventListener('input', debounce(doSearch, 200));
  doSearch();
  setTimeout(() => inp.focus(), 100);
}
function doSearch() {
  const box = $('#search-res');
  if (!box) return;
  const kw = ($('#search-in')?.value || '').trim();
  S.searchQ = kw;
  if (!kw) { box.innerHTML = `<p class="muted center">当前题库共 ${S.qs.length} 题</p>`; return; }
  const words = kw.toLowerCase().split(/\s+/);
  const res = S.qs.filter((q) => {
    const t = [q.stem, q.options.join(' '), q.analysis, typeof q.answer === 'string' ? q.answer : '', q.chapter].join(' ').toLowerCase();
    return words.every((w) => t.includes(w));
  });
  S.listIds = res.map((q) => q.id);
  const re = new RegExp(words.map((w) => esc(w).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|'), 'gi');
  const hl = (s) => esc(s).replace(re, (m) => `<mark>${m}</mark>`);
  box.innerHTML = `<p class="muted sm">找到 ${res.length} 题${res.length > 100 ? '（显示前 100 题）' : ''}</p>${res.length ? `<button class="btn sm primary" data-act="searchPractice">练习全部结果</button>` : ''}
    <div class="qlist">${res.slice(0, 100).map((q, i) => `<div class="qitem" data-act="openSearch" data-i="${i}"><div class="qitem-top"><span class="badge t-${q.type}">${TYPE_NAMES[q.type]}</span>${q.chapter ? `<span class="chip">${esc(q.chapter)}</span>` : ''}</div><div class="qitem-stem">${hl(plain(q.stem).slice(0, 140))}</div></div>`).join('')}</div>`;
}

/* ============ 视图：编辑题目 ============ */
function vEdit(id) {
  if (!curBank()) return go('#/banks');
  const isNew = id === 'new';
  const src = isNew ? null : S.qmap.get(id);
  if (!isNew && !src) return go('#/list/all');
  S.editing = isNew ? { id: '', type: 'single', stem: '', options: ['', '', '', ''], answer: '', analysis: '', chapter: S.lastChapter || '' } : JSON.parse(JSON.stringify(src));
  if (S.editing.type === 'fill') S.editing.answer = S.editing.answer.join('；');
  view.innerHTML = head(isNew ? '添加题目' : '编辑题目', '#/list/all') + `<div class="page"><form id="edit-form" class="card form" onsubmit="return false"></form></div>`;
  renderEditForm();
}
function renderEditForm() {
  const q = S.editing, f = $('#edit-form');
  const chapters = [...new Set(S.qs.map((x) => x.chapter).filter(Boolean))];
  let ans = '';
  if (q.type === 'single' || q.type === 'multi') {
    ans = `<div class="field"><span>选项（勾选正确答案）</span>${q.options.map((o, i) => `<div class="opt-edit">
      <label class="opt-mark"><input type="${q.type === 'single' ? 'radio' : 'checkbox'}" name="ans" value="${LETTERS[i]}" ${String(q.answer).includes(LETTERS[i]) ? 'checked' : ''}><b>${LETTERS[i]}</b></label>
      <input class="opt-in inp" value="${esc(o)}" placeholder="选项 ${LETTERS[i]}">
      <button type="button" class="icon-btn sm" data-act="delOpt" data-i="${i}" aria-label="删除选项">${icon('x')}</button></div>`).join('')}
      ${q.options.length < 10 ? `<button type="button" class="btn sm" data-act="addOpt">${icon('plus')} 添加选项</button>` : ''}</div>`;
  } else if (q.type === 'judge') {
    ans = `<div class="field"><span>正确答案</span><div class="seg"><label><input type="radio" name="ans" value="1" ${q.answer !== false ? 'checked' : ''}><span>正确 ✓</span></label><label><input type="radio" name="ans" value="0" ${q.answer === false ? 'checked' : ''}><span>错误 ✗</span></label></div></div>`;
  } else if (q.type === 'fill') {
    ans = `<label class="field"><span>答案（多个空用 ; 分隔，一个空有多个可接受答案用 | 分隔）</span><input id="ed-fill" class="inp" value="${esc(q.answer)}" placeholder="例如：北京|北京市；上海"></label>`;
  } else {
    ans = `<label class="field"><span>参考答案</span><textarea id="ed-short" class="inp" rows="4">${esc(q.answer)}</textarea></label>`;
  }
  f.dataset.type = q.type;
  f.innerHTML = `
    <label class="field"><span>题型</span><select id="ed-type" class="inp" data-change="editType">${TYPE_ORDER.map((t) => `<option value="${t}" ${q.type === t ? 'selected' : ''}>${TYPE_NAMES[t]}题</option>`).join('')}</select></label>
    <label class="field"><span>章节（可选）</span><input id="ed-chapter" class="inp" list="ed-chapters" value="${esc(q.chapter)}"><datalist id="ed-chapters">${chapters.map((c) => `<option value="${esc(c)}">`).join('')}</datalist></label>
    <label class="field"><span>题干（插入图片：![](图片地址)）</span><textarea id="ed-stem" class="inp" rows="4">${esc(q.stem)}</textarea></label>
    ${ans}
    <label class="field"><span>解析（可选）</span><textarea id="ed-analysis" class="inp" rows="3">${esc(q.analysis)}</textarea></label>
    <div class="btn-row">${q.id ? `<button type="button" class="btn danger" data-act="deleteQ">${icon('trash')} 删除</button>` : ''}<button type="button" class="btn primary" data-act="saveQ">${icon('check')} 保存</button></div>`;
}
function readEditForm() {
  const q = S.editing, f = $('#edit-form');
  const rt = f.dataset.type;
  q.chapter = $('#ed-chapter').value.trim();
  q.stem = $('#ed-stem').value;
  q.analysis = $('#ed-analysis').value;
  if (rt === 'single' || rt === 'multi') {
    q.options = $$('.opt-in', f).map((i) => i.value);
    q.answer = $$('input[name=ans]:checked', f).map((i) => i.value).join('');
  } else if (rt === 'judge') q.answer = $('input[name=ans]:checked', f)?.value !== '0';
  else if (rt === 'fill') q.answer = $('#ed-fill').value;
  else q.answer = $('#ed-short').value;
}

/* ============ 视图：统计 ============ */
function barChart(data) {
  const W = 340, H = 150, pb = 22, pt = 16, ih = H - pb - pt;
  const max = Math.max(5, ...data.map((d) => d.n));
  const bw = W / data.length;
  return `<svg class="chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="近14天答题数">
    <line x1="0" x2="${W}" y1="${H - pb}" y2="${H - pb}" class="axis"/>
    ${data.map((d, i) => {
      const x = i * bw + bw * 0.18, w = bw * 0.64;
      const h = (d.n / max) * ih, hc = (d.c / max) * ih;
      return `<g><title>${d.label}：答 ${d.n} 题，对 ${d.c} 题</title>
        ${d.n ? `<rect x="${x}" y="${H - pb - h}" width="${w}" height="${h}" rx="3" class="bar-all"/><rect x="${x}" y="${H - pb - hc}" width="${w}" height="${hc}" rx="3" class="bar-ok"/>
        <text x="${x + w / 2}" y="${H - pb - h - 4}" class="val">${d.n}</text>` : ''}
        ${i % 2 === data.length % 2 ? '' : `<text x="${x + w / 2}" y="${H - 6}" class="lbl">${d.label}</text>`}</g>`;
    }).join('')}</svg>`;
}
function vStats() {
  const days = Object.values(S.daily);
  const N = days.reduce((s, d) => s + d.n, 0), C = days.reduce((s, d) => s + d.c, 0), T = days.reduce((s, d) => s + (d.t || 0), 0);
  const activeDays = days.filter((d) => d.n).length;
  // 热力图：最近 18 周
  const end = new Date(); end.setHours(0, 0, 0, 0);
  const start = new Date(end); start.setDate(start.getDate() - (17 * 7 + end.getDay()));
  const cells = [];
  for (const d = new Date(start); d <= end; d.setDate(d.getDate() + 1)) {
    const n = S.daily[dayKey(d)]?.n || 0;
    const lv = n === 0 ? 0 : n < 10 ? 1 : n < 30 ? 2 : n < 60 ? 3 : 4;
    cells.push(`<i class="l${lv}" title="${dayKey(d)}：${n} 题"></i>`);
  }
  const bars = [];
  for (let i = 13; i >= 0; i--) {
    const d = new Date(); d.setDate(d.getDate() - i);
    const x = S.daily[dayKey(d)] || { n: 0, c: 0 };
    bars.push({ label: `${d.getMonth() + 1}/${d.getDate()}`, n: x.n, c: x.c });
  }
  const b = curBank();
  let bankHtml = '';
  if (b) {
    const st = bankStats();
    const group = (keyFn) => {
      const m = new Map();
      for (const q of S.qs) {
        const k = keyFn(q);
        const g = m.get(k) || { n: 0, done: 0, a: 0, c: 0 };
        const r = S.rec[q.id];
        g.n++; if (r?.a) { g.done++; g.a += r.a; g.c += r.c || 0; }
        m.set(k, g);
      }
      return [...m.entries()];
    };
    const rows = (list, nameFn) => list.map(([k, g]) => `<div class="prow"><div class="prow-top"><span>${esc(nameFn(k))}</span><small>${g.done}/${g.n} · 正确率 ${pct(g.c, g.a)}%</small></div><div class="pbar"><i style="width:${pct(g.done, g.n)}%"></i><i class="ok" style="width:${g.a ? (pct(g.done, g.n) * g.c) / g.a : 0}%"></i></div></div>`).join('');
    const chapters = group((q) => q.chapter || '未分类');
    const types = group((q) => q.type).sort((x, y) => TYPE_ORDER.indexOf(x[0]) - TYPE_ORDER.indexOf(y[0]));
    bankHtml = `<h2 class="sec">当前题库 · ${esc(b.name)}</h2>
      <div class="card">
        <div class="kpis four"><div><b>${pct(st.done, st.total)}%</b><span>完成度</span></div><div><b>${st.acc}%</b><span>正确率</span></div><div><b>${st.mastered}</b><span>已掌握</span></div><div><b>${st.due}</b><span>待复习</span></div></div>
      </div>
      <div class="card"><h3 class="card-title">按题型</h3>${rows(types, (k) => TYPE_NAMES[k] + '题')}</div>
      ${chapters.length > 1 || chapters[0]?.[0] !== '未分类' ? `<div class="card"><h3 class="card-title">按章节</h3>${rows(chapters, (k) => k)}</div>` : ''}`;
  }
  const exams = S.exams.slice(0, 30);
  view.innerHTML = `<header class="page-head"><h1>统计</h1></header><div class="page">
    <div class="card"><div class="kpis four"><div><b>${N}</b><span>累计答题</span></div><div><b>${pct(C, N)}%</b><span>总正确率</span></div><div><b>${streak()}</b><span>连续天数</span></div><div><b>${fmtTime(T)}</b><span>累计时长</span></div></div></div>
    <div class="card"><h3 class="card-title">近 14 天 <small class="legend"><i class="lg-all"></i>答题 <i class="lg-ok"></i>答对</small></h3>${barChart(bars)}</div>
    <div class="card"><h3 class="card-title">学习日历 <small>共学习 ${activeDays} 天</small></h3><div class="heat-wrap"><div class="heat">${cells.join('')}</div></div>
      <div class="heat-legend">少 <i class="l0"></i><i class="l1"></i><i class="l2"></i><i class="l3"></i><i class="l4"></i> 多</div></div>
    ${bankHtml}
    <h2 class="sec">考试记录</h2>
    ${exams.length ? `<div class="list">${exams.map((e) => `<div class="item" data-act="go" data-to="#/result/${e.id}">
      <div class="score-pill ${e.score >= 60 ? 'ok' : 'bad'}">${e.score}</div>
      <div class="grow"><b>${esc(e.bankName)}</b><small>${fmtDate(e.at)} · ${e.correct}/${e.total} 题 · 用时 ${fmtDur(e.used)}</small></div>${icon('chev')}</div>`).join('')}</div>` : '<p class="muted sm">还没有考试记录，去首页开始一次模拟考试吧。</p>'}
  </div>`;
}

/* ============ 视图：考试结果 ============ */
function vResult(id) {
  const e = S.exams.find((x) => x.id === id);
  if (!e) return go('#/stats');
  const pass = e.score >= 60;
  view.innerHTML = head('考试结果', '#/home') + `<div class="page">
    <div class="card result-card">
      ${ring(e.score / 100, 150, 12, `<b>${e.score}</b><small>分</small>`)}
      <div class="result-msg ${pass ? 'okc' : 'badc'}">${e.score >= 90 ? '太棒了！🎉' : pass ? '恭喜通过 👍' : '继续加油 💪'}</div>
      <div class="kpis"><div><b>${e.correct}/${e.total}</b><span>答对</span></div><div><b>${pct(e.correct, e.total)}%</b><span>正确率</span></div><div><b>${fmtDur(e.used)}</b><span>用时</span></div></div>
      <p class="muted sm center">${esc(e.bankName)} · ${fmtDate(e.at)}${e.auto ? ' · 超时自动交卷' : ''}</p>
    </div>
    <div class="card"><h3 class="card-title">各题型得分</h3>
      ${TYPE_ORDER.filter((t) => e.byType[t]).map((t) => { const g = e.byType[t]; return `<div class="prow"><div class="prow-top"><span>${TYPE_NAMES[t]}题</span><small>${g.c}/${g.n}</small></div><div class="pbar"><i class="ok" style="width:${pct(g.c, g.n)}%"></i></div></div>`; }).join('')}
    </div>
    <div class="btn-col">
      ${e.wrongIds.length ? `<button class="btn primary block" data-act="reviewExam" data-id="${e.id}" data-only="1">${icon('xcircle')} 查看错题解析（${e.wrongIds.length}）</button>` : ''}
      <button class="btn block" data-act="reviewExam" data-id="${e.id}">${icon('eye')} 查看全部解析</button>
      ${e.wrongIds.length ? `<button class="btn block" data-act="retryExamWrong" data-id="${e.id}">${icon('refresh')} 错题重练</button>` : ''}
      <button class="btn block" data-act="examAgain" data-id="${e.id}">${icon('clock')} 再考一次</button>
    </div>
  </div>`;
}

/* ============ 视图：我的/设置 ============ */
const isStandalone = () => matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
const isIOS = () => /iphone|ipad|ipod/i.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
function vMe() {
  const st = S.settings;
  const sw = (k, label, desc = '') => `<label class="set-row"><div class="grow"><div>${label}</div>${desc ? `<small>${desc}</small>` : ''}</div><input type="checkbox" class="switch" data-change="setting" data-k="${k}" ${st[k] ? 'checked' : ''}></label>`;
  const sel = (k, label, opts, desc = '') => `<label class="set-row"><div class="grow"><div>${label}</div>${desc ? `<small>${desc}</small>` : ''}</div><select data-change="setting" data-k="${k}" data-type="num">${opts.map(([v, n]) => `<option value="${v}" ${Number(st[k]) === v ? 'selected' : ''}>${n}</option>`).join('')}</select></label>`;
  let install;
  if (isStandalone()) install = `<div class="set-row"><div class="grow">已安装到主屏幕</div><span class="okc">${icon('check')}</span></div>`;
  else if (S.installEvt) install = `<button class="set-row" data-act="install"><div class="grow"><div>安装到主屏幕</div><small>像原生 App 一样全屏使用，支持离线</small></div><span class="btn sm primary">安装</span></button>`;
  else if (isIOS()) install = `<div class="set-row"><div class="grow"><div>安装到主屏幕</div><small>在 Safari 中点击底部“分享”按钮 → “添加到主屏幕”</small></div></div>`;
  else install = `<div class="set-row"><div class="grow"><div>安装到主屏幕</div><small>在浏览器菜单中选择“安装应用”或“添加到主屏幕”</small></div></div>`;

  view.innerHTML = `<header class="page-head"><h1>我的</h1></header><div class="page">
    <h2 class="sec">外观</h2>
    <div class="set-group">
      <div class="set-row"><div class="grow">主题</div><div class="seg small">${[['auto', '跟随系统'], ['light', '浅色'], ['dark', '深色']].map(([v, n]) => `<label><input type="radio" name="theme" value="${v}" data-change="setting" data-k="theme" ${st.theme === v ? 'checked' : ''}><span>${n}</span></label>`).join('')}</div></div>
      <label class="set-row"><div class="grow"><div>题目字号 <b id="fs-val">${st.fontSize}</b></div><input type="range" min="14" max="24" step="1" value="${st.fontSize}" data-change="setting" data-k="fontSize" data-type="num" class="range"></div></label>
    </div>
    <h2 class="sec">答题</h2>
    <div class="set-group">
      ${sw('autoNext', '答对自动跳到下一题')}
      ${sw('shuffleOptions', '选项乱序', '每次练习打乱单选/多选的选项顺序')}
      ${sw('vibrate', '震动反馈', '答对/答错时轻微震动（部分手机支持）')}
      ${sw('sound', '提示音')}
      ${sel('wrongRemove', '错题自动移出', [[0, '不自动移出'], [1, '答对 1 次'], [2, '连续答对 2 次'], [3, '连续答对 3 次'], [5, '连续答对 5 次']])}
      ${sel('dailyGoal', '每日目标', [[20, '20 题'], [30, '30 题'], [50, '50 题'], [100, '100 题'], [150, '150 题'], [200, '200 题'], [300, '300 题']])}
    </div>
    <h2 class="sec">考试</h2>
    <div class="set-group">${sw('examMultiPartial', '多选题少选得一半分', '少选且没有错选时，该题得 0.5 分')}</div>
    <h2 class="sec">数据</h2>
    <div class="set-group">
      <button class="set-row" data-act="exportBackup"><div class="grow"><div>导出备份</div><small>导出所有题库、做题记录和设置，可在其它设备恢复</small></div>${icon('download')}</button>
      <label class="set-row"><div class="grow"><div>恢复备份</div><small>从备份文件恢复（会覆盖当前数据）</small></div>${icon('upload')}<input type="file" accept=".json,application/json" data-change="restoreBackup" hidden></label>
      <button class="set-row" data-act="resetBankRecords"><div class="grow"><div>重置当前题库做题记录</div><small>清空当前题库的答题记录、错题、收藏和笔记</small></div>${icon('refresh')}</button>
      <button class="set-row danger-row" data-act="clearAll"><div class="grow"><div>清空全部数据</div><small>删除所有题库和记录，不可恢复</small></div>${icon('trash')}</button>
      <div class="set-row"><div class="grow"><div>存储占用</div><small id="storage-info">计算中…</small></div></div>
    </div>
    <h2 class="sec">应用</h2>
    <div class="set-group">
      ${install}
      <button class="set-row" data-act="checkUpdate"><div class="grow"><div>检查更新</div><small>当前版本 ${APP_VERSION}</small></div>${icon('refresh')}</button>
      <a class="set-row" href="#/help"><div class="grow">使用帮助 & 题库格式</div>${icon('chev')}</a>
    </div>
    <p class="muted sm center foot">刷题宝 · 数据只保存在本机浏览器中 · 离线可用</p>
  </div>`;
  navigator.storage?.estimate?.().then((e) => {
    const el = $('#storage-info');
    if (el) el.textContent = `已用 ${(e.usage / 1048576).toFixed(1)} MB${e.quota ? ` / 可用约 ${(e.quota / 1073741824).toFixed(1)} GB` : ''}`;
  }).catch(() => {});
}

/* ============ 视图：帮助 ============ */
function vHelp() {
  view.innerHTML = head('使用帮助', '#/me') + `<div class="page help">
    <details class="card" open><summary>快速上手</summary>
      <ol><li>在「题库」页导入题库（Excel / CSV / TXT / JSON / 网址），或添加仓库内置题库。</li>
      <li>回到首页选择刷题模式：顺序、随机、章节、题型、错题、收藏、智能复习、背题、模拟考试等。</li>
      <li>答错的题会自动进入错题本；连续答对若干次后自动移出（可在设置中调整）。</li>
      <li>「智能复习」按遗忘曲线安排复习，越容易忘的题出现得越频繁。</li>
      <li>答题时左右滑动可切换题目；电脑上可用 ← → 切换、A–F 或 1–6 选择、回车提交。</li>
      <li>在「我的」中导出备份，可在换手机时恢复全部数据。</li></ol></details>
    <details class="card"><summary>Excel / CSV 格式</summary>
      <p>第一行为表头，每行一道题。可识别的列名：</p>
      <ul><li><b>题型</b>：单选 / 多选 / 判断 / 填空 / 简答（可省略，自动判断）</li><li><b>题干</b>（必填）</li><li><b>选项A、选项B …</b>（或 A、B、C…）</li>
      <li><b>答案</b>：选择题写字母如 B、ABD；判断题写 对/错；填空题多个空用 ; 分隔，同一空多个可接受答案用 | 分隔</li><li><b>解析</b>、<b>章节</b>（可选）</li></ul>
      <p class="muted sm">多个工作表会把表名作为章节名。</p></details>
    <details class="card"><summary>TXT 文本格式</summary>
      <pre>${esc(TPL_TXT)}</pre>
      <ul><li>“一、单选题”这类标题会设置后续题目的题型；“# 章节名”或“第一章 …”会设置章节。</li>
      <li>也识别题干括号内的答案，例如 “中国的首都是（ A ）”。</li>
      <li>简答题的参考答案中如需分点，建议用（1）（2）或 ①② 编号，避免被识别成新题。</li></ul></details>
    <details class="card"><summary>JSON 格式</summary><pre>${esc(JSON.stringify(TPL_JSON, null, 2))}</pre></details>
    <details class="card"><summary>放到 GitHub 上</summary>
      <ul><li>把题库文件（json / csv / txt / xlsx）放进仓库的 <code>banks/</code> 目录，并在 <code>banks/index.json</code> 中登记，即可在「题库 → 仓库内置题库」中一键添加。</li>
      <li>标记 <code>"default": true</code> 的题库会在首次打开时自动导入。</li>
      <li>更新仓库里的题库后，在 App 中点「更新」即可同步，做题记录会保留。</li></ul></details>
    <details class="card"><summary>题干中使用图片 / 格式</summary>
      <p>图片：<code>![](https://example.com/a.png)</code> 或仓库内相对路径 <code>![](banks/img/a.png)</code></p>
      <p>加粗：<code>**文字**</code>；代码：<code>\`code\`</code></p></details>
  </div>`;
}

/* ============ 路由 ============ */
const routes = { home: vHome, banks: vBanks, stats: vStats, me: vMe, quiz: vQuiz, import: vImport, list: vList, search: vSearch, edit: vEdit, result: vResult, help: vHelp };
function route() {
  const parts = (location.hash.replace(/^#\/?/, '') || 'home').split('/');
  const name = routes[parts[0]] ? parts[0] : 'home';
  const args = parts.slice(1).map(decodeURIComponent);
  if (S.cleanup) { S.cleanup(); S.cleanup = null; }
  closeSheet();
  if (location.hash !== S.lastHash) { S.listLimit = 100; if (name !== 'list' || S.lastHash.split('/')[2] !== args[0]) S.listType = ''; }
  S.lastHash = location.hash;
  if (S.route === 'quiz' && name !== 'quiz') flushAll();
  S.route = name;
  const tab = ['home', 'banks', 'stats', 'me'].includes(name);
  document.body.classList.toggle('has-tab', tab);
  document.body.classList.toggle('in-quiz', name === 'quiz');
  $$('#tabbar a').forEach((a) => a.classList.toggle('on', a.dataset.tab === name));
  routes[name](...args);
  window.scrollTo(0, 0);
}

/* ============ 动作（点击事件） ============ */
const A = {
  go: (el) => { closeSheet(); go(el.dataset.to); },
  closeSheet,
  sheetYes: () => S.sheetYes && S.sheetYes(),
  sheetNo: closeSheet,
  prevQ, nextQ,

  /* ---- 首页 ---- */
  switchBank() {
    openSheet(`<h3>切换题库</h3><div class="list flat">${S.banks.map((b) => `<div class="item ${b.id === S.bankId ? 'on' : ''}" data-act="pickBank" data-id="${b.id}"><div class="item-ic">${icon(b.id === S.bankId ? 'check' : 'book')}</div><div class="grow"><b>${esc(b.name)}</b><small>${b.count} 题</small></div></div>`).join('')}</div>
      <button class="btn block" data-act="go" data-to="#/banks">管理题库</button>`);
  },
  async pickBank(el) { await selectBank(el.dataset.id); closeSheet(); route(); },
  async resume() {
    const s = S.resume;
    if (!s) return;
    if (s.bankId !== S.bankId) await selectBank(s.bankId);
    S.session = s;
    go('#/quiz');
  },
  mode(el) {
    const m = el.dataset.m;
    const b = curBank();
    const all = S.qs.map((q) => q.id);
    if (!all.length && !['manage'].includes(m)) return toast('题库里还没有题目');
    switch (m) {
      case 'seq': return startSession({ mode: 'seq', title: '顺序练习', qids: all, startIdx: b.seqIdx || 0 });
      case 'random': return openRandomSheet();
      case 'chapter': {
        const m2 = new Map();
        for (const q of S.qs) { const k = q.chapter || '未分类'; const g = m2.get(k) || { n: 0, done: 0, ids: [] }; g.n++; g.ids.push(q.id); if (S.rec[q.id]?.a) g.done++; m2.set(k, g); }
        S.chapterList = [...m2.entries()];
        if (S.chapterList.length === 1 && S.chapterList[0][0] === '未分类') return toast('这个题库没有章节信息');
        return openSheet(`<h3>章节练习</h3><div class="list flat">${S.chapterList.map(([k, g], i) => `<div class="item" data-act="startChapter" data-i="${i}"><div class="grow"><b>${esc(k)}</b><small>${g.done}/${g.n} 已做</small><div class="pbar thin"><i style="width:${pct(g.done, g.n)}%"></i></div></div>${icon('chev')}</div>`).join('')}</div>`);
      }
      case 'type': {
        const types = TYPE_ORDER.map((t) => [t, S.qs.filter((q) => q.type === t)]).filter(([, l]) => l.length);
        return openSheet(`<h3>题型练习</h3><div class="list flat">${types.map(([t, l]) => `<div class="item" data-act="startType" data-t="${t}"><span class="badge t-${t}">${TYPE_NAMES[t]}</span><div class="grow"><b>${TYPE_NAMES[t]}题</b><small>${l.length} 题 · 已做 ${l.filter((q) => S.rec[q.id]?.a).length}</small></div>${icon('chev')}</div>`).join('')}</div>`);
      }
      case 'wrong': return go('#/list/wrong');
      case 'fav': return go('#/list/fav');
      case 'notes': return go('#/list/note');
      case 'manage': return go('#/list/all');
      case 'undone': return startSession({ mode: 'undone', title: '未做题', qids: all.filter((id) => !S.rec[id]?.a) });
      case 'srs': {
        const now = Date.now();
        const due = S.qs.filter((q) => { const r = S.rec[q.id]; return r?.a && (r.d || 0) <= now; }).sort((x, y) => (S.rec[x.id].d || 0) - (S.rec[y.id].d || 0)).map((q) => q.id);
        if (!due.length) return toast('暂时没有需要复习的题目 🎉');
        return startSession({ mode: 'srs', title: '智能复习', qids: due.slice(0, 100) });
      }
      case 'memo': return startSession({ mode: 'memo', title: '背题模式', qids: all, memorize: true, startIdx: b.memoIdx || 0 });
      case 'exam': return openExamSheet();
    }
  },
  startRandom(el) {
    const n = +el.dataset.n;
    let pool = S.qs.map((q) => q.id);
    if (n === -1) pool = pool.filter((id) => !S.rec[id]?.a);
    pool = shuffle(pool);
    if (n > 0) pool = pool.slice(0, n);
    startSession({ mode: 'random', title: '随机练习', qids: pool });
  },
  startRandomByType() {
    const counts = tcRead();
    const total = Object.values(counts).reduce((a, b) => a + b, 0);
    if (!total) return toast('请至少给一种题型设置抽题数量');
    const scope = $('#tc-scope').value;
    let picked = pickByType(scope, counts);
    if (!$('#rd-sorted').checked) picked = shuffle(picked);
    S.settings.randTypeCounts = counts; S.settings.randSorted = $('#rd-sorted').checked; put('settings', S.settings);
    startSession({ mode: 'random', title: '随机练习', qids: picked.map((q) => q.id) });
  },
  tcStep(el) {
    const inp = $(`.tc-in[data-t="${el.dataset.t}"]`);
    inp.value = Math.max(0, Math.min(+inp.max, (parseInt(inp.value) || 0) + Number(el.dataset.d)));
    tcUpdate();
  },
  tcMax(el) { const inp = $(`.tc-in[data-t="${el.dataset.t}"]`); inp.value = inp.max; tcUpdate(); },
  tcAll(el) { $$('.tc-in').forEach((i) => (i.value = el.dataset.v === 'max' ? i.max : 0)); tcUpdate(); },
  startChapter(el) { const [k, g] = S.chapterList[+el.dataset.i]; startSession({ mode: 'chapter', title: k, qids: g.ids }); },
  startType(el) { const t = el.dataset.t; startSession({ mode: 'type', title: TYPE_NAMES[t] + '题练习', qids: S.qs.filter((q) => q.type === t).map((q) => q.id) }); },
  startExam() {
    const minutes = Math.max(0, parseInt($('#ex-min').value) || 0);
    const counts = tcRead();
    const total = Object.values(counts).reduce((a, b) => a + b, 0);
    if (!total) return toast('请至少给一种题型设置题目数量');
    const picked = pickByType($('#tc-scope').value, counts);
    S.settings.examTypeCounts = counts; S.settings.examCount = total; S.settings.examMinutes = minutes; put('settings', S.settings);
    startSession({ mode: 'exam', title: '模拟考试', qids: picked.map((q) => q.id), exam: { minutes, endAt: minutes ? Date.now() + minutes * 60000 : 0 } });
  },

  /* ---- 答题 ---- */
  pick(el) {
    const s = S.session;
    if (!s || s.readonly || s.memorize) return;
    const q = curQ();
    const a = s.ans[q.id];
    if (a?.done) return;
    const v = el.dataset.v;
    if (q.type === 'multi') {
      const set = new Set(a?.v || '');
      set.has(v) ? set.delete(v) : set.add(v);
      s.ans[q.id] = { v: [...set].sort().join('') };
      if (S.settings.vibrate && navigator.vibrate) navigator.vibrate(5);
      renderQuiz(); saveSession();
      return;
    }
    const val = q.type === 'judge' ? v === '1' : v;
    if (s.exam) {
      s.ans[q.id] = { v: val };
      renderQuiz(); saveSession();
      if (S.settings.autoNext && s.idx < s.qids.length - 1) {
        clearTimeout(S.autoT);
        S.autoT = setTimeout(() => { if (S.session === s && curQ()?.id === q.id) nextQ(); }, 250);
      }
      return;
    }
    answer(q, val);
  },
  submitQ() {
    const s = S.session, q = curQ();
    const a = s.ans[q.id];
    if (q.type === 'multi') { if (!a?.v) return toast('请先选择答案'); answer(q, a.v); }
    else if (q.type === 'fill') {
      const v = $$('.fill-in').map((i) => i.value.trim());
      if (v.every((x) => !x)) return toast('请先填写答案');
      answer(q, v);
    } else if (q.type === 'short') {
      s.ans[q.id] = { v: $('#short-in')?.value || '', shown: true };
      renderQuiz(); saveSession();
    }
  },
  selfGrade(el) {
    const s = S.session, q = curQ();
    const ok = el.dataset.ok === '1';
    const a = s.ans[q.id] || (s.ans[q.id] = {});
    a.ok = ok; a.done = true;
    today().t += Math.min(300, (Date.now() - S.qShownAt) / 1000);
    record(q, ok); feedback(ok); renderQuiz(); saveSession();
  },
  toggleFav() {
    const q = curQ();
    const r = S.rec[q.id] || (S.rec[q.id] = {});
    r.f = !r.f;
    saveRec(); renderQuiz();
    toast(r.f ? '已收藏' : '已取消收藏', { duration: 1000 });
  },
  async editNote() {
    const q = curQ();
    const r = S.rec[q.id] || (S.rec[q.id] = {});
    const v = await promptBox('我的笔记', r.n || '', { multiline: true, placeholder: '记录解题思路、易错点…' });
    if (v == null) return;
    if (v.trim()) r.n = v.trim(); else delete r.n;
    saveRec();
    if (S.route === 'quiz') renderQuiz();
  },
  toggleMemorize() { const s = S.session; s.memorize = !s.memorize; toast(s.memorize ? '背题模式：直接显示答案' : '答题模式', { duration: 1200 }); renderQuiz(); saveSession(); },
  async quizBack() {
    const s = S.session;
    if (s?.exam && !(await confirmBox('考试进度和剩余时间会保留，可在首页继续。确定退出吗？', { ok: '退出', title: '退出考试' }))) return;
    flushAll();
    go(s?.returnTo && !s.returnTo.startsWith('#/quiz') ? s.returnTo : '#/home');
  },
  openCard() {
    const s = S.session;
    let ok = 0, bad = 0, done = 0;
    const cells = s.qids.map((id, i) => {
      const a = s.ans[id];
      let c = '';
      if (s.exam) { if (isAnswered(a)) { c = 'done'; done++; } }
      else if (a?.done || s.readonly) { if (a?.ok) { c = 'ok'; ok++; } else if (a && (a.done || isAnswered(a))) { c = 'bad'; bad++; } }
      if (i === s.idx) c += ' cur';
      return `<button class="cell ${c}" data-act="jump" data-i="${i}">${i + 1}</button>`;
    }).join('');
    const sh = openSheet(`<h3>答题卡 <small class="muted">${s.idx + 1}/${s.qids.length}</small></h3>
      <div class="card-legend">${s.exam ? `<span><i class="cell done"></i>已答 ${done}</span><span><i class="cell"></i>未答 ${s.qids.length - done}</span>`
        : `<span><i class="cell ok"></i>答对 ${ok}</span><span><i class="cell bad"></i>答错 ${bad}</span><span><i class="cell"></i>未答 ${s.qids.length - ok - bad}</span>`}</div>
      <div class="card-grid">${cells}</div>
      ${s.exam ? `<button class="btn primary block" data-act="submitExam">交卷</button>` : !s.readonly ? `<button class="btn block" data-act="finishSession">结束本轮练习</button>` : ''}`);
    $('.cell.cur', sh)?.scrollIntoView({ block: 'center' });
  },
  jump(el) { closeSheet(); S.session.idx = +el.dataset.i; afterNav(); },
  submitExam: () => { closeSheet(); submitExam(false); },
  finishSession() {
    const s = S.session;
    closeSheet();
    if (s.readonly) return go(s.returnTo || '#/home');
    const done = s.qids.map((id) => s.ans[id]).filter((a) => a?.done);
    const c = done.filter((a) => a.ok).length;
    S.lastWrong = s.qids.filter((id) => s.ans[id]?.done && s.ans[id].ok === false);
    if (s.mode === 'seq' || s.mode === 'memo') { const b = curBank(); if (b) { b[s.mode === 'seq' ? 'seqIdx' : 'memoIdx'] = 0; saveBanks(); } }
    clearResume();
    const p = pct(c, done.length);
    openSheet(`<div class="finish"><div class="big-emoji">${!done.length ? '📖' : p >= 90 ? '🏆' : p >= 60 ? '👍' : '💪'}</div><h3>本轮练习完成</h3>
      <div class="kpis"><div><b>${done.length}</b><span>已答</span></div><div><b>${c}</b><span>答对</span></div><div><b>${p}%</b><span>正确率</span></div></div></div>
      ${S.lastWrong.length ? `<button class="btn primary block" data-act="redoWrong">重做本轮错题（${S.lastWrong.length}）</button>` : ''}
      <button class="btn block" data-act="restartSession">再来一轮</button>
      <button class="btn block" data-act="go" data-to="#/home">返回首页</button>`);
  },
  redoWrong() { startSession({ mode: 'redo', title: '错题重做', qids: S.lastWrong }); },
  restartSession() {
    const s = S.session;
    startSession({ mode: s.mode, title: s.title, qids: s.mode === 'random' ? shuffle(s.qids) : s.qids, memorize: s.memorize });
  },

  /* ---- 题库管理 ---- */
  async useBank(el) {
    if (el.dataset.id === S.bankId) return;
    await selectBank(el.dataset.id);
    toast('已切换到「' + curBank().name + '」');
    vBanks();
  },
  bankMenu(el) {
    const b = S.banks.find((x) => x.id === el.dataset.id);
    const it = (a, ic, label, cls = '') => `<button class="item ${cls}" data-act="bankAction" data-a="${a}" data-id="${b.id}"><div class="item-ic">${icon(ic)}</div><div class="grow"><b>${label}</b></div></button>`;
    openSheet(`<h3>${esc(b.name)}</h3><div class="list flat">
      ${b.id !== S.bankId ? it('use', 'check', '设为当前题库') : ''}
      ${it('manage', 'edit', '管理题目（添加/编辑/删除）')}
      ${it('rename', 'text', '重命名')}
      ${it('json', 'download', '导出为 JSON（可放到仓库 banks/ 目录）')}
      ${it('xlsx', 'download', '导出为 Excel')}
      ${it('reset', 'refresh', '重置做题记录')}
      ${it('delete', 'trash', '删除题库', 'danger-row')}</div>`);
  },
  async bankAction(el) {
    const id = el.dataset.id, a = el.dataset.a;
    const b = S.banks.find((x) => x.id === id);
    closeSheet();
    const qs = id === S.bankId ? S.qs : (await kv.get('bank:' + id)) || [];
    if (a === 'use') { await selectBank(id); vBanks(); }
    else if (a === 'manage') { await selectBank(id); go('#/list/all'); }
    else if (a === 'rename') {
      const v = await promptBox('重命名题库', b.name);
      if (v && v.trim()) { b.name = v.trim(); saveBanks(); vBanks(); }
    } else if (a === 'json') saveFile(`${b.name}.json`, bankJSON(b.name, b.desc, qs));
    else if (a === 'xlsx') exportXlsx(`${b.name}.xlsx`, questionsToRows(qs));
    else if (a === 'reset') {
      if (!(await confirmBox(`清空「${b.name}」的全部做题记录、错题、收藏和笔记？`, { ok: '重置', danger: true }))) return;
      if (id === S.bankId) { S.rec = {}; saveRec(); saveRec.flush(); } else await kv.set('rec:' + id, {});
      b.seqIdx = 0; b.memoIdx = 0; saveBanks();
      if (S.resume?.bankId === id) { S.session = null; clearResume(); }
      toast('已重置');
    } else if (a === 'delete') {
      if (!(await confirmBox(`删除题库「${b.name}」及其做题记录？此操作不可恢复。`, { ok: '删除', danger: true }))) return;
      await kv.del('bank:' + id); await kv.del('rec:' + id);
      S.banks = S.banks.filter((x) => x.id !== id);
      await kv.set('banks', S.banks);
      if (S.resume?.bankId === id) { S.session = null; clearResume(); }
      if (id === S.bankId) await selectBank(S.banks[0]?.id);
      toast('已删除'); vBanks();
    }
  },
  async addBuiltin(el) {
    const it = S.builtins[+el.dataset.i];
    el.disabled = true; el.textContent = '下载中…';
    try {
      const res = await fetchBuiltin(it);
      if (!res.questions.length) throw new Error('题库文件中没有识别到题目');
      const has = S.banks.find((b) => b.src === 'builtin:' + it.file);
      if (has) {
        const { list } = dedupe(res.questions);
        if (has.id === S.bankId) await setQs(list);
        else { await kv.set('bank:' + has.id, list); has.count = list.length; has.updatedAt = Date.now(); saveBanks(); }
        toast(`已更新，共 ${list.length} 题（做题记录已保留）`);
      } else {
        const r = await addBank({ name: it.name || res.name || it.file, desc: it.desc || res.desc || '', questions: res.questions, src: 'builtin:' + it.file });
        if (!S.bankId) await selectBank(r.id);
        toast(`已添加 ${r.count} 题`);
      }
      if (res.errors?.length) toast(`${res.errors.length} 道题格式有误被跳过`);
    } catch (e) { toast('失败：' + e.message); }
    if (S.route === 'banks') vBanks();
  },

  /* ---- 导入 ---- */
  importTab(el) {
    if ($('#paste-in')) S.pasteDraft = $('#paste-in').value;
    if ($('#url-in')) S.urlDraft = $('#url-in').value;
    S.importTab = el.dataset.t; vImport();
  },
  async parsePaste() {
    const text = $('#paste-in').value;
    S.pasteDraft = text;
    if (!text.trim()) return toast('请先粘贴题目文本');
    try { showPreview(await parseByName('paste.txt', async () => text), '粘贴的题库'); } catch (e) { toast('解析失败：' + e.message); }
  },
  async fetchUrl(el) {
    let url = $('#url-in').value.trim();
    S.urlDraft = url;
    if (!/^https?:\/\//i.test(url)) return toast('请输入以 http(s):// 开头的网址');
    const gh = url.match(/^https:\/\/github\.com\/([^/]+)\/([^/]+)\/blob\/(.+)$/);
    if (gh) url = `https://raw.githubusercontent.com/${gh[1]}/${gh[2]}/${gh[3]}`;
    el.disabled = true; el.textContent = '获取中…';
    try {
      const r = await fetch(url);
      if (!r.ok) throw new Error('HTTP ' + r.status);
      const name = decodeURIComponent(url.split(/[?#]/)[0].split('/').pop() || '网络题库');
      showPreview(await parseByName(name, () => r.text(), () => r.arrayBuffer()), name.replace(/\.[^.]+$/, ''));
    } catch (e) { toast('获取失败：' + e.message + '（可能是网址错误或不允许跨域）'); }
    el.disabled = false; el.textContent = '获取并识别';
  },
  async confirmImport(el) {
    const p = S.pending;
    if (!p) return;
    el.disabled = true;
    const target = $('#imp-target').value;
    if (target === 'new') {
      const r = await addBank({ name: $('#imp-name').value.trim() || p.name, desc: p.desc || '', questions: p.questions });
      await selectBank(r.id);
      toast(`导入成功：${r.count} 题${r.dup ? `（去除重复 ${r.dup} 题）` : ''}`);
    } else {
      const r = await appendToBank(target, p.questions);
      await selectBank(target);
      toast(`已追加 ${r.count} 题${r.dup ? `（跳过重复 ${r.dup} 题）` : ''}`);
    }
    S.pending = null; S.pasteDraft = '';
    go('#/home');
  },
  downloadTemplate(el) {
    const k = el.dataset.k;
    if (k === 'xlsx') exportXlsx('题库模板.xlsx', TPL_ROWS);
    else if (k === 'csv') saveFile('题库模板.csv', toCSV(TPL_ROWS), 'text/csv');
    else if (k === 'txt') saveFile('题库模板.txt', TPL_TXT, 'text/plain');
    else saveFile('题库模板.json', JSON.stringify(TPL_JSON, null, 2));
  },

  /* ---- 列表 ---- */
  listType(el) { S.listType = el.dataset.t; S.listLimit = 100; vList(S.listKind); },
  listMore() { S.listLimit += 200; const y = window.scrollY; vList(S.listKind); window.scrollTo(0, y); },
  openItem(el) {
    const kind = S.listKind;
    startSession({ mode: 'list', title: LISTS[kind].title, qids: S.listIds, startIdx: +el.dataset.i, memorize: kind === 'all' });
  },
  practiceList() {
    const kind = S.listKind;
    startSession({ mode: 'list', title: LISTS[kind].title, qids: S.listIds, memorize: kind === 'all' });
  },
  editQ(el) { go('#/edit/' + encodeURIComponent(el.dataset.id)); },
  unWrong(el) { const r = S.rec[el.dataset.id]; if (r) { r.wb = false; saveRec(); } toast('已移出错题本', { duration: 1000 }); vList('wrong'); },
  unFav(el) { const r = S.rec[el.dataset.id]; if (r) { r.f = false; saveRec(); } vList('fav'); },
  async clearList() {
    const kind = S.listKind;
    const label = { wrong: '错题本', fav: '收藏', note: '笔记' }[kind];
    if (!(await confirmBox(`确定清空当前列表中的 ${S.listIds.length} 条${label}吗？`, { ok: '清空', danger: true }))) return;
    for (const id of S.listIds) {
      const r = S.rec[id];
      if (!r) continue;
      if (kind === 'wrong') r.wb = false; else if (kind === 'fav') r.f = false; else delete r.n;
    }
    saveRec(); vList(kind);
  },
  exportList() {
    const b = curBank();
    const title = LISTS[S.listKind].title;
    const qs = S.listIds.map((id) => S.qmap.get(id));
    openSheet(`<h3>导出 ${qs.length} 题</h3><div class="list flat">
      <button class="item" data-act="exportListAs" data-f="json"><div class="item-ic">${icon('file')}</div><div class="grow"><b>JSON</b><small>可再次导入，或放到仓库 banks/ 目录</small></div></button>
      <button class="item" data-act="exportListAs" data-f="xlsx"><div class="item-ic">${icon('grid')}</div><div class="grow"><b>Excel</b><small>方便打印、编辑</small></div></button></div>`);
    S.exportCtx = { name: `${b.name}-${title}`, qs };
  },
  exportListAs(el) {
    const { name, qs } = S.exportCtx;
    closeSheet();
    if (el.dataset.f === 'json') saveFile(name + '.json', bankJSON(name, '', qs));
    else exportXlsx(name + '.xlsx', questionsToRows(qs));
  },
  openSearch(el) { startSession({ mode: 'search', title: '搜索结果', qids: S.listIds, startIdx: +el.dataset.i, memorize: true }); },
  searchPractice() { startSession({ mode: 'search', title: '搜索结果练习', qids: S.listIds }); },

  /* ---- 编辑题目 ---- */
  addOpt() { readEditForm(); S.editing.options.push(''); renderEditForm(); },
  delOpt(el) {
    readEditForm();
    const q = S.editing, i = +el.dataset.i;
    if (q.options.length <= 2) return toast('至少保留 2 个选项');
    q.options.splice(i, 1);
    q.answer = [...q.answer].map((L) => LETTERS.indexOf(L)).filter((x) => x !== i).map((x) => LETTERS[x > i ? x - 1 : x]).join('');
    renderEditForm();
  },
  async saveQ() {
    readEditForm();
    const q = S.editing;
    const raw = { type: q.type, stem: q.stem, analysis: q.analysis, chapter: q.chapter, answer: q.answer, options: [] };
    if (q.id) raw.id = q.id;
    if (q.type === 'single' || q.type === 'multi') {
      const keep = [];
      q.options.forEach((o, i) => { if (o.trim()) keep.push(i); });
      raw.options = keep.map((i) => q.options[i].trim());
      raw.answer = [...q.answer].map((L) => keep.indexOf(LETTERS.indexOf(L))).filter((i) => i >= 0).map((i) => LETTERS[i]).join('');
    }
    if (q.type === 'judge') raw.answer = q.answer ? '对' : '错';
    const r = normalizeQuestion(raw);
    if (r.error) return toast(r.error);
    const nq = r.q;
    if (!q.id && S.qmap.has(nq.id)) return toast('题库中已存在相同的题目');
    const list = q.id ? S.qs.map((x) => (x.id === q.id ? nq : x)) : S.qs.concat(nq);
    await setQs(list);
    S.lastChapter = nq.chapter;
    toast('已保存');
    if (q.id) go('#/list/all');
    else vEdit('new');
  },
  async deleteQ() {
    const q = S.editing;
    if (!(await confirmBox('确定删除这道题吗？', { ok: '删除', danger: true }))) return;
    delete S.rec[q.id]; saveRec();
    await setQs(S.qs.filter((x) => x.id !== q.id));
    toast('已删除');
    go('#/list/all');
  },

  /* ---- 考试结果 ---- */
  async reviewExam(el) {
    const e = S.exams.find((x) => x.id === el.dataset.id);
    if (!(await ensureExamBank(e))) return;
    const qids = (el.dataset.only ? e.wrongIds : e.qids).filter((id) => S.qmap.has(id));
    const ans = {};
    for (const id of qids) { const v = e.ans[id]; ans[id] = { v, ok: check(S.qmap.get(id), v), done: true }; }
    startSession({ mode: 'review', title: el.dataset.only ? '错题解析' : '全部解析', qids, readonly: true, ans, opt: e.opt });
  },
  async retryExamWrong(el) {
    const e = S.exams.find((x) => x.id === el.dataset.id);
    if (!(await ensureExamBank(e))) return;
    startSession({ mode: 'redo', title: '考试错题重练', qids: e.wrongIds.filter((id) => S.qmap.has(id)) });
  },
  async examAgain(el) {
    const e = S.exams.find((x) => x.id === el.dataset.id);
    if (!(await ensureExamBank(e))) return;
    openExamSheet();
  },

  /* ---- 设置 ---- */
  async install() {
    const e = S.installEvt;
    if (!e) return;
    e.prompt();
    const r = await e.userChoice;
    S.installEvt = null;
    if (r.outcome === 'accepted') toast('安装成功');
    vMe();
  },
  async checkUpdate() {
    const reg = await navigator.serviceWorker?.getRegistration();
    if (!reg) return toast('当前环境不支持离线缓存');
    toast('正在检查更新…', { duration: 1200 });
    await reg.update().catch(() => {});
    setTimeout(() => { if (!reg.installing && !reg.waiting) toast('已是最新版本'); }, 1500);
  },
  async exportBackup() {
    flushAll();
    await new Promise((r) => setTimeout(r, 200));
    const data = {};
    for (const k of await kv.keys()) data[k] = await kv.get(k);
    saveFile(`刷题宝备份-${dayKey()}.json`, JSON.stringify({ app: 'shuatibao-backup', version: 1, at: Date.now(), data }));
    toast('备份已导出');
  },
  async resetBankRecords() {
    const b = curBank();
    if (!b) return toast('当前没有题库');
    A.bankAction({ dataset: { id: b.id, a: 'reset' } });
  },
  async clearAll() {
    if (!(await confirmBox('将删除所有题库、做题记录、考试记录和设置，且不可恢复。建议先导出备份。', { ok: '全部清空', danger: true, title: '清空全部数据' }))) return;
    S.frozen = true;
    await kv.clear();
    location.reload();
  },
};
async function ensureExamBank(e) {
  if (!e) return false;
  if (e.bankId !== S.bankId) {
    if (!S.banks.find((b) => b.id === e.bankId)) { toast('该考试所属的题库已被删除'); return false; }
    await selectBank(e.bankId);
  }
  return true;
}
/* ---- 按题型设置抽题数量（随机练习 / 模拟考试共用） ---- */
const scopeFilter = (scope) =>
  scope === 'undone' ? (q) => !S.rec[q.id]?.a
  : scope === 'wrong' ? (q) => !!S.rec[q.id]?.wb
  : scope.startsWith('ch:') ? (q) => (q.chapter || '未分类') === scope.slice(3)
  : () => true;
function scopeCounts(scope, types) {
  const f = scopeFilter(scope), c = {};
  for (const q of S.qs) if (types.includes(q.type) && f(q)) c[q.type] = (c[q.type] || 0) + 1;
  return c;
}
function pickByType(scope, counts) {
  const f = scopeFilter(scope), out = [];
  for (const t of TYPE_ORDER) {
    const n = counts[t] || 0;
    if (n) out.push(...shuffle(S.qs.filter((q) => q.type === t && f(q))).slice(0, n));
  }
  return out;
}
function scopeSelect() {
  const chapters = [...new Set(S.qs.map((q) => q.chapter || '未分类'))];
  return `<label class="field"><span>出题范围</span><select id="tc-scope" class="inp" data-change="tcScope"><option value="all">全部题目</option><option value="undone">只出未做过的题</option><option value="wrong">只出错题本中的题</option>
    ${chapters.length > 1 ? chapters.map((c) => `<option value="ch:${esc(c)}">章节：${esc(c)}</option>`).join('') : ''}</select></label>`;
}
function typePicker(types, avail, vals) {
  return `<div class="field"><span>各题型抽题数量</span><div class="tc">${types.map((t) => {
    const max = avail[t] || 0;
    return `<div class="tc-row"><span class="badge t-${t}">${TYPE_NAMES[t]}</span><span class="tc-avail">共 <b data-avail="${t}">${max}</b> 题</span>
      <div class="stepper"><button type="button" data-act="tcStep" data-t="${t}" data-d="-1" aria-label="减少">−</button><input class="tc-in" type="number" inputmode="numeric" min="0" max="${max}" data-t="${t}" data-change="tcClamp" value="${Math.min(vals[t] || 0, max)}"><button type="button" data-act="tcStep" data-t="${t}" data-d="1" aria-label="增加">+</button></div>
      <button type="button" class="tc-max" data-act="tcMax" data-t="${t}">全部</button></div>`;
  }).join('')}
    <div class="tc-total"><span>合计 <b id="tc-total">0</b> 题</span><span class="grow"></span><button type="button" class="tc-max" data-act="tcAll" data-v="0">清零</button><button type="button" class="tc-max" data-act="tcAll" data-v="max">全部最多</button></div></div></div>`;
}
function tcRead() {
  const o = {};
  $$('.tc-in').forEach((i) => (o[i.dataset.t] = Math.max(0, Math.min(+i.max, parseInt(i.value) || 0))));
  return o;
}
function tcUpdate() {
  const el = $('#tc-total');
  if (el) el.textContent = Object.values(tcRead()).reduce((a, b) => a + b, 0);
}
function openTypeSheet(title, types, saved, defaults, extraTop, extraBottom, action, actionLabel) {
  const avail = scopeCounts('all', types);
  const vals = {};
  for (const t of types) vals[t] = saved?.[t] ?? defaults[t] ?? 0;
  openSheet(`<h3>${title}</h3><div class="form">${extraTop}${scopeSelect()}${typePicker(types, avail, vals)}${extraBottom}</div>
    <button class="btn primary block" data-act="${action}">${actionLabel}</button>`);
  tcUpdate();
}
function openRandomSheet() {
  const types = TYPE_ORDER.filter((t) => S.qs.some((q) => q.type === t));
  const defaults = Object.fromEntries(types.map((t) => [t, 10]));
  openTypeSheet('随机练习', types, S.settings.randTypeCounts, defaults,
    `<div class="field"><span>快速开始</span><div class="grid-btns three">${[10, 20, 50, 100].map((n) => `<button type="button" class="btn sm" data-act="startRandom" data-n="${n}">随机 ${n} 题</button>`).join('')}<button type="button" class="btn sm" data-act="startRandom" data-n="0">全部打乱</button><button type="button" class="btn sm" data-act="startRandom" data-n="-1">只抽未做题</button></div></div>
     <div class="divider"><span>或按题型自定义</span></div>`,
    `<label class="chk"><input type="checkbox" id="rd-sorted" ${S.settings.randSorted ? 'checked' : ''}><span>按题型顺序排列（不勾选则打乱混排）</span></label>`,
    'startRandomByType', '开始练习');
}
function openExamSheet() {
  const types = TYPE_ORDER.filter((t) => t !== 'short' && S.qs.some((q) => q.type === t));
  if (!types.length) return toast('题库中没有可用于考试的客观题');
  // 默认：按各题型题量比例分配，总数为上次的考试题数
  const avail = scopeCounts('all', types);
  const sum = types.reduce((a, t) => a + avail[t], 0);
  const target = Math.min(S.settings.examCount || 50, sum);
  const defaults = Object.fromEntries(types.map((t) => [t, Math.round((avail[t] / sum) * target)]));
  openTypeSheet('模拟考试', types, S.settings.examTypeCounts, defaults,
    `<label class="field"><span>考试时长（分钟，0 = 不限时）</span><input id="ex-min" class="inp" type="number" inputmode="numeric" min="0" value="${S.settings.examMinutes}"></label>`,
    `<p class="muted sm">每种题型随机抽取，按题型顺序出题；满分 100 分。简答题需要自评，不计入考试。</p>`,
    'startExam', '开始考试');
}

/* ============ 表单变化事件 ============ */
const C = {
  setting(el) {
    const k = el.dataset.k;
    const v = el.type === 'checkbox' ? el.checked : el.dataset.type === 'num' ? Number(el.value) : el.value;
    S.settings[k] = v;
    put('settings', S.settings);
    if (k === 'theme' || k === 'fontSize') applyTheme();
  },
  async importFile(el) {
    const f = el.files[0];
    el.value = '';
    if (!f) return;
    const name = f.name.replace(/\.[^.]+$/, '');
    toast('正在识别…', { duration: 1000 });
    try { showPreview(await parseByName(f.name, () => readText(f), () => f.arrayBuffer()), name); }
    catch (e) { toast('解析失败：' + e.message, { duration: 4000 }); }
  },
  impTarget(el) { $('#imp-name-wrap').hidden = el.value !== 'new'; },
  tcClamp(el) { el.value = Math.max(0, Math.min(+el.max, parseInt(el.value) || 0)); tcUpdate(); },
  tcScope(el) {
    const ins = $$('.tc-in');
    const avail = scopeCounts(el.value, ins.map((i) => i.dataset.t));
    for (const i of ins) {
      const max = avail[i.dataset.t] || 0;
      i.max = max;
      $(`[data-avail="${i.dataset.t}"]`).textContent = max;
      if ((parseInt(i.value) || 0) > max) i.value = max;
    }
    tcUpdate();
  },
  editType(el) {
    readEditForm();
    const q = S.editing, nt = el.value, ot = q.type;
    q.type = nt;
    if (nt === 'single' || nt === 'multi') {
      if (ot !== 'single' && ot !== 'multi') { q.options = q.options?.length >= 2 ? q.options : ['', '', '', '']; q.answer = ''; }
      else if (nt === 'single') q.answer = String(q.answer).slice(0, 1);
    } else if (nt === 'judge') q.answer = true;
    else if (ot === 'judge' || ot === 'single' || ot === 'multi') q.answer = '';
    renderEditForm();
  },
  async restoreBackup(el) {
    const f = el.files[0];
    el.value = '';
    if (!f) return;
    try {
      const j = JSON.parse(await readText(f));
      if (j.app !== 'shuatibao-backup' || !j.data) throw new Error('不是有效的刷题宝备份文件');
      if (!(await confirmBox(`备份时间：${fmtDate(j.at)}。恢复会覆盖当前所有数据，确定继续吗？`, { ok: '恢复', danger: true, title: '恢复备份' }))) return;
      S.frozen = true;
      await kv.clear();
      for (const [k, v] of Object.entries(j.data)) await kv.set(k, v);
      toast('恢复成功，正在重新加载…');
      setTimeout(() => location.reload(), 800);
    } catch (e) { S.frozen = false; toast('恢复失败：' + e.message); }
  },
};

/* ============ 主题 ============ */
const mql = matchMedia('(prefers-color-scheme: dark)');
function applyTheme() {
  const t = S.settings.theme;
  const dark = t === 'dark' || (t === 'auto' && mql.matches);
  document.documentElement.dataset.theme = dark ? 'dark' : 'light';
  document.documentElement.style.setProperty('--fs', S.settings.fontSize + 'px');
  $('meta[name=theme-color]')?.setAttribute('content', dark ? '#0e1015' : '#f4f5fa');
}
mql.addEventListener?.('change', applyTheme);

/* ============ 全局事件 ============ */
document.addEventListener('click', (e) => {
  const el = e.target.closest('[data-act]');
  if (!el || el.disabled) return;
  const fn = A[el.dataset.act];
  if (fn) { e.preventDefault(); e.stopPropagation(); fn(el, e); }
});
document.addEventListener('change', (e) => {
  const el = e.target.closest('[data-change]');
  if (el && C[el.dataset.change]) C[el.dataset.change](el, e);
});
document.addEventListener('input', (e) => {
  const t = e.target;
  if (t.matches('.fill-in, #short-in') && S.route === 'quiz' && S.session) {
    const s = S.session, q = curQ();
    if (s.ans[q.id]?.done || s.ans[q.id]?.shown) return;
    s.ans[q.id] = { v: t.id === 'short-in' ? t.value : $$('.fill-in').map((i) => i.value) };
    saveSession();
  }
  if (t.matches('.tc-in')) tcUpdate();
  if (t.matches('input[type=range][data-k=fontSize]')) {
    document.documentElement.style.setProperty('--fs', t.value + 'px');
    const o = $('#fs-val'); if (o) o.textContent = t.value;
  }
});
document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape' && $('#sheet-root').classList.contains('open')) return closeSheet();
  if (S.route !== 'quiz' || !S.session || $('#sheet-root').classList.contains('open')) return;
  if (e.target.closest('input, textarea, select')) {
    if (e.key === 'Enter' && e.target.matches('.fill-in')) { e.preventDefault(); $('.qbar .primary')?.click(); }
    return;
  }
  if (e.metaKey || e.ctrlKey || e.altKey) return;
  const k = e.key;
  if (k === 'ArrowRight') nextQ();
  else if (k === 'ArrowLeft') prevQ();
  else if (k === 'Enter' || k === ' ') { e.preventDefault(); $('.qbar .primary')?.click(); }
  else if (/^[a-j1-9]$/i.test(k)) {
    const i = /\d/.test(k) ? +k - 1 : k.toUpperCase().charCodeAt(0) - 65;
    $$('.opt')[i]?.click();
  }
});
let touch0 = null;
view.addEventListener('touchstart', (e) => {
  if (S.route !== 'quiz' || e.touches.length > 1 || e.target.closest('input, textarea')) { touch0 = null; return; }
  const t = e.touches[0];
  touch0 = { x: t.clientX, y: t.clientY, t: Date.now() };
}, { passive: true });
view.addEventListener('touchend', (e) => {
  if (!touch0) return;
  const t = e.changedTouches[0];
  const dx = t.clientX - touch0.x, dy = t.clientY - touch0.y, dt = Date.now() - touch0.t;
  touch0 = null;
  if (Math.abs(dx) > 70 && Math.abs(dy) < 50 && dt < 600) (dx < 0 ? nextQ : prevQ)();
}, { passive: true });
document.addEventListener('visibilitychange', () => { if (document.hidden) flushAll(); });
window.addEventListener('pagehide', flushAll);
window.addEventListener('beforeinstallprompt', (e) => { e.preventDefault(); S.installEvt = e; if (S.route === 'me') vMe(); });
window.addEventListener('hashchange', route);

/* ============ Service Worker ============ */
function registerSW() {
  if (!('serviceWorker' in navigator) || location.protocol === 'file:') return;
  navigator.serviceWorker.register('./sw.js').then((reg) => {
    reg.addEventListener('updatefound', () => {
      const nw = reg.installing;
      nw?.addEventListener('statechange', () => {
        if (nw.state === 'activated' && S.hadController) toast('新版本已就绪', { action: '刷新', onAction: () => location.reload(), duration: 8000 });
      });
    });
  }).catch((e) => console.warn('SW 注册失败', e));
  S.hadController = !!navigator.serviceWorker.controller;
}

/* ============ 启动 ============ */
async function init() {
  $('#tabbar').innerHTML = [['home', '首页', 'home'], ['banks', '题库', 'book'], ['stats', '统计', 'chart'], ['me', '我的', 'user']]
    .map(([k, n, ic]) => `<a href="#/${k}" data-tab="${k}">${icon(ic)}<span>${n}</span></a>`).join('');
  try {
    S.settings = { ...DEFAULTS, ...((await kv.get('settings')) || {}) };
    applyTheme();
    S.banks = (await kv.get('banks')) || [];
    S.daily = (await kv.get('daily')) || {};
    S.exams = (await kv.get('exams')) || [];
    S.resume = (await kv.get('session')) || null;
    if (!(await kv.get('inited'))) {
      await loadBuiltins();
      for (const it of S.builtins.filter((x) => x.default)) {
        try {
          const res = await fetchBuiltin(it);
          if (res.questions.length) await addBank({ name: it.name || res.name, desc: it.desc || res.desc || '', questions: res.questions, src: 'builtin:' + it.file });
        } catch (e) { console.warn('内置题库加载失败', it.file, e); }
      }
      await kv.set('inited', true);
    }
    const last = await kv.get('currentBank');
    await selectBank(S.banks.find((b) => b.id === last) ? last : S.banks[0]?.id);
    navigator.storage?.persist?.().catch(() => {});
  } catch (e) {
    console.error(e);
    view.innerHTML = `<div class="page">${empty('数据加载失败：' + e.message + '。如果在无痕模式下，请切换到普通模式。')}</div>`;
    return;
  }
  $('#splash')?.remove();
  route();
  registerSW();
}
init();
