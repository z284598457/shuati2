// 题库解析：JSON / CSV / Excel 行 / 纯文本 → 统一题目结构
// 题目结构：{ id, type: single|multi|judge|fill|short, stem, options[], answer, analysis, chapter }
//   single/multi: answer = 'A' / 'ABD'   judge: answer = true/false
//   fill: answer = ['空1答案|可选答案', '空2答案']   short: answer = '参考答案文本'

export const LETTERS = 'ABCDEFGHIJ';
export const TYPE_NAMES = { single: '单选', multi: '多选', judge: '判断', fill: '填空', short: '简答' };
export const TYPE_ORDER = ['single', 'multi', 'judge', 'fill', 'short'];

const TYPE_ALIAS = {
  single: 'single', radio: 'single', choice: 'single', '单选': 'single', '单选题': 'single', '单项选择': 'single', '单项选择题': 'single', '选择': 'single', '选择题': 'single',
  multi: 'multi', multiple: 'multi', checkbox: 'multi', '多选': 'multi', '多选题': 'multi', '多项选择': 'multi', '多项选择题': 'multi', '不定项': 'multi', '不定项选择': 'multi', '不定项选择题': 'multi',
  judge: 'judge', tf: 'judge', truefalse: 'judge', bool: 'judge', boolean: 'judge', '判断': 'judge', '判断题': 'judge', '是非题': 'judge',
  fill: 'fill', blank: 'fill', '填空': 'fill', '填空题': 'fill',
  short: 'short', essay: 'short', qa: 'short', '简答': 'short', '简答题': 'short', '问答': 'short', '问答题': 'short', '论述': 'short', '论述题': 'short', '名词解释': 'short', '主观题': 'short',
};

export function typeOf(s) {
  if (s == null) return '';
  return TYPE_ALIAS[String(s).trim().toLowerCase().replace(/\s/g, '')] || '';
}

export function hashStr(s) {
  let h1 = 0x811c9dc5, h2 = 0x5bd1e995;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    h1 = Math.imul(h1 ^ c, 16777619);
    h2 = Math.imul(h2 ^ c, 2246822507);
    h2 ^= h2 >>> 13;
  }
  return (h1 >>> 0).toString(36) + (h2 >>> 0).toString(36);
}

const TRUE_SET = new Set(['对', '正确', '√', '✓', '✔', 't', 'true', 'yes', 'y', '是', '1', 'right', '对的']);
const FALSE_SET = new Set(['错', '错误', '×', '✗', '✘', 'x', 'f', 'false', 'no', 'n', '否', '0', 'wrong', '错的']);

export function judgeVal(v) {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v === 1 ? true : v === 0 ? false : null;
  const s = String(v ?? '').trim().toLowerCase().replace(/[。.!！\s]/g, '');
  if (TRUE_SET.has(s)) return true;
  if (FALSE_SET.has(s)) return false;
  return null;
}

const uniqSort = (arr) => [...new Set(arr)].sort().join('');
const cut = (s) => (s.length > 24 ? s.slice(0, 24) + '…' : s);

function toLetters(ans, options) {
  if (ans == null) return '';
  if (typeof ans === 'number') ans = [ans];
  if (Array.isArray(ans)) {
    if (ans.length && ans.every((x) => typeof x === 'number' || /^\d+$/.test(String(x).trim()))) {
      const nums = ans.map(Number);
      const base = nums.includes(0) ? 0 : 1;
      return uniqSort(nums.map((n) => LETTERS[n - base]).filter(Boolean));
    }
    ans = ans.join('');
  }
  const s = String(ans).trim();
  if (!s) return '';
  if (!/^[A-Ja-j\s,，、;；]+$/.test(s)) {
    const idx = options.findIndex((o) => String(o).trim() === s);
    if (idx >= 0) return LETTERS[idx];
  }
  if (/^\d+(\s*[,，、\s]\s*\d+)*$/.test(s)) {
    return uniqSort(s.split(/[,，、\s]+/).map((n) => LETTERS[Number(n) - 1]).filter(Boolean));
  }
  return uniqSort([...s.toUpperCase().replace(/[^A-J]/g, '')]);
}

export function countBlanks(stem) {
  return (String(stem).match(/_{2,}|＿{2,}|[（(]\s*[)）]/g) || []).length;
}

function toFill(ans, stem) {
  let arr;
  if (Array.isArray(ans)) arr = ans.map((a) => (Array.isArray(a) ? a.join('|') : String(a ?? '')));
  else {
    const s = String(ans ?? '').trim();
    arr = s.split(/\s*(?:[;；]|\|\||\n)\s*/);
    const blanks = countBlanks(stem);
    if (arr.length === 1 && blanks > 1) {
      const parts = s.split(/\s*[,，、]\s*/);
      if (parts.length === blanks) arr = parts;
    }
  }
  return arr.map((x) => x.trim()).filter(Boolean);
}

function splitInlineOptions(s) {
  return s.split(/\s+(?=[(（]?[B-J]\s*[、.．:：)）])/);
}

function inferType(stem, options, answer) {
  if (options.length >= 2) {
    if (options.length === 2 && options.every((o) => judgeVal(o) !== null)) return 'judge';
    return toLetters(answer, options).length > 1 ? 'multi' : 'single';
  }
  if (judgeVal(Array.isArray(answer) ? answer[0] : answer) !== null && !/_{2,}|＿/.test(stem)) return 'judge';
  if (countBlanks(stem) > 0) return 'fill';
  const s = Array.isArray(answer) ? answer.join('') : String(answer ?? '');
  return s.length <= 20 && !/\n/.test(s) ? 'fill' : 'short';
}

const pick = (o, keys) => {
  for (const k of keys) if (o[k] != null && o[k] !== '') return o[k];
  return undefined;
};
const OPT_PREFIX = /^[(（]?[A-Ja-j]\s*[.．、:：)）]\s*/;

export function normalizeQuestion(raw, def = {}) {
  if (!raw || typeof raw !== 'object') return { error: '不是有效的题目对象' };
  const stem = String(pick(raw, ['stem', 'question', 'title', 'content', '题干', '题目', '问题', '试题']) ?? '').trim();
  if (!stem) return { error: '缺少题干' };

  let options = pick(raw, ['options', 'choices', 'option', 'items', '选项']) ?? [];
  if (typeof options === 'string') {
    options = /\n|\|/.test(options) ? options.split(/\s*(?:\r?\n|\|)\s*/) : splitInlineOptions(options.trim());
  } else if (options && !Array.isArray(options) && typeof options === 'object') {
    options = Object.keys(options).sort().map((k) => options[k]);
  }
  if (!Array.isArray(options)) options = [];
  if (!options.length) {
    for (const L of LETTERS) {
      const v = pick(raw, [L, L.toLowerCase(), '选项' + L, 'option' + L, 'option_' + L.toLowerCase()]);
      if (v != null) options.push(v);
    }
  }
  options = options.map((o) => String(o ?? '').trim().replace(OPT_PREFIX, '').trim()).filter(Boolean);

  const answer = pick(raw, ['answer', 'answers', 'key', 'correct', '答案', '正确答案', '参考答案']);
  let type = typeOf(pick(raw, ['type', 'qtype', 'kind', '题型', '类型']));
  if (!type || ((type === 'short' || type === 'fill') && options.length >= 2)) type = inferType(stem, options, answer);
  const analysis = String(pick(raw, ['analysis', 'explanation', 'explain', '解析', '答案解析', '分析', '说明']) ?? '').trim();
  const chapter = String(pick(raw, ['chapter', 'section', 'category', 'unit', '章节', '分类', '科目', '知识点']) ?? def.chapter ?? '').trim();
  const q = { id: '', type, stem, options: [], answer: null, analysis, chapter };

  switch (type) {
    case 'single':
    case 'multi': {
      if (options.length < 2) return { error: '选择题至少需要 2 个选项：' + cut(stem) };
      const L = toLetters(answer, options);
      if (!L) return { error: '缺少答案：' + cut(stem) };
      if ([...L].some((c) => LETTERS.indexOf(c) >= options.length)) return { error: `答案 ${L} 超出选项范围：` + cut(stem) };
      if (L.length > 1) q.type = 'multi';
      q.options = options;
      q.answer = L;
      break;
    }
    case 'judge': {
      const a0 = Array.isArray(answer) ? answer[0] : answer;
      let v = judgeVal(a0);
      if (v === null) {
        const L = String(a0 ?? '').trim().toUpperCase();
        if (options.length >= 2 && /^[A-J]$/.test(L)) v = judgeVal(options[LETTERS.indexOf(L)]);
        if (v === null && L === 'A') v = true;
        if (v === null && L === 'B') v = false;
      }
      if (v === null) return { error: '判断题答案无法识别：' + cut(stem) };
      q.answer = v;
      break;
    }
    case 'fill': {
      const a = toFill(answer, stem);
      if (!a.length) return { error: '缺少答案：' + cut(stem) };
      q.answer = a;
      break;
    }
    default:
      q.type = 'short';
      q.answer = Array.isArray(answer) ? answer.join('\n') : String(answer ?? '').trim();
  }
  q.id = raw.id != null && raw.id !== '' ? String(raw.id) : 'h' + hashStr(q.type + '|' + stem + '|' + q.options.join('|'));
  return { q };
}

function normalizeList(list, def, label = (i) => `第 ${i + 1} 题`) {
  const questions = [], errors = [];
  list.forEach((raw, i) => {
    const r = normalizeQuestion(raw, def);
    if (r.q) questions.push(r.q);
    else errors.push(`${label(i)}：${r.error}`);
  });
  return { questions, errors };
}

/* ---------------- JSON ---------------- */
export function parseJSON(text) {
  let data = JSON.parse(String(text).replace(/^﻿/, ''));
  let name = '', desc = '';
  if (data && !Array.isArray(data)) {
    name = data.name || data.title || '';
    desc = data.desc || data.description || '';
    data = data.questions || data.items || data.list || data.data || [];
  }
  if (!Array.isArray(data)) throw new Error('JSON 中没有找到题目数组（questions）');
  return { name, desc, ...normalizeList(data) };
}

/* ---------------- CSV / Excel ---------------- */
export function parseCSVRows(text) {
  text = String(text).replace(/^﻿/, '');
  const first = text.slice(0, text.indexOf('\n') >>> 0);
  const delim = (first.match(/\t/g) || []).length > (first.match(/,/g) || []).length ? '\t' : ',';
  const rows = [];
  let row = [], field = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; } else q = false;
      } else field += c;
    } else if (c === '"' && field === '') q = true;
    else if (c === delim) { row.push(field); field = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(field); rows.push(row); row = []; field = '';
    } else field += c;
  }
  if (field !== '' || row.length) { row.push(field); rows.push(row); }
  return rows.filter((r) => r.some((x) => String(x).trim() !== ''));
}

export function parseCSV(text) {
  return rowsToQuestions(parseCSVRows(text));
}

const HEADERS = {
  type: ['题型', '类型', '题目类型', 'type', 'questiontype'],
  stem: ['题干', '题目', '问题', '试题', '题目内容', 'stem', 'question', 'title', 'content'],
  answer: ['答案', '正确答案', '参考答案', '标准答案', 'answer', 'key'],
  analysis: ['解析', '答案解析', '分析', '说明', 'analysis', 'explanation', 'explain'],
  chapter: ['章节', '分类', '科目', '知识点', '单元', 'chapter', 'category', 'section'],
  options: ['选项', 'options', 'choices'],
  id: ['id'],
};

function mapHeader(row) {
  const m = {};
  const opts = [];
  row.forEach((h, i) => {
    const s = String(h ?? '').trim().toLowerCase().replace(/\s/g, '');
    if (!s) return;
    const mm = s.match(/^(?:选项|option|opt|选择)?[_-]?([a-j])$/i);
    if (mm) { opts.push([mm[1].toUpperCase(), i]); return; }
    for (const [k, names] of Object.entries(HEADERS)) {
      if (names.includes(s) && m[k] == null) { m[k] = i; return; }
    }
  });
  if (opts.length) m.opts = opts.sort((a, b) => a[0].localeCompare(b[0]));
  return m;
}

export function rowsToQuestions(rows, defChapter = '') {
  if (!rows.length) return { questions: [], errors: ['文件为空'] };
  const hi = rows.findIndex((r, i) => i < 5 && mapHeader(r).stem != null);
  if (hi < 0) return { questions: [], errors: ['未识别到表头：第一行需要包含“题干”列（可下载模板参考）'] };
  const map = mapHeader(rows[hi]);
  const list = rows.slice(hi + 1).map((r) => {
    const o = {};
    for (const [k, idx] of Object.entries(map)) if (k !== 'opts') o[k] = r[idx];
    if (map.opts) o.options = map.opts.map(([, idx]) => r[idx]).filter((v) => v != null && String(v).trim() !== '');
    return o;
  });
  return normalizeList(list, { chapter: defChapter }, (i) => `第 ${hi + i + 2} 行`);
}

/* ---------------- 纯文本 ---------------- */
const TYPE_WORDS = '单选题?|单项选择题|多选题?|多项选择题|不定项选择题|判断题?|是非题|填空题?|简答题?|问答题?|论述题?|名词解释|选择题';
const RE_SECTION = new RegExp(`^(?:[一二三四五六七八九十]+|\\d+)?\\s*[、.．]?\\s*(${TYPE_WORDS})\\s*(?:[（(][^)）]*[)）])?\\s*[:：]?\\s*$`);
const RE_CHAPTER = /^(?:#{1,6}\s*(.+)|(第[一二三四五六七八九十百零\d]+\s*[章节篇单元].{0,30}))$/;
const RE_Q = /^(?:第\s*)?(\d{1,5})\s*(?:题)?\s*[、.．:：)）](?!\d)\s*(.*)$/;
const RE_OPT = /^[(（]?([A-Ja-j])\s*[、.．:：)）]\s*(.*)$/;
const ANS_W = '正确答案|参考答案|标准答案|答案|answer';
const RE_ANS = new RegExp(`^(?:[【\\[]\\s*(?:${ANS_W})\\s*[】\\]]\\s*[:：]?|(?:${ANS_W})\\s*[:：]|(?:正确答案|参考答案|标准答案|答案)\\s*(?=[A-J√×对错正]))\\s*(.*)$`, 'i');
const ANA_W = '答案解析|试题解析|解析|分析|解答|explanation|analysis';
const RE_ANA = new RegExp(`^(?:[【\\[]\\s*(?:${ANA_W})\\s*[】\\]]\\s*[:：]?|(?:${ANA_W})\\s*[:：])\\s*(.*)$`, 'i');
const RE_ANA_INLINE = /\s*(?:[【[]\s*(?:答案解析|解析)\s*[】\]]\s*[:：]?|(?:答案解析|解析)\s*[:：])\s*/;
const RE_TAG = new RegExp(`^[【\\[(（]\\s*(${TYPE_WORDS})\\s*[】\\])）]\\s*`);
const RE_INLINE_ANS = /[（(]\s*([A-J]{1,10}|√|×|✓|✗|对|错|正确|错误)\s*[)）]/;

export function parseText(text) {
  const lines = String(text).replace(/^﻿/, '').replace(/\r\n?/g, '\n').replace(/　/g, ' ').split('\n');
  const numbered = lines.some((l) => RE_Q.test(l.trim()));
  const raws = [];
  let cur = null, field = '', hint = '', chapter = '', lastNum = 0, title = '';

  const flush = () => { if (cur) raws.push(cur); cur = null; field = ''; };
  const start = (stem, num, type) => {
    flush();
    cur = { stem: '', options: [], answer: '', analysis: '', type: type || hint, chapter, n: num };
    let m;
    stem = stem.trim();
    if ((m = stem.match(RE_TAG))) { cur.type = typeOf(m[1]) || cur.type; stem = stem.slice(m[0].length); }
    cur.stem = stem;
    field = 'stem';
    if (num) lastNum = num;
  };

  for (const rawLine of lines) {
    const line = rawLine.trim();
    if (!line) {
      if (!numbered && cur && (field === 'answer' || field === 'analysis')) flush();
      continue;
    }
    let m;
    if ((m = line.match(RE_SECTION))) { flush(); hint = typeOf(m[1]); lastNum = 0; continue; }
    if (field !== 'answer' && field !== 'analysis' && (m = line.match(RE_CHAPTER))) {
      flush(); chapter = (m[1] || m[2]).trim(); lastNum = 0; continue;
    }
    if ((m = line.match(RE_TAG))) {
      const rest = line.slice(m[0].length);
      const mq = rest.match(RE_Q);
      start(mq ? mq[2] : rest, mq ? +mq[1] : 0, typeOf(m[1]));
      continue;
    }
    if ((m = line.match(RE_Q))) {
      const num = +m[1];
      if (!cur || num === lastNum + 1 || (num > lastNum && cur.answer)) { start(m[2], num); continue; }
    }
    if (!cur) {
      if (numbered) { if (!title && !raws.length) title = line; continue; }
      start(line, 0);
      continue;
    }
    if ((m = line.match(RE_ANS))) {
      const sp = m[1].split(RE_ANA_INLINE);
      cur.answer = sp[0].trim();
      if (sp.length > 1) { cur.analysis = sp.slice(1).join(' ').trim(); field = 'analysis'; } else field = 'answer';
      continue;
    }
    if ((m = line.match(RE_ANA))) { cur.analysis = m[1]; field = 'analysis'; continue; }
    if ((field === 'stem' || field === 'options') && RE_OPT.test(line)) {
      for (const part of splitInlineOptions(line)) {
        const mm = part.trim().match(RE_OPT);
        if (mm) cur.options[LETTERS.indexOf(mm[1].toUpperCase())] = mm[2].trim();
      }
      field = 'options';
      continue;
    }
    if (field === 'stem') cur.stem += (cur.stem ? '\n' : '') + line;
    else if (field === 'options') { const i = cur.options.length - 1; cur.options[i] = (cur.options[i] || '') + '\n' + line; }
    else if (field === 'answer') cur.answer += '\n' + line;
    else if (field === 'analysis') cur.analysis += '\n' + line;
  }
  flush();

  const questions = [], errors = [];
  raws.forEach((r, i) => {
    r.options = r.options.filter((o) => o != null);
    if (!r.answer) {
      const m = r.stem.match(RE_INLINE_ANS);
      if (m && (!/^[A-J]+$/.test(m[1]) || r.options.length >= 2)) {
        r.answer = m[1];
        r.stem = r.stem.replace(m[0], '（　）');
      }
    }
    const label = r.n ? `第 ${r.n} 题` : `第 ${i + 1} 个题目`;
    if (!r.answer) { errors.push(`${label}：缺少答案（${cut(r.stem)}）`); return; }
    const res = normalizeQuestion({ type: r.type, stem: r.stem, options: r.options, answer: r.answer, analysis: r.analysis, chapter: r.chapter });
    if (res.q) questions.push(res.q);
    else errors.push(`${label}：${res.error}`);
  });
  return { name: title.replace(/[#*]/g, '').trim().slice(0, 40), questions, errors };
}
