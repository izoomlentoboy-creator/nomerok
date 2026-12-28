// Движок «Номерка»: разбор ссылок, поиск списка литературы, сравнение списков.
// О Word ничего не знает: на входе массив абзацев, на выходе список правок.
//
// Абзац: { text, isList, list, level, toc }
//   isList – абзац входит в автоматический список Word
//   list   – номер, который рисует Word («5.»), или пустая строка
//   level  – уровень заголовка 1–9, 0 для обычного текста
//   toc    – строка оглавления
//   refs   – перекрёстные ссылки абзаца по порядку: { mark, text, code }
//            (поле REF: имя закладки, что видно на экране, код поля)
//   marks  – имена закладок в абзаце списка литературы

const SP = '[\\s\\u00a0\\u2009\\u202f]';
const DASH = '[-\\u2010\\u2011\\u2012\\u2013\\u2014\\u2212]';

// ---------- Текст ----------

export const norm = (s) =>
  s.toLowerCase().replace(/ё/g, 'е').replace(/[^\p{L}\p{N}]+/gu, ' ').trim();

const tokens = (s) => norm(s).split(' ').filter(Boolean);

export function similarity(a, b) {
  const ta = tokens(a);
  const tb = tokens(b);
  if (!ta.length || !tb.length) return 0;
  const bag = new Map();
  for (const t of ta) bag.set(t, (bag.get(t) || 0) + 1);
  let hit = 0;
  for (const t of tb) {
    const n = bag.get(t) || 0;
    if (n) { hit++; bag.set(t, n - 1); }
  }
  return (2 * hit) / (ta.length + tb.length);
}

// ---------- Список литературы ----------

const RE_BIB_HEAD = new RegExp(
  '^(?:(?:глава|раздел)?\\s*[\\divx]+[.)]?\\s*)?(?:' + [
    '(?:библиографический\\s+)?список\\s+(?:\\S+\\s+){0,3}?(?:литературы|источников)(?:\\s+и\\s+(?:литературы|источников))?',
    'библиографический\\s+список',
    'библиография',
    'литература',
    '(?:использованная|цитируемая|цитированная)\\s+литература',
    '(?:использованные|литературные)\\s+источники',
    'источники\\s+и\\s+литература',
    'references', 'bibliography', 'literature(?:\\s+cited)?', 'works\\s+cited',
  ].join('|') + ')\\s*[.:]?$', 'iu');

const RE_AFTER_BIB = /^(?:приложени[ея]|список\s+(?:сокращений|иллюстра|рисунков|таблиц|опубликованных|публикаций|условных)|перечень\s|благодарност|словарь|глоссарий|указатель|appendix|appendices|acknowledg)/iu;
const RE_SUBHEAD = /(?:отечествен|зарубежн|иностранн|русск|английск|литератур|источник|норматив|электронн|интернет|диссертац|книг|стать|периодич|архив)/iu;
const RE_YEAR = /(?:^|\D)(?:1[89]|20)\d\d(?:\D|$)/;

const RE_NUM_STRICT = new RegExp(`^${SP}*(\\[(\\d{1,4})\\]\\.?|(\\d{1,4})(?:[.)](?!\\d)|(?=\\t)))${SP}*`, 'u');
const RE_NUM_LOOSE = new RegExp(`^${SP}*((\\d{1,4}))${SP}+(?=[\\p{Lu}«"“])`, 'u');

function leadingNumber(text, last) {
  let m = RE_NUM_STRICT.exec(text);
  let n = m && Number(m[2] ?? m[3]);
  if (!m) {
    // «5 Иванов И. И.» без точки: верим, только если номер продолжает счёт
    m = RE_NUM_LOOSE.exec(text);
    n = m && Number(m[2]);
    if (m && !(n > last && n <= last + 60)) m = null;
  }
  if (!m) return null;
  const start = m[0].indexOf(m[1]);
  return { n, token: m[1], start, body: text.slice(m[0].length) };
}

const blank = (s) => !s.replace(/[\s\u00a0\u200b\ufeff]+/g, '');

function looksLikeSource(text) {
  const t = text.trim();
  return t.length > 30 && /^[\p{Lu}«"“[]/u.test(t) && !/^(?:url|doi|режим доступа|issn|isbn)/iu.test(t)
    && (RE_YEAR.test(t) || /(?:doi|https?:|www\.|\/\/)/i.test(t));
}

export function locateBibliography(paras) {
  const heads = [];
  paras.forEach((p, i) => {
    const t = p.text.replace(/[\s\u00a0]+/g, ' ').trim();
    if (t && t.length < 120 && !p.toc && !p.isList && RE_BIB_HEAD.test(t)) heads.push(i);
    else if (t && t.length < 120 && !p.toc && p.isList && p.level && RE_BIB_HEAD.test(t)) heads.push(i);
  });
  for (let k = heads.length - 1; k >= 0; k--) {
    const h = heads[k];
    const end = regionEnd(paras, h);
    let hits = 0;
    let last = 0;
    for (let i = h + 1; i < end; i++) {
      const lead = leadingNumber(paras[i].text, last);
      if (lead) last = lead.n;
      if (paras[i].isList || lead || looksLikeSource(paras[i].text)) hits++;
      if (hits >= 2) return { heading: h, start: h + 1, end };
    }
  }
  return locateByShape(paras);
}

function regionEnd(paras, h) {
  const own = paras[h].level || 0;
  for (let i = h + 1; i < paras.length; i++) {
    const p = paras[i];
    const t = p.text.trim();
    if (!t) continue;
    if (RE_AFTER_BIB.test(t) && t.length < 200 && !RE_YEAR.test(t)) return i;
    if (p.level && (own || !p.isList)) {
      if (own ? p.level <= own : !RE_SUBHEAD.test(t)) return i;
    }
  }
  return paras.length;
}

// Заголовка нет: берём последнюю длинную череду нумерованных абзацев с годами издания.
function locateByShape(paras) {
  let best = null;
  let run = null;
  let gap = 0;
  let last = 0;
  const close = () => {
    if (run && run.hits >= 8) best = { heading: -1, start: run.start, end: run.last + 1 };
    run = null; last = 0;
  };
  paras.forEach((p, i) => {
    if (blank(p.text)) return;
    const lead = leadingNumber(p.text, last);
    const ok = !p.toc && (p.isList || lead) && looksLikeSource(lead ? lead.body : p.text);
    if (ok) {
      if (!run) run = { start: i, hits: 0, last: i };
      run.hits++; run.last = i; gap = 0;
      if (lead) last = lead.n;
    } else if (run && ++gap > 2) close();
  });
  close();
  return best;
}

export function parseBibliography(paras, region) {
  const rows = [];
  let last = 0;
  let struck = 0; // источники, вычеркнутые в режиме исправлений
  let struckAuto = 0;
  for (let i = region.start; i < region.end; i++) {
    const p = paras[i];
    if (p.struck) { struck++; if (p.isList) struckAuto++; continue; }
    const m = /(\d+)\D*$/.exec(p.list || '');
    const lead = leadingNumber(p.text, last);
    if (lead) last = lead.n;
    rows.push({ p: i, text: p.text, auto: m ? Number(m[1]) : null, lead, struckAuto });
  }
  const autos = rows.filter((r) => r.auto !== null && !blank(r.text)).length;
  const manuals = rows.filter((r) => r.auto === null && r.lead).length;
  const mode = autos && autos >= manuals ? 'auto' : manuals ? 'manual' : 'none';

  const entries = [];
  const empties = [];
  let seenEmpty = 0;
  for (const r of rows) {
    if (mode === 'auto') {
      if (r.auto === null) continue;
      if (blank(r.text)) { empties.push(r.p); seenEmpty++; continue; }
      entries.push({ p: r.p, printed: r.auto, target: r.auto - seenEmpty - r.struckAuto, text: r.text.trim() });
    } else if (mode === 'manual') {
      if (r.lead) {
        if (blank(r.lead.body)) { empties.push(r.p); continue; }
        entries.push({ p: r.p, printed: r.lead.n, token: r.lead.token, at: r.lead.start, text: r.lead.body.trim() });
      } else if (looksLikeSource(r.text)) {
        entries.push({ p: r.p, printed: null, text: r.text.trim() });
      }
    } else if (looksLikeSource(r.text)) {
      entries.push({ p: r.p, printed: null, text: r.text.trim() });
    }
  }
  let restarts = false;
  if (mode === 'auto') {
    restarts = entries.some((e, i) => i && e.target <= entries[i - 1].target);
    if (restarts) entries.forEach((e, i) => { e.target = i + 1; });
  } else {
    entries.forEach((e, i) => { e.target = i + 1; });
  }
  for (const e of entries) e.marks = paras[e.p].marks || [];
  return { ...region, mode, entries, empties, restarts, struck };
}

// ---------- Ссылки в тексте ----------

const LOC_WORD = '(?:стр|рис|табл|разд|прил|гл|пп|vol|fig|pp|ch|ст|[сcpтTТчпл№§])';
const RE_PREFIX = new RegExp(`^${SP}*((?:(?:см|ср|напр|например|цит|по|также|подробнее|подробно|see|also|e\\.g|cf)[.:,]*${SP}+)*)`, 'iu');
// Так Word показывает ссылку, источник которой удалён
const BROKEN = '(?:Ошибка!|Error!)[^\\[\\];]{0,60}?(?:\\.|(?=[;\\]])|$)';
const RE_REF = new RegExp(`^(\\d{1,4}|${BROKEN})(?:(${SP}*${DASH}${SP}*)(\\d{1,4}|${BROKEN}))?(?!\\d)`, 'u');
const RE_SEP = new RegExp(`^(?:${SP}*[,;]${SP}*|${SP}+(?:и|and|&)${SP}+)`, 'iu');
const LOC_VALUE = `(?:\\d+|[IVXLC]+)(?:${SP}*${DASH}${SP}*(?:\\d+|[IVXLC]+))?`;
const RE_LOC = new RegExp(`^${SP}*,?${SP}*${LOC_WORD}(?:\\.${SP}*|${SP}+|(?=\\d))${LOC_VALUE}`, 'iu');
const RE_LOC_MORE = new RegExp(`^${SP}*,${SP}*\\d+(?:${SP}*${DASH}${SP}*\\d+)?(?!\\d)`, 'u');

const BAD = -1;

export function parseGroup(raw) {
  let s = raw.slice(1, -1);
  const eat = (re) => {
    const m = re.exec(s);
    if (!m) return null;
    s = s.slice(m[0].length);
    return m;
  };
  const items = [];
  let unsure = false;
  for (;;) {
    let sep = '';
    if (items.length) {
      const m = eat(RE_SEP);
      if (!m) return null;
      sep = m[0];
    }
    const pre = eat(RE_PREFIX)[0];
    const ref = eat(RE_REF);
    if (!ref) return null;
    if (/^0/.test(ref[1]) || (ref[3] && /^0/.test(ref[3]))) return null;
    const value = (x) => (/^\d/.test(x) ? Number(x) : BAD); // BAD – номера не видно, вместо него ошибка
    const a = value(ref[1]);
    const b = ref[3] ? value(ref[3]) : null;
    if (b !== null && a !== BAD && b !== BAD && b <= a) return null;
    let loc = '';
    for (let m = eat(RE_LOC); m; m = eat(RE_LOC)) {
      loc += m[0];
      // «с. 45, 47»: число после запятой – ещё одна страница,
      // если за ним не стоит собственное «с.»
      for (;;) {
        const more = RE_LOC_MORE.exec(s);
        if (!more || RE_LOC.test(s.slice(more[0].length))) break;
        loc += more[0];
        s = s.slice(more[0].length);
        unsure = true;
      }
    }
    items.push({ sep, pre, a, b, dash: ref[2] || '', loc, shown: ref[0] });
    if (!s.trim()) return { items, tail: s, unsure };
  }
}

const RE_STAT_WORD = /(?:^|[^\p{L}])(?:ДИ|CI|IQR|Me|Ме|Q1|медиан\p{L}*|интервал\p{L}*|размах\p{L}*|квартил\p{L}*)[^.[\]]{0,24}$/u;

// «45 [38; 52]» в медицинском тексте – почти всегда медиана с квартилями.
function looksLikeInterval(before, raw, items) {
  if (items.some((i) => i.loc || i.pre)) return false;
  const body = raw.slice(1, -1);
  const decimals = /^\s*\d+,\d+\s*(?:[;–—-])\s*\d+,\d+\s*$/.test(body);
  const pair = (items.length === 2 && items[1].sep.includes(';')) || (items.length === 1 && items[0].b !== null);
  if (!pair && !decimals) return false;
  if (decimals && /;/.test(body)) return true;
  if (RE_STAT_WORD.test(before.slice(-44))) return true;
  const prev = before.replace(/[\s\u00a0]+$/, '');
  return /[\d%]$/.test(prev) && !/(?:^|\D)(?:19|20)\d\d$/.test(prev);
}

export function numbersOf(parsed) {
  const out = [];
  for (const it of parsed.items) {
    if (it.b === null || it.a === BAD || it.b === BAD) out.push(...[it.a, it.b].filter((n) => n !== null && n !== BAD));
    else for (let n = it.a; n <= it.b; n++) out.push(n);
  }
  return out;
}

export function scanCitations(paras, bib) {
  const out = [];
  const top = bib ? Math.max(bib.entries.length, ...bib.entries.map((e) => e.printed || 0)) : 0;
  paras.forEach((para, p) => {
    if (para.toc) return;
    if (bib && p >= bib.start && p < bib.end) return;
    const re = /\[[^[\]]{1,300}\]/g;
    for (let m = re.exec(para.text); m; m = re.exec(para.text)) {
      const parsed = parseGroup(m[0]);
      if (!parsed) continue;
      const nums = numbersOf(parsed);
      if (nums.some((n) => n >= 1000 && n > top)) continue; // [2019] – это год
      const before = para.text.slice(0, m.index);
      out.push({
        p, start: m.index, raw: m[0], parsed, nums, live: false,
        broken: parsed.items.some((i) => i.a === BAD || i.b === BAD),
        doubtful: looksLikeInterval(before, m[0], parsed.items),
        ctx: norm(before.slice(-24)).slice(-14),
      });
    }
    if (para.refs?.length) attachFields(out.filter((c) => c.p === p), para.refs, bib);
  });
  return out;
}

// Поля идут в том же порядке, что и номера. Сопоставляем по видимому тексту,
// чтобы «см. табл. 5» и номера, набранные руками, не сбивали счёт.
function attachFields(cites, refs, bib) {
  const slots = cites.flatMap((c) => c.parsed.items.flatMap((it) => (it.b === null ? [[c, it, 'a']] : [[c, it, 'a'], [c, it, 'b']])));
  const known = new Set(bib ? bib.entries.flatMap((e) => e.marks) : []);
  const score = ([, it, side], r) => {
    const same = it[side] === BAD ? /^(?:Ошибка|Error)!/.test(r.text.trim()) : r.text.trim() === String(it[side]);
    return same ? (known.has(r.mark) ? 3 : 2) : 0;
  };
  const n = slots.length;
  const m = refs.length;
  const dp = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) {
    const s = score(slots[i], refs[j]);
    dp[i][j] = Math.max(dp[i + 1][j], dp[i][j + 1], s ? s + dp[i + 1][j + 1] : 0);
  }
  for (let i = 0, j = 0; i < n && j < m;) {
    const s = score(slots[i], refs[j]);
    if (s && dp[i][j] === s + dp[i + 1][j + 1]) {
      const [c, it, side] = slots[i];
      it[side === 'a' ? 'ma' : 'mb'] = refs[j].mark;
      c.live = true;
      c.doubtful = false;
      c.code = c.code || refs[j].code;
      i++; j++;
    } else if (dp[i + 1][j] >= dp[i][j + 1]) i++;
    else j++;
  }
}

// ---------- Перенумерация одной ссылки ----------

// resolve(n) → новый номер, null (источник удалён) или то же число.
// Возвращает новую запись или null, если в скобках ничего не осталось.
// У живых ссылок a и b – номера источника в прежнем списке, da и db – что видно на экране.
export function renumberGroup(raw, parsed, resolve, usual = ', ') {
  let touched = false;
  const da = (it) => it.da ?? it.a;
  const db = (it) => it.db ?? it.b;
  const seps = parsed.items.map((i) => i.sep).filter((x) => /[,;]/.test(x));
  const sep = seps[0] || usual;
  let items = [];
  for (const it of parsed.items) {
    if (it.b === null) {
      const n = resolve(it.a);
      if (n !== da(it) || (it.db ?? null) !== null) touched = true;
      if (n !== null) items.push({ ...it, a: n });
      continue;
    }
    const got = [];
    let same = true;
    for (let n = it.a; n <= it.b; n++) {
      const r = resolve(n);
      if (r !== da(it) + n - it.a) same = false;
      if (r !== null && !got.includes(r)) got.push(r);
    }
    if (same && da(it) + it.b - it.a === db(it)) { items.push({ ...it, a: da(it), b: db(it) }); continue; }
    touched = true;
    got.sort((x, y) => x - y);
    const runs = [];
    for (const n of got) {
      const cur = runs[runs.length - 1];
      if (cur && n === cur[1] + 1) cur[1] = n;
      else runs.push([n, n]);
    }
    const parts = [];
    for (const [a, b] of runs) {
      if (a === b) parts.push({ a, b: null });
      else if (b === a + 1 && it.b > it.a + 1) parts.push({ a, b: null }, { a: b, b: null });
      else parts.push({ a, b });
    }
    parts.forEach((x, i) => items.push({
      sep: i ? sep : it.sep, pre: i ? '' : it.pre, a: x.a, b: x.b,
      dash: it.dash, loc: i === parts.length - 1 ? it.loc : '',
    }));
  }
  if (!touched) return raw;
  if (!items.length) return null;
  if (parsed.items[0].pre.trim() && !items[0].pre.trim()) items[0].pre = parsed.items[0].pre; // «см.» относится ко всей ссылке

  const plain = (i) => !i.loc && !i.pre.trim();
  const end = (i) => i.b ?? i.a;
  const ascending = (list) => list.every((x, i) => !i || x.a >= list[i - 1].a);
  const wasAscending = ascending(parsed.items.map((x) => ({ a: da(x) })).filter((x) => x.a !== BAD));

  if (wasAscending && !ascending(items)) {
    const pre = items[0].pre;
    items[0].pre = '';
    items.sort((x, y) => x.a - y.a);
    items = items.map((x) => ({ ...x, sep }));
    if (!items[0].pre) items[0].pre = pre;
  }
  // повторы после слияния одинаковых источников
  items = items.filter((x, i) => !(plain(x) && x.b === null
    && items.some((y, j) => j !== i && x.a >= y.a && x.a <= end(y) && (y.b !== null || j < i || !plain(y)))));
  // «4–6, 7» → «4–7»
  const merged = [];
  for (const x of items) {
    const y = merged[merged.length - 1];
    if (y && plain(x) && !y.loc && (x.b !== null || y.b !== null) && x.a === end(y) + 1) {
      y.dash = y.dash || x.dash;
      y.b = end(x);
    } else merged.push({ ...x });
  }
  return '[' + merged.map((x, i) => (i ? (x.sep || sep) : '') + x.pre + x.a
    + (x.b === null ? '' : (x.dash || '–') + x.b) + x.loc).join('') + parsed.tail + ']';
}

// ---------- Сравнение прежнего и нынешнего списка ----------

export function matchEntries(base, cur) {
  const toCur = new Array(base.length).fill(-1);
  const toBase = new Array(cur.length).fill(-1);
  const link = (i, j) => { toCur[i] = j; toBase[j] = i; };

  // 1. Совпадение текста; повторы разбираем по наибольшей общей последовательности
  const kb = base.map((e) => norm(e.t));
  const kc = cur.map((e) => norm(e.text.slice(0, KEEP)));
  const count = (keys) => keys.reduce((m, k) => m.set(k, (m.get(k) || 0) + 1), new Map());
  const cb = count(kb);
  const cc = count(kc);
  const byKey = new Map(kc.map((k, j) => [k, j]));
  const replaced = [];
  const byMark = new Map(cur.flatMap((e, j) => (e.marks || []).map((m) => [m, j])));
  base.forEach((e, i) => {
    const j = (e.m || []).map((m) => byMark.get(m)).find((x) => x !== undefined && toBase[x] < 0);
    if (j === undefined) return;
    link(i, j);
    if (kb[i] !== kc[j] && similarity(e.t, cur[j].text.slice(0, KEEP)) < 0.5) replaced.push(i);
  });
  kb.forEach((k, i) => { if (toCur[i] < 0 && toBase[byKey.get(k)] < 0 && cb.get(k) === 1 && cc.get(k) === 1) link(i, byKey.get(k)); });
  const neighbours = (i, j) => {
    let s = 0;
    if (i > 0 && j > 0 && kb[i - 1] === kc[j - 1]) s++;
    if (i + 1 < kb.length && j + 1 < kc.length && kb[i + 1] === kc[j + 1]) s++;
    return s;
  };
  const twins = [];
  kb.forEach((k, i) => {
    if (toCur[i] >= 0 || !cc.get(k)) return;
    kc.forEach((q, j) => { if (q === k && toBase[j] < 0) twins.push([neighbours(i, j), i, j]); });
  });
  twins.sort((x, y) => y[0] - x[0] || Math.abs(x[1] - x[2]) - Math.abs(y[1] - y[2]));
  for (const [, i, j] of twins) if (toCur[i] < 0 && toBase[j] < 0) link(i, j);

  // 2. Похожие: источник отредактировали
  const slotB = (i) => {
    let a = i - 1; while (a >= 0 && toCur[a] < 0) a--;
    let b = i + 1; while (b < base.length && toCur[b] < 0) b++;
    return `${a < 0 ? 'start' : toCur[a]}:${b >= base.length ? 'end' : toCur[b]}`;
  };
  const slotC = (j) => {
    let a = j - 1; while (a >= 0 && toBase[a] < 0) a--;
    let b = j + 1; while (b < cur.length && toBase[b] < 0) b++;
    return `${a < 0 ? 'start' : a}:${b >= cur.length ? 'end' : b}`;
  };
  const freeB = base.map((_, i) => i).filter((i) => toCur[i] < 0);
  const freeC = cur.map((_, j) => j).filter((j) => toBase[j] < 0);
  const sb = new Map(freeB.map((i) => [i, slotB(i)]));
  const sc = new Map(freeC.map((j) => [j, slotC(j)]));
  const pairs = [];
  for (const i of freeB) for (const j of freeC) {
    const s = similarity(base[i].t, cur[j].text.slice(0, KEEP));
    const near = sb.get(i) === sc.get(j);
    if (s >= (near ? 0.5 : 0.8)) pairs.push([s + (near ? 0.2 : 0), i, j]);
  }
  pairs.sort((x, y) => y[0] - x[0]);
  const edited = [];
  for (const [, i, j] of pairs) if (toCur[i] < 0 && toBase[j] < 0) { link(i, j); edited.push(i); }

  // 3. На том же месте один исчез и один появился: источник заменили
  for (const i of freeB) {
    if (toCur[i] >= 0) continue;
    const slot = sb.get(i);
    const bs = freeB.filter((x) => sb.get(x) === slot && toCur[x] < 0);
    const cs = freeC.filter((x) => sc.get(x) === slot && toBase[x] < 0);
    if (bs.length === 1 && cs.length === 1) { link(i, cs[0]); replaced.push(i); }
  }
  return { toCur, toBase, edited, replaced, keysBase: kb, keysCur: kc };
}

const KEEP = 240; // сколько знаков источника запоминаем

// Память о списке, которая хранится в документе
export function makeBaseline(bib, cites, { printed = false } = {}) {
  return {
    v: 1,
    entries: bib.entries
      .filter((e) => !printed || bib.mode !== 'manual' || e.printed !== null)
      .map((e) => ({ n: printed && bib.mode === 'manual' ? e.printed : e.target, t: e.text.slice(0, KEEP), ...(e.marks?.length ? { m: e.marks } : {}) })),
    cites: cites.map((c) => [c.raw, c.ctx]),
  };
}

// «Источник удалили до установки»: восстанавливаем прежнюю нумерацию
export function baselineBeforeRemoval(bib, cites, removed) {
  const gone = new Set(removed);
  const base = makeBaseline(bib, cites);
  let n = 0;
  for (const e of base.entries) {
    do n++; while (gone.has(n));
    e.n = n;
  }
  base.gone = [...gone].sort((a, b) => a - b);
  return base;
}

// Какие ссылки появились уже после изменения списка
function freshCitations(old, cites) {
  const n = old.length;
  const m = cites.length;
  if (!n) return new Set();
  const w = m + 1;
  const dp = new Uint16Array((n + 1) * w);
  const score = (i, j) => (old[i][0] === cites[j].raw ? (old[i][1] === cites[j].ctx ? 3 : 2) : 0);
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) {
    const s = score(i, j);
    dp[i * w + j] = Math.max(dp[(i + 1) * w + j], dp[i * w + j + 1], s ? dp[(i + 1) * w + j + 1] + s : 0);
  }
  const fresh = new Set(cites.keys());
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    const s = score(i, j);
    if (s && dp[i * w + j] === dp[(i + 1) * w + j + 1] + s) { fresh.delete(j); i++; j++; }
    else if (dp[(i + 1) * w + j] >= dp[i * w + j + 1]) i++;
    else j++;
  }
  return fresh;
}

export function buildPlan(baseline, bib, cites, paras, { include = new Set() } = {}) {
  const base = baseline.entries;
  const cur = bib.entries;
  const m = matchEntries(base, cur);

  const map = new Map();
  const ambiguous = new Set();
  const removed = [];
  const merged = [];
  base.forEach((e, i) => {
    let to = m.toCur[i] >= 0 ? cur[m.toCur[i]].target : null;
    if (to === null) {
      const twin = m.keysCur.indexOf(m.keysBase[i]); // удалён один из двух одинаковых
      if (twin >= 0) { to = cur[twin].target; merged.push({ n: e.n, to, text: e.t }); }
      else removed.push({ n: e.n, text: e.t });
    }
    if (map.has(e.n) && map.get(e.n) !== to) ambiguous.add(e.n);
    else map.set(e.n, to);
  });
  // Дыры в номерах, набранных вручную: источника уже нет, а номер его в тексте остался
  const top = Math.max(0, ...base.map((e) => e.n));
  for (let n = 1; n <= top; n++) if (!map.has(n)) { map.set(n, null); removed.push({ n, text: '' }); }
  for (const n of baseline.gone || []) if (!map.has(n)) { map.set(n, null); removed.push({ n, text: '' }); }
  removed.sort((a, b) => a.n - b.n);

  const added = cur.filter((_, j) => m.toBase[j] < 0).map((e) => ({ n: e.target, text: e.text }));
  const replaced = m.replaced.map((i) => ({
    n: base[i].n, was: base[i].t, now: cur[m.toCur[i]].text, to: cur[m.toCur[i]].target,
  }));
  const shifted = base.filter((e) => map.get(e.n) !== null && map.get(e.n) !== e.n).length;

  // Правки в самом списке
  const edits = [];
  if (bib.mode === 'manual') {
    const sample = cur.find((e) => e.printed !== null);
    const lead = sample ? paras[sample.p].text.slice(sample.at + sample.token.length).match(/^[\s\u00a0]*/)[0] || ' ' : ' ';
    for (const e of cur) {
      if (e.printed === null) {
        const token = sample ? sample.token.replace(/\d+/, String(e.target)) : `${e.target}.`;
        const at = paras[e.p].text.search(/[^\s\u00a0]/);
        edits.push({ kind: 'list', p: e.p, start: at, old: '', new: token + lead });
      } else if (e.printed !== e.target) {
        edits.push({ kind: 'list', p: e.p, start: e.at, old: e.token, new: e.token.replace(/\d+/, String(e.target)) });
      }
    }
  }

  const numbersMove = [...map].some(([n, to]) => to !== n) || ambiguous.size > 0;
  const fresh = numbersMove ? freshCitations(baseline.cites || [], cites) : new Set();
  const shown = new Map(); // номер, который сейчас виден в списке → верный
  if (bib.mode === 'manual') {
    for (const e of cur) if (e.printed !== null) shown.set(e.printed, shown.has(e.printed) ? null : e.target);
  }

  const used = new Set(cites.flatMap((c) => c.parsed.items.flatMap((i) => [i.ma, i.mb])));
  const markAt = new Map(cur.map((e) => [e.target, e.marks.find((x) => used.has(x)) || e.marks[0] || null]));
  const frame = liveFrame(base, cur);

  const usual = usualSeparator(cites);
  const refs = cites.map((c, k) => {
    const isFresh = fresh.has(k) && !c.live;
    const byNumber = isFresh
      ? (n) => shown.get(n) ?? n
      : (n) => (ambiguous.has(n) || !map.has(n) ? n : map.get(n));
    const resolve = (n) => (n >= DEAD ? null : n >= NOW ? n - NOW : byNumber(n));
    const parsed = c.live || c.broken ? frame(c.parsed) : c.parsed;
    const after = renumberGroup(c.raw, parsed, resolve, usual);
    const lost = isFresh ? [] : numbersOf(parsed).filter((n) => resolve(n) === null).map((n) => (n >= DEAD ? 0 : n));
    let status = after === c.raw ? 'same' : after === null ? 'remove' : 'change';
    if (status === 'same' && !isFresh && c.nums.some((n) => ambiguous.has(n))) status = 'ambiguous';
    if (c.doubtful && status !== 'same' && !include.has(k)) status = 'doubtful';
    return { k, ...c, after, lost, fresh: isFresh, status };
  });
  const markList = (parsed, of) => parsed.items.flatMap((i) => (i.b === null ? [of(i, 'a')] : [of(i, 'a'), of(i, 'b')]));
  for (const r of refs) {
    if (r.status === 'change') {
      const e = { kind: 'cite', k: r.k, p: r.p, start: r.start, old: r.raw, new: r.after };
      if (r.live) {
        // marks – закладка для каждого номера новой записи; same – состав прежний, сменились только числа
        const had = markList(r.parsed, (i, side) => (side === 'a' ? i.ma : i.mb) || null);
        e.live = true;
        e.code = r.code;
        e.marks = markList(parseGroup(r.after), (i, side) => markAt.get(i[side]) ?? null);
        const shape = (x) => x.replace(/\d+/g, '#');
        e.same = shape(r.raw) === shape(r.after) && had.length === e.marks.length && had.every((x, i) => x && x === e.marks[i]);
      }
      edits.push(e);
    }
    if (r.status === 'remove') edits.push({ kind: 'cite', k: r.k, p: r.p, new: '', live: r.live || r.broken, marks: [], ...cutRange(paras[r.p].text, r.start, r.raw) });
  }

  return {
    map, removed, merged, added, replaced, shifted, refs, edits,
    edited: m.edited.length, ambiguous: [...ambiguous], empties: bib.empties,
    // Нечего спрашивать у человека: все ссылки уже ведут куда надо
    quiet: !edits.length && !bib.empties.length
      && !refs.some((r) => r.status === 'doubtful' || r.status === 'ambiguous'
        || r.nums.some((n) => replaced.some((x) => x.n === n))),
  };
}

// «, » или «; » – как принято в этом документе
export function usualSeparator(cites) {
  const n = new Map();
  for (const c of cites) for (const i of c.parsed.items) if (/[,;]/.test(i.sep)) n.set(i.sep, (n.get(i.sep) || 0) + 1);
  return [...n].sort((a, b) => b[1] - a[1])[0]?.[0] || ', ';
}

// Живая ссылка сама знает свой источник. Переводим её номера в прежнюю нумерацию,
// даже если Word уже успел обновить часть полей: число на экране тогда ничего не решает.
const NOW = 100000; // NOW + n – номер по нынешнему списку
const DEAD = 200000; // источника нет ни в прежнем, ни в нынешнем списке
function liveFrame(base, cur) {
  const old = new Map(base.flatMap((e) => (e.m || []).map((m) => [m, e.n])));
  const now = new Map(cur.flatMap((e) => (e.marks || []).map((m) => [m, e.target])));
  const place = (n, mark) => {
    if (mark) {
      if (old.has(mark)) return old.get(mark);
      return now.has(mark) ? NOW + now.get(mark) : DEAD;
    }
    return n === BAD ? DEAD : n;
  };
  return (parsed) => ({
    ...parsed,
    items: parsed.items.map((it) => {
      const out = { ...it, da: it.a, db: it.b, a: place(it.a, it.ma), b: it.b === null ? null : place(it.b, it.mb) };
      if (out.b === null) return out;
      const sane = (a, b) => b > a && b - a < 1000 && a < DEAD && b < DEAD;
      if (sane(out.a, out.b)) return out;
      // концы диапазона из разных списков: считаем по нынешнему
      const a = now.get(it.ma);
      const b = now.get(it.mb);
      if (a && b && b > a) return { ...out, a: NOW + a, b: NOW + b };
      // один конец пропал бесследно: оставляем уцелевший
      const alive = a ? NOW + a : b ? NOW + b : DEAD;
      return { ...out, a: alive, b: null };
    }),
  });
}

// Ссылка исчезает целиком: вместе с ней уходит лишний пробел,
// а в «1980 г. [5].» – ещё и вторая точка
function cutRange(text, start, raw) {
  let end = start + raw.length;
  const space = /[ \u00a0]/;
  const before = text[start - 1] || '';
  const last = space.test(before) ? text[start - 2] : before;
  if (text[end] === '.' && text[end + 1] !== '.' && /[.…!?]/.test(last || '')) raw += text[end++];
  const after = text[end] || '';
  if (space.test(before) && (!after || /[\s\u00a0.,;:!?)»]/.test(after))) return { start: start - 1, old: before + raw };
  if (!before && space.test(after)) return { start, old: raw + after };
  return { start, old: raw };
}

// ---------- Правки ----------

// Номера источников внутри скобок с их местом: страницы сюда не входят
export function* numberTokens(raw) {
  const parsed = parseGroup(raw);
  let at = 1;
  for (const it of parsed.items) {
    at += it.sep.length + it.pre.length;
    const a = String(it.a);
    yield { text: a, start: at };
    if (it.b !== null) yield { text: String(it.b), start: at + a.length + it.dash.length };
    at += it.shown.length + it.loc.length;
  }
}

// Какое по счёту вхождение искомой строки нужно заменить
export function occurrence(text, needle, start) {
  let n = 0;
  for (let i = text.indexOf(needle); i >= 0 && i < start; i = text.indexOf(needle, i + needle.length)) n++;
  return n;
}

export function applyToText(text, edits) {
  let out = text;
  for (const e of [...edits].sort((a, b) => b.start - a.start)) {
    if (out.slice(e.start, e.start + e.old.length) !== e.old) throw new Error('Текст абзаца изменился');
    out = out.slice(0, e.start) + e.new + out.slice(e.start + e.old.length);
  }
  return out;
}

// Обратные правки для кнопки «Вернуть»
export function invertEdits(paras, edits, deleted = []) {
  const byPara = new Map();
  for (const e of edits) byPara.set(e.p, [...(byPara.get(e.p) || []), e]);
  const out = [];
  for (const [p, list] of byPara) {
    list.sort((a, b) => a.start - b.start);
    const text = applyToText(paras[p].text, list);
    const at = p - deleted.filter((d) => d < p).length;
    let shift = 0;
    const back = list.map((e) => {
      const r = { kind: e.kind, p: at, start: e.start + shift, old: e.new, new: e.old };
      shift += e.new.length - e.old.length;
      return r;
    });
    out.push({ p: at, text, edits: back });
  }
  return out;
}

// ---------- Проверка документа ----------

export function checkDocument(bib, cites) {
  const real = cites.filter((c) => !c.doubtful);
  const known = new Set(bib.entries.map((e) => e.target));
  const cited = new Set(real.flatMap((c) => c.nums));
  const missing = real.filter((c) => c.nums.some((n) => !known.has(n)))
    .map((c) => ({ ...c, bad: c.nums.filter((n) => !known.has(n)) }));
  const uncited = bib.entries.filter((e) => !cited.has(e.target));
  const twins = [];
  const seen = new Set();
  bib.entries.forEach((a, i) => {
    if (seen.has(i)) return;
    const same = [];
    for (let j = i + 1; j < bib.entries.length; j++) {
      if (!seen.has(j) && isTwin(a.text, bib.entries[j].text)) { same.push(bib.entries[j]); seen.add(j); }
    }
    if (same.length) twins.push([a, ...same]);
  });
  return { missing, uncited, twins, restarts: bib.restarts, doubtful: cites.filter((c) => c.doubtful) };
}

function isTwin(a, b) {
  if (norm(a) === norm(b)) return true;
  const digits = (s) => (s.match(/\d+/g) || []).join(' ');
  return digits(a) === digits(b) && similarity(a, b) >= 0.9;
}

// ---------- Всё вместе ----------

export function analyse(paras, region = locateBibliography(paras)) {
  if (!region) return { bib: null, cites: scanCitations(paras, null) };
  const bib = parseBibliography(paras, region);
  return { bib: bib.entries.length ? bib : null, cites: scanCitations(paras, bib) };
}

// Добавить источник в уже стоящую ссылку: [5] + 12 → [5, 12]
export function addToGroup(raw, n, usual = ', ') {
  const parsed = parseGroup(raw);
  if (!parsed) return null;
  if (numbersOf(parsed).includes(n)) return raw;
  const seps = parsed.items.map((i) => i.sep).filter((x) => /[,;]/.test(x));
  const complex = parsed.items.some((i) => i.loc);
  const sep = seps[0] || (complex ? '; ' : usual);
  const items = [...parsed.items, { sep, pre: '', a: n, b: null, dash: '', loc: '' }];
  if (!complex && !parsed.items.some((i) => i.pre.trim())) items.sort((x, y) => x.a - y.a);
  return '[' + items.map((x, i) => (i ? (x.sep || sep) : '') + x.pre + x.a + (x.b === null ? '' : x.dash + x.b) + x.loc).join('') + parsed.tail + ']';
}
