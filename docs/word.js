// Связь с Word: чтение абзацев, точечная замена, слежение за правками.
import { locateBibliography, occurrence, addToGroup, applyToText, numberTokens } from './engine.js?v=3fbdd9d6';

const KEY = 'nomerok';
const CHUNK = 200; // абзацев за один запрос на чтение

const api = (v) => Office.context.requirements.isSetSupported('WordApi', v);
export const canUndo = () => Office.context.requirements.isSetSupported('WordApiDesktop', '1.4');

const RE_HEAD = /^(?:heading|заголовок)\s*(\d)/i;
const RE_TOC = /^(?:toc|оглавление)(?:\s|\d|$)/i;

// Сноски ставим перед основным текстом: так список литературы
// всегда тянется до конца массива и сноски в него не попадают.
let live = null; // есть ли в документе перекрёстные ссылки на номера; null – ещё не смотрели
const RE_NUMREF = /^\s*REF\s+("?)([^\s"]+)\1(?=\s).*\\[nrw]\b/i;
const RE_ANYREF = /^\s*REF\s+("?)([^\s"]+)\1/i;
const RE_MAYBE = /\[[^\]]*(?:\d|!)/;

// Документ читаем двумя запросами: каждый лишний заметно замедляет большую работу
async function load(ctx, fresh = false) {
  const doc = ctx.document;
  const body = doc.body.paragraphs;
  body.load('text,isListItem,outlineLevel,style');
  const notes = api('1.5') ? [doc.body.footnotes, doc.body.endnotes] : [];
  notes.forEach((n) => n.load('items'));
  const codes = api('1.5') && (live === null || fresh) ? doc.body.fields : null;
  codes?.load('code');
  const tracked = api('1.6') ? doc.body.getTrackedChanges() : null;
  tracked?.load('type');
  await ctx.sync();
  if (codes) live = codes.items.some((x) => RE_NUMREF.test(x.code || ''));
  // Источник, удалённый в режиме исправлений, в документе ещё лежит. Спрашивать о каждом долго,
  // поэтому сначала узнаём, есть ли такие удаления вообще
  const struck = tracked ? tracked.items.some((x) => x.type === 'Deleted') : api('1.4');

  const proxies = [];
  const paras = [];
  const sets = notes.flatMap((n) => n.items).map((n) => n.body.paragraphs);
  if (sets.length) {
    sets.forEach((s) => s.load('text'));
    await ctx.sync();
    for (const s of sets) for (const p of s.items) {
      proxies.push(p);
      paras.push({ text: p.text, isList: false, list: '', level: 0, toc: false, note: true });
    }
  }
  for (const p of body.items) {
    const style = p.style || '';
    const m = RE_HEAD.exec(style);
    const out = p.outlineLevel;
    proxies.push(p);
    paras.push({
      text: p.text, isList: !!p.isListItem, list: '',
      level: m ? Number(m[1]) : out >= 1 && out <= 9 ? out : 0,
      toc: RE_TOC.test(style),
    });
  }

  const region = locateBibliography(paras);
  const inRegion = region ? Array.from({ length: region.end - region.start }, (_, k) => region.start + k) : [];
  const lists = inRegion.filter((i) => paras[i].isList).map((i) => [i, proxies[i].listItemOrNullObject]);
  lists.forEach(([, li]) => li.load('listString'));
  const marks = live ? inRegion.filter((i) => paras[i].text.trim()).map((i) => [i, proxies[i].getRange('Content').getBookmarks(true, false)]) : [];
  const refs = [];
  if (live) paras.forEach((p, i) => {
    if (p.toc || !RE_MAYBE.test(p.text)) return;
    const f = proxies[i].fields;
    f.load('code,result/text');
    refs.push([i, f]);
  });
  if (lists.length || marks.length || refs.length) await ctx.sync();
  for (const [i, li] of lists) if (!li.isNullObject) paras[i].list = li.listString || '';
  for (const [i, m] of marks) paras[i].marks = m.value || [];
  for (const [i, f] of refs) {
    paras[i].refs = f.items.map((x) => [RE_ANYREF.exec(x.code || ''), x]).filter(([m]) => m)
      .map(([m, x]) => ({ mark: m[2], text: x.result.text, code: x.code }));
  }

  if (struck && region) {
    try {
      const now = inRegion.map((i) => [i, proxies[i].getReviewedText('Current')]);
      await ctx.sync();
      for (const [i, r] of now) if (paras[i].text.trim() && !String(r.value).trim()) paras[i].struck = true;
    } catch { /* Word не показывает исправления: считаем список таким, какой он есть */ }
  }
  return { paras, proxies, region };
}

export const readDocument = (fresh = false) => Word.run(async (ctx) => {
  const { paras, region } = await load(ctx, fresh);
  return { paras, region };
});

// Кто ведёт ссылки в документе: Zotero и подобные перенумеровывают сами
export async function findManager() {
  if (!api('1.4')) return null;
  try {
    return await Word.run(async (ctx) => {
      const f = ctx.document.body.fields;
      f.load('code');
      await ctx.sync();
      const codes = f.items.map((x) => x.code || '');
      if (codes.some((c) => /ZOTERO_ITEM/.test(c))) return 'Zotero';
      if (codes.some((c) => /CSL_CITATION|Mendeley/i.test(c))) return 'Mendeley';
      if (codes.some((c) => /EN\.CITE/.test(c))) return 'EndNote';
      return codes.some((c) => /^\s*CITATION\s/.test(c)) ? 'Word' : null;
    });
  } catch { return null; }
}

// Код для поиска Word: служебные знаки
const query = (s) => s.replace(/\^/g, '^^').replace(/\t/g, '^t').replace(/\v/g, '^l');

// jobs: [{ p, text, edits: [{ start, old, new }] }], deletions: [p]
// text – каким абзац должен быть сейчас; если он другой, абзац не трогаем.
// Сначала всё находим, потом меняем одним запросом: для Word это один шаг отмены.
export const applyJobs = (jobs, deletions = [], onProgress = () => {}) => Word.run(async (ctx) => {
  const { paras, proxies } = await load(ctx);
  onProgress(0.3);
  const work = [];
  const failed = [];
  for (const job of jobs) {
    if (paras[job.p]?.text !== job.text) { failed.push(...job.edits.map((e) => ({ ...e, p: job.p }))); continue; }
    work.push({ ...job, para: proxies[job.p], want: applyToText(job.text, job.edits), spots: [], fields: null });
  }

  // 1. Поиск: ничего не меняем
  for (let i = 0; i < work.length; i += CHUNK) {
    for (const w of work.slice(i, i + CHUNK)) {
      const found = new Map();
      const find = (needle) => {
        if (!found.has(needle)) {
          const r = w.para.search(query(needle), { matchCase: true });
          r.load('text');
          found.set(needle, r);
        }
        return found.get(needle);
      };
      find.para = w.para;
      for (const e of [...w.edits].sort((x, y) => y.start - x.start)) {
        if (e.live && e.same) continue; // состав скобок прежний, достаточно обновить поля
        w.spots.push(spot(w.text, e, find));
      }
      if (w.edits.some((e) => e.live)) { w.fields = w.para.fields; w.fields.load('code,result/text'); }
    }
    await ctx.sync();
    onProgress(0.3 + 0.3 * Math.min(1, (i + CHUNK) / work.length));
  }
  for (const w of work) for (const x of w.spots) if (!(x.range = x.locate())) w.bad = true;
  const ready = work.filter((w) => !w.bad);

  // 2. Все правки одним запросом. Правка номеров не должна превращаться в сотни исправлений рецензента
  const doc = ctx.document;
  let tracking = null;
  if (api('1.4')) {
    doc.load('changeTrackingMode');
    await ctx.sync();
    if (doc.changeTrackingMode !== 'Off') { tracking = doc.changeTrackingMode; doc.changeTrackingMode = 'Off'; }
  }
  for (const w of ready) {
    ownFields(w).forEach((x) => x.updateResult());
    for (const { e, range } of w.spots) {
      if (e.live && e.new) putLinks(range, e.new, e.marks, e.code);
      else if (!e.old) range.insertText(e.new);
      else if (e.new) range.insertText(e.new, 'Replace');
      else range.delete();
    }
  }
  for (const p of [...deletions].sort((a, b) => b - a)) if (paras[p] && !paras[p].text.trim()) proxies[p].delete();
  if (tracking) doc.changeTrackingMode = tracking;
  let error = null;
  try { await ctx.sync(); } catch (e) { error = e; }
  onProgress(0.9);
  if (error && tracking) { doc.changeTrackingMode = tracking; await ctx.sync(); }

  // 3. Сверяем каждый абзац с тем, что должно было получиться
  const wrong = async (list) => {
    list.forEach((w) => w.para.load('text'));
    await ctx.sync();
    return list.filter((w) => w.para.text !== w.want);
  };
  let left = await wrong(ready);
  const stale = left.filter((w) => w.fields);
  if (stale.length && !error) {
    // Word не стал обновлять поля сам: вписываем верные числа внутрь полей
    stale.forEach((w) => { w.fields = w.para.fields; w.fields.load('code,result/text'); });
    await ctx.sync();
    for (const w of stale) {
      const number = new Map();
      for (const e of w.edits) if (e.live && e.new) [...numberTokens(e.new)].forEach((t, i) => number.set(e.marks[i], t.text));
      for (const x of ownFields(w)) {
        const n = number.get(RE_ANYREF.exec(x.code)[2]);
        if (n && x.result.text !== n) x.result.insertText(n, 'Replace');
      }
    }
    left = await wrong(left);
  }
  const bad = [...work.filter((w) => w.bad), ...left];
  failed.push(...bad.flatMap((w) => w.edits.map((e) => ({ ...e, p: w.p }))));
  if (error && bad.length === work.length) throw error;
  onProgress(1);
  return { done: work.reduce((n, w) => n + (bad.includes(w) ? 0 : w.edits.length), 0), failed, tracking: !!tracking };
});

// Поля абзаца, которые ведут на источники из его правок
const ownFields = (w) => {
  if (!w.fields) return [];
  const own = new Set(w.edits.flatMap((e) => e.marks || []));
  return w.fields.items.filter((x) => own.has(RE_ANYREF.exec(x.code || '')?.[2]));
};

// Где в абзаце стоит правка. find() ставит поиск в очередь, locate() отвечает после sync()
function spot(text, e, find) {
  const pick = (hits, needle, at) => hits.items.filter((r) => r.text === needle)[occurrence(text, needle, at)];
  if (e.live) {
    // Скобки ищем по знакам «[» и «]»: поиск целой записи может споткнуться о поля
    const open = e.old.slice(0, e.old.indexOf('[') + 1);
    const close = e.old.slice(e.old.lastIndexOf(']'));
    const a = find(open);
    const b = find(close);
    return { e, locate() {
      const x = pick(a, open, e.start);
      const y = pick(b, close, e.start + e.old.length - close.length);
      return x && y && x.expandTo(y);
    } };
  }
  if (e.old) { const hits = find(e.old); return { e, locate: () => pick(hits, e.old, e.start) }; }
  if (!e.start) return { e, locate: () => ({ insertText: (t) => find.para.insertText(t, 'Start') }) };
  const at = Math.max(0, e.start - 40);
  const needle = text.slice(at, e.start);
  const hits = find(needle);
  return { e, locate: () => { const r = pick(hits, needle, at); return r && { insertText: (t) => r.insertText(t, 'End') }; } };
}

// Запись вида «[4; 6]», где каждый номер – живая ссылка на закладку источника.
// Сначала ставим метки, потом заменяем их полями: так хватает одного запроса.
function putLinks(range, text, marks, code) {
  const tokens = [...numberTokens(text)];
  let draft = text;
  for (let i = tokens.length - 1; i >= 0; i--) {
    if (marks[i]) draft = `${draft.slice(0, tokens[i].start)}x${i}x${draft.slice(tokens[i].start + tokens[i].text.length)}`;
  }
  const put = range.insertText(draft, 'Replace');
  const tail = (code || '').replace(RE_ANYREF, '').trim() || '\\n \\h \\t';
  for (let i = tokens.length - 1; i >= 0; i--) {
    if (marks[i]) put.search(`x${i}x`, { matchCase: true }).getFirst().insertField('Replace', 'Ref', `${marks[i]} ${tail}`, false);
  }
  return put;
}

// Отменяет последний шаг в Word
export const undoLast = () => Word.run(async (ctx) => {
  ctx.document.undo(1);
  await ctx.sync();
});

export const jump = (p, text, start, raw) => Word.run(async (ctx) => {
  const { paras, proxies } = await load(ctx);
  // пока человек читал список, абзац мог сдвинуться
  let i = p;
  for (let d = 0; paras[i]?.text !== text && d < paras.length; d++) {
    if (paras[p - d]?.text === text) i = p - d;
    else if (paras[p + d]?.text === text) i = p + d;
  }
  if (paras[i]?.text !== text) return false;
  if (raw) {
    const r = proxies[i].search(query(raw), { matchCase: true });
    r.load('text');
    await ctx.sync();
    const hit = r.items.filter((x) => x.text === raw)[occurrence(text, raw, start)];
    if (hit) { hit.select(); await ctx.sync(); return true; }
  }
  proxies[i].getRange('Start').select();
  await ctx.sync();
  return true;
});

// links: { mark(n) – закладка источника, code – образец поля, entry(n) – абзац источника } или null
export const insertCitation = (n, links = null, usual = ', ') => Word.run(async (ctx) => {
  const sel = ctx.document.getSelection();
  const at = sel.getRange('End');
  const before = sel.paragraphs.getLast().getRange('Start').expandTo(at);
  before.load('text');
  await ctx.sync();
  const text = before.text;

  const finish = async (range, mark) => {
    let put;
    if (links) {
      const marks = [...numberTokens(mark)].map((t) => links.mark(Number(t.text)));
      const i = [...numberTokens(mark)].findIndex((t) => Number(t.text) === n);
      if (!marks[i]) marks[i] = await addBookmark(ctx, links.entry(n));
      put = putLinks(range, mark, marks, links.code);
    } else put = range.insertText(mark, 'Replace');
    put.select('End');
    await ctx.sync();
    return { mark };
  };

  // Курсор сразу после готовой ссылки: дописываем номер в неё
  const m = /\[[^[\]]+\]$/.exec(text);
  const joined = m && addToGroup(m[0], n, usual);
  if (joined) {
    if (joined === m[0]) return { mark: joined, already: true };
    const a = before.search('[');
    const b = before.search(']');
    a.load('text');
    b.load('text');
    await ctx.sync();
    if (a.items.length && b.items.length) {
      const old = a.items[a.items.length - 1].expandTo(b.items[b.items.length - 1]);
      return finish(old, joined);
    }
  }
  const mark = `[${n}]`;
  if (text && !/[\s\u00a0(«]$/.test(text)) return finish(at.insertText(' ', 'End').getRange('End'), mark);
  return finish(at, mark);
});

// У нового источника закладки ещё нет: ставим свою
async function addBookmark(ctx, entry) {
  const { paras, proxies } = await load(ctx);
  if (paras[entry.p]?.text !== entry.text) return null;
  const name = `Nomerok_${Date.now().toString(36)}`;
  proxies[entry.p].getRange('Content').insertBookmark(name);
  await ctx.sync();
  return name;
}

// ---------- Память внутри документа ----------

export function loadMemory() {
  try { return JSON.parse(Office.context.document.settings.get(KEY)) || null; } catch { return null; }
}

export const saveMemory = (data) => new Promise((ok) => {
  const s = Office.context.document.settings;
  s.set(KEY, JSON.stringify(data));
  s.set('Office.AutoShowTaskpaneWithDocument', true); // открывать панель вместе с этим документом
  s.saveAsync(() => ok());
});

// ---------- Слежение ----------

// onChange(true) – правка могла задеть список или ссылки; onChange(false) – обычный набор текста
export async function watch(onChange) {
  let live = false;
  let heard = false;
  if (api('1.6')) {
    // Удаление строки Word часто показывает как правку соседнего абзаца,
    // поэтому смотрим, что это за абзац: запись списка, ссылка или простой текст
    const ids = new Set();
    let timer;
    const look = async () => {
      const list = [...ids].slice(0, 30);
      ids.clear();
      let matters = true;
      try {
        matters = await Word.run(async (ctx) => {
          const got = list.map((id) => ctx.document.getParagraphByUniqueLocalId(id));
          got.forEach((p) => p.load('text,isListItem'));
          await ctx.sync();
          return got.some((p) => p.isListItem || !p.text.trim() || RE_MAYBE.test(p.text) || /^\s*\[?\d{1,4}[\].)]/.test(p.text));
        });
      } catch { /* абзаца уже нет: значит, что-то удалили */ }
      onChange(matters);
    };
    const now = async () => { heard = true; onChange(true); };
    const later = async (e) => {
      heard = true;
      (e?.uniqueLocalIds || []).forEach((id) => ids.add(id));
      clearTimeout(timer);
      timer = setTimeout(look, 500);
    };
    try {
      await Word.run(async (ctx) => {
        ctx.document.onParagraphAdded.add(now);
        ctx.document.onParagraphChanged.add(later);
        ctx.document.onParagraphDeleted.add(now);
        await ctx.sync();
      });
      live = true;
    } catch { /* останется опрос по таймеру */ }
  }
  // О части правок Word не сообщает. Время от времени сверяем только текст: это быстро
  let last = null;
  let busy = false;
  setInterval(async () => {
    if (busy) return;
    busy = true;
    try {
      const text = await Word.run(async (ctx) => {
        const { body } = ctx.document;
        // body.text отдаёт большой документ не целиком
        const now = api('1.4') ? body.getReviewedText('Current') : body.load('text');
        await ctx.sync();
        return api('1.4') ? now.value : body.text;
      });
      // Событие могло прийти, когда Word ещё не закончил правку, поэтому сверяемся и после событий
      if (last !== null && text !== last) onChange(!heard);
      last = text;
      heard = false;
    } catch { /* Word занят, проверим в следующий раз */ } finally { busy = false; }
  }, live ? 15000 : 5000);
  return live;
}
