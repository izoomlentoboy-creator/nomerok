// Связь с Word: чтение абзацев, точечная замена, слежение за правками.
import { locateBibliography, occurrence, addToGroup, applyToText, numberTokens } from './engine.js';

const KEY = 'nomerok';
const CHUNK = 60; // правок за один запрос к Word

const api = (v) => Office.context.requirements.isSetSupported('WordApi', v);

const RE_HEAD = /^(?:heading|заголовок)\s*(\d)/i;
const RE_TOC = /^(?:toc|оглавление)(?:\s|\d|$)/i;

// Сноски ставим перед основным текстом: так список литературы
// всегда тянется до конца массива и сноски в него не попадают.
let live = null; // есть ли в документе перекрёстные ссылки на номера; null – ещё не смотрели
const seenRefs = new Map(); // текст абзаца и его очередь среди одинаковых → ссылки, чтобы не читать поля заново
const RE_NUMREF = /^\s*REF\s+("?)([^\s"]+)\1(?=\s).*\\[nrw]\b/i;
const RE_ANYREF = /^\s*REF\s+("?)([^\s"]+)\1/i;
const RE_MAYBE = /\[[^\]]*(?:\d|!)/;

async function readRefs(ctx, paras, proxies, fresh) {
  if (!api('1.5')) return;
  if (live === null || fresh) {
    const f = ctx.document.body.fields;
    f.load('code');
    await ctx.sync();
    live = f.items.some((x) => RE_NUMREF.test(x.code || ''));
  }
  if (!live) return;
  if (fresh) seenRefs.clear();
  const count = new Map();
  const ask = [];
  paras.forEach((p, i) => {
    if (p.toc || !RE_MAYBE.test(p.text)) return;
    const n = (count.get(p.text) || 0) + 1;
    count.set(p.text, n);
    const key = `${n}\n${p.text}`;
    if (seenRefs.has(key)) { p.refs = seenRefs.get(key); return; }
    ask.push([i, key]);
  });
  for (let k = 0; k < ask.length; k += 150) {
    const part = ask.slice(k, k + 150).map(([i, key]) => {
      const f = proxies[i].fields;
      f.load('code,result/text');
      return [i, key, f];
    });
    await ctx.sync();
    for (const [i, key, f] of part) {
      paras[i].refs = f.items.map((x) => [RE_ANYREF.exec(x.code || ''), x]).filter(([m]) => m)
        .map(([m, x]) => ({ mark: m[2], text: x.result.text, code: x.code }));
      seenRefs.set(key, paras[i].refs);
    }
  }
}

async function load(ctx, fresh = false) {
  const body = ctx.document.body.paragraphs;
  body.load('text,isListItem,outlineLevel,style');
  let notes = null;
  if (api('1.5')) {
    notes = [ctx.document.body.footnotes, ctx.document.body.endnotes];
    notes.forEach((n) => n.load('items'));
  }
  await ctx.sync();

  const proxies = [];
  const paras = [];
  if (notes) {
    const sets = notes.flatMap((n) => n.items).map((n) => n.body.paragraphs);
    if (sets.length) {
      sets.forEach((s) => s.load('text'));
      await ctx.sync();
      for (const s of sets) for (const p of s.items) {
        proxies.push(p);
        paras.push({ text: p.text, isList: false, list: '', level: 0, toc: false, note: true });
      }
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
  if (region) {
    const items = [];
    for (let i = region.start; i < region.end; i++) {
      if (paras[i].isList) {
        const li = proxies[i].listItemOrNullObject;
        li.load('listString');
        items.push([i, li]);
      }
    }
    let reviewed = [];
    if (api('1.4')) {
      // Источник, удалённый в режиме исправлений, в документе ещё лежит
      for (let i = region.start; i < region.end; i++) reviewed.push([i, proxies[i].getReviewedText('Current')]);
    }
    try {
      await ctx.sync();
    } catch (e) {
      if (!reviewed.length) throw e;
      reviewed = [];
      items.forEach(([, li]) => li.load('listString'));
      await ctx.sync();
    }
    for (const [i, li] of items) if (!li.isNullObject) paras[i].list = li.listString || '';
    for (const [i, r] of reviewed) {
      if (paras[i].text.trim() && !String(r.value).trim()) paras[i].struck = true;
    }
  }
  await readRefs(ctx, paras, proxies, fresh);
  if (region && live) {
    const marks = [];
    for (let i = region.start; i < region.end; i++) {
      if (paras[i].text.trim()) marks.push([i, proxies[i].getRange('Content').getBookmarks(true, false)]);
    }
    await ctx.sync();
    for (const [i, m] of marks) paras[i].marks = m.value || [];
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
export const applyJobs = (jobs, deletions = [], onProgress = () => {}) => Word.run(async (ctx) => {
  const { paras, proxies } = await load(ctx);
  const failed = [];
  const queue = [];
  const liveJobs = [];
  for (const job of jobs) {
    if (!paras[job.p] || paras[job.p].text !== job.text) { failed.push(...job.edits.map((e) => ({ ...e, p: job.p }))); continue; }
    if (job.edits.some((e) => e.live)) { liveJobs.push(job); continue; }
    for (const e of job.edits) queue.push({ ...e, p: job.p, text: job.text });
  }
  const total = queue.length + liveJobs.length;

  // Правка номеров не должна превращаться в сотни исправлений рецензента
  let tracking = null;
  if (api('1.4')) {
    ctx.document.load('changeTrackingMode');
    await ctx.sync();
    if (ctx.document.changeTrackingMode !== 'Off') {
      tracking = ctx.document.changeTrackingMode;
      ctx.document.changeTrackingMode = 'Off';
    }
  }

  let done = 0;
  try {
    // Абзац целиком попадает в одну порцию: номера вхождений считаны до правок
    for (let i = 0; i < queue.length;) {
      let j = Math.min(i + CHUNK, queue.length);
      while (j < queue.length && queue[j].p === queue[j - 1].p) j++;
      const part = queue.slice(i, j);
      const found = new Map();
      for (const e of part) {
        if (e.old) { e.needle = e.old; e.at = e.start; }
        else if (e.start > 0) { e.at = Math.max(0, e.start - 40); e.needle = e.text.slice(e.at, e.start); }
        if (!e.needle) continue;
        const id = `${e.p}\n${e.needle}`;
        if (!found.has(id)) {
          const r = proxies[e.p].search(query(e.needle), { matchCase: true });
          r.load('text');
          found.set(id, r);
        }
        e.hits = found.get(id);
      }
      await ctx.sync();
      for (const e of part) {
        if (!e.needle) { proxies[e.p].insertText(e.new, 'Start'); done++; continue; }
        const hit = e.hits.items.filter((r) => r.text === e.needle)[occurrence(e.text, e.needle, e.at)];
        if (!hit) { failed.push(e); continue; }
        if (!e.old) hit.insertText(e.new, 'End');
        else if (e.new) hit.insertText(e.new, 'Replace');
        else hit.delete();
        done++;
      }
      await ctx.sync();
      i = j;
      onProgress(i / total);
    }
    for (let i = 0; i < liveJobs.length; i += CHUNK) {
      const res = await applyLive(ctx, proxies, liveJobs.slice(i, i + CHUNK));
      done += res.done;
      failed.push(...res.failed);
      onProgress((queue.length + Math.min(i + CHUNK, liveJobs.length)) / total);
    }
    for (const p of [...deletions].sort((a, b) => b - a)) if (paras[p] && !paras[p].text.trim()) proxies[p].delete();
    await ctx.sync();
  } finally {
    if (tracking) { ctx.document.changeTrackingMode = tracking; await ctx.sync(); }
  }
  return { done, failed, tracking: !!tracking };
});

// Числа в только что вставленной записи превращаем в поля REF, с конца к началу
async function makeFields(ctx, puts) {
  const fill = [];
  for (const { range, text, marks, code } of puts) {
    const own = [...numberTokens(text)].map((t, i) => {
      if (!marks[i]) return null;
      const hits = range.search(t.text);
      hits.load('text');
      return { hits, at: occurrence(text, t.text, t.start), mark: marks[i], tail: (code || '').replace(RE_ANYREF, '').trim() || '\\n \\h \\t' };
    });
    fill.push(...own.filter(Boolean).reverse());
  }
  if (!fill.length) return;
  await ctx.sync();
  for (const f of fill) f.hits.items[f.at]?.insertField('Replace', 'Ref', `${f.mark} ${f.tail}`, false);
  await ctx.sync();
}

// Живые ссылки. Там, где состав скобок прежний, просим Word обновить поля. Там, где
// источник исчез, собираем скобки заново и ставим новые поля на нужные закладки.
async function applyLive(ctx, proxies, jobs) {
  const work = jobs.map((job) => ({
    ...job, para: proxies[job.p], want: applyToText(job.text, job.edits),
    rebuild: job.edits.filter((e) => !e.same).sort((a, b) => b.start - a.start),
  }));

  // 1. Скобки ищем по знакам «[» и «]»: поиск целой записи может споткнуться о поля
  const spots = [];
  for (const w of work) for (const e of w.rebuild) {
    const open = e.old.slice(0, e.old.indexOf('[') + 1);
    const close = e.old.slice(e.old.lastIndexOf(']'));
    const a = w.para.search(query(open), { matchCase: true });
    const b = w.para.search(query(close), { matchCase: true });
    a.load('text');
    b.load('text');
    spots.push({ w, e, open, close, a, b });
  }
  if (spots.length) await ctx.sync();
  const puts = [];
  for (const { w, e, open, close, a, b } of spots) {
    const x = a.items.filter((r) => r.text === open)[occurrence(w.text, open, e.start)];
    const y = b.items.filter((r) => r.text === close)[occurrence(w.text, close, e.start + e.old.length - close.length)];
    if (!x || !y) { w.bad = true; continue; }
    const range = x.expandTo(y);
    if (!e.new) { range.delete(); continue; }
    const put = range.insertText(e.new, 'Replace');
    puts.push({ range: put, text: e.new, marks: e.marks, code: e.code });
  }
  if (spots.length) await ctx.sync();
  await makeFields(ctx, puts.reverse()); // 2. числа снова становятся живыми ссылками

  // 3. Обновляем поля и сверяем каждый абзац с тем, что должно было получиться
  const refresh = async (list, act) => {
    for (const w of list) { w.fields = w.para.fields; w.fields.load('code,result/text'); }
    await ctx.sync();
    for (const w of list) {
      const own = new Set(w.edits.flatMap((e) => e.marks || []));
      w.fields.items.filter((x) => own.has(RE_ANYREF.exec(x.code || '')?.[2])).forEach((x) => act(x, w));
      w.para.load('text');
    }
    await ctx.sync();
    return list.filter((w) => w.para.text !== w.want);
  };
  let left = await refresh(work.filter((w) => !w.bad), (x) => x.updateResult());
  if (left.length) {
    // Word не стал обновлять поле сам: вписываем верное число внутрь поля
    const number = (w) => {
      const m = new Map();
      for (const e of w.edits) if (e.new) [...numberTokens(e.new)].forEach((t, i) => m.set(e.marks[i], t.text));
      return m;
    };
    left = await refresh(left, (x, w) => {
      const n = number(w).get(RE_ANYREF.exec(x.code)[2]);
      if (n && x.result.text !== n) x.result.insertText(n, 'Replace');
    });
  }
  const bad = [...work.filter((w) => w.bad), ...left];
  return {
    done: work.reduce((n, w) => n + (bad.includes(w) ? 0 : w.edits.length), 0),
    failed: bad.flatMap((w) => w.edits.map((e) => ({ ...e, p: w.p }))),
  };
}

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
    if (links) {
      const marks = [...numberTokens(mark)].map((t) => links.mark(Number(t.text)));
      const i = [...numberTokens(mark)].findIndex((t) => Number(t.text) === n);
      if (!marks[i]) marks[i] = await addBookmark(ctx, links.entry(n));
      await makeFields(ctx, [{ range, text: mark, marks, code: links.code }]);
    }
    range.select('End');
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
      return finish(old.insertText(joined, 'Replace'), joined);
    }
  }
  const mark = `[${n}]`;
  if (text && !/[\s\u00a0(«]$/.test(text)) at.insertText(' ', 'Start');
  return finish(at.getRange('End').insertText(mark, 'End'), mark);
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

export async function watch(onChange) {
  let live = false;
  if (api('1.6')) {
    try {
      await Word.run(async (ctx) => {
        const fire = async () => { onChange(); };
        ctx.document.onParagraphAdded.add(fire);
        ctx.document.onParagraphChanged.add(fire);
        ctx.document.onParagraphDeleted.add(fire);
        await ctx.sync();
      });
      live = true;
    } catch { /* останется опрос по таймеру */ }
  }
  setInterval(onChange, live ? 20000 : 5000);
  return live;
}
