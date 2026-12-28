// Упрощённый Word для демонстрации и тестов. Строг в главном: свойство нельзя
// прочитать, пока его не запросили через load() и не выполнили sync().

export function createWord({ paras, notes = [], fields = [], settings = {}, sets = 1.6 }) {
  const model = { paras, notes, fields, settings, tracking: 'Off', selection: { para: null, start: 0, end: 0 }, syncs: 0 };
  const handlers = [];
  const views = new Set();
  model.onRender = (f) => views.add(f);
  model.changed = () => { views.forEach((f) => f()); handlers.forEach((f) => f({})); };
  paras.concat(...notes).forEach((p) => { p.live = new Set(); });

  // Номер абзаца в своём списке (numId различает списки одного документа)
  const number = (p) => {
    let n = 0;
    for (const q of model.paras) { if (q.isListItem && q.numId === p.numId) n++; if (q === p) return n; }
    return 0;
  };
  // Поля REF: { s, e, code }. Что покажет Word после обновления поля
  const refName = (code) => /REF\s+(\S+)/.exec(code)?.[1];
  const refResult = (code) => {
    const src = model.paras.find((p) => p.marks?.includes(refName(code)));
    if (!/\\[nrw]/.test(code)) return null; // ссылка на таблицу или рисунок: текст прежний
    return src ? String(src.isListItem ? number(src) : 0) : 'Ошибка! Источник ссылки не найден.';
  };
  model.updateFields = () => { // F9
    for (const p of [...model.paras, ...model.notes.flat()]) for (const f of [...(p.flds || [])]) splice(p, f.s, f.e, refResult(f.code) ?? p.text.slice(f.s, f.e), f);
    model.changed();
  };
  model.number = number;

  const splice = (p, start, end, text, keep = null) => {
    const d = text.length - (end - start);
    // правка, накрывшая поле целиком, удаляет его
    if (p.flds && end > start) p.flds = p.flds.filter((f) => f === keep || !(f.s >= start && f.e <= end));
    for (const f of p.flds || []) {
      if (f === keep) { f.e += d; continue; }
      if (f.s >= end) { f.s += d; f.e += d; } else if (f.e >= end) f.e += d;
    }
    p.text = p.text.slice(0, start) + text + p.text.slice(end);
    for (const r of p.live) {
      if (r.s >= end && !(r.s === start && r.e === start)) r.s += d;
      if (r.e >= end) r.e += d;
    }
  };

  class Obj {
    constructor(ctx) { this.ctx = ctx; this.vals = {}; this.pending = []; }
    load(what) {
      this.pending = String(what).split(',').map((x) => x.trim().replace(/^items\/?/, '')).filter(Boolean);
      this.ctx.queue.push(this);
      return this;
    }
    get(name) {
      if (!(name in this.vals)) throw new Error(`Свойство ${name} не загружено`);
      return this.vals[name];
    }
  }
  const expose = (cls, names) => names.forEach((n) => Object.defineProperty(cls.prototype, n, { get() { return this.get(n); } }));

  class Range extends Obj {
    constructor(ctx, p, s, e) { super(ctx); this.p = p; this.s = s; this.e = e; p.live.add(this); }
    flush() { for (const n of this.pending) this.vals[n] = n === 'text' ? this.p.text.slice(this.s, this.e) : undefined; }
    insertText(t, where) {
      if (!['Replace', 'Start', 'End'].includes(where)) throw new Error('InvalidArgument');
      const { p } = this;
      const [a, b] = where === 'Replace' ? [this.s, this.e] : where === 'Start' ? [this.s, this.s] : [this.e, this.e];
      splice(p, a, b, t);
      return new Range(this.ctx, p, a, a + t.length);
    }
    delete() { splice(this.p, this.s, this.e, ''); }
    search(q, o) { return search(this.ctx, this.p, q, this.s, this.e, o); }
    select(mode) {
      const { p } = this;
      model.selection = { para: p, start: mode === 'End' ? this.e : this.s, end: this.e };
      model.onSelect?.(model.selection);
    }
    getRange(where) { const x = where === 'End' ? this.e : this.s; return new Range(this.ctx, this.p, x, where ? x : this.e); }
    expandTo(r) { return new Range(this.ctx, this.p, Math.min(this.s, r.s), Math.max(this.e, r.e)); }
    insertField(where, type, text) {
      if (where !== 'Replace' || type !== 'Ref') throw new Error('InvalidArgument');
      const code = ` REF ${text} `;
      const res = refResult(code);
      splice(this.p, this.s, this.e, res);
      const s = this.s;
      (this.p.flds ||= []).push({ s, e: s + res.length, code });
      this.p.flds.sort((a, b) => a.s - b.s);
    }
    getBookmarks() { const r = { value: undefined }; this.ctx.after.push(() => { r.value = [...(this.p.marks || [])]; }); return r; }
    insertBookmark(name) { (this.p.marks ||= []).push(name); }
    get paragraphs() { const { ctx, p } = this; return { getLast: () => new Para(ctx, p), getFirst: () => new Para(ctx, p) }; }
  }
  expose(Range, ['text']);

  function search(ctx, p, q, s, e) {
    if (q.length > 255) throw new Error('SearchStringInvalidOrTooLong');
    const needle = q.replace(/\^t/g, '\t').replace(/\^l/g, '\v').replace(/\^\^/g, '^');
    const same = (x) => x.replace(/\u00a0/g, ' '); // Word не различает пробелы при поиске
    const items = [];
    const text = same(p.text);
    for (let i = text.indexOf(same(needle), s); i >= 0 && i + needle.length <= e; i = text.indexOf(same(needle), i + needle.length)) {
      items.push(new Range(ctx, p, i, i + needle.length));
    }
    return new List(ctx, items);
  }

  class List extends Obj {
    constructor(ctx, list) { super(ctx); this.list = list; }
    flush() { for (const x of this.list) { x.pending = this.pending; x.flush(); } this.vals.items = this.list; }
  }
  expose(List, ['items']);

  class Field extends Obj {
    constructor(ctx, p, f) {
      super(ctx);
      this.p = p;
      this.f = f;
      const say = () => p.text.slice(f.s, f.e);
      let text;
      this.result = {
        get text() { if (text === undefined) throw new Error('Свойство result/text не загружено'); return text; },
        insertText: (t) => { if (!model.lockResults) splice(p, f.s, f.e, t, f); },
      };
      this.flush = () => {
        for (const n of this.pending) if (n === 'code') this.vals.code = f.code; else if (n === 'result/text') text = say();
      };
    }
    updateResult() { if (!model.lazyFields) splice(this.p, this.f.s, this.f.e, refResult(this.f.code), this.f); }
  }
  expose(Field, ['code']);

  class Para extends Obj {
    constructor(ctx, p) { super(ctx); this.p = p; }
    flush() {
      const { p } = this;
      const all = { text: p.text, isListItem: !!p.isListItem, outlineLevel: p.outlineLevel ?? 10, style: p.style || 'Обычный' };
      for (const n of this.pending) this.vals[n] = all[n];
    }
    search(q, o) { return search(this.ctx, this.p, q, 0, this.p.text.length, o); }
    getRange(where) { return new Range(this.ctx, this.p, 0, this.p.text.length).getRange(where); }
    insertText(t, where) { return new Range(this.ctx, this.p, 0, this.p.text.length).insertText(t, where); }
    get fields() { return new List(this.ctx, (this.p.flds || []).map((f) => new Field(this.ctx, this.p, f))); }
    getReviewedText() { const r = { value: undefined }; this.ctx.after.push(() => { r.value = this.p.struck ? '' : this.p.text; }); return r; }
    delete() { model.paras.splice(model.paras.indexOf(this.p), 1); }
    get listItemOrNullObject() {
      const o = new Obj(this.ctx);
      const { p } = this;
      o.flush = () => { o.vals.listString = `${number(p)}.`; o.vals.isNullObject = !p.isListItem; };
      Object.defineProperties(o, { listString: { get: () => o.get('listString') }, isNullObject: { get: () => o.get('isNullObject') } });
      return o;
    }
  }
  expose(Para, ['text', 'isListItem', 'outlineLevel', 'style']);

  const run = async (fn) => {
    const ctx = { queue: [], after: [], track: null };
    const doc = new Obj(ctx);
    doc.flush = () => { doc.vals.changeTrackingMode = model.tracking; };
    Object.defineProperty(doc, 'changeTrackingMode', { get: () => doc.get('changeTrackingMode'), set: (v) => { model.tracking = v; } });
    const noteList = (l) => new List(ctx, l.map((n) => ({ flush() {}, body: { get paragraphs() { return new List(ctx, n.map((p) => new Para(ctx, p))); } } })));
    doc.body = {
      get paragraphs() { return new List(ctx, model.paras.map((p) => new Para(ctx, p))); },
      get footnotes() { return noteList(model.notes); },
      get endnotes() { return noteList([]); },
      get fields() { return new List(ctx, [...model.fields.map((f) => ({ flush() {}, ...f })), ...model.paras.flatMap((p) => (p.flds || []).map((f) => new Field(ctx, p, f)))]); },
    };
    doc.getSelection = () => {
      const s = model.selection;
      if (!s.para) throw new Error('Нет выделения');
      return new Range(ctx, s.para, s.start, s.end);
    };
    for (const n of ['onParagraphAdded', 'onParagraphChanged', 'onParagraphDeleted']) doc[n] = { add: (f) => handlers.push(f) };
    ctx.document = doc;
    ctx.sync = async () => {
      model.syncs++;
      await null;
      ctx.queue.splice(0).forEach((o) => o.flush());
      ctx.after.splice(0).forEach((f) => f());
    };
    const state = () => JSON.stringify([model.paras, model.notes].flat(3).map((p) => p.text));
    const before = state();
    try { return await fn(ctx); } finally {
      await ctx.sync();
      if (before !== state()) model.changed();
    }
  };

  const Office = {
    onReady: (f) => f?.({ host: 'Word' }),
    context: {
      requirements: { isSetSupported: (_, v) => Number(v) <= sets },
      document: { settings: {
        get: (k) => model.settings[k] ?? null,
        set: (k, v) => { model.settings[k] = v; },
        saveAsync: (f) => f({ status: 'succeeded' }),
      } },
    },
  };
  return { model, Word: { run }, Office };
}
