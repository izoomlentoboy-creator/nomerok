// Замена документа Word для проверок: абзацы, список с номерами, поля REF и закладки.
// Поле в счёте знаков занимает место так же, как в Word: код, разделитель, результат, конец.
export function mockDoc(paras) {
  // s – знаки документа; у каждого {c, h}: h – знак служебный, в тексте не виден
  const D = { isHost: 'Document', trackrevisions: false, saved: true, log: [] };
  let cs = [];
  let ps = [];
  let fields = [];
  let marks = [];
  const add = (t, extra = {}) => { for (const c of t) cs.push({ c, ...extra }); };
  for (const p of paras) {
    const pa = { list: !!p.isList, level: p.level || 0, toc: !!p.toc, shown: p.list };
    const from = cs.length;
    for (const piece of p.parts || [p.text]) {
      if (typeof piece === 'string') add(piece, { f: p.font || 'body' });
      else if (!piece.code) add(piece.text, { f: piece.font });
      else {
        const f = { code: piece.code, mark: piece.mark };
        add('\u0013' + piece.code + '\u0014', { hid: true, fld: f });
        add(piece.text, { fld: f, f: piece.font || 'num' });
        add('\u0015', { hid: true, fld: f });
        fields.push(f);
      }
    }
    for (const m of p.marks || []) marks.push({ name: m, ch: () => cs.indexOf(first) , first: null });
    const first = cs[from];
    cs.push({ c: '\r', pa });
    const head = cs[from];
    for (const m of (p.marks || []).map((x, i) => marks[marks.length - (p.marks.length - i)])) m.first = head;
    ps.push(pa);
  }
  const text = (a, b) => {
    const part = cs.slice(a, b).filter((x) => !x.hid);
    // Вычеркнутое Word отдаёт, только если спросили его одного
    const seen = part.filter((x) => !x.del);
    return (seen.length ? seen : part).map((x) => x.c).join('');
  };
  const end = (x) => x.c === '\r' && !x.del;
  const paraAt = (i) => { let a = i; while (a > 0 && !end(cs[a - 1])) a--; let b = i; while (b < cs.length && !end(cs[b])) b++; return [a, Math.min(b + 1, cs.length)]; };
  const splice = (a, b, t, f) => { const inside = cs[a]?.fld && cs[a - 1]?.fld === cs[a].fld && !cs[a].hid ? { fld: cs[a].fld } : {}; cs.splice(a, b - a, ...[...t].map((c) => ({ c, f, ...inside }))); };
  function struck(a, b) {
    const L = [];
    const at = (i) => cs[i].del || cs[i].old;
    for (let i = a; i < b; i++) if (at(i)) { const x = i; while (i < b && at(i) === at(x)) i++; L.push({ isHost: 'Revision', type: 2, range: range(x, i) }); i--; }
    return { isHost: 'Revisions', count: L.length, items: () => L };
  }
  const numbers = () => { let n = 0; const m = new Map(); for (const x of cs) if (x.pa?.list && !x.del) m.set(x.pa, `${++n}.`); return m; };
  function fieldObj(f) {
    const ix = () => { const a = cs.findIndex((x) => x.fld === f); let b = a; while (cs[b + 1]?.fld === f) b++; const sep = cs.findIndex((x) => x.fld === f && x.c === '\u0014'); return [a, sep, b]; };
    return {
      isHost: 'Field', f,
      get code() { const [a, s] = ix(); return { isHost: 'Range', text: f.code, start: a + 1, end: s }; },
      get result() { const [, s, b] = ix(); return range(s + 1, b); },
      update() { const m = marks.find((x) => x.name === f.mark); const [, s, b] = ix(); const at = m ? cs.indexOf(m.first) : -1; const pa = at < 0 ? null : cs.slice(at).find((x) => x.pa && !x.del).pa; const n = pa && numbers().get(pa); const t = n ? n.replace('.', '') : 'Ошибка! Источник ссылки не найден.'; const look = cs[s + 1]?.f; cs.splice(s + 1, b - s - 1, ...[...t].map((c) => ({ c, f: look, fld: f }))); return true; },
    };
  }
  function para(a, b) {
    const pa = cs[b - 1].pa;
    return {
      isHost: 'Paragraph', get range() { return range(a, b); }, get outlinelevel() { return pa.level || 10; }, get style() { return pa.style ?? (pa.toc ? 'toc 1' : 'Обычный'); }, set style(x) { pa.style = isNaN(x) ? x : Number(x); },
    };
  }
  function range(a, b) {
    const r = {
      isHost: 'Range', start: a, end: b,
      get text() { return text(this.start, this.end); },
      set text(t) { if (this.start === 0 && this.end === cs.length) { cs = [...t].map((c) => (c === '\r' ? { c, pa: { level: 0 } } : { c, f: 'body' })).concat({ c: '\r', pa: { level: 0 } }); this.end = cs.length; return; } const look = cs[this.start]?.f; splice(this.start, this.end, t, look); this.end = this.start + t.length; },
      get font() { const o = cs[this.start]?.f; return { isHost: 'Font', name: o, get duplicate() { return this; } }; },
      set font(x) { for (let i = this.start; i < this.end; i++) cs[i].f = x.name; },
      insertbefore(t) { splice(this.start, this.start, t, cs[this.start]?.f); this.end += t.length; },
      insertafter(t) { splice(this.end, this.end, t, cs[this.end - 1]?.f); this.end += t.length; },
      delete() { cs.splice(this.start, this.end - this.start); this.end = this.start; },
      collapse(d) { if (d === 0) this.start = this.end; else this.end = this.start; },
      setrange(x, y) { this.start = x; this.end = y; },
      get duplicate() { return range(this.start, this.end); },
      select() { D.cursor = this.start; },
      get characters() { return { isHost: 'Characters', item: (i) => range(r.start + i - 1, r.start + i) }; },
      get paragraphs() {
        const list = []; let i = r.start;
        do { const [x, y] = paraAt(Math.min(i, cs.length - 1)); list.push(para(x, y)); i = y; } while (i < r.end);
        return { isHost: 'Paragraphs', items: () => list, item: (k) => list[k - 1], count: list.length };
      },
      get fields() {
        const list = fields.filter((f) => { const k = cs.findIndex((x) => x.fld === f); return k >= r.start && k < r.end; }).sort((x, y) => cs.findIndex((c) => c.fld === x) - cs.findIndex((c) => c.fld === y)).map(fieldObj);
        return { isHost: 'Fields', items: () => list, item: (k) => list[k - 1], count: list.length };
      },
      get bookmarks() { const list = marks.map((m) => ({ isHost: 'Bookmark', name: m.name, start: cs.indexOf(m.first), end: cs.indexOf(m.first) + 1 })).filter((m) => m.start >= r.start && m.start < r.end); return { isHost: 'Bookmarks', items: () => list }; },
      get revisions() { return struck(r.start, r.end); },
      get listformat() {
        const [, y] = paraAt(Math.min(r.start, cs.length - 1)); const pa = cs[y - 1].pa;
        return { isHost: 'ListFormat', listtype: pa.list ? 3 : 0, get liststring() { return pa.list ? numbers().get(pa) : ''; } };
      },
      get find() { const me = this; return { isHost: 'Find', clearformatting() {}, matchwildcards: false, forward: true, wrap: 0, text: '', execute() { for (let i = me.start; i < cs.length; i++) if (text(i, i + this.text.length) === this.text) { me.start = i; me.end = i + this.text.length; return true; } return false; } }; },
      get storytype() { return 1; },
    };
    return r;
  }
  Object.assign(D, {
    range: (a, b) => range(a, b),
    footnotes: { isHost: 'n', count: 0 }, endnotes: { isHost: 'n', count: 0 },
    name: 'Работа.docx', fullname: '/Работа.docx', protectiontype: -1, readonly: false,
    begin() { D.back.push([cs.map((x) => [x, { ...x }]), [...fields], [...marks]]); },
    back: [],
    undo() { const b = D.back.pop(); if (!b) return false; cs = b[0].map(([x, o]) => Object.assign(x, o)); [fields, marks] = [b[1], b[2]]; return true; },
    bookmarks: { isHost: 'Bookmarks', showhidden: false, exists: (n) => marks.some((m) => m.name === n), add(n, r) { marks.push({ name: n, first: cs[r.start] }); } },
    vars: new Map(),
    variables: { isHost: 'Variables', get count() { return D.vars.size; }, add(n, v) { D.vars.set(n, v); D.saved = false; }, item(k) { const n = typeof k === 'number' ? [...D.vars.keys()][k - 1] : k; if (!D.vars.has(n)) { const e = new Error('нет переменной'); e.vba = 5825; throw e; } return { isHost: 'Variable', name: n, value: D.vars.get(n), delete() { D.vars.delete(n); } }; } },
    // Правка человека: убрать абзац, вставить абзац, обновить поля
    drop(i) { const L = []; let a = 0; cs.forEach((x, k) => { if (end(x)) { L.push([a, k + 1]); a = k + 1; } }); const [x, y] = L[i]; return cs.splice(x, y - x); },
    // old – прежний Word: вычеркнутое остаётся в тексте отдельным абзацем
    strike(i, old) { const x = D.drop(i); const mark = {}; x.forEach((c) => { c[old ? 'old' : 'del'] = mark; }); D.insert(i, x); },
    insert(i, t, list) { let a = 0; let n = 0; while (n < i) { if (end(cs[a])) n++; a++; } cs.splice(a, 0, ...(typeof t === 'string' ? [...[...t].map((c) => ({ c, f: 'body' })), { c: '\r', pa: { list, level: 0 } }] : t)); },
    refresh() { fields.forEach((f) => { if (cs.some((x) => x.fld === f)) fieldObj(f).update(); }); },
    fields: {
      isHost: 'Fields',
      add(r, kind, code) {
        const f = { code: ` ${code} `, mark: /REF (\S+)/.exec(code)[1] };
        const look = cs[r.start].f;
        cs.splice(r.start, r.end - r.start, ...[...`\u0013${f.code}\u0014`].map((c) => ({ c, hid: true, fld: f })), { c: '0', f: look, fld: f }, { c: '\u0015', hid: true, fld: f });
        fields.push(f);
        const o = fieldObj(f); o.update(); return o;
      },
    },
  });
  Object.defineProperties(D, {
    content: { get: () => range(0, cs.length) },
    revisions: { get: () => struck(0, cs.length) },
    paragraphs: { get: () => range(0, cs.length).paragraphs },
  });
  D.styles = () => range(0, cs.length).paragraphs.items().map((p) => p.style);
  D.lines = () => text(0, cs.length).split('\r').slice(0, -1);
  D.struck = () => cs.filter((x) => x.del).map((x) => x.c).join('');
  D.fonts = (k) => { const L = []; let a = 0; for (let i = 0; i < cs.length; i++) if (cs[i].c === '\r') { L.push(cs.slice(a, i).filter((x) => !x.hid).map((x) => x.f)); a = i + 1; } return L[k]; };
  D.fieldCodes = () => cs.filter((x) => x.c === '\u0013').map((x) => x.fld);
  D.sel = (at) => ({ isHost: 'Selection', storytype: 1, start: at, end: at, get range() { return range(at, at); }, get paragraphs() { return range(at, at).paragraphs; } });
  D.pos = (i, off) => { let n = 0; let a = 0; while (n < i) { if (cs[a].c === '\r') n++; a++; } while (off > 0 || cs[a].hid) { if (!cs[a].hid) off--; a++; } return a; };
  return D;
}
