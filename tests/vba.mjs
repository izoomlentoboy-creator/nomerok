// Маленький исполнитель VBA: гоняет модули из папки template без Word.
// Понимает ту часть языка, которой написан «Номерок»; And и Or считают обе стороны, как в VBA.
import fs from 'node:fs';
import path from 'node:path';

// Слова языка: такие имена Word не примет
const RESERVED = new Set('go goto gosub put get let set seek lock unlock open close print write input line name kill reset width stop end date time error beep load event enum implements lset rset static resume on option friend global call case declare each erase raiseevent return select type while wend with to is like next loop'.split(' '));
const KEYS = new Set('and or not mod is xor new true false nothing then to step'.split(' '));

// ---------- Разбор ----------

function lex(line, where) {
  const out = [];
  const re = /\s+|"((?:[^"]|"")*)"|&H([0-9A-Fa-f]+)&?|(\d+(?:\.\d+)?)[#&]?|([A-Za-z_]\w*)[$]?|(<>|<=|>=|:=|[-+*\/\\=<>&(),.:#])/y;
  let gap = false;
  while (re.lastIndex < line.length) {
    const at = re.lastIndex;
    const m = re.exec(line);
    if (!m) throw new Error(`${where}: непонятный знак «${line.slice(at, at + 10)}»`);
    if (/^\s/.test(m[0])) { gap = true; continue; }
    if (m[1] !== undefined) out.push({ t: 'str', v: m[1].replace(/""/g, '"'), gap });
    else if (m[2]) {
      let v = parseInt(m[2], 16);
      if (!/&$/.test(m[0]) && m[2].length <= 4 && v > 32767) v -= 65536; // &HFFFF без & – это -1
      out.push({ t: 'num', v, gap });
    } else if (m[3]) out.push({ t: 'num', v: Number(m[3]), gap });
    else if (m[4]) out.push({ t: 'id', v: m[4].toLowerCase(), raw: m[4], gap });
    else out.push({ t: 'op', v: m[5], gap });
    gap = false;
  }
  return out;
}

function clean(line) {
  let q = false;
  for (let i = 0; i < line.length; i++) {
    if (line[i] === '"') q = !q;
    else if (line[i] === "'" && !q) return line.slice(0, i);
  }
  return line;
}

class Parser {
  constructor(toks, where, scope) { this.k = toks; this.i = 0; this.w = where; this.s = scope; }
  peek(n = 0) { return this.k[this.i + n] || { t: 'end', v: '' }; }
  is(v) { const p = this.peek(); return p.t !== 'str' && p.v === v; }
  eat(v) { if (this.is(v)) { this.i++; return true; } return false; }
  need(v) { if (!this.eat(v)) this.fail(`ожидалось «${v}», а стоит «${this.peek().v}»`); }
  fail(m) { throw new Error(`${this.w}: ${m}`); }
  end() { return this.i >= this.k.length; }

  expr(level = 0) {
    const ops = [['or', 'xor'], ['and'], null, ['=', '<>', '<', '>', '<=', '>=', 'is'], ['&'], ['+', '-'], ['mod'], ['\\'], ['*', '/']];
    if (level === ops.length) return this.unary();
    if (level === 2) return this.eat('not') ? `R.not(${this.expr(2)})` : this.expr(3);
    let a = this.expr(level + 1);
    while (this.peek().t !== 'str' && ops[level].includes(this.peek().v)) {
      const op = this.k[this.i++].v;
      a = `R.op(${JSON.stringify(op)},${a},${this.expr(level + 1)})`;
    }
    return a;
  }
  unary() {
    if (this.eat('-')) return `(-${this.unary()})`;
    const p = this.peek();
    if (p.t === 'str' || p.t === 'num') { this.i++; return JSON.stringify(p.v); }
    if (this.eat('(')) { const e = this.expr(); this.need(')'); return `(${e})`; }
    if (this.eat('true')) return 'true';
    if (this.eat('false')) return 'false';
    if (this.eat('nothing')) return 'null';
    if (this.eat('new')) { const n = this.k[this.i++].v; return `R.make(${JSON.stringify(n)})`; }
    return `R.get(${this.ref()})`;
  }
  // Ссылка на место: переменная, элемент массива, поле записи, вызов
  ref(bare = false) {
    let r;
    if (this.is('.')) r = 'W()';
    else {
      const t = this.k[this.i++];
      if (!t || t.t !== 'id' || KEYS.has(t.v)) this.fail(`неожиданно «${t?.v}»`);
      r = this.s.look(t.v, this);
      if (r.call) {
        const args = this.is('(') && !(bare && this.peek().gap) ? this.args() : bare && !this.end() && !this.is(':') && !this.is('else') ? this.list() : [];
        r = `R.call(${r.call},[${args.join(',')}])`;
        if (bare && !this.is('.')) return r;
      } else r = r.at;
    }
    for (;;) {
      if (this.is('.') ) {
        this.i++;
        r = `R.dot(${r},${JSON.stringify(this.k[this.i++].v)})`;
        if (bare && !this.end() && !this.is('=') && !this.is('.') && !this.is('(') && !this.is(':') && !this.is('else')) return `R.at(${r},[${this.list().join(',')}])`;
      } else if (this.is('(')) {
        const a = this.args();
        r = `R.at(${r},[${a.join(',')}])`;
      } else break;
    }
    return r;
  }
  args() { this.need('('); const a = this.is(')') ? [] : this.list(); this.need(')'); return a; }
  list() {
    const a = [];
    do {
      if (this.peek().t === 'id' && this.peek(1).v === ':=') this.fail('именованные аргументы не поддержаны');
      a.push(this.arg());
    } while (this.eat(','));
    return a;
  }
  // Переменную передаём местом (ByRef), выражение – значением
  arg() {
    const at = this.i;
    const p = this.peek();
    if ((p.t === 'id' && !KEYS.has(p.v)) || p.v === '.') {
      const r = this.ref();
      if (this.end() || this.is(',') || this.is(')') || this.is(':') || this.is('else')) return r;
      this.i = at;
    }
    return `R.val(${this.expr()})`;
  }
}

const BUILTIN = {
  len: (s) => (Array.isArray(s) ? s.length : String(s ?? '').length),
  mid: (s, a, n) => { if (a < 1) throw err(5, 'Mid с началом ' + a); if (n < 0) throw err(5, 'Mid с длиной ' + n); return String(s).substr(a - 1, n === undefined ? undefined : n); },
  left: (s, n) => { if (n < 0) throw err(5, 'Left с длиной ' + n); return String(s).slice(0, n); },
  right: (s, n) => { if (n < 0) throw err(5, 'Right с длиной ' + n); return n ? String(s).slice(-n) : ''; },
  instr: (...a) => { let at = 1; if (a.length > 2) at = a.shift(); if (at < 1) throw err(5, 'InStr'); if (a[0] === '') return 0; if (at > a[0].length) return 0; return String(a[0]).indexOf(a[1], at - 1) + 1; },
  chrw: (n) => String.fromCharCode(n & 0xffff),
  ascw: (s) => { if (!s) throw err(5, 'AscW пустой строки'); const c = s.charCodeAt(0); return c > 32767 ? c - 65536 : c; },
  space: (n) => ' '.repeat(n),
  clng: (x) => { if (typeof x === 'string') { const m = /^\s*&H([0-9A-Fa-f]+)$/.exec(x); if (m) return parseInt(m[1], 16); if (!/^\s*-?\d+\s*$/.test(x)) throw err(13, 'CLng ' + x); } return Math.round(Number(x)); },
  cstr: (x) => R.str(x), cdbl: Number, abs: Math.abs,
  ltrim: (s) => s.replace(/^ +/, ''), rtrim: (s) => s.replace(/ +$/, ''), trim: (s) => s.replace(/^ +| +$/g, ''),
  ucase: (s) => s.toUpperCase(), lcase: (s) => s.toLowerCase(),
  split: (s, d) => arr(0, s === '' ? [] : s.split(d)),
  join: (a, d) => a.d.map((x) => x ?? '').join(d),
  replace: (s, a, b) => s.split(a).join(b),
  ubound: (a) => { if (!a.d) throw err(9, 'UBound'); return a.lo + a.d.length - 1; },
  now: () => R.host.clock?.() ?? Date.now() / 864e5,
  format: (x, f) => { const d = new Date(Math.round(x * 864e5)); const n = (v, l = 2) => String(v).padStart(l, '0'); return f.replace('dd', n(d.getUTCDate())).replace('mm', n(d.getUTCMonth() + 1)).replace('yyyy', d.getUTCFullYear()).replace('hh', n(d.getUTCHours())).replace('nn', n(d.getUTCMinutes())); }, timeserial: (h, m, s) => (h * 3600 + m * 60 + s) / 86400,
};

function err(n, m) { const e = new Error(m); e.vba = n; return e; }
const arr = (lo, d) => ({ isArr: true, lo, d });
const box = (v) => ({ v });

const R = {
  host: {},
  val: (x) => ({ v: x, tmp: true }),
  get(r) { let v = r.v; if (v && v.isFn) v = v.f(); return v && v.isHost && v.dflt ? v.dflt() : v; },
  str: (x) => (x === true ? 'True' : x === false ? 'False' : x === null || x === undefined ? '' : String(x)),
  not: (x) => (typeof x === 'boolean' ? !x : ~x),
  op(o, a, b) {
    switch (o) {
      case 'and': return typeof a === 'boolean' && typeof b === 'boolean' ? a && b : Number(a) & Number(b);
      case 'or': return typeof a === 'boolean' && typeof b === 'boolean' ? a || b : Number(a) | Number(b);
      case 'is': return a === b;
      case '&': return R.str(a) + R.str(b);
      case '+': return typeof a === 'string' && typeof b === 'string' ? a + b : R.num(a) + R.num(b);
      case '-': return R.num(a) - R.num(b);
      case '*': return R.num(a) * R.num(b);
      case '/': if (!b) throw err(11, 'деление на ноль'); return a / b;
      case '\\': if (!b) throw err(11, 'деление на ноль'); return Math.trunc(a / b);
      case 'mod': return a % b;
      default: {
        if (a === undefined || b === undefined) throw err(91, 'сравнение с пустотой');
        if ((typeof a === 'string') !== (typeof b === 'string')) throw err(13, `сравнение ${JSON.stringify(a)} ${o} ${JSON.stringify(b)}`);
        if (o === '=') return a === b;
        if (o === '<>') return a !== b;
        return o === '<' ? a < b : o === '>' ? a > b : o === '<=' ? a <= b : a >= b;
      }
    }
  },
  num(x) { if (typeof x === 'number') return x; if (typeof x === 'boolean') return x ? -1 : 0; if (typeof x === 'string' && x !== '' && !isNaN(x)) return Number(x); throw err(13, 'не число: ' + JSON.stringify(x)); },
  copy(v) {
    if (!v || typeof v !== 'object') return v;
    if (v.isArr) return arr(v.lo, v.d && v.d.map(R.copy));
    if (v.isRec) { const o = { isRec: v.isRec }; for (const k in v) if (k !== 'isRec') o[k] = R.copy(v[k]); return o; }
    return v;
  },
  let(r, x) {
    if (r.tmp) throw err(0, 'присвоение значению');
    const old = r.v;
    if (typeof old === 'number' && typeof x !== 'number') x = R.num(x);
    else if (typeof old === 'string' && typeof x !== 'string') x = R.str(x);
    else if (typeof old === 'boolean' && typeof x !== 'boolean') x = !!R.num(x);
    r.v = R.copy(x);
  },
  setMid(r, a, n, x) { const s = r.v; n = Math.min(n, x.length, s.length - a + 1); if (a < 1 || a > s.length) throw err(5, 'Mid ='); r.v = s.slice(0, a - 1) + x.slice(0, n) + s.slice(a - 1 + n); },
  dot(r, name) {
    let o = r.v;
    if (o && o.isFn) o = o.f();
    if (o === null || o === undefined) throw err(91, `нет объекта для .${name}`);
    if (o.isRec) { if (!(name in o)) throw err(438, `нет поля ${name} в ${o.isRec}`); return { get v() { return o[name]; }, set v(x) { o[name] = x; } }; }
    const real = o.names?.[name] ?? name;
    if (!(real in o)) throw err(438, `у ${o.isHost || 'объекта'} нет .${name}`);
    if (typeof o[real] === 'function') return { v: { isFn: true, f: (...a) => o[real](...a) } };
    return { get v() { return o[real]; }, set v(x) { o[real] = x; } };
  },
  at(r, args) {
    const o = r.v;
    if (o && o.isArr) {
      const i = R.num(args[0].v) - o.lo;
      if (args.length === 2) { const j = args[1].v; const row = o.d[i]; if (!row || j < 0 || j - o.lo2 >= row.length) throw err(9, 'вне массива'); return { get v() { return row[j - o.lo2]; }, set v(x) { row[j - o.lo2] = x; } }; }
      if (i < 0 || i >= o.d.length) throw err(9, `индекс ${args[0].v} вне массива ${o.lo}…${o.lo + o.d.length - 1}`);
      return { get v() { return o.d[i]; }, set v(x) { o.d[i] = x; } };
    }
    if (o && o.isFn) return { v: o.f(...args.map(R.get)) };
    if (o && typeof o.item === 'function') return { v: o.item(...args.map(R.get)) };
    throw err(13, 'не массив и не функция');
  },
  call(f, args) { const v = f.raw ? f.raw(...args.map(R.get)) : f(...args); return { v, tmp: true }; },
  make(name) { if (name === 'collection') return collection(); if (R.host[name]) return R.host[name](); return R.rec(name); },
  dim(def, lo, hi) { const n = hi - lo + 1; if (n < 0) throw err(9, 'ReDim'); return arr(lo, Array.from({ length: n }, def)); },
  redim(r, keep, def, dims) {
    if (dims.length === 2) { const [[a, b], [c, e]] = dims; const x = arr(a, Array.from({ length: b - a + 1 }, () => Array.from({ length: e - c + 1 }, def))); x.lo2 = c; r.v = x; return; }
    const [[lo, hi]] = dims;
    const x = R.dim(def, lo, hi);
    if (keep && r.v?.d) for (let i = 0; i < x.d.length && i < r.v.d.length; i++) x.d[i] = r.v.d[i];
    r.v = x;
  },
  each(o) { if (o.isArr) return o.d; return o.items ? o.items() : [...o]; },
};

function collection() {
  const m = new Map();
  return {
    isHost: 'Collection',
    add(v, k) { k = String(k).toLowerCase(); if (m.has(k)) throw err(457, 'ключ уже есть'); m.set(k, v); },
    item(k) { k = String(k).toLowerCase(); if (!m.has(k)) throw err(5, 'нет ключа'); return m.get(k); },
  };
}

// ---------- Перевод модулей ----------

export function load(dir, host = {}, skip = []) {
  const files = fs.readdirSync(dir).filter((f) => f.endsWith('.bas') && !skip.includes(f)).map((f) => ({ name: f, text: fs.readFileSync(path.join(dir, f), 'utf8') }));
  const G = {}; // общее: функции, переменные, константы
  const mods = {};
  const types = {};
  const procs = [];
  R.host = host;
  load.errors = [];
  host.err = { isHost: 'Err', number: 0, clear() { this.number = 0; } };
  for (const f of files) {
    const M = (mods[f.name.replace('.bas', '').toLowerCase()] = {});
    let proc = null;
    let type = null;
    let off = 0;
    f.text.split('\n').forEach((line, k) => {
      const where = `${f.name}:${k + 1}`;
      line = clean(line).trim();
      if (/^#(If|Else|End)/i.test(line)) { off = /^#If Mac Then/i.test(line) ? 1 : /^#Else/i.test(line) ? 3 - off : 0; return; }
      if (off === 2 || !line || /^Option /.test(line)) return;
      let m;
      if (type) {
        if (/^End Type/.test(line)) { type = null; return; }
        m = /^(\w+)(\(\))? As (\w+)$/.exec(line);
        type.push([m[1].toLowerCase(), m[3].toLowerCase(), !!m[2]]);
        return;
      }
      if ((m = /^(?:Public |Private )?Type (\w+)/.exec(line))) { type = types[m[1].toLowerCase()] = []; return; }
      if ((m = /^(Public |Private )?(Sub|Function) (\w+)\((.*)\)(?: As (\w+))?$/.exec(line))) {
        proc = { name: m[3].toLowerCase(), fn: m[2] === 'Function', ret: (m[5] || '').toLowerCase(), M, where, body: [], params: !m[4] ? [] : m[4].split(/,\s*/).map((p) => { const q = /^(ByVal |ByRef )?(\w+)(\(\))? As (\w+)$/.exec(p); if (!q) throw new Error(`${where}: параметр ${p}`); return { by: q[1] === 'ByVal ' ? 'val' : 'ref', name: q[2].toLowerCase(), arr: !!q[3], type: q[4].toLowerCase() }; }) };
        for (const n of [proc.name, ...proc.params.map((x) => x.name)]) if (RESERVED.has(n)) throw new Error(`${where}: имя ${n} занято языком`);
        const target = m[1] === 'Private ' ? M : G;
        target[proc.name] = proc;
        M[proc.name] = proc;
        procs.push(proc);
        return;
      }
      if (/^End (Sub|Function)/.test(line)) { proc = null; return; }
      if (proc) { proc.body.push([line, where]); return; }
      if ((m = /^(Public |Private )?Const (\w+)(?: As \w+)? = (.*)$/.exec(line))) {
        const b = box(new Function('R', 'return ' + new Parser(lex(m[3], where), where, { look() {} }).expr())(R));
        M[m[2].toLowerCase()] = b; if (m[1] === 'Public ') G[m[2].toLowerCase()] = b;
        return;
      }
      if ((m = /^(Public|Private|Dim) (.*)$/.exec(line))) {
        for (const d of m[2].split(/,\s*(?![^(]*\))/)) {
          const q = /^(\w+)(\((?:(\d+) To (\d+))?\))? As (\w+)$/.exec(d);
          if (!q) throw new Error(`${where}: ${d}`);
          const b = box(undefined);
          b.init = () => { b.v = q[2] ? (q[4] ? R.dim(() => zero(q[5].toLowerCase()), +q[3], +q[4]) : arr(0, null)) : zero(q[5].toLowerCase()); };
          M[q[1].toLowerCase()] = b; if (m[1] === 'Public') G[q[1].toLowerCase()] = b;
        }
        return;
      }
      throw new Error(`${where}: ${line}`);
    });
  }
  function zero(t) {
    if (['long', 'integer', 'double', 'single', 'date', 'longptr'].includes(t)) return 0;
    if (t === 'string') return '';
    if (t === 'boolean') return false;
    if (types[t]) return R.rec(t);
    return null;
  }
  R.rec = (t) => { if (!types[t]) throw new Error('нет типа ' + t); const o = { isRec: t }; for (const [n, ty, a] of types[t]) o[n] = a ? arr(0, null) : zero(ty); return o; };
  for (const p of procs) compile(p);
  for (const b of new Set([...Object.values(G), ...Object.values(mods).flatMap(Object.values)])) b.init?.();

  function compile(p) {
    const vars = new Map([[p.name, 'v']]);
    if (!p.fn) vars.clear();
    for (const a of p.params) vars.set(a.name, 'v');
    const scope = {
      look(n, ps) {
        if (vars.has(n) && !(n === p.name && p.fn && ps.is('(') )) return { at: `V.${n}$` };
        const g = p.M[n] || G[n];
        if (g) return g.params ? { call: `X[${ext(g)}].js` } : { at: `X[${ext(g)}]` };
        if (mods[n]) { ps.need('.'); return scope.look(ps.k[ps.i++].v, ps); }
        if (n in BUILTIN) return { call: `B.${n}` };
        if (n in host) return { at: `R.val(H.${n})` };
        ps.fail(`нет имени ${n}`);
      },
    };
    const X = [];
    const ext = (g) => { let i = X.indexOf(g); if (i < 0) i = X.push(g) - 1; return i; };
    const code = [];
    const init = [];
    let loops = 0;
    const stack = [];
    let resume = false;
    const put = (js, where) => code.push(resume ? `try{${js}}catch(e){E(e,${JSON.stringify(where)})}` : `L=${JSON.stringify(where)};${js}`);

    // Одна команда (без блоков)
    function simple(ps) {
      const w = ps.w;
      if (ps.eat('exit')) {
        const k = ps.k[ps.i++].v;
        return k === 'sub' || k === 'function' ? 'return ret();' : `break ${[...stack].reverse().find((s) => s.kind === k).label};`;
      }
      if (ps.eat('set')) { const r = ps.ref(); ps.need('='); return `(${r}).v=${ps.expr()};`; }
      if (ps.eat('redim')) {
        const keep = ps.eat('preserve');
        let js = '';
        do {
          // разбираем «место(от To до)»: последняя пара скобок – размеры
          const from = ps.i;
          let depth = 0;
          let open = -1;
          let j = ps.i;
          for (; j < ps.k.length; j++) {
            const v = ps.k[j].t === 'str' ? '' : ps.k[j].v;
            if (v === '(') { if (!depth) open = j; depth++; } else if (v === ')') depth--;
            else if (!depth && (v === ',' || v === ':' || v === 'else')) break;
          }
          const head = new Parser(ps.k.slice(from, open), w, scope).ref();
          const inner = new Parser(ps.k.slice(open + 1, j - 1), w, scope);
          const dims = [];
          do { let a = inner.expr(); let b = a; if (inner.eat('to')) b = inner.expr(); else a = '0'; dims.push(`[${a},${b}]`); } while (inner.eat(','));
          ps.i = j;
          const name = ps.k[open - 1].v;
          const ty = types_of(name, p);
          js += `R.redim(${head},${keep},()=>Z(${JSON.stringify(ty)}),[${dims.join(',')}]);`;
        } while (ps.eat(','));
        return js;
      }
      if (ps.is('mid') && ps.peek(1).v === '(') {
        ps.i++;
        ps.need('('); const r = ps.ref(); ps.need(','); const a = ps.expr(); ps.need(','); const n = ps.expr(); ps.need(')'); ps.need('=');
        return `R.setMid(${r},${a},${n},${ps.expr()});`;
      }
      if (ps.is('dim') || ps.is('goto')) ps.fail('не поддержано здесь');
      const at = ps.i;
      const r = ps.ref();
      if (ps.eat('=')) return `R.let(${r},${ps.expr()});`;
      ps.i = at;
      return `R.get(${ps.ref(true)});`;
    }
    // Цепочка через двоеточие; в однострочном If – до Else
    function chain(ps, inIf) {
      let js = '';
      while (!ps.end()) {
        if (ps.is('if')) { js += oneIf(ps); break; }
        js += simple(ps);
        if (inIf && ps.is('else')) break;
        if (ps.end()) break;
        ps.need(':');
      }
      return js;
    }
    function oneIf(ps) {
      ps.need('if');
      const c = ps.expr();
      ps.need('then');
      const a = chain(ps, true);
      let b = '';
      if (ps.eat('else')) b = chain(ps, true);
      return `if(R.num(${c})){${a}}else{${b}}`;
    }
    const types_of = (n, pr) => {
      if (local[n]) return local[n];
      const q = pr.params.find((x) => x.name === n);
      if (q) return q.type;
      for (const f of files) { const m = new RegExp(`\\b${n}\\([^)]*\\) As (\\w+)`, 'i').exec(f.text); if (m) return m[1].toLowerCase(); }
      throw new Error(`${pr.where}: тип ${n}`);
    };
    const local = {};
    for (const [line, where] of p.body) {
      const m = /^Dim (.*)$/.exec(line);
      if (!m) continue;
      for (const d of m[1].split(/,\s*(?![^(]*\))/)) {
        const q = /^(\w+)(\((?:(\d+) To (\d+))?\))? As (New )?(\w+)$/.exec(d);
        if (!q) throw new Error(`${where}: ${d}`);
        const n = q[1].toLowerCase();
        if (RESERVED.has(n)) throw new Error(`${where}: имя ${n} занято языком`);
        if (vars.has(n)) throw new Error(`${where}: ${n} объявлено дважды`);
        vars.set(n, 'v'); local[n] = q[6].toLowerCase();
        init.push(`V.${n}$={v:${q[2] ? 'A0()' : q[5] ? `R.make(${JSON.stringify(q[6].toLowerCase())})` : `Z(${JSON.stringify(q[6].toLowerCase())})`}};`);
      }
    }
    let handler = null;
    for (const [line, where] of p.body) {
      if (/^Dim /.test(line)) continue;
      const ps = new Parser(lex(line, where), where, scope);
      let m;
      if (/^On Error Resume Next$/i.test(line)) { resume = true; code.push('H.err.number=0;'); continue; }
      if (/^On Error GoTo 0$/i.test(line)) { resume = false; code.push('H.err.number=0;'); continue; }
      if ((m = /^On Error GoTo (\w+)$/i.exec(line))) { handler = m[1].toLowerCase(); code.push('try{'); continue; }
      if ((m = /^(\w+):$/.exec(line))) { if (m[1].toLowerCase() !== handler) throw new Error(`${where}: метка`); code.push('return ret();}catch(e){if(!e.vba)throw e;'); handler = 'done'; continue; }
      if (/^If .* Then$/.test(line)) { ps.need('if'); const c = ps.expr(); code.push(resume ? `if(S(()=>R.num(${c}),${JSON.stringify(where)})){` : `L=${JSON.stringify(where)};if(R.num(${c})){`); stack.push({ kind: 'if' }); continue; }
      if (/^ElseIf .* Then$/.test(line)) { ps.need('elseif'); code.push(`}else if(R.num(${ps.expr()})){`); continue; }
      if (/^Else$/.test(line)) { code.push('}else{'); continue; }
      if (/^End If$/.test(line)) { code.push('}'); if (stack.pop()?.kind !== 'if') throw new Error(where); continue; }
      if (ps.is('for')) {
        ps.i++;
        const label = `l${loops++}`;
        stack.push({ kind: 'for', label });
        if (ps.eat('each')) {
          const v = ps.ref(); ps.need('in');
          code.push(`L=${JSON.stringify(where)};${label}e=R.each(${ps.expr()});${label}:for(const x of ${label}e){(${v}).v=x;`);
          init.push(`let ${label}e;`);
          stack[stack.length - 1].after = `(${v}).v=null;`;
        } else {
          const v = ps.ref(); ps.need('='); const a = ps.expr(); ps.need('to'); const b = ps.expr(); const st = ps.eat('step') ? ps.expr() : '1';
          code.push(`L=${JSON.stringify(where)};R.let(${v},${a});const ${label}b=${b},${label}s=${st};${label}:for(;${label}s>0?(${v}).v<=${label}b:(${v}).v>=${label}b;(${v}).v+=${label}s){`);
        }
        if (!ps.end()) ps.fail('лишнее');
        continue;
      }
      if (/^Next/.test(line)) { const s = stack.pop(); if (s?.kind !== 'for') throw new Error(where); code.push('}'); continue; }
      if (ps.is('do')) {
        ps.i++;
        const label = `l${loops++}`;
        stack.push({ kind: 'do', label });
        code.push(`${label}:do{` + (ps.eat('while') ? `L=${JSON.stringify(where)};if(!R.num(${ps.expr()}))break;` : ''));
        continue;
      }
      if (ps.is('loop')) { ps.i++; if (stack.pop()?.kind !== 'do') throw new Error(where); code.push(ps.eat('while') ? `}while(R.num(${ps.expr()}));` : '}while(true);'); continue; }
      if (ps.is('with')) { ps.i++; code.push(`{const w0=${ps.ref()}.v;const W=()=>({v:w0});`); stack.push({ kind: 'with' }); continue; }
      if (/^End With$/.test(line)) { if (stack.pop()?.kind !== 'with') throw new Error(where); code.push('}'); continue; }
      put(chain(ps, false), where);
      if (!ps.end()) ps.fail(`лишнее «${ps.peek().v}»`);
    }
    if (handler && handler !== 'done') throw new Error(`${p.where}: нет метки ${handler}`);
    if (handler) code.push('}');
    if (stack.length) throw new Error(`${p.where}: не закрыт ${stack.map((s) => s.kind)}`);
    const head = p.params.map((a, i) => `V.${a.name}$=${a.by === 'val' ? `{v:R.copy(R.get(a[${i}]))}` : `P(a[${i}],${JSON.stringify(a.type)})`};`).join('');
    const src = `return function(...a){const V={};let L=${JSON.stringify(p.where)};if(a.length!==${p.params.length})throw new Error(L+': аргументов '+a.length);`
      + (p.fn ? `V.${p.name}$={v:Z(${JSON.stringify(p.ret)})};` : '') + `const ret=()=>${p.fn ? `V.${p.name}$.v` : 'undefined'};`
      + `try{${head}${init.join('')}${code.join('\n')}}catch(e){if(!e.at){e.at=L;e.message=L+': '+e.message;}throw e;}return ret();}`;
    const E = (e, where) => { if (!e.vba) { e.message = `${where}: ${e.message}`; throw e; } load.last = `${where}: ${e.message}`; load.errors.push(load.last); host.err.number = e.vba; };
    const S = (f, w) => { try { return f(); } catch (e) { E(e, w); return 1; } };
    const P = (r, t) => { let v = r.v; if (v && v.isFn) return { v: v.f() }; if (['long', 'string', 'boolean'].includes(t) && v !== undefined && !v?.isArr && typeof v !== { long: 'number', string: 'string', boolean: 'boolean' }[t]) throw new Error(`ByRef: ждали ${t}, пришло ${typeof v}`); return r; };
    try { p.js = new Function('R', 'X', 'B', 'H', 'Z', 'A0', 'E', 'S', 'P', src)(R, X, BR, host, zero, () => arr(0, null), E, S, P); } catch (e) { throw new Error(`${p.where}: ${e.message}\n${src.slice(0, 3000)}`); }
  }
  const api = {};
  for (const [n, g] of [...Object.values(mods).flatMap(Object.entries), ...Object.entries(G)]) {
    if (g.params) api[n] = (...a) => g.js(...a.map((x) => (x && x.isBox ? x : { v: x, tmp: false })));
    else Object.defineProperty(api, n, { get: () => g.v, set: (x) => { g.v = x; }, configurable: true });
  }
  return api;
}
const BR = Object.fromEntries(Object.entries(BUILTIN).map(([k, f]) => [k, { raw: f }]));
export { err };
