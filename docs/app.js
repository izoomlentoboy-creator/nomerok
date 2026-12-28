import {
  analyse, buildPlan, makeBaseline, baselineBeforeRemoval, invertEdits, checkDocument, norm, usualSeparator,
} from './engine.js?v=3fbdd9d6';
import { readDocument, applyJobs, undoLast, canUndo, jump, insertCitation, loadMemory, saveMemory, findManager, watch } from './word.js?v=3fbdd9d6';

// ---------- Мелочи ----------

const $ = (id) => document.getElementById(id);

function h(tag, props = {}, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k === 'class') el.className = v;
    else if (v !== false && v != null) el.setAttribute(k, v === true ? '' : v);
  }
  el.append(...kids.flat().filter((x) => x != null && x !== false));
  return el;
}

const plural = (n, one, few, many) => {
  const a = n % 100;
  const b = n % 10;
  return `${n} ${a > 10 && a < 15 ? many : b === 1 ? one : b > 1 && b < 5 ? few : many}`;
};
const links = (n) => plural(n, 'ссылка', 'ссылки', 'ссылок');
const linksAcc = (n) => plural(n, 'ссылку', 'ссылки', 'ссылок');
const sources = (n) => plural(n, 'источник', 'источника', 'источников');
const places = (n) => plural(n, 'место', 'места', 'мест');
const tag = (n, cls = '') => h('span', { class: `tag ${cls}` }, String(n));

// 5, 6, 7, 12 → «5–7, 12»
function spans(nums) {
  const runs = [];
  for (const n of nums) {
    const c = runs[runs.length - 1];
    if (c && n === c[1] + 1) c[1] = n; else runs.push([n, n]);
  }
  return runs.map(([a, b]) => (a === b ? a : b === a + 1 ? `${a}, ${b}` : `${a}–${b}`)).join(', ');
}

let toastTimer;
function toast(text) {
  $('toast').textContent = text;
  $('toast').hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { $('toast').hidden = true; }, 5000);
}

// ---------- Состояние ----------

let doc = null; // { paras, region, bib, cites }
let base = null; // что запомнили о списке
let plan = null;
let include = new Set(); // сомнительные места, которые человек признал ссылками
let journal = null; // для «Вернуть»
let done = null; // итог последнего исправления
let manager; // undefined – ещё не смотрели
let busy = false;
let again = false;
let working = false; // идёт исправление или возврат: второе нажатие не должно запустить их ещё раз
let shown = '';

const seq = (cites) => cites.map((c) => c.raw).join('');

async function scan() {
  if (busy) { again = true; return; }
  busy = true;
  const began = Date.now();
  try {
    const { paras, region } = await readDocument();
    const res = region ? analyse(paras, region) : { bib: null, cites: [] };
    doc = { paras, region, ...res };
    if (manager === undefined) manager = await findManager();
    decide();
  } catch (e) {
    if (!doc) showError(e);
    else console.warn(e);
  } finally {
    took = Date.now() - began;
    busy = false;
    if (again) { again = false; schedule(); }
  }
}

// Удалён или добавлен абзац – смотрим сразу. Человек просто печатает – ждём паузы
// тем дольше, чем больше документ, чтобы не мешать набору.
let timer;
let took = 0;
let urgent = false;
function schedule(fast = true) {
  urgent ||= fast;
  clearTimeout(timer);
  timer = setTimeout(() => { urgent = false; scan(); }, urgent ? 300 : Math.max(1500, took * 3));
}

// Дожидаемся конца чтения документа и занимаем Word под исправление
async function begin(title) {
  working = true;
  const bar = h('i');
  show('work', h('h1', {}, title), h('div', { class: 'bar' }, bar));
  while (busy) await new Promise((r) => { setTimeout(r, 40); });
  busy = true;
  return (x) => { bar.style.width = `${Math.round(x * 100)}%`; };
}
function finish() {
  working = false;
  busy = false;
  render();
  if (again) { again = false; schedule(); }
}

function decide() {
  const { bib, cites, paras } = doc;
  if (!bib || manager) { plan = null; render(); return; }
  if (!base) base = loadMemory();
  if (!base) {
    base = makeBaseline(bib, cites, { printed: true });
    saveMemory(base);
  }
  // Исправление отменили через Ctrl+Z: ждём прежний список
  if (journal && seq(cites) === journal.before && journal.before !== journal.after) {
    base = journal.base;
    journal = null;
    done = null;
  }
  plan = buildPlan(base, bib, cites, paras, { include });
  if (plan.quiet) {
    const next = makeBaseline(bib, cites);
    if (JSON.stringify(next) !== JSON.stringify(base)) {
      if (plan.added.length && !done) toast(`Запомнил новый источник: ${spans(plan.added.map((a) => a.n))}`);
      base = next;
      saveMemory(base);
    }
    plan = null;
  } else {
    done = null;
  }
  render();
}

const recognised = () => {
  const lost = plan.removed.length;
  return base.entries.length < 6 || lost <= base.entries.length / 2;
};

// ---------- Действия ----------

const read = async () => {
  const now = await readDocument(true);
  return { ...now, ...(now.region ? analyse(now.paras, now.region) : { bib: null, cites: [] }) };
};
const textOf = (d) => d.paras.map((p) => p.text).join('\n');

async function fix() {
  if (working) return;
  const seen = JSON.stringify(plan.edits);
  const progress = await begin('Исправляю номера');
  try {
    // Перечитываем документ начисто: правим только то, что человек видел в панели
    progress(0.05);
    doc = await read();
    decide();
    if (!plan || JSON.stringify(plan.edits) !== seen) {
      toast('Документ успел измениться. Посмотрите обновлённые правки.');
      return;
    }
    const { paras, cites } = doc;
    const hasLive = plan.edits.some((e) => e.live);
    const byPara = new Map();
    for (const e of plan.edits) byPara.set(e.p, [...(byPara.get(e.p) || []), e]);
    const jobs = [...byPara].map(([p, edits]) => ({ p, text: paras[p].text, edits }));
    const orphans = plan.refs.filter((r) => r.status === 'remove');

    const res = await applyJobs(jobs, plan.empties, (x) => progress(0.2 + x * 0.6));
    const failed = new Set(res.failed.map((e) => `${e.p}:${e.start}`));
    const ok = plan.edits.filter((e) => !failed.has(`${e.p}:${e.start}`));
    const back = invertEdits(paras, ok, plan.empties);

    const old = base;
    doc = await read();
    if (!res.failed.length) base = makeBaseline(doc.bib, doc.cites);
    await saveMemory(base);
    journal = { base: old, before: seq(cites), after: seq(doc.cites), back: hasLive ? null : back, text: hasLive ? textOf(doc) : '' };
    done = {
      cites: ok.filter((e) => e.kind === 'cite').length,
      list: ok.filter((e) => e.kind === 'list').length,
      failed: res.failed,
      tracking: res.tracking,
      orphans: orphans.map((r) => {
        const b = back.find((x) => x.edits.some((e) => e.kind === 'cite') && x.p === r.p - plan.empties.filter((d) => d < r.p).length);
        return { p: b ? b.p : r.p, text: b ? b.text : paras[r.p].text, ctx: around(paras[r.p].text, r.start, r.raw), n: r.lost };
      }),
    };
    include = new Set();
    plan = null;
    if (res.failed.length) {
      const n = res.failed.length;
      journal = null;
      decide();
      toast(`Не удалось исправить ${places(n)}: абзац изменился во время работы. Проверьте предложенные правки.`);
    }
  } catch (e) {
    failedAt = e;
  } finally {
    finish();
  }
}

async function undo() {
  if (working) return;
  const j = journal;
  await begin('Возвращаю прежние номера');
  try {
    if (j.back) {
      const res = await applyJobs(j.back.map((b) => ({ p: b.p, text: b.text, edits: b.edits })));
      if (res.failed.length) toast(`${places(res.failed.length)} вернуть не удалось: эти абзацы уже изменены.`);
    } else {
      // Живые ссылки возвращает сам Word, если после исправления в тексте ничего не меняли
      const same = textOf(await read()) === j.text;
      if (same) await undoLast();
      const now = same && await read();
      if (!same || seq(now.cites) !== j.before) {
        if (same && textOf(now) !== j.text) await undoLast(); // отменилось что-то другое: возвращаем
        toast(`После исправления документ менялся. Нажимайте ${undoKey()}, пока номера не вернутся.`);
        return;
      }
    }
    base = j.base;
    await saveMemory(base);
    journal = null;
    done = null;
    doc = await read();
    decide();
  } catch (e) {
    failedAt = e;
  } finally {
    finish();
  }
}

const undoKey = () => (Office.context.platform === 'Mac' ? '⌘Z' : 'Ctrl+Z');

function keep() {
  base = makeBaseline(doc.bib, doc.cites);
  saveMemory(base);
  include = new Set();
  plan = null;
  render();
  toast('Запомнил список в нынешнем виде. Ссылки не изменены.');
}

async function go(p, start, raw) {
  const ok = await jump(p, doc.paras[p].text, start, raw).catch(() => false);
  if (!ok) toast('Это место уже изменилось.');
}

// ---------- Вид ----------

function show(key, ...kids) {
  if (key === shown) return;
  shown = key;
  $('state').replaceChildren(...kids.flat().filter(Boolean));
}

function showError(e) {
  console.error(e);
  show('error', h('h1', {}, 'Word не ответил'),
    h('p', { class: 'soft' }, 'Документ может быть открыт только для чтения или занят другой операцией.'),
    h('button', { class: 'main', onclick: scan }, 'Повторить'));
}

function around(text, start, raw, len = 46) {
  const a = Math.max(0, start - len);
  return {
    left: (a ? '…' : '') + text.slice(a, start).replace(/^\S*\s/, (m) => (a ? '' : m)),
    raw,
    right: text.slice(start + raw.length, start + raw.length + 24) + (text.length > start + raw.length + 24 ? '…' : ''),
  };
}

function placeButton(c, inner) {
  const x = around(doc.paras[c.p].text, c.start, c.raw);
  return h('button', { type: 'button', onclick: () => go(c.p, c.start, c.raw) },
    h('span', {}, x.left, ...(inner || [h('mark', {}, x.raw)]), x.right));
}

const list = (items) => h('ul', { class: 'places' }, items.map((x) => h('li', {}, x)));

const fold = (count, title, items, open = false) =>
  items.length ? h('details', { open }, h('summary', {}, title, ' ', h('b', {}, String(count))), list(items)) : null;

const sourceLine = (n, text, cls) => h('div', { class: 'source' }, tag(n, cls), h('span', {}, text));

let failedAt = null;
function render() {
  if (working) return;
  if (failedAt) { const e = failedAt; failedAt = null; showError(e); return; }
  const has = !!doc?.bib;
  $('insert').hidden = !has || !!manager;
  $('check').hidden = !has || !!plan;
  $('prior').hidden = !has || !!manager || !!plan || !!done || doc.bib.mode === 'manual';
  if (!has) return showNoList();
  if (plan) showPlan();
  else if (done) showDone();
  else showCalm();
  if (!plan) { showCheck(); showPrior(); }
  showFound();
}

function showNoList() {
  show(`none ${!!base}`, h('h1', {}, 'Не вижу списка литературы'),
    h('p', {}, 'Назовите раздел «Список литературы» или «Библиография» и пронумеруйте источники. Как только он появится, начну следить за номерами.'),
    base && h('p', { class: 'soft' }, 'Прежний список помню: если вы переносите его на другое место, просто вставьте.'));
}

function showCalm() {
  const { bib, cites } = doc;
  const real = cites.filter((c) => !c.doubtful).length;
  show(`calm ${bib.entries.length} ${real} ${bib.struck} ${manager}`, h('h1', {}, `${sources(bib.entries.length)}, ${links(real)}`),
    manager === 'Word'
      ? h('p', {}, 'Ссылки здесь вставлены через «Ссылки – Вставить ссылку» и список ведёт сам Word, поэтому я ничего не меняю.')
      : manager
      ? h('p', {}, `Ссылки в этом документе ведёт ${manager}. Он перенумеровывает их сам, поэтому я ничего не меняю.`)
      : h('p', { class: 'soft' }, 'Слежу за списком. Удаляйте, добавляйте и переставляйте источники прямо в Word.'),
    bib.struck ? h('p', { class: 'soft' }, `Вычеркнуты в режиме исправлений: ${sources(bib.struck)}. Считаю их удалёнными.`) : null);
}

function headline() {
  const { removed, added, merged, replaced } = plan;
  const gone = [...removed, ...merged].map((r) => r.n).sort((a, b) => a - b);
  const parts = [];
  if (gone.length) parts.push(`${gone.length > 1 ? 'Удалены источники' : 'Удалён источник'} ${spans(gone)}`);
  if (added.length) parts.push(`${added.length > 1 ? 'Добавлены источники' : 'Добавлен источник'} ${spans(added.map((a) => a.n))}`);
  if (!parts.length && replaced.length) parts.push(`${replaced.length > 1 ? 'Заменены источники' : 'Заменён источник'} ${spans(replaced.map((r) => r.n))}`);
  if (!parts.length && plan.shifted) parts.push('Изменился порядок источников');
  if (!parts.length && plan.refs.some((r) => r.lost.length)) parts.push('Есть ссылки на удалённый источник');
  if (!parts.length && plan.empties.length) parts.push('Пустая строка в списке');
  if (!parts.length && plan.edits.some((e) => e.live)) parts.push('Номера ссылок устарели');
  if (!parts.length) parts.push('Номера в списке нужно поправить');
  return parts;
}

function shiftStrip() {
  const moves = [...plan.map].filter(([a, b]) => b !== null && a !== b).sort((x, y) => x[0] - y[0]);
  if (!moves.length) return null;
  const pick = moves.length > 4 ? [...moves.slice(0, 2), null, moves[moves.length - 1]] : moves;
  return h('ul', { class: 'shifts', 'aria-label': 'Как сдвинутся номера' }, pick.map((m) => (m
    ? h('li', {}, tag(m[0], 'old'), h('i', {}, '→'), tag(m[1]))
    : h('li', {}, h('i', {}, '…')))));
}

function showPlan() {
  const key = JSON.stringify(['plan', plan.edits, plan.removed, plan.added, [...include]]);
  const { bib } = doc;
  if (!recognised()) {
    show(key, h('h1', {}, 'Список сильно изменился'),
      h('p', {}, `Из ${plural(base.entries.length, 'прежнего источника', 'прежних источников', 'прежних источников')} не нашёл ${plan.removed.length}. Если вы ещё переносите список, просто продолжайте.`),
      h('p', { class: 'soft' }, 'Если это новый список, запомню его и начну счёт заново. Ссылки в тексте останутся как есть.'),
      h('button', { class: 'main', onclick: keep }, 'Запомнить новый список'));
    return;
  }
  const cites = plan.edits.filter((e) => e.kind === 'cite');
  const inList = plan.edits.filter((e) => e.kind === 'list');
  const orphans = plan.refs.filter((r) => r.status === 'remove');
  const doubtful = plan.refs.filter((r) => r.doubtful && (r.status === 'doubtful' || include.has(r.k)));
  const fresh = plan.refs.filter((r) => r.fresh && r.nums.some((n) => plan.map.get(n) !== n && plan.map.has(n)));
  const unclear = plan.refs.filter((r) => r.status === 'ambiguous');
  const kept = plan.refs.filter((r) => r.nums.some((n) => plan.replaced.some((x) => x.n === n)));

  const work = [];
  if (cites.length) work.push(`${linksAcc(cites.length)} в тексте`);
  if (inList.length) work.push(`${plural(inList.length, 'номер', 'номера', 'номеров')} в списке`);
  if (plan.empties.length) work.push(`уберу ${plural(plan.empties.length, 'пустую строку', 'пустые строки', 'пустых строк')}`);

  const parts = headline();
  show(key,
    h('h1', {}, parts[0]),
    parts.slice(1).map((t) => h('p', {}, t)),
    [...plan.removed, ...plan.merged].filter((r) => r.text).slice(0, 3).map((r) => sourceLine(r.n, r.text, 'gone')),
    plan.added.slice(0, 3).map((r) => sourceLine(r.n, r.text)),
    plan.replaced.slice(0, 3).map((r) => h('div', {}, sourceLine(r.n, r.was, 'gone'), sourceLine(r.to, r.now))),
    shiftStrip(),
    plan.merged.map((r) => h('p', {}, `Источник ${r.n} повторял другой, ссылки на него перейдут на номер ${r.to}.`)),
    work.length ? h('p', {}, `${cites.length || inList.length ? 'Исправлю ' : ''}${work.join(', ')}.`) : null,

    plan.edits.length || plan.empties.length
      ? h('button', { class: 'main', onclick: fix }, 'Исправить')
      : h('button', { class: 'main', onclick: keep }, 'Понятно'),
    plan.edits.length ? h('div', { class: 'row' },
      h('button', { class: 'link', title: 'Запомнить нынешний список и ничего не менять в тексте', onclick: keep }, 'Оставить ссылки как есть')) : null,

    orphans.length ? h('div', { class: 'note' },
      h('p', {}, orphans.length === 1
        ? 'В одном месте этот источник был единственным. Ссылка исчезнет, проверьте фразу:'
        : `В тексте ${places(orphans.length)}, где других источников не было. Ссылки исчезнут, проверьте фразы:`),
      list(orphans.map((r) => placeButton(r, [h('del', {}, r.raw)])))) : null,
    kept.length ? h('div', { class: 'note' },
      h('p', {}, `На заменённый источник ведёт ${links(kept.length)}. Проверьте, подходит ли новый:`),
      list(kept.map((r) => placeButton(r)))) : null,
    doubtful.length ? h('div', { class: 'note' },
      h('p', {}, 'Похоже на интервал значений, поэтому не трогаю. Если это ссылка, отметьте:'),
      h('ul', { class: 'places' }, doubtful.map((r) => h('li', {}, placeButton(r), h('label', {},
        h('input', {
          type: 'checkbox', checked: include.has(r.k),
          onchange: (e) => { if (e.target.checked) include.add(r.k); else include.delete(r.k); decide(); },
        }), 'это ссылка'))))) : null,
    unclear.length ? h('div', { class: 'note' },
      h('p', {}, `Номер ${spans(plan.ambiguous)} в списке стоял у двух источников. Эти ссылки проверьте сами:`),
      list(unclear.map((r) => placeButton(r)))) : null,
    fresh.length ? h('div', { class: 'note' },
      h('p', {}, 'Эти ссылки набраны уже после изменения списка, понимаю их по новым номерам:'),
      list(fresh.map((r) => placeButton(r)))) : null,

    h('div', { style: 'margin-top:12px' },
      fold(cites.length, 'Все правки в тексте', plan.refs.filter((r) => r.status === 'change' || r.status === 'remove')
        .map((r) => placeButton(r, [h('del', {}, r.raw), ' ', r.after ? h('mark', {}, r.after) : ''])))),
    bib.restarts ? h('p', { class: 'soft' }, 'Нумерация в списке начинается заново. Считаю источники подряд.') : null);
}

function showDone() {
  const text = [done.cites && `${linksAcc(done.cites)} в тексте`, done.list && `${plural(done.list, 'номер', 'номера', 'номеров')} в списке`].filter(Boolean);
  show('done', h('h1', {}, 'Готово'),
    h('p', {}, text.length ? `Исправлено: ${text.join(' и ')}.` : 'Лишняя строка убрана.'),
    journal && !journal.back && !canUndo() ? h('p', { class: 'soft' }, `Отменить исправление можно в самом Word: ${undoKey()}.`) : null,
    done.tracking ? h('p', { class: 'soft' }, 'Запись исправлений на это время отключалась и снова включена.') : null,
    done.orphans.length ? h('div', { class: 'note' },
      h('p', {}, 'Остались без ссылки, просмотрите:'),
      list(done.orphans.map((o) => h('button', {
        type: 'button',
        onclick: async () => { if (!await jump(o.p, o.text, 0, null).catch(() => false)) toast('Это место уже изменилось.'); },
      }, h('span', {}, o.ctx.left, h('del', {}, o.ctx.raw), o.ctx.right))))) : null,
    h('div', { class: 'row' },
      journal && (journal.back || canUndo()) && h('button', { class: 'link', onclick: undo }, 'Вернуть как было'),
      h('button', { class: 'link', onclick: () => { done = null; render(); } }, 'Скрыть')));
}

const open = new Set();
let checked = '';
function showCheck() {
  const { bib, cites } = doc;
  const c = checkDocument(bib, cites);
  const max = bib.entries.length;
  const toEntry = (e) => h('button', { type: 'button', onclick: () => go(e.p, 0, null) }, tag(e.target), h('span', { class: 'clamp' }, e.text));
  const rows = [
    ['missing', c.missing.length, 'Ссылки на номера, которых нет', c.missing.map((x) => placeButton(x))],
    ['uncited', c.uncited.length, 'Источники без ссылок', c.uncited.map(toEntry)],
    ['twins', c.twins.length, 'Повторы в списке', c.twins.flat().map(toEntry)],
    ['doubt', c.doubtful.length, 'Похоже на интервалы, не считаю ссылками', c.doubtful.map((x) => placeButton(x))],
  ].filter((r) => r[1]);
  const key = JSON.stringify([bib.entries.map((e) => [e.p, e.text]), cites.map((x) => [x.p, x.start, x.raw])]);
  if (key === checked) return;
  checked = key;
  $('check').replaceChildren(h('h2', {}, 'Проверка'),
    ...(rows.length ? rows.map(([id, n, title, items]) => {
      const d = fold(n, title, items, open.has(id));
      d.addEventListener('toggle', () => (d.open ? open.add(id) : open.delete(id)));
      return d;
    }) : [h('p', { class: 'soft' }, 'Замечаний нет: на каждый источник есть ссылка, лишних номеров не нашёл.')]),
    ...(c.missing.length && c.missing.every((x) => x.bad.every((n) => n > max && n <= max + 5))
      ? [h('p', { class: 'soft' }, 'Возможно, источник удалили раньше, чем открыли «Номерок». Назовите его прежний номер ниже.')] : []));
}

function showPrior() {
  if ($('prior').dataset.ready) return;
  $('prior').dataset.ready = '1';
  const input = h('input', { type: 'text', inputmode: 'numeric', id: 'gone', placeholder: '5', autocomplete: 'off' });
  $('prior').append(h('details', {}, h('summary', {}, 'Источник удалён раньше'),
    h('p', { class: 'soft' }, 'Если источник удалили до первого запуска, назовите номер, под которым он стоял. Несколько номеров – через запятую.'),
    h('form', {
      class: 'inline',
      onsubmit: (e) => {
        e.preventDefault();
        const nums = (input.value.match(/\d+/g) || []).map(Number).filter((n) => n > 0 && n <= doc.bib.entries.length + 50);
        if (!nums.length) { toast('Введите прежний номер источника, например 5.'); return; }
        input.value = '';
        done = null;
        base = baselineBeforeRemoval(doc.bib, doc.cites, nums);
        decide();
        if (!plan) toast('Для этого номера исправлять нечего.');
      },
    }, h('label', { for: 'gone', hidden: true }, 'Прежний номер'), input, h('button', {}, 'Показать правки'))));
}

// Если ссылки в документе живые, новая тоже должна быть живой
function liveLinks() {
  const sample = doc.cites.find((c) => c.live);
  if (!sample) return null;
  const used = new Set(doc.cites.flatMap((c) => c.parsed.items.flatMap((i) => [i.ma, i.mb])));
  const at = new Map(doc.bib.entries.map((e) => [e.target, e]));
  return {
    code: sample.code,
    mark: (n) => { const m = at.get(n)?.marks || []; return m.find((x) => used.has(x)) || m[0] || null; },
    entry: (n) => ({ p: at.get(n).p, text: doc.paras[at.get(n).p].text }),
  };
}

function showFound() {
  const q = norm($('q').value).split(' ').filter(Boolean);
  if (!q.length || !doc?.bib) { $('found').replaceChildren(); return; }
  const hits = doc.bib.entries.filter((e) => {
    const t = `${e.target} ${norm(e.text)}`;
    return q.every((w) => t.includes(w));
  });
  $('found').replaceChildren(hits.length ? list(hits.slice(0, 8).map((e) => h('button', {
    type: 'button', title: 'Вставить туда, где стоит курсор',
    onclick: async () => {
      try {
        const r = await insertCitation(e.target, liveLinks(), usualSeparator(doc.cites));
        toast(r.already ? `Источник ${e.target} уже есть в ссылке ${r.mark}` : `Вставлено: ${r.mark}`);
        $('q').value = '';
        schedule();
      } catch { toast('Поставьте курсор в текст и попробуйте ещё раз.'); }
    },
  }, tag(e.target), h('span', { class: 'clamp' }, e.text)))) : h('p', { class: 'soft', style: 'margin-top:8px' }, 'Такого источника в списке нет.'));
}

// ---------- Запуск ----------

// Страница открыта в браузере, а не в Word
function showInstall() {
  const win = !/Macintosh|Mac OS/.test(navigator.userAgent);
  const file = (w) => (w ? 'install/install-windows.cmd' : 'install/nomerok-mac.zip');
  document.body.classList.add('site');
  show('outside', h('h1', {}, '«Номерок» для Word'),
    h('p', {}, 'Удалили источник из списка литературы – «Номерок» исправит номера ссылок во всём тексте.'),
    h('a', { class: 'main', href: file(win), download: win ? 'Номерок.cmd' : 'Номерок.zip' }, `Скачать для ${win ? 'Windows' : 'Mac'}`),
    h('ol', {},
      h('li', {}, win ? 'Откройте скачанный файл двойным щелчком.' : 'Распакуйте архив и откройте файл «Номерок».'),
      h('li', {}, 'Закройте Word, если он открыт.'),
      h('li', {}, 'Word откроется сам, «Номерок» будет справа.')),
    h('p', { class: 'soft' }, win
      ? 'Подписи издателя у файла нет, поэтому Windows может остановить запуск. Тогда нажмите «Подробнее», затем «Выполнить в любом случае».'
      : 'Подписи разработчика у файла нет, поэтому macOS может остановить запуск. Тогда откройте «Системные настройки», «Конфиденциальность и безопасность» и нажмите «Всё равно открыть».'),
    h('p', {}, h('a', { href: 'demo/' }, 'Попробовать без установки'), ' · ',
      h('a', { href: file(!win), download: win ? 'Номерок.zip' : 'Номерок.cmd' }, `Скачать для ${win ? 'Mac' : 'Windows'}`)));
}

function theme() {
  let dark = matchMedia('(prefers-color-scheme: dark)').matches;
  const t = Office.context?.officeTheme;
  if (t?.bodyBackgroundColor) {
    const v = parseInt(t.bodyBackgroundColor.replace('#', '').slice(0, 6), 16);
    dark = ((v >> 16) * 299 + ((v >> 8) & 255) * 587 + (v & 255) * 114) / 1000 < 128;
  }
  document.documentElement.dataset.theme = dark ? 'dark' : 'light';
}

show('load', h('h1', {}, 'Читаю документ'), h('p', { class: 'soft' }, 'Ищу список литературы и ссылки в тексте.'));
Office.onReady(async (info) => {
  theme();
  if (info?.host !== 'Word') {
    showInstall();
    return;
  }
  $('q').addEventListener('input', showFound);
  await scan();
  await watch(schedule);
});
