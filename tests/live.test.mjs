// Живые ссылки: каждый номер в скобках – поле REF на закладку источника
import test from 'node:test';
import assert from 'node:assert/strict';
import { createWord } from '../docs/demo/mock-word.js';
import * as W from '../docs/word.js';
import * as E from '../docs/engine.js';
import { source, range } from './helpers.mjs';

const CODE = (n) => ` REF Lit${n} \\n \\h \\t `;

// «[4; 5]» → текст и поля; {…} в записи – обычный текст без поля
function rich(text) {
  const flds = [];
  for (const m of text.matchAll(/\[[^\]]+\]/g)) {
    const parsed = E.parseGroup(m[0]);
    if (!parsed) continue;
    for (const t of E.numberTokens(m[0])) {
      const s = m.index + t.start;
      flds.push({ s, e: s + t.text.length, code: CODE(t.text) });
    }
  }
  return { text, flds };
}

function open(body, n = 60) {
  const w = createWord({
    paras: [
      ...body.map(rich),
      { text: 'Список литературы', style: 'Heading 1', outlineLevel: 1 },
      ...range(1, n).map((i) => ({ text: source(i), isListItem: true, numId: 1, marks: [`Lit${i}`] })),
      { text: 'Приложение', style: 'Heading 1', outlineLevel: 1, isListItem: true, numId: 2 },
    ],
  });
  globalThis.Word = w.Word;
  globalThis.Office = w.Office;
  return w.model;
}

const snapshot = async () => {
  const { paras, region } = await W.readDocument(true);
  return { paras, ...E.analyse(paras, region) };
};
const drop = (m, ...ids) => ids.forEach((id) => m.paras.splice(m.paras.findIndex((p) => p.marks?.includes(`Lit${id}`)), 1));
const plan = (base, d) => E.buildPlan(base, d.bib, d.cites, d.paras);
async function fix(base, d) {
  const pl = plan(base, d);
  const by = new Map();
  for (const e of pl.edits) by.set(e.p, [...(by.get(e.p) || []), e]);
  const res = await W.applyJobs([...by].map(([p, edits]) => ({ p, text: d.paras[p].text, edits })), pl.empties);
  return { pl, res };
}
// что на самом деле стоит за каждым номером
const marksOf = (m, p) => m.paras[p].flds.map((f) => /Lit\d+|Nomerok_\w+/.exec(f.code)[0]);

const BODY = [
  'А [4; 5; 6] и [5].', 'Б [3–7; 20].', 'В [7, с.\u00a05; 9].', 'Г [5–6], [4–5], [5–8].', 'Без изменений [1; 2].', 'Стык [2–4; 6].', 'Середина [4–6], конец [4–5; 9].', 'Год 45 [38; 52] лет.',
];
const WANT = ['А [4; 5] и.', 'Б [3–6; 19].', 'В [6, с.\u00a05; 8].', 'Г [5], [4], [5–7].', 'Без изменений [1; 2].', 'Стык [2–5].', 'Середина [4; 5], конец [4; 8].', 'Год 45 [37; 51] лет.'];

for (const [name, opts] of [['обычный Word', {}], ['Word не обновляет поля сам', { lazyFields: true }]]) {
  test(`удалён источник 5, ссылки остаются живыми: ${name}`, async () => {
    const m = open(BODY);
    Object.assign(m, opts);
    const a = await snapshot();
    assert.ok(a.cites.every((c) => c.live && !c.doubtful));
    const base = E.makeBaseline(a.bib, a.cites, { printed: true });
    assert.equal(plan(base, a).quiet, true);
    drop(m, 5);
    const { res, pl } = await fix(base, await snapshot());
    assert.deepEqual(res.failed, []);
    assert.deepEqual(pl.removed.map((r) => r.n), [5]);
    assert.deepEqual(m.paras.slice(0, BODY.length).map((p) => p.text), WANT);
    assert.deepEqual(marksOf(m, 0), ['Lit4', 'Lit6']);
    assert.deepEqual(marksOf(m, 1), ['Lit3', 'Lit7', 'Lit20']);
    assert.deepEqual(marksOf(m, 3), ['Lit6', 'Lit4', 'Lit6', 'Lit8']);
    assert.deepEqual(marksOf(m, 5), ['Lit2', 'Lit6']);
    m.lazyFields = false;
    m.updateFields(); // F9 после исправления ничего не меняет
    assert.deepEqual(m.paras.slice(0, BODY.length).map((p) => p.text), WANT);
    const c = await snapshot();
    assert.equal(plan(E.makeBaseline(c.bib, c.cites), c).quiet, true);
  });
}

test('Word обновил поля раньше: номера не сдвигаются второй раз', async () => {
  const m = open(BODY);
  const a = await snapshot();
  const base = E.makeBaseline(a.bib, a.cites, { printed: true });
  drop(m, 5);
  m.updateFields();
  assert.match(m.paras[0].text, /Ошибка!/);
  const { res } = await fix(base, await snapshot());
  assert.deepEqual(res.failed, []);
  // «[2–4; 5]» Word уже показал верно, такую запись не переписываем
  assert.deepEqual(m.paras.slice(0, BODY.length).map((p) => p.text), WANT.map((t) => t.replace('[2–5]', '[2–4; 5]')));
});

test('ошибка в ссылке видна и без памяти о прошлом списке', async () => {
  const m = open(['А [4; 5; 6].', 'Б [5].']);
  drop(m, 5);
  m.updateFields();
  const a = await snapshot();
  const base = E.makeBaseline(a.bib, a.cites, { printed: true });
  const { pl } = await fix(base, a);
  assert.equal(pl.refs[0].lost.length, 1);
  assert.deepEqual(m.paras.slice(0, 2).map((p) => p.text), ['А [4; 5].', 'Б.']);
});

test('перестановка списка: поле ведёт к своему источнику, порядок в скобках исправлен', async () => {
  const m = open(['А [3; 7].', 'Б [1–3].']);
  const a = await snapshot();
  const base = E.makeBaseline(a.bib, a.cites, { printed: true });
  const i = m.paras.findIndex((p) => p.marks?.includes('Lit3'));
  const [x] = m.paras.splice(i, 1);
  m.paras.splice(i + 20, 0, x);
  const { res } = await fix(base, await snapshot());
  assert.deepEqual(res.failed, []);
  assert.deepEqual(m.paras.slice(0, 2).map((p) => p.text), ['А [6; 23].', 'Б [1; 2; 23].']);
  assert.deepEqual(marksOf(m, 0), ['Lit7', 'Lit3']);
});

test('источник без закладки в середине: сдвигаются остальные, диапазон его не захватывает', async () => {
  const m = open(['А [5–8].', 'Б [7].']);
  const a = await snapshot();
  const base = E.makeBaseline(a.bib, a.cites, { printed: true });
  m.paras.splice(m.paras.findIndex((p) => p.marks?.includes('Lit7')), 0, { text: 'Новиков Н. Н. Книга про мосты. – Москва : Издательство, 2024. – 200 с.', isListItem: true, numId: 1, live: new Set() });
  await fix(base, await snapshot());
  assert.deepEqual(m.paras.slice(0, 2).map((p) => p.text), ['А [5, 6, 8, 9].', 'Б [8].']);
});

test('вставка ссылки остаётся живой, новый источник получает закладку', async () => {
  const m = open(['Текст', 'Готово [5]']);
  const d = await snapshot();
  const at = (p) => { const n = m.paras[p].text.length; m.selection = { para: m.paras[p], start: n, end: n }; };
  const links = { mark: (n) => (n === 9 ? null : `Lit${n}`), code: CODE(5), entry: (n) => ({ p: d.bib.entries[n - 1].p, text: d.paras[d.bib.entries[n - 1].p].text }) };
  at(0);
  await W.insertCitation(7, links);
  assert.equal(m.paras[0].text, 'Текст [7]');
  assert.deepEqual(marksOf(m, 0), ['Lit7']);
  at(1);
  await W.insertCitation(9, links);
  assert.equal(m.paras[1].text, 'Готово [5, 9]');
  assert.match(marksOf(m, 1)[1], /^Nomerok_/);
});

test('исправление – один шаг отмены, и отмена возвращает и номера, и поля', async () => {
  const m = open(BODY);
  const a = await snapshot();
  const base = E.makeBaseline(a.bib, a.cites, { printed: true });
  drop(m, 5);
  const b = await snapshot();
  const steps = m.steps.length;
  const { res } = await fix(base, b);
  assert.deepEqual(res.failed, []);
  await snapshot();
  assert.equal(m.steps.length, steps + 1);
  await W.undoLast();
  assert.deepEqual(m.paras.slice(0, BODY.length).map((p) => p.text), BODY);
  assert.deepEqual(marksOf(m, 0), ['Lit4', 'Lit5', 'Lit6', 'Lit5']);
});

test('после исчезнувшей ссылки не остаётся второй точки', async () => {
  const m = open(['Рак почки, т. е. в 1980 г. [5]. Следовательно, так.', 'Так ли это? [5]. Да.', 'И т. д. [5]...', 'Обычно [5].', 'В 1980 г. [4; 5]. Далее.', 'Г. [5] Далее.']);
  const a = await snapshot();
  const base = E.makeBaseline(a.bib, a.cites, { printed: true });
  drop(m, 5);
  const { res } = await fix(base, await snapshot());
  assert.deepEqual(res.failed, []);
  assert.deepEqual(m.paras.slice(0, 6).map((p) => p.text), ['Рак почки, т. е. в 1980 г. Следовательно, так.', 'Так ли это? Да.', 'И т. д....', 'Обычно.', 'В 1980 г. [4]. Далее.', 'Г. Далее.']);
});
