import test from 'node:test';
import assert from 'node:assert/strict';
import { createWord } from '../docs/demo/mock-word.js';
import * as W from '../docs/word.js';
import * as E from '../docs/engine.js';
import { source, range } from './helpers.mjs';

function open(body, ids, { mode = 'auto', notes = [], ...rest } = {}) {
  const w = createWord({
    paras: [
      ...body.map((text) => ({ text })),
      { text: 'Список литературы', style: 'Заголовок 1', outlineLevel: 1 },
      ...ids.map((id) => (mode === 'auto' ? { text: source(id), isListItem: true } : { text: `${id}. ${source(id)}` })),
    ],
    notes: notes.map((text) => [{ text }]), ...rest,
  });
  globalThis.Word = w.Word;
  globalThis.Office = w.Office;
  return w.model;
}

async function snapshot() {
  const { paras, region } = await W.readDocument();
  return { paras, ...E.analyse(paras, region) };
}

async function fix(base, d) {
  const plan = E.buildPlan(base, d.bib, d.cites, d.paras);
  const by = new Map();
  for (const e of plan.edits) by.set(e.p, [...(by.get(e.p) || []), e]);
  const res = await W.applyJobs([...by].map(([p, edits]) => ({ p, text: d.paras[p].text, edits })), plan.empties);
  return { plan, res, back: E.invertEdits(d.paras, plan.edits, plan.empties) };
}

const BODY = [
  'Одинаковые [6] и [6], рядом [16] и [5], [6].', 'Удалён [5].', 'С\u00a0неразрывным [5; 6,\u00a0с.\u00a05] и [5; 6, с. 5].',
  'Таб\t[4–6]\tконец [120].', '[5] в начале.', 'Много раз [7] [7] [7] [7].',
];

for (const mode of ['auto', 'manual']) {
  test(`правка и возврат в документе, список ${mode}`, async () => {
    const m = open(BODY, range(1, 120), { mode, notes: ['Сноска [5, 7].', 'Сноска [119].'] });
    const a = await snapshot();
    const base = E.makeBaseline(a.bib, a.cites, { printed: true });
    m.paras.splice(BODY.length + 1 + 4, 1);
    const was = m.paras.map((p) => p.text);
    const b = await snapshot();
    const { res, back } = await fix(base, b);
    assert.deepEqual(res.failed, []);
    assert.deepEqual(m.paras.slice(0, BODY.length).map((p) => p.text), [
      'Одинаковые [5] и [5], рядом [15] и, [5].', 'Удалён.', 'С\u00a0неразрывным [5,\u00a0с.\u00a05] и [5, с. 5].',
      'Таб\t[4; 5]\tконец [119].', 'в начале.', 'Много раз [6] [6] [6] [6].',
    ]);
    assert.deepEqual(m.notes.map((n) => n[0].text), ['Сноска [6].', 'Сноска [118].']);
    if (mode === 'manual') assert.match(m.paras.at(-1).text, /^119\. /);
    const c = await snapshot();
    assert.equal(E.buildPlan(E.makeBaseline(c.bib, c.cites), c.bib, c.cites, c.paras).quiet, true);

    const undo = await W.applyJobs(back.map((x) => ({ p: x.p, text: x.text, edits: x.edits })));
    assert.deepEqual(undo.failed, []);
    assert.deepEqual(m.paras.map((p) => p.text), was);
    assert.deepEqual(m.notes.map((n) => n[0].text), ['Сноска [5, 7].', 'Сноска [119].']);
  });
}

test('пустая строка на месте источника убирается', async () => {
  const m = open(['А [5, 6].'], range(1, 12));
  const a = await snapshot();
  const base = E.makeBaseline(a.bib, a.cites, { printed: true });
  m.paras[2 + 4].text = '';
  const { res } = await fix(base, await snapshot());
  assert.equal(res.failed.length, 0);
  assert.equal(m.paras[0].text, 'А [5].');
  assert.equal(m.paras.length, 2 + 11);
});

test('изменившийся абзац не трогаем', async () => {
  const m = open(['А [6].', 'Б [7].'], range(1, 12));
  const a = await snapshot();
  const base = E.makeBaseline(a.bib, a.cites);
  m.paras.splice(2 + 1 + 4, 1);
  const d = await snapshot();
  m.paras[0].text = 'А дописали [6].';
  const { res } = await fix(base, d);
  assert.equal(res.failed.length, 1);
  assert.equal(m.paras[0].text, 'А дописали [6].');
  assert.equal(m.paras[1].text, 'Б [6].');
});

test('режим исправлений: источник вычеркнут, запись возвращается', async () => {
  const m = open(['А [5, 6].'], range(1, 12));
  m.tracking = 'TrackAll';
  const a = await snapshot();
  const base = E.makeBaseline(a.bib, a.cites);
  m.paras[2 + 4].struck = true;
  const d = await snapshot();
  assert.equal(d.bib.struck, 1);
  const { res } = await fix(base, d);
  assert.equal(res.tracking, true);
  assert.equal(m.paras[0].text, 'А [5].');
  assert.equal(m.tracking, 'TrackAll');
});

test('вставка ссылки', async () => {
  const m = open(['Текст', 'Готово [5]', ''], range(1, 12));
  const at = (p, i) => { m.selection = { para: m.paras[p], start: i, end: i }; };
  at(0, 5); assert.equal((await W.insertCitation(7)).mark, '[7]');
  assert.equal(m.paras[0].text, 'Текст [7]');
  await W.insertCitation(3);
  assert.equal(m.paras[0].text, 'Текст [3, 7]');
  assert.equal((await W.insertCitation(3)).already, true);
  at(1, 10); await W.insertCitation(12);
  assert.equal(m.paras[1].text, 'Готово [5, 12]');
  at(2, 0); await W.insertCitation(1);
  assert.equal(m.paras[2].text, '[1]');
});

test('старый Word без сносок, событий и рецензирования', async () => {
  const m = open(['А [5, 6].'], range(1, 12), { sets: 1.3 });
  const a = await snapshot();
  m.paras.splice(2 + 4, 1);
  const { res } = await fix(E.makeBaseline(a.bib, a.cites), await snapshot());
  assert.equal(res.failed.length, 0);
  assert.equal(m.paras[0].text, 'А [5].');
});

test('чужие менеджеры ссылок распознаются', async () => {
  open(['А [5].'], range(1, 12), { fields: [{ code: ' ADDIN ZOTERO_ITEM CSL_CITATION {}' }] });
  assert.equal(await W.findManager(1), 'Zotero');
  open(['А [5].'], range(1, 12), { fields: [{ code: ' TOC \\o "1-3"' }] });
  assert.equal(await W.findManager(1), null);
});
