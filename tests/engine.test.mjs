import test from 'node:test';
import assert from 'node:assert/strict';
import * as E from '../docs/engine.js';
import { source, para, doc, range, run } from './helpers.mjs';

const all = range(1, 120);
const without = (...x) => all.filter((n) => !x.includes(n));
const one = (text, ids = without(5), mode = 'auto', printed) =>
  run(doc([text], all, mode), doc([text], ids, mode, printed)).text[0];

test('удалён 5-й источник: примеры из плана', () => {
  const cases = {
    'Данные [12].': 'Данные [11].',
    'Данные [4, 5, 6].': 'Данные [4, 5].',
    'Данные [3–7].': 'Данные [3–6].',
    'Данные [3-7].': 'Данные [3-6].',
    'Данные [8, с. 45; 15, с. 7].': 'Данные [7, с. 45; 14, с. 7].',
    'Конец фразы [5].': 'Конец фразы.',
    'Середина [5] фразы.': 'Середина фразы.',
    'Возраст 45 [38; 52] лет.': 'Возраст 45 [38; 52] лет.',
    'До сдвига [1, 2; 4].': 'До сдвига [1, 2; 4].',
    'Край [120].': 'Край [119].',
    'Без пробелов [1,5,9].': 'Без пробелов [1,8].',
    'Первый удалён [5, 9].': 'Первый удалён [8].',
    'Пара [5–6].': 'Пара [5].',
    'Пара [4–5].': 'Пара [4].',
    'Тройка [4–6].': 'Тройка [4, 5].',
    'Стык [2–4, 6].': 'Стык [2–5].',
    'Смотри [см. 5, с. 12; 7].': 'Смотри [см. 6].',
    'Смотри [см. 7].': 'Смотри [см. 6].',
    'Союз [7 и 9].': 'Союз [6 и 8].',
    'Подряд [5][6].': 'Подряд [5].',
    'Страницы [7, с. 5–6].': 'Страницы [6, с. 5–6].',
    'Том [7, т. 5, с. 5].': 'Том [6, т. 5, с. 5].',
    'Список страниц [7, с. 5, 9].': 'Список страниц [6, с. 5, 9].',
    'Два со страницами [7, с. 5, 9, с. 6].': 'Два со страницами [6, с. 5, 8, с. 6].',
    'Латиница [7, p. 5].': 'Латиница [6, p. 5].',
    'Неразрывный\u00a0[7,\u00a0с.\u00a05].': 'Неразрывный\u00a0[6,\u00a0с.\u00a05].',
  };
  for (const [a, b] of Object.entries(cases)) assert.equal(one(a), b, a);
});

test('не ссылки остаются как есть', () => {
  for (const t of [
    'Год [2019].', 'Интервал [0,05; 0,1].', 'Текст [x, 7].', 'Массив [a].', 'ДИ [12; 45].', '95% ДИ [12–45].',
    'Me [Q1; Q3] = 38,5 [32,1; 44,8].', 'Частота 12% [8; 17].', 'Пусто [].', 'Вставка [прим. автора].',
  ]) assert.equal(one(t), t, t);
});

test('сомнительное место можно включить вручную', () => {
  const t = 'Возраст 45 [38; 52] лет.';
  const r = run(doc([t], all), doc([t], without(5)));
  assert.equal(r.plan.refs[0].status, 'doubtful');
  const r2 = run(doc([t], all), doc([t], without(5)), { include: new Set([0]) });
  assert.equal(r2.text[0], 'Возраст 45 [37; 51] лет.');
});

test('год перед скобками не делает ссылку сомнительной', () => {
  assert.equal(one('Показано в 2015 [38; 52].'), 'Показано в 2015 [37; 51].');
});

test('номера, набранные вручную: правится и сам список', () => {
  const ids = without(5);
  const { text, plan } = run(doc(['Данные [5, 6].'], all, 'manual'), doc(['Данные [5, 6].'], ids, 'manual', ids));
  assert.equal(text[0], 'Данные [5].');
  ids.forEach((id, i) => assert.equal(text[2 + i], `${i + 1}. ${source(id)}`));
  assert.equal(plan.edits.filter((e) => e.kind === 'list').length, 115);
});

test('вручную набранный список с дырой чинится и без памяти о прошлом', () => {
  const ids = without(5);
  const paras = doc(['Данные [5, 6].', 'Ещё [120].'], ids, 'manual', ids);
  const { text, plan } = run(paras, paras);
  assert.deepEqual(plan.removed.map((r) => r.n), [5]);
  assert.equal(text[0], 'Данные [5].');
  assert.equal(text[1], 'Ещё [119].');
});

test('новый источник в середине', () => {
  const extra = 'Новиков Н. Н. Совсем другая книга про мосты. – Москва : Издательство, 2024. – 200 с.';
  const ids = [...range(1, 6), extra, ...range(7, 120)];
  const auto = run(doc(['А [5–8], б [7], в [120].'], all), doc(['А [5–8], б [7], в [120].'], ids));
  assert.equal(auto.text[0], 'А [5, 6, 8, 9], б [8], в [121].');
  assert.deepEqual(auto.plan.added.map((x) => x.n), [7]);
  const printed = [...range(1, 6), null, ...range(7, 120)];
  const man = run(doc(['б [7].'], all, 'manual'), doc(['б [7].'], ids, 'manual', printed));
  assert.equal(man.text[0], 'б [8].');
  assert.equal(man.text[2 + 6], `7. ${extra}`);
  assert.equal(man.text[2 + 7], `8. ${source(7)}`);
});

test('ссылка, набранная после изменения списка, понимается по новому списку', () => {
  const extra = 'Новиков Н. Н. Совсем другая книга про мосты. – Москва : Издательство, 2024. – 200 с.';
  const ids = [...range(1, 6), extra, ...range(7, 120)];
  const r = run(doc(['А [7].', 'Б.', 'В [9].'], all), doc(['А [7].', 'Б [7].', 'В [9].'], ids));
  assert.deepEqual(r.text.slice(0, 3), ['А [8].', 'Б [7].', 'В [10].']);
  assert.equal(r.plan.refs[1].fresh, true);
});

test('перестановка и сортировка: порядок внутри скобок восстанавливается', () => {
  const ids = [...range(2, 120), 1];
  assert.equal(one('А [1, 3], б [1–3].', ids), 'А [2, 120], б [1, 2, 120].');
  const rev = [...all].reverse();
  assert.equal(one('А [1–3, 10].', rev), 'А [111, 118–120].');
});

test('источник отредактировали: ничего не меняется', () => {
  const ids = [...all];
  ids[4] = source(5).replace('Условный источник', 'Условный (исправленный) источник');
  const r = run(doc(['А [5, 6].'], all), doc(['А [5, 6].'], ids));
  assert.equal(r.plan.quiet, true);
  assert.equal(r.plan.edited, 1);
});

test('источник заменили на месте: ссылки остаются, но об этом сообщаем', () => {
  const ids = [...all];
  ids[4] = 'Новиков Н. Н. Совсем другая книга про мосты. – Москва : Издательство, 2024. – 200 с.';
  const r = run(doc(['А [5, 6].'], all), doc(['А [5, 6].'], ids));
  assert.equal(r.text[0], 'А [5, 6].');
  assert.equal(r.plan.replaced.length, 1);
  assert.equal(r.plan.quiet, false);
});

test('удалили один из двух одинаковых: ссылки переходят на оставшийся', () => {
  const twins = [...all];
  twins[49] = source(5); // 50-й повторяет 5-й
  const gone50 = twins.filter((_, i) => i !== 49);
  const r = run(doc(['А [50], б [5, 50], в [51].'], twins), doc(['А [50], б [5, 50], в [51].'], gone50));
  assert.equal(r.text[0], 'А [5], б [5], в [50].');
  const gone5 = twins.filter((_, i) => i !== 4);
  const q = run(doc(['А [5], б [5, 50].'], twins), doc(['А [5], б [5, 50].'], gone5));
  assert.equal(q.text[0], 'А [49], б [49].');
});

test('несколько удалений сразу', () => {
  const t = 'А [1–10], б [5, 6, 7], в [20].';
  assert.equal(one(t, without(5, 6, 7)), 'А [1–7], б, в [17].');
});

test('пустая строка вместо источника', () => {
  const ids = [...all];
  ids[4] = '';
  const r = run(doc(['А [5, 6].'], all), doc(['А [5, 6].'], ids));
  assert.equal(r.plan.empties.length, 1);
  assert.equal(r.text[0], 'А [5].');
  assert.equal(r.plan.quiet, false);
});

test('источник удалили до установки', () => {
  const paras = doc(['А [4, 5, 6], б [120].'], without(5));
  const { bib, cites } = E.analyse(paras);
  const base = E.baselineBeforeRemoval(bib, cites, [5]);
  const plan = E.buildPlan(base, bib, cites, paras);
  assert.equal(E.applyToText(paras[0].text, plan.edits), 'А [4, 5], б [119].');
  const last = E.buildPlan(E.baselineBeforeRemoval(bib, cites, [120]), bib, cites, paras);
  assert.equal(E.applyToText(paras[0].text, last.edits), 'А [4, 5, 6], б.');
});

test('«Вернуть» восстанавливает текст полностью', () => {
  const body = ['А [5]. Б [4, 5, 6] и [5], в [12; 15, с. 7] [5].', '[5] в начале.', 'Ничего.', 'Одно и то же [6] [6] [7].'];
  for (const mode of ['auto', 'manual']) {
    const ids = without(5);
    const after = doc(body, ids, mode, ids);
    const { plan, text } = run(doc(body, all, mode), after);
    for (const u of E.invertEdits(after, plan.edits)) {
      assert.equal(u.text, text[u.p]);
      assert.equal(E.applyToText(u.text, u.edits), after[u.p].text);
    }
  }
});

test('поиск списка: заголовки, подзаголовки, приложения, оглавление', () => {
  const h = (t) => E.locateBibliography([para('Текст [1].'), para(t, { level: 1 }), para(`1. ${source(1)}`), para(`2. ${source(2)}`)]);
  for (const t of ['Список литературы', 'СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ', 'Список использованных источников и литературы', 'Библиографический список',
    'Литература', 'Список использованных источников', '5. Список литературы', 'References', 'Библиография.', 'Список цитируемой литературы']) {
    assert.equal(h(t)?.heading, 1, t);
  }
  const paras = [
    para('Список литературы\t95', { toc: true }), para('Список литературы 95'),
    para('Введение', { level: 1 }), para('Обзор литературы', { level: 1 }), para('Текст [2].'),
    para('Список литературы', { level: 1 }),
    para('Отечественные источники', { level: 2 }), para(`1. ${source(1)}`), para(`2. ${source(2)}`),
    para('Иностранные источники'), para(`3. ${source(3)}`), para('URL: https://example.org (дата обращения: 12.03.2024)'),
    para('Приложение А', { level: 1 }), para('1. Анкета участника 2020 года, заполняется врачом [3].'),
  ];
  const { bib, cites } = E.analyse(paras);
  assert.equal(bib.heading, 5);
  assert.deepEqual(bib.entries.map((e) => e.p), [7, 8, 10]);
  assert.deepEqual(cites.map((c) => c.p), [4, 13]);
});

test('список без заголовка находится по виду', () => {
  const paras = [para('Текст [2].'), ...range(1, 12).map((i) => para(`${i}. ${source(i)}`))];
  assert.equal(E.analyse(paras).bib.entries.length, 12);
  assert.equal(E.analyse([para('Просто текст [2].'), para('1. Пункт.'), para('2. Пункт.')]).bib, null);
});

test('виды нумерации вручную', () => {
  for (const f of [(n) => `${n}. `, (n) => `${n}) `, (n) => `[${n}] `, (n) => `${n}\t`, (n) => `${n} `, (n) => `${n}.`, (n) => `${n}.\u00a0`]) {
    const mk = (ids) => [para('А [7].'), para('Литература', { level: 1 }), ...ids.map((n) => para(f(n) + source(n)))];
    const ids = range(1, 12).filter((n) => n !== 5);
    const { text, plan } = run(mk(range(1, 12)), mk(ids));
    assert.equal(text[0], 'А [6].', f(7));
    assert.equal(text[2 + 4], f(5) + source(6));
    assert.equal(plan.removed.length, 1);
  }
});

test('проверка: чужие номера, лишние источники, повторы', () => {
  const ids = [...range(1, 9), source(3)];
  const { bib, cites } = E.analyse(doc(['А [1–8], б [12], в 45 [38; 52].'], ids));
  const c = E.checkDocument(bib, cites);
  assert.deepEqual(c.missing.map((x) => x.bad), [[12]]);
  assert.deepEqual(c.uncited.map((e) => e.target), [9, 10]);
  assert.deepEqual(c.twins.map((t) => t.map((e) => e.target)), [[3, 10]]);
  assert.equal(c.doubtful.length, 1);
});

test('вхождения считаются так же, как их находит Word', () => {
  const t = '[5] а [5] б [15] [5]';
  assert.equal(E.occurrence(t, '[5]', 0), 0);
  assert.equal(E.occurrence(t, '[5]', 6), 1);
  assert.equal(E.occurrence(t, '[5]', 17), 2);
});

// Случайные документы: сверяем с независимым расчётом «какой источник имелся в виду»
test('случайная проверка: каждая ссылка ведёт к своему источнику', () => {
  let seed = 7;
  const rnd = (n) => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed % n; };
  for (let round = 0; round < 300; round++) {
    const N = 20 + rnd(110);
    const before = range(1, N);
    let after = [...before];
    for (let k = rnd(4) + 1; k--;) {
      const op = rnd(3);
      if (op === 0 && after.length > 5) after.splice(rnd(after.length), 1);
      if (op === 1) after.splice(rnd(after.length), 0, 500 + round * 7 + k);
      if (op === 2) { const [x] = after.splice(rnd(after.length), 1); after.splice(rnd(after.length), 0, x); }
    }
    const body = range(1, 15).map(() => {
      const nums = new Set();
      for (let k = rnd(5) + 1; k--;) nums.add(1 + rnd(N));
      return [...nums].sort((a, b) => a - b);
    });
    const show = (nums) => {
      const runs = [];
      for (const n of nums) { const c = runs.at(-1); if (c && c[1] + 1 === n) c[1] = n; else runs.push([n, n]); }
      return `Текст [${runs.map(([a, b]) => (a === b ? a : `${a}–${b}`)).join(', ')}].`;
    };
    const mode = round % 2 ? 'auto' : 'manual';
    const printed = after.map((id) => (id <= N ? id : null));
    const { text } = run(doc(body.map(show), before, mode), doc(body.map(show), after, mode, printed));
    body.forEach((nums, i) => {
      const want = nums.filter((n) => after.includes(n)).sort((a, b) => a - b);
      const m = /\[.*\]/.exec(text[i]);
      const got = m ? E.numbersOf(E.parseGroup(m[0])).map((n) => after[n - 1]).sort((a, b) => a - b) : [];
      assert.deepEqual(got, want, `круг ${round}, абзац ${i}: ${show(nums)} → ${text[i]}`);
    });
    if (mode === 'manual') after.forEach((id, i) => assert.equal(text[16 + i], `${i + 1}. ${source(id)}`));
  }
});
