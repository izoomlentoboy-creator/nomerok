// Программа для Word (папка template): те же правки, что и у движка tests/engine.js,
// живые ссылки, слежение за документом, отмена и сохранность оформления
import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { load } from './vba.mjs';
import { mockDoc } from './word.mock.mjs';
import * as E from './engine.js';
import { source, para, doc, range } from './helpers.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));

// Ошибки, которые программа ждёт и обходит: нет такого ключа или переменной документа
const mistakes = () => load.errors.splice(0).filter((e) => !/нет переменной|нет ключа|ключ уже есть/.test(e));

function word() {
  const w = { said: [], answers: [], docs: [], added: [], timer: null, cursor: null, time: Date.UTC(2026, 11, 28, 12) / 1000 };
  const fn = (f) => ({ isFn: true, f });
  const undo = { isHost: 'UndoRecord', startcustomrecord() { w.docs[0]?.begin(); }, endcustomrecord() {} };
  const host = {
    vbcr: '\r', vbcrlf: '\r\n', clock: () => w.time / 86400,
    application: { isHost: 'Application', undorecord: undo, screenupdating: true, ontime(t, name) { w.timer = name; } },
    documents: { isHost: 'Documents', get count() { return w.docs.length; }, items: () => w.docs, add() { const d = mockDoc([para('')]); w.added.push(d); return d; } },
    get activedocument() { return w.docs[0]; },
    get selection() { return w.cursor ? w.cursor() : w.docs[0].sel(0); },
    thisdocument: { isHost: 'Document', saved: false },
    msgbox: fn((text, kind) => { w.said.push(text); return kind === 36 ? (w.answers.length ? w.answers.shift() : 7) : 1; }),
    inputbox: fn((text) => { w.said.push(text); return w.answers.shift() ?? ''; }),
    nwatch: () => ({ isHost: 'NWatch', app: null }),
  };
  w.vba = load(path.join(here, '../template'), host);
  w.open = (d) => { w.docs = [d]; return d; };
  w.ticks = (n) => { for (let i = 0; i < n; i++) { w.time += 3; w.timer = null; w.vba.tick(); assert.equal(w.timer, 'Nomerok.NMain.Tick'); } assert.deepEqual(mistakes(), []); };
  // Таймер молчит, работают только события: прошло sec секунд, человек щёлкнул мышью
  w.click = (sec = 20) => { w.time += sec; w.vba.revive(); assert.deepEqual(mistakes(), []); };
  w.story = () => { w.added = []; w.vba.storyclick(null); assert.deepEqual(mistakes(), []); return w.added[0]; };
  return w;
}

// ---------- Живые ссылки ----------

const CODE = (n) => ` REF Lit${n} \\n \\h \\t `;
function rich(text) {
  const parts = [];
  let at = 0;
  for (const m of text.matchAll(/\[[^\]]+\]/g)) {
    if (!E.parseGroup(m[0])) continue;
    for (const t of E.numberTokens(m[0])) {
      const s = m.index + t.start;
      parts.push(text.slice(at, s), { text: t.text, code: CODE(t.text), mark: `Lit${t.text}`, font: 'num' });
      at = s + t.text.length;
    }
  }
  parts.push(text.slice(at));
  return para(text, { parts: parts.filter((x) => x !== '') });
}
const live = (body, n = 60) => mockDoc([
  ...body.map(rich), para('Список литературы', { level: 1 }),
  ...range(1, n).map((i) => para(source(i), { isList: true, marks: [`Lit${i}`] })), para('Приложение', { level: 1 }),
]);
const marksOf = (d, i) => { const n = d.lines().slice(0, i + 1).map((t) => t.length); const a = d.pos(i, 0); const b = d.pos(i, n[i]); return d.range(a, b + 1).fields.items().map((f) => /Lit\d+|Nomerok_\d+/.exec(f.f.code)[0]); };
const entry = (body, n) => body.length + n; // место источника n среди абзацев

const BODY = [
  'А [4; 5; 6] и [5].', 'Б [3–7; 20].', 'В [7, с.\u00a05; 9].', 'Г [5–6], [4–5], [5–8].', 'Без изменений [1; 2].', 'Стык [2–4; 6].', 'Середина [4–6], конец [4–5; 9].', 'Год 45 [38; 52] лет.',
];
const WANT = ['А [4; 5] и.', 'Б [3–6; 19].', 'В [6, с.\u00a05; 8].', 'Г [5], [4], [5–7].', 'Без изменений [1; 2].', 'Стык [2–5].', 'Середина [4; 5], конец [4; 8].', 'Год 45 [37; 51] лет.'];

test('живые ссылки: удалён источник 5, ссылки остаются живыми, одна отмена возвращает всё', () => {
  const w = word();
  const d = w.open(live(BODY));
  w.vba.autoexec();
  w.ticks(3);
  d.drop(entry(BODY, 5));
  w.answers = [6];
  w.ticks(4);
  assert.match(w.said[0], /^Удалён источник 5:/);
  assert.match(w.said[1], /^Исправлено ссылок: 11\.\rПроверьте места: 1 \(кнопка «История»\)\.\rОтменить: Command\+Z\.$/);
  assert.deepEqual(d.lines().slice(0, 8), WANT);
  assert.deepEqual(marksOf(d, 0), ['Lit4', 'Lit6']);
  assert.deepEqual(marksOf(d, 1), ['Lit3', 'Lit7', 'Lit20']);
  assert.deepEqual(marksOf(d, 3), ['Lit6', 'Lit4', 'Lit6', 'Lit8']);
  assert.deepEqual(marksOf(d, 5), ['Lit2', 'Lit6']);
  d.refresh();
  assert.deepEqual(d.lines().slice(0, 8), WANT);
  w.ticks(5);
  assert.equal(w.said.length, 2);
  d.undo();
  assert.deepEqual(d.lines().slice(0, 8), BODY);
  assert.deepEqual(marksOf(d, 0), ['Lit4', 'Lit5', 'Lit6', 'Lit5']);
  w.ticks(5);
  assert.equal(w.said.length, 2); // отменил сам – второй раз не спрашиваем
  w.answers = [6];
  w.vba.fixclick(null);
  assert.deepEqual(d.lines().slice(0, 8), WANT); // а по кнопке исправим снова
});

test('живые ссылки: Word обновил поля раньше, второго сдвига нет', () => {
  const w = word();
  const d = w.open(live(BODY));
  w.ticks(3);
  d.drop(entry(BODY, 5));
  d.refresh();
  assert.match(d.lines()[0], /Ошибка!/);
  w.answers = [6];
  w.ticks(4);
  assert.deepEqual(d.lines().slice(0, 8), WANT.map((t) => t.replace('[2–5]', '[2–4; 5]')));
});

test('живые ссылки: источник переставлен', () => {
  const w = word();
  const body = ['А [3; 7].', 'Б [1–3].'];
  const d = w.open(live(body));
  w.ticks(3);
  const x = d.drop(entry(body, 3));
  d.insert(entry(body, 23), x);
  w.answers = [6];
  w.ticks(4);
  assert.deepEqual(d.lines().slice(0, 2), ['А [6; 23].', 'Б [1; 2; 23].']);
  assert.deepEqual(marksOf(d, 0), ['Lit7', 'Lit3']);
});

// ---------- Слежение ----------

const ids = range(1, 30);
const plain = (body, list = ids, mode = 'auto') => mockDoc(doc(body, list, mode));

test('нет – значит не спрашивает снова, прежний список уходит в файл и находится после открытия', () => {
  const w = word();
  const d = w.open(plain(['А [5, 9].', 'Б [12].']));
  w.ticks(3);
  assert.equal(d.saved, true);
  assert.equal(d.vars.size, 0);
  d.drop(2 + 5);
  w.ticks(8);
  assert.equal(w.said.length, 1);
  assert.ok(d.vars.size > 0);
  const w2 = word(); // Word закрыли и открыли
  w2.open(d);
  w2.ticks(5);
  assert.equal(w2.said.length, 0);
  w2.answers = [6];
  w2.vba.fixclick(null);
  assert.deepEqual(d.lines().slice(0, 2), ['А [8].', 'Б [11].']);
  assert.deepEqual([...d.vars.keys()], ['NomerokLog1']); // осталась только история
});

test('удалил и сразу сохранил: вопрос появится при следующем открытии', () => {
  const w = word();
  const d = w.open(plain(['А [5, 9].', 'Б [12].']));
  w.ticks(3);
  d.drop(2 + 5);
  w.vba.saving(d);
  const w2 = word();
  w2.open(d);
  w2.answers = [6];
  w2.ticks(4);
  assert.match(w2.said[0], /^Удалён источник 5/);
  assert.deepEqual(d.lines().slice(0, 2), ['А [8].', 'Б [11].']);
});

test('пока источник дописывают, вопросов нет', () => {
  const w = word();
  const d = w.open(plain(['А [5, 9].']));
  w.ticks(3);
  d.insert(1 + 5, 'Новиков', true);
  w.cursor = () => d.sel(d.pos(6, 7));
  w.ticks(4);
  assert.equal(w.said.length, 0);
  w.cursor = null;
  w.answers = [6];
  w.ticks(3);
  assert.match(w.said[0], /^Добавлен источник 5/);
  assert.equal(d.lines()[0], 'А [6, 10].');
});

test('источник вырезали и вставили в другое место: одно верное исправление', () => {
  const w = word();
  const d = w.open(plain(['А [5, 9].', 'Б [2].']));
  w.ticks(3);
  const x = d.drop(2 + 5);
  w.ticks(1);
  d.insert(2 + 1, x);
  w.answers = [6];
  w.ticks(4);
  assert.deepEqual(d.lines().slice(0, 2), ['А [1, 9].', 'Б [3].']);
});

test('список удалили целиком: молчит, а вернули на место – всё сходится', () => {
  const w = word();
  const d = w.open(plain(['А [5, 9].']));
  w.ticks(3);
  const kept = range(1, 30).map(() => d.drop(2));
  w.ticks(6);
  kept.forEach((x, i) => d.insert(2 + i, x));
  w.ticks(6);
  assert.deepEqual(w.said, []);
  assert.equal(d.lines()[0], 'А [5, 9].');
});

test('документ без списка литературы и чужие ссылки не трогаем', () => {
  const w = word();
  w.open(mockDoc([para('Массив [1] и [2].'), para('Текст.')]));
  w.ticks(6);
  assert.deepEqual(w.said, []);
  w.vba.fixclick(null);
  assert.equal(w.said[0], 'Не найден раздел «Список литературы».');
});

test('кнопка на исправном документе только сообщает', () => {
  const w = word();
  const d = w.open(plain(['А [5, 9].', 'Б [1–4; 6–8; 10–30].']));
  w.vba.fixclick(null);
  assert.deepEqual(w.said, ['30 источников, 2 ссылки. Ошибок нет.']);
  assert.equal(d.saved, true);
});

test('источник удалён до установки: прежний номер спрашивает та же кнопка', () => {
  const w = word();
  const d = w.open(plain(['А [4, 5, 6].', 'Б [30].'], ids.filter((n) => n !== 5)));
  w.answers = ['5', 6];
  w.vba.fixclick(null);
  assert.match(w.said[0], /Таких номеров в списке нет: \[30\]\./);
  assert.deepEqual(d.lines().slice(0, 2), ['А [4, 5].', 'Б [29].']);
});

test('таймер молчит: хватает щелчка мышью или набора текста', () => {
  const w = word();
  const d = w.open(plain(['А [5, 9].', 'Б [12].']));
  w.click();
  d.drop(2 + 5);
  w.cursor = () => d.sel(d.pos(2 + 5, 3)); // курсор ещё в списке
  w.click(1);
  assert.deepEqual(w.said, []);
  w.cursor = null;
  w.answers = [6];
  w.click(1); // щёлкнул в тексте
  assert.match(w.said[0], /^Удалён источник 5:/);
  assert.deepEqual(d.lines().slice(0, 2), ['А [8].', 'Б [11].']);
});

test('история: удалённые и добавленные источники отдельными списками', () => {
  const w = word();
  const d = w.open(plain(['А [5, 9].', 'Б [12].', 'В [5].', 'Г [20].']));
  w.ticks(3);
  assert.equal(w.story(), undefined);
  assert.equal(w.said.pop(), 'Изменений пока не было.');
  d.drop(4 + 5);
  w.answers = [6];
  w.ticks(4);
  d.insert(4 + 2, 'Новиков Н. Н. Совсем другая книга. – М., 2020.', true);
  w.answers = [6];
  w.ticks(6);
  assert.deepEqual(d.lines().slice(0, 3), ['А [9].', 'Б [12].', 'В.']);
  const x = d.drop(4 + 20); // ещё не исправлено: ответ «Нет»
  w.answers = [7];
  w.ticks(6);
  const h = w.story();
  const t = h.lines();
  const part = (a, b) => t.slice(t.indexOf(a) + 1, b ? t.indexOf(b) : undefined);
  assert.equal(t[0], 'История: Работа.docx');
  assert.deepEqual(part('Удалённые источники', 'Добавленные источники'), [`5. ${source(5)} (28.12.2026)`, `20. ${source(20)} (28.12.2026)`]);
  assert.deepEqual(part('Добавленные источники', 'Исправления'), ['2. Новиков Н. Н. Совсем другая книга. – М., 2020. (28.12.2026)']);
  const log = part('Исправления');
  assert.match(log[0], /^28\.12\.2026 12:0\d\. Удалён источник 20\. Номера ещё не исправлены\.$/);
  assert.match(log[1], /Добавлен источник 2\. Исправлено ссылок: 3\.$/);
  assert.match(log[2], /Удалён источник 5\. Исправлено ссылок: 4\.$/);
  assert.equal(log[3], '    Ссылка убрана, в ней был только этот источник: «В [5]»');
  assert.deepEqual(h.styles().filter((s) => s !== 'Обычный'), [-2, -3, -3, -3]);
  assert.equal(h.saved, true);
  // Вернули источник: из списка удалённых он уходит
  d.insert(4 + 20, x);
  w.ticks(8);
  assert.ok(!w.story().lines().some((l) => l.startsWith('20. ') && l.includes(source(20))));
  // Историю видно и после закрытия Word
  const w2 = word();
  w2.open(d);
  assert.ok(w2.story().lines().some((l) => l.startsWith('5. ' + source(5))));
});

test('история: удалённый повтор и соседние тома не путаются', () => {
  const w = word();
  const list = [...range(1, 8).map(source), 'Мясников А. Л. Внутренние болезни. Том 1. – М., 1967.', 'Мясников А. Л. Внутренние болезни. Том 2. – М., 1967.', source(3)];
  const d = w.open(mockDoc([para('А [3, 9, 10, 11].'), para('Список литературы', { level: 1 }), ...list.map((t) => para(t, { isList: true }))]));
  w.ticks(3);
  d.drop(2 + 10); // повтор источника 3
  w.answers = [6];
  w.ticks(4);
  d.drop(2 + 8); // первый том
  w.answers = [6];
  w.ticks(4);
  assert.equal(d.lines()[0], 'А [3, 9].');
  const t = w.story().lines();
  assert.ok(t.includes(`11. ${source(3)} (28.12.2026, повтор)`));
  assert.ok(t.includes(`9. ${list[8]} (28.12.2026)`));
});

test('исправление отменили: в истории есть отметка, источник в списке удалённых остаётся', () => {
  const w = word();
  const d = w.open(plain(['А [5, 9].']));
  w.ticks(3);
  d.drop(1 + 5);
  w.answers = [6];
  w.ticks(4);
  d.undo();
  w.ticks(5);
  const t = w.story().lines();
  assert.ok(t.some((l) => /Исправление отменено\.$/.test(l)));
  assert.equal(t.filter((l) => l.startsWith('5. ' + source(5))).length, 1);
});

test('вставка ссылки: по фамилии, рядом с существующей и живой', () => {
  const w = word();
  let d = w.open(plain(['Текст', 'Готово [5, 9]', 'Уже ']));
  const put = (i, off, ...a) => { w.cursor = () => d.sel(d.pos(i, off)); w.answers = a; w.said = []; w.vba.insertclick(null); assert.deepEqual(mistakes(), []); };
  put(0, 5, 'Зимин 1997 ');
  assert.equal(d.lines()[0], 'Текст [7]');
  put(1, 13, '7');
  assert.equal(d.lines()[1], 'Готово [5, 7, 9]');
  put(2, 4, 'беляев', '21');
  assert.equal(d.lines()[2], 'Уже [21]');
  put(1, 16, '7');
  assert.match(w.said.at(-1), /уже есть/);
  d = w.open(live(['Текст', 'Готово [5]']));
  put(0, 5, '7');
  assert.equal(d.lines()[0], 'Текст [7]');
  assert.deepEqual(marksOf(d, 0), ['Lit7']);
  put(1, 10, '9');
  assert.equal(d.lines()[1], 'Готово [5, 9]');
  assert.deepEqual(marksOf(d, 1), ['Lit5', 'Lit9']);
});

test('режим исправлений: вычеркнутый источник считается удалённым, а сам остаётся в документе', () => {
  const w = word();
  const d = w.open(plain(['А [5, 9].', 'Б [12; 6].']));
  w.ticks(3);
  d.strike(2 + 5);
  w.answers = [6];
  w.ticks(4);
  assert.match(w.said[0], /^Удалён источник 5:/);
  assert.deepEqual(d.lines().slice(0, 2), ['А [8].', 'Б [11; 5].']);
  assert.equal(d.struck(), source(5) + '\r');
  d.strike(2 + 1); // ещё один, первый в списке
  w.answers = [6];
  w.ticks(4);
  assert.deepEqual(d.lines().slice(0, 2), ['А [7].', 'Б [10; 4].']);
  assert.equal(w.said.length, 4);
  const o = w.open(plain(['А [5, 9].', 'Б [12; 6].'])); // прежний Word
  w.vba.forget(o);
  w.ticks(3);
  o.strike(2 + 5, true);
  w.answers = [6];
  w.ticks(4);
  assert.deepEqual(o.lines().slice(0, 2), ['А [8].', 'Б [11; 5].']);
  assert.equal(o.lines()[2 + 5], source(5));
  const e = w.open(live(BODY));
  w.vba.forget(e);
  w.ticks(3);
  e.strike(entry(BODY, 5));
  w.answers = [6];
  w.ticks(4);
  assert.deepEqual(e.lines().slice(0, 8), WANT);
  assert.deepEqual(marksOf(e, 0), ['Lit4', 'Lit6']);
});

// ---------- Оформление ----------

test('исправленные номера сохраняют оформление документа', () => {
  const w = word();
  const styled = (text, parts) => para(text, { parts });
  const body = [
    styled('А [5, 9] да.', ['А ', { text: '[5, 9]', font: 'верхний индекс' }, ' да.']),
    styled('Б [12] да.', ['Б [', { text: '12', font: 'синий' }, '] да.']),
    styled('В [4–6; 20].', ['В ', { text: '[4–6; 20]', font: 'курсив' }, '.']),
  ];
  const d = w.open(mockDoc([...body, ...doc([], ids)]));
  w.ticks(3);
  d.drop(3 + 5);
  w.answers = [6];
  w.ticks(4);
  assert.deepEqual(d.lines().slice(0, 3), ['А [8] да.', 'Б [11] да.', 'В [4, 5; 19].'.replace(', ', '; ')]);
  const f = (i, a, b) => [...new Set(d.fonts(i).slice(a, b))];
  assert.deepEqual([f(0, 0, 2), f(0, 2, 5), f(0, 5)], [['body'], ['верхний индекс'], ['body']]);
  assert.deepEqual([f(1, 0, 3), f(1, 3, 5), f(1, 5)], [['body'], ['синий'], ['body']]);
  assert.deepEqual([f(2, 0, 2), f(2, 2, 12), f(2, 12)], [['body'], ['курсив'], ['body']]);
  const e = w.open(live(BODY));
  w.vba.forget(e);
  w.ticks(3);
  e.drop(entry(BODY, 5));
  w.answers = [6];
  w.ticks(4);
  const t = e.lines()[0];
  assert.equal(t, 'А [4; 5] и.');
  assert.deepEqual(e.fonts(0).map((x, i) => (/\d/.test(t[i]) ? x === 'num' : x === 'body')).includes(false), false);
});
