import fs from 'node:fs';
import * as E from './engine.js';

const NAMES = ['Абрамов', 'Беляев', 'Власова', 'Громов', 'Дёмина', 'Егоров', 'Жданов', 'Зимин', 'Ильина', 'Карпов', 'Лосев', 'Маслова', 'Носов', 'Орлова', 'Павлов', 'Рыбина', 'Смирнов', 'Титов', 'Уваров', 'Фомина'];
const TOPICS = ['нагрузка', 'давление', 'дыхание', 'кровоток', 'питание', 'движение', 'сон', 'возраст', 'обмен', 'рост', 'осанка', 'зрение', 'слух'];

export const source = (i) =>
  `${NAMES[i % 20]} А. ${'БВГДЕЖЗ'[i % 7]}. Условный источник ${i}: ${TOPICS[i % 13]} и ${TOPICS[(i * 5 + 3) % 13]} // Тестовый журнал. – ${1990 + (i % 34)}. – № ${1 + (i % 12)}. – С. ${10 + i}–${18 + i}.`;

export const para = (text, extra = {}) => ({ text, isList: false, list: '', level: 0, toc: false, ...extra });

// ids – какие источники стоят в списке; mode: auto | manual | none
export function doc(body, ids, mode = 'auto', printed = null) {
  const list = ids.map((id, i) => {
    const t = typeof id === 'string' ? id : source(id);
    if (mode === 'auto') return para(t, { isList: true, list: `${i + 1}.` });
    if (mode === 'none') return para(t);
    const n = printed ? printed[i] : i + 1;
    return para(n === null ? t : `${n}. ${t}`);
  });
  return [...body.map((t) => para(t)), para('Список литературы', { level: 1 }), ...list];
}

export const range = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => a + i);

// Полный круг: запомнили список → список изменился → применили правки
export function run(before, after, opts = {}) {
  const a = E.analyse(before);
  const base = E.makeBaseline(a.bib, a.cites, { printed: true });
  const b = E.analyse(after);
  const plan = E.buildPlan(base, b.bib, b.cites, after, opts);
  const text = after.map((p, i) => E.applyToText(p.text, plan.edits.filter((e) => e.p === i)));
  // те же случаи потом повторяет template.test.mjs на программе для Word
  if (process.env.CASES && !Object.keys(opts).length) fs.appendFileSync(process.env.CASES, JSON.stringify({ before, after, text, empties: plan.empties, n: plan.edits.length }) + '\n');
  return { plan, text, base, a, b };
}
