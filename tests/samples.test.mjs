// Настоящие файлы .docx: читаем абзацы, удаляем 5-й источник, сверяем каждую ссылку
import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import * as E from '../docs/engine.js';

const dir = new URL('../Примеры/', import.meta.url).pathname;
const PY = `
import sys, json, docx
d = docx.Document(sys.argv[1])
print(json.dumps([[p.text, p._p.pPr is not None and p._p.pPr.numPr is not None, p.style.name] for p in d.paragraphs]))
`;
for (const name of ['Пример, номера ставит Word.docx', 'Пример, номера набраны вручную.docx']) {
  test(name, () => {
    const raw = JSON.parse(execFileSync('python3', ['-c', PY, decodeURIComponent(dir) + name], { encoding: 'utf8' }));
    const build = (rows) => { let n = 0; return rows.map(([text, isList, style]) => ({ text, isList, list: isList ? `${++n}.` : '', level: /^Heading/.test(style) ? 1 : 0, toc: false })); };
    const before = build(raw);
    const a = E.analyse(before);
    assert.equal(a.bib.entries.length, 120);
    const base = E.makeBaseline(a.bib, a.cites, { printed: true });
    const after = build(raw.filter((_, i) => i !== a.bib.entries[4].p));
    const b = E.analyse(after);
    const plan = E.buildPlan(base, b.bib, b.cites, after);
    const fixed = after.map((p, i) => ({ ...p, text: E.applyToText(p.text, plan.edits.filter((e) => e.p === i)) }));
    const c = E.analyse(fixed);
    const id = (t) => /источник (\d+)/.exec(t)[1];
    const meaning = (bib, cites) => cites.filter((x) => !x.doubtful).map((x) => x.nums.map((n) => id(bib.entries[n - 1].text)).filter((x2) => x2 !== '5')).filter((x) => x.length);
    assert.deepEqual(meaning(c.bib, c.cites), meaning(a.bib, a.cites));
    assert.equal(c.bib.entries.length, 119);
    if (c.bib.mode === 'manual') c.bib.entries.forEach((e, i) => assert.equal(e.printed, i + 1));
    assert.ok(fixed.some((p) => p.text.includes('45 [38; 52] лет')));
  });
}
