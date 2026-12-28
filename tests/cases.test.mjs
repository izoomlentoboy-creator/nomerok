// Все случаи движка tests/engine.js проходят и через программу для Word: текст должен получиться тот же.
// Случаи считаются частями в нескольких процессах сразу.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawn, spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { load } from './vba.mjs';
import { mockDoc } from './word.mock.mjs';

const self = fileURLToPath(import.meta.url);
const here = path.dirname(self);

function check(file, part, parts) {
  const stub = { isHost: 'x' };
  const W = load(path.join(here, '../template'), { vbcr: '\r', vbcrlf: '\r\n', application: stub, documents: stub, selection: stub, activedocument: stub, thisdocument: stub, msgbox: stub, inputbox: stub, nwatch: () => stub });
  fs.readFileSync(file, 'utf8').trim().split('\n').forEach((l, i) => {
    if (i % parts !== part) return;
    const c = JSON.parse(l);
    const a = mockDoc(c.before);
    W.readdoc(a);
    assert.ok(W.findregion(a));
    W.readentries(a); W.readcites(); W.takebase(true);
    W.unpackbase(W.packbase());
    const d = mockDoc(c.after);
    W.readdoc(d);
    assert.ok(W.findregion(d));
    W.readentries(d); W.readcites(); W.buildplan();
    const n = W.ned;
    assert.equal(n || W.nem ? W.applyedits(d) : 0, 0, `случай ${i}`);
    assert.deepEqual(d.lines(), c.text.filter((_, k) => !c.empties.includes(k)), `случай ${i}`);
    assert.equal(n, c.n, `случай ${i}`);
  });
}

if (process.env.CASES_PART) {
  check(process.env.CASES_FILE, ...process.env.CASES_PART.split('/').map(Number));
} else {
  test('все случаи движка дают в Word тот же текст', async () => {
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'nomerok-')), 'cases.jsonl');
    const env = { ...process.env, CASES: file };
    delete env.NODE_TEST_CONTEXT;
    spawnSync(process.execPath, ['--test', path.join(here, 'engine.test.mjs')], { env });
    delete env.CASES;
    assert.ok(fs.readFileSync(file, 'utf8').trim().split('\n').length > 300);
    const parts = Math.max(2, Math.min(6, os.cpus().length - 2));
    const bad = await Promise.all(Array.from({ length: parts }, (_, k) => new Promise((done) => {
      let out = '';
      const p = spawn(process.execPath, [self], { env: { ...env, CASES_FILE: file, CASES_PART: `${k}/${parts}` } });
      p.stderr.on('data', (x) => { out += x; });
      p.on('close', (code) => done(code ? out || `код ${code}` : ''));
    })));
    assert.equal(bad.join(''), '');
  });
}
