// Подставляет адрес страницы в манифест и собирает установщики.
// node tools/build.mjs имя.github.io/nomerok
import { readFileSync, writeFileSync, chmodSync, mkdtempSync, copyFileSync, rmSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const host = (process.argv[2] || '').replace(/^https:\/\//, '').replace(/\/$/, '');
if (!/^[\w.-]+(\/[\w.-]+)*$/.test(host)) { console.error('Укажите адрес: node tools/build.mjs имя.github.io/nomerok'); process.exit(1); }

const root = new URL('..', import.meta.url);
const read = (p) => readFileSync(new URL(p, root), 'utf8');
const write = (p, s, mode) => { writeFileSync(new URL(p, root), s); if (mode) chmodSync(new URL(p, root), mode); };

const domain = host.split('/')[0];
const manifest = read('tools/manifest.template.xml')
  .replace('<AppDomain>https://HOST</AppDomain>', `<AppDomain>https://${domain}</AppDomain>`)
  .replaceAll('HOST', host);
const id = /<Id>(.+?)<\/Id>/.exec(manifest)[1];
write('docs/manifest.xml', manifest);

const fill = (p) => read(`tools/${p}`).replaceAll('{{HOST}}', host).replaceAll('{{ID}}', id).replace('{{MANIFEST}}', () => manifest.trim());
for (const f of ['install-mac.command', 'uninstall-mac.command']) write(`docs/install/${f}`, fill(f), 0o755);
// Файл для Windows несёт описание надстройки в себе: каждая строка начинается с «<», по этому знаку установщик их и находит
const lines = manifest.trim().replace(/\n\s+(?!<)(?=\S)/g, ' ').replace(/\n\s+/g, '\n');
if (lines.split('\n').some((l) => l[0] !== '<')) throw new Error('В манифесте есть строка, которая начинается не с «<»');
for (const f of ['install-windows.cmd', 'uninstall-windows.cmd']) {
  const s = fill(f).replace('{{MANIFEST_LINES}}', () => lines).replace(/\r?\n/g, '\r\n');
  write(`docs/install/${f}`, s);
  // Копия под рукой: её удобно переносить на флешке
  if (f === 'install-windows.cmd') write('Номерок для Windows.cmd', s);
}
// Версия в адресах файлов: Word не смешает старые файлы из кэша с новыми
const parts = ['docs/index.html', 'docs/app.js', 'docs/word.js', 'docs/engine.js', 'docs/style.css'];
const plain = (p) => read(p).replace(/\?v=[0-9a-f]+/g, '');
const v = createHash('sha256').update(parts.map(plain).join('\0')).digest('hex').slice(0, 8);
for (const p of parts.slice(0, 3)) write(p, plain(p).replace(/(["'])((?:\.\/)?(?:app|word|engine|style)\.(?:js|css))\1/g, `$1$2?v=${v}$1`));

// Для Mac – архив: в нём у файла сохраняется право на запуск
const pack = mkdtempSync(join(tmpdir(), 'nomerok-'));
copyFileSync(new URL('docs/install/install-mac.command', root), join(pack, 'Номерок.command'));
chmodSync(join(pack, 'Номерок.command'), 0o755);
const zip = fileURLToPath(new URL('docs/install/nomerok-mac.zip', root));
rmSync(zip, { force: true });
execFileSync('zip', ['-qX', zip, 'Номерок.command'], { cwd: pack });

console.log(`Готово: https://${host}/, номер надстройки ${id}`);
