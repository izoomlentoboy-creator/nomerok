// Подставляет адрес страницы в манифест и собирает установщики.
// node tools/build.mjs имя.github.io/nomerok
import { readFileSync, writeFileSync, chmodSync } from 'node:fs';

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
for (const f of ['install-windows.cmd', 'uninstall-windows.cmd']) write(`docs/install/${f}`, fill(f).replace(/\r?\n/g, '\r\n'));
console.log(`Готово: https://${host}/, номер надстройки ${id}`);
