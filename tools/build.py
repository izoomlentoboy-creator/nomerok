"""Собирает шаблон, установщики, архивы для страницы и папку для флешки: python3 tools/build.py"""
import shutil, subprocess, sys, zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / 'docs/install'
subprocess.run([sys.executable, ROOT / 'tools/make_template.py'], check=True)
dotm = (OUT / 'Nomerok.dotm').read_bytes()


def tool(name):
    text = (ROOT / 'tools' / name).read_text('utf-8')
    return (text.replace('\n', '\r\n') if name.endswith('.cmd') else text).encode('utf-8')


def pack(path, folder, files):
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            item = zipfile.ZipInfo(f'{folder}/{name}', (2026, 1, 1, 0, 0, 0))
            item.create_system = 3  # право на запуск для Mac
            item.external_attr = (0o755 if name.endswith('.command') else 0o644) << 16
            z.writestr(item, data, zipfile.ZIP_DEFLATED)


win = {'УСТАНОВИТЬ.cmd': tool('install-windows.cmd'), 'Nomerok.dotm': dotm}
pack(OUT / 'nomerok-windows.zip', 'Номерок для Windows', win)
pack(OUT / 'nomerok-mac.zip', 'Номерок для Mac', {'Установить.command': tool('install-mac.command'), 'Nomerok.dotm': dotm})
for name in ('uninstall-windows.cmd', 'uninstall-mac.command'):
    (OUT / name).write_bytes(tool(name))
    (OUT / name).chmod(0o755)

stick = ROOT / 'Номерок для Windows'
shutil.rmtree(stick, ignore_errors=True)
stick.mkdir()
for name, data in win.items(): (stick / name).write_bytes(data)
print('Готово:', ', '.join(sorted(p.name for p in OUT.iterdir())), '| для флешки:', stick.name)
