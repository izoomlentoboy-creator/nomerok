"""Собирает «Номерок.dotm» – шаблон Word с макросами – из исходников папки template.
python3 tools/make_template.py [папка исходников] [куда записать] [ещё модули…]

Проект VBA пишется по открытому описанию Microsoft (MS-OVBA, MS-CFB): только исходный текст,
Word сам переводит его в код при первом запуске."""
import re, struct, sys, zipfile
from pathlib import Path

ROOT = Path(__file__).parent.parent
SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / 'template'
OUT = Path(sys.argv[2]) if len(sys.argv) > 2 else ROOT / 'docs/install/Nomerok.dotm'
PROJECT = 'Nomerok'
GUID = '{6E0C3F52-9D0B-4C0E-A2B5-3B1C5D8E7F10}'


# ---------- Текст программы ----------

def ascii_source(text, name):
    """Русские строки превращает в U("0423…"): так они не зависят от языка Windows. Комментарии отбрасывает."""
    out = []
    for no, line in enumerate(text.replace('\r\n', '\n').split('\n'), 1):
        res, i, comment = '', 0, False
        while i < len(line):
            c = line[i]
            if c == '"':
                j = i + 1
                while True:
                    j = line.index('"', j)
                    if line[j + 1:j + 2] == '"': j += 2; continue
                    break
                lit = line[i + 1:j].replace('""', '"')
                res += line[i:j + 1] if lit.isascii() else 'U("' + ''.join(f'{ord(x):04X}' for x in lit) + '")'
                i = j + 1
            elif c == "'":
                break
            else:
                res += c; i += 1
        if not res.isascii(): raise SystemExit(f'{name}:{no}: русские буквы вне строки')
        if len(res) > 1000: raise SystemExit(f'{name}:{no}: слишком длинная строка ({len(res)})')
        if res.strip() or not line.strip(): out.append(res.rstrip())
    return re.sub(r'\n{3,}', '\n\n', '\n'.join(out)).replace('\n', '\r\n')


def compress(data):
    out = bytearray(b'\x01')
    for base in range(0, len(data), 4096):
        chunk = data[base:base + 4096]
        body, pos, table = bytearray(), 0, {}
        while pos < len(chunk):
            flag, unit = 0, bytearray()
            for bit in range(8):
                if pos >= len(chunk): break
                bits = 4
                while (1 << bits) < pos: bits += 1
                longest = (0xFFFF >> bits) + 3
                best, where = 0, 0
                for cand in reversed(table.get(chunk[pos:pos + 3], [])[-32:]):
                    n = 0
                    while n < longest and pos + n < len(chunk) and chunk[cand + n] == chunk[pos + n]: n += 1
                    if n > best: best, where = n, pos - cand
                step = best if best >= 3 else 1
                if best >= 3:
                    flag |= 1 << bit
                    unit += struct.pack('<H', ((where - 1) << (16 - bits)) | (best - 3))
                else:
                    unit.append(chunk[pos])
                for k in range(pos, pos + step): table.setdefault(chunk[k:k + 3], []).append(k)
                pos += step
            body.append(flag); body += unit
        if len(body) < 4096 or len(chunk) < 4096:
            out += struct.pack('<H', 0xB000 | (len(body) - 1)) + body
        else:
            out += struct.pack('<H', 0x3FFF) + chunk
    return bytes(out)


def decompress(data):
    out, p = bytearray(), 1
    while p < len(data):
        head, = struct.unpack_from('<H', data, p)
        end, start = p + (head & 0xFFF) + 3, len(out)
        p += 2
        if not head & 0x8000: out += data[p:p + 4096]; p = end; continue
        while p < end:
            flag = data[p]; p += 1
            for bit in range(8):
                if p >= end: break
                if flag >> bit & 1:
                    tok, = struct.unpack_from('<H', data, p); p += 2
                    bits = 4
                    while (1 << bits) < len(out) - start: bits += 1
                    n, off = (tok & (0xFFFF >> bits)) + 3, (tok >> (16 - bits)) + 1
                    for _ in range(n): out.append(out[-off])
                else: out.append(data[p]); p += 1
    return bytes(out)


# ---------- Проект VBA ----------

def rec(id_, data=b''): return struct.pack('<HI', id_, len(data)) + data
def both(id_, id2, s): return rec(id_, s.encode('ascii')) + rec(id2, s.encode('utf-16-le'))


def dir_stream(mods):
    d = rec(0x01, struct.pack('<I', 1)) + rec(0x02, struct.pack('<I', 0x409)) + rec(0x14, struct.pack('<I', 0x409))
    d += rec(0x03, struct.pack('<H', 1252)) + rec(0x04, PROJECT.encode()) + both(0x05, 0x40, '')
    d += rec(0x06) + rec(0x3D) + rec(0x07, bytes(4)) + rec(0x08, bytes(4))
    d += struct.pack('<HIIH', 0x09, 4, 1, 1) + both(0x0C, 0x3C, '')
    lib = rb'*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation'
    d += both(0x16, 0x3E, 'stdole') + rec(0x0D, struct.pack('<I', len(lib)) + lib + bytes(6))
    d += rec(0x0F, struct.pack('<H', len(mods))) + rec(0x13, b'\xff\xff')
    for name, kind, _ in mods:
        d += both(0x19, 0x47, name) + both(0x1A, 0x32, name) + both(0x1C, 0x48, '')
        d += rec(0x31, bytes(4)) + rec(0x1E, bytes(4)) + rec(0x2C, b'\xff\xff')
        d += rec(0x21 if kind == 'Module' else 0x22) + rec(0x2B)
    return d + rec(0x10)


def secret(data, seed):
    """Поля защиты проекта: пустой пароль, просмотр разрешён."""
    key = sum(GUID.encode()) & 0xFF
    out = [seed, seed ^ 2, seed ^ key]
    prev, e1, e2 = key, seed ^ key, seed ^ 2
    for b in bytes([7] * ((seed & 6) // 2)) + struct.pack('<I', len(data)) + data:
        x = b ^ ((e2 + prev) & 0xFF)
        out.append(x)
        e2, e1, prev = e1, x, b
    return ''.join(f'{x:02X}' for x in out)


def vba_project(mods):
    lines = [f'ID="{GUID}"'] + [f'{k}={n}' + ('/&H00000000' if k == 'Document' else '') for n, k, _ in mods]
    lines += [f'Name="{PROJECT}"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
              f'CMG="{secret(bytes(4), 0x12)}"', f'DPB="{secret(bytes(1), 0x24)}"', f'GC="{secret(b"\xff", 0x36)}"', '',
              '[Host Extender Info]', '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000', '',
              '[Workspace]'] + [f'{n}=0, 0, 0, 0, C' for n, _, _ in mods] + ['']
    names = b''.join(n.encode() + b'\0' + n.encode('utf-16-le') + b'\0\0' for n, _, _ in mods) + b'\0\0'
    streams = {n: compress(s.encode('ascii')) for n, _, s in mods}
    for n, _, s in mods: assert decompress(streams[n]) == s.encode('ascii'), n
    return compound({'VBA': {'dir': compress(dir_stream(mods)), '_VBA_PROJECT': bytes.fromhex('CC61FFFF000000'), **streams},
                     'PROJECT': '\r\n'.join(lines).encode('ascii'), 'PROJECTwm': names})


# ---------- Составной файл (MS-CFB, секторы по 512 байт) ----------

def compound(tree):
    END, FREE, FATSECT, NONE = 0xFFFFFFFE, 0xFFFFFFFF, 0xFFFFFFFD, 0xFFFFFFFF
    entries = []  # [имя, тип, левый, правый, ребёнок, начало, размер, данные]

    def add(name, kind, data=b''):
        entries.append([name, kind, NONE, NONE, NONE, 0, len(data), data])
        return len(entries) - 1

    def link(ids):
        if not ids: return NONE
        m = len(ids) // 2
        entries[ids[m]][2], entries[ids[m]][3] = link(ids[:m]), link(ids[m + 1:])
        return ids[m]

    def fill(parent, items):
        ids = []
        for name, value in items.items():
            i = add(name, 1 if isinstance(value, dict) else 2, b'' if isinstance(value, dict) else value)
            if isinstance(value, dict): fill(i, value)
            ids.append(i)
        ids.sort(key=lambda i: (len(entries[i][0]), entries[i][0].upper()))
        entries[parent][4] = link(ids)

    fill(add('Root Entry', 5), tree)
    sectors, fat, mini, minifat = [], [], bytearray(), []

    def put(data):
        if not data: return END
        first = len(sectors)
        parts = [data[i:i + 512].ljust(512, b'\0') for i in range(0, len(data), 512)]
        for k, part in enumerate(parts):
            sectors.append(part)
            fat.append(first + k + 1 if k + 1 < len(parts) else END)
        return first

    for e in entries:
        if e[1] != 2: continue
        if len(e[7]) >= 4096: e[5] = put(e[7]); continue
        if not e[7]: e[5] = END; continue
        first, n = len(minifat), (len(e[7]) + 63) // 64
        minifat += [first + k + 1 for k in range(n - 1)] + [END]
        mini += e[7].ljust(n * 64, b'\0')
        e[5] = first
    entries[0][5], entries[0][6] = put(bytes(mini)), len(mini)
    minis = struct.pack(f'<{len(minifat)}I', *minifat)
    minis += b'\xff' * (-len(minis) % 512)
    mini_at = put(minis)
    table = b''
    for name, kind, left, right, child, start, size, _ in entries:
        n = name.encode('utf-16-le') + b'\0\0'
        table += n.ljust(64, b'\0') + struct.pack('<HBBIII', len(n), kind, 1, left, right, child) + bytes(36) + struct.pack('<IQ', start if kind != 1 else 0, size)
    empty = bytes(66) + b'\0\0' + struct.pack('<III', NONE, NONE, NONE) + bytes(48)
    while len(table) % 512: table += empty
    dir_at = put(table)
    n = 1
    while n * 128 < len(sectors) + n: n += 1
    assert n <= 109
    fat_at = len(sectors)
    fat += [FATSECT] * n
    fat += [FREE] * (n * 128 - len(fat))
    head = bytes.fromhex('D0CF11E0A1B11AE1') + bytes(16) + struct.pack('<HHHHH', 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
    head += struct.pack('<IIIIIIIII', 0, n, dir_at, 0, 4096, mini_at, len(minis) // 512, END, 0)
    head += struct.pack('<109I', *([fat_at + k for k in range(n)] + [FREE] * (109 - n)))
    return head + b''.join(sectors) + struct.pack(f'<{len(fat)}I', *fat)


# ---------- Сам шаблон ----------

ATTR = {
    'Document': 'Attribute VB_Name = "{n}"\r\nAttribute VB_Base = "0{{00020906-0000-0000-C000-000000000046}}"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\nAttribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n',
    'Class': 'Attribute VB_Name = "{n}"\r\nAttribute VB_Base = "0{{FCFB3D2A-A0FA-1068-A738-08002B3371B5}}"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\nAttribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = False\r\n',
    'Module': 'Attribute VB_Name = "{n}"\r\n',
}
DOC = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
       '<w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>')
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def rels(items):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + ''.join(f'<Relationship Id="{i}" Type="{t}" Target="{g}"/>' for i, t, g in items) + '</Relationships>')


def main():
    mods = [('ThisDocument', 'Document', ATTR['Document'].format(n='ThisDocument'))]
    for f in sorted([*SRC.glob('*.bas'), *SRC.glob('*.cls'), *(Path(x) for x in sys.argv[3:])]):
        kind = 'Class' if f.suffix == '.cls' else 'Module'
        mods.append((f.stem, kind, ATTR[kind].format(n=f.stem) + ascii_source(f.read_text('utf-8'), f.name)))
    images = sorted(SRC.glob('*.png'))
    files = {
        '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.ms-word.template.macroEnabledTemplate.main+xml"/></Types>',
        '_rels/.rels': rels([('rId1', REL + '/officeDocument', 'word/document.xml'),
                             ('rId2', 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility', 'customUI/customUI14.xml')]),
        'word/document.xml': DOC,
        'word/_rels/document.xml.rels': rels([('rId1', 'http://schemas.microsoft.com/office/2006/relationships/vbaProject', 'vbaProject.bin')]),
        'word/vbaProject.bin': vba_project(mods),
        'customUI/customUI14.xml': (SRC / 'ribbon.xml').read_text('utf-8'),
    }
    if images:
        files['customUI/_rels/customUI14.xml.rels'] = rels([(f.stem, REL + '/image', f'images/{f.name}') for f in images])
        for f in images: files[f'customUI/images/{f.name}'] = f.read_bytes()
    OUT.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), data, zipfile.ZIP_DEFLATED)
    print(f'{OUT.name}: {OUT.stat().st_size} байт, модулей {len(mods)}')


main()
