"""Пробный документ, который открывает установщик: панель «Номерка» в нём видна сразу.
python3 tools/make_start.py docs/install/start.docx"""
import io, re, sys, zipfile
from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.oxml.ns import qn

ROOT = Path(__file__).parent.parent
ID = re.search(r'<Id>(.+?)</Id>', (ROOT / 'tools/manifest.template.xml').read_text('utf-8')).group(1)
ns = {}
code = (ROOT / 'tools/make_samples.py').read_text('utf-8').split('\nmake(sys.argv')[0]
exec(compile(code, 'make_samples', 'exec'), ns)

doc = Document()
s = doc.sections[0]
s.page_width, s.page_height = Cm(21), Cm(29.7)
s.left_margin = s.right_margin = Cm(2.5)
for name in ('Normal', 'Heading 1'):
    st = doc.styles[name]
    st.font.name, st.font.size, st.font.color.rgb = 'Times New Roman', Pt(14), RGBColor(0, 0, 0)
    fonts = st.element.get_or_add_rPr().get_or_add_rFonts()
    for a in [a for a in fonts.attrib if 'heme' in a]:
        del fonts.attrib[a]
    for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
        fonts.set(qn(f'w:{a}'), 'Times New Roman')

doc.add_heading('Попробуйте «Номерок»', 1)
doc.add_paragraph('Удалите из списка внизу любой источник, например пятый. Через несколько секунд панель справа покажет, какие ссылки изменятся. Нажмите «Исправить» и посмотрите на номера в этом тексте.')
doc.add_paragraph('Если панели справа нет, нажмите «Номерок» на вкладке «Главная».')
doc.add_heading('Пример текста', 1)
for t in ('Первые наблюдения описаны в работах [1, 2], а затем подтверждены на большей выборке [3–7].',
          'Подробный разбор метода дан в [8, с. 45; 10, с. 7], его ограничения перечислены в [4, 5, 6].',
          'Этот показатель предложили измерять натощак [5]. Позднее порядок измерения уточнили [см. 9, с. 118].'):
    doc.add_paragraph(t)
doc.add_heading('Список литературы', 1)
ns['numbering'](doc)
for i in range(1, 11):
    pr = doc.add_paragraph(ns['source'](i))._p.get_or_add_pPr().get_or_add_numPr()
    pr.get_or_add_ilvl().val = 0
    pr.get_or_add_numId().val = 90
buf = io.BytesIO()
doc.save(buf)

WE = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{{5B0A3C1E-6E1B-4B7E-9C55-0D1E5A7A0001}}"><we:reference id="{ID}" version="1.0.0.0" store="developer" storeType="Registry"/><we:alternateReferences/><we:properties><we:property name="Office.AutoShowTaskpaneWithDocument" value="true"/></we:properties><we:bindings/><we:snapshot xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></we:webextension>'''
TP = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"><wetp:taskpane dockstate="right" visibility="1" width="350" row="4"><wetp:webextensionref xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></wetp:taskpane></wetp:taskpanes>'''
REL = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="webextension1.xml"/></Relationships>'''
TYPES = b'<Override PartName="/word/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/><Override PartName="/word/webextensions/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"/></Types>'
ROOTREL = b'<Relationship Id="rIdNomerok" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="word/webextensions/taskpanes.xml"/></Relationships>'
with zipfile.ZipFile(buf) as a, zipfile.ZipFile(sys.argv[1], 'w', zipfile.ZIP_DEFLATED) as b:
    for i in a.infolist():
        d = a.read(i)
        if i.filename == '[Content_Types].xml': d = d.replace(b'</Types>', TYPES)
        if i.filename == '_rels/.rels': d = d.replace(b'</Relationships>', ROOTREL)
        b.writestr(i, d)
    b.writestr('word/webextensions/taskpanes.xml', TP)
    b.writestr('word/webextensions/webextension1.xml', WE)
    b.writestr('word/webextensions/_rels/taskpanes.xml.rels', REL)
