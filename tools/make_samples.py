"""Два учебных документа со 120 условными источниками: с автонумерацией и с номерами, набранными вручную."""
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

NAMES = 'Абрамов Беляев Власова Громов Дёмина Егоров Жданов Зимин Ильина Карпов Лосев Маслова Носов Орлова Павлов Рыбина Смирнов Титов Уваров Фомина'.split()
TOPICS = 'нагрузка давление дыхание кровоток питание движение сон возраст обмен рост осанка зрение слух'.split()


def source(i):
    return (f"{NAMES[i % 20]} А. {'БВГДЕЖЗ'[i % 7]}. Условный источник {i}: {TOPICS[i % 13]} и {TOPICS[(i * 5 + 3) % 13]}"
            f" // Тестовый журнал. – {1990 + i % 34}. – №\u00a0{1 + i % 12}. – С.\u00a0{10 + i}–{18 + i}.")


BODY = [
    'Первые наблюдения описаны ещё в работах [1, 2], а затем подтверждены на большей выборке [3–7].',
    'Подробный разбор метода дан в [8, с. 45; 15, с. 7], его ограничения перечислены в [4, 5, 6].',
    'Впервые этот показатель предложили измерять натощак [5]. Позднее порядок измерения уточнили [см. 12, с. 118].',
    'Медиана возраста составила 45 [38; 52] лет, доля мужчин – 48%.',
    'Данные последних лет [101–104, 110] расходятся с более ранними [17, 23, 31].',
]
for k in range(60):
    a = 9 + (k * 6) % 104
    BODY.append(f'Абзац {k + 1} учебного текста опирается на несколько работ: [{a}, {a + 2}], обзор [{a + 3}–{a + 5}] и отдельное сообщение [{a + 1}].')
BODY.append('Итоговая оценка совпадает с выводами [118, 119] и [120].')


def numbering(doc):
    """Простой нумерованный список «1.» без отступов стиля."""
    part = doc.part.numbering_part.element
    abstract = OxmlElement('w:abstractNum')
    abstract.set(qn('w:abstractNumId'), '90')
    lvl = OxmlElement('w:lvl')
    lvl.set(qn('w:ilvl'), '0')
    for tag, val in (('start', '1'), ('numFmt', 'decimal'), ('lvlText', '%1.'), ('lvlJc', 'left')):
        el = OxmlElement(f'w:{tag}')
        el.set(qn('w:val'), val)
        lvl.append(el)
    abstract.append(lvl)
    part.insert(0, abstract)
    num = OxmlElement('w:num')
    num.set(qn('w:numId'), '90')
    ref = OxmlElement('w:abstractNumId')
    ref.set(qn('w:val'), '90')
    num.append(ref)
    part.append(num)


def make(path, auto):
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Cm(3), Cm(1.5), Cm(2), Cm(2)
    for name in ('Normal', 'Heading 1'):
        st = doc.styles[name]
        st.font.name = 'Times New Roman'
        st.font.size = Pt(14)
        st.font.color.rgb = RGBColor(0, 0, 0)
        fonts = st.element.get_or_add_rPr().get_or_add_rFonts()
        for a in list(fonts.attrib):
            if 'Theme' in a or 'theme' in a:
                del fonts.attrib[a]
        for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
            fonts.set(qn(f'w:{a}'), 'Times New Roman')
        st.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        st.paragraph_format.space_before = st.paragraph_format.space_after = Pt(0)
    doc.styles['Heading 1'].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.styles['Heading 1'].paragraph_format.space_after = Pt(12)

    def para(text):
        p = doc.add_paragraph(text)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Cm(1.25)
        return p

    doc.add_heading('Обзор литературы', 1)
    for t in BODY:
        para(t)
    h = doc.add_heading('Список литературы', 1)
    h.paragraph_format.page_break_before = True
    if auto:
        numbering(doc)
    for i in range(1, 121):
        p = para(source(i) if auto else f'{i}. {source(i)}')
        if auto:
            pr = p._p.get_or_add_pPr().get_or_add_numPr()
            pr.get_or_add_ilvl().val = 0
            pr.get_or_add_numId().val = 90
    doc.save(path)


make(sys.argv[1] + '/Пример, номера ставит Word.docx', True)
make(sys.argv[1] + '/Пример, номера набраны вручную.docx', False)
