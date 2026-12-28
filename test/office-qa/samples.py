"""Create actual editable business files. No customer data or network calls."""
from pathlib import Path
import sys

import docx
from docx.shared import Pt, Inches
from docx.enum.table import WD_ROW_HEIGHT_RULE
import xlsxwriter
from pptx import Presentation
from pptx.util import Pt as SlidePt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR

ROOT = Path(sys.argv[1])
ROOT.mkdir(exist_ok=True, parents=True)


def word(name, bad):
    doc = docx.Document()
    doc.add_heading('Harbor Coffee  /  Week 18', 0)
    doc.add_heading('01    Opening checklist', level=1)
    for idx, text in enumerate(['Check the team schedule before opening.',
                               'Prepare twenty tasting cups for the morning session.',
                               'Record the first espresso extraction time.',
                               'Confirm the delivery window with the roaster.']):
        doc.add_paragraph().add_run(text).font.size = Pt(18 if bad and idx == 2 else 11)
    table = doc.add_table(rows=3, cols=2)
    table.style = 'Table Grid'
    table.autofit = False
    for col in table.columns:
        col.width = Inches(3.6 if bad else 2.8)
    for i, values in enumerate([('Shift', 'Lead'), ('Morning', 'Alex'), ('Afternoon', 'Sam')]):
        row = table.rows[i]
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        row.height = Pt(6 if bad and i == 1 else 28)
        for cell, value in zip(row.cells, values):
            cell.width = table.columns[0].width
            r = cell.paragraphs[0].add_run(value)
            r.font.size = Pt(12)
            r.bold = i == 0
    if bad:
        doc.add_page_break()
        doc.add_page_break()
        t = doc.add_table(rows=1, cols=1)
        t.style = 'Table Grid'
        cell = t.cell(0, 0)
        for n in range(76):
            p = cell.add_paragraph() if n else cell.paragraphs[0]
            p.add_run(f'Check {n+1:02}: record the status of batch {n+1:02}.').font.size = Pt(11)
    doc.save(ROOT / (name + '.docx'))


def excel(name, bad):
    book = xlsxwriter.Workbook(ROOT / (name + '.xlsx'))
    sales = book.add_worksheet('Sales')
    price = book.add_worksheet('Prices')
    title = book.add_format(dict(bold=True, font_color='white', bg_color='#0C5755'))
    money = book.add_format(dict(num_format='#,##0.00'))
    for ws in [sales, price]:
        ws.set_column(0, 0, 26)
        ws.set_column(1, 3, 16)
        ws.set_default_row(22)
        ws.hide_gridlines(2)
    price.write_row(0, 0, ['Product', 'Unit price'], title)
    price.write_row(1, 0, ['Espresso', 3])
    price.write_row(2, 0, ['Flat white', 5])
    sales.write_row(0, 0, ['Product', 'Cups', 'Price', 'Sales'], title)
    for row, (product, units, unit) in enumerate([('Espresso', 24, 3), ('Flat white', 36, 5)], 2):
        sales.write_row(row-1, 0, [product, units])
        sales.write_formula('C'+str(row), f"='Prices'!B{row}", money, unit)
        sales.write_formula('D'+str(row), f'=B{row}*C{row}', money, units*unit)
    sales.write('A4', 'Total', title)
    sales.write_formula('D4', '=SUM(D2:D3)', money, 999 if bad else 252)
    if bad:
        sales.write('A6', 'Refund ratio')
        sales.write_formula('D6', '=B2/0', money, '#DIV/0!')
        sales.write('A7', 'Previous week')
        sales.write_formula('D7', '=#REF!+1', money, '#REF!')
        sales.write('A8', 'Discount')
        sales.write_formula('D8', '=D4*0.1', money, '')
    book.close()


def slides(name, bad):
    deck = Presentation()
    deck.slide_width = SlidePt(960)
    deck.slide_height = SlidePt(540)
    slide = deck.slides.add_slide(deck.slide_layouts[6])

    def box(label, value, x, y, w, h, size, color='143633', fill='E7F3EF'):
        shape = slide.shapes.add_textbox(*(SlidePt(n) for n in (x, y, w, h)))
        shape.name = label
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill)
        tf = shape.text_frame
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = SlidePt(12)
        tf.margin_top = tf.margin_bottom = SlidePt(4)
        run = tf.paragraphs[0].add_run()
        run.text = value
        run.font.name = 'Arial'
        run.font.size = SlidePt(size)
        run.font.color.rgb = RGBColor.from_string(color)
    box('Headline', 'Harbor Coffee   /   Week 18', 48, 40, 864, 80, 32, 'FFFFFF', '123F3A')
    box('Morning', '24 espresso orders', 48, 152, 410, 88, 22)
    box('Afternoon', '36 flat white orders', 420 if bad else 502, 152, 410, 88, 22)
    box('Revenue', 'Total sales   $252', 51 if bad else 48, 264, 410, 88,
        9 if bad else 22, 'CEDAD7' if bad else '143633')
    box('Next', 'Next tasting session on Friday morning', 502, 264, 410, 22 if bad else 88, 24)
    box('Footer', 'Operations review', 785 if bad else 620, 420, 292, 62, 18)
    deck.save(ROOT / (name + '.pptx'))


for fn in (word, excel, slides):
    fn('clean', False)
    fn('issues', True)
