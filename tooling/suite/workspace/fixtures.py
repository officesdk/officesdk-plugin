"""Only synthetic files in the caller's new local directory."""
import sys
from pathlib import Path
from docx import Document
from openpyxl import Workbook, load_workbook
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

root = Path(sys.argv[1])
if sys.argv[2] == 'verify-dsh':
    import json
    import hashlib
    results = Path(sys.argv[3])
    batch = root / 'excel-only'
    assert Document(batch / 'Recap.docx').paragraphs[0].text == 'Total: 2000 USD'
    assert Presentation(batch / 'Review.pptx').slides[0].shapes[1].text == 'Total: 2000 USD'
    assert load_workbook(batch / 'Sales.xlsx')['Sales']['C2'].value == 2000
    assert Document(root / 'Live.docx').paragraphs[0].text == ''
    failed = json.loads((results / 'failure.json').read_text())['targets']
    assert Presentation(root / 'test/Review.pptx').slides[0].shapes[1].text == 'Net sales: 2000 USD'
    assert Document(failed[1]['original']['path']).paragraphs[0].text == ''
    assert Document(failed[1]['draft']['path']).paragraphs[0].text == 'User draft'
    assert Document(root / 'test/Recap.docx').paragraphs[0].text == 'Renew the pilot in May.'
    for entry in failed + json.loads((results / 'report.json').read_text())['targets']:
        for key in ('original', 'draft'):
            if key in entry:
                digest = hashlib.sha256(Path(entry[key]['path']).read_bytes()).hexdigest()
                assert digest == entry[key]['sha256']
    print('PASS reopened Excel, PPT, Word, unchanged source and recovery copies')
    sys.argv[2] = 'verify'
if sys.argv[2] == 'verify-excel':
    assert Document(root / 'test/Recap.docx').paragraphs[0].text == 'Total: 2000 USD'
    assert Presentation(root / 'test/Review.pptx').slides[0].shapes[1].text == 'Total: 2000 USD'
    assert load_workbook(root / 'test/Sales.xlsx')['Sales']['C2'].value == 2000
    sys.exit(0)
if sys.argv[2] == 'verify-failure':
    import json
    failed = json.loads((root / 'failure.json').read_text())['targets'][1]
    assert Document(failed['draft']['path']).paragraphs[0].text == 'User draft'
    assert Document(failed['original']['path']).paragraphs[0].text == 'Total: 2000 USD'
    assert Presentation(root / 'test/Review.pptx').slides[0].shapes[1].text == 'Net sales: 2000 USD'
    sys.exit(0)
if sys.argv[2] == 'verify':
    word = [p.text for p in Document(root / 'Recap.docx').paragraphs]
    ppt = [s.text for s in Presentation(root / 'Review.pptx').slides[0].shapes]
    assert word == ['Sales review — 2000 USD', 'Renew the pilot in June.'], word
    assert ppt == ['Sales review', 'Revenue: 2000 USD', 'Renew the pilot in June.'], ppt
    sys.exit(0)
book = Workbook()
sheet = book.active
sheet.title = 'Sales'
for row in [('Region', 'Revenue'), ('East', 1250.25), ('West', 749.75)]:
    sheet.append(row)
sheet.column_dimensions['A'].width = sheet.column_dimensions['B'].width = 18
variant = sys.argv[2] == 'create-secondary'
if variant:
    sheet['B2'] = 127.05
    sheet['B3'] = 201.1
book.save(root / 'Sales.xlsx')
doc = Document()
doc.add_paragraph('Send the invoice on Friday.' if variant else 'Renew the pilot in May.')
doc.save(root / 'Minutes.docx')
deck = Presentation()
slide = deck.slides.add_slide(deck.slide_layouts[6])
for y, text, size, color in [(1,'Sales review',38,'253759'),(2.6,'Pending',28,'145E58'),(4,'Action',24,'253759')]:
    p = slide.shapes.add_textbox(Inches(1),Inches(y),Inches(8),Inches(1)).text_frame.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = RGBColor.from_string(color)
deck.save(root / 'Review.pptx')
