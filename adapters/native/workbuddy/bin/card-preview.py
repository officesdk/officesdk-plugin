"""Read the bounded excerpt used by the local WorkBuddy file card."""
import base64
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation
import json
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

MAX_XML = 20 * 1024 * 1024
MAX_DECK = 160 * 1024 * 1024
REL_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


def xml(book, member):
    if book.getinfo(member).file_size > MAX_XML:
        raise ValueError('文档过大，无法生成摘要')
    raw = book.read(member)
    if b'<!DOCTYPE' in raw.upper():
        raise ValueError('不支持此 XML')
    return ET.fromstring(raw)


def part_targets(book, main):
    parent, name = posixpath.split(main)
    rels = xml(book, posixpath.join(parent, '_rels', name + '.rels'))
    return {r.get('Id'): posixpath.normpath(posixpath.join(parent, r.get('Target', ''))).lstrip('/')
            for r in rels if r.get('TargetMode') != 'External'}


def text_runs(node):
    return ''.join(t.text or '' for t in node.findall('.//{*}t')).strip()


def word(book):
    paragraphs = []
    for p in xml(book, 'word/document.xml').iterfind('.//{*}p'):
        value = text_runs(p)
        if value:
            paragraphs.append(value[:380])
        if len(paragraphs) == 3:
            break
    result = {'title': paragraphs[0] if paragraphs else '', 'lines': paragraphs[1:]}
    if 'docProps/app.xml' in book.namelist():
        value = xml(book, 'docProps/app.xml').findtext('{*}Pages', '')
        if value.isdigit() and int(value) > 0:
            result['pages'] = int(value)
    return result


def column(ref):
    letters = re.match(r'[A-Za-z]+', ref)
    value = 0
    for ch in letters.group().upper() if letters else '':
        value = value * 26 + ord(ch) - 64
    return value


def style_formats(book):
    if 'xl/styles.xml' not in book.namelist():
        return []
    styles = xml(book, 'xl/styles.xml')
    formats = {1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00',
               9: '0%', 10: '0.00%', 14: 'yyyy-mm-dd', 20: 'hh:mm', 21: 'hh:mm:ss'}
    for f in styles.findall('./{*}numFmts/{*}numFmt'):
        formats[int(f.get('numFmtId'))] = f.get('formatCode', '')
    return [formats.get(int(x.get('numFmtId', 0)), '') for x in styles.findall('./{*}cellXfs/{*}xf')]


def number_text(value, fmt, use_1904):
    if not fmt or not value:
        return value
    try:
        number = Decimal(value)
        if not number.is_finite() or abs(number.adjusted()) > 300:
            return value
        date_formats = {'yyyy-mm-dd': '%Y-%m-%d', 'yyyy/m/d': '%Y/%m/%d', 'yyyy/mm/dd': '%Y/%m/%d',
                        'hh:mm': '%H:%M', 'hh:mm:ss': '%H:%M:%S'}
        if fmt.lower() in date_formats:
            epoch = datetime(1904, 1, 1) if use_1904 else datetime(1899, 12, 30 if number >= 60 else 31)
            return (epoch + timedelta(days=float(number))).strftime(date_formats[fmt.lower()])
        match = re.fullmatch(r'(?:#,##)?0(?:[.](0{1,12}))?(%)?', fmt)
        if match:
            places = len(match[1] or '')
            grouped = ',' if ',' in fmt else ''
            return format(number * (100 if match[2] else 1), f'{grouped}.{places}f') + (match[2] or '')
    except (ValueError, OverflowError, InvalidOperation):
        pass
    return value


def cell_value(cell, strings, formats, use_1904):
    kind = cell.get('t')
    value = cell.findtext('{*}v', '')
    if kind == 'inlineStr':
        return text_runs(cell)
    if kind == 's':
        return strings[int(value)] if value.isdigit() and int(value) < len(strings) else ''
    if kind == 'b':
        return {'0': 'FALSE', '1': 'TRUE'}.get(value, value)
    index = int(cell.get('s', '0'))
    if kind in (None, 'n') and 0 <= index < len(formats):
        value = number_text(value, formats[index], use_1904)
    # Render cell results, not expressions. IF can intentionally return an empty
    # string for a row reserved for the next entry.
    return value


def missing_cache(book, checks):
    """Check only formula results seen in the live editor, including numeric zero."""
    pending = {}
    for name, address in checks:
        pending.setdefault(name, set()).add(address)
    main = 'xl/workbook.xml'
    targets = part_targets(book, main)
    for sheet in xml(book, main).findall('./{*}sheets/{*}sheet'):
        wanted = pending.get(sheet.get('name'))
        if not wanted:
            continue
        member = targets.get(sheet.get(REL_ID))
        if not member:
            return True
        for cell in xml(book, member).iterfind('./{*}sheetData/{*}row/{*}c'):
            address = cell.get('r')
            if address in wanted and cell.find('{*}f') is not None and cell.findtext('{*}v'):
                wanted.remove(address)
        if wanted:
            return True
        del pending[sheet.get('name')]
    return bool(pending)


def workbook(book):
    main = 'xl/workbook.xml'
    root = xml(book, main)
    sheets = root.findall('./{*}sheets/{*}sheet')
    props = root.find('{*}workbookPr')
    use_1904 = props is not None and props.get('date1904') in ('1', 'true')
    formats = style_formats(book)
    targets = part_targets(book, main)
    strings = []
    if 'xl/sharedStrings.xml' in book.namelist():
        strings = [text_runs(x) for x in xml(book, 'xl/sharedStrings.xml')]
    for sheet in sheets:
        if sheet.get('state', 'visible') != 'visible':
            continue
        member = targets.get(sheet.get(REL_ID))
        if not member or member not in book.namelist() or '/worksheets/' not in member:
            continue
        rows = []
        row_numbers = []
        left = None
        for row in xml(book, member).iterfind('./{*}sheetData/{*}row'):
            if row.get('hidden') in ('1', 'true'):
                continue
            cells = {}
            for cell in row.findall('{*}c'):
                value = cell_value(cell, strings, formats, use_1904)
                if value:
                    cells[column(cell.get('r', '')) or len(cells) + 1] = value[:120]
            if not cells:
                continue
            if left is None:
                left = min(cells)
            values = [cells.get(col, '') for col in range(left, left + 6)]
            if any(values):
                rows.append(values)
                row_numbers.append(int(row.get('r', len(rows))))
            if len(rows) == 12:
                break
        if rows:
            width = max(i + 1 for row in rows for i, v in enumerate(row) if v)
            return {'sheets': len(sheets), 'rows': [r[:width] for r in rows], 'rowNumbers': row_numbers, 'firstColumn': left}
    return {'sheets': len(sheets), 'rows': []}


def slide_images(book, order, root, slide_list, wanted):
    if sys.platform != "darwin":
        return {}
    if sum(e.file_size for e in book.infolist()) > MAX_DECK:
        return {}
    images = {}
    with tempfile.TemporaryDirectory(prefix='officesdk-slides-') as tmp:
        for index in wanted:
            slide_list[:] = [order[index]]
            sample = Path(tmp) / ('page-%d.pptx' % (index + 1))
            with zipfile.ZipFile(sample, 'w', zipfile.ZIP_DEFLATED, compresslevel=1) as out:
                for e in book.infolist():
                    if e.is_dir() or e.filename.lower().startswith('docprops/thumbnail.'):
                        continue
                    if e.filename == 'ppt/presentation.xml':
                        out.writestr(e.filename, ET.tostring(root, encoding='utf-8', xml_declaration=True))
                    else:
                        with book.open(e) as src, out.open(e.filename, 'w') as dest:
                            shutil.copyfileobj(src, dest, length=128 * 1024)
            try:
                subprocess.run(['/usr/bin/qlmanage', '-t', '-s', '384', '-o', tmp, str(sample)],
                               stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                               check=True, timeout=8)
                png = Path(str(sample) + '.png')
                if png.is_file() and png.stat().st_size <= 400_000:
                    images[index] = base64.b64encode(png.read_bytes()).decode()
            except (OSError, subprocess.SubprocessError):
                pass
            sample.unlink()
    return images


def presentation(book, visible):
    main = 'ppt/presentation.xml'
    root = xml(book, main)
    slides = root.find('{*}sldIdLst')
    order = list(slides) if slides is not None else []
    targets = part_targets(book, main)
    wanted = [i for i in range(min(3, len(order))) if visible is None or i in visible]
    labels = {}
    for i in wanted:
        target = targets.get(order[i].get(REL_ID))
        if target and target in book.namelist():
            labels[i] = next((t.text[:100] for t in xml(book, target).iterfind('.//{*}t') if t.text and t.text.strip()), '')
    images = slide_images(book, order, root, slides, wanted) if wanted else {}
    return {'pages': len(order), 'slides': [
        {'index': i, 'text': labels.get(i, ''), 'png': images.get(i, '')}
        for i in wanted]}


def word_thumbnail(file):
    if sys.platform != "darwin":
        return None
    with tempfile.TemporaryDirectory(prefix='officesdk-paper-') as folder:
        try:
            subprocess.run(['/usr/bin/qlmanage', '-t', '-s', '768', '-o', folder, str(file)],
                           timeout=8, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            png = Path(folder) / (file.name + '.png')
            if png.is_file() and png.stat().st_size <= 900_000:
                return base64.b64encode(png.read_bytes()).decode()
        except (OSError, subprocess.SubprocessError):
            pass


if __name__ == '__main__':
    file = Path(sys.argv[1])
    with zipfile.ZipFile(file) as book:
        kind = file.suffix.lower()
        if kind == '.xlsx' and sys.argv[2:3] == ['--missing-cache']:
            result = missing_cache(book, json.loads(sys.argv[3]))
        elif kind == '.pptx':
            result = presentation(book, json.loads(sys.argv[2]))
        else:
            result = word(book) if kind == '.docx' else workbook(book)
        if kind == '.docx':
            result['thumbnail'] = word_thumbnail(file)
        print(json.dumps(result, ensure_ascii=False))
