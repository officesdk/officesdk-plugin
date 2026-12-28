"""Layout evidence from a private editor view or a standalone export."""
from collections import Counter, defaultdict
import json
import re
import sys

from package_check import MIB, NS, W, digest, require, tag


def compact(s):
    return ''.join(s.split())


def editor_render(a, candidate):
    """Ask the DSH host for a read-only Kit render, only after the package safety pass."""
    if a.blocked or a.unsafe:
        a.report['render'] = {'status': 'blocked'}
        return
    coverage = a.report['coverage']
    expected = (coverage.get('powerpoint', {}).get('slides') if a.kind == 'pptx' else
                coverage.get('excel', {}).get('sheets') if a.kind == 'xlsx' else None)
    if candidate is not None:
        # In the private subprocess directory only. Never expose a path to the renderer.
        with candidate.open('xb') as f:
            f.write(a.data)
    token = digest(a.data)
    print(json.dumps(dict(nativePreview=token, format=a.kind, expected=expected)), flush=True)
    result = json.loads(sys.stdin.buffer.readline(2*MIB))
    require(isinstance(result, dict) and result.get('sha256') == token, '预览与文件版本不一致。')
    pages = result.get('pages')
    require(isinstance(pages, list) and 0 < len(pages) <= 200 and
            (expected is None or len(pages) == expected), '预览页数不完整。')
    for item in pages:
        require(isinstance(item, dict) and isinstance(item.get('text'), str) and
                isinstance(item.get('blank'), bool) and
                bool(re.fullmatch('[0-9a-f]{64}', str(item.get('frame')))), '版面依据不完整。')
    a.pages = [(compact(p['text']), p['blank']) for p in pages]
    evidence = pages
    if a.kind == 'pptx':
        from slides import check_native_layout
        check_native_layout(a, pages)
        # Two font instances can draw the same SVG with slightly different
        # ascent/descent. Check ink against the boxes and occlusions every time,
        # compare the actual SVG, measured runs and matched boxes on readback.
        # The delivery policy also compares every finding and the file digest.
        evidence = dict(pages=[dict(frame=p['frame'], blank=p['blank'], text=p['text'],
                                    runs=[mark[0] for mark in p.get('ink', [])]) for p in pages],
                        contained=sorted(a.verified_ink))
    a.report['render'] = dict(status='rendered', engine='OfficeSDK', pages=len(pages),
                              frameSha256=digest(json.dumps(evidence, sort_keys=True).encode()),
                              blankPages=[i for i, (_, blank) in enumerate(a.pages, 1) if blank])
    if a.kind == 'xlsx':
        a.report['render']['sheetPreviews'] = [page['frame'] for page in pages]
    if a.kind == 'pptx':
        for i in a.report['render']['blankPages']:
            a.add('ppt.blankPage', 'warning', {'slide': i}, '在画布上只检测到背景',
                  '请核对是否需要保留这张空白幻灯片。', 'visual')


def attr(node, path, name='val', default=''):
    child = node.find(path, NS)
    return default if child is None else child.get(tag(W, name), default)


def words(node):
    return ''.join(t.text or '' for t in node.iter(tag(W, 't'))).strip()


def word(a):
    body = a.root.find('w:body', NS)
    paragraphs = body.findall('w:p', NS)
    tables = body.findall('w:tbl', NS)
    if len(paragraphs) + len(tables) > 10000:
        a.note('正文块超过 10000，已跳过 Word 版式分析。')
        return
    if not a.pages:
        a.note('页码和实际跨页情况需要 --render。')
    for i, (_, empty) in enumerate(a.pages, 1):
        if empty:
            a.add('word.blankPage', 'warning', {'page': i}, '导出页未检测到文字、图像或矢量图形',
                  '核对是否需要空白页，检查分节与分页符。', 'visual')

    def page_of(value):
        key = compact(value)
        if not key:
            return None
        hits = [i for i, (page, _) in enumerate(a.pages, 1) if key in page]
        return hits[0] if len(hits) == 1 else None

    styles = {}
    for (owner, _), (part, typ) in a.targets.items():
        if owner == a.main and typ.endswith('/styles') and part in a.xml:
            styles = {s.get(tag(W, 'styleId')): s for s in a.xml[part].findall('w:style', NS)}
    groups = defaultdict(list)
    previous_break = False
    runs = []
    for index, p in enumerate(paragraphs, 1):
        text = words(p)
        page = page_of(text)
        loc = dict(paragraph=index, page=page)
        style = attr(p, 'w:pPr/w:pStyle', default='Normal')
        if styles and style not in styles and p.find('w:pPr/w:pStyle', NS) is not None:
            a.add('word.missingStyle', 'error', loc, dict(style=style), '恢复已引用的段落样式。')
        has_break = p.find('.//w:br[@w:type="page"]', NS) is not None
        if previous_break and has_break and not text:
            a.add('word.pageBreaks', 'warning', loc, '相邻正文段含手动分页符，后段无文字',
                  '核对空页是否有意保留，再调整分页。', 'visual')
        previous_break = has_break
        if not text:
            continue
        heading = bool(re.match(r'^(Heading|标题)\s*\d+$', style, re.I))
        st = styles.get(style)
        if st is not None and attr(st, 'w:pPr/w:outlineLvl') in list('012345678'):
            heading = True
        runs.append((heading, loc, text, p))
        sizes = {attr(r, 'w:rPr/w:sz') for r in p.findall('w:r', NS) if words(r)}
        if len(sizes) == 1 and next(iter(sizes)).isdigit():
            groups[style].append((int(next(iter(sizes))), loc))
    for (heading, loc, text, _), (_, nxt, _, _) in zip(runs, runs[1:]):
        page = loc['page']
        if heading and page and nxt['page'] and nxt['page'] > page:
            if a.pages[page-1][0].endswith(compact(text)):
                a.add('word.orphanHeading', 'warning', loc, dict(nextPage=nxt['page']),
                      '检查标题与首段之间的分页符，考虑设置与下段同页。', 'visual')
    for style, records in groups.items():
        common, count = Counter(n for n, _ in records).most_common(1)[0]
        if count >= 3 and count >= len(records)*0.7:
            for size, loc in records:
                if abs(size-common) >= 4:
                    a.add('word.styleOutlier', 'warning', loc, dict(style=style, pt=size/2,
                          majorityPt=common/2, sample=len(records)), '确认字号差异是否为刻意强调。', 'visual')
    sections = body.findall('.//w:sectPr', NS)
    width = None
    if len(sections) == 1:
        section = sections[0]
        if section.find('w:pgSz', NS) is not None and section.find('w:pgMar', NS) is not None:
            width = int(attr(section, 'w:pgSz', 'w')) - sum(
                int(attr(section, 'w:pgMar', side, '0')) for side in ['left', 'right', 'gutter'])
    else:
        a.note('多节或缺少纸张参数，未推断统一版心。')
    for i, table in enumerate(tables, 1):
        grid = sum(int(c.get(tag(W, 'w'), '0')) for c in table.findall('w:tblGrid/w:gridCol', NS))
        rows = table.findall('w:tr', NS)
        row_starts = [page_of(words(row)[:28]) for row in rows]
        if width and grid > width + 10:
            a.add('word.tableOverflow', 'warning', dict(table=i, page=row_starts[0] if rows else None),
                  dict(gridTwips=grid, availableTwips=width), '检查表格自动调整、列宽和页边距。', 'visual')
        for j, row in enumerate(rows, 1):
            text = words(row)
            first, last = row_starts[j-1], page_of(text[-28:])
            loc = dict(table=i, row=j, page=first)
            if not first and 1 < j < len(rows) and row_starts[j-2] and row_starts[j-2] == row_starts[j]:
                loc.update(page=row_starts[j], pageSource='adjacent-rows')
            if first and last and last > first:
                a.add('word.splitRow', 'warning', loc, dict(startPage=first, endPage=last),
                      '检查行跨页情况。短行可禁用跨页断行，长行考虑拆分。', 'visual')
            heights = row.findall('w:trPr/w:trHeight', NS)
            if len(heights) == 1 and heights[0].get(tag(W, 'hRule')) == 'exact' and text:
                h = heights[0]
                pts = int(h.get(tag(W, 'val'), '0')) / 20
                sizes = [int(n.get(tag(W, 'val'))) / 2 for n in row.findall('.//w:rPr/w:sz', NS)
                         if n.get(tag(W, 'val'), '').isdigit()]
                if sizes and pts < max(sizes):
                    a.add('word.fixedRow', 'warning', loc, dict(heightPt=pts, fontPt=max(sizes)),
                          '将固定行高改成最小值，让文字随内容展开。', 'visual',
                          ('row-minimum', a.main, lambda node=h: node.set(tag(W, 'hRule'), 'atLeast')))
    for i, ext in enumerate(body.findall('.//{*}inline/{*}extent'), 1):
        size = int(ext.get('cx', '0')) / 635
        if width and size > width:
            a.add('word.imageOverflow', 'warning', dict(image=i, page=None),
                  dict(widthTwips=size, availableTwips=width), '等比缩小图片或检查页面方向。', 'visual')
    a.report['coverage']['word'] = dict(bodyParagraphs=len(paragraphs), tables=len(tables),
                                        locatedParagraphs=sum(bool(x[1]['page']) for x in runs))
