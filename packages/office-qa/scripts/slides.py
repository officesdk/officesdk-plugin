"""Flat DrawingML geometry. Report visual intent as a hypothesis."""
from collections import Counter
import math
import re
import unicodedata

from package_check import NS, P, digest, require, tag

EMU = 12700


def luminance(rgb):
    channels = [int(rgb[i:i+2], 16) / 255 for i in (0, 2, 4)]
    return sum(weight * (v / 12.92 if v <= .04045 else ((v+.055)/1.055)**2.4)
               for weight, v in zip((.2126, .7152, .0722), channels))


def rgb(node, path):
    n = node.find(path + '/a:solidFill/a:srgbClr', NS)
    if n is not None and len(n) == 0 and re.fullmatch('[a-fA-F0-9]{6}', n.get('val', '')):
        return n.get('val')


def inherited_size(a, part, shape, body, paragraph):
    """Follow explicit DrawingML defaults. Placeholder inheritance needs its own layout match."""
    style = paragraph.find('a:pPr/a:defRPr', NS)
    if style is not None and style.get('sz'):
        return style.get('sz')
    props = paragraph.find('a:pPr', NS)
    level = int(props.get('lvl', '0'))+1 if props is not None else 1
    if not 1 <= level <= 9:
        return
    def size(root, path):
        if root is None:
            return
        for prefix in (f'a:lvl{level}pPr', 'a:defPPr'):
            item = root.find(f'{path}/{prefix}/a:defRPr', NS)
            if item is not None and item.get('sz'):
                return item.get('sz')
    local = size(body, 'a:lstStyle')
    if local:
        return local
    if shape.find('.//p:ph', NS) is not None:
        return
    owner = part
    for relation in ('slideLayout', 'slideMaster'):
        matches = [target for (path, _), (target, kind) in a.targets.items()
                   if path == owner and kind.endswith('/'+relation)]
        if len(matches) != 1 or matches[0] not in a.xml:
            return
        owner = matches[0]
    return size(a.xml[owner], 'p:txStyles/p:otherStyle') or size(a.root, 'p:defaultTextStyle')


def default_padding(shape, body, props, width, height, longest, sizes):
    """Only change implicit padding in plain boxes, preserving width, text and anchors."""
    paragraphs = body.findall('a:p', NS)
    if (not 1 <= len(paragraphs) <= 4 or len(sizes) != len(paragraphs)
            or set(props.attrib) - {'wrap'} or props.get('wrap', 'square') != 'square' or len(props)
            or shape.find('p:nvSpPr/p:cNvSpPr[@txBox="1"]', NS) is None
            or shape.find('p:spPr/a:noFill', NS) is None
            or shape.find('p:spPr/a:ln/a:noFill', NS) is None
            or shape.find('p:spPr/a:prstGeom[@prst="rect"]', NS) is None
            or any(shape.find(path, NS) is not None for path in (
                './/p:ph', './/a:spLocks', './/a:br', './/a:fld', './/a:effectLst', 'p:style'))):
        return
    align = set()
    for p in paragraphs:
        style = p.find('a:pPr', NS)
        if len(p.findall('a:r', NS)) != 1 or (style is not None and (len(style) or set(style.attrib)-{'algn'})):
            return
        align.add('l' if style is None else style.get('algn', 'l'))
    if len(align) != 1 or not align <= {'l', 'ctr'}:
        return
    centered = 'ctr' in align
    # Allow space for the original lines, including font metrics. Never shrink fonts.
    left = 2 if centered else 7.2
    if longest > width-left-2 or sum(sizes)*1.12 > height-3:
        return
    changes = {'rIns': str(round(2*EMU))}
    if centered:
        changes['lIns'] = changes['rIns']
    if sum(sizes)*1.12 > height-7.2:
        changes.update(tIns=str(round(1.5*EMU)), bIns=str(round(1.5*EMU)))
    return changes


def typography(a, shape, loc, width, height, part, ext, top, canvas_h, fits=False, native=False, spill=None):
    body = shape.find('p:txBody', NS)
    props = shape.find('p:txBody/a:bodyPr', NS)
    if body is None or props is None:
        return
    background = rgb(shape, 'p:spPr')
    sizes, ratios, fonts = [], [], set()
    inset = lambda side, default: int(props.get(side+'Ins', str(default))) / EMU
    w = width - inset('l', 91440) - inset('r', 91440)
    h = height - inset('t', 45720) - inset('b', 45720)
    unknown, longest, needed = False, 0, 0
    for p in body.findall('a:p', NS):
        length, tallest = 0, 0
        for run in p.findall('a:r', NS):
            value = run.findtext('a:t', '', NS)
            if not value:
                continue
            style = run.find('a:rPr', NS)
            sz = style.get('sz') if style is not None else None
            if not sz:
                sz = inherited_size(a, part, shape, body, p)
            if not sz:
                unknown = True
                continue
            pt = int(sz)/100
            if not 1 <= pt <= 4000:
                raise ValueError('文字字号无效')
            sizes.append(pt)
            face = style.find('a:latin', NS) if style is not None else None
            if face is not None and face.get('typeface'):
                fonts.add(face.get('typeface'))
            color = rgb(run, 'a:rPr')
            if color and background:
                lo, hi = sorted([luminance(color), luminance(background)])
                ratio = (hi+.05)/(lo+.05)
                limit = 3 if pt >= 18 or (pt >= 14 and style is not None and style.get('b') in ('1','true')) else 4.5
                if ratio < limit:
                    ratios.append((ratio, limit, color))
            length += pt * sum(1 if unicodedata.east_asian_width(ch) in ('F','W')
                               else .28 if ch.isspace() else .51 for ch in value)
            tallest = max(tallest, pt)
        longest = max(longest, length)
        lines = 1 if props.get('wrap') == 'none' else max(1, math.ceil(length/max(1, w)))
        needed += lines * tallest * 1.12
    if unknown:
        a.note('部分文字使用继承字号，未推断其字号或溢出。')
    if not sizes:
        return
    if min(sizes) < 11:
        a.add('ppt.smallFont', 'warning', loc, dict(minPt=min(sizes), thresholdPt=11),
              '核对投屏距离，放大必要文字。', 'visual')
    if len(fonts) > 2:
        a.add('ppt.fontMix', 'info', loc, dict(explicitLatinFamilies=sorted(fonts)[:10]),
              '核对同一文本框中的字体变化。', 'visual')
    if ratios:
        ratio, limit, color = min(ratios)
        a.add('ppt.contrast', 'warning', loc, dict(foreground=color, fill=background,
              ratio=round(ratio, 2), threshold=limit), '加强文字和底色的明暗差异。', 'visual')
    fixed = (not fits and props.find('a:spAutoFit', NS) is None and props.find('a:normAutofit', NS) is None
             and props.get('vert', 'horz') == 'horz')
    # The advance of wide digits can exceed the Latin estimate. A single
    # horizontal line that Kit actually wrapped below the box takes precedence.
    # Ignore minor variations in descenders and explicit author line breaks.
    wrapped = (spill is not None and props.get('wrap', 'square') == 'square'
               and len(body.findall('a:p', NS)) == 1 and body.find('.//a:br', NS) is None
               and spill[3] - spill[1] > 1.4*max(sizes) and spill[3] > top/EMU + height + 2)
    if fixed and not unknown and (wrapped or needed > h*1.08 or
                                   (props.get('wrap') == 'none' and longest > w*1.08)):
        # Only grow an unfilled, unlocked, plain single-line text box into free space
        # below it. Never shrink the font, change the wording or stretch a decoration.
        evidence = dict(estimatedHeightPt=round(needed, 1), availableHeightPt=round(h, 1),
                        estimatedWidthPt=round(longest, 1), availableWidthPt=round(w, 1))
        fix = None
        more = math.ceil((needed - h + max(2, max(sizes) * .16)) * 2) / 2
        new_height = round((height + more) * EMU)
        if (0 < more <= 16 and needed > h*1.08 and longest <= w*.94
                and 0 <= top and top + new_height <= canvas_h
                and len(body.findall('a:p', NS)) == 1 and len(body.findall('a:p/a:r', NS)) == 1
                and shape.find('p:nvSpPr/p:cNvSpPr[@txBox="1"]', NS) is not None
                and shape.find('p:spPr/a:noFill', NS) is not None
                and (shape.find('p:spPr/a:ln', NS) is None or
                     shape.find('p:spPr/a:ln/a:noFill', NS) is not None)
                and shape.find('p:spPr/a:prstGeom[@prst="rect"]', NS) is not None
                and not any(shape.find(key, NS) is not None for key in (
                    './/p:ph','.//a:spLocks','.//a:br','.//a:fld','.//a:lnSpc','.//a:buChar',
                    './/a:spcBef','.//a:spcAft','.//a:effectLst','p:style'))
                and not any(props.get(k) for k in ('rot','numCol','vertOverflow'))):
            evidence['heightPt'] = round(height, 2)
            evidence['newHeightPt'] = round(new_height / EMU, 2)
            fix = ('grow-textbox', part, lambda node=ext, size=new_height: node.set('cy', str(size)))
        if wrapped:
            evidence['renderedWrapBelowBox'] = True
        if native and (longest > w or wrapped) and 0 <= top and top+round(height*EMU) <= canvas_h:
            padding = default_padding(shape, body, props, width, height, longest, sizes)
            if padding:
                evidence['insetsPt'] = {k: round(int(v)/EMU, 2) for k,v in padding.items()}
                fix = ('fit-default-padding', part, lambda: props.attrib.update(padding))
        a.add('ppt.textOverflow', 'warning', loc, evidence,
              '仅收窄默认内边距，保留原文、字号和外框。' if 'insetsPt' in evidence else
              '核对导出图，增大文本框或精简内容。', 'visual', fix)


def relations(a, boxes, native=False, ink_by_id=None):
    def visible(box):
        loc, x, y, w, h, kind, painted = box
        ink = (ink_by_id or {}).get(loc['objectId'])
        if ink and kind == 'text' and not painted:
            left, top, right, bottom = ink
            return left, top, right-left, bottom-top
        return x, y, w, h

    for index, box in enumerate(boxes):
        loc, x, y, w, h, kind, painted = box
        ax, ay, aw, ah = visible(box)
        for below in boxes[:index]:
            other, u, v, sw, sh, prior, _ = below
            # A painted illustration has many deliberately overlapping components.
            # Check occlusion when content lies behind a later object, not when an
            # editable label is drawn on a background or two ornaments intersect.
            if native and prior == 'ornament':
                continue
            bx, by, bw, bh = visible(below)
            dx = min(ax+aw, bx+bw) - max(ax, bx)
            dy = min(ay+ah, by+bh) - max(ay, by)
            pair = dict(loc, otherId=other['objectId'])
            if dx > 2 and dy > 2:
                fraction = dx*dy / min(aw*ah, bw*bh)
                covering = native and ((painted or kind == 'media') and dx*dy >= .98*bw*bh
                                       or kind == prior == 'text' and fraction >= .98)
                if covering or .03 <= fraction < .98 or (fraction >= .98 and abs(aw-bw)+abs(ah-bh) < 2):
                    a.add('ppt.overlap', 'warning', pair, dict(smallerBoxPct=round(100*fraction, 1)),
                          '检查前后层级，确认是否有遮挡或重复对象。', 'visual')
            for axis, gap, size, distance in (('left', abs(x-u), abs(w-sw), dy),
                                              ('top', abs(y-v), abs(h-sh), dx)):
                if (not native or kind == prior) and distance <= 0 and size <= 2 and 1 <= gap <= 5:
                    a.add('ppt.alignment', 'info', pair, dict(edge=axis, differencePt=round(gap, 2)),
                          '同尺寸对象边缘接近，检查是否需要对齐。', 'visual')


def move(node, x, y):
    node.set('x', str(x))
    node.set('y', str(y))


def check_native_layout(a, pages):
    a.verified_ink = set()
    for number, page in enumerate(pages, 1):
        items, boxes = a.slide_layout.get(number, ([], []))
        marks = page.get('ink', [])
        require(isinstance(marks, list) and len(marks) <= 300, '文字轮廓不完整。')
        measured = {}
        for entry in marks:
            require(isinstance(entry, list) and len(entry) == 5 and isinstance(entry[0], str)
                    and len(entry[0]) == 64 and all(type(v) is int for v in entry[1:]), '文字轮廓不可用。')
            key = entry[0]
            measured.setdefault(key, []).append(tuple(v/10 for v in entry[1:]))
        counts = Counter(key for key, _, _ in items)
        ink_by_id = {}
        # A repeated label may have different positions. Both the set of matching
        # bodies and the reverse match must be unambiguous before using its ink.
        owners = Counter()
        anchored = {}
        for key, left, args in items:
            _, loc, width, height, _, _, top, _ = args
            matches = measured.get(key, [])
            if len(matches) != counts[key]:
                continue
            # Keep a wrapped label only when its first line starts in this
            # box and the match is one-to-one. It cannot count as a fit.
            candidates = [b for b in matches if left-.25 <= b[0] < b[2] <= left+width+.25
                          and top/EMU-.25 <= b[1] < min(b[3], top/EMU+height+.25)]
            owners.update((key, b) for b in candidates)
            if len(candidates) == 1:
                anchored[loc['objectId']] = candidates[0], top/EMU + height
        for key, _, args in items:
            object_id = args[1]['objectId']
            ink, bottom = anchored.get(object_id, (None, None))
            spill = None
            if ink and owners[key, ink] == 1:
                if ink[3] <= bottom + .25:
                    ink_by_id[object_id] = ink
                    a.verified_ink.add((number, object_id))
                else:
                    spill = ink
            typography(a, *args, fits=object_id in ink_by_id, native=True, spill=spill)
        if len(boxes) <= 300:
            relations(a, boxes, native=True, ink_by_id=ink_by_id)


def slides(a, native=False):
    a.slide_layout = {}
    ordered = a.ordered('p:sldIdLst/p:sldId', 'slide', tag(P, 'sld'))
    size = a.root.find('p:sldSz', NS)
    if size is None:
        a.note('未指定画布尺寸，未检查幻灯片几何。')
        return
    width, height = [int(size.get(k, '0')) for k in ('cx','cy')]
    if min(width, height) <= 0:
        a.fail('ppt.canvas', a.main, '画布尺寸无效')
        return
    stats = dict(slides=len(ordered), inspected=0, skipped=0)
    a.report['coverage']['powerpoint'] = stats
    for number, (_, part, slide) in enumerate(ordered, 1):
        tree = slide.find('p:cSld/p:spTree', NS)
        if tree is None:
            a.fail('ppt.shapeTree', part, '缺少形状树')
            continue
        items, boxes = [], []
        ids = set()
        for shape in tree:
            if shape.tag in (tag(P, 'nvGrpSpPr'), tag(P, 'grpSpPr'), tag(P, 'extLst')):
                continue
            meta = shape.find('./*/p:cNvPr', NS)
            xf = shape.find('p:spPr/a:xfrm', NS)
            if shape.tag == tag(P, 'graphicFrame'):
                xf = shape.find('p:xfrm', NS)
            if meta is None or not meta.get('id'):
                stats['skipped'] += 1
                continue
            ident = meta.get('id')
            loc = dict(slide=number, objectId=ident, name=meta.get('name', '')[:96])
            if ident in ids:
                a.fail('ppt.duplicateId', part, ident)
            ids.add(ident)
            if (xf is None or int(xf.get('rot', '0')) % 21600000 or meta.get('hidden') in ('true','1')
                    or xf.find('a:off', NS) is None or xf.find('a:ext', NS) is None):
                stats['skipped'] += 1
                continue
            off, ext = xf.find('a:off', NS), xf.find('a:ext', NS)
            x, y = [int(off.get(k, '0')) for k in ('x', 'y')]
            w, h = [int(ext.get(k, '0')) for k in ('cx', 'cy')]
            if min(w, h) <= 0:
                stats['skipped'] += 1
                continue
            stats['inspected'] += 1
            if min(x, y) < 0 or x+w > width or y+h > height:
                fix = None
                if (w <= width and h <= height and shape.tag == tag(P, 'sp')
                        and shape.find('.//p:ph', NS) is None and shape.find('.//a:spLocks', NS) is None):
                    left = max(0, min(x, width-w))
                    top = max(0, min(y, height-h))
                    fix = ('move-inside', part, lambda node=off, u=left, v=top: move(node, u, v))
                a.add('ppt.outside', 'warning', loc, dict(rectEMU=[x,y,w,h], canvasEMU=[width,height]),
                      '核对是否需要出血。普通对象可以平移回画布。', fix=fix)
            args = (shape, loc, w/EMU, h/EMU, part, ext, y, height)
            text = ''.join(t.text or '' for t in shape.iter('{'+NS['a']+'}t'))
            if native:
                items.append((digest(''.join(text.split()).encode()), x/EMU, args))
            else:
                typography(a, *args)
            filled = shape.find('p:spPr/a:solidFill', NS) is not None
            if filled or shape.find('.//a:t', NS) is not None or shape.tag in (tag(P, 'pic'), tag(P, 'graphicFrame')):
                kind = ('text' if text.strip() else 'ornament' if shape.tag == tag(P, 'sp') else 'media')
                boxes.append((loc, x/EMU, y/EMU, w/EMU, h/EMU, kind, filled))
        if native:
            a.slide_layout[number] = (items, boxes)
        if len(boxes) <= 300 and not native:
            relations(a, boxes)
        elif len(boxes) > 300:
            a.note('单页内容对象超过 300，跳过该页两两比较。')
    if stats['skipped']:
        a.note('跳过组合、旋转、隐藏、继承位置或无可用边界的对象。')
