"""Independently evaluate a small numeric subset. Never execute workbook code."""
from decimal import Decimal, DecimalException
import math
import re

from lxml import etree as ET
from openpyxl.formula.tokenizer import Tokenizer, TokenizerError
from openpyxl.utils.cell import range_boundaries, get_column_letter

from package_check import NS, S, tag

CELL = re.compile(r'[A-Z]{1,3}[1-9][0-9]{0,6}$')
NUMBER = re.compile(r'(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][-+]?\d+)?$')


class Unsupported(Exception):
    pass


class FormulaError(Exception):
    pass


def ref(raw, current):
    prefix, sep, address = raw.rpartition('!')
    sheet = prefix.strip("'").replace("''", "'").casefold() if sep else current
    if ':' in sheet or '[' in sheet or ']' in sheet:
        raise Unsupported
    address = address.replace('$', '').upper()
    if not all(CELL.fullmatch(c) for c in address.split(':')) or address.count(':') > 1:
        raise Unsupported
    left, top, right, bottom = range_boundaries(address)
    if max(left, right) > 16384 or max(top, bottom) > 1048576:
        raise Unsupported
    return sheet, (min(left, right), min(top, bottom), max(left, right), max(top, bottom))


def cache(cell, number):
    node = cell.find(tag(S, 'v'))
    if node is None:
        node = ET.Element(tag(S, 'v'))
        cell.insert(cell.index(cell.find(tag(S, 'f'))) + 1, node)
    node.text = str(number)


class Calculator:
    def __init__(self, cells, expressions, sheets):
        self.sheets = sheets
        self.cells = cells
        self.expressions = expressions
        self.memo = {}
        self.stack = set()
        self.budget = 250000

    def read(self, key):
        if key in self.memo:
            return self.memo[key]
        if key in self.stack:
            raise FormulaError('循环引用')
        if len(self.stack) >= 50:
            raise Unsupported
        if key not in self.cells:
            raise Unsupported  # Do not assume blanks are numeric zeros.
        self.stack.add(key)
        try:
            cell = self.cells[key]
            if key in self.expressions:
                tokens = self.expressions[key]
                if not tokens:
                    raise Unsupported
                value = self.calculate(key[0], tokens)
            else:
                if cell.get('t', 'n') != 'n':
                    raise Unsupported
                value = Decimal(cell.findtext(tag(S, 'v')) or '')
            if not value.is_finite() or abs(value) > Decimal('1e+307'):
                raise Unsupported
            self.memo[key] = value
            return value
        finally:
            self.stack.remove(key)

    def calculate(self, sheet, tokens):
        cursor = 0

        def consume():
            nonlocal cursor
            if cursor >= len(tokens) or self.budget <= 0:
                raise Unsupported
            self.budget -= 1
            cursor += 1
            return tokens[cursor-1]

        def values(token, ranges):
            name, (x1, y1, x2, y2) = ref(token.value, sheet)
            if name not in self.sheets:
                raise FormulaError('找不到工作表')
            size = (x2-x1+1)*(y2-y1+1)
            if (not ranges and size > 1) or size > min(self.budget, 10000):
                raise Unsupported
            self.budget -= size
            for row in range(y1, y2+1):
                for col in range(x1, x2+1):
                    yield self.read((name, get_column_letter(col) + str(row)))

        def primary():
            tok = consume()
            if tok.type == 'OPERAND' and tok.subtype == 'NUMBER' and NUMBER.fullmatch(tok.value):
                return Decimal(tok.value)
            if tok.type == 'OPERAND' and tok.subtype == 'RANGE':
                return next(values(tok, False))
            if tok.type == 'OPERATOR-PREFIX' and tok.value in ('+', '-'):
                return primary() * (-1 if tok.value == '-' else 1)
            if tok.type == 'PAREN' and tok.subtype == 'OPEN':
                result = expr(0)
                if consume().value != ')':
                    raise Unsupported
                return result
            if tok.type == 'FUNC' and tok.value.upper() == 'SUM(':
                result = Decimal(0)
                while True:
                    item = consume()
                    if item.type != 'OPERAND' or item.subtype != 'RANGE':
                        raise Unsupported
                    result += sum(values(item, True))
                    sep = consume()
                    if sep.type == 'FUNC' and sep.subtype == 'CLOSE':
                        return result
                    if sep.type != 'SEP' or sep.value != ',':
                        raise Unsupported
            raise Unsupported

        def expr(level):
            left = primary()
            while cursor < len(tokens):
                op = tokens[cursor]
                priority = {'+': 1, '-': 1, '*': 2, '/': 2}.get(op.value, 0)
                if op.type != 'OPERATOR-INFIX' or priority <= level:
                    break
                consume()
                right = expr(priority)
                if op.value == '+':
                    left += right
                elif op.value == '-':
                    left -= right
                elif op.value == '*':
                    left *= right
                elif not right:
                    raise FormulaError('除数为零')
                else:
                    left /= right
            return left

        result = expr(0)
        if cursor != len(tokens):
            raise Unsupported
        return result


def normal_style(a):
    # Kit can emit xfId=0 without the matching named Normal style. Support exactly
    # that omission. Do not replace existing style definitions or renumber cells.
    targets = [part for (owner, _), (part, rel) in a.targets.items()
               if owner == a.main and rel.endswith('/styles')]
    if not targets:
        return
    if len(targets) != 1 or targets[0] not in a.xml:
        a.fail('excel.styles', a.main, '工作簿样式关系有歧义或缺失')
        return
    part = targets[0]
    root = a.xml[part]
    xfs = root.find(tag(S, 'cellXfs'))
    if root.tag != tag(S, 'styleSheet') or xfs is None:
        a.note('样式部件不完整，请核对原始工作簿。')
        return
    named = root.find(tag(S, 'cellStyles'))
    bases = root.find(tag(S, 'cellStyleXfs'))
    if named is not None and bases is not None and any(
            c.get('builtinId') == '0' and c.get('xfId', '').isdigit() and
            int(c.get('xfId')) < len(bases) for c in named.findall(tag(S, 'cellStyle'))):
        return

    def supply():
        base = ET.Element(tag(S, 'cellStyleXfs'), count='1')
        ET.SubElement(base, tag(S, 'xf'), numFmtId='0', fontId='0', fillId='0', borderId='0')
        normal = ET.Element(tag(S, 'cellStyles'), count='1')
        ET.SubElement(normal, tag(S, 'cellStyle'), name='Normal', xfId='0', builtinId='0')
        xfs.addprevious(base)
        xfs.addnext(normal)

    explicit = xfs.findall(tag(S, 'xf'))
    eligible = (named is None and bases is None and bool(explicit)
                and len(root.findall(tag(S, 'cellXfs'))) == 1
                and all(root.find('s:'+k+'/s:'+v, NS) is not None for k, v in
                        [('fonts','font'), ('fills','fill'), ('borders','border')])
                and all(x.get('xfId','0') == '0' for x in explicit)
                and not any(x.get('quotePrefix') == '1' for x in explicit))
    a.add('excel.normalStyle', 'warning', dict(part=part),
          dict(normalStyle='missing', cellXfs=len(explicit), hasExistingBases=bases is not None),
          '补充默认 Normal 样式并核对显示，保留单元格原有格式。' if eligible else
          '检查默认样式及其引用。已有自定义样式需手动核实，不自动改写。',
          fix=('normal-style', part, supply) if eligible else None)


def sheet(a):
    normal_style(a)
    ordered = a.ordered('s:sheets/s:sheet', 'worksheet', tag(S, 'worksheet'))
    cells, expressions, sheets = {}, {}, {}
    options = a.root.find('s:calcPr', NS)
    accurate = options is None or (options.get('fullPrecision') not in ('0','false')
                                   and options.get('iterate') not in ('1','true'))
    if options is not None and options.get('calcMode') == 'manual':
        a.add('excel.manual', 'warning', {'part': a.main}, 'calcMode=manual',
              '核对手动计算设置，并在源应用中执行完整重算。')
    if not accurate:
        a.note('启用了迭代或以显示精度计算，跳过独立验算。')
    for n, part, root in ordered:
        name = n.get('name', '')
        key = name.casefold()
        if not key or key in sheets:
            a.fail('excel.sheetName', part, name)
            return
        sheets[key] = (name, part)
        for c in root.iterfind('s:sheetData/s:row/s:c', NS):
            addr = c.get('r', '').upper()
            if not addr:
                a.note('存在隐式单元格地址，跳过该单元格。')
                continue
            if not CELL.fullmatch(addr) or (key, addr) in cells:
                a.fail('excel.address', part, addr)
                return
            if len(cells) >= 200000:
                a.note('超过 200000 个单元格，未完成公式检查。')
                return
            cells[key, addr] = c
    for (key, addr), c in cells.items():
        loc = dict(sheet=sheets[key][0], cell=addr)
        f = c.find(tag(S, 'f'))
        v = c.findtext(tag(S, 'v'))
        if c.get('t') == 'e':
            a.add('excel.errorValue', 'error', loc, dict(cachedError=v, formula=f is not None),
                  '核对引用与输入，修正后重算。此处为保存的错误值。')
        if f is None:
            continue
        text = f.text or ''
        expressions[key, addr] = []
        if len(text) > 8192 or not text or f.get('t', 'normal') != 'normal':
            continue
        try:
            tokens = Tokenizer('=' + text).items
        except (TokenizerError, IndexError, ValueError):
            continue
        broken = False
        for t in tokens:
            if t.type == 'OPERAND' and t.subtype == 'ERROR' and t.value == '#REF!':
                broken = True
            if t.type == 'OPERAND' and t.subtype == 'RANGE' and '!' in t.value:
                if '!#REF!' in t.value:
                    broken = True
                    continue
                try:
                    target, _ = ref(t.value, key)
                    if target not in sheets:
                        broken = True
                except (Unsupported, ValueError):
                    pass
        if broken:
            a.add('excel.brokenReference', 'error', loc, dict(formula=text[:180]),
                  '检查已删除的工作表或区域，按业务含义重建引用。')
        elif accurate and len(tokens) <= 100:
            expressions[key, addr] = tokens
    calc = Calculator(cells, expressions, sheets)
    stats = dict(sheets=len(sheets), formulas=len(expressions), recalculated=0, failed=0,
                 nonempty=sum(any(c.find(tag(S, k)) is not None for k in ('v', 'is', 'f'))
                              for c in cells.values()),
                 notComputed=0, skippedExamples=[], engine='decimal-a1-v1')
    a.report['coverage']['excel'] = stats
    for key, addr in expressions:
        c = cells[key, addr]
        name, part = sheets[key]
        loc = dict(sheet=name, cell=addr)
        old = c.findtext(tag(S, 'v'))
        try:
            value = calc.read((key, addr))
            stats['recalculated'] += 1
        except FormulaError as exc:
            stats['failed'] += 1
            a.add('excel.calcError', 'error', loc, str(exc), '检查分母及公式依赖链，在目标应用复算。', 'calculation')
            continue
        except (Unsupported, ValueError, DecimalException, RecursionError):
            stats['notComputed'] += 1
            if len(stats['skippedExamples']) < 12:
                stats['skippedExamples'].append(loc)
            if not old and c.get('t', 'n') == 'n':
                a.add('excel.unverifiedCache', 'info', loc, '缺少数值缓存，结果类型未确定',
                      '在原应用重算并核实，空字符串也可能是有效结果。')
            continue
        if c.get('t', 'n') != 'n':
            continue
        number = format(value, '.15g')
        if old:
            try:
                if math.isclose(float(old), float(value), rel_tol=1e-12, abs_tol=1e-10):
                    continue
            except ValueError:
                pass
        a.add('excel.staleCache' if old else 'excel.missingCache', 'warning', loc,
              dict(cached=old, computed=number, formula=c.findtext(tag(S, 'f'))[:180]),
              '核对输入和公式，确认后仅更新该格数值缓存。', 'calculation',
              ('numeric-cache', part, lambda cell=c, new=number: cache(cell, new)))
    if stats['notComputed']:
        a.note('部分公式超出数值验算范围，未计算项不能视为通过。')
