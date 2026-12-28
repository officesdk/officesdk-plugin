"""Bounded, non-extracting OPC inspection. Only changed XML parts are serialized."""
from collections import Counter
from hashlib import sha256
from io import BytesIO
import json
import posixpath
import re
from urllib.parse import unquote
from zipfile import ZipFile, BadZipFile
import zlib

from lxml import etree as ET

MIB = 1024 * 1024
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG = 'http://schemas.openxmlformats.org/package/2006/'
CT = PKG + 'content-types'
REL = PKG + 'relationships'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS = dict(w=W, s=S, a=A, p=P, r=R)
MAIN = {
    'docx': (W, 'document', 'wordprocessingml.document'),
    'xlsx': (S, 'workbook', 'spreadsheetml.sheet'),
    'pptx': (P, 'presentation', 'presentationml.presentation'),
}


def digest(data):
    return sha256(data).hexdigest()


def tag(ns, key):
    return '{' + ns + '}' + key


def require(ok, message):
    if not ok:
        raise ValueError(message)


class Audit:
    def __init__(self, name, kind, data):
        self.data = data
        self.kind = kind
        self.report = dict(schema='officesdk.office-qa/1', file=name, format=kind,
                           sha256=digest(data), scope='saved-file', findings=[], coverage={},
                           render={'status': 'not_requested'}, limitations=[])
        self.xml = {}
        self.targets = {}
        self.fixes = {}
        self.counts = Counter()
        self.blocked = False
        self.unsafe = set()
        self.pages = []
        self.pdf = None
        self.ids = set()

    def note(self, text):
        if text not in self.report['limitations']:
            self.report['limitations'].append(text)

    def add(self, code, severity, loc, evidence, advice, basis='rule', fix=None):
        self.counts[severity] += 1
        if len(self.report['findings']) >= 250:
            self.note('报告仅列前 250 项，统计包含其余发现。')
            return
        # Stable location keys survive pagination changes after a fix.
        key = json.dumps([code, {k: v for k, v in loc.items() if k != 'pageSource' and (k != 'page' or len(loc) == 1)}], sort_keys=True)
        ident = code + '-' + digest(key.encode())[:12]
        if ident in self.ids:
            ident += '-' + str(len(self.ids))
        self.ids.add(ident)
        item = dict(id=ident, code=code, severity=severity, basis=basis,
                    location=loc, evidence=evidence, suggestion=advice)
        if fix:
            item['repair'] = fix[0]
            self.fixes[ident] = fix[1:]
        self.report['findings'].append(item)

    def fail(self, code, part, detail):
        self.blocked = True
        self.add(code, 'error', dict(part=part), str(detail)[:260],
                 '从可信备份恢复，或在原应用中检查该部件后重新导出。')

    def finish(self):
        report = self.report
        if self.blocked or self.unsafe:
            self.fixes.clear()
            for item in report['findings']:
                item.pop('repair', None)
        report['summary'] = dict(errors=self.counts['error'], warnings=self.counts['warning'],
                                 info=self.counts['info'], repairable=len(self.fixes),
                                 truncated=sum(self.counts.values()) > len(report['findings']))
        report['status'] = ('blocked' if self.blocked else 'issues' if self.counts else
                            'partial' if report['limitations'] else 'no_findings')
        return report

    def read(self):
        try:
            with ZipFile(BytesIO(self.data)) as z:
                infos = z.infolist()
                require(0 < len(infos) <= 4096 and sum(i.file_size for i in infos) <= 128*MIB,
                        '超出限制，最多 4096 项、解压后 128 MiB')
                seen = set()
                for i in infos:
                    name = i.filename
                    path = name.rstrip('/')
                    require(path and '\\' not in path and not path.startswith('/') and
                            posixpath.normpath(path) == path and not path.startswith('../') and
                            path not in ('..', '.') and path.casefold() not in seen and
                            (i.external_attr >> 28) != 10 and not i.flag_bits & 1,
                            '路径重复、无效、加密或链接成员 ' + name[:140])
                    seen.add(path.casefold())
                    if i.is_dir():
                        continue
                    xml = name.lower().endswith(('.xml', '.rels', '.vml'))
                    require(i.file_size <= (16 if xml else 64)*MIB, '部件过大 ' + name[:120])
                    raw = z.read(i)  # Also verifies the CRC of media and other binary members.
                    if re.search(r'vbaproject|activex/|/embeddings/|_xmlsignatures/|externallinks/|connections\.xml|querytables/', name, re.I):
                        self.unsafe.add('active_or_signed_part')
                    if not xml:
                        continue
                    try:
                        node = ET.fromstring(raw, parser=ET.XMLParser(resolve_entities=False,
                                             no_network=True, load_dtd=False, recover=False))
                        require(not node.getroottree().docinfo.doctype, '禁止 DTD')
                        self.xml[name] = node
                    except (ET.XMLSyntaxError, ValueError) as exc:
                        self.fail('opc.xml', name, exc)
                names = {i.filename for i in infos if not i.is_dir()}
            self.report['coverage']['parts'] = len(names)
            self.structure(names)
        except (BadZipFile, zlib.error, RuntimeError, ValueError, EOFError, OSError, OverflowError) as exc:
            self.fail('opc.package', '/', exc)
        if self.unsafe:
            self.add('opc.restricted', 'warning', {'part': '/'}, sorted(self.unsafe),
                     '含签名、外部依赖或活动内容。仅静态检查，使用源应用复核。')
            self.note('已停用渲染和修复。')

    def structure(self, names):
        types = self.xml.get('[Content_Types].xml')
        if types is None or types.tag != tag(CT, 'Types'):
            self.fail('opc.types', '[Content_Types].xml', '缺少有效的内容类型清单')
            return
        defaults, overrides = {}, {}
        for node in types:
            if node.tag == tag(CT, 'Default'):
                key, target = node.get('Extension', '').lower(), defaults
            elif node.tag == tag(CT, 'Override'):
                key, target = unquote(node.get('PartName', '').lstrip('/')), overrides
                if key not in names:
                    self.fail('opc.missingPart', key, '清单引用了不存在的部件')
            else:
                continue
            value = node.get('ContentType', '')
            if not key or not value or key in target:
                self.fail('opc.contentType', key, '重复或缺失的内容类型')
            target[key] = value
            if re.search('macroEnabled|vbaProject|activeX|oleObject|digital-signature', value, re.I):
                self.unsafe.add('active_or_signed_type')

        def content(part):
            return overrides.get(part, defaults.get(part.rsplit('.', 1)[-1].lower()))

        for part in sorted(names - {'[Content_Types].xml'}):
            if part.endswith('.rels') and content(part) != 'application/vnd.openxmlformats-package.relationships+xml':
                self.fail('opc.relationshipType', part, '关系部件类型不匹配')
            if not content(part):
                self.fail('opc.contentType', part, '缺少内容类型映射')
        mains = []
        for part, node in self.xml.items():
            if not part.endswith('.rels'):
                continue
            parent, base = posixpath.split(part)
            owner = '' if part == '_rels/.rels' else posixpath.join(posixpath.dirname(parent), base[:-5])
            if (posixpath.basename(parent) != '_rels' or (owner and owner not in names)
                    or node.tag != tag(REL, 'Relationships')):
                self.fail('opc.relationships', part, '关系部件无效或来源不存在')
                continue
            seen = set()
            for rel in node.findall(tag(REL, 'Relationship')):
                rid, dest, typ = (rel.get(k, '') for k in ('Id', 'Target', 'Type'))
                if not rid or rid in seen or not dest or not typ:
                    self.fail('opc.relationship', part, '关系字段缺失或 Id 重复 ' + rid)
                    continue
                seen.add(rid)
                if rel.get('TargetMode') == 'External':
                    if not typ.endswith('/hyperlink'):
                        self.unsafe.add('external_resource')
                    self.targets[owner, rid] = (None, typ)
                    continue
                path = unquote(dest.partition('#')[0])
                resolved = posixpath.normpath(posixpath.join(posixpath.dirname(owner), path)).lstrip('/')
                if resolved not in names:
                    self.fail('opc.dangling', part, rid + ' → ' + resolved)
                self.targets[owner, rid] = (resolved, typ)
                if not owner and typ.endswith('/officeDocument'):
                    mains.append(resolved)
        for part, node in self.xml.items():
            for el in node.iter():
                for attr, value in el.attrib.items():
                    if attr.startswith('{' + R + '}') and (part, value) not in self.targets:
                        self.fail('opc.unboundId', part, value)
                if el.tag in (tag(W, 'instrText'), tag(W, 'fldSimple'), tag(S, 'f'), tag(S, 'definedName')):
                    formula = el.text or el.get(tag(W, 'instr'), '')
                    if re.search(r'(?i)\b(?:DDE(?:AUTO)?|INCLUDETEXT|INCLUDEPICTURE|WEBSERVICE|FILTERXML|RTD|CALL|REGISTER\.ID|IMAGE)\b|[|]|\[[^\]]+\][^!]*!', formula):
                        self.unsafe.add('external_expression')
        if len(mains) != 1 or mains[0] not in self.xml:
            self.fail('opc.main', '_rels/.rels', '应有且仅有一个可读的 officeDocument 关系')
            return
        self.main = mains[0]
        self.root = self.xml[self.main]
        ns, local, media = MAIN[self.kind]
        if self.root.tag != tag(ns, local) or content(self.main) != (
                'application/vnd.openxmlformats-officedocument.' + media + '.main+xml'):
            self.fail('opc.format', self.main, '扩展名、主部件类型或命名空间不匹配，首版支持 Transitional OOXML')
        if self.kind == 'docx' and self.root.find(tag(W, 'body')) is None:
            self.fail('word.body', self.main, '缺少正文')

    def ordered(self, path, relation, root):
        nodes = self.root.findall(path, NS)
        if not nodes:
            self.fail('opc.empty', self.main, '找不到工作表或幻灯片清单')
        result = []
        for n in nodes:
            rid = n.get(tag(R, 'id'))
            target, typ = self.targets.get((self.main, rid), (None, ''))
            if self.kind == 'xlsx' and typ.endswith('/chartsheet'):
                self.note('跳过图表工作表。')
                continue
            if target not in self.xml or not typ.endswith('/' + relation) or self.xml[target].tag != root:
                self.fail('opc.wrongTarget', self.main, '目标类型不符 ' + str(rid))
            else:
                result.append((n, target, self.xml[target]))
        return result

    def rewrite(self, selected):
        touched = set()
        for ident in selected:
            part, apply = self.fixes[ident]
            apply()
            touched.add(part)
        out = BytesIO()
        with ZipFile(BytesIO(self.data)) as source, ZipFile(out, 'w') as dest:
            dest.comment = source.comment
            for member in source.infolist():
                name = member.filename
                raw = source.read(member) if name not in touched else ET.tostring(
                    self.xml[name].getroottree(), encoding='UTF-8', xml_declaration=True)
                dest.writestr(member, raw)
        return out.getvalue(), sorted(touched)
