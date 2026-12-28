"""Fast regression suite, entirely local. Use demo.py for real render and repair."""
from hashlib import sha256
from io import BytesIO, StringIO
import json
import contextlib
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree as ET
from openpyxl import Workbook

HERE = Path(__file__).resolve().parent
SCRIPTS = HERE.parents[1] / 'packages/office-qa/scripts'
FIXTURES = HERE / 'fixtures'
sys.path.insert(0, str(SCRIPTS))
from office_qa import inspect
from package_check import Audit, REL, tag
from slides import relations, check_native_layout, default_padding


def alter(name, changes):
    out = BytesIO()
    with ZipFile(FIXTURES / name) as z, ZipFile(out, 'w') as dest:
        for item in z.namelist():
            action = changes.get(item, lambda raw: raw)
            if action:
                dest.writestr(item, action(z.read(item)))
    return out.getvalue()


def codes(result):
    return {item['code'] for item in result['findings']}


class Check(unittest.TestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)

    def invoke(self, path, *flags, fail=False, env=None):
        proc = subprocess.run([sys.executable, '-IB', str(SCRIPTS/'office_qa.py'), str(path), *map(str, flags)],
                              capture_output=True, timeout=15, cwd=self.root, env=env)
        self.assertEqual(proc.returncode, 2 if fail else 0, (proc.stdout,proc.stderr))
        return json.loads(proc.stdout)

    def test_native_slide_layering_keeps_real_text_occlusion(self):
        def pair(a, b, second=(20, 5, 100, 35)):
            check = Audit('x.pptx', 'pptx', b'')
            layers = [({'slide':1,'objectId':'1'}, 10, 5, 100, 35, a, a=='ornament'),
                      ({'slide':1,'objectId':'2'}, *second, b, b=='ornament')]
            relations(check, layers, native=True)
            return [i['code'] for i in check.report['findings']]
        self.assertEqual(pair('ornament','ornament'), [])
        self.assertEqual(pair('ornament','text'), [])
        self.assertIn('ppt.overlap', pair('text','text'))
        self.assertIn('ppt.overlap', pair('text','ornament',(0,0,250,120)))
        self.assertIn('ppt.overlap', pair('media','media'))

    def test_native_padding_preserves_explicit_styles_and_requires_room(self):
        from package_check import NS
        shape = ET.fromstring(f'''<p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
          <p:nvSpPr><p:cNvSpPr txBox="1"/></p:nvSpPr>
          <p:spPr><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
          <p:txBody><a:bodyPr wrap="square"/>
            <a:p><a:pPr algn="ctr"/><a:r><a:t>02</a:t></a:r></a:p>
          </p:txBody></p:sp>'''.encode())
        body = shape.find('p:txBody', NS)
        props = body.find('a:bodyPr', NS)
        def adjust(w=25, h=18):
            return default_padding(shape,body,props,w,h,12.2,[12])
        adjusted = adjust()
        self.assertEqual(adjusted['lIns'],adjusted['rIns'])
        self.assertFalse(adjust(13))
        self.assertFalse(adjust(h=11))
        props.set('lIns','65000')
        self.assertIsNone(adjust())
        del props.attrib['lIns']
        ET.SubElement(shape.find('p:nvSpPr/p:cNvSpPr', NS), tag(NS['a'],'spLocks'))
        self.assertIsNone(adjust())

    def test_native_text_box_overlap_requires_visible_content(self):
        boxes = [({'slide':1,'objectId':'a'},0,0,300,50,'text',False),
                 ({'slide':1,'objectId':'b'},0,42,300,60,'text',False)]
        check = Audit('x.pptx', 'pptx', b'')
        relations(check,boxes,True,{'a':(8,4,100,32),'b':(8,45,150,88)})
        self.assertFalse(check.report['findings'])
        relations(check,boxes,True,{'a':(8,4,100,48),'b':(8,43,150,88)})
        self.assertIn('ppt.overlap', [f['code'] for f in check.report['findings']])

    def test_native_metrics_bind_to_unique_content_and_contained_bounds(self):
        key = sha256(b'test').hexdigest()
        def evaluate(ink, duplicate=False):
            a = Audit('x.pptx','pptx',b'')
            info = (key, 0, (None, {'objectId':'1'}, 100, 40, 'slide', None, 0, 1270000))
            a.slide_layout = {1: ([info]*(2 if duplicate else 1), [])}
            with patch('slides.typography') as typography:
                check_native_layout(a,[{'ink':ink}])
                return typography.call_args.kwargs['fits']
        entry = [key,0,0,900,345]
        self.assertTrue(evaluate([entry]))
        self.assertFalse(evaluate([entry],True))
        self.assertFalse(evaluate([entry,entry]))
        self.assertFalse(evaluate([[key,0,0,1200,345]]))
        self.assertFalse(evaluate([[key,0,0,900,470]]))
        self.assertFalse(evaluate([]))

    def test_native_wrap_below_box_overrides_estimated_width_for_wide_digits(self):
        from package_check import NS
        key = sha256(b'02').hexdigest()
        shape = ET.fromstring(f'''<p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
          <p:nvSpPr><p:cNvSpPr txBox="1"/></p:nvSpPr>
          <p:spPr><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
          <p:txBody><a:bodyPr wrap="square"/>
            <a:p><a:r><a:rPr sz="1200"/><a:t>02</a:t></a:r></a:p>
          </p:txBody></p:sp>'''.encode())
        def evaluate(*marks):
            a = Audit('x.pptx', 'pptx', b'')
            loc = {'slide':1, 'objectId':'13'}
            a.slide_layout = {1: ([(key, 244, (shape,loc,28,24,'s',None,102*12700,405*12700))], [])}
            check_native_layout(a,[{'ink':[[key, *entry] for entry in marks]}])
            return a
        # A 12 pt label is estimated at 12.24 pt in 13.6 pt of usable width.
        # The actual editor draws the two digits on different lines instead.
        split = (2512,1106,2596,1315)
        first = evaluate(split)
        self.assertFalse(first.verified_ink)
        hit, = first.report['findings']
        self.assertTrue(hit['evidence']['renderedWrapBelowBox'])
        self.assertEqual(hit['repair'],'fit-default-padding')
        self.assertEqual(hit['evidence']['insetsPt'], {'rIns':2})
        for sample in [(split, split), ((2512,1106,2596,1267),),
                       ((2512,1265,2596,1476),), ((2112,1106,2196,1315),)]:
            self.assertFalse(evaluate(*sample).report['findings'])
        fixed = evaluate((2512,1106,2674,1173))
        self.assertFalse(fixed.report['findings'])
        self.assertIn((1,'13'),fixed.verified_ink)
        shape.find('p:txBody/a:bodyPr',NS).set('rIns', '114300')
        self.assertNotIn('repair',evaluate(split).report['findings'][0])
        del shape.find('p:txBody/a:bodyPr', NS).attrib['rIns']
        ET.SubElement(shape.find('p:txBody/a:p', NS), tag(NS['a'],'br'))
        self.assertFalse(evaluate(split).report['findings'])

    def test_slide_recheck_tolerates_rasterizer_drift_but_detects_changed_layout(self):
        from layout import editor_render
        key = sha256(b'test').hexdigest()
        def measure(top=10, bottom=320, label=key, frame='0'*64):
            a = Audit('x.pptx', 'pptx', b'')
            a.report['coverage']['powerpoint'] = {'slides': 1}
            info = (key, 0, (None, {'objectId':'1'}, 100, 40, 'slide', None, 0, 1270000))
            a.slide_layout = {1: ([info], [])}
            page = dict(text='', blank=False, frame=frame, ink=[[label,0,top,900,bottom]])
            with patch('sys.stdin') as stream, contextlib.redirect_stdout(StringIO()), patch('slides.typography'):
                stream.buffer.readline.return_value = json.dumps(dict(sha256=a.report['sha256'], pages=[page])).encode()
                editor_render(a, None)
            return a.report['render']['frameSha256']
        original = measure()
        self.assertEqual(original, measure(top=7, bottom=334))
        self.assertNotEqual(original, measure(bottom=420))
        self.assertNotEqual(original, measure(label='1'*64))
        self.assertNotEqual(original, measure(frame='2'*64))

    def test_native_render_records_blank_presentation_pages(self):
        data = (FIXTURES/'clean.pptx').read_bytes()
        token = sha256(data).hexdigest()
        page = dict(text='',blank=True,frame='0'*64)
        with patch('sys.stdin') as stream, contextlib.redirect_stdout(StringIO()):
            stream.buffer.readline.return_value = json.dumps(dict(sha256=token,pages=[page])).encode()
            a = inspect('clean.pptx',data,True,True)
        self.assertEqual(a.report['render']['blankPages'],[1])
        self.assertIn('ppt.blankPage', [f['code'] for f in a.report['findings']])

    def test_saved_only(self):
        for path in FIXTURES.iterdir():
            if path.suffix not in ('.docx','.xlsx','.pptx'):
                continue
            before = path.read_bytes()
            r = self.invoke(path)
            self.assertEqual(r['render']['status'], 'not_requested')
            self.assertEqual(r['sha256'], sha256(before).hexdigest())
            self.assertEqual(path.read_bytes(), before)
            if path.name == 'kit-native.xlsx':
                self.assertEqual([f['code'] for f in r['findings']], ['excel.normalStyle'])
                self.assertEqual(r['findings'][0]['repair'], 'normal-style')
            else:
                self.assertEqual(bool(r['findings']), path.stem == 'issues')
            for f in r['findings']:
                self.assertTrue(all(f[x] for x in ('location','suggestion','evidence','id','code','severity','basis')))
                self.assertIn(f['basis'], ('visual','rule','calculation'))
        self.assertEqual(list(self.root.iterdir()), [])

    def test_invalid_archive(self):
        self.assertIn('opc.package',codes(inspect('bad.xlsx',b'not a workbook',False).report))

    def test_broken_relationship(self):
        result = inspect('bad.pptx',alter('clean.pptx',{'ppt/slides/slide1.xml':None}),True).report
        self.assertIn('opc.dangling', codes(result))
        self.assertEqual(result['render']['status'], 'blocked')
        self.assertEqual(result['status'], 'blocked')

    def test_xml_and_main_format(self):
        self.assertIn('opc.xml',codes(inspect('bad.docx',
            alter('clean.docx',{'word/document.xml':lambda _:b'<bad>'}),False).report))
        self.assertIn('opc.format',codes(inspect('wrong.xlsx',(FIXTURES/'clean.docx').read_bytes(),False).report))

    def test_unbound_id(self):
        self.assertIn('opc.unboundId',codes(inspect('bad.pptx',
            alter('clean.pptx',{'ppt/_rels/presentation.xml.rels':None}),False).report))

    def test_active_content_never_rendered(self):
        def external(data):
            root=ET.fromstring(data)
            ET.SubElement(root, tag(REL,'Relationship'), Id='x99', TargetMode='External',
                          Type='https://example.invalid/image', Target='https://example.invalid/u')
            return ET.tostring(root)
        result=inspect('linked.docx',alter('issues.docx',{'_rels/.rels':external}),True).report
        self.assertEqual(result['render']['status'],'blocked')
        self.assertIn('opc.restricted',codes(result))
        self.assertFalse(any('repair' in f for f in result['findings']))

    def test_duplicate_and_traversal(self):
        for value in ['../escape.xml','word/../escape.xml','/escape.xml','word\\escape.xml','WORD/DOCUMENT.XML']:
            data=BytesIO((FIXTURES/'clean.docx').read_bytes())
            with ZipFile(data,'a') as z:
                z.writestr(value, b'<x/>')
            self.assertIn('opc.package',codes(inspect('bad.docx',data.getvalue(),False).report))

    def test_numeric_scope_and_literals(self):
        book=Workbook()
        ws=book.active
        for addr, val in dict(A1=2,A2=3,B1='=SUM($A$1:A2)*3+1',B2='=B1/4',B3='=IF(A1>0,"#REF!",0)',
                              B4="='Missing sheet'!A1",B5='=A1/0',B6='=B6',B7='=ROUND(B1,0)',
                              B8="='Sheet'!#REF!",B9='=2+3*4',B10='=(2+3)*4').items():
            ws[addr]=val
        b=BytesIO()
        book.save(b)
        result=inspect('formulas.xlsx',b.getvalue(),False).report
        items=result['findings']
        self.assertEqual({x['location']['cell'] for x in items if x['code']=='excel.brokenReference'}, {'B4','B8'})
        self.assertEqual({x['location']['cell'] for x in items if x['code']=='excel.calcError'}, {'B5','B6'})
        self.assertTrue(all(x['basis']=='calculation' for x in items if x['code']=='excel.calcError'))
        self.assertEqual({x['location']['cell']:x['evidence']['computed'] for x in items if x.get('repair')},
                         dict(B1='16',B2='4',B9='14',B10='20'))
        self.assertGreaterEqual(result['coverage']['excel']['notComputed'],4)

    def test_location_stability(self):
        a=Audit('t.docx','docx',b'')
        a.add('x','info',dict(table=1,row=2,page=None),'e','s')
        b=Audit('t.docx','docx',b'')
        b.add('x','info',dict(table=1,row=2,page=1,pageSource='adjacent-rows'),'e','s')
        self.assertEqual(a.ids,b.ids)

    def test_no_implicit_repair_or_overwrite(self):
        path=FIXTURES/'issues.xlsx'
        r=self.invoke(path)
        ident=next(f['id'] for f in r['findings'] if f.get('repair'))
        dest=self.root/'copy.xlsx'
        target=['--output',dest,'--fix',ident,'--expect-sha256',r['sha256']]
        self.invoke(path,*target,fail=True)
        self.invoke(path,'--apply',*target[:-1],'0'*64,fail=True)
        self.assertFalse(dest.exists())
        dest.write_bytes(b'keep me')
        self.invoke(path,'--apply',*target,fail=True)
        self.assertEqual(dest.read_bytes(),b'keep me')
        self.invoke(path,'--apply','--output',path,'--fix',ident,'--expect-sha256',r['sha256'],fail=True)
        self.assertEqual(sha256(path.read_bytes()).hexdigest(),r['sha256'])

    def test_missing_renderer(self):
        path=FIXTURES/'issues.pptx'
        env=dict(os.environ,PATH='')
        r=self.invoke(path,'--render',env=env)
        self.assertEqual(r['render']['status'],'failed')
        dest=self.root/'copy.pptx'
        self.invoke(path,'--apply','--output',dest,'--fix',next(f['id'] for f in r['findings'] if f.get('repair')),
                    '--expect-sha256',r['sha256'],fail=True,env=env)
        self.assertFalse(dest.exists())

    def test_dtd_refused(self):
        r=inspect('bad.docx',alter('clean.docx',{'word/document.xml':lambda _:b'<!DOCTYPE x><x/>'}),False)
        self.assertEqual(r.report['status'],'blocked')
        self.assertIn('opc.xml',codes(r.report))


if __name__=='__main__':
    unittest.main(verbosity=2)
