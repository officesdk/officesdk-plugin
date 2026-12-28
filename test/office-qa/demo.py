"""Exercise the selected Skill on bundled synthetic files only. Each run uses a new output."""
import json
from pathlib import Path
import shutil
import subprocess
import sys
from hashlib import sha256
from zipfile import ZipFile

from lxml import etree as ET
from openpyxl import load_workbook

skill, target = [Path(p).resolve() for p in sys.argv[1:]]
script = skill / 'scripts/office_qa.py'
fixtures = Path(__file__).resolve().parent / 'fixtures'
target.mkdir(mode=0o700)
expected = {'docx': {'word.tableOverflow','word.pageBreaks','word.styleOutlier','word.fixedRow',
                     'word.blankPage','word.splitRow'},
            'xlsx': {'excel.errorValue','excel.calcError','excel.brokenReference','excel.staleCache',
                     'excel.missingCache'},
            'pptx': {'ppt.outside','ppt.textOverflow','ppt.overlap','ppt.alignment','ppt.contrast',
                     'ppt.smallFont'}}


def run(source, *options):
    result = subprocess.run([sys.executable, '-IB', str(script), str(source), *map(str, options)],
                            text=True, capture_output=True, timeout=155)
    assert result.returncode == 0, (result.stderr, result.stdout)
    return json.loads(result.stdout)


for ext, rules in expected.items():
    src = target / ('issues.' + ext)
    clean = target / ('clean.' + ext)
    out = target / ('checked.' + ext)
    for file in (src, clean):
        shutil.copyfile(fixtures / file.name, file)
    ok = run(clean, '--render', '--evidence', target / ('clean-' + ext))
    assert ok['status'] == 'no_findings' and ok['render']['status'] == 'rendered', ok
    initial = run(src)
    assert initial['render']['status'] == 'not_requested'
    fixes = [i['id'] for i in initial['findings'] if i.get('repair')]
    assert len(fixes) == (2 if ext == 'xlsx' else 1)
    verified = run(src, '--apply', '--expect-sha256', initial['sha256'], '--output', out,
                   '--evidence', target / ext, *[arg for k in fixes for arg in ['--fix', k]])
    assert verified['status'] == 'copy_verified', verified
    before, after = verified['before'], verified['after']
    assert {i['code'] for i in before['findings']} == rules, before
    assert before['sha256'] == sha256(src.read_bytes()).hexdigest() == sha256((fixtures / src.name).read_bytes()).hexdigest()
    assert after['sha256'] == sha256(out.read_bytes()).hexdigest()
    assert after['summary']['repairable'] == 0
    for phase in ('before','after'):
        pdf = target / ext / (phase + '.pdf')
        assert verified[phase]['render']['pdfSha256'] == sha256(pdf.read_bytes()).hexdigest()
    with ZipFile(src) as z1, ZipFile(out) as z2:
        assert z1.namelist() == z2.namelist() and z2.testzip() is None
        touched = [k for k in z1.namelist() if z1.read(k) != z2.read(k)]
        assert touched == verified['changedParts'] and len(touched) == 1
        x1, x2 = [ET.fromstring(z.read(touched[0])) for z in (z1, z2)]
        for element in ('t','f'):
            assert [el.text for el in x1.findall('.//{*}'+element)] == [el.text for el in x2.findall('.//{*}'+element)]
        if ext == 'docx':
            assert x2.findall('.//{*}trHeight')[1].get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hRule') == 'atLeast'
        if ext == 'pptx':
            assert int(x2.findall('.//{*}sp/{*}spPr/{*}xfrm/{*}off')[-1].get('x')) == 668*12700
    if ext == 'xlsx':
        book = load_workbook(out, data_only=True)
        values = book['Sales']
        assert [values[k].value for k in ['D4','D6','D7','D8']] == [252, '#DIV/0!', '#REF!', 25.2]
        assert load_workbook(out)['Sales']['D4'].value == '=SUM(D2:D3)'
    (target / ext / 'verification.json').write_text(json.dumps(verified, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
    print(ext, 'verified', len(before['findings']), '->', len(after['findings']), touched, flush=True)
