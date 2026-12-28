"""One JSON record on stdout. Repairs require a checked digest and new path."""
import argparse
import json
import os
from pathlib import Path
import stat
import sys
import tempfile
from zipfile import BadZipFile

sys.path.insert(0, str(Path(__file__).resolve().parent))
try:
    from package_check import Audit, MAIN, MIB, digest, require
    from layout import editor_render, word
    from slides import slides
except ImportError as exc:
    print(json.dumps(dict(schema='officesdk.office-qa/1', status='refused', reason=str(exc))))
    sys.exit(2)


def read_file(path):
    require(path.suffix.lower()[1:] in MAIN, '请选择 DOCX、XLSX 或 PPTX。')
    require(stat.S_ISREG(path.lstat().st_mode), '请选择已保存的普通文件。')
    with path.open('rb') as f:
        blob = f.read(64*MIB + 1)
    require(len(blob) <= 64*MIB, '输入限制为 64 MiB。')
    return blob


def inspect(name, data, visual, editor=False, candidate=None):
    a = Audit(name, Path(name).suffix.lower()[1:], data)
    a.read()
    if not a.blocked:
        try:
            if a.kind == 'xlsx':
                from sheet import sheet
                sheet(a)
            elif a.kind == 'pptx':
                slides(a, native=editor and visual)
            if editor and visual:
                editor_render(a, candidate)
            elif visual:
                from standalone_render import render
                render(a)
            if a.kind == 'docx':
                word(a)
        except (ValueError, BadZipFile, ArithmeticError, KeyError, IndexError) as exc:
            a.fail('opc.invalidValue', a.main, str(exc))
    elif visual:
        a.report['render'] = {'status': 'blocked'}
    a.finish()
    return a


def save_new(destination, content):
    # Same-volume atomic no-clobber publication, never linked to the source.
    with tempfile.TemporaryDirectory(dir=destination.parent, prefix='.office-qa-') as folder:
        temp = Path(folder) / 'checked'
        with temp.open('xb') as f:
            f.write(content)
            f.flush()
            os.fsync(f.fileno())
        os.link(temp, destination)


def evidence(directory, items):
    if directory is None:
        return
    directory.mkdir(mode=0o700)
    for key, audit in items:
        (directory / (key + '.json')).write_text(json.dumps(audit.report,
            ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
        if audit.pdf:
            (directory / (key + '.pdf')).write_bytes(audit.pdf)


def execute(args):
    src = args.file
    blob = read_file(src)
    destination = args.output
    if args.evidence:
        require(not os.path.lexists(args.evidence), '证据目录已存在，请指定新目录。')
    if args.apply:
        require(destination and args.fix and args.expect_sha256, '授权修复需要 --output、--fix 和 --expect-sha256。')
        require(args.expect_sha256 == digest(blob), '原件与检测时版本不一致，请重新检测。')
        require(destination.suffix.lower() == src.suffix.lower() and not os.path.lexists(destination),
                '必须另存到新的同格式文件。')
        require(destination.parent.is_dir(), '另存目录不存在。')
        require(not args.evidence or destination.absolute() != args.evidence.absolute(), '输出路径与证据目录冲突。')
    else:
        require(not (destination or args.fix or args.expect_sha256), '修复须显式传入 --apply。')
    editor = getattr(args, 'editor_render', False)
    a = inspect(src.name, blob, args.render or args.apply, editor)
    if not args.apply:
        evidence(args.evidence, [('check', a)])
        return a.report
    require(not a.blocked and not a.unsafe and not a.report['summary']['truncated'],
            '文件受限、损坏或结果不完整，拒绝自动修复。')
    require(a.pdf or (editor and a.report['render']['status'] == 'rendered'), '原件未成功渲染，未生成副本。')
    require(len(set(args.fix)) == len(args.fix) and all(k in a.fixes for k in args.fix),
            '修复项重复、不可修复或已失效。')
    changed, parts = a.rewrite(args.fix)
    require(len(changed) <= 64*MIB, '副本超出检查范围。')
    after = inspect(destination.name, changed, True, editor, src.with_name('candidate' + src.suffix))
    require((after.pdf or (editor and after.report['render']['status'] == 'rendered'))
            and not after.blocked and not after.unsafe and not after.report['summary']['truncated'],
            '副本复检或渲染失败，未生成副本。')
    if any(item.get('repair') == 'normal-style' and item['id'] in args.fix
           for item in a.report['findings']):
        require(all(item.get('repair') == 'normal-style' for item in a.report['findings']
                    if item['id'] in args.fix), '请将默认样式与计算缓存分轮修复。')
        require(a.report['render'].get('sheetPreviews') and
                a.report['render']['sheetPreviews'] == after.report['render'].get('sheetPreviews'),
                '补充样式改变了导出画面，已拒绝另存。')
    for item in a.report['findings']:
        if item['id'] in args.fix and item.get('repair') == 'fit-default-padding':
            loc = item['location']
            require((loc['slide'],loc['objectId']) in getattr(after, 'verified_ink', ()),
                    '无法确认全部文字均在原文本框内，已停止调整。')
    require(not set(args.fix).intersection(after.ids), '目标问题仍存在，未生成副本。')
    new_issues = after.ids - a.ids
    require(not new_issues, '复检产生新发现，未生成副本 ' + ', '.join(sorted(new_issues)[:5]))
    require(digest(read_file(src)) == digest(blob), '原件已变化，未生成副本。')
    evidence(args.evidence, [('before', a), ('after', after)])
    save_new(destination, changed)
    require(digest(read_file(destination)) == after.report['sha256'], '落盘校验失败，请勿使用副本。')
    return dict(schema='officesdk.office-qa/1', status='copy_verified',
                fixed=args.fix, changedParts=parts, output=str(destination),
                before=a.report, after=after.report)


def main():
    p = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    p.add_argument('file', type=Path)
    p.add_argument('--render', action='store_true', help='Render a trusted saved file in a private local profile')
    p.add_argument('--editor-render', action='store_true', help=argparse.SUPPRESS)
    p.add_argument('--evidence', type=Path, help='New directory for JSON and any rendered PDFs')
    p.add_argument('--apply', action='store_true', help='Explicit approval for the selected fixes')
    p.add_argument('--output', type=Path)
    p.add_argument('--expect-sha256')
    p.add_argument('--fix', action='append', help='One repairable finding id, repeat to select several')
    try:
        report = execute(p.parse_args())
        code = 0
    except (OSError, ImportError, ValueError, BadZipFile, RuntimeError) as exc:
        report = dict(schema='officesdk.office-qa/1', status='refused', reason=str(exc)[:400])
        code = 2
    print(json.dumps(report, ensure_ascii=False, allow_nan=False))
    return code


if __name__ == '__main__':
    sys.exit(main())
