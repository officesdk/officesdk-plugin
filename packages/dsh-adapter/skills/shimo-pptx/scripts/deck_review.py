"""Prepare an editable copy of a selected PPTX file and verify the saved changes.
The original presentation remains unchanged.
"""
import argparse
import hashlib
import json
import sys
from collections import Counter
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile, ZipFile

if sys.flags.isolated:
    sys.path.insert(0, str(Path(__file__).resolve().parent))

from lxml import etree as ET
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from native import check, commit, encode, parts, parse, slide_paths
from revisions import audit
from typography_summary import summarize_typography
from compose_pptx import NS


def digest(blob):
    return hashlib.sha256(blob).hexdigest()


def source(path, project):
    check(path.suffix.lower() == ".pptx" and path.is_file(), "Select a .pptx file")
    check(path.stat().st_size <= 256 * 1024**2, "Presentation exceeds 256 MiB")
    blob = path.read_bytes()
    if project:
        # Never pick a file by modification time or execute commands from reports.
        check(path.resolve().parent == (project / "exports").resolve(), "Not this project's export")
        preview = project / "validation" / "preview"
        receipt = json.loads((preview / "delivery_receipt.json").read_text("utf-8"))
        meta = json.loads((preview / "draft_meta.json").read_text("utf-8"))
        check(isinstance(receipt, dict) and isinstance(meta, dict), "Bad project metadata")
        check(receipt.get("status") == "passed" and receipt.get("blocking_count") == 0,
              "The project export failed validation. Check the delivery receipt.")
        check(receipt.get("pptx_sha256") == meta.get("draft_sha256") == digest(blob),
              "Stale export or changed deck. Check the latest saved version.")
    return blob


def editable_child(group, linked):
    # rc.33 exposes a Group's aggregate text, but writing its textFrame creates
    # invalid MOP. Only unwrap an inert identity group with ONE plain text box.
    if len(group) != 3 or group.attrib:
        return None
    nv = group.find("p:nvGrpSpPr", NS)
    style = group.find("p:grpSpPr", NS)
    box = group.find("p:sp", NS)
    if nv is None or style is None or box is None or len(nv) != 3 or nv.attrib:
        return None
    label = nv.find("p:cNvPr", NS)
    if (label is None or label.get("id") is None or label.get("id") in linked
            or set(label.attrib) - {"id", "name"} or len(label)
            or any(len(n) or n.attrib for n in nv if n is not label)):
        return None
    xf = style.find("a:xfrm", NS)
    if len(style) != 1 or style.attrib or xf is None or len(xf) != 4 or xf.attrib:
        return None
    for parent, child in (("off", "chOff"), ("ext", "chExt")):
        p, c = xf.find("a:" + parent, NS), xf.find("a:" + child, NS)
        if p is None or c is None or p.attrib != c.attrib:
            return None
    spec = box.find("p:nvSpPr/p:cNvSpPr", NS)
    ident = box.find("p:nvSpPr/p:cNvPr", NS)
    if (ident is None or not ident.get("id") or ident.get("id") == label.get("id")
            or spec is None or spec.get("txBox") not in ("1", "true")
            or box.find("p:txBody//a:t", NS) is None):
        return None
    return box


def prepare(path, destination, project=None):
    check(destination.suffix.lower() == ".pptx", "Use a new .pptx path")
    check(not destination.exists() and not destination.is_symlink(), "Output already exists")
    blob = source(path, project)
    package = parts(BytesIO(blob))
    check(not any(k.lower().startswith("_xmlsignatures/") for k in package),
          "Cannot adapt a signed presentation")
    paths = slide_paths(package)
    check(paths and len(set(paths)) == len(paths), "Invalid slide order")
    mapped, protected = [], []
    for number, member in enumerate(paths, 1):
        root = parse(package[member])
        tree = root.find("p:cSld/p:spTree", NS)
        check(tree is not None, "Missing slide shape tree")
        linked = set(root.xpath("//@spid | //@spId | //a:stCxn/@id | //a:endCxn/@id",
                                namespaces=NS))
        changed = False
        for group in tree.findall("p:grpSp", NS):
            if group.find(".//a:t", NS) is None:
                continue
            meta = group.find("p:nvGrpSpPr/p:cNvPr", NS)
            item = dict(slide=number, group=meta.get("id") if meta is not None else None)
            child = editable_child(group, linked)
            if child is None:
                protected.append(item)
                continue
            mapped.append(dict(item, textBox=child.find("p:nvSpPr/p:cNvPr", NS).get("id")))
            tree.replace(group, child)
            changed = True
        if changed:
            package[member] = encode(root)
    with BytesIO() as tmp:
        with ZipFile(tmp, "w") as archive:
            for name, data in package.items():
                archive.writestr(name, data)
        report = audit(tmp)
    check(not report["errors"], str(report["errors"]))
    check(digest(path.read_bytes()) == digest(blob), "Source changed, please read again")
    commit(destination, package)
    return dict(path=str(destination.resolve()), slides=len(paths), sourceSha256=digest(blob),
                sha256=digest(destination.read_bytes()), mapped=mapped,
                protectedGroups=protected, warnings=report["warnings"])


def review(path):
    """Estimate type density from saved slide and table runs, without guessing theme sizes."""
    package = parts(path)
    histograms = {}
    for number, member in enumerate(slide_paths(package), 1):
        root = parse(package[member])
        counts = Counter()
        for paragraph in root.iterfind(".//a:p", NS):
            default = paragraph.find("a:pPr/a:defRPr", NS)
            for run in paragraph:
                t = run.find("a:t", NS)
                if t is None or not t.text:
                    continue
                fmt = run.find("a:rPr", NS)
                sz = fmt.get("sz") if fmt is not None else None
                if sz is None and default is not None:
                    sz = default.get("sz")
                counts[int(sz) / 100 if sz else None] += len("".join(t.text.split()))
        histograms[number] = counts
    check(histograms, "No slides")
    return dict(slides=len(histograms),
                typography=summarize_typography(histograms, include_unresolved=True))


def workbook_data(blob):
    from openpyxl import load_workbook

    with ZipFile(BytesIO(blob)) as z:
        check(sum(m.file_size for m in z.infolist()) < 128 * 1024**2, "Embedded workbook too large")
    wb = load_workbook(BytesIO(blob), read_only=True, keep_links=False, data_only=False)
    try:
        result = []
        for sheet in wb:
            sheet.calculate_dimension(force=True)
            check(sheet.max_row and sheet.max_column and sheet.max_row * sheet.max_column < 500000,
                  "Check embedded workbook dimensions separately")
            result.append(tuple(tuple(row) for row in sheet.values))
        return tuple(result)
    finally:
        wb.close()


def fingerprint(path):
    package = parts(path)
    report = audit(path)
    check(not report["errors"], str(report["errors"]))
    pages = []
    for slide in Presentation(str(path)).slides:
        text, charts, tables = [], [], []

        def collect(objects):
            for shape in objects:
                if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                    collect(shape.shapes)
                elif shape.has_table:
                    tables.append([[cell.text for cell in row.cells] for row in shape.table.rows])
                elif shape.has_chart:
                    chart = shape.chart
                    charts.append((str(chart.chart_type),
                                   tuple(tuple(cat.label for cat in p.categories) for p in chart.plots),
                                   tuple((s.name, tuple(s.values)) for s in chart.series)))
                elif shape.has_text_frame:
                    text.extend(p.text for p in shape.text_frame.paragraphs if p.text)
        collect(slide.shapes)
        notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        pages.append(dict(text=text, charts=charts, tables=tables, notes=notes.text if notes else ""))
    books = sorted(repr(workbook_data(b)) for k, b in package.items() if k.lower().endswith(".xlsx"))
    return pages, books, report


def verify(original, saved, changes):
    left, before, prior = fingerprint(original)
    right, after, report = fingerprint(saved)
    check(len(left) == len(right), "Slide count changed")
    check(before == after, "Embedded workbook values or formulas changed")
    check(isinstance(changes, list), "Expected an array of paragraph changes")
    for edit in changes:
        check(isinstance(edit, dict) and all(isinstance(edit.get(k), str) and edit[k]
                                             for k in ("from", "to")), "Invalid paragraph change")
        number = edit["slide"]
        check(type(number) is int and 1 <= number <= len(left), "Unknown slide")
        texts = left[number - 1]["text"]
        check(texts.count(edit["from"]) == 1, "Expected one matching source paragraph")
        texts[texts.index(edit["from"])] = edit["to"]
    for i, (wanted, got) in enumerate(zip(left, right), 1):
        for category in wanted:
            check(wanted[category] == got[category], f"Slide {i}: unexpected {category} change")
        for key in ("clicks", "transition"):
            check(prior["pages"][i-1][key] == report["pages"][i-1][key], f"Slide {i}: changed {key}")
    return dict(slides=len(right), changes=len(changes), embeddedBooks=len(after),
                charts=sum(len(p["charts"]) for p in right), tables=sum(len(p["tables"]) for p in right),
                notes=report["notes"], warnings=report["warnings"])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    cmds = parser.add_subparsers(dest="task", required=True)
    rev = cmds.add_parser("review", help="Review type sizes and dense slides in a saved deck")
    rev.add_argument("path", type=Path)
    prep = cmds.add_parser("prepare")
    prep.add_argument("source", type=Path)
    prep.add_argument("out", type=Path)
    prep.add_argument("--project", type=Path, help="Check the exported presentation against the project delivery receipt")
    verify_cmd = cmds.add_parser("verify")
    verify_cmd.add_argument("original", type=Path)
    verify_cmd.add_argument("saved", type=Path)
    verify_cmd.add_argument("--changes", type=Path, help="JSON list of allowed full paragraph replacements")
    args = parser.parse_args()
    if args.task == "review":
        return review(args.path)
    if args.task == "prepare":
        return prepare(args.source, args.out, args.project)
    changes = json.loads(args.changes.read_text("utf-8-sig")) if args.changes else []
    return verify(args.original, args.saved, changes)


if __name__ == "__main__":
    try:
        print(json.dumps(dict(ok=True, **main()), ensure_ascii=False))
    except (OSError, ValueError, KeyError, TypeError, BadZipFile, ET.XMLSyntaxError, NotImplementedError) as exc:
        print(json.dumps(dict(ok=False, error=str(exc)), ensure_ascii=False), file=sys.stderr)
        sys.exit(1)
