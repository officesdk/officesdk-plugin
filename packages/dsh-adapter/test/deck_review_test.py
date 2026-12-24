"""Run with the Python environment documented by skills/shimo-pptx/scripts/requirements.txt."""
import json
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from pptx import Presentation
from pptx.util import Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/shimo-pptx/scripts"))
import deck_review as pm


class PresentationCopyTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.original = self.root / "exports" / "deck.pptx"
        self.original.parent.mkdir()
        self.out = self.root / "copy.pptx"
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        group = slide.shapes.add_group_shape()
        box = group.shapes.add_textbox(Pt(10), Pt(20), Pt(300), Pt(40))
        box.text = "初稿"
        box.text_frame.paragraphs[0].runs[0].font.size = Pt(20)
        slide.notes_slide.notes_text_frame.text = "原有备注"
        table = slide.shapes.add_table(1, 1, Pt(10), Pt(80), Pt(200), Pt(40))
        table.table.cell(0, 0).text = "12"
        data = CategoryChartData()
        data.categories = ["北区", "南区"]
        data.add_series("销量", (8, 4))
        slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(20), Pt(140), Pt(300), Pt(200), data)
        deck.save(self.original)
        self.sha = pm.digest(self.original.read_bytes())
        self.preview = self.root / "validation/preview"
        self.preview.mkdir(parents=True)
        self.receipt = self.preview / "delivery_receipt.json"
        self.meta = self.preview / "draft_meta.json"
        self.receipt.write_text(json.dumps({"status": "passed", "blocking_count": 0, "pptx_sha256": self.sha}))
        self.meta.write_text(json.dumps({"draft_sha256": self.sha}))

    def test_identity_and_saved_edits(self):
        result = pm.prepare(self.original, self.out, self.root)
        self.assertEqual(len(result["mapped"]), 1)
        self.assertEqual(result["protectedGroups"], [])
        deck = Presentation(self.out)
        self.assertEqual(deck.slides[0].shapes[0].left, Pt(10))
        deck.slides[0].shapes[0].text = "手改"
        deck.save(self.out)
        with self.assertRaisesRegex(ValueError, "unexpected text"):
            pm.verify(self.original, self.out, [])
        ok = pm.verify(self.original, self.out, [{"slide": 1, "from": "初稿", "to": "手改"}])
        for key in ("charts", "tables", "notes", "embeddedBooks"):
            self.assertEqual(ok[key], 1)
        self.assertEqual(pm.digest(self.original.read_bytes()), self.sha)

    def test_reject_overwrite_and_stale_export(self):
        self.out.write_bytes(b"saved")
        with self.assertRaisesRegex(ValueError, "exists"):
            pm.prepare(self.original, self.out, self.root)
        self.assertEqual(self.out.read_bytes(), b"saved")
        self.meta.write_text('{"draft_sha256":"other"}')
        target = self.root / "other.pptx"
        with self.assertRaisesRegex(ValueError, "Stale"):
            pm.prepare(self.original, target, self.root)
        self.receipt.write_text('{"status":"failed","blocking_count":1}')
        with self.assertRaisesRegex(ValueError, "project export failed validation"):
            pm.prepare(self.original, target, self.root)
        self.assertFalse(target.exists())

    def test_protected_animation_and_transform(self):
        for case in ("animated", "rotated", "multiple", "connected", "locked"):
            pkg = pm.parts(self.original)
            name = pm.slide_paths(pkg)[0]
            root = pm.parse(pkg[name])
            g = root.find(".//p:grpSp", pm.NS)
            gid = g.find("p:nvGrpSpPr/p:cNvPr", pm.NS).get("id")
            if case == "animated":
                pm.ET.SubElement(root, "{%s}spTgt" % pm.NS["p"], spid=gid)
            elif case == "rotated":
                g.find("p:grpSpPr/a:xfrm", pm.NS).set("rot", "1800000")
            elif case == "multiple":
                from copy import deepcopy
                extra = deepcopy(g.find("p:sp", pm.NS))
                extra.find("p:nvSpPr/p:cNvPr", pm.NS).set("id", "200")
                g.append(extra)
            elif case == "connected":
                pm.ET.SubElement(root, "{%s}stCxn" % pm.NS["a"], id=gid, idx="0")
            elif case == "locked":
                pm.ET.SubElement(g.find("p:nvGrpSpPr/p:cNvGrpSpPr", pm.NS),
                                 "{%s}grpSpLocks" % pm.NS["a"], noUngrp="1")
            pkg[name] = pm.encode(root)
            source = self.root / (case + ".pptx")
            pm.commit(source, pkg)
            output = self.root / (case + "-copy.pptx")
            result = pm.prepare(source, output)
            self.assertEqual(result["mapped"], [], case)
            self.assertEqual(result["protectedGroups"], [{"slide": 1, "group": gid}])
            self.assertEqual(pm.parts(output)[name], pkg[name])

    def test_detect_unintended_changes(self):
        for case in ("tables", "notes", "workbook", "charts"):
            pkg = pm.parts(self.original)
            if case == "workbook":
                from openpyxl import load_workbook
                from io import BytesIO
                name = next(k for k in pkg if k.endswith(".xlsx"))
                wb = load_workbook(BytesIO(pkg[name]))
                wb.active["B2"] = 99
                buf = BytesIO()
                wb.save(buf)
                wb.close()
                pkg[name] = buf.getvalue()
            elif case == "charts":
                name = "ppt/charts/chart1.xml"
                pkg[name] = pkg[name].replace(b">8<", b">9<")
            elif case == "notes":
                name = "ppt/notesSlides/notesSlide1.xml"
                pkg[name] = pkg[name].replace("原有备注".encode(), b"changed")
            else:
                name = "ppt/slides/slide1.xml"
                pkg[name] = pkg[name].replace(b">12<", b">22<")
            copy = self.root / (case + ".pptx")
            pm.commit(copy, pkg)
            with self.assertRaisesRegex(ValueError, case):
                pm.verify(self.original, copy, [])

    def test_review_counts_explicit_and_missing_sizes(self):
        stats = pm.review(self.original)["typography"]
        self.assertEqual(stats["p50_pt"], 20)
        self.assertEqual(stats["total_visible_chars"], 4)
        self.assertEqual(stats["unresolved_chars"], 2)


if __name__ == "__main__":
    unittest.main()
