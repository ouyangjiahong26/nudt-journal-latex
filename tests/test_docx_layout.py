import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from docx_layout import COLUMN_WIDTH, apply_layout, style_runs


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def read_settings(path: Path) -> etree._Element:
    with zipfile.ZipFile(path) as archive:
        return etree.fromstring(archive.read("word/settings.xml"))


def make_raw_docx(path: Path, keep_compat: bool):
    doc = Document()
    doc.add_paragraph("正文")
    if not keep_compat:
        settings = doc.settings.element
        compat = settings.find(qn("w:compat"))
        if compat is not None:
            settings.remove(compat)
    doc.save(path)


def add_object(paragraph, height=None, position=None):
    run = paragraph.add_run()
    if position is not None:
        pos = OxmlElement("w:position")
        pos.set(qn("w:val"), str(position))
        run._r.get_or_add_rPr().append(pos)
    obj = OxmlElement("w:object")
    if height is not None:
        shape = etree.SubElement(obj, "{urn:schemas-microsoft-com:vml}shape")
        shape.set("style", "width:10pt;height:" + str(height) + "pt")
    run._r.append(obj)
    return run


def body_paragraphs(path):
    with zipfile.ZipFile(path) as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    return root.findall(W + "body/" + W + "p")


def instructions(paragraph):
    return [e.text.strip() for e in paragraph.findall(".//" + W + "instrText")]


class DocxLayoutSettingsTest(unittest.TestCase):
    def test_adds_footnote_compat_before_rsids_when_missing(self):
        with tempfile.TemporaryDirectory() as tmp:
            raw = Path(tmp) / "raw.docx"
            out = Path(tmp) / "out.docx"
            make_raw_docx(raw, keep_compat=False)
            apply_layout(raw, out, {})

            settings = read_settings(out)
            compat = settings.find(qn("w:compat"))
            self.assertIsNotNone(compat)
            self.assertIsNotNone(compat.find(qn("w:footnoteLayoutLikeWW8")))
            tags = [etree.QName(child).localname for child in settings]
            self.assertLess(tags.index("compat"), tags.index("rsids"))

    def test_preserves_existing_compat_and_settings(self):
        with tempfile.TemporaryDirectory() as tmp:
            raw = Path(tmp) / "raw.docx"
            out = Path(tmp) / "out.docx"
            make_raw_docx(raw, keep_compat=True)
            before = read_settings(raw)
            before_compat = before.find(qn("w:compat"))
            before_tags = [etree.QName(child).localname for child in before_compat]
            apply_layout(raw, out, {})

            settings = read_settings(out)
            compat = settings.find(qn("w:compat"))
            self.assertIsNotNone(compat.find(qn("w:footnoteLayoutLikeWW8")))
            after_tags = [etree.QName(child).localname for child in compat]
            for tag in before_tags:
                self.assertIn(tag, after_tags)
            settings_names = [etree.QName(child).localname for child in settings]
            for tag in ("zoom", "defaultTabStop", "themeFontLang", "clrSchemeMapping"):
                self.assertIn(tag, settings_names)


class EquationNumberingTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def build(self):
        doc = Document()
        doc.add_paragraph("题名段落")
        inline = doc.add_paragraph()
        inline.add_run("行内公式 ")
        add_object(inline)
        inline.add_run(" 与正文混排。")
        first = doc.add_paragraph()
        add_object(first)
        second = doc.add_paragraph()
        add_object(second)
        raw = Path(self.tmp.name) / "raw.docx"
        out = Path(self.tmp.name) / "out.docx"
        doc.save(raw)
        apply_layout(raw, out, {})
        return body_paragraphs(out)

    def test_display_equations_use_native_numbering_fields(self):
        paragraphs = self.build()
        objects = [p for p in paragraphs if p.findall(".//" + W + "object")]
        self.assertEqual(len(objects), 3)
        inline, first, second = objects
        self.assertFalse(inline.findall(".//" + W + "fldChar"))
        self.assertFalse(
            [b for b in inline.findall(".//" + W + "bookmarkStart")
             if (b.get(W + "name") or "").startswith("ZEqnNum")],
            "行内公式段落不应带有 ZEqnNum 书签",
        )
        for paragraph, number in ((first, "1"), (second, "2")):
            self.assertEqual(
                instructions(paragraph),
                ["MACROBUTTON MTPlaceRef", "SEQ MTEqn \\h", "SEQ MTEqn \\c \\* ARABIC"],
            )
            kinds = [f.get(W + "fldCharType") for f in paragraph.findall(".//" + W + "fldChar")]
            self.assertEqual(
                kinds,
                ["begin", "begin", "separate", "end", "begin", "separate", "end", "end"],
            )
            names = [
                b.get(W + "name")
                for b in paragraph.findall(".//" + W + "bookmarkStart")
                if (b.get(W + "name") or "").startswith("ZEqnNum")
            ]
            self.assertEqual(len(names), 1)
            self.assertTrue(names[0].startswith("ZEqnNum"))
            texts = [t.text or "" for t in paragraph.findall(".//" + W + "t")]
            self.assertIn(number, texts)

    def test_number_settings_and_visible_number_style(self):
        paragraphs = self.build()
        first = paragraphs[0]
        starts = first.findall(W + "bookmarkStart")
        settings = [b for b in starts if b.get(W + "name") == "MTNumberSettings"]
        self.assertEqual(len(settings), 1)
        settings_id = settings[0].get(W + "id")
        self.assertTrue(first.findall(W + "bookmarkEnd[@w:id='" + settings_id + "']",
                                      {"w": W[1:-1]}))
        texts = first.findall(".//" + W + "t")
        setting_text = [t for t in texts if t.text == "MTNumberStyle=plain;MTNumberSide=right"]
        self.assertEqual(len(setting_text), 1)
        run = setting_text[0].getparent()
        self.assertIsNotNone(run.find(W + "rPr/" + W + "vanish"))

        objects = [p for p in paragraphs if p.findall(".//" + W + "object")]
        _, first_eq, second_eq = objects
        all_ids = []
        all_names = []
        for paragraph in (first, first_eq, second_eq):
            for start in paragraph.findall(".//" + W + "bookmarkStart"):
                all_ids.append(start.get(W + "id"))
                all_names.append(start.get(W + "name"))
        self.assertEqual(len(all_ids), len(set(all_ids)))
        self.assertEqual(len(all_names), len(set(all_names)))

        visible_runs = []
        hidden_runs = []
        for paragraph, number in ((first_eq, "1"), (second_eq, "2")):
            children = [etree.QName(c).localname for c in paragraph if etree.QName(c).localname != "pPr"]
            start_index = next(i for i, tag in enumerate(children) if tag == "bookmarkStart")
            end_index = next(i for i, tag in enumerate(children) if tag == "bookmarkEnd")
            self.assertLess(start_index, end_index)
            for run in paragraph.findall(W + "r"):
                text_el = run.find(W + "t")
                if text_el is not None and text_el.text == number:
                    if run.find(W + "rPr/" + W + "vanish") is not None:
                        hidden_runs.append(run)
                    else:
                        visible_runs.append(run)
            for marker in ("(", ")"):
                marker_runs = [
                    run for run in paragraph.findall(W + "r")
                    if run.find(W + "t") is not None and run.find(W + "t").text == marker
                ]
                self.assertEqual(len(marker_runs), 1)
                visible_runs.extend(marker_runs)
        self.assertEqual(len(hidden_runs), 2)
        self.assertEqual(len(visible_runs), 6)
        for run in visible_runs:
            rPr = run.find(W + "rPr")
            self.assertIsNotNone(rPr)
            fonts = rPr.find(W + "rFonts")
            self.assertEqual(fonts.get(W + "ascii"), "Times New Roman")
            sz = rPr.find(W + "sz")
            self.assertEqual(sz.get(W + "val"), "18")


def run_position(run):
    pos = run.find(W + "rPr/" + W + "position")
    return pos.get(W + "val") if pos is not None else None


class EquationBaselineOffsetTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def layout(self, build):
        doc = Document()
        doc.add_paragraph("题名段落")
        build(doc)
        raw = Path(self.tmp.name) / "raw.docx"
        out = Path(self.tmp.name) / "out.docx"
        doc.save(raw)
        apply_layout(raw, out, {})
        return body_paragraphs(out)

    @staticmethod
    def object_runs(paragraph):
        return [run for run in paragraph.findall(W + "r") if run.find(W + "object") is not None]

    def test_display_equation_object_position_follows_shape_height(self):
        def build(doc):
            paragraph = doc.add_paragraph()
            add_object(paragraph, height=89.5)

        paragraphs = self.layout(build)
        runs = [r for p in paragraphs for r in self.object_runs(p)]
        self.assertEqual(len(runs), 1)
        self.assertEqual(run_position(runs[0]), "-143")

    def test_multiple_display_objects_use_their_own_heights(self):
        def build(doc):
            paragraph = doc.add_paragraph()
            add_object(paragraph, height=15.0)
            add_object(paragraph, height=30.0)

        paragraphs = self.layout(build)
        runs = [r for p in paragraphs for r in self.object_runs(p)]
        self.assertEqual([run_position(r) for r in runs], ["-24", "-48"])

    def test_inline_equation_offsets_are_left_unchanged(self):
        def build(doc):
            paragraph = doc.add_paragraph()
            paragraph.add_run("行内公式 ")
            add_object(paragraph, height=15.0, position=-11)
            add_object(paragraph, height=30.0)
            paragraph.add_run(" 与正文混排。")

        paragraphs = self.layout(build)
        runs = [r for p in paragraphs for r in self.object_runs(p)]
        self.assertEqual([run_position(r) for r in runs], ["-11", None])

    def test_display_object_without_shape_height_is_left_alone(self):
        def build(doc):
            paragraph = doc.add_paragraph()
            add_object(paragraph)
            paragraph = doc.add_paragraph()
            add_object(paragraph, height=12.0)

        paragraphs = self.layout(build)
        runs = [r for p in paragraphs for r in self.object_runs(p)]
        self.assertEqual([run_position(r) for r in runs], [None, "-19"])


def make_table_docx(path: Path):
    doc = Document()
    doc.add_paragraph("正文")
    tbl = OxmlElement("w:tbl")

    def add_row(cells):
        tr = OxmlElement("w:tr")
        for text, span, vmerge in cells:
            tc = OxmlElement("w:tc")
            tcPr = OxmlElement("w:tcPr")
            if span is not None:
                grid_span = OxmlElement("w:gridSpan")
                grid_span.set(qn("w:val"), str(span))
                tcPr.append(grid_span)
            if vmerge is not None:
                vm = OxmlElement("w:vMerge")
                if vmerge:
                    vm.set(qn("w:val"), vmerge)
                tcPr.append(vm)
            tc.append(tcPr)
            p = OxmlElement("w:p")
            r = OxmlElement("w:r")
            t = OxmlElement("w:t")
            t.text = text
            r.append(t)
            p.append(r)
            tc.append(p)
            tr.append(tc)
        return tr

    tbl.append(add_row([("跨列表头", 2, None), ("另一跨列", 2, None)]))
    tbl.append(add_row([("纵向", None, "restart"), ("A", None, None), ("B", None, None), ("C", None, None)]))
    tbl.append(add_row([("", 1, "continue"), ("D", None, None), ("E", None, None), ("F", None, None)]))
    doc.element.body.append(tbl)
    doc.save(path)


def table_xml(path):
    with zipfile.ZipFile(path) as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    return root.find(".//" + W + "tbl")


def tc_width(tc):
    tcW = tc.find(W + "tcPr/" + W + "tcW")
    return int(tcW.get(W + "w"))


class TableGridSpanTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        raw = Path(self.tmp.name) / "raw.docx"
        out = Path(self.tmp.name) / "out.docx"
        make_table_docx(raw)
        apply_layout(raw, out, {})
        self.tbl = table_xml(out)

    def grid_widths(self):
        grid = self.tbl.find(W + "tblGrid")
        return [int(col.get(W + "w")) for col in grid.findall(W + "gridCol")]

    def test_grid_columns_accumulate_grid_span(self):
        widths = self.grid_widths()
        self.assertEqual(len(widths), 4)
        self.assertEqual(sum(widths), COLUMN_WIDTH)

    def test_spanning_cell_width_is_sum_of_spanned_columns(self):
        widths = self.grid_widths()
        rows = self.tbl.findall(W + "tr")
        header = rows[0].findall(W + "tc")
        self.assertEqual(tc_width(header[0]), widths[0] + widths[1])
        self.assertEqual(tc_width(header[1]), widths[2] + widths[3])
        body = rows[1].findall(W + "tc")
        for index, tc in enumerate(body):
            self.assertEqual(tc_width(tc), widths[index])
        continuation = rows[2].findall(W + "tc")
        for index, tc in enumerate(continuation):
            self.assertEqual(tc_width(tc), widths[index])

    def test_vertical_merge_is_preserved(self):
        rows = self.tbl.findall(W + "tr")
        self.assertEqual(len(rows), 3)
        restart = rows[1].findall(W + "tc")[0].find(W + "tcPr/" + W + "vMerge")
        cont = rows[2].findall(W + "tc")[0].find(W + "tcPr/" + W + "vMerge")
        self.assertIsNotNone(restart)
        self.assertEqual(restart.get(W + "val"), "restart")
        self.assertIsNotNone(cont)
        self.assertIn(cont.get(W + "val"), (None, "continue"))


class AuthorsFootnoteTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def layout_authors(self, runs):
        doc = Document()
        doc.add_paragraph("NUDTTOK_DOI doi: 10.0000/test")
        paragraph = doc.add_paragraph()
        paragraph.add_run("NUDTTOK_AUTHORS ")
        for text, superscript in runs:
            run = paragraph.add_run(text)
            if superscript:
                run.font.superscript = True
        doc.add_paragraph("正文")
        raw = Path(self.tmp.name) / "raw.docx"
        out = Path(self.tmp.name) / "out.docx"
        doc.save(raw)
        apply_layout(raw, out, {"correspondingauthor": "胡佳鑫"})
        for candidate in body_paragraphs(out):
            text = self.paragraph_text(candidate)
            if "镡美辰" in text:
                return candidate
        self.fail("找不到作者行段落")

    @staticmethod
    def paragraph_text(paragraph):
        return "".join(t.text or "" for t in paragraph.findall(".//" + W + "t"))

    @staticmethod
    def run_text(run):
        return "".join(t.text or "" for t in run.findall(".//" + W + "t"))

    def footnote_mark_runs(self, paragraph):
        runs = paragraph.findall(W + "r")
        ref_index = next(
            i for i, run in enumerate(runs)
            if run.find(W + "footnoteReference") is not None
        )
        ref = runs[ref_index].find(W + "footnoteReference")
        self.assertEqual(ref.get(W + "customMarkFollows"), "1")
        self.assertEqual(ref.get(W + "id"), "2")
        star_run = runs[ref_index + 1]
        self.assertEqual(self.run_text(star_run), "*")
        vert = star_run.find(W + "rPr/" + W + "vertAlign")
        self.assertIsNotNone(vert)
        self.assertEqual(vert.get(W + "val"), "superscript")
        return runs, ref_index

    def test_middle_author_star_stays_after_corresponding_author(self):
        paragraph = self.layout_authors([
            ("镡美辰，胡佳鑫", False),
            ("*", True),
            ("，杨乐平，朱彦伟", False),
        ])
        self.assertEqual(
            self.paragraph_text(paragraph), "镡美辰，胡佳鑫*，杨乐平，朱彦伟"
        )
        runs, ref_index = self.footnote_mark_runs(paragraph)
        before = "".join(self.run_text(run) for run in runs[:ref_index])
        after = "".join(self.run_text(run) for run in runs[ref_index + 2:])
        self.assertTrue(before.endswith("胡佳鑫"))
        self.assertTrue(after.startswith("，杨乐平，朱彦伟"))

    def test_last_author_star_remains_at_end(self):
        paragraph = self.layout_authors([
            ("镡美辰，杨乐平，胡佳鑫", False),
            ("1,2*", True),
        ])
        self.assertEqual(
            self.paragraph_text(paragraph), "镡美辰，杨乐平，胡佳鑫1,2*"
        )
        runs, ref_index = self.footnote_mark_runs(paragraph)
        before = "".join(self.run_text(run) for run in runs[:ref_index])
        after = "".join(self.run_text(run) for run in runs[ref_index + 2:])
        self.assertEqual(before, "镡美辰，杨乐平，胡佳鑫1,2")
        self.assertEqual(after, "")
        unit_run = next(run for run in runs if self.run_text(run) == "1,2")
        vert = unit_run.find(W + "rPr/" + W + "vertAlign")
        self.assertIsNotNone(vert)
        self.assertEqual(vert.get(W + "val"), "superscript")

    def test_without_star_appends_footnote_at_end(self):
        paragraph = self.layout_authors([
            ("镡美辰，胡佳鑫，杨乐平，朱彦伟", False),
        ])
        self.assertEqual(
            self.paragraph_text(paragraph), "镡美辰，胡佳鑫，杨乐平，朱彦伟*"
        )
        runs, ref_index = self.footnote_mark_runs(paragraph)
        before = "".join(self.run_text(run) for run in runs[:ref_index])
        after = "".join(self.run_text(run) for run in runs[ref_index + 2:])
        self.assertEqual(before, "镡美辰，胡佳鑫，杨乐平，朱彦伟")
        self.assertEqual(after, "")


class HyperlinkStyleTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def layout_reference(self):
        from docx.opc.constants import RELATIONSHIP_TYPE as RT

        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("NUDTTOK_REF ")
        paragraph.add_run("作者. 文献[EB/OL]. ")
        rid = doc.part.relate_to(
            "https://example.com/path", RT.HYPERLINK, is_external=True
        )
        hyperlink = OxmlElement("w:hyperlink")
        hyperlink.set(qn("r:id"), rid)
        run = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rStyle = OxmlElement("w:rStyle")
        rStyle.set(qn("w:val"), "Hyperlink")
        rPr.append(rStyle)
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        rPr.append(u)
        run.append(rPr)
        t = OxmlElement("w:t")
        t.text = "https://example.com/path"
        run.append(t)
        hyperlink.append(run)
        paragraph._p.append(hyperlink)
        raw = Path(self.tmp.name) / "raw.docx"
        out = Path(self.tmp.name) / "out.docx"
        doc.save(raw)
        apply_layout(raw, out, {})
        target = None
        for candidate in body_paragraphs(out):
            text = "".join(t.text or "" for t in candidate.findall(".//" + W + "t"))
            if "example.com" in text:
                target = candidate
                break
        self.assertIsNotNone(target)
        return target, rid, out

    def test_hyperlink_run_uses_paragraph_font_and_color(self):
        paragraph, _, _ = self.layout_reference()
        hyperlink = paragraph.find(W + "hyperlink")
        self.assertIsNotNone(hyperlink)
        rPr = hyperlink.find(W + "r/" + W + "rPr")
        self.assertIsNotNone(rPr)
        self.assertIsNone(rPr.find(W + "rStyle"))
        self.assertIsNone(rPr.find(W + "u"))
        fonts = rPr.find(W + "rFonts")
        self.assertEqual(fonts.get(W + "ascii"), "Times New Roman")
        self.assertEqual(fonts.get(W + "hAnsi"), "Times New Roman")
        self.assertEqual(fonts.get(W + "eastAsia"), "宋体")
        self.assertEqual(rPr.find(W + "sz").get(W + "val"), "18")
        self.assertEqual(rPr.find(W + "color").get(W + "val"), "000000")

    def test_hyperlink_run_inherits_bold_and_italic(self):
        doc = Document()
        paragraph = doc.add_paragraph()
        hyperlink = OxmlElement("w:hyperlink")
        run = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rStyle = OxmlElement("w:rStyle")
        rStyle.set(qn("w:val"), "Hyperlink")
        rPr.append(rStyle)
        run.append(rPr)
        t = OxmlElement("w:t")
        t.text = "链接文字"
        run.append(t)
        hyperlink.append(run)
        paragraph._p.append(hyperlink)
        style_runs(paragraph, bold=True, italic=True)
        rPr = hyperlink.find(W + "r/" + W + "rPr")
        self.assertIsNotNone(rPr.find(W + "b"))
        self.assertIsNotNone(rPr.find(W + "i"))
        self.assertIsNone(rPr.find(W + "rStyle"))

    def test_hyperlink_relationship_is_preserved(self):
        paragraph, rid, out = self.layout_reference()
        hyperlink = paragraph.find(W + "hyperlink")
        self.assertIsNotNone(hyperlink)
        self.assertEqual(hyperlink.get(qn("r:id")), rid)
        with zipfile.ZipFile(out) as archive:
            rels = etree.fromstring(archive.read("word/_rels/document.xml.rels"))
        rel = next(
            (
                item
                for item in rels.findall(
                    "{http://schemas.openxmlformats.org/package/2006/relationships}"
                    "Relationship"
                )
                if item.get("Id") == rid
            ),
            None,
        )
        self.assertIsNotNone(rel)
        self.assertEqual(rel.get("Target"), "https://example.com/path")
        self.assertEqual(rel.get("TargetMode"), "External")


if __name__ == "__main__":
    unittest.main()
