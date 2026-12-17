import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from docx_layout import apply_layout


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def body_paragraphs(path: Path):
    with zipfile.ZipFile(path) as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    return root.findall(W + "body/" + W + "p")


def paragraph_text(paragraph):
    return "".join(t.text or "" for t in paragraph.findall(".//" + W + "t"))


class SubcaptionLayoutTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def build(self):
        doc = Document()
        doc.add_paragraph("题名段落")
        doc.add_paragraph("NUDTTOK_SUBCAP (a) 同轨道不同相位")
        doc.add_paragraph("NUDTTOK_FIGCAP_ZH 总图题")
        doc.add_paragraph("NUDTTOK_FIGCAP_EN General caption")
        raw = Path(self.tmp.name) / "raw.docx"
        out = Path(self.tmp.name) / "out.docx"
        doc.save(raw)
        apply_layout(raw, out, {})
        return body_paragraphs(out)

    def test_subcaption_is_centered_9pt_kept_with_next_and_has_no_prefix(self):
        paragraphs = self.build()
        sub = next(p for p in paragraphs if "(a) 同轨道不同相位" in paragraph_text(p))
        self.assertEqual(paragraph_text(sub), "(a) 同轨道不同相位")
        self.assertIsNotNone(sub.find(W + "pPr/" + W + "keepNext"))
        spacing = sub.find(W + "pPr/" + W + "spacing")
        self.assertEqual(spacing.get(W + "line"), "270")
        self.assertEqual(spacing.get(W + "lineRule"), "exact")
        self.assertEqual(spacing.get(W + "after"), "60")
        jc = sub.find(W + "pPr/" + W + "jc")
        self.assertEqual(jc.get(W + "val"), "center")
        for run in sub.findall(W + "r"):
            if not run.findall(W + "t"):
                continue
            rPr = run.find(W + "rPr")
            self.assertEqual(rPr.find(W + "sz").get(W + "val"), "18")
            self.assertEqual(rPr.find(W + "rFonts").get(W + "eastAsia"), "宋体")

    def test_subcaption_does_not_increment_figure_number(self):
        paragraphs = self.build()
        caption = next(p for p in paragraphs if "总图题" in paragraph_text(p))
        self.assertTrue(paragraph_text(caption).startswith("图1  "))
