import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from docx_layout import apply_layout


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


if __name__ == "__main__":
    unittest.main()
