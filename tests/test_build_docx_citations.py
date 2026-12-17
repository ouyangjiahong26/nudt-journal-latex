import importlib.util
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("build_docx", ROOT / "scripts" / "build-docx.py")
build_docx = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(build_docx)


def render_body(body: str) -> str:
    source = (
        "\\documentclass{nudtjournal}\n"
        "\\begin{document}\n"
        + body
        + "\n\\begin{thebibliography}{99}\n"
        "\\bibitem{ref1} 甲. 文献一[J]. 某学报, 2020, 1(1): 1-2.\n"
        "\\bibitem{ref2} 乙. 文献二[J]. 某学报, 2020, 1(1): 3-4.\n"
        "\\bibitem{ref3} 丙. 文献三[J]. 某学报, 2020, 1(1): 5-6.\n"
        "\\bibitem{ref4} 丁. 文献四[J]. 某学报, 2020, 1(1): 7-8.\n"
        "\\bibitem{ref5} 戊. 文献五[J]. 某学报, 2020, 1(1): 9-10.\n"
        "\\end{thebibliography}\n"
        "\\end{document}\n"
    )
    intermediate, _, _, _ = build_docx.generate_docx_source(source, ROOT)
    return intermediate


class CitationReplacementTest(unittest.TestCase):
    def test_three_consecutive_upcite_is_compressed_with_en_dash(self):
        out = render_body("三篇连续文献\\upcite{ref2,ref3,ref4}。")
        self.assertIn("三篇连续文献\\textsuperscript{[2–4]}。", out)

    def test_two_consecutive_upcite_stays_comma_separated(self):
        out = render_body("两篇连续文献\\upcite{ref1,ref2}。")
        self.assertIn("两篇连续文献\\textsuperscript{[1,2]}。", out)

    def test_unsorted_upcite_is_sorted(self):
        out = render_body("顺序打乱\\upcite{ref3,ref1}。")
        self.assertIn("顺序打乱\\textsuperscript{[1,3]}。", out)

    def test_single_upcite_keeps_single_number(self):
        out = render_body("单篇\\upcite{ref1}。")
        self.assertIn("单篇\\textsuperscript{[1]}。", out)

    def test_duplicate_keys_appear_once(self):
        out = render_body("重复\\upcite{ref1,ref1}。")
        self.assertIn("重复\\textsuperscript{[1]}。", out)

    def test_inline_cite_uses_same_compression_rules(self):
        out = render_body("正文三篇\\cite{ref1,ref2,ref3}，打乱\\cite{ref3,ref1}。")
        self.assertIn("正文三篇[1–3]，打乱[1,3]。", out)

    def test_duplicate_inline_cite_keys_appear_once(self):
        out = render_body("正文重复\\cite{ref1,ref1}。")
        self.assertIn("正文重复[1]。", out)

    def test_range_and_isolated_number_are_combined(self):
        out = render_body("混合\\cite{ref1,ref2,ref3,ref5}。")
        self.assertIn("混合[1–3,5]。", out)
