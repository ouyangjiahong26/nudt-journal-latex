import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

BODY = r"""
三篇：\upcite{ref2,ref3,ref4}

两篇：\upcite{ref1,ref2}

打乱：\upcite{ref3,ref1}

单篇：\upcite{ref1}

重复：\upcite{ref1,ref1}

正文三篇：\cite{ref1,ref2,ref3}

正文打乱：\cite{ref3,ref1}

正文重复：\cite{ref1,ref1}

混合：\upcite{ref1,ref2,ref3,ref5}
"""


def compile_pdf_text() -> str:
    source = (
        "\\documentclass{nudtjournal}\n"
        "\\begin{document}\n"
        "\\title{引用范围测试}\n"
        "\\author{张三}\n"
        "\\affiliation{（某单位，某地 000000）}\n"
        "\\begin{abstract}\n引用测试。\n\\end{abstract}\n"
        "\\keywords{测试}\n"
        "\\clc{V448}\n"
        "\\documentcode{A}\n"
        "\\maketitle\n"
        + BODY
        + r"""
\begin{thebibliography}{99}
\bibitem{ref1} 甲. 文献一[J]. 某学报, 2020, 1(1): 1-2.
\bibitem{ref2} 乙. 文献二[J]. 某学报, 2020, 1(1): 3-4.
\bibitem{ref3} 丙. 文献三[J]. 某学报, 2020, 1(1): 5-6.
\bibitem{ref4} 丁. 文献四[J]. 某学报, 2020, 1(1): 7-8.
\bibitem{ref5} 戊. 文献五[J]. 某学报, 2020, 1(1): 9-10.
\end{thebibliography}
\end{document}
"""
    )
    with tempfile.TemporaryDirectory() as tmp:
        workdir = Path(tmp)
        shutil.copy(ROOT / "nudtjournal.cls", workdir / "nudtjournal.cls")
        (workdir / "test.tex").write_text(source, encoding="utf-8")
        for _ in range(2):
            subprocess.run(
                ["xelatex", "-interaction=nonstopmode", "-halt-on-error", "test.tex"],
                cwd=workdir,
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.STDOUT,
            )
        result = subprocess.run(
            ["pdftotext", str(workdir / "test.pdf"), "-"],
            check=True,
            capture_output=True,
            text=True,
        )
        return result.stdout


class UpciteLatexTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.text = compile_pdf_text()

    def assert_citation(self, label: str, expected: str):
        self.assertIn(label + expected, self.text, self.text)

    def test_three_consecutive_upcite_is_compressed_with_en_dash(self):
        self.assert_citation("三篇：", "[2–4]")

    def test_two_consecutive_upcite_stays_comma_separated(self):
        self.assert_citation("两篇：", "[1,2]")

    def test_unsorted_upcite_is_sorted(self):
        self.assert_citation("打乱：", "[1,3]")

    def test_single_upcite_keeps_single_number(self):
        self.assert_citation("单篇：", "[1]")

    def test_duplicate_keys_appear_once(self):
        self.assert_citation("重复：", "[1]")

    def test_inline_cite_uses_same_compression_rules(self):
        self.assert_citation("正文三篇：", "[1–3]")
        self.assert_citation("正文打乱：", "[1,3]")
        self.assert_citation("正文重复：", "[1]")

    def test_range_and_isolated_number_are_combined(self):
        self.assert_citation("混合：", "[1–3,5]")
