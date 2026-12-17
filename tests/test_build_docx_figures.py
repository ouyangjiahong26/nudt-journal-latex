import importlib.util
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("build_docx", ROOT / "scripts" / "build-docx.py")
build_docx = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(build_docx)


def render_body(body: str, base_dir: Path) -> str:
    source = (
        "\\documentclass{nudtjournal}\n"
        "\\begin{document}\n"
        + body
        + "\n\\end{document}\n"
    )
    intermediate, _, _, _ = build_docx.generate_docx_source(source, base_dir)
    return intermediate


class FigureEnvironmentTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.base = Path(self.tmp.name)
        for name in ("a.png", "b.png", "c.png"):
            (self.base / name).write_bytes(b"png")

    def test_subfigure_commands_emit_image_and_subcaption_pairs(self):
        out = render_body(
            "\\begin{figure}[htbp]\n"
            "\\centering\n"
            "\\subfig{a.png}{(a) 同轨道不同相位}\n"
            "\\subfig{b.png}{(b) 不同轨道同相位}\n"
            "\\subfigend{c.png}{(c) 不同轨道不同相位}\n"
            "\\caption{总图题}{General caption}\n"
            "\\label{fig:demo}\n"
            "\\end{figure}",
            self.base,
        )
        a, b, c = (str(self.base / name) for name in ("a.png", "b.png", "c.png"))
        expected = (
            "\\includegraphics{" + a + "}\n\n"
            "NUDTTOK_SUBCAP (a) 同轨道不同相位\n\n"
            "\\includegraphics{" + b + "}\n\n"
            "NUDTTOK_SUBCAP (b) 不同轨道同相位\n\n"
            "\\includegraphics{" + c + "}\n\n"
            "NUDTTOK_SUBCAP (c) 不同轨道不同相位\n\n"
            "NUDTTOK_FIGCAP_ZH 总图题\n\n"
            "NUDTTOK_FIGCAP_EN General caption"
        )
        self.assertIn(expected, out)

    def test_multiple_includegraphics_are_all_emitted(self):
        out = render_body(
            "\\begin{figure}[htbp]\n"
            "\\includegraphics[width=0.45\\columnwidth]{a.png}\n"
            "\\includegraphics[width=0.45\\columnwidth]{b.png}\n"
            "\\caption{并排子图}{Side-by-side figures}\n"
            "\\end{figure}",
            self.base,
        )
        a, b = (str(self.base / name) for name in ("a.png", "b.png"))
        self.assertIn(
            "\\includegraphics{" + a + "}\n\n\\includegraphics{" + b + "}\n\n"
            "NUDTTOK_FIGCAP_ZH 并排子图\n\nNUDTTOK_FIGCAP_EN Side-by-side figures",
            out,
        )

    def test_single_includegraphics_output_is_unchanged(self):
        out = render_body(
            "\\begin{figure}[htbp]\n"
            "\\includegraphics[width=0.86\\columnwidth]{a.png}\n"
            "\\caption{单图}{Single figure}\n"
            "\\label{fig:one}\n"
            "\\end{figure}",
            self.base,
        )
        self.assertIn(
            "\n\n\\includegraphics{" + str(self.base / "a.png") + "}\n\n"
            "NUDTTOK_FIGCAP_ZH 单图\n\nNUDTTOK_FIGCAP_EN Single figure",
            out,
        )
        self.assertNotIn("NUDTTOK_SUBCAP", out)

    def test_subcaption_with_nested_braces_and_math_is_parsed(self):
        out = render_body(
            "\\begin{figure}[htbp]\n"
            "\\subfigend{a.png}{(a) $x_{1}$ 曲线}\n"
            "\\caption{带公式的子图}{Subfigure with math}\n"
            "\\end{figure}",
            self.base,
        )
        self.assertIn("NUDTTOK_SUBCAP (a) $x_{1}$ 曲线", out)
        self.assertIn("\\includegraphics{" + str(self.base / "a.png") + "}", out)

    def test_missing_subfigure_image_raises_file_not_found(self):
        with self.assertRaises(FileNotFoundError):
            render_body(
                "\\begin{figure}[htbp]\n"
                "\\subfigend{missing.png}{(a) 缺失}\n"
                "\\caption{缺图}{Missing}\n"
                "\\end{figure}",
                self.base,
            )

    def test_pdf_subfigure_prefers_sibling_png(self):
        (self.base / "sub.pdf").write_bytes(b"pdf")
        (self.base / "sub.png").write_bytes(b"png")
        out = render_body(
            "\\begin{figure}[htbp]\n"
            "\\subfigend{sub.pdf}{(a) PDF 图}\n"
            "\\caption{转换}{Conversion}\n"
            "\\end{figure}",
            self.base,
        )
        self.assertIn("\\includegraphics{" + str(self.base / "sub.png") + "}", out)


class MacroExpansionTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.base = Path(self.tmp.name)

    def test_bv_expands_to_boldsymbol_with_nested_braces(self):
        out = render_body("状态 $\\bv{\\dot{\\xi}}=\\bv{A}\\bv{\\xi}$。", self.base)
        self.assertIn("$\\boldsymbol{\\dot{\\xi}}=\\boldsymbol{A}\\boldsymbol{\\xi}$", out)
        self.assertNotIn("\\bv", out)

    def test_upciteR_expands_to_superscript_range_without_key_lookup(self):
        out = render_body("见文献\\upciteR{2-3}与\\upciteR{10-11}。", self.base)
        self.assertIn("\\textsuperscript{[2-3]}", out)
        self.assertIn("\\textsuperscript{[10-11]}", out)
        self.assertNotIn("\\upciteR", out)

    def test_existing_cite_and_upcite_still_resolve(self):
        source = (
            "\\documentclass{nudtjournal}\n"
            "\\begin{document}\n"
            "正文\\upcite{ref2,ref1}与\\cite{ref1}。\n"
            "\\begin{thebibliography}{99}\n"
            "\\bibitem{ref1} 甲. 文献一[J]. 某学报, 2020.\n"
            "\\bibitem{ref2} 乙. 文献二[J]. 某学报, 2020.\n"
            "\\end{thebibliography}\n"
            "\\end{document}\n"
        )
        intermediate, _, _, _ = build_docx.generate_docx_source(source, self.base)
        self.assertIn("\\textsuperscript{[1,2]}", intermediate)
        self.assertIn("正文\\textsuperscript{[1,2]}与[1]。", intermediate)
