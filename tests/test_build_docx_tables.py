import importlib.util
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("build_docx", ROOT / "scripts" / "build-docx.py")
build_docx = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(build_docx)


def render_table(tabular: str) -> str:
    source = (
        "\\documentclass{nudtjournal}\n"
        "\\begin{document}\n"
        "正文。\n"
        "\\begin{table}[htbp]\n"
        "\\centering\n"
        "\\caption{测试表}{Test table}\n"
        "\\label{tab:test}\n"
        + tabular
        + "\n\\end{table}\n"
        "\\end{document}\n"
    )
    intermediate, _, _, _ = build_docx.generate_docx_source(source, ROOT)
    return intermediate


class CmidruleTableTest(unittest.TestCase):
    def test_cmidrule_with_trim_arguments_is_removed(self):
        out = render_table(
            "\\begin{tabular}{cc}\n"
            "\\toprule\n"
            "A & B \\\\\n"
            "\\cmidrule(lr){1-2}\n"
            "1 & 2 \\\\\n"
            "\\bottomrule\n"
            "\\end{tabular}"
        )
        self.assertNotIn("\\cmidrule", out)
        self.assertIn("A & B", out)
        self.assertIn("1 & 2", out)

    def test_multiple_cmidrule_commands_leave_no_text(self):
        out = render_table(
            "\\begin{tabular}{cccc}\n"
            "\\toprule\n"
            "\\multicolumn{2}{c}{甲} & \\multicolumn{2}{c}{乙} \\\\\n"
            "\\cmidrule(lr){1-2}\\cmidrule{3-4}\n"
            "a & b & c & d \\\\\n"
            "\\bottomrule\n"
            "\\end{tabular}"
        )
        self.assertNotIn("\\cmidrule", out)
        self.assertNotIn("(lr)", out)
        self.assertIn("a & b & c & d", out)

    def test_cmidrule_on_row_line_keeps_row_content(self):
        out = render_table(
            "\\begin{tabular}{cc}\n"
            "\\toprule\n"
            "A & B \\\\\n"
            "\\cmidrule(l){1-2} C & D \\\\\n"
            "\\bottomrule\n"
            "\\end{tabular}"
        )
        self.assertNotIn("\\cmidrule", out)
        self.assertIn("C & D", out)
