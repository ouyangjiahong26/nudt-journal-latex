import contextlib
import importlib.util
import io
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("build_docx", ROOT / "scripts" / "build-docx.py")
build_docx = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(build_docx)

TEX = "\\documentclass{nudtjournal}\n\\begin{document}\n正文。\n\\end{document}\n"


def run_main(*extra_args):
    """在临时目录运行 main()，返回 (退出码, 每次传给 mathtype-rs 的命令)。

    subprocess.run 换成替身，只记录命令并写出空的原始 docx，不调用真实工具。
    argparse 报错时退出码取 SystemExit 的 code。
    """
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp)
        (base / "main.tex").write_text(TEX, encoding="utf-8")
        calls = []

        def fake_run(command, **kwargs):
            calls.append(command)
            Path(command[command.index("-o") + 1]).write_bytes(b"")

        argv = [
            str(base / "main.tex"), "-o", str(base / "out.docx"), "--raw",
            "--mathtype-rs", sys.executable, *extra_args,
        ]
        with mock.patch.object(build_docx.subprocess, "run", side_effect=fake_run), \
                contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            try:
                code = build_docx.main(argv)
            except SystemExit as error:
                code = error.code
        return code, calls


def equation_size_of(command):
    index = command.index("--equation-size")
    return float(command[index + 1])


class EquationSizeArgumentTest(unittest.TestCase):
    def test_default_passes_10_point_equation_size_to_mathtype_rs(self):
        code, calls = run_main()
        self.assertEqual(code, 0)
        self.assertEqual(len(calls), 1)
        self.assertEqual(equation_size_of(calls[0]), 10.0)

    def test_given_equation_size_is_forwarded_including_decimals(self):
        for value in ("12", "10.5"):
            with self.subTest(value=value):
                code, calls = run_main("--equation-size", value)
                self.assertEqual(code, 0)
                self.assertEqual(equation_size_of(calls[0]), float(value))

    def test_non_numeric_equation_size_exits_before_mathtype_rs_runs(self):
        code, calls = run_main("--equation-size", "abc")
        self.assertNotEqual(code, 0)
        self.assertEqual(calls, [])


if __name__ == "__main__":
    unittest.main()
