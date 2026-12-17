#!/usr/bin/env python3
"""把使用 nudtjournal 文档类的 LaTeX 稿转成投稿 docx。

公式交给 mathtype-rs 转为 MathType 嵌入对象，随后用 python-docx 与 lxml
套用《国防科技大学学报》2027 版式：A4、双栏正文、首页单栏题名区与全宽
脚注、页眉页码、标题层级、图表题注、三线表、算法表、参考文献与英文长摘要。
"""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, Twips

TOKEN = "NUDTTOK_"

META_COMMANDS = [
    "doi", "title", "author", "affiliation", "keywords", "clc",
    "documentcode", "articlenumber", "received", "fund", "firstauthor",
    "correspondingauthor", "citation", "citationen", "englishtitle",
    "englishauthor", "englishaffiliation", "englishkeywords",
]


def read_group(text: str, start: int) -> tuple[str, int]:
    """Read a brace group starting at text[start] == '{'. Returns (content, end)."""
    if start >= len(text) or text[start] != "{":
        raise ValueError(f"expected '{{' at {start}")
    depth = 0
    i = start
    while i < len(text):
        ch = text[i]
        if ch == "\\":
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return text[start + 1 : i], i + 1
        i += 1
    raise ValueError("unterminated brace group")


def find_command_arg(text: str, name: str) -> tuple[str, int, int] | None:
    """Find the first \\name{arg} whose argument is brace delimited."""
    needle = "\\" + name
    pos = 0
    while True:
        idx = text.find(needle, pos)
        if idx == -1:
            return None
        after = idx + len(needle)
        if after < len(text) and (text[after].isalpha() or text[after] == "@"):
            pos = after
            continue
        k = after
        while k < len(text) and text[k].isspace():
            k += 1
        if k < len(text) and text[k] == "{":
            value, end = read_group(text, k)
            return value.strip(), end, idx
        pos = after


def remove_command(text: str, name: str) -> str:
    while True:
        found = find_command_arg(text, name)
        if found is None:
            return text
        _, end, idx = found
        text = text[:idx] + text[end:]


def replace_command_arg(text: str, name: str, repl) -> str:
    """Replace every \\name{arg} with repl(arg), reading braces recursively."""
    needle = "\\" + name
    out: list[str] = []
    pos = 0
    while True:
        idx = text.find(needle, pos)
        if idx == -1:
            out.append(text[pos:])
            break
        after = idx + len(needle)
        if after < len(text) and (text[after].isalpha() or text[after] == "@"):
            out.append(text[pos:after])
            pos = after
            continue
        k = after
        while k < len(text) and text[k].isspace():
            k += 1
        if k < len(text) and text[k] == "{":
            arg, end = read_group(text, k)
            out.append(text[pos:idx])
            out.append(repl(arg))
            pos = end
        else:
            out.append(text[pos:after])
            pos = after
    return "".join(out)


def collapse(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


CMIDRULE = re.compile(r"\\cmidrule(?![A-Za-z@])\s*(?:\([^)]*\)\s*)?\{[^{}]*\}")


def strip_cmidrules(text: str) -> str:
    lines: list[str] = []
    for line in text.splitlines(keepends=True):
        if CMIDRULE.search(line):
            line = CMIDRULE.sub("", line)
            if not line.strip():
                continue
        lines.append(line)
    return "".join(lines)


def simplify_column_spec(spec: str) -> str:
    """Reduce a LaTeX column spec to one alignment letter per column."""
    out: list[str] = []
    pending: str | None = None
    pos = 0
    while pos < len(spec):
        ch = spec[pos]
        if ch.isspace():
            pos += 1
        elif spec.startswith(">{", pos):
            modifier, pos = read_group(spec, pos + 1)
            if re.search(r"\\centering(?![A-Za-z@])", modifier):
                pending = "c"
            elif re.search(r"\\raggedleft(?![A-Za-z@])", modifier):
                pending = "r"
            elif re.search(r"\\raggedright(?![A-Za-z@])", modifier):
                pending = "l"
        elif ch in "clr":
            out.append(pending or ch)
            pending = None
            pos += 1
        elif ch in "pmb":
            k = pos + 1
            while k < len(spec) and spec[k].isspace():
                k += 1
            if k < len(spec) and spec[k] == "{":
                _, pos = read_group(spec, k)
            else:
                pos += 1
            out.append(pending or "l")
            pending = None
        elif ch == "X":
            out.append(pending or "l")
            pending = None
            pos += 1
        else:
            out.append(ch)
            pos += 1
    return "".join(out)


def simplify_table_columns(tabular: str, env_name: str) -> str:
    """Simplify the column argument of a tabular/tabularx environment."""
    begin = "\\begin{" + env_name + "}"
    pos = tabular.find(begin)
    if pos == -1:
        return tabular
    pos += len(begin)
    while pos < len(tabular) and tabular[pos].isspace():
        pos += 1
    if env_name == "tabularx":
        if pos >= len(tabular) or tabular[pos] != "{":
            return tabular
        _, pos = read_group(tabular, pos)
        while pos < len(tabular) and tabular[pos].isspace():
            pos += 1
    if pos >= len(tabular) or tabular[pos] != "{":
        return tabular
    spec, end = read_group(tabular, pos)
    return tabular[:pos] + "{" + simplify_column_spec(spec) + "}" + tabular[end:]


def format_citation_numbers(numbers: list[int]) -> str:
    """Sort, deduplicate and compress consecutive citation numbers."""
    ordered = sorted(set(numbers))
    parts: list[str] = []
    i = 0
    while i < len(ordered):
        j = i
        while j + 1 < len(ordered) and ordered[j + 1] == ordered[j] + 1:
            j += 1
        if j - i >= 2:
            parts.append(f"{ordered[i]}\u2013{ordered[j]}")
        else:
            parts.extend(str(number) for number in ordered[i : j + 1])
        i = j + 1
    return ",".join(parts)


def meta_text(text: str) -> str:
    return collapse(text.replace("\\quad", "\u3000"))


def extract_environment(text: str, name: str) -> tuple[list[str], str]:
    begin = "\\begin{" + name + "}"
    end = "\\end{" + name + "}"
    contents: list[str] = []
    out: list[str] = []
    pos = 0
    while True:
        start = text.find(begin, pos)
        if start == -1:
            out.append(text[pos:])
            break
        stop = text.find(end, start + len(begin))
        if stop == -1:
            raise ValueError(f"unterminated environment {name}")
        out.append(text[pos:start])
        contents.append(text[start + len(begin) : stop])
        pos = stop + len(end)
    return contents, "".join(out)


def transform_environment(text: str, name: str, handler) -> str:
    begin = "\\begin{" + name + "}"
    end = "\\end{" + name + "}"
    out: list[str] = []
    pos = 0
    while True:
        start = text.find(begin, pos)
        if start == -1:
            out.append(text[pos:])
            break
        stop = text.find(end, start + len(begin))
        if stop == -1:
            raise ValueError(f"unterminated environment {name}")
        out.append(text[pos:start])
        out.append(handler(text[start + len(begin) : stop]))
        pos = stop + len(end)
    return "".join(out)


def parse_english_abstract(content: str) -> list[str]:
    items: list[str] = []
    pos = 0
    while True:
        idx = content.find("\\ea", pos)
        if idx == -1:
            break
        after = idx + 3
        if after < len(content) and (content[after].isalpha() or content[after] == "@"):
            pos = after
            continue
        k = after
        while k < len(content) and content[k].isspace():
            k += 1
        if k >= len(content) or content[k] != "{":
            pos = after
            continue
        label, end = read_group(content, k)
        k = end
        while k < len(content) and content[k].isspace():
            k += 1
        if k >= len(content) or content[k] != "{":
            pos = end
            continue
        body, end2 = read_group(content, k)
        items.append(collapse(label + " " + body))
        pos = end2
    if items:
        return items
    paragraphs = [collapse(part) for part in re.split(r"\n\s*\n", content)]
    return [part for part in paragraphs if part]


def parse_bibliography(content: str) -> list[dict]:
    entries: list[dict] = []
    positions = [m.start() for m in re.finditer(r"\\bibitem(?![A-Za-z@])", content)]
    for index, pos in enumerate(positions):
        stop = positions[index + 1] if index + 1 < len(positions) else len(content)
        chunk = content[pos:stop]
        k = len("\\bibitem")
        while k < len(chunk) and chunk[k].isspace():
            k += 1
        if k < len(chunk) and chunk[k] == "[":
            close = chunk.find("]", k)
            k = close + 1 if close != -1 else k
        while k < len(chunk) and chunk[k].isspace():
            k += 1
        if k >= len(chunk) or chunk[k] != "{":
            continue
        key, end = read_group(chunk, k)
        body = chunk[end:]
        trans = None
        found = find_command_arg(body, "bibtrans")
        if found:
            trans, _, _ = found
            body = remove_command(body, "bibtrans")
        entries.append({
            "key": key.strip(),
            "main": collapse(body),
            "trans": collapse(trans) if trans else None,
        })
    return entries


def expand_inputs(text: str, root: Path, depth: int = 0) -> str:
    if depth > 32:
        raise ValueError("\\input 嵌套过深")
    out: list[str] = []
    pos = 0
    while True:
        start = text.find("\\input{", pos)
        if start == -1:
            out.append(text[pos:])
            break
        line_start = text.rfind("\n", 0, start) + 1
        prefix = text[line_start:start]
        if re.search(r"(?<!\\)%", prefix):
            out.append(text[pos:start + len("\\input{")])
            pos = start + len("\\input{")
            continue
        close = text.find("}", start + len("\\input{"))
        if close == -1:
            out.append(text[pos:])
            break
        name = text[start + len("\\input{"):close].strip()
        path = Path(name)
        if not path.suffix:
            path = path.with_suffix(".tex")
        path = (root / path).resolve()
        if not path.exists():
            raise FileNotFoundError(f"找不到 \\input 文件：{path}")
        out.append(text[pos:start])
        out.append(expand_inputs(path.read_text(encoding="utf-8"), root, depth + 1))
        pos = close + 1
    return "".join(out)


def resolution_path(path_text: str, base_dir: Path) -> Path:
    candidate = Path(path_text)
    if not candidate.is_absolute():
        candidate = base_dir / candidate
    candidate = candidate.resolve()
    if candidate.suffix.lower() == ".pdf":
        png = candidate.with_suffix(".png")
        if png.exists():
            return png
    if not candidate.exists():
        raise FileNotFoundError(f"找不到插图文件：{candidate}")
    return candidate


def replace_leading_hspace(line: str) -> str:
    def repl(match: re.Match) -> str:
        amount = float(match.group(1))
        return "\u00a0" * max(1, int(round(amount * 2)))
    return re.sub(r"^\\hspace\*\{([0-9.]+)em\}", repl, line)


def generate_docx_source(source: str, base_dir: Path) -> tuple[str, dict, list[dict], list[str]]:
    """Return (intermediate LaTeX for pandoc, metadata, references, english abstract lines)."""
    meta: dict[str, str] = {}
    for name in META_COMMANDS:
        found = find_command_arg(source, name)
        if found:
            meta[name] = found[0]
            source = remove_command(source, name)
    meta.setdefault("documentcode", "A")

    abstracts, source = extract_environment(source, "abstract")
    meta["abstract"] = collapse(abstracts[0]) if abstracts else ""
    eng_abstract_envs, source = extract_environment(source, "englishabstract")
    english_abstract = parse_english_abstract(eng_abstract_envs[0]) if eng_abstract_envs else []
    biblio_envs, source = extract_environment(source, "thebibliography")
    references = parse_bibliography(biblio_envs[0]) if biblio_envs else []

    match = re.search(r"\\begin\{document\}", source)
    if not match:
        raise ValueError("主文件缺少 \\begin{document}")
    body = source[match.end():]
    end = body.rfind("\\end{document}")
    if end != -1:
        body = body[:end]
    body = re.sub(r"\\maketitle\b", "", body)

    # 引用与文献序号。
    key_to_num = {entry["key"]: str(i + 1) for i, entry in enumerate(references)}

    def cite_repl(match: re.Match) -> str:
        command, keys = match.group(1), match.group(2)
        nums = []
        for key in keys.split(","):
            key = key.strip()
            if key in key_to_num:
                nums.append(int(key_to_num[key]))
        label = "[" + format_citation_numbers(nums) + "]"
        return "\\textsuperscript{" + label + "}" if command == "upcite" else label

    body = replace_command_arg(body, "bv", lambda arg: "\\boldsymbol{" + arg + "}")
    body = replace_command_arg(body, "upciteR", lambda arg: "\\textsuperscript{[" + arg + "]}")
    body = re.sub(r"\\(upcite|cite)\{([^}]*)\}", cite_repl, body)

    counters = {"figure": 0, "table": 0, "algorithm": 0, "equation": 0}
    labels: dict[str, str] = {}

    def figure_handler(content: str) -> str:
        content = re.sub(r"^\s*\[[^\]]*\]", "", content, count=1)
        cmd_pos = content.find("\\caption")
        if cmd_pos == -1:
            raise ValueError("figure 环境缺少 \\caption{中文}{英文}")
        k = content.find("{", cmd_pos)
        zh, k = read_group(content, k)
        while k < len(content) and content[k].isspace():
            k += 1
        en, k = read_group(content, k)
        label = find_command_arg(content, "label")
        counters["figure"] += 1
        if label:
            labels[label[0].strip()] = str(counters["figure"])
        blocks: list[str] = []
        pos = 0
        while True:
            match = re.search(r"\\(subfig|subfigend)(?![A-Za-z@])", content[pos:])
            if match is None:
                break
            k = pos + match.end()
            args: list[str] = []
            for _ in range(2):
                while k < len(content) and content[k].isspace():
                    k += 1
                if k >= len(content) or content[k] != "{":
                    break
                arg, k = read_group(content, k)
                args.append(arg)
            pos = k
            if len(args) != 2:
                continue
            image_path = resolution_path(args[0].strip(), base_dir)
            blocks.append("\\includegraphics{" + str(image_path) + "}")
            blocks.append(TOKEN + "SUBCAP " + collapse(args[1]))
        if not blocks:
            images = re.findall(r"\\includegraphics(?:\[[^\]]*\])?\{([^}]*)\}", content)
            if not images:
                raise ValueError("figure 环境缺少 \\includegraphics")
            for image_name in images:
                image_path = resolution_path(image_name.strip(), base_dir)
                blocks.append("\\includegraphics{" + str(image_path) + "}")
        blocks.append(TOKEN + "FIGCAP_ZH " + collapse(zh))
        blocks.append(TOKEN + "FIGCAP_EN " + collapse(en))
        return "\n\n" + "\n\n".join(blocks) + "\n\n"

    def table_handler(content: str) -> str:
        cmd_pos = content.find("\\caption")
        if cmd_pos == -1:
            raise ValueError("table 环境缺少 \\caption{中文}{英文}")
        k = content.find("{", cmd_pos)
        zh, k = read_group(content, k)
        while k < len(content) and content[k].isspace():
            k += 1
        en, k = read_group(content, k)
        label = find_command_arg(content, "label")
        counters["table"] += 1
        if label:
            labels[label[0].strip()] = str(counters["table"])
        start = content.find("\\begin{tabular}")
        if start == -1:
            start = content.find("\\begin{tabularx}")
        if start == -1:
            raise ValueError("table 环境缺少 tabular")
        env_name = "tabularx" if content.startswith("\\begin{tabularx}", start) else "tabular"
        stop = content.find("\\end{" + env_name + "}", start)
        if stop == -1:
            raise ValueError("tabular 环境未结束")
        stop += len("\\end{" + env_name + "}")
        tabular = simplify_table_columns(strip_cmidrules(content[start:stop]), env_name)
        return (
            "\n\n" + TOKEN + "TABCAP_ZH " + collapse(zh) + "\n\n"
            + TOKEN + "TABCAP_EN " + collapse(en) + "\n\n"
            + tabular + "\n\n"
        )

    def algorithm_handler(content: str) -> str:
        content = content.lstrip()
        k = content.find("{")
        zh, k = read_group(content, k)
        while k < len(content) and content[k].isspace():
            k += 1
        en, k = read_group(content, k)
        rest = content[k:]
        label = find_command_arg(rest, "label")
        counters["algorithm"] += 1
        if label:
            labels[label[0].strip()] = str(counters["algorithm"])
        rest = remove_command(rest, "label")
        lines: list[str] = []
        for raw_line in re.split(r"(?<!\\)\\\\", rest):
            line = raw_line.strip()
            if not line:
                continue
            if "\\nudtalgomid" in line:
                before, after = line.split("\\nudtalgomid", 1)
                if before.strip():
                    lines.append(before.strip())
                lines.append(TOKEN + "ALGOMID")
                if after.strip():
                    lines.append(after.strip())
            else:
                lines.append(line)
        rendered = []
        for line in lines:
            if line == TOKEN + "ALGOMID":
                rendered.append(TOKEN + "ALGOMID")
            else:
                rendered.append(replace_leading_hspace(line))
        rows = "\n".join(row + " \\\\" for row in rendered)
        return (
            "\n\n" + TOKEN + "ALGOCAP_ZH " + collapse(zh) + "\n\n"
            + TOKEN + "ALGOCAP_EN " + collapse(en) + "\n\n"
            + "\\begin{tabular}{l}\n" + rows + "\n\\end{tabular}\n\n"
        )

    def equation_scan(match: re.Match) -> str:
        content = match.group(1)
        counters["equation"] += 1
        label = find_command_arg(content, "label")
        if label:
            labels[label[0].strip()] = str(counters["equation"])
        content = remove_command(content, "label")
        return "\\begin{equation}" + content + "\\end{equation}"

    body = re.sub(r"\\begin\{equation\}(.*?)\\end\{equation\}", equation_scan, body, flags=re.S)
    body = transform_environment(body, "figure", figure_handler)
    body = transform_environment(body, "table", table_handler)
    body = transform_environment(body, "nudtalgorithm", algorithm_handler)

    # 定理、证明与无编号标题。
    theorem_no = 0

    def theorem_handler(content: str) -> str:
        nonlocal theorem_no
        theorem_no += 1
        return "\n\n" + TOKEN + "THEOREM_" + str(theorem_no) + " " + collapse(content) + "\n\n"

    body = transform_environment(body, "theorem", theorem_handler)

    def proof_begin(match: re.Match) -> str:
        return "\n\n证明："

    body = re.sub(r"\\begin\{proof\}(?:\[[^\]]*\])?", proof_begin, body)
    body = body.replace("\\end{proof}", "\n\n" + TOKEN + "QED\n\n")
    body = re.sub(
        r"\\(section|subsection|subsubsection|paragraph)\*\{",
        lambda m: "\\" + m.group(1) + "{" + TOKEN + "UNNUM ",
        body,
    )

    # 交叉引用。
    def eqref_repl(match: re.Match) -> str:
        key = match.group(1).strip()
        return "(" + labels.get(key, "??") + ")"

    def ref_repl(match: re.Match) -> str:
        key = match.group(1).strip()
        return labels.get(key, "??")

    body = re.sub(r"\\eqref\{([^}]*)\}", eqref_repl, body)
    body = re.sub(r"\\ref\{([^}]*)\}", ref_repl, body)
    body = re.sub(r"\\label\{[^}]*\}", "", body)

    front: list[str] = []
    if meta.get("doi"):
        front.append(TOKEN + "DOI doi: " + meta_text(meta["doi"]))
    if meta.get("title"):
        front.append(TOKEN + "TITLE " + meta_text(meta["title"]))
    if meta.get("author"):
        front.append(TOKEN + "AUTHORS " + meta_text(meta["author"]))
    if meta.get("affiliation"):
        front.append(TOKEN + "AFFIL " + meta_text(meta["affiliation"]))
    if meta.get("abstract"):
        front.append(TOKEN + "ABSTRACT " + meta_text(meta["abstract"]))
    if meta.get("keywords"):
        front.append(TOKEN + "KEYWORDS " + meta_text(meta["keywords"]))
    front.append(
        TOKEN + "CLC 中图分类号：" + collapse(meta.get("clc", ""))
        + " " + TOKEN + "SEP 文献标志码：" + collapse(meta.get("documentcode", "A"))
        + " " + TOKEN + "SEP 文章编号：" + collapse(meta.get("articlenumber", ""))
    )

    back: list[str] = []
    if references:
        back.append(TOKEN + "REF_HEAD 参考文献（References）")
        for entry in references:
            back.append(TOKEN + "REF " + entry["main"])
            if entry.get("trans"):
                back.append(TOKEN + "REFTRANS " + entry["trans"])

    english: list[str] = []
    if meta.get("englishtitle") or meta.get("englishauthor") or meta.get("englishaffiliation") or english_abstract or meta.get("englishkeywords"):
        if meta.get("englishtitle"):
            english.append(TOKEN + "ENTITLE " + meta_text(meta["englishtitle"]))
        if meta.get("englishauthor"):
            english.append(TOKEN + "ENAUTHORS " + meta_text(meta["englishauthor"]))
        if meta.get("englishaffiliation"):
            english.append(TOKEN + "ENAFFIL " + meta_text(meta["englishaffiliation"]))
        if english_abstract:
            english.append(TOKEN + "ENABS_HEAD Abstract")
            for item in english_abstract:
                english.append(TOKEN + "ENABS " + item)
        if meta.get("englishkeywords"):
            english.append(TOKEN + "ENKEYWORDS " + collapse(meta["englishkeywords"]))

    parts = ["\n\n".join(front), body.strip(), "\n\n".join(back), "\n\n".join(english)]
    intermediate = "\n\n".join(part for part in parts if part.strip()) + "\n"
    return intermediate, meta, references, [x for x in []]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="把 nudtjournal LaTeX 稿转成投稿 docx")
    parser.add_argument("tex", nargs="?", default="main.tex", help="主 tex 文件，默认 main.tex")
    parser.add_argument("-o", "--output", help="输出 docx，默认与主 tex 同名")
    parser.add_argument("--mathtype-rs", default="mathtype-rs", help="mathtype-rs 可执行文件")
    parser.add_argument("--pandoc", help="传给 mathtype-rs 的 pandoc 路径")
    parser.add_argument("--equation-size", type=float, default=10.0, help="公式字号（磅），默认 10，与正文五号匹配")
    parser.add_argument("--keep-build", action="store_true", help="保留 build 目录中的中间文件")
    parser.add_argument("--raw", action="store_true", help="跳过版式后处理，只输出 mathtype-rs 的原始 docx")
    args = parser.parse_args(argv)

    tex_path = Path(args.tex).resolve()
    if not tex_path.exists():
        print(f"找不到主文件：{tex_path}", file=sys.stderr)
        return 1
    base_dir = tex_path.parent
    output_path = Path(args.output).resolve() if args.output else tex_path.with_suffix(".docx")
    build_dir = base_dir / "build"
    build_dir.mkdir(exist_ok=True)

    source = expand_inputs(tex_path.read_text(encoding="utf-8"), base_dir)
    intermediate, meta, references, _ = generate_docx_source(source, base_dir)
    intermediate_path = build_dir / f"{tex_path.stem}-docx.tex"
    intermediate_path.write_text(intermediate, encoding="utf-8")

    binary = shutil.which(args.mathtype_rs) or args.mathtype_rs
    if not Path(binary).exists():
        print(f"找不到 mathtype-rs：{args.mathtype_rs}", file=sys.stderr)
        return 1
    raw_path = build_dir / f"{tex_path.stem}-raw.docx"
    command = [binary, "docx", str(intermediate_path), "-o", str(raw_path),
               "--equation-size", str(args.equation_size)]
    if args.pandoc:
        command += ["--pandoc", args.pandoc]
    print("运行：" + " ".join(command))
    try:
        subprocess.run(command, cwd=base_dir, check=True)
    except subprocess.CalledProcessError as error:
        print(f"mathtype-rs 转换失败，退出码 {error.returncode}", file=sys.stderr)
        return error.returncode or 1

    if args.raw:
        shutil.copyfile(raw_path, output_path)
    else:
        from docx_layout import apply_layout
        apply_layout(raw_path, output_path, meta)
    print(f"写出：{output_path}")
    if not args.keep_build:
        for leftover in (intermediate_path, raw_path):
            if leftover.exists():
                leftover.unlink()
        try:
            build_dir.rmdir()
        except OSError:
            pass
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
