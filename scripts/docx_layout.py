"""Apply the 2027 NUDT Journal layout to a docx whose equations are MathType objects."""

from __future__ import annotations

import copy
import re
import shutil
import tempfile
import zipfile
from pathlib import Path

from lxml import etree
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
TOKEN = "NUDTTOK_"
COLUMN_WIDTH = 4325
COLUMN_SPACE = 420
BODY_LINE = 304
BODY_INDENT = 420
PAGE_W = 11906
PAGE_H = 16838
MARGIN = 1418
ALIGN = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]
FRONT_TOKENS = {"DOI", "TITLE", "AUTHORS", "AFFIL", "ABSTRACT", "KEYWORDS", "CLC"}
REF_TOKENS = {"REF_HEAD", "REF", "REFTRANS"}
EN_TOKENS = {"ENTITLE", "ENAUTHORS", "ENAFFIL", "ENABS_HEAD", "ENABS", "ENKEYWORDS"}
CAPTION_TOKENS = {
    "FIGCAP_ZH", "FIGCAP_EN", "TABCAP_ZH", "TABCAP_EN",
    "ALGOCAP_ZH", "ALGOCAP_EN",
}
EN_LABELS = {
    "Objective", "Methods", "Results", "Conclusions", "Significance",
    "Progress", "Conclusions and Prospects",
}


TCPR_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
]
TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
    "tblDescription", "tblPrChange",
]
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath",
]
VML_NS = "urn:schemas-microsoft-com:vml"
SETTINGS_AFTER_COMPAT = {
    "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang",
    "clrSchemeMapping", "doNotIncludeSubdocsInStats",
    "doNotAutoCompressPictures", "forceUpgrade", "captions",
    "readModeInkLockDown", "smartTagType", "schemaLibrary", "shapeDefaults",
    "doNotEmbedSmartTags", "decimalSymbol", "listSeparator",
}
COMPAT_BEFORE_FOOTNOTE = {
    "useSingleBorderforContiguousCells", "wpJustification", "noTabHangIndent",
    "noLeading", "spaceForUL", "noColumnBalance",
    "balanceSingleByteDoubleByteWidth", "noExtraLineSpacing",
    "doNotLeaveBackslashAlone", "ulTrailSpace", "doNotExpandShiftReturn",
    "spacingInWholePoints", "lineWrapLikeWord6", "printBodyTextBeforeHeader",
    "printColBlack", "wpSpaceWidth", "showBreaksInFrames", "subFontBySize",
    "suppressBottomSpacing", "suppressTopSpacing",
    "suppressSpacingAtTopOfPage", "suppressTopSpacingWP",
    "suppressSpBfAfterPgBrk", "swapBordersFacingPages", "convMailMergeEsc",
    "truncateFontHeightsLikeWP6", "mwSmallCaps", "usePrinterMetrics",
    "doNotSuppressParagraphBorders", "wrapTrailSpaces",
}


def ordered_set(parent, element, order):
    tag = etree.QName(element).localname
    for old in list(parent):
        if etree.QName(old).localname == tag:
            parent.remove(old)
    if tag not in order:
        parent.append(element)
        return
    rank = order.index(tag)
    for child in list(parent):
        local = etree.QName(child).localname
        if local in order and order.index(local) > rank:
            child.addprevious(element)
            return
    parent.append(element)


def ppr_set(pPr, element):
    tag = etree.QName(element).localname
    if tag not in ("rPr", "sectPr"):
        for old in list(pPr):
            if etree.QName(old).localname == tag:
                pPr.remove(old)
    if tag not in PPR_ORDER:
        pPr.append(element)
        return
    rank = PPR_ORDER.index(tag)
    for child in list(pPr):
        local = etree.QName(child).localname
        if local in PPR_ORDER and PPR_ORDER.index(local) > rank:
            child.addprevious(element)
            return
    pPr.append(element)


def set_paragraph(p, align="justify", before=0, after=0, line=BODY_LINE,
                  rule="exact", first_line=0, left=None, hanging=None,
                  keep_next=None, keep_lines=None, tabs=None):
    pPr = p._p.get_or_add_pPr()
    p.alignment = ALIGN[align]
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), str(int(before)))
    spacing.set(qn("w:after"), str(int(after)))
    if line is not None:
        spacing.set(qn("w:line"), str(int(line)))
        spacing.set(qn("w:lineRule"), rule)
    ppr_set(pPr, spacing)
    if left is not None or hanging is not None or first_line is not None:
        ind = OxmlElement("w:ind")
        if left is not None:
            ind.set(qn("w:left"), str(int(left)))
            ind.set(qn("w:start"), str(int(left)))
        if hanging is not None:
            ind.set(qn("w:hanging"), str(int(hanging)))
        elif first_line is not None:
            ind.set(qn("w:firstLine"), str(int(first_line)))
            if first_line == BODY_INDENT:
                ind.set(qn("w:firstLineChars"), "200")
        ppr_set(pPr, ind)
    if keep_next is not None:
        old = pPr.find(qn("w:keepNext"))
        if keep_next and old is None:
            ppr_set(pPr, OxmlElement("w:keepNext"))
        elif not keep_next and old is not None:
            pPr.remove(old)
    if keep_lines is not None:
        old = pPr.find(qn("w:keepLines"))
        if keep_lines and old is None:
            ppr_set(pPr, OxmlElement("w:keepLines"))
        elif not keep_lines and old is not None:
            pPr.remove(old)
    if tabs:
        tabs_el = OxmlElement("w:tabs")
        for kind, pos in tabs:
            tab = OxmlElement("w:tab")
            tab.set(qn("w:val"), kind)
            tab.set(qn("w:pos"), str(int(pos)))
            tabs_el.append(tab)
        ppr_set(pPr, tabs_el)


def set_run_fonts(run, west="Times New Roman", east="宋体", size=10.5,
                  bold=None, italic=None, color="000000"):
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), west)
    rfonts.set(qn("w:hAnsi"), west)
    rfonts.set(qn("w:eastAsia"), east)
    rfonts.set(qn("w:cs"), west)
    run.font.name = west
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def style_runs(p, west="Times New Roman", east="宋体", size=10.5,
               bold=None, italic=None):
    from docx.text.run import Run
    runs = list(p.runs)
    runs.extend(Run(r, p) for r in p._p.xpath("./w:hyperlink/w:r"))
    for run in runs:
        if run._element.xpath(".//w:object | .//w:drawing"):
            continue
        if not run.text:
            continue
        set_run_fonts(run, west, east, size, bold, italic)
        if run._element.getparent().tag == qn("w:hyperlink"):
            rpr = run._element.rPr
            for tag in ("w:rStyle", "w:u"):
                for element in rpr.findall(qn(tag)):
                    rpr.remove(element)


def combined_text(p):
    return "".join(t.text or "" for t in p._p.iter(qn("w:t")))


def preserve_space(t):
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def remove_substring(p, substring):
    if not substring:
        return
    texts = list(p._p.iter(qn("w:t")))
    combined = "".join(t.text or "" for t in texts)
    pos = combined.find(substring)
    if pos == -1:
        return
    start, end = pos, pos + len(substring)
    offset = 0
    for t in texts:
        text = t.text or ""
        t_start, t_end = offset, offset + len(text)
        offset = t_end
        if t_end <= start:
            continue
        if t_start >= end:
            break
        lo = max(start, t_start) - t_start
        hi = min(end, t_end) - t_start
        t.text = text[:lo] + text[hi:]
        preserve_space(t)


def lstrip_text(p):
    for t in p._p.iter(qn("w:t")):
        text = t.text or ""
        stripped = text.lstrip(" \u00a0\u3000\t")
        if stripped:
            t.text = stripped
            preserve_space(t)
            return
        if text:
            t.text = ""
            preserve_space(t)


def insert_runs_at_start(p, elements):
    pPr = p._p.pPr
    pos = 0
    if pPr is not None:
        pos = list(p._p).index(pPr) + 1
    for element in elements:
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)
        p._p.insert(pos, element)
        pos += 1


def add_prefix_run(p, text, west="Times New Roman", east="宋体", size=10.5,
                   bold=None):
    from docx.text.run import Run
    run = p.add_run(text)
    set_run_fonts(run, west, east, size, bold=bold)
    insert_runs_at_start(p, [run._element])
    return run


def clear_content(p):
    for child in list(p._p):
        if child.tag != qn("w:pPr"):
            p._p.remove(child)


def marker_token(p):
    text = combined_text(p).strip()
    match = re.match(r"^(NUDTTOK_[A-Z0-9_]+)\b", text)
    if match:
        return match.group(1)[len(TOKEN):]
    return None


def strip_marker(p, token):
    remove_substring(p, TOKEN + token)
    lstrip_text(p)


def make_sectpr(columns, section_type):
    cols_xml = (
        '<w:cols w:num="%d" w:space="%d" w:equalWidth="1"/>'
        % (columns, COLUMN_SPACE if columns == 2 else 0)
    )
    xml = (
        '<w:sectPr %s>'
        '<w:type w:val="%s"/>'
        '<w:pgSz w:w="%d" w:h="%d"/>'
        '<w:pgMar w:top="%d" w:right="%d" w:bottom="%d" w:left="%d" '
        'w:header="851" w:footer="992" w:gutter="0"/>'
        '%s'
        '</w:sectPr>'
    ) % (nsdecls("w"), section_type, PAGE_W, PAGE_H, MARGIN, MARGIN,
         MARGIN, MARGIN, cols_xml)
    return parse_xml(xml)


def attach_sectpr(p, sectpr):
    element = p._p if hasattr(p, "_p") else p
    pPr = element.get_or_add_pPr()
    old = pPr.find(qn("w:sectPr"))
    if old is not None:
        pPr.remove(old)
    ppr_set(pPr, sectpr)


def set_cell_borders(tc, top=None, bottom=None):
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    borders = OxmlElement("w:tcBorders")
    for side, spec in (("top", top), ("left", None), ("bottom", bottom),
                       ("right", None), ("insideH", None), ("insideV", None)):
        el = OxmlElement("w:" + side)
        if spec is None:
            el.set(qn("w:val"), "nil")
        else:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), str(spec))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "000000")
        borders.append(el)
    ordered_set(tcPr, borders, TCPR_ORDER)


def set_cell_margins(tc):
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    mar = OxmlElement("w:tcMar")
    for side, value in (("top", 0), ("bottom", 0), ("left", 108), ("right", 108)):
        el = OxmlElement("w:" + side)
        el.set(qn("w:w"), str(value))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    ordered_set(tcPr, mar, TCPR_ORDER)


def display_weight(text: str) -> int:
    weight = 0
    for ch in text:
        weight += 2 if ord(ch) > 0x2E80 else 1
    return weight


def cell_grid_span(tc) -> int:
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is not None:
        span = tcPr.find(qn("w:gridSpan"))
        if span is not None:
            try:
                return max(1, int(span.get(qn("w:val"), "1")))
            except (TypeError, ValueError):
                pass
    return 1


def set_table_grid(tbl, ncols, total=COLUMN_WIDTH, weights=None):
    if not weights:
        weights = [1] * ncols
    total_weight = sum(weights) or 1
    widths = [max(400, int(total * w / total_weight)) for w in weights]
    widths[-1] = total - sum(widths[:-1])
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total))
    tblW.set(qn("w:type"), "dxa")
    ordered_set(tblPr, tblW, TBLPR_ORDER)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    ordered_set(tblPr, jc, TBLPR_ORDER)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    ordered_set(tblPr, layout, TBLPR_ORDER)
    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        tbl.remove(grid)
    grid = OxmlElement("w:tblGrid")
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    tblPr.addnext(grid)
    for tr in tbl.findall(qn("w:tr")):
        col_index = 0
        for tc in tr.findall(qn("w:tc")):
            span = cell_grid_span(tc)
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = OxmlElement("w:tcPr")
                tc.insert(0, tcPr)
            covered = widths[col_index:col_index + span] or widths[-1:]
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(sum(covered)))
            tcW.set(qn("w:type"), "dxa")
            ordered_set(tcPr, tcW, TCPR_ORDER)
            set_cell_margins(tc)
            col_index += span


def format_cell_text(tc, align="center", east="宋体", size=9.0, line=300,
                     rule="auto", bold=None):
    from docx.text.paragraph import Paragraph
    for p_el in tc.findall(qn("w:p")):
        p = Paragraph(p_el, None)
        set_paragraph(p, align=align, before=0, after=0, line=line, rule=rule,
                      first_line=0)
        style_runs(p, "Times New Roman", east, size, bold=bold)


def cell_text(tc):
    return "".join(t.text or "" for t in tc.iter(qn("w:t"))).strip()


def process_table(tbl, doc):
    rows = tbl.findall(qn("w:tr"))
    marker_row = None
    for index, tr in enumerate(rows):
        if any(cell_text(tc) == "NUDTTOK_ALGOMID" for tc in tr.findall(qn("w:tc"))):
            marker_row = index
            break
    if marker_row is not None:
        # 算法表：单列，上粗线，输入输出与代码间细线，下粗线。
        input_rows = marker_row
        tbl.remove(rows[marker_row])
        remaining = tbl.findall(qn("w:tr"))
        set_table_grid(tbl, 1)
        last = len(remaining) - 1
        for index, tr in enumerate(remaining):
            for tc in tr.findall(qn("w:tc")):
                top = 12 if index == 0 else (4 if index == input_rows else None)
                bottom = 12 if index == last else None
                set_cell_borders(tc, top=top, bottom=bottom)
                format_cell_text(tc, align="left", east="宋体", size=9.0,
                                 line=300, rule="auto")
        return
    ncols = 1
    for tr in rows:
        total_span = sum(cell_grid_span(tc) for tc in tr.findall(qn("w:tc")))
        ncols = max(ncols, total_span)
    weights = [1] * ncols
    for tr in rows:
        col_index = 0
        for tc in tr.findall(qn("w:tc")):
            span = cell_grid_span(tc)
            text = cell_text(tc)
            if not text and tc.find(".//" + qn("w:object")) is not None:
                weight = 5
            else:
                weight = display_weight(text) + 2
            share = max(1, (weight + span - 1) // span)
            for offset in range(span):
                target = col_index + offset
                if target < ncols:
                    weights[target] = max(weights[target], share)
            col_index += span
    set_table_grid(tbl, ncols, weights=weights)
    last = len(rows) - 1
    for index, tr in enumerate(rows):
        for tc in tr.findall(qn("w:tc")):
            top = 12 if index == 0 else None
            bottom = 8 if index == 0 else (12 if index == last else None)
            set_cell_borders(tc, top=top, bottom=bottom)
            format_cell_text(tc, align="center", east="宋体", size=9.0,
                             line=300, rule="auto")
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is not None and tcPr.find(qn("w:vAlign")) is None:
                valign = OxmlElement("w:vAlign")
                valign.set(qn("w:val"), "center")
                ordered_set(tcPr, valign, TCPR_ORDER)


def scale_drawing(drawing):
    ext = drawing.find(".//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")
    if ext is None:
        return
    cx = int(ext.get("cx", "0"))
    cy = int(ext.get("cy", "0"))
    if cx <= 0 or cy <= 0:
        return
    target = int(COLUMN_WIDTH * 635 * 0.86)
    new_cx = target
    new_cy = int(round(cy * new_cx / cx))
    ext.set("cx", str(new_cx))
    ext.set("cy", str(new_cy))
    for a_ext in drawing.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}ext"):
        if a_ext.get("cx") is not None and a_ext.get("cy") is not None:
            a_ext.set("cx", str(new_cx))
            a_ext.set("cy", str(new_cy))


class State:
    def __init__(self):
        self.figure = 0
        self.table = 0
        self.algorithm = 0
        self.equation = 0
        self.reference = 0
        self.bookmark_id = -1
        self.bookmark_names = set()
        self.equation_bookmark = 100000
        self.h = [0, 0, 0, 0]
        self.figure_no = 0
        self.table_no = 0
        self.algorithm_no = 0
        self.last_front = None
        self.first_english = None
        self.last_before_english = None
        self.authors_p = None
        self.seen_body = False
        self.phase = "front"


def process_front(p, token, state):
    strip_marker(p, token)
    if token == "DOI":
        set_paragraph(p, "left", before=0, after=126, line=BODY_LINE, rule="exact")
        style_runs(p, "Times New Roman", "宋体", 10.5, bold=True)
    elif token == "TITLE":
        set_paragraph(p, "center", before=0, after=140, line=384, rule="exact",
                      keep_next=True)
        style_runs(p, "Times New Roman", "黑体", 16.0, bold=False)
    elif token == "AUTHORS":
        set_paragraph(p, "center", before=0, after=90, line=BODY_LINE,
                      rule="exact", keep_next=True)
        style_runs(p, "Times New Roman", "宋体", 12.0)
        state.authors_p = p
    elif token == "AFFIL":
        set_paragraph(p, "center", before=0, after=126, line=BODY_LINE,
                      rule="exact", keep_next=True)
        style_runs(p, "Times New Roman", "宋体", 9.0)
    elif token == "ABSTRACT":
        set_paragraph(p, "justify", before=0, after=0, line=BODY_LINE,
                      rule="exact", first_line=BODY_INDENT)
        style_runs(p, "Times New Roman", "宋体", 9.0)
        add_prefix_run(p, "摘  要：", "Times New Roman", "黑体", 9.0, bold=False)
    elif token == "KEYWORDS":
        set_paragraph(p, "justify", before=0, after=0, line=BODY_LINE,
                      rule="exact", first_line=BODY_INDENT)
        style_runs(p, "Times New Roman", "宋体", 9.0)
        add_prefix_run(p, "关键词：", "Times New Roman", "黑体", 9.0, bold=False)
    elif token == "CLC":
        raw = combined_text(p)
        raw = re.sub(r"^\s*NUDTTOK_CLC\s*", "", raw)
        fields = [part.strip() for part in raw.split("NUDTTOK_SEP")]
        clear_content(p)
        set_paragraph(p, "left", before=0, after=0, line=BODY_LINE,
                      rule="exact", first_line=BODY_INDENT)
        for index, field in enumerate(fields):
            if index:
                space_run = p.add_run("\u3000")
                set_run_fonts(space_run, "Times New Roman", "宋体", 9.0)
            if "：" in field:
                label, value = field.split("：", 1)
                label_run = p.add_run(label + "：")
                set_run_fonts(label_run, "Times New Roman", "黑体", 9.0, bold=False)
                value_run = p.add_run(value)
                set_run_fonts(value_run, "Times New Roman", "宋体", 9.0)
            else:
                run = p.add_run(field)
                set_run_fonts(run, "Times New Roman", "宋体", 9.0)


def process_body(p):
    set_paragraph(p, "justify", before=0, after=0, line=BODY_LINE,
                  rule="exact", first_line=BODY_INDENT)
    style_runs(p, "Times New Roman", "宋体", 10.5)


def heading_level(p):
    style = p._p.find(qn("w:pPr"))
    if style is None:
        return None
    pstyle = style.find(qn("w:pStyle"))
    if pstyle is None:
        return None
    value = pstyle.get(qn("w:val")) or ""
    match = re.match(r"Heading([1-4])$", value)
    if match:
        return int(match.group(1))
    if value.lower().startswith("heading"):
        tail = re.sub(r"[^0-9]", "", value)
        if tail and 1 <= int(tail) <= 4:
            return int(tail)
    return None


def process_heading(p, level, unnumbered, state):
    if unnumbered:
        remove_substring(p, TOKEN + "UNNUM")
        lstrip_text(p)
        prefix = ""
    else:
        state.h[level - 1] += 1
        for deeper in range(level, 4):
            state.h[deeper] = 0
        if level == 1:
            prefix = f"{state.h[0]}  "
        elif level == 2:
            prefix = f"{state.h[0]}.{state.h[1]}  "
        elif level == 3:
            prefix = f"{state.h[0]}.{state.h[1]}.{state.h[2]}  "
        else:
            prefix = f"（{state.h[3]}） "
    if level == 1:
        east, size, before, after = "黑体", 12.0, 152, 152
        first_line = 0
    elif level == 2:
        east, size, before, after = "黑体", 10.5, 152, 152
        first_line = 0
    elif level == 3:
        east, size, before, after = "楷体", 10.5, 152, 152
        first_line = 0
    else:
        east, size, before, after = "宋体", 10.5, 0, 0
        first_line = BODY_INDENT
    set_paragraph(p, "left", before=before, after=after, line=BODY_LINE,
                  rule="exact", first_line=first_line, keep_next=True)
    style_runs(p, "Times New Roman", east, size, bold=False)
    if prefix:
        add_prefix_run(p, prefix, "Times New Roman", east, size, bold=False)


def process_caption(p, token, state):
    strip_marker(p, token)
    if token == "FIGCAP_ZH":
        state.figure += 1
        state.figure_no = state.figure
        prefix = f"图{state.figure_no}  "
        east, size, bold = "宋体", 9.0, False
        keep_next, after = True, 0
        align = "center"
    elif token == "FIGCAP_EN":
        prefix = f"Fig.{state.figure_no}  "
        east, size, bold = "宋体", 9.0, False
        keep_next, after = False, 120
        align = "center"
    elif token == "TABCAP_ZH":
        state.table += 1
        state.table_no = state.table
        prefix = f"表 {state.table_no}  "
        east, size, bold = "黑体", 9.0, False
        keep_next, after = True, 0
        align = "center"
    elif token == "TABCAP_EN":
        prefix = f"Tab.{state.table_no}  "
        east, size, bold = "宋体", 9.0, False
        keep_next, after = True, 60
        align = "center"
    elif token == "ALGOCAP_ZH":
        state.algorithm += 1
        state.algorithm_no = state.algorithm
        prefix = f"算法{state.algorithm_no}  "
        east, size, bold = "黑体", 9.0, False
        keep_next, after = True, 0
        align = "center"
    else:
        prefix = f"Alg.{state.algorithm_no}  "
        east, size, bold = "宋体", 9.0, False
        keep_next, after = True, 60
        align = "center"
    before = 60 if token in ("TABCAP_ZH", "ALGOCAP_ZH") else 0
    set_paragraph(p, align, before=before, after=after, line=270, rule="exact",
                  first_line=0, keep_next=keep_next)
    style_runs(p, "Times New Roman", east, size, bold=bold)
    add_prefix_run(p, prefix, "Times New Roman", east, size, bold=bold)


def process_subcaption(p, token):
    strip_marker(p, token)
    set_paragraph(p, "center", before=0, after=60, line=270, rule="exact",
                  first_line=0, keep_next=True)
    style_runs(p, "Times New Roman", "宋体", 9.0)


def process_qed(p):
    remove_substring(p, TOKEN + "QED")
    clear_content(p)
    set_paragraph(p, "right", before=0, after=0, line=BODY_LINE, rule="exact",
                  first_line=0)
    run = p.add_run("\u25a1")
    set_run_fonts(run, "Times New Roman", "宋体", 10.5)


def process_theorem(p, token):
    match = re.match(r"THEOREM_(\d+)$", token)
    number = match.group(1) if match else "1"
    remove_substring(p, TOKEN + token)
    lstrip_text(p)
    process_body(p)
    add_prefix_run(p, f"定理{number}\u3000", "Times New Roman", "宋体", 10.5, bold=True)


def scan_bookmarks(body):
    max_id = -1
    names = set()
    for start in body.iter(qn("w:bookmarkStart")):
        name = start.get(qn("w:name"))
        if name:
            names.add(name)
        raw_id = start.get(qn("w:id"))
        if raw_id is not None:
            try:
                max_id = max(max_id, int(raw_id))
            except ValueError:
                pass
    return max_id, names


def add_field_char(p, kind):
    run = p.add_run()
    set_run_fonts(run, "Times New Roman", "宋体", 9.0)
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), kind)
    run._element.append(fld)
    return run


def add_instr_text(p, instruction):
    run = p.add_run()
    set_run_fonts(run, "Times New Roman", "宋体", 9.0)
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = " " + instruction + " "
    run._element.append(instr)
    return run


def add_number_text(p, text, hidden=False):
    run = p.add_run(text)
    if hidden:
        run._element.get_or_add_rPr().append(OxmlElement("w:vanish"))
    set_run_fonts(run, "Times New Roman", "宋体", 9.0)
    return run


def equation_object_position(run):
    obj = run.find(qn("w:object"))
    if obj is None:
        return
    height = None
    for shape in obj.iter("{%s}shape" % VML_NS):
        style = shape.get("style") or ""
        match = re.search(
            r"(?:^|;)\s*height:\s*([0-9]+(?:\.[0-9]+)?)\s*pt\b",
            style,
        )
        if match:
            height = float(match.group(1))
            break
    if height is None:
        return
    offset = -int(round(height * 2 * 0.8))
    if offset == 0:
        return
    rPr = run.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        run.insert(0, rPr)
    position = OxmlElement("w:position")
    position.set(qn("w:val"), str(offset))
    ordered_set(rPr, position, RPR_ORDER)


def process_equation(p, state):
    state.equation += 1
    number = str(state.equation)
    tabs = [("center", COLUMN_WIDTH // 2), ("right", COLUMN_WIDTH)]
    set_paragraph(p, "left", before=0, after=0, line=240, rule="auto",
                  first_line=0, tabs=tabs)
    for run in p._p.findall(qn("w:r")):
        equation_object_position(run)
    lead = OxmlElement("w:r")
    lead.append(OxmlElement("w:tab"))
    pPr = p._p.pPr
    pos = list(p._p).index(pPr) + 1 if pPr is not None else 0
    p._p.insert(pos, lead)
    tab_run = p.add_run()
    tab_run._element.append(OxmlElement("w:tab"))
    set_run_fonts(tab_run, "Times New Roman", "宋体", 9.0)

    add_field_char(p, "begin")
    add_instr_text(p, "MACROBUTTON MTPlaceRef")

    add_field_char(p, "begin")
    add_instr_text(p, "SEQ MTEqn \\h")
    add_field_char(p, "separate")
    add_number_text(p, number, hidden=True)
    add_field_char(p, "end")

    state.bookmark_id += 1
    bookmark_id = state.bookmark_id
    while True:
        state.equation_bookmark += 1
        bookmark_name = "ZEqnNum" + str(state.equation_bookmark)
        if bookmark_name not in state.bookmark_names:
            state.bookmark_names.add(bookmark_name)
            break
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bookmark_id))
    start.set(qn("w:name"), bookmark_name)
    p._p.append(start)

    add_number_text(p, "(")
    add_field_char(p, "begin")
    add_instr_text(p, "SEQ MTEqn \\c \\* ARABIC")
    add_field_char(p, "separate")
    add_number_text(p, number)
    add_field_char(p, "end")
    add_number_text(p, ")")

    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bookmark_id))
    p._p.append(end)
    add_field_char(p, "end")


def add_number_settings(body, state):
    if "MTNumberSettings" in state.bookmark_names:
        return
    first_p = None
    for child in body:
        if etree.QName(child).localname == "p":
            first_p = child
            break
    if first_p is None:
        return
    state.bookmark_id += 1
    bookmark_id = state.bookmark_id
    state.bookmark_names.add("MTNumberSettings")
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bookmark_id))
    start.set(qn("w:name"), "MTNumberSettings")
    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "宋体")
    rFonts.set(qn("w:cs"), "Times New Roman")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "000000")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    szcs = OxmlElement("w:szCs")
    szcs.set(qn("w:val"), "18")
    rPr.append(rFonts)
    rPr.append(OxmlElement("w:vanish"))
    rPr.append(color)
    rPr.append(sz)
    rPr.append(szcs)
    text = OxmlElement("w:t")
    text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    text.text = "MTNumberStyle=plain;MTNumberSide=right"
    run.append(rPr)
    run.append(text)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bookmark_id))
    pPr = first_p.find(qn("w:pPr"))
    insert_at = 1 if pPr is not None else 0
    first_p.insert(insert_at, start)
    first_p.insert(insert_at + 1, run)
    first_p.insert(insert_at + 2, end)


def process_image(p):
    set_paragraph(p, "center", before=60, after=0, line=240, rule="auto",
                  first_line=0, keep_next=True)
    for drawing in p._p.xpath(".//w:drawing"):
        scale_drawing(drawing)


def process_reference(p, token, state):
    strip_marker(p, token)
    if token == "REF_HEAD":
        set_paragraph(p, "left", before=152, after=152, line=BODY_LINE,
                      rule="exact", first_line=0, keep_next=True)
        style_runs(p, "Times New Roman", "黑体", 12.0, bold=False)
        return
    if token == "REF":
        state.reference += 1
        number = state.reference
        set_paragraph(p, "left", before=0, after=0, line=300, rule="auto",
                      left=BODY_INDENT, hanging=BODY_INDENT,
                      tabs=[("left", BODY_INDENT)])
        style_runs(p, "Times New Roman", "宋体", 9.0)
        from docx.text.run import Run
        label_run = p.add_run(f"[{number}]")
        set_run_fonts(label_run, "Times New Roman", "宋体", 9.0)
        tab_run = p.add_run()
        tab_run._element.append(OxmlElement("w:tab"))
        insert_runs_at_start(p, [label_run._element, tab_run._element])
        return
    set_paragraph(p, "left", before=0, after=0, line=300, rule="auto",
                  left=BODY_INDENT, first_line=0)
    style_runs(p, "Times New Roman", "宋体", 9.0)


def process_english(p, token):
    strip_marker(p, token)
    if token == "ENTITLE":
        set_paragraph(p, "center", before=0, after=120, line=384, rule="exact",
                      first_line=0, keep_next=True)
        style_runs(p, "Times New Roman", "宋体", 16.0, bold=True)
    elif token == "ENAUTHORS":
        set_paragraph(p, "center", before=0, after=60, line=BODY_LINE,
                      rule="exact", first_line=0, keep_next=True)
        style_runs(p, "Times New Roman", "宋体", 12.0)
    elif token == "ENAFFIL":
        set_paragraph(p, "center", before=0, after=120, line=270, rule="exact",
                      first_line=0, keep_next=True)
        style_runs(p, "Times New Roman", "宋体", 9.0)
    elif token == "ENABS_HEAD":
        set_paragraph(p, "left", before=0, after=0, line=BODY_LINE,
                      rule="exact", first_line=0, keep_next=True)
        style_runs(p, "Times New Roman", "宋体", 9.0, bold=True)
    elif token == "ENABS":
        set_paragraph(p, "justify", before=0, after=0, line=BODY_LINE,
                      rule="exact", first_line=0)
        style_runs(p, "Times New Roman", "宋体", 9.0)
        text = combined_text(p)
        match = re.match(r"^([A-Za-z][A-Za-z ]*:)\s*", text)
        if match and match.group(1).rstrip(":").strip() in EN_LABELS:
            label = match.group(1)
            remove_substring(p, label)
            lstrip_text(p)
            add_prefix_run(p, label + " ", "Times New Roman", "宋体", 9.0, bold=True)
    elif token == "ENKEYWORDS":
        set_paragraph(p, "justify", before=90, after=0, line=BODY_LINE,
                      rule="exact", first_line=0)
        style_runs(p, "Times New Roman", "宋体", 9.0)
        add_prefix_run(p, "Keywords: ", "Times New Roman", "宋体", 9.0, bold=True)


def add_bottom_border(p):
    pPr = p._p.get_or_add_pPr()
    old = pPr.find(qn("w:pBdr"))
    if old is not None:
        pPr.remove(old)
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    pBdr.append(bottom)
    ppr_set(pPr, pBdr)


def add_field(paragraph, instruction, cached):
    from docx.text.run import Run
    runs = []
    run = paragraph.add_run()
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "begin")
    run._element.append(fld)
    runs.append(run)
    run = paragraph.add_run()
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = " " + instruction + " "
    run._element.append(instr)
    runs.append(run)
    run = paragraph.add_run()
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "separate")
    run._element.append(fld)
    runs.append(run)
    run = paragraph.add_run(cached)
    runs.append(run)
    run = paragraph.add_run()
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "end")
    run._element.append(fld)
    runs.append(run)
    for run in runs:
        set_run_fonts(run, "Times New Roman", "宋体", 9.0)


def setup_sections(doc, state):
    body = doc.element.body
    old_final = body.find(qn("w:sectPr"))
    if old_final is not None:
        body.remove(old_final)
    if state.last_front is not None:
        attach_sectpr(state.last_front, make_sectpr(1, "nextPage"))
    has_english = state.first_english is not None
    if has_english:
        last_body = state.first_english
        # 找到 English 前面的同级块元素。
        previous = last_body.getprevious()
        while previous is not None and etree.QName(previous).localname == "sectPr":
            previous = previous.getprevious()
        # 将正文分节符挂到 English 之前的最后一个段落上。
        target = previous
        while target is not None and etree.QName(target).localname != "p":
            target = target.getprevious()
        if target is not None:
            from docx.text.paragraph import Paragraph
            attach_sectpr(Paragraph(target, doc._body), make_sectpr(2, "continuous"))
        final = make_sectpr(1, "nextPage")
        body.append(final)
    else:
        final = make_sectpr(2, "continuous")
        body.append(final)

    sections = doc.sections
    for section in sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
        section.header_distance = Cm(1.5)
        section.footer_distance = Cm(1.75)
        section.gutter = Cm(0)

    first = sections[0]
    header = first.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    clear_content(hp)
    set_paragraph(hp, "center", before=0, after=0, line=216, rule="exact",
                  first_line=0)
    add_bottom_border(hp)
    run = hp.add_run("国防科技大学学报")
    set_run_fonts(run, "Times New Roman", "宋体", 9.0)
    run = hp.add_run()
    run.add_break()
    set_run_fonts(run, "Times New Roman", "宋体", 9.0)
    run = hp.add_run("JOURNAL OF NATIONAL UNIVERSITY OF DEFENSE TECHNOLOGY")
    set_run_fonts(run, "Times New Roman", "宋体", 9.0)

    footer = first.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    clear_content(fp)
    set_paragraph(fp, "center", before=0, after=0, line=216, rule="exact",
                  first_line=0)
    add_field(fp, "PAGE", "1")

    # 后续节显式引用同一页眉页脚。
    hdr_ref = first._sectPr.find(qn("w:headerReference"))
    ftr_ref = first._sectPr.find(qn("w:footerReference"))
    for section in sections[1:]:
        if hdr_ref is not None:
            ref = copy.deepcopy(hdr_ref)
            section._sectPr.insert(0, ref)
        if ftr_ref is not None:
            ref = copy.deepcopy(ftr_ref)
            pos = len(section._sectPr.findall(qn("w:headerReference")))
            section._sectPr.insert(pos, ref)


def add_authors_footnote_reference(p):
    # 在原有星号所在 run 的位置插入脚注引用与可见星号；源文件无星号时追加到行尾。
    anchor = None
    for run in reversed(p.runs):
        if run.text and "*" in run.text:
            run.text = run.text.replace("*", "", 1)
            anchor = run._element
            break
    from docx.text.run import Run
    ref_run = p.add_run()
    set_run_fonts(ref_run, "Times New Roman", "宋体", 1.0, color="FFFFFF")
    ref = OxmlElement("w:footnoteReference")
    ref.set(qn("w:customMarkFollows"), "1")
    ref.set(qn("w:id"), "2")
    ref_run._element.append(ref)
    star_run = p.add_run("*")
    set_run_fonts(star_run, "Times New Roman", "宋体", 12.0)
    rpr = star_run._element.get_or_add_rPr()
    vert = OxmlElement("w:vertAlign")
    vert.set(qn("w:val"), "superscript")
    rpr.append(vert)
    if anchor is not None:
        anchor.addnext(ref_run._element)
        ref_run._element.addnext(star_run._element)


def build_footnote_xml(existing_xml: bytes, meta: dict) -> bytes:
    root = etree.fromstring(existing_xml)
    ns = {"w": W_NS}
    footnote = etree.SubElement(root, "{%s}footnote" % W_NS)
    footnote.set("{%s}id" % W_NS, "2")
    entries = []
    if meta.get("received"):
        entries.append(("*", "收稿日期：", meta["received"]))
    if meta.get("fund"):
        entries.append(("", "基金项目：", meta["fund"]))
    if meta.get("firstauthor"):
        entries.append(("", "第一作者：", meta["firstauthor"]))
    if meta.get("correspondingauthor"):
        entries.append(("*", "通信作者：", meta["correspondingauthor"]))
    if meta.get("citation"):
        entries.append(("", "引用格式：", meta["citation"]))
    if meta.get("citationen"):
        entries.append(("", "Citation: ", meta["citationen"]))
    for star, label, value in entries:
        p = etree.SubElement(footnote, "{%s}p" % W_NS)
        pPr = etree.SubElement(p, "{%s}pPr" % W_NS)
        spacing = etree.SubElement(pPr, "{%s}spacing" % W_NS)
        spacing.set("{%s}before" % W_NS, "0")
        spacing.set("{%s}after" % W_NS, "0")
        spacing.set("{%s}line" % W_NS, "270")
        spacing.set("{%s}lineRule" % W_NS, "exact")
        ind = etree.SubElement(pPr, "{%s}ind" % W_NS)
        ind.set("{%s}firstLine" % W_NS, "0")
        ind.set("{%s}left" % W_NS, "0")
        jc = etree.SubElement(pPr, "{%s}jc" % W_NS)
        jc.set("{%s}val" % W_NS, "left")
        if star:
            r = etree.SubElement(p, "{%s}r" % W_NS)
            rPr = etree.SubElement(r, "{%s}rPr" % W_NS)
            rf = etree.SubElement(rPr, "{%s}rFonts" % W_NS)
            rf.set("{%s}ascii" % W_NS, "Times New Roman")
            rf.set("{%s}hAnsi" % W_NS, "Times New Roman")
            rf.set("{%s}eastAsia" % W_NS, "宋体")
            sz = etree.SubElement(rPr, "{%s}sz" % W_NS)
            sz.set("{%s}val" % W_NS, "18")
            szcs = etree.SubElement(rPr, "{%s}szCs" % W_NS)
            szcs.set("{%s}val" % W_NS, "18")
            t = etree.SubElement(r, "{%s}t" % W_NS)
            t.text = star
        r = etree.SubElement(p, "{%s}r" % W_NS)
        rPr = etree.SubElement(r, "{%s}rPr" % W_NS)
        rf = etree.SubElement(rPr, "{%s}rFonts" % W_NS)
        rf.set("{%s}ascii" % W_NS, "Times New Roman")
        rf.set("{%s}hAnsi" % W_NS, "Times New Roman")
        rf.set("{%s}eastAsia" % W_NS, "宋体")
        b = etree.SubElement(rPr, "{%s}b" % W_NS)
        sz = etree.SubElement(rPr, "{%s}sz" % W_NS)
        sz.set("{%s}val" % W_NS, "18")
        szcs = etree.SubElement(rPr, "{%s}szCs" % W_NS)
        szcs.set("{%s}val" % W_NS, "18")
        t = etree.SubElement(r, "{%s}t" % W_NS)
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = label
        r = etree.SubElement(p, "{%s}r" % W_NS)
        rPr = etree.SubElement(r, "{%s}rPr" % W_NS)
        rf = etree.SubElement(rPr, "{%s}rFonts" % W_NS)
        rf.set("{%s}ascii" % W_NS, "Times New Roman")
        rf.set("{%s}hAnsi" % W_NS, "Times New Roman")
        rf.set("{%s}eastAsia" % W_NS, "宋体")
        sz = etree.SubElement(rPr, "{%s}sz" % W_NS)
        sz.set("{%s}val" % W_NS, "18")
        szcs = etree.SubElement(rPr, "{%s}szCs" % W_NS)
        szcs.set("{%s}val" % W_NS, "18")
        t = etree.SubElement(r, "{%s}t" % W_NS)
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = value
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def enable_footnote_layout_compat(doc):
    settings = doc.settings.element
    compat = settings.find(qn("w:compat"))
    if compat is None:
        compat = OxmlElement("w:compat")
        for child in settings:
            if etree.QName(child).localname in SETTINGS_AFTER_COMPAT:
                child.addprevious(compat)
                break
        else:
            settings.append(compat)
    if compat.find(qn("w:footnoteLayoutLikeWW8")) is None:
        element = OxmlElement("w:footnoteLayoutLikeWW8")
        for child in compat:
            if etree.QName(child).localname not in COMPAT_BEFORE_FOOTNOTE:
                child.addprevious(element)
                break
        else:
            compat.append(element)


def patch_footnotes(docx_path: Path, meta: dict):
    data = docx_path.read_bytes()
    tmp = docx_path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            content = zin.read(item.filename)
            if item.filename == "word/footnotes.xml":
                content = build_footnote_xml(content, meta)
            zout.writestr(item, content)
    tmp.replace(docx_path)


def apply_layout(raw_path: Path, output_path: Path, meta: dict):
    doc = Document(raw_path)
    body = doc.element.body
    state = State()
    state.bookmark_id, state.bookmark_names = scan_bookmarks(body)
    from docx.text.paragraph import Paragraph
    children = [child for child in list(body) if etree.QName(child).localname != "sectPr"]
    for element in children:
        tag = etree.QName(element).localname
        if tag == "tbl":
            process_table(element, doc)
            state.seen_body = True
            state.phase = "body"
            continue
        if tag != "p":
            continue
        p = Paragraph(element, doc._body)
        text = combined_text(p)
        stripped = text.strip()
        token = marker_token(p)
        if token in EN_TOKENS:
            if state.first_english is None:
                state.first_english = element
            state.phase = "english"
            process_english(p, token)
            continue
        if token in FRONT_TOKENS:
            state.last_front = element
            process_front(p, token, state)
            continue
        if token in REF_TOKENS:
            state.seen_body = True
            state.phase = "references"
            process_reference(p, token, state)
            continue
        if token == "SUBCAP":
            state.seen_body = True
            state.phase = "body"
            process_subcaption(p, token)
            continue
        if token in CAPTION_TOKENS:
            state.seen_body = True
            state.phase = "body"
            process_caption(p, token, state)
            continue
        if token == "QED":
            state.seen_body = True
            process_qed(p)
            continue
        if token and token.startswith("THEOREM_"):
            state.seen_body = True
            process_theorem(p, token)
            continue
        if token == "UNNUM":
            state.seen_body = True
            level = heading_level(p) or 1
            process_heading(p, level, True, state)
            continue
        if not stripped and p._p.xpath(".//w:object"):
            state.seen_body = True
            process_equation(p, state)
            continue
        if not stripped and p._p.xpath(".//w:drawing"):
            state.seen_body = True
            process_image(p)
            continue
        if not stripped:
            body.remove(element)
            continue
        level = heading_level(p)
        if level is not None:
            state.seen_body = True
            state.phase = "body"
            process_heading(p, level, False, state)
            continue
        state.seen_body = True
        state.phase = "body"
        process_body(p)

    add_number_settings(body, state)
    setup_sections(doc, state)
    if state.authors_p is not None and any(
        meta.get(key) for key in (
            "received", "fund", "firstauthor", "correspondingauthor",
            "citation", "citationen",
        )
    ):
        add_authors_footnote_reference(state.authors_p)
    tmp = output_path.with_suffix(".layout.docx")
    enable_footnote_layout_compat(doc)
    doc.save(tmp)
    if any(meta.get(key) for key in (
        "received", "fund", "firstauthor", "correspondingauthor",
        "citation", "citationen",
    )):
        patch_footnotes(tmp, meta)
    shutil.move(str(tmp), str(output_path))
