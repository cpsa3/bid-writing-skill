#!/usr/bin/env python3
"""
bid-writing-skill: 政企出版级纯 OOXML 标书精排 Word (.docx) 构建引擎

特性：
- 零 Pandoc 依赖（基于 python-docx + lxml + Pillow）
- 支持明标政务深蓝（gov-blue，体系A：宋体小四纯黑正文 + 黑体层级标题）与暗标纯净（blind-bid）双套版式
- 三节分治：第 1 节封面（支持 --cover-mode auto/merged/chapter/none；合订本含正/副本与签字栏，单章分册自动去正副本与空白签字栏，消除合订漏签废标风险）；第 2 节卷首评标索引与原生预填充目录（零打开弹窗，罗马页码 I, II）；第 3 节正文（页眉底横线 + 第 1 页起连续阿拉伯页码 PAGE / SECTIONPAGES）
- 页边距安全：默认等宽安全边距（左右 2.6cm，兼顾电子标评审与单面装订），双面装订可显式加 --duplex-mirror 启用镜像页边距与装订线
- 出版级正文排版：小四 12pt 纯黑宋体 + Times New Roman + 两端对齐 + 首行缩进 2 字符 + 固定值 22 磅行距 + 孤行控制 + 行内代码取消蓝字花屏
- 表格智能列宽引擎：按列内容权重自动分配非等宽列（序号列收窄、内容列加宽），严格遵循 Markdown 列对齐标记，强制跨页重复表头（<w:tblHeader/>）与防断行（<w:cantSplit/>）
- 表题/图题自动识别居中加粗并强制 keep_with_next，杜绝标题/表题孤行
- 双遍构建（--two-pass）：LibreOffice 转 PDF + pypdf 优先读 PDF 书签（免疫中文 CJK 字体映射差异）精准回填卷首评标索引与原生 TOC 域缓存页码
- 自动净化 Word 底层 core_properties 元数据（防清标工具痕迹与暗标泄密）
"""

import argparse
import datetime
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor


INLINE_TOKEN_RE = re.compile(r"(\*\*[^*]+\*\*|`[^`]+`|\*[^*\n]+\*|【\s*待补充[^】]*】|【\s*待确认[^】]*】)")
IMG_LINE_RE = re.compile(r"^!\[([^\]]*)\]\(([^)]+)\)\s*$")
HEADING_RE = re.compile(r"^(#{1,4})\s+(.+?)\s*$")
BULLET_RE = re.compile(r"^(\s*)[-*+]\s+(.+)$")
ORDERED_RE = re.compile(r"^(\s*)(\d+)[\.\)）、]\s+(.+)$")
TABLE_CAP_RE = re.compile(r"^(?:\*\*)?(表\s*\d+[-—]\d+[^*\n]*?)(?:\*\*)?$")
SIGN_NOTE_RE = re.compile(r"^\*([^*]+)\*$")
META_QUOTE_RE = re.compile(r"^>\s*\*\*(?:编制单位|对应项目|核心响应目标|编制说明|评分权重|得分点)\*\*")
PLACEHOLDER_RE = re.compile(r"(【\s*待(?:补充|确认)[^】]*】|\bTODO\b|\bFIXME\b|\[TBD\])")
RISK_LEAK_RE = re.compile(
    r"(（\s*\d+\s*分\s*）|必中得分点|命中[①②③④⑤⑥⑦⑧⑨⑩]|对应评分点[①②③④⑤⑥⑦⑧⑨⑩\d]|靶向命中评分标准|废标红线|一票否决项)"
)

NARROW_HEADER_HINTS = ("序号", "编号", "场次", "课时", "周次", "数量", "密级")
TAG_HEADER_HINTS = ("响应状态", "预期判定", "状态", "级别", "等级", "触发时点", "核查结果", "责任岗位", "责任编组", "签字", "时间")


def hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_run_font(
    run,
    cn_font: str,
    en_font: str,
    size_pt: float,
    bold: bool = False,
    color_hex: Optional[str] = None,
) -> None:
    run.font.name = en_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_hex:
        run.font.color.rgb = hex_to_rgb(color_hex)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:eastAsia"), cn_font)
    rfonts.set(qn("w:ascii"), en_font)
    rfonts.set(qn("w:hAnsi"), en_font)
    rfonts.set(qn("w:cs"), en_font)
    # 声明东亚语言为 zh-CN，根除 Word 对正常中文标题/表头误报英文拼写红线
    lang = rpr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rpr.append(lang)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")


def add_field(
    paragraph,
    field_instr: str,
    cn_font: str,
    en_font: str,
    size_pt: float = 9.0,
    color_hex: str = "333333",
    cached_value: str = "",
    dirty: bool = False,
) -> None:
    run = paragraph.add_run()
    set_run_font(run, cn_font, en_font, size_pt, color_hex=color_hex)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    if dirty:
        fld_begin.set(qn("w:dirty"), "true")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instr} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    if cached_value:
        r_val = paragraph.add_run(cached_value)
        set_run_font(r_val, cn_font, en_font, size_pt, color_hex=color_hex)
    r_end = paragraph.add_run()
    set_run_font(r_end, cn_font, en_font, size_pt, color_hex=color_hex)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)


def add_bookmark_to_paragraph(paragraph, bookmark_id: int, bookmark_name: str) -> None:
    """在标题段落首尾植入 Word 原生书签，供卷首《评标索引对照表》PAGEREF 域动态精准取页码。"""
    p_el = paragraph._p
    bm_start = OxmlElement("w:bookmarkStart")
    bm_start.set(qn("w:id"), str(bookmark_id))
    bm_start.set(qn("w:name"), bookmark_name)
    bm_end = OxmlElement("w:bookmarkEnd")
    bm_end.set(qn("w:id"), str(bookmark_id))
    pPr = p_el.find(qn("w:pPr"))
    insert_idx = list(p_el).index(pPr) + 1 if pPr is not None else 0
    p_el.insert(insert_idx, bm_start)
    p_el.append(bm_end)


def set_para_bottom_border(paragraph, color_hex: str = "B8CBE0", sz: int = 6, space: int = 4) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="{space}" w:color="{color_hex.lstrip("#")}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)


def set_section_page_num_type(section, fmt: str = "decimal", start: int = 1) -> None:
    sectPr = section._sectPr
    for old in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(old)
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:fmt"), fmt)
    pg.set(qn("w:start"), str(start))
    sectPr.append(pg)


def apply_section_geometry(section, style: Dict[str, Any]) -> None:
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    m = style["margin_cm"]
    section.top_margin = Cm(m["top"])
    section.bottom_margin = Cm(m["bottom"])
    section.left_margin = Cm(m["left"])
    section.right_margin = Cm(m["right"])
    section.gutter = Cm(style.get("gutter_cm", 0.7))
    section.header_distance = Cm(1.4)
    section.footer_distance = Cm(1.3)


def apply_body_line_spacing(p_fmt, style: Dict[str, Any]) -> None:
    # 使用 AT_LEAST（最小值 22 磅）而非 EXACT（固定值）：对小四 12pt 正文视觉完全等同 22 磅，且遇特殊高字形绝不裁切
    if style.get("line_spacing_pt"):
        p_fmt.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        p_fmt.line_spacing = Pt(style["line_spacing_pt"])
    else:
        p_fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        p_fmt.line_spacing = style.get("line_spacing", 1.45)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex.lstrip("#")}"/>')
    tcPr.append(shd)


def set_table_borders(table, border_hex: str) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="8" w:space="0" w:color="{border_hex}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{border_hex}"/>'
        f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def set_table_borderless(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def set_cell_box_border(cell, border_hex: str = "1B365D", sz: int = 6) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    bdr = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{border_hex}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{border_hex}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{border_hex}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{border_hex}"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(bdr)


def set_row_repeat_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_cell_margins(cell, top=65, bottom=65, left=95, right=95) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for k, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{k}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_width_dxa(cell, width_dxa: int) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcW")):
        tcPr.remove(old)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(width_dxa))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)


def clean_cjk_backtick_spaces(text: str) -> str:
    """清理 Markdown 中文行内反引号去壳后相邻中文字符间的多余半角空格（如“与 `机密★长期` 现场”→“与机密★长期现场”）。"""
    text = re.sub(
        r"([\u4e00-\u9fff，。；：、（）《》“”])\s+(\*\*`[\u4e00-\u9fff][^`\n]*`\*\*|`[\u4e00-\u9fff][^`\n]*`)",
        r"\1\2",
        text,
    )
    text = re.sub(
        r"(\*\*`[^`\n]*[\u4e00-\u9fff]`\*\*|`[^`\n]*[\u4e00-\u9fff]`)\s+([\u4e00-\u9fff，。；：、（）《》“”])",
        r"\1\2",
        text,
    )
    return text


def add_rich_runs(
    paragraph,
    text: str,
    style: Dict[str, Any],
    size_pt: float,
    base_color: Optional[str] = None,
    draft_mode: bool = True,
) -> None:
    text = clean_cjk_backtick_spaces(text)
    cn_font = style["font_cn"]
    en_font = style["font_en"]
    body_col = base_color if base_color is not None else style.get("body_color_hex", "000000")
    pos = 0
    for m in INLINE_TOKEN_RE.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos : m.start()])
            set_run_font(r, cn_font, en_font, size_pt, bold=False, color_hex=body_col)
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2].replace("`", "")
            r = paragraph.add_run(inner)
            set_run_font(r, cn_font, en_font, size_pt, bold=True, color_hex=body_col)
        elif tok.startswith("`") and tok.endswith("`"):
            # 政企标书正文中行内技术词/参数保持纯黑正文字色，避免蓝字花屏
            r = paragraph.add_run(tok[1:-1])
            set_run_font(r, cn_font, en_font, size_pt, bold=False, color_hex=body_col)
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = paragraph.add_run(tok[1:-1].replace("`", ""))
            set_run_font(r, cn_font, en_font, max(9.5, size_pt - 0.5), bold=False, color_hex="333333")
            r.italic = True
        else:
            r = paragraph.add_run(tok)
            set_run_font(r, cn_font, en_font, size_pt, bold=True, color_hex="B91C1C")
            if draft_mode:
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        set_run_font(r, cn_font, en_font, size_pt, bold=False, color_hex=body_col)


def parse_md_table(lines: List[str], start_idx: int) -> Tuple[List[List[str]], List[str], int]:
    rows: List[List[str]] = []
    aligns: List[str] = []
    i = start_idx
    while i < len(lines) and lines[i].strip().startswith("|"):
        raw = lines[i].strip().strip("|")
        cells = [c.strip().replace("<br/>", "\n").replace("<br>", "\n") for c in raw.split("|")]
        rows.append(cells)
        i += 1
    # Parse and drop separator row (--- / :---: / ---:)
    if len(rows) >= 2 and all(re.match(r"^:?-{2,}:?$", c.replace(" ", "")) for c in rows[1] if c):
        for c in rows[1]:
            cs = c.replace(" ", "")
            if cs.startswith(":") and cs.endswith(":"):
                aligns.append("center")
            elif cs.endswith(":"):
                aligns.append("right")
            else:
                aligns.append("left")
        rows.pop(1)
    return rows, aligns, i


def effective_char_len(txt: str) -> float:
    clean = re.sub(r"\*\*|`", "", txt or "").strip()
    if not clean:
        return 0.0
    cjk = len(re.findall(r"[\u4e00-\u9fff]", clean))
    other = len(clean) - cjk
    return cjk * 1.0 + other * 0.55


def compute_col_widths_cm(rows: List[List[str]], total_width_cm: float) -> List[float]:
    """智能列宽分配引擎：短标识列（序号/状态/周次）紧凑定宽，长方案描述列按内容平方根加权分配宽空间。"""
    ncols = max(len(r) for r in rows)
    if ncols <= 1:
        return [total_width_cm]

    headers = [re.sub(r"\*\*|`|\s+", "", rows[0][c] if c < len(rows[0]) else "") for c in range(ncols)]
    fixed_caps: Dict[int, Tuple[float, float]] = {}  # col -> (min_cm, max_cm)
    weights: List[float] = []

    for c in range(ncols):
        body_lens = sorted(effective_char_len(rows[r][c] if c < len(rows[r]) else "") for r in range(1, len(rows)))
        hdr_len = effective_char_len(headers[c])
        p80 = body_lens[int(len(body_lens) * 0.8)] if body_lens else hdr_len
        max_b = body_lens[-1] if body_lens else hdr_len

        h = headers[c]
        if h in ("序号", "场次", "数量") or (h.startswith("序号") and max_b <= 4):
            fixed_caps[c] = (1.10, 1.35)
            weights.append(1.0)
        elif any(k in h for k in NARROW_HEADER_HINTS) and max_b <= 12:
            fixed_caps[c] = (1.50, 2.35)
            weights.append(1.4)
        elif any(k in h for k in TAG_HEADER_HINTS) and p80 <= 12:
            fixed_caps[c] = (1.75, 2.65)
            weights.append(max(1.6, math.sqrt(max(p80, hdr_len) + 2.0)))
        else:
            # 自适应内容列：避免短标题列过窄，也防止单格极长吞掉其他列
            min_w = 1.85 if ncols <= 6 else 1.55
            fixed_caps[c] = (min_w, total_width_cm * 0.58)
            score = max(hdr_len * 0.85, p80 * 0.8 + max_b * 0.2)
            weights.append(max(1.8, math.sqrt(score + 3.5)))

    # 迭代约束归一化，确保所有列严格落在 [min_cm, max_cm] 且总和 == total_width_cm
    widths = [0.0] * ncols
    locked = set()
    rem_width = total_width_cm

    for _ in range(6):
        free = [c for c in range(ncols) if c not in locked]
        if not free:
            break
        wsum = sum(weights[c] for c in free) or 1.0
        changed = False
        for c in free:
            cand = rem_width * (weights[c] / wsum)
            lo, hi = fixed_caps[c]
            if cand < lo:
                widths[c] = lo
                locked.add(c)
                rem_width -= lo
                changed = True
            elif cand > hi:
                widths[c] = hi
                locked.add(c)
                rem_width -= hi
                changed = True
        if not changed:
            for c in free:
                widths[c] = rem_width * (weights[c] / wsum)
            break

    # 最终微调消除浮点偏差
    tot = sum(widths)
    if tot > 0:
        scale = total_width_cm / tot
        widths = [round(w * scale, 3) for w in widths]
    return widths


def configure_table_pr_ecma376(table, total_dxa: int, border_hex: str) -> None:
    """严格按 ECMA-376 CT_TblPrBase 标准子元素顺序重建 tblPr（tblW -> jc -> tblInd -> tblBorders -> tblLayout -> tblLook），杜绝跨平台 Word/WPS 错位。"""
    tblPr = table._tbl.tblPr
    for child in list(tblPr):
        tblPr.remove(child)

    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    tblPr.append(jc)

    tblInd = OxmlElement("w:tblInd")
    tblInd.set(qn("w:w"), "0")
    tblInd.set(qn("w:type"), "dxa")
    tblPr.append(tblInd)

    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="8" w:space="0" w:color="{border_hex}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{border_hex}"/>'
        f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)

    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    tblLook = parse_xml(
        f'<w:tblLook {nsdecls("w")} w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'
    )
    tblPr.append(tblLook)


def add_styled_table(
    doc: Document,
    rows: List[List[str]],
    aligns: List[str],
    style: Dict[str, Any],
    total_width_cm: float,
    draft_mode: bool,
    pageref_cells: Optional[Dict[Tuple[int, int], Tuple[str, str]]] = None,
) -> None:
    if not rows:
        return
    ncols = max(len(r) for r in rows)
    col_widths_cm = compute_col_widths_cm(rows, total_width_cm)
    col_widths_dxa = [int(round(w * 566.929)) for w in col_widths_cm]
    total_dxa = sum(col_widths_dxa)

    tbl = doc.add_table(rows=len(rows), cols=ncols)
    tbl.autofit = False
    configure_table_pr_ecma376(tbl, total_dxa, style["table_border_hex"])

    tblGrid = tbl._tbl.tblGrid
    if tblGrid is not None:
        for old in list(tblGrid):
            tblGrid.remove(old)
        for wd in col_widths_dxa:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(wd))
            tblGrid.append(gc)

    hdr_size = style.get("table_header_size_pt", 10.5)
    body_size = style.get("table_body_size_pt", 9.5)
    body_col = style.get("body_color_hex", "000000")
    nrows = len(rows)

    for r_idx, row_vals in enumerate(rows):
        row = tbl.rows[r_idx]
        set_row_cant_split(row)
        if r_idx == 0:
            set_row_repeat_header(row)
        # 出版级表格防拆散规则：
        # 1) 小表（≤6 行）：0..N-2 行全部 keep_with_next，整表完整落在一页绝不腰斩
        # 2) 长表（≥7 行）：表头(Row 0) + 第 1 数据行(Row 1)强制 keep_with_next，杜绝页尾只挂“表头+1孤行”
        keep_row_next = (nrows <= 6 and r_idx < nrows - 1) or (nrows >= 7 and r_idx in (0, 1))

        for c_idx in range(ncols):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            cell = row.cells[c_idx]
            set_cell_width_dxa(cell, col_widths_dxa[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=65, bottom=65, left=85, right=85)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.first_line_indent = Cm(0)
            if keep_row_next:
                p.paragraph_format.keep_with_next = True

            if r_idx == 0:
                set_cell_shading(cell, style["table_header_bg"])
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                clean_v = re.sub(r"\*\*(.*?)\*\*", r"\1", val).replace("`", "")
                r = p.add_run(clean_v)
                set_run_font(
                    r,
                    style["font_heading_cn"],
                    style["font_en"],
                    hdr_size,
                    bold=True,
                    color_hex=style["table_header_fg"],
                )
            else:
                if r_idx % 2 == 0:
                    set_cell_shading(cell, style["table_zebra_bg"])
                col_align = aligns[c_idx] if c_idx < len(aligns) else "left"
                if col_align == "center":
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif col_align == "right":
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                else:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

                if pageref_cells and (r_idx, c_idx) in pageref_cells:
                    bm_name, cached_pg = pageref_cells[(r_idx, c_idx)]
                    r1 = p.add_run("第 ")
                    set_run_font(r1, style["font_cn"], style["font_en"], body_size, color_hex=body_col)
                    add_field(
                        p,
                        f"PAGEREF {bm_name} \\h",
                        style["font_cn"],
                        style["font_en"],
                        body_size,
                        color_hex=body_col,
                        cached_value=cached_pg,
                        dirty=False,
                    )
                    r2 = p.add_run(" 页")
                    set_run_font(r2, style["font_cn"], style["font_en"], body_size, color_hex=body_col)
                else:
                    add_rich_runs(p, val, style, body_size, base_color=body_col, draft_mode=draft_mode)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)


def add_heading_styled(
    doc: Document,
    level: int,
    text: str,
    style: Dict[str, Any],
    bookmark: Optional[Tuple[int, str]] = None,
    as_outline: bool = True,
) -> None:
    p = doc.add_heading("", level=min(level, 4)) if as_outline else doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.widow_control = True
    p.paragraph_format.first_line_indent = Cm(0)
    sizes = {
        1: style["h1_size_pt"],
        2: style["h2_size_pt"],
        3: style["h3_size_pt"],
        4: style["h4_size_pt"],
    }
    colors = {
        1: style["primary_hex"],
        2: style["primary_hex"],
        3: style["secondary_hex"],
        4: style.get("body_color_hex", "000000"),
    }
    if level == 1:
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(10)
        if style.get("h1_bottom_border", True):
            set_para_bottom_border(p, color_hex=style["primary_hex"], sz=12, space=4)
    elif level == 2:
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
    elif level == 3:
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(4)
    else:
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(3)
    clean_t = re.sub(r"\*\*(.*?)\*\*", r"\1", clean_cjk_backtick_spaces(text)).replace("`", "").strip()
    r = p.add_run(clean_t)
    set_run_font(r, style["font_heading_cn"], style["font_en"], sizes[level], bold=True, color_hex=colors[level])
    if bookmark:
        add_bookmark_to_paragraph(p, bookmark[0], bookmark[1])


def add_table_caption(doc: Document, caption_text: str, style: Dict[str, Any]) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.widow_control = True
    clean_c = re.sub(r"\*\*(.*?)\*\*", r"\1", clean_cjk_backtick_spaces(caption_text)).replace("`", "").strip()
    r = p.add_run(clean_c)
    set_run_font(
        r,
        style["font_heading_cn"],
        style["font_en"],
        style.get("caption_size_pt", 10.5),
        bold=True,
        color_hex=style.get("body_color_hex", "000000"),
    )


def find_soffice() -> Optional[str]:
    cands = [
        os.environ.get("SOFFICE_BIN", ""),
        shutil.which("soffice") or "",
        shutil.which("soffice.exe") or "",
        shutil.which("libreoffice") or "",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in cands:
        if c and Path(c).is_file():
            return c
    return None


def export_pdf_for_calibration(docx_path: Path, out_pdf: Path) -> Tuple[bool, str]:
    """优先调用本机真实 Microsoft Word 导出 PDF 以获得 0 误差原生排版页码；无 Word 时回退 LibreOffice。"""
    force_soffice = os.environ.get("BID_FORCE_SOFFICE", "") == "1"

    # 1. macOS 原生 Microsoft Word（放入 Office 沙箱 TemporaryItems + HFS 路径，零弹窗全静默）
    if not force_soffice and sys.platform == "darwin" and Path("/Applications/Microsoft Word.app").exists():
        word_tmp_root = Path.home() / "Library/Group Containers/UBF8T346G9.Office/TemporaryItems"
        if word_tmp_root.exists():
            work_dir = word_tmp_root / f"bid_twopass_{os.getpid()}"
            try:
                if work_dir.exists():
                    shutil.rmtree(work_dir, ignore_errors=True)
                work_dir.mkdir(parents=True, exist_ok=True)
                tmp_in = work_dir / "input.docx"
                tmp_out = work_dir / "output.pdf"
                shutil.copy2(docx_path, tmp_in)
                tmp_out.touch()
                as_script = (
                    f'set inFile to POSIX file "{tmp_in}"\n'
                    f'set outFile to (POSIX file "{tmp_out}") as text\n'
                    'tell application "Microsoft Word"\n'
                    "    set display alerts to none\n"
                    "    open inFile read only true\n"
                    "    set d to active document\n"
                    "    save as d file name outFile file format format PDF\n"
                    "    close d saving no\n"
                    "end tell\n"
                )
                proc = subprocess.run(
                    ["osascript", "-e", as_script],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                    timeout=90,
                )
                if proc.returncode == 0 and tmp_out.is_file() and tmp_out.stat().st_size > 1000:
                    shutil.copy2(tmp_out, out_pdf)
                    return True, "Microsoft Word (macOS)"
            except Exception:
                pass
            finally:
                shutil.rmtree(work_dir, ignore_errors=True)

    # 2. Windows 原生 Microsoft Word COM
    if not force_soffice and sys.platform == "win32":
        ps = shutil.which("powershell") or shutil.which("pwsh")
        if ps:
            in_s = str(docx_path.resolve()).replace("'", "''")
            out_s = str(out_pdf.resolve()).replace("'", "''")
            ps_cmd = (
                "$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0; "
                f"$d = $w.Documents.Open('{in_s}', $false, $true); "
                f"$d.ExportAsFixedFormat('{out_s}', 17); $d.Close($false); $w.Quit()"
            )
            try:
                proc = subprocess.run(
                    [ps, "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                    timeout=90,
                )
                if proc.returncode == 0 and out_pdf.is_file() and out_pdf.stat().st_size > 1000:
                    return True, "Microsoft Word (Windows)"
            except Exception:
                pass

    # 3. 回退 LibreOffice Headless（自动注入系统/Office 中文字体目录，减少跨引擎误差）
    soffice = find_soffice()
    if not soffice:
        return False, "none"
    with tempfile.TemporaryDirectory(prefix="bid_lo_calib_") as td:
        td_p = Path(td)
        lo_prof = td_p / "lo_profile"
        env = os.environ.copy()
        font_dirs = [
            d
            for d in (
                "/Applications/Microsoft Word.app/Contents/Resources/DFonts",
                "/System/Library/Fonts/Supplemental",
                "/System/Library/Fonts",
                "/Library/Fonts",
                "/usr/share/fonts",
            )
            if Path(d).is_dir()
        ]
        if font_dirs and "FONTCONFIG_FILE" not in env:
            fc_cache = td_p / "fc_cache"
            fc_cache.mkdir(exist_ok=True)
            dirs_xml = "\n".join(f"  <dir>{d}</dir>" for d in font_dirs)
            fc_conf = td_p / "fonts.conf"
            fc_conf.write_text(
                '<?xml version="1.0"?>\n<!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd">\n'
                f"<fontconfig>\n{dirs_xml}\n  <cachedir>{fc_cache}</cachedir>\n</fontconfig>\n",
                encoding="utf-8",
            )
            env["FONTCONFIG_FILE"] = str(fc_conf)
        proc = subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={lo_prof.resolve().as_uri()}",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                td,
                str(docx_path),
            ],
            env=env,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        pdf_file = td_p / f"{docx_path.stem}.pdf"
        if proc.returncode == 0 and pdf_file.is_file():
            shutil.copy2(pdf_file, out_pdf)
            return True, "LibreOffice (fallback)"
    return False, "failed"


def collect_toc_headings(md_files: List[Path]) -> List[Tuple[int, str]]:
    """按正文顺序采集全部 1～3 级标题，用于预填充 Word 原生 TOC 域缓存（零弹窗即显完整目录）。"""
    items: List[Tuple[int, str]] = []
    for md_path in md_files:
        in_code = False
        for raw_ln in md_path.read_text(encoding="utf-8", errors="ignore").splitlines():
            s = raw_ln.strip()
            if s.startswith("```"):
                in_code = not in_code
                continue
            if in_code:
                continue
            m = HEADING_RE.match(s)
            if m:
                lvl = len(m.group(1))
                if 1 <= lvl <= 3:
                    clean_t = re.sub(r"\*\*(.*?)\*\*", r"\1", clean_cjk_backtick_spaces(m.group(2))).replace("`", "").strip()
                    if clean_t:
                        items.append((lvl, clean_t))
    return items


def add_populated_toc(
    doc: Document,
    toc_headings: List[Tuple[int, str]],
    toc_pages: Optional[List[int]],
    style: Dict[str, Any],
    printable_width_cm: float,
) -> None:
    """写入标准 OOXML TOC 域并预填充 1～3 级目录缓存行（右对齐点线 + 校准页码），打开零弹窗且即显完整目录，同时保留右键更新域能力。"""
    body_col = style.get("body_color_hex", "000000")
    tab_pos_dxa = int(round(printable_width_cm * 566.929))

    if not toc_headings:
        p_toc = doc.add_paragraph()
        add_field(p_toc, 'TOC \\o "1-3" \\h \\z \\u', style["font_cn"], style["font_en"], 10.5, body_col, dirty=False)
        return

    for idx, (lvl, title) in enumerate(toc_headings):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        indent_cm = {1: 0.0, 2: 0.45, 3: 0.90}.get(lvl, 0.90)
        p.paragraph_format.left_indent = Cm(indent_cm)
        p.paragraph_format.space_before = Pt(4 if lvl == 1 else 1.5)
        p.paragraph_format.space_after = Pt(2.5 if lvl == 1 else 1.5)
        p.paragraph_format.line_spacing = 1.25

        # 右对齐引导点线制表位
        pPr = p._p.get_or_add_pPr()
        tabs = parse_xml(
            f'<w:tabs {nsdecls("w")}>'
            f'  <w:tab w:val="right" w:leader="dot" w:pos="{tab_pos_dxa}"/>'
            f"</w:tabs>"
        )
        pPr.append(tabs)

        # 首行打开原生 Word TOC 域（不设 dirty="true"，杜绝 Word 打开弹出安全警示框）
        if idx == 0:
            r_open = p.add_run()
            fld_begin = OxmlElement("w:fldChar")
            fld_begin.set(qn("w:fldCharType"), "begin")
            instr = OxmlElement("w:instrText")
            instr.set(qn("xml:space"), "preserve")
            instr.text = ' TOC \\o "1-3" \\h \\z \\u '
            fld_sep = OxmlElement("w:fldChar")
            fld_sep.set(qn("w:fldCharType"), "separate")
            r_open._r.append(fld_begin)
            r_open._r.append(instr)
            r_open._r.append(fld_sep)

        sz = 11.0 if lvl == 1 else (10.5 if lvl == 2 else 10.0)
        is_bold = lvl == 1
        cn_f = style["font_heading_cn"] if lvl == 1 else style["font_cn"]
        pg_str = str(toc_pages[idx]) if (toc_pages and idx < len(toc_pages) and toc_pages[idx] > 0) else ""

        rt = p.add_run(title)
        set_run_font(rt, cn_f, style["font_en"], sz, bold=is_bold, color_hex=body_col)
        if pg_str:
            rtab = p.add_run("\t")
            set_run_font(rtab, cn_f, style["font_en"], sz, bold=False, color_hex=body_col)
            rpg = p.add_run(pg_str)
            set_run_font(rpg, style["font_en"], style["font_en"], sz, bold=is_bold, color_hex=body_col)

        if idx == len(toc_headings) - 1:
            r_close = p.add_run()
            fld_end = OxmlElement("w:fldChar")
            fld_end.set(qn("w:fldCharType"), "end")
            r_close._r.append(fld_end)


def extract_physical_pages(
    pdf_path: Path,
    anchors: List[str],
    toc_headings: Optional[List[Tuple[int, str]]] = None,
) -> Tuple[Dict[str, int], List[int]]:
    """用 pypdf 提取评标索引锚点与全量 1～3 级目录标题的正文物理页码（第 3 节正文首页记为第 1 页）。"""
    try:
        from pypdf import PdfReader
    except ImportError:
        print("[WARN] pypdf not installed in current python; cannot extract physical pages.", file=sys.stderr)
        return {}, []

    reader = PdfReader(str(pdf_path))
    outline_entries: List[Tuple[str, int]] = []
    front_titles = {"评标索引对照表（技术响应快速导航）", "本章评标响应对照索引表", "目录"}

    def walk_outline(items: Any) -> None:
        for it in items:
            if isinstance(it, list):
                walk_outline(it)
            else:
                try:
                    title_c = re.sub(r"\s+", "", getattr(it, "title", "") or "")
                    pg = reader.get_destination_page_number(it) + 1
                except Exception:
                    continue
                if title_c and title_c not in front_titles:
                    outline_entries.append((title_c, pg))

    try:
        if getattr(reader, "outline", None):
            walk_outline(reader.outline)
    except Exception:
        pass

    # 顺序精确匹配全量 1～3 级正文标题页码（支持多章重名子标题）
    raw_toc_pages: List[int] = []
    if toc_headings and outline_entries:
        cursor = 0
        for _, htxt in toc_headings:
            hc = re.sub(r"\s+", "", htxt)
            found_pg = 0
            for j in range(cursor, len(outline_entries)):
                ot, opg = outline_entries[j]
                if ot == hc or (len(hc) >= 4 and (hc in ot or ot in hc)):
                    found_pg = opg
                    cursor = j + 1
                    break
            raw_toc_pages.append(found_pg)

    # 匹配卷首评标索引锚点（H1 章节起始页）
    anchor_map = {re.sub(r"\s+", "", a): a for a in anchors if a}
    raw_anchor_pages: Dict[str, int] = {}
    for ot, opg in outline_entries:
        for a_c, orig_a in anchor_map.items():
            if orig_a in raw_anchor_pages:
                continue
            if a_c == ot or (len(a_c) >= 4 and a_c in ot):
                raw_anchor_pages[orig_a] = opg

    # 计算第 3 节正文起始 PDF 页偏移量（严格扣除封面 + 评标索引 + 可能跨页的目录）
    nonzero_pages = [p for p in raw_toc_pages if p > 0] or list(raw_anchor_pages.values())
    if nonzero_pages:
        offset = min(nonzero_pages) - 1
        cal_anchors = {k: max(1, v - offset) for k, v in raw_anchor_pages.items()}
        cal_toc = [max(1, p - offset) if p > 0 else 0 for p in raw_toc_pages]
        return cal_anchors, cal_toc

    # 回退/原生 Word PDF 正文逐页文本匹配（支持无 PDF 书签的 Microsoft Word 导出 PDF，逐页精确提取 1～3 级目录与章节锚点）
    total = len(reader.pages)
    page_texts: List[str] = []
    page_lines: List[List[str]] = []
    body_start_idx = -1
    footer_re = re.compile(r"第\s*(\d+)\s*页\s*/\s*共\s*(\d+)\s*页")
    for idx in range(total):
        raw_t = reader.pages[idx].extract_text() or ""
        page_texts.append(re.sub(r"\s+", "", raw_t))
        page_lines.append([re.sub(r"\s+", "", ln) for ln in raw_t.splitlines() if ln.strip()])
        if body_start_idx == -1:
            mf = footer_re.search(raw_t)
            if mf and int(mf.group(1)) == 1:
                body_start_idx = idx

    if body_start_idx == -1:
        # 兜底定位：跳过封面/索引/目录，寻找首个 TOC 一级标题出现页（且跳过包含点线引导符的目录页）
        first_h = re.sub(r"\s+", "", toc_headings[0][1]) if toc_headings else ""
        for idx in range(1, total):
            if "......" in page_texts[idx] or "……" in page_texts[idx]:
                continue
            if first_h and first_h in page_texts[idx]:
                body_start_idx = idx
                break
        if body_start_idx == -1:
            body_start_idx = 3 if total > 3 else 0

    def _match_heading_strict(hc: str, p_idx: int) -> bool:
        """严格匹配：仅当页内存在“整行即标题”或“标题折成两行”时命中，绝不用子串匹配，避免正文交叉引用（如《七、（三）xxx方案》）被误当成章标题。"""
        if not hc:
            return False
        lns = page_lines[p_idx]
        for k, ln in enumerate(lns):
            if ln == hc:
                return True
            # 标题行带编号前缀/页眉尾巴时：整行以标题结尾或开头且长度接近
            if len(hc) >= 4 and (ln.startswith(hc) or ln.endswith(hc)) and len(ln) <= len(hc) + 6:
                return True
            # 折行标题：本行是标题前缀、下一行补全
            if k + 1 < len(lns) and len(ln) >= 4 and hc.startswith(ln) and (ln + lns[k + 1]) == hc:
                return True
        return False

    def _find_heading_page(hc: str, start_p: int) -> int:
        """先在 [start_p, total) 严格找；找不到再退一步用“标题行以标题开头”的宽松匹配，仍不用任意子串。"""
        for p_idx in range(start_p, total):
            if _match_heading_strict(hc, p_idx):
                return p_idx
        for p_idx in range(start_p, total):
            for ln in page_lines[p_idx]:
                if len(hc) >= 4 and ln.startswith(hc):
                    return p_idx
        return -1

    cal_toc_text: List[int] = []
    if toc_headings:
        cursor_pg = body_start_idx
        for lvl, htxt in toc_headings:
            hc = re.sub(r"\s+", "", htxt)
            found_idx = _find_heading_page(hc, cursor_pg)
            if found_idx >= 0:
                cal_toc_text.append((found_idx - body_start_idx) + 1)
                cursor_pg = found_idx
            else:
                cal_toc_text.append(0)

    cursor_a = body_start_idx
    cal_anchors_text: Dict[str, int] = {}
    for orig_a in anchors:
        if not orig_a:
            continue
        a_c = re.sub(r"\s+", "", orig_a)
        found_idx = _find_heading_page(a_c, cursor_a)
        if found_idx >= 0:
            cal_anchors_text[orig_a] = (found_idx - body_start_idx) + 1
            cursor_a = found_idx

    if cal_anchors_text or any(p > 0 for p in cal_toc_text):
        return cal_anchors_text, cal_toc_text
    return {}, []


def extract_first_h1(md_path: Path) -> str:
    for ln in md_path.read_text(encoding="utf-8", errors="ignore").splitlines()[:30]:
        m = HEADING_RE.match(ln.strip())
        if m and len(m.group(1)) == 1:
            return re.sub(r"\*\*(.*?)\*\*", r"\1", m.group(2)).replace("`", "").strip()
    return md_path.stem


def configure_header(section, text: str, style: Dict[str, Any], is_blind: bool) -> None:
    section.header.is_linked_to_previous = False
    hp = section.header.paragraphs[0]
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after = Pt(2)
    if style.get("show_header_project", True) and not is_blind and text:
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run(text)
        set_run_font(hr, style["font_cn"], style["font_en"], 9.0, color_hex="4B5563")
        if style.get("header_bottom_border", True):
            set_para_bottom_border(hp, color_hex=style["table_border_hex"], sz=6, space=3)


def set_cell_bottom_border(cell, border_hex: str = "333333", sz: int = 6) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    bdr = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{border_hex}"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(bdr)


def build_cover_page(
    doc: Document,
    md_files: List[Path],
    ssot_cfg: Dict[str, Any],
    style: Dict[str, Any],
    total_width_cm: float,
    draft_mode: bool,
    effective_cover_mode: str = "merged",
) -> None:
    proj = ssot_cfg.get("project", {})
    proj_name = proj.get("name", "技术响应文件")
    proj_code = proj.get("code", "")
    bidder = proj.get("bidder", "")
    bid_date = str(proj.get("bid_date", "")).strip() or f"{datetime.date.today().year}年  月  日"
    is_blind = bool(proj.get("is_blind_bid", False))
    body_col = style.get("body_color_hex", "000000")
    is_chapter_cover = effective_cover_mode == "chapter"

    # 封面顶部栏：
    # - 涉密项目严格遵循《国家秘密定密管理暂行规定》与 GB/T 9704-2012：左上角顶格三号黑体（16pt）无框标注“密级★保密期限”（如 机密★长期），合订本右上角放“正本 / 副本”方框；
    # - 非涉密项目保持合订本左上角“正本 / 副本”方框，单章分册均不输出“正本 / 副本”与空白签字栏。
    show_copy_box = style.get("show_copy_box_on_cover", True) and not is_chapter_cover
    is_classified_label = bool(proj.get("is_classified") and str(proj.get("classification_label", "")).strip())
    if not is_blind and (show_copy_box or is_classified_label):
        top_tbl = doc.add_table(rows=1, cols=2)
        top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        top_tbl.autofit = False
        set_table_borderless(top_tbl)
        if is_classified_label:
            left_w = int(round((total_width_cm - 3.8) * 566.929))
            right_w = int(round(3.8 * 566.929))
        else:
            left_w = int(round(3.8 * 566.929))
            right_w = int(round((total_width_cm - 3.8) * 566.929))
        tblPr = top_tbl._tbl.tblPr
        tblW = OxmlElement("w:tblW")
        tblW.set(qn("w:w"), str(left_w + right_w))
        tblW.set(qn("w:type"), "dxa")
        tblPr.append(tblW)
        tblLayout = OxmlElement("w:tblLayout")
        tblLayout.set(qn("w:type"), "fixed")
        tblPr.append(tblLayout)
        for old in list(top_tbl._tbl.tblGrid):
            top_tbl._tbl.tblGrid.remove(old)
        for wd in (left_w, right_w):
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(wd))
            top_tbl._tbl.tblGrid.append(gc)

        c_left, c_right = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
        set_cell_width_dxa(c_left, left_w)
        set_cell_width_dxa(c_right, right_w)
        c_left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        c_right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        if is_classified_label:
            set_cell_margins(c_left, top=40, bottom=40, left=0, right=60)
            set_cell_margins(c_right, top=60, bottom=60, left=60, right=60)
            pl = c_left.paragraphs[0]
            pl.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pl.paragraph_format.first_line_indent = Cm(0)
            pl.paragraph_format.space_before = Pt(0)
            pl.paragraph_format.space_after = Pt(0)
            rl = pl.add_run(str(proj["classification_label"]).strip())
            # 三号黑体（16pt）、顶格、无框、不加“密级：”前缀
            set_run_font(rl, style["font_heading_cn"], style["font_en"], 16, bold=True, color_hex="000000")
            if show_copy_box:
                set_cell_box_border(c_right, border_hex=style["primary_hex"], sz=8)
                pr = c_right.paragraphs[0]
                pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pr.paragraph_format.space_before = Pt(0)
                pr.paragraph_format.space_after = Pt(0)
                rr = pr.add_run("正本 / 副本")
                set_run_font(rr, style["font_heading_cn"], style["font_en"], 12, bold=True, color_hex=style["primary_hex"])
        else:
            set_cell_margins(c_left, top=60, bottom=60, left=80, right=80)
            set_cell_margins(c_right, top=60, bottom=60, left=80, right=80)
            if show_copy_box:
                set_cell_box_border(c_left, border_hex=style["primary_hex"], sz=8)
                pl = c_left.paragraphs[0]
                pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pl.paragraph_format.space_before = Pt(0)
                pl.paragraph_format.space_after = Pt(0)
                rl = pl.add_run("正本 / 副本")
                set_run_font(rl, style["font_heading_cn"], style["font_en"], 12, bold=True, color_hex=style["primary_hex"])

    # 顶部装饰线（用段前距替代多个空回车，界面清爽无多余 ↵）
    if not is_blind:
        p_rule1 = doc.add_paragraph()
        p_rule1.paragraph_format.space_before = Pt(64)
        p_rule1.paragraph_format.space_after = Pt(20)
        set_para_bottom_border(p_rule1, color_hex=style["primary_hex"], sz=18, space=1)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(8 if not is_blind else 84)
    p_title.paragraph_format.space_after = Pt(18)
    p_title.paragraph_format.line_spacing = 1.4
    rt = p_title.add_run(proj_name)
    set_run_font(rt, style["font_heading_cn"], style["font_en"], 22, bold=True, color_hex=style["primary_hex"])

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_before = Pt(6)
    p_sub.paragraph_format.space_after = Pt(10)
    base_sub = "技术响应文件（技术分册）" if is_chapter_cover else "技术响应文件"
    sub_label = base_sub + (" · 内部审校草稿" if draft_mode else "")
    rsub = p_sub.add_run(sub_label)
    set_run_font(rsub, style["font_heading_cn"], style["font_en"], 18, bold=True, color_hex=style["secondary_hex"])

    # 单章 Word 封面显式标出各自章名，合订本标明全册合订
    p_vol = doc.add_paragraph()
    p_vol.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_vol.paragraph_format.space_before = Pt(4)
    p_vol.paragraph_format.space_after = Pt(16)
    vol_txt = extract_first_h1(md_files[0]) if len(md_files) == 1 else f"（全 {len(md_files)} 章完整合订本）"
    rvol = p_vol.add_run(vol_txt)
    set_run_font(rvol, style["font_heading_cn"], style["font_en"], 14, bold=True, color_hex=style["primary_hex"])

    if not is_blind:
        p_rule2 = doc.add_paragraph()
        p_rule2.paragraph_format.space_before = Pt(4)
        p_rule2.paragraph_format.space_after = Pt(120)
        set_para_bottom_border(p_rule2, color_hex=style["table_border_hex"], sz=6, space=1)
    else:
        p_vol.paragraph_format.space_after = Pt(130)

    # 封面底部 3 列标准政府公文信息栏：单章分册不输出空白“法定代表人签字栏”，避免合并装订引发重复签章废标风险
    meta_rows: List[Tuple[str, str, bool]] = []  # (label, value, right_align_hint)
    if proj_code and not is_blind:
        meta_rows.append(("项目编号", proj_code, False))
    if style.get("show_bidder_on_cover", True) and not is_blind and bidder:
        meta_rows.append(("投标人", bidder, False))
    if not is_blind and not is_chapter_cover:
        meta_rows.append(("法定代表人", "（签字或盖章）", True))
    if not is_blind:
        meta_rows.append(("编制日期", bid_date, False))

    if meta_rows:
        mtbl = doc.add_table(rows=len(meta_rows), cols=3)
        mtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        mtbl.autofit = False
        set_table_borderless(mtbl)
        k_w = int(round(3.4 * 566.929))
        c_w = int(round(0.6 * 566.929))
        v_w = int(round(8.4 * 566.929))
        tblPr = mtbl._tbl.tblPr
        tblW = OxmlElement("w:tblW")
        tblW.set(qn("w:w"), str(k_w + c_w + v_w))
        tblW.set(qn("w:type"), "dxa")
        tblPr.append(tblW)
        tblLayout = OxmlElement("w:tblLayout")
        tblLayout.set(qn("w:type"), "fixed")
        tblPr.append(tblLayout)
        for old in list(mtbl._tbl.tblGrid):
            mtbl._tbl.tblGrid.remove(old)
        for wd in (k_w, c_w, v_w):
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(wd))
            mtbl._tbl.tblGrid.append(gc)

        for idx_r, (k, v, align_right) in enumerate(meta_rows):
            row = mtbl.rows[idx_r]
            set_row_cant_split(row)
            ck, cc, cv = row.cells[0], row.cells[1], row.cells[2]
            for cell, wd in ((ck, k_w), (cc, c_w), (cv, v_w)):
                set_cell_width_dxa(cell, wd)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
            set_cell_margins(ck, top=160, bottom=55, left=20, right=20)
            set_cell_margins(cc, top=160, bottom=55, left=0, right=40)
            set_cell_margins(cv, top=160, bottom=55, left=100, right=80)
            set_cell_bottom_border(cv, border_hex="000000", sz=6)

            # 左列：分散对齐，确保“投标人 / 项目编号 / 法定代表人 / 编制日期”左右严丝合缝对齐
            pk = ck.paragraphs[0]
            pk.alignment = WD_ALIGN_PARAGRAPH.DISTRIBUTE
            pk.paragraph_format.space_before = Pt(0)
            pk.paragraph_format.space_after = Pt(0)
            rk = pk.add_run(k)
            set_run_font(rk, style["font_heading_cn"], style["font_en"], 13, bold=True, color_hex=body_col)

            # 中列：独立冒号
            pc = cc.paragraphs[0]
            pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pc.paragraph_format.space_before = Pt(0)
            pc.paragraph_format.space_after = Pt(0)
            rc = pc.add_run("：")
            set_run_font(rc, style["font_heading_cn"], style["font_en"], 13, bold=True, color_hex=body_col)

            # 右列：值 + 原生连续下划线
            pv = cv.paragraphs[0]
            pv.alignment = WD_ALIGN_PARAGRAPH.RIGHT if align_right else WD_ALIGN_PARAGRAPH.CENTER
            pv.paragraph_format.space_before = Pt(0)
            pv.paragraph_format.space_after = Pt(0)
            rv = pv.add_run(v)
            set_run_font(
                rv,
                style["font_cn"],
                style["font_en"],
                13 if not align_right else 11.5,
                bold=False,
                color_hex="6B7280" if align_right else body_col,
            )


def build_document(
    md_files: List[Path],
    ssot_cfg: Dict[str, Any],
    style: Dict[str, Any],
    charts_dir: Optional[Path],
    out_docx: Path,
    mode: str,
    page_map: Optional[Dict[str, int]] = None,
    toc_pages: Optional[List[int]] = None,
    cover_mode: str = "auto",
) -> Dict[str, Any]:
    doc = Document()

    # 基础 Normal 样式：严禁在 Normal 基类写死固定行距（否则图片/大标题继承后会被拦腰裁切！）；仅设 1.15 倍自适应行距并声明 zh-CN
    normal = doc.styles["Normal"]
    normal.font.name = style["font_en"]
    normal.font.size = Pt(style["body_size_pt"])
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    normal.paragraph_format.line_spacing = 1.15
    nrpr = normal.element.get_or_add_rPr()
    nlang = nrpr.find(qn("w:lang"))
    if nlang is None:
        nlang = OxmlElement("w:lang")
        nrpr.append(nlang)
    nlang.set(qn("w:val"), "en-US")
    nlang.set(qn("w:eastAsia"), "zh-CN")

    # 刻意不写 <w:updateFields w:val="true"/>：防止 Microsoft Word 打开文档时弹出“可能引用了其他文件”的惊悚安全警示框；
    # 改为在目录域内预填充校准后的 1～3 级目录缓存行，打开零弹窗即显完整目录。
    settings = doc.settings.element
    if style.get("mirror_margins", False):
        if settings.find(qn("w:mirrorMargins")) is None:
            settings.append(OxmlElement("w:mirrorMargins"))

    m = style["margin_cm"]
    gutter_cm = style.get("gutter_cm", 0.0)
    printable_width_cm = round(21.0 - m["left"] - m["right"] - gutter_cm, 2)

    proj = ssot_cfg.get("project", {})
    proj_name = proj.get("name", "技术响应文件")
    proj_code = proj.get("code", "")
    bidder = proj.get("bidder", "")
    is_blind = bool(proj.get("is_blind_bid", False))
    draft_mode = mode == "draft"
    body_col = style.get("body_color_hex", "000000")
    header_text = f"{proj_name}（{proj_code}）" if proj_code else proj_name

    effective_cover = cover_mode
    if effective_cover == "auto":
        effective_cover = "merged" if len(md_files) > 1 else "chapter"

    # ========= Section 1: 封面（无页眉、无页码；cover_mode=none 时跳过） =========
    if effective_cover != "none":
        sec1 = doc.sections[0]
        apply_section_geometry(sec1, style)
        build_cover_page(
            doc, md_files, ssot_cfg, style, printable_width_cm, draft_mode, effective_cover_mode=effective_cover
        )
        sec2 = doc.add_section()
    else:
        sec2 = doc.sections[0]

    # ========= Section 2: 卷首评标索引 + 目录（罗马页码 I, II...） =========
    apply_section_geometry(sec2, style)
    set_section_page_num_type(sec2, fmt="upperRoman", start=1)
    configure_header(sec2, header_text, style, is_blind)
    sec2.footer.is_linked_to_previous = False
    fp2 = sec2.footer.paragraphs[0]
    fp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2a = fp2.add_run("- ")
    set_run_font(r2a, style["font_cn"], style["font_en"], 9.0, color_hex="333333")
    add_field(fp2, "PAGE", style["font_cn"], style["font_en"], 9.0, "333333")
    r2b = fp2.add_run(" -")
    set_run_font(r2b, style["font_cn"], style["font_en"], 9.0, color_hex="333333")

    all_scoring = ssot_cfg.get("scoring_index", [])
    scoring_items = all_scoring if len(md_files) > 1 else []
    anchor_to_bookmark: Dict[str, Tuple[int, str]] = {}
    if scoring_items:
        add_heading_styled(doc, 1, "评标索引对照表（技术响应快速导航）", style, as_outline=False)
        p_note = doc.add_paragraph()
        p_note.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_note.paragraph_format.first_line_indent = Cm(style.get("first_line_indent_cm", 0.85))
        p_note.paragraph_format.space_after = Pt(6)
        apply_body_line_spacing(p_note.paragraph_format, style)
        note_txt = (
            "为便于评标专家快速定位各项技术评审要点，现将招标技术评审项与本响应文件正文对应章节及起始页码对照索引如下（草稿态页码采用 Word 动态交叉引用域，更新域后自动同步）："
            if draft_mode
            else "为便于评标专家快速定位各项技术评审要点，现将招标技术评审项与本响应文件正文对应章节及起始页码对照索引如下："
        )
        rn = p_note.add_run(note_txt)
        set_run_font(rn, style["font_cn"], style["font_en"], style["body_size_pt"], color_hex=body_col)

        has_sub_items = any(bool(it.get("sub_items")) for it in scoring_items)
        if has_sub_items:
            idx_rows = [["序号", "技术响应方案（对应章节）", "对应评审要点与节号快速定位", "正文起始页码"]]
        else:
            idx_rows = [["序号", "技术响应方案", "对应章节标题", "正文起始页码"]]
        pageref_map: Dict[Tuple[int, int], Tuple[str, str]] = {}
        for idx_s, item in enumerate(scoring_items, 1):
            anchor = item.get("anchor_heading", item.get("title", ""))
            bm_name = f"_BID_SEC_{idx_s}"
            anchor_to_bookmark[re.sub(r"\s+", "", anchor)] = (100 + idx_s, bm_name)
            cached_pg = str(page_map[anchor]) if (page_map and anchor in page_map) else str(idx_s)
            if has_sub_items:
                idx_rows.append([item.get("id", ""), anchor, item.get("sub_items", ""), f"第 {cached_pg} 页"])
            else:
                idx_rows.append([item.get("id", ""), item.get("title", ""), anchor, f"第 {cached_pg} 页"])
            pageref_map[(idx_s, 3)] = (bm_name, cached_pg)
        add_styled_table(
            doc,
            idx_rows,
            ["center", "left", "left", "center"],
            style,
            printable_width_cm,
            draft_mode=False,
            pageref_cells=pageref_map,
        )
        doc.add_page_break()
    elif len(md_files) == 1 and all_scoring:
        # 单章独立编译模式：自动匹配本章评审要点并输出紧凑《本章评标响应对照索引表》，提升单章评标定位效率
        cur_name = md_files[0].name
        cur_h1 = extract_first_h1(md_files[0])
        matched_item = None
        for it in all_scoring:
            if it.get("chapter_file") == cur_name or (
                it.get("anchor_heading") and it.get("anchor_heading") in cur_h1
            ):
                matched_item = it
                break
        if matched_item and (matched_item.get("scoring_details") or matched_item.get("sub_items")):
            toc_headings_preview = collect_toc_headings(md_files)
            # 映射节号（如 "1" / "3.1"）到实际标题与校准页码，彻底解决单章索引表只显示“第1节”过简的问题
            sec_title_map: Dict[str, Tuple[str, int]] = {}
            for h_idx, (hlvl, htxt) in enumerate(toc_headings_preview):
                pg_val = toc_pages[h_idx] if (toc_pages and h_idx < len(toc_pages) and toc_pages[h_idx] > 0) else 0
                m_cn = re.match(r"^([一二三四五六七八九十]+)[、.]\s*(.+)$", htxt)
                m_num = re.match(r"^(\d+(?:\.\d+)*)[、.]?\s+(.+)$", htxt)
                cn_to_num = {"一": "1", "二": "2", "三": "3", "四": "4", "五": "5", "六": "6", "七": "7", "八": "8", "九": "9", "十": "10"}
                if m_cn and m_cn.group(1) in cn_to_num:
                    sec_title_map[cn_to_num[m_cn.group(1)]] = (htxt, pg_val)
                elif m_num:
                    sec_title_map[m_num.group(1)] = (htxt, pg_val)

            def enrich_loc(loc_txt: str) -> Tuple[str, str, str]:
                m_s = re.search(r"第?\s*(\d+(?:\.\d+)?)\s*节", loc_txt)
                if m_s and m_s.group(1) in sec_title_map:
                    real_h, real_pg = sec_title_map[m_s.group(1)]
                    pg_s = f"第 {real_pg} 页" if real_pg > 0 else "见正文目录"
                    if real_h not in loc_txt and len(loc_txt) <= 12:
                        return f"{loc_txt}（{real_h}）", pg_s, real_h
                    return loc_txt, pg_s, real_h
                return loc_txt, "见正文目录", ""

            s_rows: List[List[str]] = [["序号", "招标评审要点 / 响应项", "本方案对应节号与核心响应亮点", "正文页码"]]
            ch_pageref_map: Dict[Tuple[int, int], Tuple[str, str]] = {}
            bm_counter = 0

            def bind_ch_pageref(row_idx: int, real_h: str, pg_s: str) -> None:
                nonlocal bm_counter
                if not real_h:
                    return
                hclean = re.sub(r"\s+", "", real_h)
                if hclean not in anchor_to_bookmark:
                    bm_counter += 1
                    anchor_to_bookmark[hclean] = (200 + bm_counter, f"_BID_CH_SEC_{bm_counter}")
                _, bm_name = anchor_to_bookmark[hclean]
                m_num_pg = re.search(r"(\d+)", pg_s)
                cached_n = m_num_pg.group(1) if m_num_pg else "1"
                ch_pageref_map[(row_idx, 3)] = (bm_name, cached_n)

            if matched_item.get("scoring_details"):
                for p_idx, d in enumerate(matched_item["scoring_details"], 1):
                    loc_s, pg_s, real_h = enrich_loc(d.get("section", ""))
                    hl = d.get("highlight", "")
                    desc = f"{loc_s}：{hl}" if hl else loc_s
                    s_rows.append([str(p_idx), d.get("point", ""), desc, pg_s])
                    bind_ch_pageref(p_idx, real_h, pg_s)
            else:
                parts = [seg.strip() for seg in re.split(r"[；;]+", matched_item["sub_items"]) if seg.strip()]
                for p_idx, seg in enumerate(parts, 1):
                    m_seg = re.match(r"^(?:[①②③④⑤⑥⑦⑧⑨⑩]|\d+[、.)）])\s*([^（(]+?)\s*[（(](.+)[）)]$", seg)
                    if m_seg:
                        loc_s, pg_s, real_h = enrich_loc(m_seg.group(2).strip())
                        s_rows.append([str(p_idx), m_seg.group(1).strip(), loc_s, pg_s])
                        bind_ch_pageref(p_idx, real_h, pg_s)
                    else:
                        m_other = re.match(r"^([^（(]+?)[（(](.+)[）)]$", seg)
                        if m_other:
                            loc_s, pg_s, real_h = enrich_loc(m_other.group(2).strip())
                            s_rows.append([str(p_idx), m_other.group(1).strip(), loc_s, pg_s])
                            bind_ch_pageref(p_idx, real_h, pg_s)
                        else:
                            loc_s, pg_s, real_h = enrich_loc(seg)
                            s_rows.append([str(p_idx), "综合支撑与扩展响应", loc_s, pg_s])
                            bind_ch_pageref(p_idx, real_h, pg_s)
            if len(s_rows) > 1:
                add_heading_styled(doc, 1, "本章评标响应对照索引表", style, as_outline=False)
                p_sn = doc.add_paragraph()
                p_sn.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p_sn.paragraph_format.first_line_indent = Cm(style.get("first_line_indent_cm", 0.85))
                p_sn.paragraph_format.space_after = Pt(6)
                apply_body_line_spacing(p_sn.paragraph_format, style)
                rsn = p_sn.add_run(
                    f"为便于评标专家逐项核验本方案对招标文件技术评审要点的完整响应情况，现将《{matched_item.get('title', cur_h1)}》核心评审要点、正文对应节号、量化亮点与页码对照索引如下："
                )
                set_run_font(rsn, style["font_cn"], style["font_en"], style["body_size_pt"], color_hex=body_col)
                add_styled_table(
                    doc,
                    s_rows,
                    ["center", "left", "left", "center"],
                    style,
                    printable_width_cm,
                    draft_mode=False,
                    pageref_cells=ch_pageref_map or None,
                )
                doc.add_page_break()

    add_heading_styled(doc, 1, "目  录", style, as_outline=False)
    toc_headings = collect_toc_headings(md_files)
    add_populated_toc(doc, toc_headings, toc_pages, style, printable_width_cm)
    if draft_mode:
        p_toc_tip = doc.add_paragraph()
        p_toc_tip.paragraph_format.space_before = Pt(6)
        rtip = p_toc_tip.add_run("（草稿提示：修改正文后可在 Word 或 WPS 中右键点击目录选择“更新域”同步页码）")
        set_run_font(rtip, style["font_cn"], style["font_en"], 9.0, color_hex="6B7280")

    # ========= Section 3: 正文（第 1 页起连续阿拉伯页码 PAGE / SECTIONPAGES） =========
    sec3 = doc.add_section()
    apply_section_geometry(sec3, style)
    set_section_page_num_type(sec3, fmt="decimal", start=1)
    configure_header(sec3, header_text, style, is_blind)
    sec3.footer.is_linked_to_previous = False
    fp3 = sec3.footer.paragraphs[0]
    fp3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = fp3.add_run("第 ")
    set_run_font(fr1, style["font_cn"], style["font_en"], 9.0, color_hex="333333")
    add_field(fp3, "PAGE", style["font_cn"], style["font_en"], 9.0, "333333")
    fr2 = fp3.add_run(" 页 / 共 ")
    set_run_font(fr2, style["font_cn"], style["font_en"], 9.0, color_hex="333333")
    add_field(fp3, "SECTIONPAGES", style["font_cn"], style["font_en"], 9.0, "333333")
    fr3 = fp3.add_run(" 页")
    set_run_font(fr3, style["font_cn"], style["font_en"], 9.0, color_hex="333333")

    stats = {
        "chapters": len(md_files),
        "images_embedded": 0,
        "images_missing": [],
        "tables": 0,
        "table_captions": 0,
        "final_blockers": [],
    }

    max_img_w = round(printable_width_cm - 0.3, 2)
    max_img_h = 19.5

    for idx_file, md_path in enumerate(md_files):
        if idx_file > 0:
            doc.add_page_break()
        raw_lines = md_path.read_text(encoding="utf-8", errors="ignore").splitlines()
        i = 0
        in_code = False
        code_buf: List[str] = []
        code_lang = ""

        while i < len(raw_lines):
            line = raw_lines[i]
            s = line.strip()

            # Code blocks
            if s.startswith("```"):
                if not in_code:
                    in_code = True
                    code_lang = s[3:].strip().lower()
                    code_buf = []
                else:
                    in_code = False
                    if code_lang == "mermaid":
                        p_warn = doc.add_paragraph()
                        p_warn.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        rw = p_warn.add_run("【提示：此处存在未预渲染的 Mermaid 代码块，请先运行 render_diagrams.py 转为高清 PNG 后引用】")
                        set_run_font(rw, style["font_cn"], style["font_en"], 9.5, bold=True, color_hex="B91C1C")
                        if not draft_mode:
                            stats["final_blockers"].append(f"{md_path.name}:L{i+1} 存在未渲染 Mermaid 块")
                    elif code_buf:
                        p_code = doc.add_paragraph()
                        p_code.paragraph_format.left_indent = Cm(0.5)
                        p_code.paragraph_format.space_before = Pt(3)
                        p_code.paragraph_format.space_after = Pt(4)
                        rc = p_code.add_run("\n".join(code_buf))
                        set_run_font(rc, style["font_cn"], "Courier New", 9.0, color_hex="222222")
                i += 1
                continue

            if in_code:
                code_buf.append(line)
                i += 1
                continue

            if not s or s == "---":
                i += 1
                continue

            # Strip top-of-chapter internal metadata blockquotes
            if i < 15 and META_QUOTE_RE.match(s):
                i += 1
                continue

            # Final mode blocker checks
            if not draft_mode:
                if PLACEHOLDER_RE.search(s):
                    stats["final_blockers"].append(f"{md_path.name}:L{i+1} 存在未清零占位符: {s[:60]}")
                if RISK_LEAK_RE.search(s):
                    stats["final_blockers"].append(f"{md_path.name}:L{i+1} 存在风控/分值泄露: {s[:60]}")

            # Heading (attach native Word bookmark for PAGEREF on matched H1/H2/H3 anchors)
            hm = HEADING_RE.match(s)
            if hm:
                lvl = len(hm.group(1))
                htxt = hm.group(2)
                bm = None
                if lvl in (1, 2, 3) and anchor_to_bookmark:
                    hclean = re.sub(r"\s+", "", re.sub(r"\*\*(.*?)\*\*", r"\1", htxt).replace("`", ""))
                    bm = anchor_to_bookmark.get(hclean)
                add_heading_styled(doc, lvl, htxt, style, bookmark=bm)
                i += 1
                continue

            # Standalone Table Caption right before a table
            tcm = TABLE_CAP_RE.match(s)
            if tcm:
                j = i + 1
                while j < len(raw_lines) and not raw_lines[j].strip():
                    j += 1
                if j < len(raw_lines) and raw_lines[j].strip().startswith("|"):
                    add_table_caption(doc, tcm.group(1), style)
                    stats["table_captions"] += 1
                    i += 1
                    continue

            # Image
            im = IMG_LINE_RE.match(s)
            if im:
                cap = im.group(1).strip()
                rel_img = im.group(2).strip()
                img_path = (md_path.parent / rel_img).resolve()
                if not img_path.is_file() and charts_dir:
                    alt = charts_dir / Path(rel_img).name
                    if alt.is_file():
                        img_path = alt
                if img_path.is_file():
                    p_img = doc.add_paragraph()
                    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_img.paragraph_format.first_line_indent = Cm(0)
                    # 图片段落强制显式单倍自适应行距，严防被固定行距裁切成细条
                    p_img.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
                    p_img.paragraph_format.keep_with_next = bool(cap)
                    p_img.paragraph_format.space_before = Pt(6)
                    p_img.paragraph_format.space_after = Pt(2)
                    pic_w_cm = max_img_w
                    try:
                        from PIL import Image
                        with Image.open(img_path) as im_obj:
                            iw, ih = im_obj.size
                        if iw > 0 and ih > 0:
                            scaled_h = max_img_w * (ih / iw)
                            if scaled_h > max_img_h:
                                pic_w_cm = max_img_h * (iw / ih)
                    except Exception:
                        pic_w_cm = max_img_w
                    p_img.add_run().add_picture(str(img_path), width=Cm(pic_w_cm))
                    stats["images_embedded"] += 1
                    if cap:
                        p_cap = doc.add_paragraph()
                        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p_cap.paragraph_format.first_line_indent = Cm(0)
                        p_cap.paragraph_format.space_before = Pt(2)
                        p_cap.paragraph_format.space_after = Pt(8)
                        rcap = p_cap.add_run(cap)
                        set_run_font(
                            rcap,
                            style["font_heading_cn"],
                            style["font_en"],
                            style.get("caption_size_pt", 10.5),
                            bold=True,
                            color_hex=body_col,
                        )
                else:
                    stats["images_missing"].append(f"{md_path.name}: {rel_img}")
                i += 1
                continue

            # Table
            if s.startswith("|"):
                rows, aligns, next_i = parse_md_table(raw_lines, i)
                add_styled_table(doc, rows, aligns, style, printable_width_cm, draft_mode=draft_mode)
                stats["tables"] += 1
                i = next_i
                continue

            # Standalone italic table footer / signature note (*签字栏：...*)
            sm = SIGN_NOTE_RE.match(s)
            if sm:
                ps = doc.add_paragraph()
                ps.alignment = WD_ALIGN_PARAGRAPH.LEFT
                ps.paragraph_format.first_line_indent = Cm(0)
                ps.paragraph_format.space_before = Pt(1)
                ps.paragraph_format.space_after = Pt(6)
                ps.paragraph_format.line_spacing = 1.2
                rs = ps.add_run(sm.group(1).replace("`", ""))
                set_run_font(rs, style["font_cn"], style["font_en"], 9.5, bold=False, color_hex="333333")
                rs.italic = True
                i += 1
                continue

            # Blockquote (non-meta)
            if s.startswith(">"):
                qtxt = s.lstrip(">").strip()
                if qtxt:
                    pq = doc.add_paragraph()
                    pq.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    pq.paragraph_format.left_indent = Cm(0.6)
                    pq.paragraph_format.space_before = Pt(3)
                    pq.paragraph_format.space_after = Pt(4)
                    pq.paragraph_format.widow_control = True
                    apply_body_line_spacing(pq.paragraph_format, style)
                    add_rich_runs(pq, qtxt, style, style["body_size_pt"] - 0.5, base_color="222222", draft_mode=draft_mode)
                i += 1
                continue

            # Bullet / ordered list
            bm = BULLET_RE.match(line)
            om = ORDERED_RE.match(line)
            if bm:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.widow_control = True
                indent_level = min(3, len(bm.group(1)) // 2)
                p.paragraph_format.left_indent = Cm(0.85 + indent_level * 0.5)
                p.paragraph_format.first_line_indent = Cm(-0.35)
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(3)
                apply_body_line_spacing(p.paragraph_format, style)
                rb = p.add_run("• ")
                set_run_font(rb, style["font_cn"], style["font_en"], style["body_size_pt"], bold=True, color_hex=style["primary_hex"])
                add_rich_runs(p, bm.group(2).strip(), style, style["body_size_pt"], base_color=body_col, draft_mode=draft_mode)
                i += 1
                continue
            if om:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.widow_control = True
                indent_level = min(3, len(om.group(1)) // 2)
                p.paragraph_format.left_indent = Cm(0.85 + indent_level * 0.5)
                p.paragraph_format.first_line_indent = Cm(-0.5)
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(3)
                apply_body_line_spacing(p.paragraph_format, style)
                ro = p.add_run(f"{om.group(2)}. ")
                set_run_font(ro, style["font_cn"], style["font_en"], style["body_size_pt"], bold=True, color_hex=style["primary_hex"])
                add_rich_runs(p, om.group(3).strip(), style, style["body_size_pt"], base_color=body_col, draft_mode=draft_mode)
                i += 1
                continue

            # Normal paragraph: 两端对齐 + 首行缩进 2 字符 + 固定行距 + 孤行控制
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.widow_control = True
            p.paragraph_format.first_line_indent = Cm(style.get("first_line_indent_cm", 0.85))
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            apply_body_line_spacing(p.paragraph_format, style)
            add_rich_runs(p, s, style, style["body_size_pt"], base_color=body_col, draft_mode=draft_mode)
            i += 1

    # Sanitize OOXML metadata (remove python-docx / tool fingerprints & 2013 template timestamp!)
    cp = doc.core_properties
    cp.author = "" if is_blind else bidder
    cp.last_modified_by = ""
    cp.comments = ""
    cp.subject = ""
    cp.title = proj_name if not is_blind else "技术响应文件"
    cp.category = ""
    now_utc = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None)
    cp.created = now_utc
    cp.modified = now_utc

    if mode == "final" and stats["final_blockers"]:
        print("[BLOCKED] --mode final 检测到阻断项，已中止输出：", file=sys.stderr)
        for b in stats["final_blockers"][:20]:
            print("  -", b, file=sys.stderr)
        return stats

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    return stats


def main() -> int:
    parser = argparse.ArgumentParser(description="政企出版级纯 OOXML 标书精排 Word (.docx) 构建器")
    parser.add_argument("--input-dir", required=True, help="标书 Markdown 章节目录或单个 .md 文件")
    parser.add_argument("--ssot-config", required=True, help="项目级 project_ssot.json 路径")
    parser.add_argument("--charts-dir", default="", help="可选：高清 PNG 图表目录")
    parser.add_argument("--out-docx", required=True, help="输出 .docx 路径")
    parser.add_argument("--mode", choices=["draft", "final"], default="draft", help="draft=草稿高亮占位符 / final=终稿硬门禁")
    parser.add_argument("--style", default="", help="版式配置名（gov-blue / blind-bid，默认读取 ssot-config）")
    parser.add_argument("--two-pass", action="store_true", help="启用 LibreOffice+pypdf 两遍构建，自动回填卷首评标索引与原生 TOC 目录页码")
    parser.add_argument("--duplex-mirror", action="store_true", help="显式启用双面装订书籍奇偶页镜像页边距（默认关闭以防屏幕滚屏错位和单面装反）")
    parser.add_argument(
        "--cover-mode",
        choices=["auto", "merged", "chapter", "none"],
        default="auto",
        help="封面模式：auto=多章合订用总封面/单章用无签字栏分册封面；merged=总封面；chapter=无签字栏分册封面；none=无封面",
    )
    args = parser.parse_args()

    skill_root = Path(__file__).resolve().parent.parent
    styles_all = json.loads((skill_root / "templates" / "reference-styles-spec.json").read_text(encoding="utf-8"))
    ssot_cfg = json.loads(Path(args.ssot_config).expanduser().resolve().read_text(encoding="utf-8"))

    style_key = args.style or ssot_cfg.get("project", {}).get("style_profile", "gov-blue")
    if ssot_cfg.get("project", {}).get("is_blind_bid"):
        style_key = "blind-bid"
    if style_key not in styles_all:
        print(f"[ERROR] Unknown style profile: {style_key}", file=sys.stderr)
        return 1
    style = dict(styles_all[style_key])
    if args.duplex_mirror:
        style["mirror_margins"] = True
        style["gutter_cm"] = 0.6
        style["margin_cm"] = {"top": 2.5, "bottom": 2.2, "left": 2.3, "right": 2.3}

    in_path = Path(args.input_dir).expanduser().resolve()
    md_files = [in_path] if in_path.is_file() else sorted(
        p for p in in_path.glob("*.md") if p.is_file() and not p.name.startswith(".")
    )
    if not md_files:
        print(f"[ERROR] No markdown files in {in_path}", file=sys.stderr)
        return 1

    charts_dir = Path(args.charts_dir).expanduser().resolve() if args.charts_dir else None
    out_docx = Path(args.out_docx).expanduser().resolve()

    toc_headings = collect_toc_headings(md_files)
    # Pass 1 预填占位页码保证目录所占物理页数与终版一致
    init_toc_pages = [1] * len(toc_headings) if args.two_pass else None
    stats = build_document(
        md_files, ssot_cfg, style, charts_dir, out_docx, args.mode, page_map=None, toc_pages=init_toc_pages, cover_mode=args.cover_mode
    )
    if args.mode == "final" and stats["final_blockers"]:
        return 2

    if args.two_pass:
        with tempfile.TemporaryDirectory(prefix="bid_twopass_") as td:
            pdf_file = Path(td) / f"{out_docx.stem}.pdf"
            ok_pdf, engine_name = export_pdf_for_calibration(out_docx, pdf_file)
            if not ok_pdf:
                print(
                    f"[WARN] Two-pass calibration skipped (no Microsoft Word / LibreOffice available, engine={engine_name}).",
                    file=sys.stderr,
                )
            else:
                anchors = [it.get("anchor_heading", it.get("title", "")) for it in ssot_cfg.get("scoring_index", [])] if len(md_files) > 1 else []
                pmap, tpages = extract_physical_pages(pdf_file, anchors, toc_headings=toc_headings)
                if pmap or any(p > 0 for p in tpages):
                    stats = build_document(
                        md_files,
                        ssot_cfg,
                        style,
                        charts_dir,
                        out_docx,
                        args.mode,
                        page_map=pmap or None,
                        toc_pages=tpages or None,
                        cover_mode=args.cover_mode,
                    )
                    max_pg = max([p for p in tpages if p > 0], default=0)
                    print(
                        f"[OK] Two-pass calibration applied via {engine_name} | max_body_page={max_pg} | "
                        f"scoring_pages={pmap} | toc_entries={sum(1 for p in tpages if p > 0)}/{len(toc_headings)}"
                    )
                    if "LibreOffice" in engine_name:
                        print(
                            "[WARN] Calibrated via LibreOffice fallback (fonts/layout may differ from Microsoft Word); "
                            "run on a PC with Microsoft Word or press Ctrl+A -> F9 before final print.",
                            file=sys.stderr,
                        )
                else:
                    print(f"[WARN] Two-pass PDF generated via {engine_name}, but no headings matched.", file=sys.stderr)

    print(
        f"[OK] Built {out_docx} | style={style_key} mode={args.mode} "
        f"chapters={stats['chapters']} tables={stats['tables']} captions={stats['table_captions']} "
        f"images={stats['images_embedded']} missing_images={len(stats['images_missing'])}"
    )
    if stats["images_missing"]:
        for mi in stats["images_missing"]:
            print("  [WARN] Missing image:", mi)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
