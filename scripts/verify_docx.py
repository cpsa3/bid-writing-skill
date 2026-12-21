#!/usr/bin/env python3
"""
bid-writing-skill: 政企出版级 Word (.docx) 终验门禁脚本

对任意标书 .docx 文件执行确定性终验检查：
1. OOXML 结构完整性、图片嵌入数量、表格数量
2. 表格跨页表头重复 (<w:tblHeader/>)、防断行 (<w:cantSplit/>) 与非机械等宽智能列宽校验
3. 正文两端对齐 (<w:jc w:val="both"/>)、装订线 (gutter) 与对称页边距 (mirrorMargins) 校验
4. 页脚页码域 (PAGE) 与页眉分隔横线检查
5. Word 底层元数据净化检查（拦截 python-docx 默认痕迹、2013-12-23 默认出厂日期；暗标模式拦截作者名）
6. 卷首非正文章节标题防误用 Heading 大纲样式检查（防止 Word 按 F9 更新目录时把“评标索引对照表 / 目录”误收进目录）
7. 可选目录页码独立复核（`--check-toc --input-dir <正文目录或单个.md>`，支持 `--require-word`）：将成品重导出 PDF 并与缓存页码逐条比对
8. 全文（正文段落 + 表格单元格）扫描：
   - 风控/分值提示泄露
   - 未清零占位符（【待补充】/TODO/XX公司）
   - 残留未解析 Markdown 符号（反引号或 **）
   - 历史参考脏词与内部敏感词
   - 残留未渲染 Mermaid 代码围栏
   - 暗标模式下投标人名称泄露
"""

import argparse
import importlib.util
import json
import re
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Tuple
import xml.etree.ElementTree as ET


NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
SCRIPT_DIR = Path(__file__).resolve().parent
FRONT_MATTER_TITLES = {"评标索引对照表", "本章评标响应对照索引表", "目录"}


def load_json(path: Path) -> Dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def verify_docx(
    docx_path: Path,
    base_rules: Dict[str, Any],
    ssot_cfg: Dict[str, Any] = None,
    allow_mirror_margins: bool = False,
) -> Dict[str, Any]:
    p0: List[str] = []
    p1: List[str] = []
    p2: List[str] = []

    if not docx_path.is_file():
        return {"p0": [f"文件不存在: {docx_path}"], "p1": [], "p2": [], "metrics": {}}

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        if "word/document.xml" not in names:
            return {"p0": ["非法 DOCX：缺少 word/document.xml"], "p1": [], "p2": [], "metrics": {}}

        media_files = [n for n in names if n.startswith("word/media/")]

        # Metadata hygiene (docProps/core.xml)
        core_author = ""
        if "docProps/core.xml" in names:
            core_xml = zf.read("docProps/core.xml").decode("utf-8", errors="ignore")
            if "python-docx" in core_xml.lower():
                p1.append("Word 底层元数据 docProps/core.xml 残留 `python-docx` 工具痕迹，建议净化")
            if "2013-12-23" in core_xml:
                p1.append("Word 底层元数据 docProps/core.xml 残留 python-docx 默认出厂日期（2013-12-23），请刷新时间戳")
            m_auth = re.search(r"<dc:creator[^>]*>(.*?)</dc:creator>", core_xml)
            if m_auth:
                core_author = m_auth.group(1).strip()

        # Settings: mirrorMargins guard & zero-popup updateFields guard
        has_mirror_margins = False
        has_update_fields = False
        if "word/settings.xml" in names:
            stxt = zf.read("word/settings.xml").decode("utf-8", errors="ignore")
            has_mirror_margins = "mirrorMargins" in stxt
            has_update_fields = 'updateFields' in stxt and 'val="true"' in stxt
        if has_mirror_margins and not allow_mirror_margins:
            p1.append("检测到开启了对称页边距 (mirrorMargins)，会导致滚屏/电子标奇偶页左右错位及单面打印装反；请使用等宽双安全边距（如左右 2.6cm）或在双面书籍模式下显式放行")
        if has_update_fields:
            p1.append("检测到 word/settings.xml 开启了 updateFields=true，Word 打开时会弹出“可能引用了其他文件”安全警示框；建议移除并用 --two-pass 预填充原生 TOC 缓存")

        # Header bottom border & Footer PAGE field checks
        footer_files = [n for n in names if re.match(r"word/footer\d+\.xml$", n)]
        has_page_field = False
        for ff in footer_files:
            if "PAGE" in zf.read(ff).decode("utf-8", errors="ignore"):
                has_page_field = True
                break
        if not has_page_field:
            p0.append("未在页脚检测到 PAGE 页码域！许多招标文件规定“每页须有页码”，缺页码存在废标风险")

        header_files = [n for n in names if re.match(r"word/header\d+\.xml$", n)]
        has_header_border = any("pBdr" in zf.read(hf).decode("utf-8", errors="ignore") for hf in header_files)

        # Document XML structure
        doc_xml_raw = zf.read("word/document.xml").decode("utf-8", errors="ignore")
        root = ET.fromstring(doc_xml_raw)

        # P0 Guard: Check Normal style & all embedded image paragraphs for exact line spacing clipping bug!
        normal_has_exact = False
        if "word/styles.xml" in names:
            sroot = ET.fromstring(zf.read("word/styles.xml"))
            for st in sroot.findall("./w:style", NS):
                if st.get(f"{{{NS['w']}}}styleId") == "Normal":
                    sp = st.find("./w:pPr/w:spacing", NS)
                    if sp is not None and sp.get(f"{{{NS['w']}}}lineRule") == "exact":
                        normal_has_exact = True
                        p0.append("word/styles.xml 中 Normal 基础样式误设了固定行距 (lineRule=exact)，会导致内嵌图片与大标题被 Word 拦腰裁切！")

        clipped_imgs = 0
        for p_el in root.findall(".//w:p", NS):
            if p_el.find(".//w:drawing", NS) is not None:
                sp = p_el.find("./w:pPr/w:spacing", NS)
                lr = sp.get(f"{{{NS['w']}}}lineRule") if sp is not None else None
                if lr == "exact" or (lr is None and normal_has_exact):
                    clipped_imgs += 1
        if clipped_imgs > 0:
            p0.append(f"检测到 {clipped_imgs} 张内嵌图片所在段落存在固定行距 (exact) 裁切风险，图片在 Word 中将只显示底部细条！")

        # Margin & safe binding width check (left >= 2.5cm or gutter > 0)
        safe_binding_margin = True
        for pgMar in root.findall(".//w:pgMar", NS):
            lv = int(pgMar.get(f"{{{NS['w']}}}left", "0") or "0")
            rv = int(pgMar.get(f"{{{NS['w']}}}right", "0") or "0")
            gv = int(pgMar.get(f"{{{NS['w']}}}gutter", "0") or "0")
            if (lv + gv) < 1360 or rv < 1130:  # left+gutter >= 2.4cm, right >= 2.0cm
                safe_binding_margin = False
            if not has_mirror_margins and abs((lv + gv) - rv) > 60 and gv == 0:
                pass
        if not safe_binding_margin:
            p2.append("页边距不足 2.4cm，胶装存在吃字风险")

        # EastAsia language check (prevent bogus red spellcheck squiggles on Chinese text)
        has_zh_lang = 'eastAsia="zh-CN"' in doc_xml_raw
        if not has_zh_lang:
            p2.append("未声明 w:eastAsia=\"zh-CN\"，Word 打开时可能对中文表头误标英文拼写红线")

        # Front-matter titles must NOT use Heading* outline styles (otherwise Word F9 pulls them into TOC)
        bad_front_headings: List[str] = []
        for p_el in root.findall("./w:body/w:p", NS):
            pStyle = p_el.find("./w:pPr/w:pStyle", NS)
            sval = pStyle.get(f"{{{NS['w']}}}val", "") if pStyle is not None else ""
            if sval.startswith("Heading"):
                txt_norm = re.sub(r"\s+", "", "".join(t.text or "" for t in p_el.findall(".//w:t", NS)))
                if len(txt_norm) <= 28 and any(txt_norm == ft or txt_norm.startswith(ft) for ft in FRONT_MATTER_TITLES):
                    bad_front_headings.append(f"{txt_norm}({sval})")
        if bad_front_headings:
            p1.append(
                f"卷首非正文章节标题误用大纲样式 {bad_front_headings}，Word 按 F9 更新目录时会将其误收进目录"
            )

        # Native PAGEREF check when Scoring Index exists
        has_scoring_index = "评标索引对照表" in doc_xml_raw
        has_pageref = "PAGEREF _BID_SEC_" in doc_xml_raw
        if has_scoring_index and not has_pageref:
            p1.append("合订本含《评标索引对照表》但未使用 Word 原生 PAGEREF 交叉引用域，存在跨平台字体分页漂移风险")

        # Tables (exclude borderless cover layout tables from content table count)
        tables = root.findall(".//w:tbl", NS)
        content_tables = []
        for tbl in tables:
            bdr_top = tbl.find("./w:tblPr/w:tblBorders/w:top", NS)
            if bdr_top is not None and bdr_top.get(f"{{{NS['w']}}}val") == "none":
                continue
            content_tables.append(tbl)

        tbl_with_header = 0
        tbl_with_cantsplit = 0
        tbl_smart_width = 0
        tbl_ecma_ok = 0
        tbl_anti_widow = 0
        for tbl in content_tables:
            rows = tbl.findall("./w:tr", NS)
            if rows and rows[0].find("./w:trPr/w:tblHeader", NS) is not None:
                tbl_with_header += 1
            if any(r.find("./w:trPr/w:cantSplit", NS) is not None for r in rows):
                tbl_with_cantsplit += 1
            gcols = [int(c.get(f"{{{NS['w']}}}w", "0") or "0") for c in tbl.findall("./w:tblGrid/w:gridCol", NS)]
            if len(gcols) >= 2 and len(set(gcols)) > 1:
                tbl_smart_width += 1
            elif len(gcols) <= 1:
                tbl_smart_width += 1
            # Verify ECMA-376 tblPr child ordering: tblW must precede tblBorders & tblInd present
            tpr = tbl.find("./w:tblPr", NS)
            if tpr is not None:
                tags = [ch.tag.split("}")[-1] for ch in list(tpr)]
                if "tblW" in tags and "tblBorders" in tags and "tblInd" in tags and tags.index("tblW") < tags.index("tblBorders"):
                    tbl_ecma_ok += 1
            # Verify anti-widow keepNext on header row
            if rows and rows[0].find(".//w:pPr/w:keepNext", NS) is not None:
                tbl_anti_widow += 1

        if content_tables and tbl_with_header < len(content_tables):
            p2.append(f"表格跨页表头重复 (<w:tblHeader/>) 覆盖 {tbl_with_header}/{len(content_tables)}")
        if content_tables and tbl_with_cantsplit < len(content_tables):
            p2.append(f"表格防跨页断行 (<w:cantSplit/>) 覆盖 {tbl_with_cantsplit}/{len(content_tables)}")
        if content_tables and tbl_smart_width < len(content_tables):
            p2.append(f"表格智能非等宽列覆盖 {tbl_smart_width}/{len(content_tables)}，部分表格仍为机械等宽")
        if content_tables and tbl_ecma_ok < len(content_tables):
            p1.append(f"表格 OOXML 属性顺序 (ECMA-376) 合规仅 {tbl_ecma_ok}/{len(content_tables)}，Word 渲染可能出现宽/缩进偏差")
        if content_tables and tbl_anti_widow < len(content_tables):
            p2.append(f"表格防页底孤行 (Row0 keepNext) 覆盖 {tbl_anti_widow}/{len(content_tables)}")

        # Body paragraph justification ratio
        body_paras = 0
        justified_paras = 0
        for p_el in root.findall("./w:body/w:p", NS):
            pStyle = p_el.find("./w:pPr/w:pStyle", NS)
            if pStyle is not None and (pStyle.get(f"{{{NS['w']}}}val") or "").startswith("Heading"):
                continue
            txt = "".join(t.text or "" for t in p_el.findall(".//w:t", NS)).strip()
            if len(re.findall(r"[\u4e00-\u9fff]", txt)) < 25:
                continue
            jc = p_el.find("./w:pPr/w:jc", NS)
            jc_val = jc.get(f"{{{NS['w']}}}val") if jc is not None else ""
            if jc_val == "center":
                continue
            body_paras += 1
            if jc_val == "both":
                justified_paras += 1
        if body_paras > 0 and justified_paras < body_paras * 0.9:
            p2.append(f"中文长正文两端对齐覆盖率偏低（{justified_paras}/{body_paras}）")

        # Extract all text paragraphs
        all_paras: List[str] = []
        for p_el in root.findall(".//w:p", NS):
            txt = "".join(t.text or "" for t in p_el.findall(".//w:t", NS)).strip()
            if txt:
                all_paras.append(txt)

    full_text = "\n".join(all_paras)
    cjk_count = len(re.findall(r"[\u4e00-\u9fff]", full_text))

    # Content checks
    if "```mermaid" in full_text.lower() or "flowchart " in full_text:
        p0.append("Word 正文中检出未渲染的 Mermaid 源码文本！")

    stray_md = [p for p in all_paras if "`" in p or "**" in p]
    if stray_md:
        p1.append(f"Word 正文残留未解析的 Markdown 符号（反引号或 **）共 {len(stray_md)} 处，示例: {stray_md[0][:40]}")

    for pat in base_rules.get("risk_ledger_leak_patterns", []):
        hits = re.findall(pat, full_text)
        if hits:
            p0.append(f"Word 正文疑似泄露风控/分值词 {hits[:3]}（共 {len(hits)} 处）")

    for pat in base_rules.get("draft_placeholder_patterns", []):
        hits = re.findall(pat, full_text)
        if hits:
            p1.append(f"Word 正文存在待补充/草稿占位符 {hits[:3]}（共 {len(hits)} 处，终稿交付前须清零）")

    for pat in base_rules.get("internal_data_leak_patterns", []):
        hits = re.findall(pat, full_text)
        if hits:
            p0.append(f"Word 正文命中内部敏感词 {hits[:3]}（共 {len(hits)} 处）")

    for pat in base_rules.get("star_clause_conditional_patterns", []):
        hits = re.findall(pat, full_text)
        if hits:
            p0.append(f"Word 正文命中疑似 ★ 条款附加先决条件/保留措辞 {hits[:3]}（共 {len(hits)} 处，存在符合性审查废标风险）")

    if ssot_cfg:
        inv = ssot_cfg.get("ssot_invariants", {})
        for dw in inv.get("forbidden_dirty_words", []):
            if dw and dw in full_text:
                p0.append(f"Word 正文残留历史脏词「{dw}」（出现 {full_text.count(dw)} 次）")
        for dt in inv.get("domain_forbidden_terms", []):
            if dt and dt in full_text:
                p0.append(f"Word 正文命中行业术语禁词「{dt}」（出现 {full_text.count(dt)} 次）")
        for tok in inv.get("required_exact_tokens", []):
            if tok and tok not in full_text:
                p0.append(f"Word 正文缺失必需项目硬口径「{tok}」")
        proj = ssot_cfg.get("project", {})
        if proj.get("is_blind_bid"):
            bidder = str(proj.get("bidder", "")).strip()
            if bidder and bidder in full_text:
                p0.append(f"暗标模式 Word 正文泄露投标人名称「{bidder}」")
            if core_author:
                p0.append(f"暗标模式 docProps/core.xml 残留作者信息「{core_author}」")

    return {
        "p0": p0,
        "p1": p1,
        "p2": p2,
        "metrics": {
            "cjk_chars": cjk_count,
            "paragraphs": len(all_paras),
            "tables": len(content_tables),
            "tables_with_repeat_header": tbl_with_header,
            "tables_with_cant_split": tbl_with_cantsplit,
            "tables_with_smart_width": tbl_smart_width,
            "tables_ecma376_ok": tbl_ecma_ok,
            "tables_anti_widow": tbl_anti_widow,
            "body_justified": f"{justified_paras}/{body_paras}",
            "embedded_images": len(media_files),
            "has_footer_page_field": has_page_field,
            "has_header_border": has_header_border,
            "safe_binding_margin": safe_binding_margin,
            "no_mirror_drift": not has_mirror_margins,
            "has_zh_lang": has_zh_lang,
            "has_pageref": has_pageref if has_scoring_index else True,
            "core_author": core_author,
        },
    }


def _load_build_module():
    spec = importlib.util.spec_from_file_location("bid_build_docx", SCRIPT_DIR / "build_docx.py")
    mod = importlib.util.module_from_spec(spec)
    sys.modules["bid_build_docx"] = mod
    spec.loader.exec_module(mod)
    return mod


def extract_cached_toc_pages(docx_path: Path) -> List[int]:
    """读取 .docx 目录里缓存的页码：带点线引导制表位的段落，取行尾数字；没有页码的条目记 0。"""
    with zipfile.ZipFile(docx_path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    cached: List[int] = []
    for p in re.findall(r"<w:p[ >].*?</w:p>", xml, re.S):
        if 'w:leader="dot"' not in p:
            continue
        txt = re.sub(r"<[^>]+>", "", p.replace("<w:tab/>", "\t"))
        m = re.search(r"(\d+)\s*$", txt)
        cached.append(int(m.group(1)) if m else 0)
    return cached


def compare_pages(cached: List[int], real: List[int]) -> List[Tuple[int, int, int]]:
    """返回 (条目序号, 缓存页码, 真实页码) 不一致的清单；按较短的一边比对，长度差另行报告。"""
    n = min(len(cached), len(real))
    return [(i + 1, cached[i], real[i]) for i in range(n) if cached[i] != real[i]]


def _collect_md_files(in_path: Path) -> List[Path]:
    if in_path.is_file():
        return [in_path]
    return sorted(p for p in in_path.glob("*.md") if p.is_file() and not p.name.startswith("."))


def verify_toc_pages(docx_path: Path, input_dir: Path, require_word: bool = False) -> Tuple[int, List[str]]:
    """
    目录页码独立复核：重新导出成品 PDF 并与缓存目录页码逐条比对。
    返回 (rc, logs): 0 全部一致 / 1 存在页码偏差 / 2 无法复核。
    """
    logs: List[str] = []
    md_files = _collect_md_files(input_dir)
    if not md_files:
        return 2, [f"[FAIL] 未在 {input_dir} 找到 Markdown 源文件，无法复核目录页码。"]

    bd = _load_build_module()
    headings = bd.collect_toc_headings(md_files)
    cached = extract_cached_toc_pages(docx_path)
    if not cached or not any(p > 0 for p in cached):
        return 2, ["[FAIL] 目录里没有缓存页码（未用 --two-pass 构建？）。请先运行 build_docx.py --two-pass。"]
    if len(cached) != len(headings):
        logs.append(f"[WARN] 目录条目数 {len(cached)} 与正文标题数 {len(headings)} 不一致，请确认 --input-dir 与构建时相同。")

    with tempfile.TemporaryDirectory(prefix="bid_toc_verify_") as td:
        pdf = Path(td) / "verify.pdf"
        ok, engine = bd.export_pdf_for_calibration(docx_path, pdf)
        if not ok:
            return 2, logs + ["[FAIL] 无法导出 PDF（本机既没有 Microsoft Word，也没有 LibreOffice）。"]
        if require_word and "Microsoft Word" not in engine:
            return 2, logs + [f"[FAIL] 本次排版引擎是 {engine}，不是真实 Microsoft Word，按 --require-word 视为无法复核。"]
        _, real = bd.extract_physical_pages(pdf, [], toc_headings=headings)

    if not real:
        return 2, logs + [f"[FAIL] 已用 {engine} 导出 PDF，但没有匹配到任何正文标题，无法比对。"]

    diffs = compare_pages(cached, real)
    unmatched = [i + 1 for i, p in enumerate(real) if p == 0]
    logs.append(f"[INFO] 排版引擎：{engine} | 目录缓存 {len(cached)} 条 | 真实匹配 {len(real)} 条 | 未匹配 {len(unmatched)} 条")
    if "Microsoft Word" not in engine:
        logs.append("[WARN] 本次用 LibreOffice 兜底排版，结论只代表和 LibreOffice 一致，不代表 Word 里一致。")
    if diffs:
        logs.append(f"[FAIL] 有 {len(diffs)} 条目录页码和真实排版不一致（条目序号 / 缓存页码 / 真实页码）：")
        for idx, c, r in diffs[:20]:
            title = headings[idx - 1][1] if idx - 1 < len(headings) else ""
            logs.append(f"  - #{idx} {title[:30]}：缓存 {c} ≠ 真实 {r}")
        return 1, logs
    if unmatched:
        logs.append(f"[WARN] 另有 {len(unmatched)} 条标题没在 PDF 里匹配到，未参与比对：{unmatched[:10]}")
    logs.append(f"[PASS] 目录页码与真实排版逐条一致（{len(cached)} 条，0 处偏差）。")
    return 0, logs


def main() -> int:
    parser = argparse.ArgumentParser(description="政企出版级标书 Word (.docx) 终验门禁脚本（含可选目录页码独立复核）")
    parser.add_argument("--docx", required=True, help="待检查的 .docx 文件路径")
    parser.add_argument("--ssot-config", default="", help="可选：项目级 project_ssot.json 路径")
    parser.add_argument("--allow-mirror-margins", action="store_true", help="显式允许双面书籍镜像页边距")
    parser.add_argument("--check-toc", action="store_true", help="启用目录页码独立复核（需同时传 --input-dir）")
    parser.add_argument("--input-dir", default="", help="配合 --check-toc 使用：构建该 .docx 所用的正文目录或单个 .md")
    parser.add_argument(
        "--require-word",
        action="store_true",
        help="配合 --check-toc 使用：要求必须由真实 Microsoft Word 排版取页，否则按无法复核返回退出码 2",
    )
    args = parser.parse_args()

    skill_root = Path(__file__).resolve().parent.parent
    base_rules = load_json(skill_root / "configs" / "base_forbidden_rules.json")
    ssot_cfg = load_json(Path(args.ssot_config).expanduser().resolve()) if args.ssot_config else None
    docx_path = Path(args.docx).expanduser().resolve()

    res = verify_docx(
        docx_path,
        base_rules,
        ssot_cfg,
        allow_mirror_margins=args.allow_mirror_margins,
    )
    m = res["metrics"]
    print("=== Word (.docx) 终验门禁报告 ===")
    print(
        f"文件: {docx_path.name}\n"
        f"指标: 汉字={m.get('cjk_chars', 0):,} | 段落={m.get('paragraphs', 0)} (两端对齐:{m.get('body_justified')}) | "
        f"表格={m.get('tables', 0)} (重复表头:{m.get('tables_with_repeat_header', 0)}, 防断行:{m.get('tables_with_cant_split', 0)}, 智能列宽:{m.get('tables_with_smart_width', 0)}, ECMA合规:{m.get('tables_ecma376_ok', 0)}, 防孤行:{m.get('tables_anti_widow', 0)}) | "
        f"图片={m.get('embedded_images', 0)} | 页码={'✅' if m.get('has_footer_page_field') else '❌'} | "
        f"零奇偶错位/安全边距={'✅' if (m.get('safe_binding_margin') and m.get('no_mirror_drift')) else '❌'} | "
        f"动态索引域={'✅' if m.get('has_pageref') else '❌'} | 中文语种={'✅' if m.get('has_zh_lang') else '❌'}"
    )
    for sev, key in [("P0 阻断", "p0"), ("P1 重要", "p1"), ("P2 优化", "p2")]:
        items = res[key]
        if items:
            print(f"\n[{sev}] ({len(items)} 项):")
            for it in items:
                print(f"  - {it}")

    toc_rc = 0
    if args.check_toc:
        print("\n=== 目录页码独立复核 (--check-toc) ===")
        if not args.input_dir:
            print("[FAIL] 启用 --check-toc 时必须同时传入 --input-dir <正文目录或单个.md>。")
            toc_rc = 2
        else:
            toc_rc, toc_logs = verify_toc_pages(
                docx_path,
                Path(args.input_dir).expanduser().resolve(),
                require_word=args.require_word,
            )
            for line in toc_logs:
                print(line)

    if res["p0"]:
        print(f"\n❌ VERIFY FAILED: {len(res['p0'])} P0 blocker(s).")
        return 2
    if toc_rc != 0:
        print(f"\n❌ TOC VERIFY FAILED (exit={toc_rc}).")
        return toc_rc
    if not res["p1"] and not res["p2"]:
        print("\n✅ ALL PUBLICATION-GRADE VERIFY CHECKS PASSED!")
        return 0
    if res["p1"]:
        print(f"\n⚠️ VERIFY PASSED WITH WARNINGS: {len(res['p1'])} P1 item(s).")
        return 0
    print(f"\n✅ CORE CHECKS PASSED ({len(res['p2'])} minor P2 note(s)).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
