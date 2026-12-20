#!/usr/bin/env python3
"""
bid-writing-skill: Stage 0 招标文件确定性结构提取与模块精确计数脚本

零强第三方依赖（.docx / .txt / .md 纯 Python 标准库即可运行；.pdf 优先使用 pypdf）：
1. 提取所有 ★ / ▲ / 实质性 / 无效标 / 废标 / 符合性审查 条款原文；
2. 提取所有时间/工期/质保/SLA/金额/违约金硬数字约束；
3. 提取评分表关键行与分值线索；
4. 统计正文与表格中的功能菜单/模块条目精确数量（杜绝人工目测把 67 项估成“80 余项”）；
5. 输出《招标原文核对骨架》（可直接作为 Stage 5 红队逐条对账表底稿）与 project_ssot.draft.json。
"""

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Tuple
import xml.etree.ElementTree as ET


NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

STAR_RE = re.compile(r"(★|▲|实质性|无效标|废标|符合性审查|附加条件|严禁转包|严禁分包|不得转包|联合体)")
METRIC_RE = re.compile(
    r"(\d+(?:\.\d+)?\s*(?:万元|元|个月|年|工作日|自然日|日内|天内|小时|分钟|%)|7\s*[×xX*]\s*24|202\d\s*年\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*日)?)"
)
SCORE_RE = re.compile(r"(评分|分值|满分|得\s*\d+\s*分|技术部分|商务部分|价格部分)")
CONTRACT_RE = re.compile(
    r"(质保期|免费运行维护|初步验收|竣工验收|重大故障|重新计算|不允许更换|不得更换|不得擅自更换|违约金|"
    r"合同(?:签订|生效)(?:之后|后)?\s*\d+\s*(?:个工作日|自然日|日|天)|功能优化|安全加固|验收合格之日起)"
)
CODE_RE = re.compile(r"(?:项目编号|招标编号|采购编号)[：:\s]*([A-Za-z0-9_-]{5,32})")


def read_docx(path: Path) -> Tuple[List[str], List[List[List[str]]]]:
    paras: List[str] = []
    tables: List[List[List[str]]] = []
    with zipfile.ZipFile(path, "r") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    body = root.find("w:body", NS)
    if body is None:
        return paras, tables
    for child in body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            txt = "".join(t.text or "" for t in child.findall(".//w:t", NS)).strip()
            if txt:
                paras.append(txt)
        elif tag == "tbl":
            tbl_rows: List[List[str]] = []
            for tr in child.findall("w:tr", NS):
                cells = [
                    re.sub(r"\s+", " ", "".join(t.text or "" for t in tc.findall(".//w:t", NS))).strip()
                    for tc in tr.findall("w:tc", NS)
                ]
                if any(cells):
                    tbl_rows.append(cells)
            if tbl_rows:
                tables.append(tbl_rows)
    return paras, tables


def read_pdf(path: Path) -> Tuple[List[str], List[List[List[str]]]]:
    try:
        from pypdf import PdfReader
    except ImportError:
        print("[ERROR] Reading .pdf requires pypdf (pip install pypdf), or convert to .docx/.txt first.", file=sys.stderr)
        sys.exit(1)
    reader = PdfReader(str(path))
    paras: List[str] = []
    for p in reader.pages:
        txt = p.extract_text() or ""
        for ln in txt.splitlines():
            s = ln.strip()
            if s:
                paras.append(s)
    return paras, []


def read_plain(path: Path) -> Tuple[List[str], List[List[List[str]]]]:
    paras = [ln.strip() for ln in path.read_text(encoding="utf-8", errors="ignore").splitlines() if ln.strip()]
    return paras, []


def load_source(path: Path) -> Tuple[List[str], List[List[List[str]]]]:
    ext = path.suffix.lower()
    if ext == ".docx":
        return read_docx(path)
    if ext == ".pdf":
        return read_pdf(path)
    if ext in {".txt", ".md"}:
        return read_plain(path)
    print(f"[ERROR] Unsupported file format: {ext} (supported: .docx, .pdf, .txt, .md; convert .doc to .docx first)", file=sys.stderr)
    sys.exit(1)


def extract_rfp(path: Path) -> Dict[str, Any]:
    paras, tables = load_source(path)
    all_lines = list(paras)
    for ti, tbl in enumerate(tables, 1):
        for ri, row in enumerate(tbl):
            all_lines.append(f"[表{ti}-行{ri+1}] " + " | ".join(row))

    star_clauses: List[str] = []
    seen_star = set()
    for ln in all_lines:
        if STAR_RE.search(ln) and ln not in seen_star:
            seen_star.add(ln)
            star_clauses.append(ln)

    metric_lines: List[str] = []
    seen_m = set()
    for ln in all_lines:
        if METRIC_RE.search(ln) and ln not in seen_m:
            seen_m.add(ln)
            metric_lines.append(ln)

    contract_clauses: List[str] = []
    seen_c = set()
    for ln in all_lines:
        if CONTRACT_RE.search(ln) and ln not in seen_c:
            seen_c.add(ln)
            contract_clauses.append(ln)

    score_tables: List[Dict[str, Any]] = []
    feature_tables: List[Dict[str, Any]] = []
    for ti, tbl in enumerate(tables, 1):
        header_txt = " ".join(tbl[0]) if tbl else ""
        sample_txt = " ".join(" ".join(r) for r in tbl[:4])
        data_rows = max(0, len(tbl) - 1)
        if SCORE_RE.search(sample_txt):
            score_tables.append({"table_index": ti, "rows": len(tbl), "header": tbl[0], "preview": tbl[:12]})
        if any(k in header_txt for k in ("功能", "模块", "菜单", "子系统", "指标", "参数", "需求")):
            # Deterministic count of non-empty data rows & sub-items split by Chinese enumeration marks
            non_empty_rows = [r for r in tbl[1:] if any(c.strip() for c in r)]
            feature_tables.append(
                {
                    "table_index": ti,
                    "header": tbl[0],
                    "data_row_count": len(non_empty_rows),
                    "first_col_samples": [r[0][:40] for r in non_empty_rows[:15] if r],
                }
            )

    proj_code = ""
    for ln in all_lines[:200]:
        m = CODE_RE.search(ln)
        if m:
            proj_code = m.group(1).strip()
            break

    return {
        "source_file": path.name,
        "paragraph_count": len(paras),
        "table_count": len(tables),
        "detected_project_code": proj_code,
        "star_clauses": star_clauses[:120],
        "metric_lines": metric_lines[:150],
        "contract_clauses": contract_clauses[:80],
        "score_tables": score_tables,
        "feature_tables": feature_tables,
    }


def render_checklist_md(data: Dict[str, Any]) -> str:
    lines: List[str] = [
        f"# 招标文件确定性提取与逐项核对骨架（来源：`{data['source_file']}`）",
        "",
        f"> 提取统计：正文段落 `{data['paragraph_count']}` 条、表格 `{data['table_count']}` 张、识别项目编号 `{data['detected_project_code'] or '【待核实】'}`。",
        "",
        "## 一、`★` 实质性条款与废标红线原文清单（严禁附加先决条件或顺延保留！）",
        "",
        "| 序号 | 招标原文摘录 | 本标书对应章节/页码 | 红队逐条核对结论 |",
        "| :---: | :--- | :--- | :---: |",
    ]
    for i, s in enumerate(data["star_clauses"][:60], 1):
        esc = s.replace("|", "\\|")[:180]
        lines.append(f"| {i} | {esc} | 【待填写】 | 待核验 |")

    lines.extend(["", "## 二、功能清单 / 参数表精确行计数（禁止人工拍脑袋估算模块总数）", ""])
    if data["feature_tables"]:
        lines.append("| 表格序号 | 表头结构 | 精确数据行数 | 首列条目抽样 |")
        lines.append("| :---: | :--- | :---: | :--- |")
        for ft in data["feature_tables"]:
            hd = " / ".join(ft["header"])[:80].replace("|", "\\|")
            samp = "、".join(ft["first_col_samples"][:6]).replace("|", "\\|")
            lines.append(f"| 表 {ft['table_index']} | {hd} | **{ft['data_row_count']}** | {samp} |")
    else:
        lines.append("_未检出带标准表头的功能/参数清单表（若原文件为纯文本列表，请人工逐项编号求和确认）。_")

    lines.extend(["", "## 三、评分表线索摘录", ""])
    if data["score_tables"]:
        for st in data["score_tables"][:5]:
            lines.append(f"### 表 {st['table_index']}（共 {st['rows']} 行）")
            lines.append("")
            for r in st["preview"]:
                lines.append("- " + " | ".join(c[:60] for c in r))
            lines.append("")
    else:
        lines.append("_未检出独立评分表格，请结合文本段落提取评分细则。_")

    lines.extend(["", "## 四、关键数字/工期/SLA/金额硬约束摘录（前 60 条）", ""])
    for i, ml in enumerate(data["metric_lines"][:60], 1):
        lines.append(f"{i}. {ml[:200]}")

    lines.extend(["", "## 五、合同关键约束条款摘录（质保起算/重算/更换锁定/交付时限/违约金，封标前必逐字对照）", ""])
    if data.get("contract_clauses"):
        for i, cc in enumerate(data["contract_clauses"][:50], 1):
            lines.append(f"{i}. {cc[:360]}")
    else:
        lines.append("_未检出合同法务关键词，若招标文件含独立合同模板附件请另行人工通读核对。_")

    return "\n".join(lines) + "\n"


def main() -> int:
    parser = argparse.ArgumentParser(description="Stage 0 招标文件确定性结构提取与精确计数工具")
    parser.add_argument("--input", required=True, help="招标文件路径（.docx / .pdf / .txt / .md）")
    parser.add_argument("--out-md", required=True, help="输出招标原文核对骨架 Markdown 路径")
    parser.add_argument("--out-ssot-draft", default="", help="可选：输出初始化 project_ssot.draft.json 路径")
    args = parser.parse_args()

    in_path = Path(args.input).expanduser().resolve()
    if not in_path.is_file():
        print(f"[ERROR] File not found: {in_path}", file=sys.stderr)
        return 1

    data = extract_rfp(in_path)
    out_md = Path(args.out_md).expanduser().resolve()
    out_md.parent.mkdir(parents=True, exist_ok=True)
    out_md.write_text(render_checklist_md(data), encoding="utf-8")
    print(
        f"[OK] Extracted {in_path.name} -> {out_md} | "
        f"star_clauses={len(data['star_clauses'])} contract_clauses={len(data['contract_clauses'])} "
        f"feature_tables={len(data['feature_tables'])} score_tables={len(data['score_tables'])}"
    )

    if args.out_ssot_draft:
        draft = {
            "_comment": "由 extract_rfp.py 自动生成的 SSOT 初稿，请人工核对补全后再用于写作与质检。",
            "project": {
                "name": "【待补充：招标项目全称】",
                "code": data["detected_project_code"] or "【待补充：项目编号】",
                "bidder": "【待补充：投标人全称】",
                "buyer": "【待补充：采购人全称】",
                "bid_date": "【待补充：YYYY年MM月DD日】",
                "is_blind_bid": False,
                "is_classified": False,
                "classification_label": "",
                "style_profile": "gov-blue",
            },
            "ssot_invariants": {
                "required_exact_tokens": [data["detected_project_code"]] if data["detected_project_code"] else [],
                "forbidden_dirty_words": [],
                "domain_forbidden_terms": [],
                "duration_canonical": "【待核实】",
                "warranty_canonical": "【待核实】",
                "sla_keywords": [],
            },
            "business_anchors": {"min_hits_total": 10, "required_terms": []},
            "scoring_index": [],
        }
        out_json = Path(args.out_ssot_draft).expanduser().resolve()
        out_json.parent.mkdir(parents=True, exist_ok=True)
        out_json.write_text(json.dumps(draft, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[OK] Draft SSOT written -> {out_json}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
