#!/usr/bin/env python3
"""
bid-writing-skill: 全书硬事实与交叉引用横切指纹提取器（零第三方依赖）

第一性原理设计目标：
解决 5～15 万字长标书在“按章纵审”与“多轮局部打补丁”后产生的 4 类隐蔽盲区：
1. 跨章数字/时限/频次打架（如 ≤1s vs ≤1.5s、30 分钟 vs 1 小时、5 场 vs 6 场、15 分钟 vs 力争 15 分钟）
2. 技术栈/产品词/国标与套件写法跨章不一致（如某章写平替某组件、另一章仍在重度改造；短横线 vs 下划线套件）
3. 跨章交叉引用悬空（引用的 表 X-Y / 图 X-Y 不存在或编号顺延失配）
4. 配图文字数字滞后于正文 + 正文自定封面/排版规范与实际生成 Word (.docx) XML 言行不一

本脚本将整套标书（全部 .md + 全部配图 .html/.svg + 可选终版 .docx）压缩为 2～4 页
《全书硬事实指纹对账表》，直接喂给 Stage 5.5 零历史“全书横切总校官” Subagent 实现 100% 穷举扫雷。
"""

import argparse
import html
import json
import re
import sys
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
import xml.etree.ElementTree as ET


NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

STD_RE = re.compile(
    r"\b((?:GB/T|GB|GM/T|GM|YD/T|DA/T|BMB|SJ/T|JR/T|GA/T|DB\d+/T)\s*\d+(?:\.\d+)?)\s*[-—–]\s*(\d{4})\b"
)

# Bucket 1: Hard numeric & SLA metrics grouped by category
METRIC_BUCKETS: List[Tuple[str, re.Pattern]] = [
    ("性能与响应秒级指标 (ms/s/秒)", re.compile(r"(?:[≤≥<>]\s*)?\d+(?:\.\d+)?\s*(?:ms|s\b|秒)")),
    ("应急与通报时限 (分钟/小时)", re.compile(r"(?:力争\s*)?(?:[≤≥<>]\s*)?\d+(?:[～~-]\d+)?\s*(?:分钟|小时|h\b)")),
    ("排期周期与窗口 (周/工作日/天/月/年)", re.compile(r"(?:W\d+(?:[～~-]W?\d+)?|\d+(?:[～~-]\d+)?\s*(?:周|个工作日|工作日|自然日|个月|年))")),
    ("场次与规模数量 (场/次/套/菜单)", re.compile(r"\d+(?:[～~-]\d+)?\s*(?:场|套|个一级菜单|个二级菜单|项功能)")),
    ("百分比与绝对承诺 (%)", re.compile(r"(?:达标率\s*100%|100%\s*(?:达标|核对|覆盖|通过|一致)|(?:[≤≥<>]\s*)?\d+(?:\.\d+)?%)")),
]

# Bucket 2: Universal watch terms (domain-specific terms are loaded dynamically from --pack & ssot)
DEFAULT_WATCH_TERMS: List[str] = [
    "JDK 17",
    "JDK 8",
    "ARM64",
    "x86_64",
    "KMS",
    "SSO",
]

TABLE_DEF_RE = re.compile(r"(?:^|\*\*)\s*(表\s*\d+[-—]\d+(?:\s*附表)?)")
FIG_DEF_RE = re.compile(r"!\[(图\s*\d+[-—]\d+)")
TABLE_REF_RE = re.compile(r"(?:见|对标|对照|详见|衔接|参照)\s*[^。；，\n]{0,18}?(表\s*\d+[-—]\d+)")
FIG_REF_RE = re.compile(r"(?:见|对标|对照|详见|衔接|参照)\s*[^。；，\n]{0,18}?(图\s*\d+[-—]\d+)")
CHAPTER_REF_RE = re.compile(r"(?:详见|对齐|衔接|呼应|参照)[^。；，\n]{0,24}?第\s*[（(]?[一二三四五六七八九十\d]+[）)]?\s*章[^。；，\n]{0,24}")
FORMAT_CLAIM_RE = re.compile(r"(?:封面|首页|左上角|右上角|三号黑体|不加方框|编制日期|机密★|秘密★|绝密★)")

# Bucket 6: Chart embedded text literal lint patterns (zero project hardcoding)
CIRCLED_NUM_RE = re.compile(r"[①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳]")
CHART_CLASS_BOOKMARKS_RE = re.compile(r"《(?:秘密|机密|绝密)★[^》]{1,10}》")
CHART_REDUNDANT_RE = re.compile(
    r"(?:对照参照|参照对照|确认核实确认|核实确认核实|同步同时|同时同步|反复多次重复|必须务必|务必必须|严禁禁止|禁止严禁)"
)

# Bucket 7: Reverse-traceability patterns (domain-specific mutex pairs come from --pack)
ATTACH_REF_RE = re.compile(r"详见[^，。；（）\n]{0,20}(?:附件|证明|原件|证书|授权)[^，。；（）\n]{0,12}")
INTERNAL_DOC_REF_RE = re.compile(
    r"^详见\s*(?:第\s*[（(]?[一二三四五六七八九十\d]+[）)]?\s*章|表\s*\d+[-—]\d+|图\s*\d+[-—]\d+)"
)
EXTERNAL_ROLE_TERMS = ("监理", "代建单位", "总承包方")


def norm_label(lbl: str) -> str:
    return re.sub(r"\s+", "", lbl).replace("—", "-")


def strip_code_blocks_keep_lines(lines: List[str]) -> List[str]:
    out: List[str] = []
    in_code = False
    for ln in lines:
        if ln.strip().startswith("```"):
            in_code = not in_code
            out.append("")
            continue
        out.append("" if in_code else ln)
    return out


def extract_html_visible_lines(path: Path) -> List[Tuple[int, str]]:
    raw = path.read_text(encoding="utf-8", errors="ignore")
    body = re.sub(r"<!--.*?-->", "", raw, flags=re.S)
    body = re.sub(r"<(style|script|title)[^>]*>.*?</\1>", "", body, flags=re.S | re.I)
    res: List[Tuple[int, str]] = []
    for i, ln in enumerate(body.splitlines(), start=1):
        vis = html.unescape(re.sub(r"<[^>]+>", " ", ln))
        vis = re.sub(r"\s+", " ", vis).strip()
        if vis:
            res.append((i, vis))
    return res


def inspect_docx_cover(docx_path: Path) -> Dict[str, Any]:
    info: Dict[str, Any] = {"file": docx_path.name, "exists": docx_path.is_file()}
    if not docx_path.is_file():
        return info
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8", errors="ignore")
        set_xml = zf.read("word/settings.xml").decode("utf-8", errors="ignore") if "word/settings.xml" in zf.namelist() else ""
    root = ET.fromstring(doc_xml)
    tbls = root.findall(".//w:tbl", NS)
    info["update_fields_popup"] = 'updateFields' in set_xml and 'val="true"' in set_xml
    info["dirty_fields"] = 'dirty="true"' in doc_xml
    if tbls:
        t0 = tbls[0]
        cells = t0.findall(".//w:tc", NS)
        if len(cells) >= 2:
            c0_txt = "".join(t.text or "" for t in cells[0].findall(".//w:t", NS)).strip()
            c1_txt = "".join(t.text or "" for t in cells[1].findall(".//w:t", NS)).strip()
            c0_sz = [sz.get(f"{{{NS['w']}}}val") for sz in cells[0].findall(".//w:sz", NS)]
            c0_jc = [jc.get(f"{{{NS['w']}}}val") for jc in cells[0].findall(".//w:jc", NS)]
            c0_has_box = bool(cells[0].findall(".//w:tcBorders/*", NS))
            info["top_left"] = {"text": c0_txt, "sz_half_pt": c0_sz[:2], "align": c0_jc[:1], "has_box": c0_has_box}
            info["top_right"] = {"text": c1_txt}
    # Check cover meta rows (bid_date, signature)
    cover_text = ""
    for p in root.findall(".//w:p", NS)[:35]:
        t = "".join(x.text or "" for x in p.findall(".//w:t", NS)).strip()
        if t:
            cover_text += t + " "
    m_date = re.search(r"20\d\d\s*年[^ ]{0,10}日", cover_text)
    info["detected_cover_date"] = m_date.group(0) if m_date else ""
    info["has_signature_row"] = "（签字或盖章）" in cover_text
    info["has_copy_box"] = "正本 / 副本" in cover_text or "正本/副本" in cover_text
    return info


def build_fact_matrix(
    md_files: List[Path],
    charts_html_dir: Optional[Path],
    docx_paths: List[Path],
    ssot_cfg: Optional[Dict[str, Any]],
    extra_watch: List[str],
    rfp_text: Optional[str] = None,
    pack_cfg: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    fm_rules = (pack_cfg or {}).get("fact_matrix_rules", {})
    watch_terms = list(DEFAULT_WATCH_TERMS)
    for t in fm_rules.get("watch_terms", []):
        if t and t not in watch_terms:
            watch_terms.append(t)
    if ssot_cfg:
        for t in ssot_cfg.get("business_anchors", {}).get("required_terms", []):
            if t and t not in watch_terms:
                watch_terms.append(t)
    for t in extra_watch:
        if t and t not in watch_terms:
            watch_terms.append(t)

    cipher_pat = fm_rules.get("cipher_suite_regex", "")
    cipher_re = re.compile(cipher_pat) if cipher_pat else None
    cipher_label = fm_rules.get("cipher_suite_label", "加密套件")
    partial_cov_stds = set(fm_rules.get("partial_coverage_standards", []))
    mutex_pairs = fm_rules.get("mutually_exclusive_pairs", [])

    # Structures
    std_matrix: Dict[str, Dict[str, int]] = defaultdict(lambda: defaultdict(int))
    term_matrix: Dict[str, Dict[str, int]] = defaultdict(lambda: defaultdict(int))
    cipher_variants: Dict[str, Set[str]] = defaultdict(set)
    metric_hits: Dict[str, List[Dict[str, Any]]] = defaultdict(list)

    defined_tables: Set[str] = set()
    defined_figs: Set[str] = set()
    table_refs: List[Tuple[str, int, str, str]] = []
    fig_refs: List[Tuple[str, int, str, str]] = []
    chapter_refs: List[Tuple[str, int, str]] = []
    format_claims: List[Tuple[str, int, str]] = []
    chart_fingerprints: List[Dict[str, Any]] = []
    chart_lint_signals: List[str] = []
    dangling_attachments: List[Dict[str, str]] = []
    tracked_entities: List[str] = list(EXTERNAL_ROLE_TERMS)
    for mp in mutex_pairs:
        for t in mp.get("terms", []):
            if t and t not in tracked_entities:
                tracked_entities.append(t)
    entity_counts: Dict[str, Dict[str, int]] = {t: defaultdict(int) for t in tracked_entities}

    sources_order: List[str] = [fp.name for fp in md_files]

    for fp in md_files:
        fname = fp.name
        raw_lines = fp.read_text(encoding="utf-8", errors="ignore").splitlines()
        lines = strip_code_blocks_keep_lines(raw_lines)
        for ln, line in enumerate(lines, start=1):
            s = line.strip()
            if not s:
                continue

            # Defined tables & figures
            m_td = TABLE_DEF_RE.search(s)
            if m_td and not s.startswith("|"):
                defined_tables.add(norm_label(m_td.group(1)))
            m_fd = FIG_DEF_RE.search(s)
            if m_fd:
                defined_figs.add(norm_label(m_fd.group(1)))

            # References
            for mr in TABLE_REF_RE.finditer(s):
                table_refs.append((fname, ln, norm_label(mr.group(1)), s[:110]))
            for mr in FIG_REF_RE.finditer(s):
                fig_refs.append((fname, ln, norm_label(mr.group(1)), s[:110]))
            for mr in CHAPTER_REF_RE.finditer(s):
                chapter_refs.append((fname, ln, mr.group(0).strip()[:100]))
            for ma in ATTACH_REF_RE.finditer(s):
                m_txt = ma.group(0).strip()
                if not INTERNAL_DOC_REF_RE.match(m_txt):
                    dangling_attachments.append({"source": f"{fname}:L{ln}", "match": m_txt, "snippet": s[:110]})
            for et in entity_counts:
                cnt = s.count(et)
                if cnt:
                    entity_counts[et][fname] += cnt

            # Format self-claims
            if FORMAT_CLAIM_RE.search(s) and any(k in s for k in ("封面", "左上角", "三号黑体", "不加方框", "编制日期")):
                format_claims.append((fname, ln, s[:130]))

            # Standards & cipher suites (pack-driven)
            for ms in STD_RE.finditer(s):
                code = re.sub(r"\s+", " ", f"{ms.group(1).upper()}-{ms.group(2)}")
                std_matrix[code][fname] += 1
            if cipher_re:
                for mc in cipher_re.finditer(s):
                    cipher_variants[mc.group(0)].add(f"{fname}:L{ln}")

            # Watch terms
            for wt in watch_terms:
                if wt.lower() in s.lower():
                    term_matrix[wt][fname] += 1

            # Metric buckets (capture distinct key lines, cap per file to keep compact)
            for bname, rgx in METRIC_BUCKETS:
                found = [m.group(0).strip() for m in rgx.finditer(s)]
                if found:
                    # Keep concise tokens for high-signal scanning
                    if bname.startswith("性能") or bname.startswith("应急") or bname.startswith("场次") or bname.startswith("百分比"):
                        metric_hits[bname].append(
                            {"source": f"{fname}:L{ln}", "tokens": sorted(set(found))[:5], "snippet": s[:110]}
                        )
                    elif any(k in s for k in ("三测", "整改", "培训", "质保", "工期", "试运行", "演练", "口头", "通报")):
                        metric_hits[bname].append(
                            {"source": f"{fname}:L{ln}", "tokens": sorted(set(found))[:5], "snippet": s[:110]}
                        )

    # Scan chart HTML/SVG sources
    if charts_html_dir and charts_html_dir.is_dir():
        html_files = sorted(
            p for p in charts_html_dir.iterdir() if p.is_file() and p.suffix.lower() in {".html", ".svg"}
        )
        for hp in html_files:
            hkey = f"chart:{hp.name}"
            vis_lines = extract_html_visible_lines(hp)
            nums: List[str] = []
            stds: Set[str] = set()
            wt_hits: List[str] = []
            for ln, vis in vis_lines:
                for ms in STD_RE.finditer(vis):
                    code = re.sub(r"\s+", " ", f"{ms.group(1).upper()}-{ms.group(2)}")
                    std_matrix[code]["CHARTS"] += 1
                    stds.add(code)
                if cipher_re:
                    for mc in cipher_re.finditer(vis):
                        cipher_variants[mc.group(0)].add(f"{hkey}:L{ln}")
                for wt in watch_terms:
                    if wt.lower() in vis.lower():
                        term_matrix[wt]["CHARTS"] += 1
                        if wt not in wt_hits:
                            wt_hits.append(wt)
                for et in entity_counts:
                    cnt = vis.count(et)
                    if cnt:
                        entity_counts[et]["CHARTS"] += cnt
                for bname, rgx in METRIC_BUCKETS:
                    for m in rgx.finditer(vis):
                        tok = m.group(0).strip()
                        if tok not in nums:
                            nums.append(tok)
                        if bname.startswith(("性能", "应急", "场次")) or any(k in vis for k in ("三测", "整改", "培训", "W1", "W2")):
                            metric_hits[bname].append(
                                {"source": f"{hkey}:L{ln}", "tokens": [tok], "snippet": vis[:100]}
                            )
            vis_texts = [vis for _, vis in vis_lines]
            full_chart_txt = "\n".join(vis_texts)
            dup_steps = [k for k, v in Counter(CIRCLED_NUM_RE.findall(full_chart_txt)).items() if v >= 2]
            if dup_steps:
                chart_lint_signals.append(
                    f"[CHART_DUP_STEP_NUM] 配图 `{hp.name}` 出现重复圆圈步骤编号：{dup_steps}，请核查是否重号或漏顺延"
                )
            cls_bks = sorted(set(CHART_CLASS_BOOKMARKS_RE.findall(full_chart_txt)))
            if cls_bks:
                chart_lint_signals.append(
                    f"[CHART_CLASS_BOOKMARKS] 配图 `{hp.name}` 给密级误加书名号：{cls_bks}（国家秘密标志严禁加书名号）"
                )
            red_hits = sorted(set(CHART_REDUNDANT_RE.findall(full_chart_txt)))
            if red_hits:
                chart_lint_signals.append(
                    f"[CHART_REDUNDANT_TEXT] 配图 `{hp.name}` 检出疑似叠字赘词：{red_hits}，请核改"
                )
            chart_fingerprints.append(
                {
                    "chart": hp.name,
                    "numbers": nums[:18],
                    "standards": sorted(stds),
                    "watch_terms": wt_hits[:12],
                    "texts": vis_texts,
                }
            )

    # Broken table/figure references
    broken_refs: List[Dict[str, Any]] = []
    for fname, ln, lbl, snip in table_refs:
        if lbl not in defined_tables and f"{lbl}附表" not in defined_tables:
            broken_refs.append({"source": f"{fname}:L{ln}", "target": lbl, "snippet": snip})
    for fname, ln, lbl, snip in fig_refs:
        if lbl not in defined_figs:
            broken_refs.append({"source": f"{fname}:L{ln}", "target": lbl, "snippet": snip})

    # Inspect DOCX covers
    docx_covers = [inspect_docx_cover(p) for p in docx_paths]

    # Auto-detected cross-chapter signals (high-value mechanical alerts)
    auto_signals: List[str] = []

    # 1) Cipher hyphen vs underscore conflict (pack-driven)
    has_hyphen_cipher = any("-" in c for c in cipher_variants)
    has_under_cipher = any("_" in c for c in cipher_variants)
    if has_hyphen_cipher and has_under_cipher:
        auto_signals.append(
            f"[格式冲突] {cipher_label}存在连字符与下划线混用：{sorted(cipher_variants.keys())}"
        )

    # 2) Broken table/figure references
    if broken_refs:
        auto_signals.append(f"[悬空引用] 检出 {len(broken_refs)} 处未定义的表/图交叉引用（详见桶 3）")

    # 3) Partial-chapter-only standards (pack-driven)
    if len(md_files) >= 3 and partial_cov_stds:
        for code, fmap in sorted(std_matrix.items()):
            md_only = [k for k in fmap if k != "CHARTS"]
            if code in partial_cov_stds and 0 < len(md_only) < 2:
                auto_signals.append(f"[跨章覆盖差异] 标准 `{code}` 仅出现在 {md_only}，请核查其余相关章节是否口径对齐")

    # 4) Absolute 100% rate warning
    for h in metric_hits.get("百分比与绝对承诺 (%)", []):
        if any("达标率" in t or "100%达标" in t or "100% 达标" in t for t in h["tokens"]):
            auto_signals.append(f"[绝对化承诺] `{h['source']}` 出现 `{h['tokens']}`，建议改按招标时限考核防偶发违约")

    # 5) Cover secret-mark self-consistency check
    for dc in docx_covers:
        if not dc.get("exists"):
            continue
        if dc.get("update_fields_popup"):
            auto_signals.append(f"[弹窗风险] `{dc['file']}` 开启了 updateFields=true")
        tl = dc.get("top_left", {})
        tr = dc.get("top_right", {})
        if "★" in tr.get("text", ""):
            auto_signals.append(
                f"[封面言行不一] `{dc['file']}` 将国家秘密标志 `{tr['text']}` 置于右上角（国标与招标格式要求左上角顶格三号黑体 16pt 无框）"
            )
        if "★" in tl.get("text", "") and ("密级：" in tl.get("text", "") or tl.get("has_box") or "32" not in tl.get("sz_half_pt", [])):
            auto_signals.append(
                f"[封面格式偏差] `{dc['file']}` 左上角涉密标志 `{tl}` 未完全满足三号黑体(sz=32)/无框/无前缀规范"
            )

    # 6) Provisional commercial staffing gate
    if ssot_cfg:
        ca = ssot_cfg.get("commercial_alignment", {})
        if ca.get("staffing_status") == "provisional":
            auto_signals.append(
                "[技商待核销] project_ssot.json 标记 staffing_status=provisional，封标前务必与商务《服务人员表》及社保证明最终核销"
            )

    # 7) Bucket 6 chart literal lint signals
    auto_signals.extend(chart_lint_signals)

    # 8) Bucket 7 reverse-traceability & pack-driven mutually-exclusive domain signals
    for mp in mutex_pairs:
        terms = mp.get("terms", [])
        if len(terms) >= 2:
            c0 = sum(entity_counts[terms[0]].values())
            c1 = sum(entity_counts[terms[1]].values())
            if c0 > 0 and c1 > 0:
                code = mp.get("code", "TERM_MIX")
                tpl = mp.get("message", "全书同时出现「{t0}」（{c0} 次）与「{t1}」（{c1} 次），请核对口径防混用")
                auto_signals.append(f"[{code}] " + tpl.format(t0=terms[0], t1=terms[1], c0=c0, c1=c1))
    rfp_entity_counts: Dict[str, Optional[int]] = {
        et: (rfp_text.count(et) if rfp_text is not None else None) for et in entity_counts
    }
    for role in EXTERNAL_ROLE_TERMS:
        bid_cnt = sum(entity_counts[role].values())
        if rfp_entity_counts[role] == 0 and bid_cnt >= 3:
            auto_signals.append(
                f"[RFP_ZERO_HIT_ROLE] 外部角色词「{role}」在招标原文命中 0 次，但标书中出现 {bid_cnt} 次，疑似无依据套模板引入未约定角色"
            )

    return {
        "sources": sources_order,
        "cipher_label": cipher_label,
        "auto_signals": auto_signals,
        "metric_hits": metric_hits,
        "std_matrix": {k: dict(v) for k, v in sorted(std_matrix.items())},
        "term_matrix": {k: dict(v) for k, v in sorted(term_matrix.items())},
        "cipher_variants": {k: sorted(v) for k, v in sorted(cipher_variants.items())},
        "broken_refs": broken_refs,
        "chapter_refs": chapter_refs,
        "chart_fingerprints": chart_fingerprints,
        "format_claims": format_claims,
        "docx_covers": docx_covers,
        "dangling_attachments": dangling_attachments,
        "reverse_trace": {
            "entity_counts": {k: dict(v) for k, v in entity_counts.items()},
            "rfp_counts": rfp_entity_counts,
            "rfp_loaded": rfp_text is not None,
        },
    }


def render_markdown(data: Dict[str, Any]) -> str:
    sources = data["sources"]
    short_cols = [re.sub(r"^\d+-", lambda m: f"C{m.group(0)[:-1]}:", s)[:8] for s in sources]
    col_keys = list(sources)
    has_charts = bool(data["chart_fingerprints"])

    lines: List[str] = [
        "# 全书硬事实与交叉引用横切指纹对账表（`extract_fact_matrix`）",
        "",
        f"> 扫描范围：{len(sources)} 个 Markdown 章节 + {len(data['chart_fingerprints'])} 张配图源码 + {len(data['docx_covers'])} 份 Word 封面。本表专供 Stage 5.5 零历史「全书横切总校官」在 3 分钟内完成跨章数字、选型、图文与版式言行一致性扫雷。",
        "",
        "## 零、机器自动快筛异常信号",
        "",
    ]
    if data["auto_signals"]:
        for sig in data["auto_signals"]:
            lines.append(f"- ⚠️ {sig}")
    else:
        lines.append("- ✅ 机器规则快筛零自动异常信号（仍须由横切总校官核阅下方 7 张指纹表做语义对账）。")

    # Bucket 1: Metrics
    lines.extend(["", "## 桶 1：全书与配图硬指标 / 时限 / 频次横向对照", ""])
    for bname, _ in METRIC_BUCKETS:
        hits = data["metric_hits"].get(bname, [])
        if not hits:
            continue
        lines.append(f"### {bname}（共 {len(hits)} 条，展示高信号去重抽样）")
        lines.append("")
        lines.append("| 出处（章节/配图:行） | 关键数值 | 原文语境摘录 |")
        lines.append("| :--- | :--- | :--- |")
        # Deduplicate near-identical snippets per file, show up to 35 high-signal rows per bucket
        shown = 0
        seen_sig: Set[str] = set()
        for h in hits:
            sig = f"{h['source'].split(':')[0]}|{'/'.join(h['tokens'])}"
            if sig in seen_sig and not h["source"].startswith("chart:"):
                continue
            seen_sig.add(sig)
            tok_s = "、".join(h["tokens"]).replace("|", "\\|")
            snip = h["snippet"].replace("|", "\\|")
            lines.append(f"| `{h['source']}` | `{tok_s}` | {snip} |")
            shown += 1
            if shown >= 35:
                break
        lines.append("")

    # Bucket 2: Terms & Standards Matrix
    lines.extend(["## 桶 2：高漂移技术词 / 业务口径 / 国标跨章分布矩阵", ""])
    header_cols = ["词汇 / 标准"] + short_cols + (["配图"] if has_charts else [])
    lines.append("| " + " | ".join(header_cols) + " |")
    lines.append("| :--- | " + " | ".join([":---:"] * (len(header_cols) - 1)) + " |")
    for term, fmap in data["term_matrix"].items():
        if not any(fmap.values()):
            continue
        row = [f"**{term}**"] + [str(fmap.get(ck, 0)) if fmap.get(ck, 0) else "-" for ck in col_keys]
        if has_charts:
            row.append(str(fmap.get("CHARTS", 0)) if fmap.get("CHARTS", 0) else "-")
        lines.append("| " + " | ".join(row) + " |")

    if data["std_matrix"]:
        lines.extend(["", "### 附：全书引用国标/行标跨章分布", ""])
        lines.append("| " + " | ".join(header_cols) + " |")
        lines.append("| :--- | " + " | ".join([":---:"] * (len(header_cols) - 1)) + " |")
        for code, fmap in data["std_matrix"].items():
            row = [f"`{code}`"] + [str(fmap.get(ck, 0)) if fmap.get(ck, 0) else "-" for ck in col_keys]
            if has_charts:
                row.append(str(fmap.get("CHARTS", 0)) if fmap.get("CHARTS", 0) else "-")
            lines.append("| " + " | ".join(row) + " |")

    if data["cipher_variants"]:
        lines.extend(["", f"### 附：{data.get('cipher_label', '加密套件')}写法核验", ""])
        for c, locs in data["cipher_variants"].items():
            lines.append(f"- `{c}`：{', '.join(locs[:8])}")

    # Bucket 3: Cross-chapter refs
    lines.extend(["", "## 桶 3：跨章交叉引用与悬空表/图核验", ""])
    if data["broken_refs"]:
        lines.append("### ❌ 疑似悬空表/图引用（目标编号未在本套章节中定义）")
        lines.append("")
        lines.append("| 引用出处 | 引用目标 | 摘录 |")
        lines.append("| :--- | :---: | :--- |")
        for br in data["broken_refs"][:20]:
            snip_esc = br["snippet"].replace("|", "\\|")
            lines.append(f"| `{br['source']}` | `{br['target']}` | {snip_esc} |")
        lines.append("")
    else:
        lines.append("✅ 所有“见表 X-Y / 见图 X-Y”引用均能在正文定义中找到对应编号（0 悬空引用）。")
        lines.append("")

    if data["chapter_refs"]:
        lines.append("### 跨章内容对齐/详见引用抽样（供总校官核对目标章是否真实包含对应指标）")
        lines.append("")
        lines.append("| 引用出处 | 跨章引用原文 |")
        lines.append("| :--- | :--- |")
        for fname, ln, txt in data["chapter_refs"][:35]:
            txt_esc = txt.replace("|", "\\|")
            lines.append(f"| `{fname}:L{ln}` | {txt_esc} |")

    # Bucket 4: Chart fingerprints
    if data["chart_fingerprints"]:
        lines.extend(["", "## 桶 4：全部配图硬数字与核心词逐图指纹（专查“改正文忘改图”）", ""])
        lines.append("| 配图文件 | 图内提取数字/周期/指标 | 图内标准号 | 图内关注词 |")
        lines.append("| :--- | :--- | :--- | :--- |")
        for cf in data["chart_fingerprints"]:
            n_s = "、".join(cf["numbers"]).replace("|", "\\|") or "-"
            s_s = "、".join(cf["standards"]) or "-"
            w_s = "、".join(cf["watch_terms"]) or "-"
            lines.append(f"| `{cf['chart']}` | {n_s} | {s_s} | {w_s} |")

    # Bucket 5: Format claims vs actual DOCX XML
    lines.extend(["", "## 桶 5：正文自定封面/格式要求 vs 实际 Word (.docx) 渲染核验", ""])
    if data["format_claims"]:
        lines.append("### 正文自定格式宣称摘录")
        lines.append("")
        for fname, ln, txt in data["format_claims"][:15]:
            lines.append(f"- `{fname}:L{ln}`：{txt}")
        lines.append("")
    if data["docx_covers"]:
        lines.append("### 实际生成 Word (.docx) 封面 XML 实测")
        lines.append("")
        lines.append("| 文件 | 左上角内容 / 字号(半磅) / 对齐 / 方框 | 右上角 | 编制日期 | 签字栏 | 弹窗域 |")
        lines.append("| :--- | :--- | :---: | :---: | :---: | :---: |")
        for dc in data["docx_covers"]:
            if not dc.get("exists"):
                lines.append(f"| `{dc['file']}` | 文件不存在 | - | - | - | - |")
                continue
            tl = dc.get("top_left", {})
            tr = dc.get("top_right", {})
            tl_desc = f"`{tl.get('text', '')}` / sz={tl.get('sz_half_pt', [])} / {tl.get('align', [])} / box={tl.get('has_box', False)}"
            lines.append(
                f"| `{dc['file']}` | {tl_desc} | `{tr.get('text', '') or '-'}` | `{dc.get('detected_cover_date') or '-'}` | "
                f"{'有' if dc.get('has_signature_row') else '无'} | {'⚠️有' if dc.get('update_fields_popup') else '✅无'} |"
            )

    # Bucket 6: Full chart embedded text dump & literal error scan
    if data["chart_fingerprints"]:
        lines.extend(["", "## 桶 6：全套配图内嵌文案全量导出与字面硬错自动扫描", ""])
        for cf in data["chart_fingerprints"]:
            texts = cf.get("texts", [])
            lines.append(f"### `{cf['chart']}`（{len(texts)} 条可见文案）")
            lines.append("")
            for txt in texts:
                lines.append(f"- {txt}")
            lines.append("")

    # Bucket 7: Reverse traceability & easily-confused concept alerts
    lines.extend(["", "## 桶 7：反向溯源与易混概念横切预警", ""])
    da = data.get("dangling_attachments", [])
    if da:
        lines.append(f"### 疑似挂空附件/外部文档引用（共 {len(da)} 处，请核对商务标是否真实存在对应件）")
        lines.append("")
        lines.append("| 出处 | 命中引用 | 原文摘录 |")
        lines.append("| :--- | :--- | :--- |")
        for item in da[:40]:
            m_esc = item["match"].replace("|", "\\|")
            s_esc = item["snippet"].replace("|", "\\|")
            lines.append(f"| `{item['source']}` | `{m_esc}` | {s_esc} |")
        lines.append("")
    else:
        lines.append("✅ 未检出「详见……附件/证明/原件/证书/授权」类外部挂空引用。")
        lines.append("")

    rt = data.get("reverse_trace", {})
    ec = rt.get("entity_counts", {})
    rc = rt.get("rfp_counts", {})
    if ec:
        lines.append("### 易混网络域与外部角色词反向溯源统计")
        lines.append("")
        lines.append("| 通用高危实体词 | 标书合计命中 | 招标原文命中（`--rfp-md`） | 分布章节/配图 |")
        lines.append("| :--- | :---: | :---: | :--- |")
        for term, fmap in ec.items():
            total = sum(fmap.values())
            rfp_c = rc.get(term)
            rfp_str = str(rfp_c) if rfp_c is not None else "未传 `--rfp-md`"
            dist = "、".join(f"{k}:{v}" for k, v in fmap.items()) if fmap else "-"
            lines.append(f"| **{term}** | {total} | {rfp_str} | {dist} |")

    return "\n".join(lines) + "\n"


def main() -> int:
    parser = argparse.ArgumentParser(description="标书全书硬事实与交叉引用横切指纹提取器")
    parser.add_argument("--input-dir", required=True, help="标书 Markdown 章节目录")
    parser.add_argument("--charts-html-dir", default="", help="可选：配图 HTML/SVG 源码目录")
    parser.add_argument("--docx", action="append", default=[], help="可选：待核验封面的 .docx 路径（可多次传入）")
    parser.add_argument("--ssot-config", default="", help="可选：项目级 project_ssot.json 路径")
    parser.add_argument("--pack", default="none", help="可选行业扩展包名（默认 none 纯通用模式；信创项目传 xinchuang）")
    parser.add_argument("--rfp-md", default="", help="可选：Stage 0 extract_rfp.py 产出的招标原文核对骨架 Markdown 或招标纯文本（反向溯源比对）")
    parser.add_argument("--watch-terms", default="", help="可选：额外逗号分隔的高漂移关注词")
    parser.add_argument("--out-md", required=True, help="输出 Markdown 指纹对账表路径")
    parser.add_argument("--out-json", default="", help="可选：输出 JSON 结构化结果路径")
    args = parser.parse_args()

    skill_root = Path(__file__).resolve().parent.parent
    pack_cfg = None
    if args.pack and args.pack.lower() != "none":
        pack_path = skill_root / "configs" / "packs" / f"{args.pack}.json"
        if not pack_path.is_file():
            print(f"[ERROR] Industry pack not found: {pack_path}", file=sys.stderr)
            return 1
        pack_cfg = json.loads(pack_path.read_text(encoding="utf-8"))

    in_path = Path(args.input_dir).expanduser().resolve()
    md_files = [in_path] if in_path.is_file() else sorted(
        p for p in in_path.glob("*.md") if p.is_file() and not p.name.startswith(".")
    )
    if not md_files:
        print(f"[ERROR] No markdown files found in {in_path}", file=sys.stderr)
        return 1

    charts_dir = Path(args.charts_html_dir).expanduser().resolve() if args.charts_html_dir else None
    docx_paths = [Path(d).expanduser().resolve() for d in args.docx if d]
    ssot_cfg = json.loads(Path(args.ssot_config).expanduser().resolve().read_text(encoding="utf-8")) if args.ssot_config else None
    rfp_text = Path(args.rfp_md).expanduser().resolve().read_text(encoding="utf-8", errors="ignore") if args.rfp_md else None
    extra_watch = [w.strip() for w in args.watch_terms.split(",") if w.strip()]

    data = build_fact_matrix(md_files, charts_dir, docx_paths, ssot_cfg, extra_watch, rfp_text=rfp_text, pack_cfg=pack_cfg)
    md_out = Path(args.out_md).expanduser().resolve()
    md_out.parent.mkdir(parents=True, exist_ok=True)
    md_out.write_text(render_markdown(data), encoding="utf-8")

    if args.out_json:
        js_out = Path(args.out_json).expanduser().resolve()
        js_out.parent.mkdir(parents=True, exist_ok=True)
        js_out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        f"[OK] Fact matrix written -> {md_out} | chapters={len(md_files)} "
        f"charts={len(data['chart_fingerprints'])} docx={len(docx_paths)} "
        f"auto_signals={len(data['auto_signals'])} broken_refs={len(data['broken_refs'])}"
    )
    for sig in data["auto_signals"]:
        print("  [SIGNAL]", sig)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
