#!/usr/bin/env python3
"""
bid-writing-skill: 9 合 1 确定性标书质量与合规体检脚本（零第三方依赖）

核心检查项：
1. [P0] 风控台账泄露与正文顶栏元信息块检查（如 18分/必中得分点/编制单位块）
2. [P0/P1] 草稿占位符汇总（【待补充】/TODO/XX公司）
3. [P0] 历史脏词与内部敏感数据泄露（如旧项目地名、罚款口吻、利润底价）
4. [P0] 国标/行标年份真值库核验（configs/standards_truth.json）
5. [P1] 行业包高危词上下文审计（如 Oracle/ActiveX/微信/远程协助是否误用于承诺语境）
6. [P1/P2] 方案 B 三级「去 AI 味」体检：
   - L1: 硬禁聊天/翻译腔、咨询元术语与绝对化违禁词
   - L2: 政企合法词（赋能/闭环/抓手等）控频 + 空心段预警（绝不一刀切！）
   - L3: 连续 **加粗**：套娃列表体检 & 业务锚点词覆盖率
7. [P0/P1] SSOT 硬口径与明暗标一致性校验（项目编号、SLA、暗标防公司名泄露）
8. [P2] 图表密度统计（Mermaid 与图片引用数量 / 每万字密度）
9. [P1/P2] N-gram 段落高相似度自重复检查（及可选 --compare-dir 跨标雷同自检）
"""

import argparse
import json
import re
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple


STD_RE = re.compile(
    r"\b((?:GB/T|GB|GM/T|GM|YD/T|DA/T|BMB|SJ/T|JR/T|GA/T|DB\d+/T)\s*\d+(?:\.\d+)?)\s*[-—–]\s*(\d{4})\b"
)
IMG_RE = re.compile(r"!\[[^\]]*\]\([^)]+\)")
BOLD_COLON_BULLET_RE = re.compile(r"^\s*(?:[-*+]|\d+\.)\s+\*\*[^*]{2,24}\*\*\s*[：:]")
META_QUOTE_RE = re.compile(r"^>\s*\*\*(?:编制单位|对应项目|核心响应目标|编制说明|评分权重|得分点)\*\*")
UPPER_ACRONYM_RE = re.compile(r"\b[A-Z]{2,}[A-Z0-9_-]*\b")
CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def load_json(path: Path) -> Dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def strip_code_blocks_keep_lines(lines: List[str]) -> Tuple[List[str], int]:
    """将围栏代码块内替换为等行空行，保留准确行号，同时统计 mermaid 图数。"""
    cleaned: List[str] = []
    in_code = False
    mermaid_count = 0
    for line in lines:
        s = line.strip()
        if s.startswith("```"):
            if not in_code:
                in_code = True
                if "mermaid" in s.lower():
                    mermaid_count += 1
            else:
                in_code = False
            cleaned.append("")
            continue
        cleaned.append("" if in_code else line)
    return cleaned, mermaid_count


def count_cjk(text: str) -> int:
    return len(CJK_RE.findall(text))


def normalize_std_code(raw: str) -> str:
    s = re.sub(r"\s+", " ", raw.strip().upper())
    # Normalize "GB18030" -> "GB 18030", "GB/T39786" -> "GB/T 39786"
    return re.sub(r"^((?:GB/T|GB|GM/T|GM|YD/T|DA/T|BMB|SJ/T|JR/T|GA/T|DB\d+/T))\s*(\d)", r"\1 \2", s)


def char_ngrams(text: str, n: int = 6) -> Set[str]:
    clean = re.sub(r"[^\u4e00-\u9fffA-Za-z0-9]", "", text)
    if len(clean) < n:
        return set()
    return {clean[i : i + n] for i in range(len(clean) - n + 1)}


def split_paragraphs_with_lines(lines: List[str]) -> List[Tuple[int, str]]:
    paras: List[Tuple[int, str]] = []
    buf: List[str] = []
    start_ln = 1
    for i, line in enumerate(lines, start=1):
        s = line.strip()
        if not s or s.startswith("#") or s.startswith("|") or s.startswith("---"):
            if buf:
                paras.append((start_ln, " ".join(buf)))
                buf = []
            continue
        if not buf:
            start_ln = i
        buf.append(s)
    if buf:
        paras.append((start_ln, " ".join(buf)))
    return paras


def collect_md_files(input_dir: Path) -> List[Path]:
    if input_dir.is_file():
        return [input_dir]
    return sorted(
        p for p in input_dir.glob("*.md") if p.is_file() and not p.name.startswith(".")
    )


def run_audit(
    files: List[Path],
    base_rules: Dict[str, Any],
    standards_truth: Dict[str, Any],
    pack_cfg: Optional[Dict[str, Any]],
    ssot_cfg: Optional[Dict[str, Any]],
    compare_dir: Optional[Path] = None,
    charts_html_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    findings: List[Dict[str, Any]] = []
    chapter_stats: List[Dict[str, Any]] = []
    cited_standards: Dict[str, Set[str]] = defaultdict(set)
    placeholders: List[Dict[str, Any]] = []

    # Build flattened standards truth map
    truth_map: Dict[str, List[str]] = {}
    for _, grp in standards_truth.get("groups", {}).items():
        for code, years in grp.items():
            truth_map[normalize_std_code(code)] = [str(y) for y in years]

    # Collect anchors for hollow-paragraph detection and coverage audit
    tech_anchors: Set[str] = set()
    if pack_cfg:
        tech_anchors.update(pack_cfg.get("default_tech_anchors", []))
    biz_required_terms: List[str] = []
    if ssot_cfg:
        biz_required_terms = ssot_cfg.get("business_anchors", {}).get("required_terms", [])
        tech_anchors.update(biz_required_terms)

    biz_term_hits: Dict[str, int] = {t: 0 for t in biz_required_terms}
    ssot_exact_hits: Dict[str, int] = {}
    ssot_sla_hits: Dict[str, int] = {}
    dirty_words: List[str] = []
    domain_forbidden: List[str] = []
    is_blind_bid = False
    bidder_name = ""

    if ssot_cfg:
        inv = ssot_cfg.get("ssot_invariants", {})
        for tok in inv.get("required_exact_tokens", []):
            ssot_exact_hits[tok] = 0
        for tok in inv.get("sla_keywords", []):
            ssot_sla_hits[tok] = 0
        dirty_words = inv.get("forbidden_dirty_words", [])
        domain_forbidden = inv.get("domain_forbidden_terms", [])
        proj = ssot_cfg.get("project", {})
        is_blind_bid = bool(proj.get("is_blind_bid", False))
        bidder_name = str(proj.get("bidder", "")).strip()

    # Compile L1 flat list
    l1_terms: List[Tuple[str, str]] = []
    for cat, words in base_rules.get("L1_hard_ban", {}).items():
        for w in words:
            l1_terms.append((cat, w))

    l2_cfg = base_rules.get("L2_gov_density_watch", {})
    l2_terms: List[str] = l2_cfg.get("terms", [])
    l2_max_chap = int(l2_cfg.get("max_per_chapter", 4))
    l3_max_bullets = int(base_rules.get("L3_structure_rules", {}).get("max_consecutive_bold_colon_bullets", 5))
    min_charts_per_10k = float(base_rules.get("L3_structure_rules", {}).get("min_charts_per_10k_chars", 1.0))

    risk_regexes = [(pat, re.compile(pat)) for pat in base_rules.get("risk_ledger_leak_patterns", [])]
    placeholder_regexes = [(pat, re.compile(pat)) for pat in base_rules.get("draft_placeholder_patterns", [])]
    internal_regexes = [(pat, re.compile(pat)) for pat in base_rules.get("internal_data_leak_patterns", [])]
    star_cond_regexes = [(pat, re.compile(pat)) for pat in base_rules.get("star_clause_conditional_patterns", [])]
    sem_dup_regexes = [(pat, re.compile(pat, flags=re.IGNORECASE)) for pat in base_rules.get("semantic_duplication_patterns", [])]

    all_long_paras: List[Tuple[str, int, str, Set[str]]] = []

    def add_finding(sev: str, cat: str, fname: str, line: int, msg: str, snippet: str = "") -> None:
        findings.append(
            {
                "severity": sev,
                "category": cat,
                "file": fname,
                "line": line,
                "message": msg,
                "snippet": snippet.strip()[:120],
            }
        )

    for fp in files:
        fname = fp.name
        raw_text = fp.read_text(encoding="utf-8", errors="ignore")
        raw_lines = raw_text.splitlines()
        prose_lines, mermaid_cnt = strip_code_blocks_keep_lines(raw_lines)
        prose_text = "\n".join(prose_lines)
        cjk_cnt = count_cjk(prose_text)
        img_cnt = len(IMG_RE.findall(prose_text))
        total_charts = mermaid_cnt + img_cnt

        # 1) Line-level checks
        consec_bullets = 0
        bullet_start = 0
        for ln, line in enumerate(prose_lines, start=1):
            if not line.strip():
                if consec_bullets > l3_max_bullets:
                    add_finding(
                        "P2",
                        "L3-套娃列表",
                        fname,
                        bullet_start,
                        f"连续 {consec_bullets} 条「**加粗**：」列表项（阈值≤{l3_max_bullets}），建议改为自然段叙事或结构化表格",
                    )
                consec_bullets = 0
                continue

            # Top meta blockquote
            if ln <= 15 and META_QUOTE_RE.match(line.strip()):
                add_finding("P1", "正文顶部元信息", fname, ln, "检测到章节顶部内部元信息引用块，正式导出前须剥离", line)

            # Risk ledger leak
            for pat, rgx in risk_regexes:
                m = rgx.search(line)
                if m:
                    add_finding("P0", "风控/分值泄露", fname, ln, f"正文混入风控或分值提示词「{m.group(0)}」", line)

            # Draft placeholders
            for pat, rgx in placeholder_regexes:
                for m in rgx.finditer(line):
                    placeholders.append({"file": fname, "line": ln, "token": m.group(0), "snippet": line.strip()[:100]})

            # Internal data leak
            for pat, rgx in internal_regexes:
                m = rgx.search(line)
                if m:
                    add_finding("P0", "内部数据泄露", fname, ln, f"命中内部敏感词「{m.group(0)}」", line)

            # Project dirty words & domain-forbidden terms
            for dw in dirty_words:
                if dw and dw in line:
                    add_finding("P0", "历史脏词残留", fname, ln, f"残留历史参考资料脏词「{dw}」", line)
            for dt in domain_forbidden:
                if dt and dt in line:
                    add_finding("P0", "行业术语禁词", fname, ln, f"命中行业口径误用词「{dt}」（须按招标行业术语替换）", line)

            # Star-clause conditional / defensive hedging trap (符合性审查附加条件废标红线!)
            for pat, rgx in star_cond_regexes:
                m = rgx.search(line)
                if m:
                    add_finding("P0", "★条款附加条件风险", fname, ln, f"命中疑似附加先决条件或保留措辞「{m.group(0)}」，存在触碰符合性审查废标红线风险", line)

            # Semantic duplication (e.g. RTM 矩阵)
            for pat, rgx in sem_dup_regexes:
                m = rgx.search(line)
                if m:
                    add_finding("P2", "中英文语义重复", fname, ln, f"存在缩写语义重复「{m.group(0)}」，建议改用规范中文全称+缩写", line)

            # Blind bid identity leak
            if is_blind_bid and bidder_name and bidder_name in line:
                add_finding("P0", "暗标身份泄露", fname, ln, f"暗标模式正文中出现投标人名称「{bidder_name}」", line)

            # L1 Hard ban
            for cat, term in l1_terms:
                if term in line:
                    sev = "P0" if cat == "overpromising_and_illegal_absolutes" else "P1"
                    add_finding(sev, f"L1-去AI味({cat})", fname, ln, f"命中 L1 硬禁表达「{term}」", line)

            # Standards truth check
            for m in STD_RE.finditer(line):
                code_norm = normalize_std_code(m.group(1))
                yr = m.group(2)
                cited_standards[code_norm].add(yr)
                if code_norm in truth_map and yr not in truth_map[code_norm]:
                    msg_std = (
                        f"引用已废止标准 {code_norm}-{yr}，严禁继续引用（请改用现行替代国标，详见 standards_truth.json）"
                        if not truth_map[code_norm]
                        else f"引用标准 {code_norm}-{yr} 与真值库现行年份 {truth_map[code_norm]} 不符"
                    )
                    add_finding("P0", "国标年份真值异常", fname, ln, msg_std, line)

            # Industry pack context-aware high-risk terms (evaluate against full line so leading 严禁/原系统 isn't truncated)
            if pack_cfg:
                for item in pack_cfg.get("context_risk_terms", []):
                    term = item["term"]
                    if term.lower() in line.lower():
                        allow_rgx = item.get("allowed_context_regex", "")
                        if allow_rgx and re.search(allow_rgx, line, flags=re.IGNORECASE):
                            continue
                        add_finding(
                            item.get("severity", "P1"),
                            f"行业高危词({pack_cfg.get('pack_name', 'pack')})",
                            fname,
                            ln,
                            f"「{term}」出现在非替代/非禁止语境：{item.get('reason', '')}",
                            line,
                        )

            # L3 bold-colon bullet tracking
            if BOLD_COLON_BULLET_RE.match(line):
                if consec_bullets == 0:
                    bullet_start = ln
                consec_bullets += 1
            else:
                if consec_bullets > l3_max_bullets:
                    add_finding(
                        "P2",
                        "L3-套娃列表",
                        fname,
                        bullet_start,
                        f"连续 {consec_bullets} 条「**加粗**：」列表项（阈值≤{l3_max_bullets}），建议改为自然段叙事或结构化表格",
                    )
                consec_bullets = 0

        if consec_bullets > l3_max_bullets:
            add_finding(
                "P2",
                "L3-套娃列表",
                fname,
                bullet_start,
                f"连续 {consec_bullets} 条「**加粗**：」列表项（阈值≤{l3_max_bullets}）",
            )

        # 2) L2 Gov-legit terms: density & hollow-paragraph check (NO one-size-fits-all ban!)
        l2_counts: Dict[str, int] = {}
        paras = split_paragraphs_with_lines(prose_lines)
        for term in l2_terms:
            cnt = prose_text.count(term)
            if cnt > 0:
                l2_counts[term] = cnt
                if cnt > l2_max_chap:
                    add_finding(
                        "P2",
                        "L2-政务词超频预警",
                        fname,
                        1,
                        f"合法政务词「{term}」本章出现 {cnt} 次（建议单章≤{l2_max_chap}次，防审美疲劳）",
                    )

        for p_ln, p_txt in paras:
            if count_cjk(p_txt) >= 80:
                all_long_paras.append((fname, p_ln, p_txt, char_ngrams(p_txt, 6)))
            hit_l2 = [t for t in l2_terms if t in p_txt]
            if hit_l2:
                has_digit = bool(re.search(r"\d", p_txt))
                has_acronym = bool(UPPER_ACRONYM_RE.search(p_txt))
                has_anchor = any(a in p_txt for a in tech_anchors)
                has_concrete_flow = ("→" in p_txt or "➔" in p_txt or "《" in p_txt)
                if not (has_digit or has_acronym or has_anchor or has_concrete_flow) and count_cjk(p_txt) >= 30:
                    add_finding(
                        "P2",
                        "L2-空心大词段",
                        fname,
                        p_ln,
                        f"段落含政务词 {hit_l2} 但缺少具体数字、技术组件、流程步骤或项目专名，建议补实机制/指标",
                        p_txt,
                    )

        # 3) Update global SSOT & business anchor counts
        for tok in ssot_exact_hits:
            ssot_exact_hits[tok] += prose_text.count(tok)
        for tok in ssot_sla_hits:
            ssot_sla_hits[tok] += prose_text.count(tok)
        for term in biz_term_hits:
            biz_term_hits[term] += prose_text.count(term)

        charts_per_10k = (total_charts / max(cjk_cnt, 1)) * 10000
        if cjk_cnt >= 3000 and charts_per_10k < min_charts_per_10k:
            add_finding(
                "P2",
                "图表密度偏低",
                fname,
                1,
                f"本章约 {cjk_cnt} 汉字仅配 {total_charts} 张图（{charts_per_10k:.2f} 张/万字，建议≥{min_charts_per_10k}）",
            )

        chapter_stats.append(
            {
                "file": fname,
                "cjk_chars": cjk_cnt,
                "mermaid_charts": mermaid_cnt,
                "image_refs": img_cnt,
                "l2_counts": l2_counts,
            }
        )

    # 4) Global SSOT & Business anchor zero-hit alerts
    for tok, cnt in ssot_exact_hits.items():
        if cnt == 0:
            add_finding("P0", "SSOT口径缺失", "GLOBAL", 0, f"全书未出现必需项目硬口径「{tok}」")
    for tok, cnt in ssot_sla_hits.items():
        if cnt == 0:
            add_finding("P1", "SLA口径缺失", "GLOBAL", 0, f"全书未出现约定 SLA 关键词「{tok}」")
    zero_biz = [t for t, c in biz_term_hits.items() if c == 0]
    if zero_biz:
        add_finding("P1", "业务锚点漏覆盖", "GLOBAL", 0, f"以下项目关键业务锚点全书 0 命中：{', '.join(zero_biz)}")

    # 5) Intra-bid N-gram duplicate paragraph detection
    dup_pairs: List[Dict[str, Any]] = []
    n_paras = len(all_long_paras)
    for i in range(n_paras):
        f1, l1, txt1, g1 = all_long_paras[i]
        if len(g1) < 20:
            continue
        for j in range(i + 1, n_paras):
            f2, l2, txt2, g2 = all_long_paras[j]
            if len(g2) < 20:
                continue
            inter = len(g1 & g2)
            if inter == 0:
                continue
            union = len(g1 | g2)
            sim = inter / union
            if sim >= 0.65:
                dup_pairs.append(
                    {
                        "a": f"{f1}:L{l1}",
                        "b": f"{f2}:L{l2}",
                        "similarity": round(sim, 3),
                        "snippet": txt1[:80],
                    }
                )
                if len(dup_pairs) <= 20:
                    add_finding(
                        "P2",
                        "段落高重复",
                        f1,
                        l1,
                        f"与 {f2}:L{l2} 段落 6-gram 相似度达 {sim:.0%}，建议改用交叉引用防凑字",
                        txt1,
                    )

    # 6) Optional cross-bid similarity check (--compare-dir)
    cross_dups: List[Dict[str, Any]] = []
    if compare_dir and compare_dir.exists():
        hist_files = collect_md_files(compare_dir)
        hist_paras: List[Tuple[str, int, Set[str]]] = []
        for hp in hist_files:
            hlines, _ = strip_code_blocks_keep_lines(hp.read_text(encoding="utf-8", errors="ignore").splitlines())
            for pln, ptxt in split_paragraphs_with_lines(hlines):
                if count_cjk(ptxt) >= 80:
                    hist_paras.append((hp.name, pln, char_ngrams(ptxt, 6)))
        for f1, l1, txt1, g1 in all_long_paras:
            if len(g1) < 20:
                continue
            for hf, hl, hg in hist_paras:
                if len(hg) < 20:
                    continue
                sim = len(g1 & hg) / len(g1 | hg)
                if sim >= 0.70:
                    cross_dups.append({"cur": f"{f1}:L{l1}", "hist": f"{hf}:L{hl}", "similarity": round(sim, 3)})
                    if len(cross_dups) <= 15:
                        add_finding(
                            "P1",
                            "跨标雷同预警",
                            f1,
                            l1,
                            f"与历史标书 {hf}:L{hl} 相似度达 {sim:.0%}，存在电子清标雷同风险",
                            txt1,
                        )

    # 6.5) Optional diagram HTML/SVG source scan (--charts-html-dir)
    charts_html_checked = 0
    if charts_html_dir and charts_html_dir.is_dir():
        html_files = sorted(
            p for p in charts_html_dir.iterdir() if p.is_file() and p.suffix.lower() in {".html", ".svg"}
        )
        charts_html_checked = len(html_files)
        for hp in html_files:
            hname = f"chart:{hp.name}"
            raw_html = hp.read_text(encoding="utf-8", errors="ignore")
            # Strip <style> and <script> blocks before scanning visible text
            body_html = re.sub(r"<(style|script)[^>]*>.*?</\1>", "", raw_html, flags=re.S | re.I)
            for ln, hline in enumerate(body_html.splitlines(), start=1):
                vis = re.sub(r"<[^>]+>", " ", hline).strip()
                if not vis:
                    continue
                for dw in dirty_words:
                    if dw and dw in vis:
                        add_finding("P0", "配图脏词残留", hname, ln, f"配图源码残留历史脏词「{dw}」", vis)
                for dt in domain_forbidden:
                    if dt and dt in vis:
                        add_finding("P0", "配图行业术语禁词", hname, ln, f"配图源码命中行业误用词「{dt}」", vis)
                for _, rgx in risk_regexes:
                    m = rgx.search(vis)
                    if m:
                        add_finding("P0", "配图风控/分值泄露", hname, ln, f"配图源码混入风控或分值词「{m.group(0)}」", vis)
                for _, rgx in internal_regexes:
                    m = rgx.search(vis)
                    if m:
                        add_finding("P0", "配图内部数据泄露", hname, ln, f"配图源码命中内部敏感词「{m.group(0)}」", vis)
                for _, rgx in placeholder_regexes:
                    for m in rgx.finditer(vis):
                        placeholders.append({"file": hname, "line": ln, "token": m.group(0), "snippet": vis[:100]})
                for _, rgx in star_cond_regexes:
                    m = rgx.search(vis)
                    if m:
                        add_finding("P0", "配图附加条件风险", hname, ln, f"配图源码出现疑似附加条件词「{m.group(0)}」", vis)
                if is_blind_bid and bidder_name and bidder_name in vis:
                    add_finding("P0", "配图暗标身份泄露", hname, ln, f"暗标模式配图源码出现投标人名称「{bidder_name}」", vis)
                for m in STD_RE.finditer(vis):
                    code_norm = normalize_std_code(m.group(1))
                    yr = m.group(2)
                    cited_standards[code_norm].add(yr)
                    if code_norm in truth_map and yr not in truth_map[code_norm]:
                        msg_std = (
                            f"配图引用已废止标准 {code_norm}-{yr}，严禁继续引用"
                            if not truth_map[code_norm]
                            else f"配图引用标准 {code_norm}-{yr} 与真值库现行年份 {truth_map[code_norm]} 不符"
                        )
                        add_finding("P0", "配图国标年份异常", hname, ln, msg_std, vis)
                if pack_cfg:
                    for item in pack_cfg.get("context_risk_terms", []):
                        term = item["term"]
                        if term.lower() in vis.lower():
                            allow_rgx = item.get("allowed_context_regex", "")
                            if allow_rgx and re.search(allow_rgx, vis, flags=re.IGNORECASE):
                                continue
                            add_finding(
                                item.get("severity", "P1"),
                                f"配图行业高危词({pack_cfg.get('pack_name', 'pack')})",
                                hname,
                                ln,
                                f"配图出现「{term}」：{item.get('reason', '')}",
                                vis,
                            )

    # 6.6) Pack-driven cross-file consistency rules (zero domain hardcoding in core)
    if pack_cfg and pack_cfg.get("cross_file_consistency_rules"):
        all_md_joined = "\n".join(fp.read_text(encoding="utf-8", errors="ignore") for fp in files)
        all_md_upper = all_md_joined.upper()
        for rule in pack_cfg["cross_file_consistency_rules"]:
            req_terms = rule.get("require_all_terms", [])
            missing_term = rule.get("missing_term", "")
            if req_terms and all(t.upper() in all_md_upper for t in req_terms):
                if missing_term and missing_term.upper() not in all_md_upper:
                    add_finding(
                        rule.get("severity", "P1"),
                        rule.get("category", f"跨文件口径缺漏({pack_cfg.get('pack_name', 'pack')})"),
                        "GLOBAL",
                        0,
                        rule.get("message", f"跨文件缺少必要配套口径「{missing_term}」"),
                    )

    sev_counts = {"P0": 0, "P1": 0, "P2": 0}
    for f in findings:
        sev_counts[f["severity"]] = sev_counts.get(f["severity"], 0) + 1

    return {
        "summary": {
            "files_checked": len(files),
            "charts_html_checked": charts_html_checked,
            "total_cjk_chars": sum(c["cjk_chars"] for c in chapter_stats),
            "total_charts": sum(c["mermaid_charts"] + c["image_refs"] for c in chapter_stats),
            "severity_counts": sev_counts,
            "placeholders_count": len(placeholders),
            "duplicate_paragraph_pairs": len(dup_pairs),
            "cross_bid_duplicates": len(cross_dups),
        },
        "chapter_stats": chapter_stats,
        "cited_standards": {k: sorted(v) for k, v in sorted(cited_standards.items())},
        "biz_anchor_hits": biz_term_hits,
        "placeholders": placeholders,
        "findings": findings,
    }


TABLE_BLOCK_RE = re.compile(r"(?:^\s*\|.*\|\s*$\n?)+", re.M)
SAMPLE_FORM_RE = re.compile(r"^\*\*表\s*\d+-\d+[^*\n]*样表[^*\n]*\*\*", re.M)
BULLET_ITEM_RE = re.compile(r"^\s*(?:[-*+]|\d+\.)\s+", re.M)


def compute_bloat_profile(
    files: List[Path], ssot_cfg: Optional[Dict[str, Any]]
) -> List[Dict[str, Any]]:
    """纯客观篇幅与结构遥测（永不产生 P0/P1/P2 告警，仅供人工奥卡姆剃刀审查参考）。"""
    pts_map: Dict[str, float] = {}
    if ssot_cfg:
        for item in ssot_cfg.get("scoring_index", []):
            cf = str(item.get("chapter_file", "")).strip()
            raw_pt = str(item.get("points", "")).strip()
            if cf and raw_pt:
                try:
                    pts_map[cf] = float(raw_pt)
                except ValueError:
                    pass

    rows: List[Dict[str, Any]] = []
    for fp in files:
        raw = fp.read_text(encoding="utf-8", errors="ignore")
        prose_lines, mermaid_cnt = strip_code_blocks_keep_lines(raw.splitlines())
        prose_text = "\n".join(prose_lines)
        cjk = count_cjk(prose_text)
        tables = len(TABLE_BLOCK_RE.findall(prose_text))
        sample_forms = len(SAMPLE_FORM_RE.findall(prose_text))
        charts = mermaid_cnt + len(IMG_RE.findall(prose_text))
        bullets = len(BULLET_ITEM_RE.findall(prose_text))

        # Standalone prose paragraphs (exclude headings, tables, bullets, blockquotes, captions, images)
        long_200 = 0
        max_para = 0
        for ln in prose_lines:
            s = ln.strip()
            if not s or re.match(r"^(#|\||!\[|[-*+]\s|\d+\.\s|>|---|\*\*表|\*\*图)", s):
                continue
            pc = count_cjk(s)
            if pc > max_para:
                max_para = pc
            if pc > 200:
                long_200 += 1

        pts = pts_map.get(fp.name)
        chars_per_pt = round(cjk / pts) if pts and pts > 0 else None
        rows.append(
            {
                "file": fp.name,
                "cjk_chars": cjk,
                "points": pts,
                "chars_per_point": chars_per_pt,
                "tables": tables,
                "sample_forms": sample_forms,
                "charts": charts,
                "bullets": bullets,
                "long_paras_gt200": long_200,
                "max_para_cjk": max_para,
            }
        )
    return rows


def format_bloat_table_cli(rows: List[Dict[str, Any]]) -> str:
    out = [
        "\n=== 奥卡姆剃刀篇幅与结构遥测仪表盘（纯客观统计，零告警） ===",
        f"{'章节文件':<34} {'汉字':>7} {'分值':>5} {'字/分':>6} {'表(样表)':>9} {'图':>3} {'>200长段':>8} {'最长段':>6} {'列表':>5}",
        "-" * 96,
    ]
    tot_cjk = tot_t = tot_sf = tot_ch = tot_lp = tot_b = 0
    tot_pts = 0.0
    has_pts = False
    for r in rows:
        tot_cjk += r["cjk_chars"]
        tot_t += r["tables"]
        tot_sf += r["sample_forms"]
        tot_ch += r["charts"]
        tot_lp += r["long_paras_gt200"]
        tot_b += r["bullets"]
        if r["points"] is not None:
            tot_pts += r["points"]
            has_pts = True
        pt_s = f"{r['points']:g}" if r["points"] is not None else "-"
        cpp_s = f"{r['chars_per_point']:,}" if r["chars_per_point"] is not None else "-"
        tb_s = f"{r['tables']}({r['sample_forms']})"
        out.append(
            f"{r['file']:<34} {r['cjk_chars']:>7,} {pt_s:>5} {cpp_s:>6} {tb_s:>9} {r['charts']:>3} {r['long_paras_gt200']:>8} {r['max_para_cjk']:>6} {r['bullets']:>5}"
        )
    out.append("-" * 96)
    tot_pt_s = f"{tot_pts:g}" if has_pts else "-"
    tot_cpp_s = f"{round(tot_cjk / tot_pts):,}" if has_pts and tot_pts > 0 else "-"
    out.append(
        f"{'TOTAL':<34} {tot_cjk:>7,} {tot_pt_s:>5} {tot_cpp_s:>6} {f'{tot_t}({tot_sf})':>9} {tot_ch:>3} {tot_lp:>8} {'-':>6} {tot_b:>5}"
    )
    return "\n".join(out)


def render_markdown_report(result: Dict[str, Any]) -> str:
    s = result["summary"]
    sc = s["severity_counts"]
    lines: List[str] = [
        "# 标书确定性质量与合规体检报告（`bid_quality_check`）",
        "",
        "## 一、体检总览",
        "",
        "| 指标 | 统计值 | 说明 |",
        "| :--- | :---: | :--- |",
        f"| 检查文件数 | {s['files_checked']} | Markdown 章节正文 |",
        f"| 总汉字数（不含代码块） | {s['total_cjk_chars']:,} | 估算页数约 {max(1, s['total_cjk_chars'] // 550)}～{max(1, s['total_cjk_chars'] // 420)} 页（含图表） |",
        f"| 图表总数（Mermaid + 图片） | {s['total_charts']} | 建议保持每万字 ≥ 1～2 张 |",
        f"| **P0 阻断项** | **{sc['P0']}** | 废标红线 / 风控泄露 / 历史脏词 / 假国标年份（必须清零） |",
        f"| **P1 重要项** | **{sc['P1']}** | L1 翻译腔 / 行业高危词上下文 / 业务锚点缺漏 / 顶部元信息块 |",
        f"| **P2 优化预警** | **{sc['P2']}** | L2 政务词超频或空心段 / L3 套娃列表 / 段落自重复 |",
        f"| 待补充占位符数量 | {s['placeholders_count']} | 草稿期可转 Word 批注，终稿必须清零 |",
        "",
        "## 二、分章体量与 L2 政务词汇频次统计（不搞一刀切，仅控频预警）",
        "",
        "| 章节文件 | 汉字数 | Mermaid/图片数 | L2 政务词高频项（>0） |",
        "| :--- | :---: | :---: | :--- |",
    ]
    for cs in result["chapter_stats"]:
        l2_str = "、".join(f"{k}×{v}" for k, v in sorted(cs["l2_counts"].items(), key=lambda x: -x[1])[:6]) or "无"
        lines.append(
            f"| `{cs['file']}` | {cs['cjk_chars']:,} | {cs['mermaid_charts']} / {cs['image_refs']} | {l2_str} |"
        )

    lines.extend(["", "## 三、全文引用国标/行标清单（已对照真值库校验）", ""])
    if result["cited_standards"]:
        lines.append("| 标准编号 | 正文引用年份 |")
        lines.append("| :--- | :--- |")
        for code, yrs in result["cited_standards"].items():
            lines.append(f"| `{code}` | {', '.join(yrs)} |")
    else:
        lines.append("_未检出带年份的国标/行标引用。_")

    if result["biz_anchor_hits"]:
        lines.extend(["", "## 四、项目业务锚点覆盖率（防“换客户名无违和感”）", ""])
        lines.append("| 业务锚点词 | 全书命中次数 | 状态 |")
        lines.append("| :--- | :---: | :---: |")
        for term, cnt in result["biz_anchor_hits"].items():
            st = "✅ 已覆盖" if cnt > 0 else "❌ 0 命中"
            lines.append(f"| {term} | {cnt} | {st} |")

    lines.extend(["", "## 五、问题明细清单（按 P0 → P1 → P2 排序）", ""])
    order = {"P0": 0, "P1": 1, "P2": 2}
    sorted_findings = sorted(result["findings"], key=lambda x: (order.get(x["severity"], 9), x["file"], x["line"]))
    if sorted_findings:
        lines.append("| 级别 | 类别 | 位置 | 问题描述 | 摘录 |")
        lines.append("| :---: | :--- | :--- | :--- | :--- |")
        for f in sorted_findings:
            snip = f["snippet"].replace("|", "\\|").replace("\n", " ")
            msg = f["message"].replace("|", "\\|")
            loc = f"`{f['file']}:L{f['line']}`" if f["line"] > 0 else f"`{f['file']}`"
            lines.append(f"| **{f['severity']}** | {f['category']} | {loc} | {msg} | {snip} |")
    else:
        lines.append("✅ 全部确定性体检零告警！")

    if result["placeholders"]:
        lines.extend(["", "## 六、待补充占位符清单（终稿封标前须逐条销号）", ""])
        lines.append("| 位置 | 占位符 | 上下文摘录 |")
        lines.append("| :--- | :--- | :--- |")
        for p in result["placeholders"]:
            snip = p["snippet"].replace("|", "\\|")
            lines.append(f"| `{p['file']}:L{p['line']}` | `{p['token']}` | {snip} |")

    if result.get("bloat_profile"):
        lines.extend(
            [
                "",
                "## 附、奥卡姆剃刀篇幅与结构遥测（`--profile-bloat`，纯观察零告警）",
                "",
                "| 章节文件 | 汉字数 | 评分满分 | 字/分 | 表（样表） | 图数 | >200字长段 | 最长段 | 列表项 |",
                "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
            ]
        )
        for r in result["bloat_profile"]:
            pt_s = f"{r['points']:g}" if r["points"] is not None else "-"
            cpp_s = f"{r['chars_per_point']:,}" if r["chars_per_point"] is not None else "-"
            lines.append(
                f"| `{r['file']}` | {r['cjk_chars']:,} | {pt_s} | {cpp_s} | {r['tables']}（{r['sample_forms']}） | {r['charts']} | {r['long_paras_gt200']} | {r['max_para_cjk']} | {r['bullets']} |"
            )

    return "\n".join(lines) + "\n"


def main() -> int:
    parser = argparse.ArgumentParser(description="标书 9 合 1 确定性质量与合规体检脚本")
    parser.add_argument("--input-dir", required=True, help="标书 Markdown 章节目录或单个 .md 文件")
    parser.add_argument("--ssot-config", default="", help="可选：项目级 project_ssot.json 路径")
    parser.add_argument("--pack", default="none", help="可选行业扩展包名（默认 none 纯通用模式；信创项目传 xinchuang）")
    parser.add_argument("--compare-dir", default="", help="可选：历史标书 MD 目录，用于跨标防串标相似度比对")
    parser.add_argument("--charts-html-dir", default="", help="可选：配图 HTML/SVG 源码目录，同步扫描图内脏词、行业禁词、假国标与暗标泄密")
    parser.add_argument("--out-md", default="", help="输出 Markdown 体检报告路径")
    parser.add_argument("--out-json", default="", help="可选：输出 JSON 结果路径")
    parser.add_argument(
        "--profile-bloat",
        action="store_true",
        help="可选：输出奥卡姆剃刀篇幅与结构遥测仪表盘（纯客观统计，不增加 P0/P1/P2 告警）",
    )
    parser.add_argument("--no-fail", action="store_true", help="即使存在 P0 项也返回退出码 0")
    args = parser.parse_args()

    skill_root = Path(__file__).resolve().parent.parent
    base_rules = load_json(skill_root / "configs" / "base_forbidden_rules.json")
    standards_truth = load_json(skill_root / "configs" / "standards_truth.json")

    pack_cfg = None
    if args.pack and args.pack.lower() != "none":
        pack_path = skill_root / "configs" / "packs" / f"{args.pack}.json"
        if not pack_path.is_file():
            print(f"[ERROR] Industry pack not found: {pack_path}", file=sys.stderr)
            return 1
        pack_cfg = load_json(pack_path)

    ssot_cfg = None
    if args.ssot_config:
        ssot_cfg = load_json(Path(args.ssot_config).expanduser().resolve())

    files = collect_md_files(Path(args.input_dir).expanduser().resolve())
    if not files:
        print(f"[ERROR] No markdown files found in: {args.input_dir}", file=sys.stderr)
        return 1

    cmp_dir = Path(args.compare_dir).expanduser().resolve() if args.compare_dir else None
    charts_html_dir = Path(args.charts_html_dir).expanduser().resolve() if args.charts_html_dir else None
    result = run_audit(files, base_rules, standards_truth, pack_cfg, ssot_cfg, cmp_dir, charts_html_dir)
    if args.profile_bloat:
        result["bloat_profile"] = compute_bloat_profile(files, ssot_cfg)

    md_report = render_markdown_report(result)
    if args.out_md:
        out_md = Path(args.out_md).expanduser().resolve()
        out_md.parent.mkdir(parents=True, exist_ok=True)
        out_md.write_text(md_report, encoding="utf-8")
        print(f"[OK] Markdown report written -> {out_md}")

    if args.out_json:
        out_js = Path(args.out_json).expanduser().resolve()
        out_js.parent.mkdir(parents=True, exist_ok=True)
        out_js.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[OK] JSON report written -> {out_js}")

    s = result["summary"]
    sc = s["severity_counts"]
    print(
        f"[SUMMARY] files={s['files_checked']} chart_html={s.get('charts_html_checked', 0)} "
        f"chars={s['total_cjk_chars']:,} charts={s['total_charts']} "
        f"| P0={sc['P0']} P1={sc['P1']} P2={sc['P2']} placeholders={s['placeholders_count']}"
    )
    if args.profile_bloat and result.get("bloat_profile"):
        print(format_bloat_table_cli(result["bloat_profile"]))

    if sc["P0"] > 0 and not args.no_fail:
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
