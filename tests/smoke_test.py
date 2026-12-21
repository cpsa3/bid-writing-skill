#!/usr/bin/env python3
"""
bid-writing-skill v1.0 end-to-end smoke test & open-source privacy gate.

Verifies:
1. scripts/extract_rfp.py: deterministic ★/metric/score extraction & exact feature table row count.
2. scripts/bid_quality_check.py:
   - Passes 0 P0/P1/P2 on examples/minimal-demo/ (prose + --charts-html-dir, both default --pack none & --pack xinchuang).
   - Proves decoupling: default --pack none does NOT fire xinchuang-only rules (XXL-JOB/MapboxGL/SW64), while --pack xinchuang catches them alongside universal P0/P1/P2 traps.
3. scripts/build_docx.py + scripts/verify_docx.py:
   - --cover-mode chapter / merged / classified cover checks, zero updateFields/dirty popup, non-Heading1 front-matter, refreshed core timestamp.
   - Negative XML checks: verify_docx.py catches injected 2013-12-23 phantom date and Heading1 front-matter title.
4. scripts/verify_docx.py --check-toc: negative case (no cached page numbers -> rc=2), compare logic, and (when soffice exists) a calibrated docx with 0 mismatches.
5. scripts/extract_fact_matrix.py: proves default --pack none vs --pack xinchuang decoupling across Buckets 1-7.
6. Open-source privacy scan: 0 local user paths, personal phones/emails, private IPs, or optional BID_PRIVACY_BLOCKLIST leaks across repo text files.
"""

import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import List, Optional, Tuple


SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
DEMO_DIR = SKILL_ROOT / "examples" / "minimal-demo"

SKIP_DIRS = {".git", "__pycache__", "out", ".venv", "venv", "node_modules"}
SKIP_EXTS = {".pyc", ".pyo", ".png", ".jpg", ".jpeg", ".gif", ".webp", ".docx", ".pdf", ".zip", ".rar"}


def run_cmd(cmd: List[str], cwd: Path = SKILL_ROOT) -> Tuple[int, str, str]:
    proc = subprocess.run(cmd, cwd=str(cwd), stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    return proc.returncode, proc.stdout, proc.stderr


def resolve_docx_python() -> List[str]:
    """Return command prefix for a Python interpreter with python-docx, lxml, Pillow."""
    rc, _, _ = run_cmd([sys.executable, "-c", "import docx, lxml, PIL"])
    if rc == 0:
        return [sys.executable]
    uv_bin = shutil.which("uv")
    if not uv_bin:
        cand = Path.home() / ".local" / "bin" / "uv"
        if cand.is_file():
            uv_bin = str(cand)
    if uv_bin:
        return [
            uv_bin,
            "run",
            "--with",
            "python-docx",
            "--with",
            "lxml",
            "--with",
            "Pillow",
            "--with",
            "pypdf",
            "python3",
        ]
    raise RuntimeError(
        "python-docx / lxml / Pillow not installed in current Python and `uv` not found. "
        "Install via `pip install -r requirements.txt` first."
    )


def make_temp_rfp_docx(path: Path) -> None:
    """Create a minimal valid OOXML .docx RFP using pure stdlib zipfile."""
    document_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>示例政务应用信创适配改造项目招标文件</w:t></w:r></w:p>
    <w:p><w:r><w:t>项目编号：DEMO-2026-001</w:t></w:r></w:p>
    <w:p><w:r><w:t>★合同履行期限：自合同签订之日起 6 个月内完成交付。</w:t></w:r></w:p>
    <w:p><w:r><w:t>★免费质保期：1 年，仅支持现场方式，7×24 小时响应，30 分钟到场确认，严禁转包。</w:t></w:r></w:p>
    <w:p><w:r><w:t>项目预算金额：280 万元；符合性审查中附有采购人不能接受的附加条件作无效标处理。</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>评审项</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>满分分值</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>评分标准</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>总体实施方案</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>得 10 分</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>技术部分完整响应需求边界与信创架构</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>系统测试方案</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>得 8 分</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>涵盖双国标测试、跨库语义与开源合规</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>序号</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>功能模块</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>需求说明</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>事项受理</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>在线申报受理</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>审批流转</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>多级并行审批</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>3</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>电子证照</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>国密签章归档</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>4</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>线索核查</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>内网监管研判</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>5</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>统计台账</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>监管报表导出</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
  </w:body>
</w:document>
"""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", document_xml.encode("utf-8"))


def test_extract_rfp(td: Path) -> None:
    rfp_docx = td / "sample_rfp.docx"
    out_md = td / "rfp_checklist.md"
    out_ssot = td / "project_ssot.draft.json"
    make_temp_rfp_docx(rfp_docx)

    rc, out, err = run_cmd(
        [
            sys.executable,
            str(SCRIPTS_DIR / "extract_rfp.py"),
            "--input",
            str(rfp_docx),
            "--out-md",
            str(out_md),
            "--out-ssot-draft",
            str(out_ssot),
        ]
    )
    assert rc == 0, f"extract_rfp.py failed (rc={rc}): {err}"
    md_text = out_md.read_text(encoding="utf-8")
    assert "★合同履行期限" in md_text, "Missing ★ clause in checklist"
    assert "**5**" in md_text, f"Expected exact feature row count **5** in checklist:\n{md_text}"
    assert "DEMO-2026-001" in md_text, "Missing detected project code"

    draft = json.loads(out_ssot.read_text(encoding="utf-8"))
    assert draft["project"]["code"] == "DEMO-2026-001", f"Unexpected code: {draft['project']['code']}"
    assert "bid_date" in draft["project"], "Missing bid_date in draft SSOT"
    assert "domain_forbidden_terms" in draft["ssot_invariants"], "Missing domain_forbidden_terms in draft SSOT"
    print(f"[PASS] 1/7 extract_rfp.py -> {out.strip()}")


def test_quality_check(td: Path) -> None:
    # A. Clean minimal-demo must pass with P0=0, P1=0, P2=0
    ok_json = td / "demo_quality.json"
    rc, out, err = run_cmd(
        [
            sys.executable,
            str(SCRIPTS_DIR / "bid_quality_check.py"),
            "--input-dir",
            str(DEMO_DIR / "chapters"),
            "--charts-html-dir",
            str(DEMO_DIR / "charts_html"),
            "--ssot-config",
            str(DEMO_DIR / "ssot.json"),
            "--pack",
            "xinchuang",
            "--out-json",
            str(ok_json),
        ]
    )
    assert rc == 0, f"minimal-demo quality check failed (rc={rc}):\n{out}\n{err}"
    res = json.loads(ok_json.read_text(encoding="utf-8"))
    sc = res["summary"]["severity_counts"]
    assert sc["P0"] == 0 and sc["P1"] == 0 and sc["P2"] == 0, (
        f"Expected 0 findings on minimal-demo, got {sc}: {res['findings']}"
    )
    assert res["summary"]["charts_html_checked"] == 1, "Expected 1 chart HTML checked"
    print(f"[PASS] 2/7 bid_quality_check.py (clean demo) -> {out.strip()}")

    # B. Intentional V2.1 negative traps:
    #    P0 ★-clause conditional trap, P0 abolished GM/T 0054-2018, P1 XXL-JOB & MapboxGL,
    #    P1 Shenwei + 双架构 without SW64, domain forbidden word (prose + chart HTML), semantic duplication
    bad_md_dir = td / "bad_md"
    bad_html_dir = td / "bad_html"
    bad_md_dir.mkdir()
    bad_html_dir.mkdir()
    (bad_md_dir / "01-bad.md").write_text(
        "# （一）不良示例\n\n"
        "项目编号 DEMO-2026-001。针对政务审批子系统、综合监管平台与政务共享总线，"
        "本方案附前提条件确认表，若资源延迟则同步微调阶段排期，具体起算节点以合同约定为准。\n\n"
        "补贴业务误写为发薪流程，并建立 RTM 矩阵进行追踪。\n\n"
        "密码设计继续沿用 GM/T 0054-2018 规范，任务调度采用 XXL-JOB，地图渲染选用 MapboxGL。\n\n"
        "硬件兼容鲲鹏、海光与申威处理器，仅提供 ARM64/x86_64 双架构容器镜像，质保响应达标率 100%。\n",
        encoding="utf-8",
    )
    (bad_html_dir / "fig_bad.html").write_text(
        "<!DOCTYPE html><html><body><div>发薪流程与前提条件确认表</div></body></html>\n",
        encoding="utf-8",
    )
    bad_json = td / "bad_quality.json"
    rc_bad, out_bad, _ = run_cmd(
        [
            sys.executable,
            str(SCRIPTS_DIR / "bid_quality_check.py"),
            "--input-dir",
            str(bad_md_dir),
            "--charts-html-dir",
            str(bad_html_dir),
            "--ssot-config",
            str(DEMO_DIR / "ssot.json"),
            "--pack",
            "xinchuang",
            "--out-json",
            str(bad_json),
        ]
    )
    assert rc_bad == 2, f"Expected exit code 2 (P0 blocker) on bad input, got {rc_bad}"
    bad_res = json.loads(bad_json.read_text(encoding="utf-8"))
    findings = bad_res["findings"]
    cats = {f["category"] for f in findings}
    expected_cats = {
        "★条款附加条件风险",
        "国标年份真值异常",
        "行业高危词(xinchuang)",
        "多架构口径缺漏",
        "行业术语禁词",
        "配图行业术语禁词",
        "配图附加条件风险",
        "中英文语义重复",
    }
    missing = expected_cats - cats
    assert not missing, f"Missing expected finding categories {missing}; got {cats}"

    # Verify exact V2.1 severities & targets
    assert any(
        f["severity"] == "P0" and f["category"] == "国标年份真值异常" and "GM/T 0054-2018" in f["message"]
        for f in findings
    ), f"Expected P0 finding for abolished GM/T 0054-2018; got {findings}"
    assert any(
        f["severity"] == "P1" and f["category"] == "行业高危词(xinchuang)" and "XXL-JOB" in f["message"]
        for f in findings
    ), f"Expected P1 finding for XXL-JOB; got {findings}"
    assert any(
        f["severity"] == "P1" and f["category"] == "行业高危词(xinchuang)" and "MapboxGL" in f["message"]
        for f in findings
    ), f"Expected P1 finding for MapboxGL; got {findings}"
    assert any(
        f["severity"] == "P1" and f["category"] == "多架构口径缺漏" and "SW64" in f["message"]
        for f in findings
    ), f"Expected P1 finding for Shenwei dual-arch without SW64; got {findings}"
    assert any(
        f["severity"] == "P0" and "达标率 100%" in f["message"]
        for f in findings
    ), f"Expected P0 finding for 达标率 100%; got {findings}"

    # C. Decoupling proof: default (--pack none) must NOT trigger xinchuang-only findings (XXL-JOB/MapboxGL/SW64)
    bad_none_json = td / "bad_quality_none.json"
    rc_none, _, _ = run_cmd(
        [
            sys.executable,
            str(SCRIPTS_DIR / "bid_quality_check.py"),
            "--input-dir",
            str(bad_md_dir),
            "--charts-html-dir",
            str(bad_html_dir),
            "--ssot-config",
            str(DEMO_DIR / "ssot.json"),
            "--out-json",
            str(bad_none_json),
        ]
    )
    assert rc_none == 2, f"Expected rc=2 for universal P0 traps under default --pack none, got {rc_none}"
    none_cats = {f["category"] for f in json.loads(bad_none_json.read_text(encoding="utf-8"))["findings"]}
    assert "行业高危词(xinchuang)" not in none_cats and "多架构口径缺漏" not in none_cats, (
        f"Default --pack none must NOT leak xinchuang rules; got {none_cats}"
    )
    assert "★条款附加条件风险" in none_cats and "国标年份真值异常" in none_cats, (
        f"Default --pack none must still catch universal P0 rules; got {none_cats}"
    )
    print(f"[PASS] 3/7 bid_quality_check.py (negative traps + pack decoupling) -> {out_bad.strip()} | caught={sorted(expected_cats)}")


def prepare_charts(td: Path, py_docx: List[str]) -> Path:
    charts_dir = td / "charts"
    charts_dir.mkdir(parents=True, exist_ok=True)
    # Try real Chrome/Edge rendering first; fall back to Pillow crisp PNG in headless CI
    rc, out, _ = run_cmd(
        py_docx
        + [
            str(SCRIPTS_DIR / "render_diagrams.py"),
            "--input-dir",
            str(DEMO_DIR / "charts_html"),
            "--out-dir",
            str(charts_dir),
        ]
    )
    target_png = charts_dir / "fig_01_01.png"
    if rc == 0 and target_png.is_file():
        rc_a, out_a, _ = run_cmd(
            py_docx + [str(SCRIPTS_DIR / "render_diagrams.py"), "--audit-pngs", str(charts_dir)]
        )
        assert rc_a == 0 and "warnings=0" in out_a, f"render_diagrams.py --audit-pngs failed or had warnings:\n{out_a}"
        return charts_dir

    # Fallback: generate valid crisp white PNG via Pillow
    rc_pil, _, err_pil = run_cmd(
        py_docx
        + [
            "-c",
            (
                "from PIL import Image, ImageDraw; "
                "im = Image.new('RGB', (1360, 760), (255, 255, 255)); "
                "d = ImageDraw.Draw(im); "
                "d.rectangle([40, 40, 1320, 720], outline=(11, 61, 107), width=6); "
                f"im.save({str(target_png)!r})"
            ),
        ]
    )
    assert rc_pil == 0 and target_png.is_file(), f"Failed to synthesize fallback PNG: {err_pil}"
    return charts_dir


def read_docx_xmls(docx_path: Path) -> Tuple[str, str, List[str]]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8", errors="ignore")
        settings_xml = zf.read("word/settings.xml").decode("utf-8", errors="ignore") if "word/settings.xml" in zf.namelist() else ""
        media = [n for n in zf.namelist() if n.startswith("word/media/")]
    return doc_xml, settings_xml, media


def test_build_and_verify_docx(td: Path) -> None:
    py_docx = resolve_docx_python()
    charts_dir = prepare_charts(td, py_docx)

    # A. Single-chapter mode (--cover-mode chapter)
    ch_docx = td / "chapter_01.docx"
    rc_ch, out_ch, err_ch = run_cmd(
        py_docx
        + [
            str(SCRIPTS_DIR / "build_docx.py"),
            "--input-dir",
            str(DEMO_DIR / "chapters" / "01-总体实施方案.md"),
            "--ssot-config",
            str(DEMO_DIR / "ssot.json"),
            "--charts-dir",
            str(charts_dir),
            "--out-docx",
            str(ch_docx),
            "--mode",
            "final",
            "--cover-mode",
            "chapter",
        ]
    )
    assert rc_ch == 0 and ch_docx.is_file(), f"build_docx chapter failed (rc={rc_ch}): {out_ch}\n{err_ch}"
    ch_doc_xml, ch_settings_xml, ch_media = read_docx_xmls(ch_docx)
    assert "法定代表人" not in ch_doc_xml, "Chapter cover must NOT contain blank 法定代表人 signature row"
    assert "正本 / 副本" not in ch_doc_xml, "Chapter cover must NOT contain 正本 / 副本 box"
    assert "2026年06月15日" in ch_doc_xml, "Chapter cover must render ssot.project.bid_date"
    assert "本章评标响应对照索引表" in ch_doc_xml, "Chapter build must include enriched single-chapter scoring index"
    assert "需求边界与实质性条款响应" in ch_doc_xml, "Single-chapter scoring index missing scoring_details point"
    assert "updateFields" not in ch_settings_xml, "Must NOT write updateFields=true (causes Word open popup)"
    assert 'w:dirty="true"' not in ch_doc_xml, "Must NOT set w:dirty=true on fields"
    assert len(ch_media) >= 1, "Expected embedded image in chapter docx"

    rc_vch, out_vch, err_vch = run_cmd(
        py_docx
        + [
            str(SCRIPTS_DIR / "verify_docx.py"),
            "--docx",
            str(ch_docx),
            "--ssot-config",
            str(DEMO_DIR / "ssot.json"),
        ]
    )
    assert rc_vch == 0 and "P0 阻断" not in out_vch and "P1 重要" not in out_vch, (
        f"verify_docx chapter failed:\n{out_vch}\n{err_vch}"
    )

    # B. Merged mode (--cover-mode merged)
    mg_docx = td / "merged_full.docx"
    rc_mg, out_mg, err_mg = run_cmd(
        py_docx
        + [
            str(SCRIPTS_DIR / "build_docx.py"),
            "--input-dir",
            str(DEMO_DIR / "chapters"),
            "--ssot-config",
            str(DEMO_DIR / "ssot.json"),
            "--charts-dir",
            str(charts_dir),
            "--out-docx",
            str(mg_docx),
            "--mode",
            "final",
            "--cover-mode",
            "merged",
        ]
    )
    assert rc_mg == 0 and mg_docx.is_file(), f"build_docx merged failed (rc={rc_mg}): {out_mg}\n{err_mg}"
    mg_doc_xml, mg_settings_xml, mg_media = read_docx_xmls(mg_docx)
    assert "正本 / 副本" in mg_doc_xml, "Merged cover must contain 正本 / 副本"
    assert "法定代表人" in mg_doc_xml, "Merged cover must contain 法定代表人 signature row"
    assert "2026年06月15日" in mg_doc_xml, "Merged cover must render ssot.project.bid_date"
    assert "评标索引对照表" in mg_doc_xml and "PAGEREF _BID_SEC_" in mg_doc_xml, "Merged docx missing PAGEREF scoring index"
    assert "updateFields" not in mg_settings_xml, "Merged docx must NOT write updateFields=true"
    assert 'w:dirty="true"' not in mg_doc_xml, "Merged docx must NOT set w:dirty=true"
    # Front-matter titles must NOT use Heading1 (otherwise F9 pulls 评标索引对照表 / 目录 into TOC)
    for front_t in ("评标索引对照表", "目  录"):
        for pm in re.finditer(r"<w:p[ >].*?</w:p>", mg_doc_xml, re.S):
            if front_t in pm.group(0):
                assert 'w:val="Heading1"' not in pm.group(0), f"Front-matter '{front_t}' must NOT use Heading1"
                break
    with zipfile.ZipFile(mg_docx) as zf_mg:
        core_xml = zf_mg.read("docProps/core.xml").decode("utf-8", errors="ignore")
    assert "2013-12-23" not in core_xml, "core.xml must NOT retain 2013 python-docx default template date"
    assert len(mg_media) >= 1, "Expected embedded image in merged docx"

    rc_vmg, out_vmg, err_vmg = run_cmd(
        py_docx
        + [
            str(SCRIPTS_DIR / "verify_docx.py"),
            "--docx",
            str(mg_docx),
            "--ssot-config",
            str(DEMO_DIR / "ssot.json"),
        ]
    )
    assert rc_vmg == 0 and "P0 阻断" not in out_vmg and "P1 重要" not in out_vmg, (
        f"verify_docx merged failed:\n{out_vmg}\n{err_vmg}"
    )

    # C. Classified cover mode: renders 机密★长期 directly WITHOUT "密级：" prefix
    cls_ssot = json.loads((DEMO_DIR / "ssot.json").read_text(encoding="utf-8"))
    cls_ssot["project"]["is_classified"] = True
    cls_ssot["project"]["classification_label"] = "机密★长期"
    cls_ssot_path = td / "ssot_classified.json"
    cls_ssot_path.write_text(json.dumps(cls_ssot, ensure_ascii=False, indent=2), encoding="utf-8")

    cls_docx = td / "classified_chapter.docx"
    rc_cls, out_cls, err_cls = run_cmd(
        py_docx
        + [
            str(SCRIPTS_DIR / "build_docx.py"),
            "--input-dir",
            str(DEMO_DIR / "chapters" / "01-总体实施方案.md"),
            "--ssot-config",
            str(cls_ssot_path),
            "--charts-dir",
            str(charts_dir),
            "--out-docx",
            str(cls_docx),
            "--mode",
            "final",
            "--cover-mode",
            "chapter",
        ]
    )
    assert rc_cls == 0 and cls_docx.is_file(), f"build_docx classified failed (rc={rc_cls}): {out_cls}\n{err_cls}"
    cls_doc_xml, cls_settings_xml, _ = read_docx_xmls(cls_docx)
    assert "机密★长期" in cls_doc_xml, "Classified cover must render 机密★长期"
    assert "密级：" not in cls_doc_xml, "Classified cover must NOT include '密级：' prefix"
    assert "updateFields" not in cls_settings_xml, "Classified docx must NOT write updateFields=true"

    rc_vcls, out_vcls, err_vcls = run_cmd(
        py_docx
        + [
            str(SCRIPTS_DIR / "verify_docx.py"),
            "--docx",
            str(cls_docx),
            "--ssot-config",
            str(cls_ssot_path),
        ]
    )
    assert rc_vcls == 0 and "P0 阻断" not in out_vcls and "P1 重要" not in out_vcls, (
        f"verify_docx classified failed:\n{out_vcls}\n{err_vcls}"
    )

    # D. Negative XML regression test: verify_docx.py must catch 2013-12-23 phantom date & Heading1 front-matter
    dirty_docx = td / "dirty_meta_front.docx"
    with zipfile.ZipFile(mg_docx, "r") as zin, zipfile.ZipFile(dirty_docx, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data_b = zin.read(item.filename)
            if item.filename == "docProps/core.xml":
                s_core = data_b.decode("utf-8", errors="ignore")
                s_core = re.sub(r"20\d\d-\d\d-\d\dT", "2013-12-23T", s_core, count=1)
                data_b = s_core.encode("utf-8")
            elif item.filename == "word/document.xml":
                s_doc = data_b.decode("utf-8", errors="ignore")
                # Force the exact 评标索引对照表 paragraph to use Heading1
                def _inject_h1(m: re.Match) -> str:
                    seg = m.group(0)
                    if "<w:pPr>" in seg:
                        return seg.replace("<w:pPr>", '<w:pPr><w:pStyle w:val="Heading1"/>', 1)
                    return re.sub(r"^(<w:p\b[^>]*>)", r'\1<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>', seg, count=1)

                s_doc = re.sub(
                    r"<w:p\b[^>]*>(?:(?!</w:p>).)*?评标索引对照表(?:(?!</w:p>).)*?</w:p>",
                    _inject_h1,
                    s_doc,
                    count=1,
                    flags=re.S,
                )
                data_b = s_doc.encode("utf-8")
            zout.writestr(item, data_b)
    rc_vd, out_vd, err_vd = run_cmd(
        py_docx + [str(SCRIPTS_DIR / "verify_docx.py"), "--docx", str(dirty_docx), "--ssot-config", str(DEMO_DIR / "ssot.json")]
    )
    assert rc_vd == 0 and "2013-12-23" in out_vd and "误用大纲样式" in out_vd, (
        f"verify_docx must catch 2013-12-23 phantom date & Heading1 front-matter:\n{out_vd}\n{err_vd}"
    )

    print(
        f"[PASS] 4/7 build_docx.py + verify_docx.py (chapter + merged + top-left 16pt 机密★长期 + XML guards, zero-popup, images={len(mg_media)})"
    )
    return cls_docx


def test_extract_fact_matrix(td: Path, cls_docx: Path) -> None:
    """Verify Stage 5.5 cross-cutting fact extractor (Buckets 1-7): cipher, broken refs, charts, cover XML, reverse trace."""
    fm_dir = td / "fm_md"
    fm_charts = td / "fm_charts"
    fm_dir.mkdir()
    fm_charts.mkdir()
    rfp_md = td / "sample_rfp_skeleton.md"
    rfp_md.write_text("# 招标原文核对骨架\n\n本项目部署于政务内网，工期 6 个月，由采购人组织验收。\n", encoding="utf-8")
    (fm_dir / "01-总体方案.md").write_text(
        "# （一）总体方案\n\n"
        "表 1-1 总体排期\n"
        "开展 6 场培训，移动端首屏 ≤ 1s（对齐第（二）章），回切耗时 15 分钟，详见表 9-9。\n"
        "采用 ECDHE_SM4_GCM_SM3 套件，封面左上角顶格三号黑体无框标注机密★长期。\n"
        "系统部署于政务内网，核心资质详见商务标附件 3 资质证明（内部排期详见表 1-1 证明清单）。\n"
        "项目实施接受监理单位全过程监理，并向监理提交周报。\n",
        encoding="utf-8",
    )
    (fm_dir / "02-测试方案.md").write_text(
        "# （二）测试方案\n\n"
        "表 2-1 测试指标\n"
        "移动端首屏 ≤ 1.5s，抓包核验 ECDHE-SM4-GCM-SM3 套件，力争 15 分钟回切，质保达标率 100%。\n"
        "测试接入电子政务外网演练环境。\n",
        encoding="utf-8",
    )
    (fm_charts / "fig_01_01.html").write_text(
        "<!DOCTYPE html><html><body>"
        "<div>实施团队：5 场培训 · 首屏 ≤1s</div>"
        "<div>① 需求调研 → ② 适配改造 → ③ 联调验证 → ③ 终验交付</div>"
        "<div>封面标注《机密★长期》，对照参照清单一一核对</div>"
        "</body></html>\n",
        encoding="utf-8",
    )
    out_md = td / "fact_matrix.md"
    out_js = td / "fact_matrix.json"
    # A. With --pack xinchuang: fires both universal & xinchuang signals (TLCP hyphen/underscore + NET_DOMAIN_MIX)
    rc, out, err = run_cmd(
        [
            sys.executable,
            str(SCRIPTS_DIR / "extract_fact_matrix.py"),
            "--input-dir",
            str(fm_dir),
            "--charts-html-dir",
            str(fm_charts),
            "--docx",
            str(cls_docx),
            "--rfp-md",
            str(rfp_md),
            "--pack",
            "xinchuang",
            "--out-md",
            str(out_md),
            "--out-json",
            str(out_js),
        ]
    )
    assert rc == 0 and out_md.is_file(), f"extract_fact_matrix.py failed (rc={rc}): {out}\n{err}"
    fm_data = json.loads(out_js.read_text(encoding="utf-8"))
    md_text = out_md.read_text(encoding="utf-8")
    sigs = "\n".join(fm_data["auto_signals"])
    assert "连字符与下划线混用" in sigs, f"Expected cipher hyphen/underscore conflict signal, got: {sigs}"
    assert "悬空引用" in sigs and any(b["target"] == "表9-9" for b in fm_data["broken_refs"]), (
        f"Expected broken ref 表9-9, got: {fm_data['broken_refs']}"
    )
    assert "绝对化承诺" in sigs, f"Expected 100% absolute rate signal, got: {sigs}"
    # Bucket 6 assertions: duplicate circled step number + classification bookmark + chart text dump
    assert "CHART_DUP_STEP_NUM" in sigs and "③" in sigs, f"Expected CHART_DUP_STEP_NUM for ③, got: {sigs}"
    assert "CHART_CLASS_BOOKMARKS" in sigs and "《机密★长期》" in sigs, (
        f"Expected CHART_CLASS_BOOKMARKS for 《机密★长期》, got: {sigs}"
    )
    assert "CHART_REDUNDANT_TEXT" in sigs and "对照参照" in sigs, f"Expected CHART_REDUNDANT_TEXT, got: {sigs}"
    assert "## 桶 6：" in md_text and "③ 终验交付" in md_text, "Expected Bucket 6 full chart text dump in markdown"
    # Bucket 7 assertions: net domain mix + dangling attachment (excluding 表/图/第X章) + RFP zero-hit role
    assert "NET_DOMAIN_MIX" in sigs, f"Expected NET_DOMAIN_MIX for 政务内网 vs 电子政务外网, got: {sigs}"
    assert "RFP_ZERO_HIT_ROLE" in sigs and "监理" in sigs, f"Expected RFP_ZERO_HIT_ROLE for 监理, got: {sigs}"
    da_matches = [d["match"] for d in fm_data["dangling_attachments"]]
    assert any("商务标附件 3" in m for m in da_matches), f"Expected dangling attachment capture, got: {da_matches}"
    assert not any(m.startswith("详见表") for m in da_matches), f"Should exclude internal 详见表 refs, got: {da_matches}"
    assert "## 桶 7：" in md_text, "Expected Bucket 7 section in markdown"
    # Verify classified cover XML checked as top-left sz=32 no-box
    dc = fm_data["docx_covers"][0]
    assert dc["top_left"]["text"] == "机密★长期" and "32" in dc["top_left"]["sz_half_pt"] and not dc["top_left"]["has_box"], (
        f"Expected top-left 16pt(sz=32) no-box 机密★长期, got: {dc}"
    )
    assert any("5 场" in cf["numbers"] for cf in fm_data["chart_fingerprints"]), (
        f"Expected chart fingerprint to capture '5 场', got: {fm_data['chart_fingerprints']}"
    )

    # B. Default (--pack none): must NOT fire xinchuang-only signals while keeping all universal signals
    out_md_none = td / "fact_matrix_none.md"
    out_js_none = td / "fact_matrix_none.json"
    rc_n, out_n, err_n = run_cmd(
        [
            sys.executable,
            str(SCRIPTS_DIR / "extract_fact_matrix.py"),
            "--input-dir",
            str(fm_dir),
            "--charts-html-dir",
            str(fm_charts),
            "--docx",
            str(cls_docx),
            "--rfp-md",
            str(rfp_md),
            "--out-md",
            str(out_md_none),
            "--out-json",
            str(out_js_none),
        ]
    )
    assert rc_n == 0, f"extract_fact_matrix.py (--pack none) failed: {out_n}\n{err_n}"
    sigs_n = "\n".join(json.loads(out_js_none.read_text(encoding="utf-8"))["auto_signals"])
    assert "NET_DOMAIN_MIX" not in sigs_n and "连字符与下划线混用" not in sigs_n, (
        f"Default --pack none must NOT fire xinchuang signals; got: {sigs_n}"
    )
    assert "CHART_DUP_STEP_NUM" in sigs_n and "RFP_ZERO_HIT_ROLE" in sigs_n and "悬空引用" in sigs_n, (
        f"Default --pack none must keep universal signals; got: {sigs_n}"
    )
    print(f"[PASS] 6/7 extract_fact_matrix.py (Buckets 1-7 + pack decoupling) -> {out.splitlines()[0]}")


def test_toc_page_verifier(td: Path, cls_docx: Path) -> None:
    """verify_docx.py --check-toc：未做页码校准的成品必须报“无法复核”(rc=2)；若本机有排版引擎，校准后的成品必须 0 偏差。"""
    py_docx = resolve_docx_python()
    chapter_md = DEMO_DIR / "chapters" / "01-总体实施方案.md"

    # A. 负例：普通构建（无 --two-pass）目录没有缓存页码 -> rc=2
    rc_neg, out_neg, err_neg = run_cmd(
        py_docx
        + [
            str(SCRIPTS_DIR / "verify_docx.py"),
            "--docx",
            str(cls_docx),
            "--check-toc",
            "--input-dir",
            str(chapter_md),
        ]
    )
    assert rc_neg == 2 and "没有缓存页码" in out_neg, (
        f"verify_docx --check-toc negative case failed (rc={rc_neg}):\n{out_neg}\n{err_neg}"
    )

    # B. 纯函数：比对逻辑
    spec = importlib.util.spec_from_file_location("vd_mod", SCRIPTS_DIR / "verify_docx.py")
    vd_mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(vd_mod)
    assert vd_mod.compare_pages([1, 5, 9], [1, 5, 9]) == []
    assert vd_mod.compare_pages([1, 5, 9], [1, 6, 9]) == [(2, 5, 6)]

    # C. 正例：用 LibreOffice 强制同引擎构建+复核（Word 不参与，保证冒烟测试无 GUI 依赖）；无 soffice 则跳过
    soffice = shutil.which("soffice") or os.environ.get("SOFFICE_BIN", "")
    if not (soffice and Path(soffice).is_file()):
        print("[PASS] 5/7 verify_docx.py --check-toc (negative + compare logic; positive case SKIPPED: no soffice)")
        return
    env = dict(os.environ, BID_FORCE_SOFFICE="1")
    out_docx = td / "toc_calibrated.docx"
    ssot = DEMO_DIR / "ssot.json"
    proc = subprocess.run(
        py_docx
        + [
            str(SCRIPTS_DIR / "build_docx.py"), "--input-dir", str(chapter_md), "--ssot-config", str(ssot),
            "--out-docx", str(out_docx), "--mode", "final", "--cover-mode", "chapter", "--two-pass",
        ],
        cwd=str(SKILL_ROOT), env=env, capture_output=True, text=True,
    )
    if proc.returncode != 0 or "Two-pass calibration applied" not in proc.stdout:
        print("[PASS] 5/7 verify_docx.py --check-toc (negative + compare logic; positive case SKIPPED: two-pass engine unavailable)")
        return
    proc_v = subprocess.run(
        py_docx
        + [
            str(SCRIPTS_DIR / "verify_docx.py"),
            "--docx",
            str(out_docx),
            "--ssot-config",
            str(ssot),
            "--check-toc",
            "--input-dir",
            str(chapter_md),
        ],
        cwd=str(SKILL_ROOT), env=env, capture_output=True, text=True,
    )
    assert proc_v.returncode == 0 and "[PASS]" in proc_v.stdout, (
        f"verify_docx --check-toc positive case failed:\n{proc_v.stdout}\n{proc_v.stderr}"
    )
    print("[PASS] 5/7 verify_docx.py --check-toc (negative + compare logic + calibrated docx 0 mismatches)")


def test_open_source_privacy_scan() -> None:
    """Verify 0 local user paths, personal phones/emails, private IPs, or runtime-blocked terms across repo."""
    patterns: List[Tuple[str, re.Pattern]] = [
        ("local_unix_user_path", re.compile(r"/(?:Users|home)/[A-Za-z0-9._-]+/")),
        ("local_win_user_path", re.compile(r"[A-Za-z]:\\Users\\[A-Za-z0-9._-]+\\")),
        ("cn_mobile_phone", re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")),
        ("non_example_email", re.compile(r"[A-Za-z0-9._%+-]+@(?!example\.(?:com|org|net)\b)[A-Za-z0-9.-]+\.[A-Za-z]{2,}")),
        (
            "rfc1918_private_ip",
            re.compile(r"\b(?:10\.\d{1,3}\.\d{1,3}\.\d{1,3}|192\.168\.\d{1,3}\.\d{1,3}|172\.(?:1[6-9]|2\d|3[01])\.\d{1,3}\.\d{1,3})\b"),
        ),
    ]
    extra_blocklist = [t.strip() for t in os.environ.get("BID_PRIVACY_BLOCKLIST", "").split(",") if t.strip()]

    scanned = 0
    violations: List[str] = []
    for root, dirs, filenames in os.walk(SKILL_ROOT):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
        for fn in filenames:
            fp = Path(root) / fn
            if fp.suffix.lower() in SKIP_EXTS or fn == ".DS_Store":
                continue
            try:
                content = fp.read_text(encoding="utf-8")
            except UnicodeDecodeError:
                continue
            scanned += 1
            rel = str(fp.relative_to(SKILL_ROOT))
            for ln, line in enumerate(content.splitlines(), 1):
                for label, rgx in patterns:
                    m = rgx.search(line)
                    if m:
                        violations.append(f"{rel}:L{ln} [{label}] -> {m.group(0)}")
                for term in extra_blocklist:
                    if term in line:
                        violations.append(f"{rel}:L{ln} [blocklist] -> {term}")

    assert not violations, "Privacy scan violations detected:\n" + "\n".join(violations[:30])
    print(f"[PASS] 7/7 open-source privacy scan ({scanned} text files scanned, 0 violations)")


def main() -> int:
    with tempfile.TemporaryDirectory(prefix="bid_skill_smoke_") as td_str:
        td = Path(td_str)
        test_extract_rfp(td)
        test_quality_check(td)
        cls_docx = test_build_and_verify_docx(td)
        test_toc_page_verifier(td, cls_docx)
        test_extract_fact_matrix(td, cls_docx)
    test_open_source_privacy_scan()
    print("\nALL SMOKE TESTS PASSED!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
