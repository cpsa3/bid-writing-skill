#!/usr/bin/env python3
"""
bid-writing-skill: 目录页码独立复核（verify_toc_pages.py）

解决的问题：`build_docx.py --two-pass` 把目录页码写成缓存值，但缓存值是否和 Word 真实排版一致，
此前没有任何独立检查。本脚本把成品 .docx 重新导出一次 PDF（优先调用本机 Microsoft Word），
再和 .docx 里缓存的目录页码逐条比对，页码不一致就报错。

用法：
  python3 scripts/verify_toc_pages.py --docx <成品.docx> --input-dir <正文目录或单个.md>
  python3 scripts/verify_toc_pages.py --docx <成品.docx> --input-dir <正文目录> --require-word

退出码：0 全部一致 / 1 存在页码偏差 / 2 无法复核（目录无缓存页码、导出失败，或 --require-word 但本机没有 Word）

说明：
- 本脚本复用 build_docx.py 的导出与取页函数，因此取页口径与构建时完全一致。
- 若只能用 LibreOffice 兜底导出，结论只代表“和 LibreOffice 排版一致”，不代表 Word 里一致，脚本会明确提示。
"""

import argparse
import importlib.util
import re
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import List, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent


def load_build_module():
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


def collect_md_files(in_path: Path) -> List[Path]:
    if in_path.is_file():
        return [in_path]
    return sorted(p for p in in_path.glob("*.md") if p.is_file() and not p.name.startswith("."))


def main() -> int:
    ap = argparse.ArgumentParser(description="目录页码独立复核：缓存页码 vs 真实排版页码")
    ap.add_argument("--docx", required=True, help="待复核的成品 .docx")
    ap.add_argument("--input-dir", required=True, help="构建该 .docx 所用的正文目录或单个 .md（须与构建时一致）")
    ap.add_argument(
        "--require-word",
        action="store_true",
        help="要求必须由真实 Microsoft Word 排版取页；本机只有 LibreOffice 时按“无法复核”处理（退出码 2）",
    )
    args = ap.parse_args()

    docx_path = Path(args.docx).expanduser().resolve()
    in_path = Path(args.input_dir).expanduser().resolve()
    if not docx_path.is_file():
        print(f"[ERROR] docx not found: {docx_path}", file=sys.stderr)
        return 2
    md_files = collect_md_files(in_path)
    if not md_files:
        print(f"[ERROR] No markdown files in {in_path}", file=sys.stderr)
        return 2

    bd = load_build_module()
    headings = bd.collect_toc_headings(md_files)
    cached = extract_cached_toc_pages(docx_path)
    if not cached or not any(p > 0 for p in cached):
        print("[FAIL] 目录里没有缓存页码（未用 --two-pass 构建？）。请先运行 build_docx.py --two-pass。")
        return 2
    if len(cached) != len(headings):
        print(f"[WARN] 目录条目数 {len(cached)} 与正文标题数 {len(headings)} 不一致，请确认 --input-dir 与构建时相同。")

    with tempfile.TemporaryDirectory(prefix="bid_toc_verify_") as td:
        pdf = Path(td) / "verify.pdf"
        ok, engine = bd.export_pdf_for_calibration(docx_path, pdf)
        if not ok:
            print("[FAIL] 无法导出 PDF（本机既没有 Microsoft Word，也没有 LibreOffice）。")
            return 2
        if args.require_word and "Microsoft Word" not in engine:
            print(f"[FAIL] 本次排版引擎是 {engine}，不是真实 Microsoft Word，按 --require-word 视为无法复核。")
            return 2
        _, real = bd.extract_physical_pages(pdf, [], toc_headings=headings)

    if not real:
        print(f"[FAIL] 已用 {engine} 导出 PDF，但没有匹配到任何正文标题，无法比对。")
        return 2

    diffs = compare_pages(cached, real)
    unmatched = [i + 1 for i, p in enumerate(real) if p == 0]
    print(f"[INFO] 排版引擎：{engine} | 目录缓存 {len(cached)} 条 | 真实匹配 {len(real)} 条 | 未匹配 {len(unmatched)} 条")
    if "Microsoft Word" not in engine:
        print("[WARN] 本次用 LibreOffice 兜底排版，结论只代表和 LibreOffice 一致，不代表 Word 里一致。")
    if diffs:
        print(f"[FAIL] 有 {len(diffs)} 条目录页码和真实排版不一致（条目序号 / 缓存页码 / 真实页码）：")
        for idx, c, r in diffs[:20]:
            title = headings[idx - 1][1] if idx - 1 < len(headings) else ""
            print(f"  - #{idx} {title[:30]}：缓存 {c} ≠ 真实 {r}")
        return 1
    if unmatched:
        print(f"[WARN] 另有 {len(unmatched)} 条标题没在 PDF 里匹配到，未参与比对：{unmatched[:10]}")
    print(f"[PASS] 目录页码与真实排版逐条一致（{len(cached)} 条，0 处偏差）。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
