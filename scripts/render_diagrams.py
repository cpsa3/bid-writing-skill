#!/usr/bin/env python3
"""
bid-writing-skill: 双轨高清架构图/流程图渲染与成图体检脚本

支持三种模式：
1) Track A（核心门面架构图）：将目录中的 .html / .svg 用本机 Chrome Headless 3x 渲染为高清 PNG，
   并自动裁切多余白边（需 Pillow，若无 Pillow 则保留原图）。
2) Track B（Mermaid 常规图）：若本机安装 mmdc 则自动以统一政务深蓝主题渲染 .mmd 为 300DPI PNG。
3) 成图排版体检（--audit-pngs）：检查已有 charts/*.png 的分辨率（A4 印刷建议宽≥1200px）
   与宽长比（建议 0.65～2.3，防止超扁长图进 Word 变蚂蚁字）。
"""

import argparse
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import List, Optional, Tuple


CHROME_CANDIDATES = [
    os.environ.get("CHROME_BIN", ""),
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Chromium.app/Contents/MacOS/Chromium",
    "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    shutil.which("google-chrome") or "",
    shutil.which("chromium") or "",
    shutil.which("chrome") or "",
    shutil.which("msedge") or "",
]


def find_chrome() -> Optional[str]:
    for c in CHROME_CANDIDATES:
        if c and Path(c).is_file():
            return c
    return None


def autocrop_whitespace(png_path: Path, pad: int = 24) -> Optional[Tuple[int, int]]:
    try:
        from PIL import Image, ImageChops
    except ImportError:
        return None
    img = Image.open(png_path).convert("RGB")
    bg = Image.new("RGB", img.size, (255, 255, 255))
    diff = ImageChops.difference(img, bg)
    bbox = diff.getbbox()
    if bbox:
        l, t, r, b = bbox
        l = max(0, l - pad)
        t = max(0, t - pad)
        r = min(img.width, r + pad)
        b = min(img.height, b + pad)
        img = img.crop((l, t, r, b))
        img.save(png_path)
    return img.size


def render_html_file(chrome_bin: str, html_path: Path, out_png: Path, width: int, height: int, scale: int) -> Tuple[bool, str]:
    out_png.parent.mkdir(parents=True, exist_ok=True)
    cmd = [
        chrome_bin,
        "--headless=new",
        "--disable-gpu",
        "--hide-scrollbars",
        f"--window-size={width},{height}",
        f"--force-device-scale-factor={scale}",
        f"--screenshot={out_png}",
        html_path.resolve().as_uri(),
    ]
    proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    if proc.returncode != 0 or not out_png.is_file():
        return False, proc.stderr.strip()[:300]
    size = autocrop_whitespace(out_png)
    if size:
        w, h = size
        ratio = w / max(h, 1)
        warn = " [WARN: 宽长比偏扁，建议拆图或改纵向]" if ratio > 2.35 else ""
        return True, f"{w}x{h}px (ratio={ratio:.2f}){warn}"
    return True, "rendered (Pillow unavailable for crop/size check)"


def check_bw_print_legibility(im) -> Tuple[bool, str]:
    """评估彩图转黑白激光复印后的灰度可读性（底白占比、动态对比度、防浅灰发虚）。"""
    gray = im.convert("L")
    hist = gray.histogram()
    total = max(sum(hist), 1)
    white_ratio = sum(hist[240:]) / total
    non_white = max(sum(hist[:235]), 1)
    dark_ink_ratio = sum(hist[:85]) / non_white
    pale_ink_ratio = sum(hist[160:235]) / non_white

    cum = 0
    p2 = 0
    p95 = 255
    found_p2 = False
    found_p95 = False
    for lvl, cnt in enumerate(hist):
        cum += cnt
        if not found_p2 and cum >= total * 0.02:
            p2 = lvl
            found_p2 = True
        if not found_p95 and cum >= total * 0.95:
            p95 = lvl
            found_p95 = True

    issues: List[str] = []
    if white_ratio < 0.35:
        issues.append(f"底白过低({white_ratio:.0%},黑白易发黑)")
    if (p95 - p2) < 140 or p2 > 95:
        issues.append(f"灰度对比弱(p2={p2},复印发虚)")
    if pale_ink_ratio > 0.65 and dark_ink_ratio < 0.25:
        issues.append("浅灰线条偏多(复印易丢)")
    if issues:
        return False, "; ".join(issues)
    return True, f"白底{white_ratio:.0%}/黑墨{dark_ink_ratio:.0%}"


def audit_png_dir(png_dir: Path, min_width: int = 1200, save_gray_dir: str = "") -> int:
    try:
        from PIL import Image, ImageOps
    except ImportError:
        print("[ERROR] --audit-pngs requires Pillow (PIL).", file=sys.stderr)
        return 1

    pngs = sorted(p for p in png_dir.glob("*.png") if p.is_file())
    if not pngs:
        print(f"[INFO] No PNG files found in {png_dir}")
        return 0

    gray_out: Optional[Path] = None
    if save_gray_dir:
        gray_out = Path(save_gray_dir).expanduser().resolve()
        gray_out.mkdir(parents=True, exist_ok=True)

    warnings = 0
    print(f"=== 图表排版与黑白打印可读性体检 ({len(pngs)} 张) ===")
    print(f"{'文件名':<24} {'分辨率':<13} {'宽长比':<7} {'大小':<8} {'黑白灰度':<16} 状态")
    print("-" * 92)
    for p in pngs:
        with Image.open(p) as im:
            w, h = im.size
            bw_ok, bw_info = check_bw_print_legibility(im)
            if gray_out is not None:
                ImageOps.grayscale(im.convert("RGB")).save(gray_out / f"{p.stem}_gray.png")
        ratio = w / max(h, 1)
        kb = p.stat().st_size / 1024
        issues: List[str] = []
        if w < min_width:
            issues.append(f"宽<{min_width}px(印刷易模糊)")
        if ratio > 2.35:
            issues.append("过扁(进A4字小)")
        elif ratio < 0.55:
            issues.append("过长(跨页风险)")
        if not bw_ok:
            issues.append(bw_info)
        if issues:
            warnings += 1
            st = "⚠️ " + "; ".join(issues)
        else:
            st = "✅ 彩印/黑白双优"
        bw_col = bw_info if bw_ok else "⚠️ 偏弱"
        print(f"{p.name:<24} {f'{w}x{h}':<13} {ratio:<7.2f} {f'{kb:.0f}KB':<8} {bw_col:<16} {st}")
    print(f"\n[AUDIT SUMMARY] total={len(pngs)} ok={len(pngs)-warnings} warnings={warnings}")
    if gray_out is not None:
        print(f"[GRAYSCALE PROOFS] saved {len(pngs)} B&W proof PNGs to {gray_out}")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="标书双轨高清出图与成图可读性体检")
    parser.add_argument("--input-dir", default="", help="包含 .html / .svg / .mmd 图表源文件的目录或单文件")
    parser.add_argument("--out-dir", default="", help="PNG 输出目录")
    parser.add_argument("--width", type=int, default=1460, help="Chrome 渲染视口宽度（默认 1460）")
    parser.add_argument("--height", type=int, default=1200, help="Chrome 渲染视口高度（默认 1200）")
    parser.add_argument("--scale", type=int, default=3, help="设备缩放倍率（默认 3x 高清印刷）")
    parser.add_argument("--audit-pngs", default="", help="仅对已有 PNG 图表目录执行分辨率、宽长比与黑白灰度打印体检")
    parser.add_argument("--save-gray-dir", default="", help="配合 --audit-pngs 使用，同步导出黑白激光打印模拟灰度图")
    args = parser.parse_args()

    if args.audit_pngs:
        return audit_png_dir(Path(args.audit_pngs).expanduser().resolve(), save_gray_dir=args.save_gray_dir)

    if not args.input_dir or not args.out_dir:
        parser.error("请提供 --input-dir 与 --out-dir，或使用 --audit-pngs")

    in_path = Path(args.input_dir).expanduser().resolve()
    out_dir = Path(args.out_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    html_files = [in_path] if in_path.is_file() and in_path.suffix.lower() in {".html", ".svg"} else sorted(
        p for p in in_path.glob("*") if p.is_file() and p.suffix.lower() in {".html", ".svg"}
    )
    mmd_files = [in_path] if in_path.is_file() and in_path.suffix.lower() == ".mmd" else sorted(
        p for p in in_path.glob("*.mmd") if p.is_file()
    )

    rc = 0
    if html_files:
        chrome = find_chrome()
        if not chrome:
            print("[ERROR] Google Chrome / Chromium not found for HTML/SVG rendering.", file=sys.stderr)
            return 1
        for hf in html_files:
            out_png = out_dir / f"{hf.stem}.png"
            ok, info = render_html_file(chrome, hf, out_png, args.width, args.height, args.scale)
            status = "OK" if ok else "FAIL"
            print(f"[{status}] HTML -> {out_png.name} | {info}")
            if not ok:
                rc = 1

    if mmd_files:
        mmdc = shutil.which("mmdc")
        if not mmdc:
            print("[WARN] mmdc not installed; skipping .mmd files (install @mermaid-js/mermaid-cli or convert to HTML).", file=sys.stderr)
        else:
            for mf in mmd_files:
                out_png = out_dir / f"{mf.stem}.png"
                cmd = [mmdc, "-i", str(mf), "-o", str(out_png), "-s", "3", "-b", "white"]
                proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
                if proc.returncode == 0:
                    print(f"[OK] Mermaid -> {out_png.name}")
                else:
                    print(f"[FAIL] Mermaid {mf.name}: {proc.stderr.strip()[:200]}")
                    rc = 1

    return rc


if __name__ == "__main__":
    raise SystemExit(main())
