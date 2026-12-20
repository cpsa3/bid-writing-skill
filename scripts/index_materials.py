#!/usr/bin/env python3
"""
bid-writing-skill: 知识卡片与项目私有素材按需索引脚本（零第三方依赖）

同时扫描：
1) Skill 内置 knowledge/ 目录 -> 生成 knowledge/.index.json
2) 可选项目工作目录的 素材库/ -> 生成 <project-dir>/素材库/.index.json

索引按 Markdown 二级/三级标题切块，记录 start_line / end_line 与 120 字 preview，
方便写作 Agent 先查索引再按精确行区间读取，避免上下文膨胀。
"""

import argparse
import json
import os
import re
from pathlib import Path
from typing import Dict, List, Any


HEADING_RE = re.compile(r"^(#{1,3})\s+(.+?)\s*$")


def chunk_markdown_file(file_path: Path, root_dir: Path) -> List[Dict[str, Any]]:
    text = file_path.read_text(encoding="utf-8", errors="ignore")
    lines = text.splitlines()
    if not lines:
        return []

    rel = str(file_path.relative_to(root_dir))
    chunks: List[Dict[str, Any]] = []
    cur_title = file_path.stem
    cur_start = 1
    cur_buf: List[str] = []

    def flush(end_line: int) -> None:
        nonlocal cur_buf
        body = " ".join(s.strip() for s in cur_buf if s.strip() and not s.strip().startswith(">"))
        preview = re.sub(r"\s+", " ", body)[:140]
        if preview or chunks:
            chunks.append(
                {
                    "file": rel,
                    "title": cur_title,
                    "start_line": cur_start,
                    "end_line": end_line,
                    "preview": preview,
                }
            )
        cur_buf = []

    for idx, line in enumerate(lines, start=1):
        m = HEADING_RE.match(line)
        if m:
            if cur_buf:
                flush(idx - 1)
            cur_title = m.group(2).strip()
            cur_start = idx
            cur_buf = []
        else:
            cur_buf.append(line)

    flush(len(lines))
    return chunks


def build_index(target_dir: Path) -> Dict[str, Any]:
    all_chunks: List[Dict[str, Any]] = []
    files_indexed = 0
    for path in sorted(target_dir.rglob("*")):
        if not path.is_file():
            continue
        if path.name.startswith(".") or path.suffix.lower() not in {".md", ".txt"}:
            continue
        files_indexed += 1
        all_chunks.extend(chunk_markdown_file(path, target_dir))
    return {
        "root": target_dir.name,
        "files_count": files_indexed,
        "chunks_count": len(all_chunks),
        "chunks": all_chunks,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="索引内置 knowledge/ 与项目本地 素材库/")
    parser.add_argument(
        "--project-dir",
        type=str,
        default="",
        help="可选：当前投标项目根目录（将自动扫描其下的 素材库/ 目录）",
    )
    args = parser.parse_args()

    skill_root = Path(__file__).resolve().parent.parent
    knowledge_dir = skill_root / "knowledge"
    if knowledge_dir.is_dir():
        idx = build_index(knowledge_dir)
        out = knowledge_dir / ".index.json"
        out.write_text(json.dumps(idx, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[OK] Built-in knowledge indexed: {idx['files_count']} files, {idx['chunks_count']} chunks -> {out}")

    if args.project_dir:
        mat_dir = Path(args.project_dir).expanduser().resolve() / "素材库"
        if mat_dir.is_dir():
            idx = build_index(mat_dir)
            out = mat_dir / ".index.json"
            out.write_text(json.dumps(idx, ensure_ascii=False, indent=2), encoding="utf-8")
            print(f"[OK] Project materials indexed: {idx['files_count']} files, {idx['chunks_count']} chunks -> {out}")
        else:
            print(f"[INFO] No project 素材库/ directory found at: {mat_dir} (skipped)")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
