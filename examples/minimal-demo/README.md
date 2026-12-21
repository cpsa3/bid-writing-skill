# 最小可运行脱敏示例（`minimal-demo`）

本目录提供一套完全匿名化的 2 章节标书示例（`DEMO-2026-001`），供开源用户在 **30 秒内**跑通 `bid-writing-skill` v1.0 的双源质检、高清出图、合订/单章精排 Word 构建与一体化终验门禁全流程。

## 文件说明

- `ssot.json`：示例 SSOT 配置（含 `bid_date`、`domain_forbidden_terms`、`scoring_index` 及其单章 `scoring_details`）
- `chapters/01-总体实施方案.md`：第 1 章示例（展示 `★` 无条件响应、精确模块计数、安全域隔离与受控试运行表述）
- `chapters/02-系统测试方案.md`：第 2 章示例（展示 `GB/T 25000.10/51` + `GB/T 38634`、跨库 SQL 语义与 `GPL/AGPL/SSPL` 合规）
- `charts_html/fig_01_01.html`：样式 A 纯白印刷级架构图源码

## 30 秒运行命令（在 `bid-writing-skill` 根目录执行）

```bash
# 1. 双源 9 合 1 确定性体检（正文 + 配图 HTML 源码，预期 P0=0 / P1=0 / P2=0）
python3 scripts/bid_quality_check.py \
  --input-dir examples/minimal-demo/chapters \
  --charts-html-dir examples/minimal-demo/charts_html \
  --ssot-config examples/minimal-demo/ssot.json \
  --pack xinchuang \
  --out-md out/minimal_quality_report.md

# 2. 渲染 3x 高清 PNG 并执行黑白激光打印灰度体检（需本机安装 Chrome/Edge）
python3 scripts/render_diagrams.py \
  --input-dir examples/minimal-demo/charts_html \
  --out-dir out/minimal_charts
python3 scripts/render_diagrams.py --audit-pngs out/minimal_charts

# 3. 构建多章合订本（含正/副本与法定代表人栏，零弹窗预填充目录）
python3 scripts/build_docx.py \
  --input-dir examples/minimal-demo/chapters \
  --ssot-config examples/minimal-demo/ssot.json \
  --charts-dir out/minimal_charts \
  --out-docx out/minimal_merged.docx \
  --mode final --cover-mode merged --two-pass

# 4. 构建单章分册（自动剥离正/副本与空白签字栏 + 增强型单章评标索引表）
python3 scripts/build_docx.py \
  --input-dir examples/minimal-demo/chapters/01-总体实施方案.md \
  --ssot-config examples/minimal-demo/ssot.json \
  --charts-dir out/minimal_charts \
  --out-docx out/minimal_ch01.docx \
  --mode final --cover-mode chapter --two-pass

# 5. 运行 Word 一体化终验门禁（含 --check-toc 目录页码独立复核）
python3 scripts/verify_docx.py \
  --docx out/minimal_merged.docx \
  --ssot-config examples/minimal-demo/ssot.json \
  --check-toc \
  --input-dir examples/minimal-demo/chapters
```
