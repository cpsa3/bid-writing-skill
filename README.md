# bid-writing-skill

[![Smoke Test & Privacy Gate](https://github.com/cpsa3/bid-writing-skill/actions/workflows/ci.yml/badge.svg)](https://github.com/cpsa3/bid-writing-skill/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-3776AB.svg)](requirements.txt)
[![Platform](https://img.shields.io/badge/OS-macOS%20%7C%20Linux%20%7C%20Windows-lightgrey.svg)](#环境要求)

面向政企招投标与软件/系统集成项目的**工程化标书编制框架**。把 `★` 实质性条款防废标、模块精确计数、跨章硬事实对齐、印刷级架构图与零弹窗 Word 排版收口为确定性脚本和按需加载协议，适配 Antigravity、Claude Code、Cursor、Codex 等 Agent Skills 环境，也可作为独立 CLI 流水线运行。

![示例政务应用信创适配总体技术架构](examples/minimal-demo/chapters/charts/fig_01_01.png)
*内置示例 `examples/minimal-demo/` 产出效果：由 `render_diagrams.py` 从纯白 HTML 母版 3x 自动渲染、裁边并通过黑白激光打印灰度对比度体检。*

---

## 设计理念

纯提示词写标书最容易出问题的地方，在于把本该确定校验的硬约束交给了概率模型。本框架遵循四条工程原则：

| 原则 | 工程落地 |
| :--- | :--- |
| **确定性优先（Deterministic First）** | 能用代码校验的规则全部固化为脚本——模块计数、废止国标、`★` 附加条件、目录页码与 Word XML 结构由脚本硬拦截，LLM 专注技术方案构思与表达 |
| **渐进披露（Progressive Disclosure）** | `SKILL.md` 仅保留 5 条硬红线与路由表；分阶段手册（`references/`）和行业知识卡（`knowledge/`）按需加载，单会话限写 1～2 章，抑制长上下文注意力衰减 |
| **写审隔离与有限收敛（Isolated Audit & Stopping Gate）** | 撰稿会话不兼任终审裁判，修订后的终稿必经零历史盲审；审校上限 2 轮，客观硬红线清零即输出 `PASS` 停手，避免无限审校内耗 |
| **内核与行业解耦（Core / Pack Separation）** | 核心引擎默认 `--pack none` 行业无关，适用于任意软件/集成标书；信创、密评、涉密等垂直规则全部外置为可插拔行业包 |

---

## 核心机制

```mermaid
flowchart LR
    RFP["招标文件 (.docx)"] --> S0["Stage 0 拆标\nextract_rfp.py"]
    S0 --> SSOT["SSOT 单一事实源\nproject_ssot.json"]
    SSOT --> W["Stage 1-3 分章撰写\n★防火墙 · 分级语言质检"]
    W --> Q["Stage 4 双源体检\nbid_quality_check.py"]
    Q --> FM["Stage 5-5.5 零历史审校\nextract_fact_matrix.py\n最多2轮 · PASS停手"]
    FM --> B["Stage 6 出图与排版\nrender_diagrams + build_docx"]
    B --> V["终验门禁\nverify_docx.py --check-toc"]
```

| 核心机制 | 解决的痛点 | 实现原理 |
| :--- | :--- | :--- |
| **SSOT + 全书硬事实横切对账** | 多章多轮改稿后跨章数字打架、改正文忘改图、挂空附件 | Stage 0 锁定 `project_ssot.json` 全局基准；Stage 5.5 将正文、全套配图 HTML、封面 XML 与招标骨架汇总为 7 类横切检查项，供零历史终审官集中排雷 |
| **`★` 条款防火墙 + 修订回归校验** | 为防过度承诺误给 `★` 条款加前提条件，或改合同条款时撞破原 `★` 红线 | `★` 硬条款 100% 无条件响应，仅对非 `★` 扩展方案保留内部吸收弹性；修订涉及 `★` 或合同时强制与原 `★` 逐字双核，宽严不一时取严兜底 |
| **分级语言质检（防过度去 AI 味）** | 一刀切禁词误杀政企地道公文，放任不管又满屏翻译腔和空话 | L1 拦截翻译腔与绝对化违禁词；L2 对“闭环/赋能”等合法政务词只控频并筛查缺乏数据/组件支撑的空洞段落；L3 拆连续加粗套娃列表并核查业务锚点覆盖率 |
| **零弹窗 OOXML + Word 双遍校准** | `updateFields` 触发 Word 打开安全弹窗；LibreOffice 算出的页码在 Word 里漂移 | 彻底移除 `updateFields` / `dirty`；`--two-pass` 优先静默调用本机真实 Microsoft Word 排版取页并预填原生 `TOC`/`PAGEREF` 缓存，再由 `--check-toc` 重导核对 0 偏差 |

---

## 能力矩阵

| 阶段 | 解决的问题 | 核心入口 | 门禁标准 |
| :--- | :--- | :--- | :--- |
| **Stage 0 拆标** | 消除漏看 `★` 条款、漏看合同约束与肉眼估数失实 | `scripts/extract_rfp.py` | 精确提取 `★/▲`、合同条款原文、评分表与功能表行数，生成 SSOT 草稿 |
| **Stage 1～3 撰写** | 防止长文衰减、跨章口径漂移与一刀切去 AI 味 | `scripts/index_materials.py`<br>`references/01～02` | 按项目复杂度三档换挡（`light`/`standard`/`heavy`）；`★` 零附加条件；分级语言质检 |
| **Stage 4 双源质检** | 拦住正文与配图源码里的假国标、脏词、禁词与重复段 | `scripts/bid_quality_check.py` | 纯本地 9 合 1 规则扫描（默认 `--pack none` 行业无关；支持 `--charts-html-dir`、`--profile-bloat`） |
| **Stage 5～5.5 审校** | 打破写审同源盲区与“越审越多”无限返工 | `scripts/extract_fact_matrix.py`<br>`references/03` | 7 类硬事实横切对账（数字/选型/悬空表图/全量配图文案/封面 XML/挂空附件）+ 最多 2 轮 `PASS` 停手 |
| **Stage 6 出图排版** | 根除截图发糊、黑白打印糊成一片、Word 打开弹窗与页码漂移 | `scripts/render_diagrams.py`<br>`scripts/build_docx.py` | 3x 渲染与灰度体检；`--cover-mode auto` 区分合订/单章；`--two-pass` 优先本机真实 Word 取页 |
| **Stage 6 终验门禁** | 把低级格式、元数据与目录页码偏差拦在封标前 | `scripts/verify_docx.py` | 一条命令校验图片防裁切、零弹窗、ECMA 表格、元数据日期、防 F9 误收目录与 `--check-toc` 页码 0 偏差 |
| **CI 回归与隐私门禁** | 保障脚本重构不退化、开源仓库零敏感信息泄露 | `tests/smoke_test.py` | 7 项端到端冒烟测试 + 全仓库路径/手机/邮箱/内网 IP 零泄露扫描 |

---

## 快速开始

### 1. 作为 Agent Skill 接入

```bash
git clone https://github.com/cpsa3/bid-writing-skill.git

# 按所用工具任选其一建立软链（让 Agent 自动发现 SKILL.md）
ln -s "$(pwd)/bid-writing-skill" ~/.gemini/config/skills/bid-writing-skill   # Antigravity / Gemini
ln -s "$(pwd)/bid-writing-skill" ~/.agents/skills/bid-writing-skill          # Codex / 通用 Agent Skills
ln -s "$(pwd)/bid-writing-skill" ~/.claude/skills/bid-writing-skill          # Claude Code
```

接入后，直接向 Agent 发送招标文件解析、技术方案编制、红队审校或 Word 精排指令即可自动触发 `SKILL.md` 路由。

### 2. 作为独立 CLI 流水线运行（30 秒最小示例）

#### 环境要求
- **零第三方依赖（Python 3.9+ 标准库）**：`extract_rfp.py`、`index_materials.py`、`bid_quality_check.py`、`extract_fact_matrix.py`
- **完整出图与 Word 构建 / 终验**：
  ```bash
  pip install -r requirements.txt
  # 或使用 uv 免污染全局环境：uv run --with-requirements requirements.txt python3 ...
  ```
- **可选本机工具**（跨平台自动探测）：Chrome / Chromium / Edge（出图，可用 `CHROME_BIN` 覆盖）；Microsoft Word（推荐）或 LibreOffice `soffice`（页码校准与复核，可用 `SOFFICE_BIN` 覆盖）。

#### 跑通 `examples/minimal-demo/` 全链路

```bash
# 1. 双源 9 合 1 确定性体检（正文 + 配图 HTML 源码；信创示例显式启用 --pack xinchuang）
python3 scripts/bid_quality_check.py \
  --input-dir examples/minimal-demo/chapters \
  --charts-html-dir examples/minimal-demo/charts_html \
  --ssot-config examples/minimal-demo/ssot.json \
  --pack xinchuang \
  --out-md out/quality_report.md

# 2. 渲染 3x 高清架构图 + 黑白激光打印灰度体检
python3 scripts/render_diagrams.py --input-dir examples/minimal-demo/charts_html --out-dir out/charts
python3 scripts/render_diagrams.py --audit-pngs out/charts

# 3. 构建多章合订本（--cover-mode merged）与单章分册（--cover-mode chapter）
python3 scripts/build_docx.py \
  --input-dir examples/minimal-demo/chapters \
  --ssot-config examples/minimal-demo/ssot.json \
  --charts-dir out/charts \
  --out-docx out/示例技术响应文件_合订本.docx \
  --mode final --cover-mode merged --two-pass

python3 scripts/build_docx.py \
  --input-dir examples/minimal-demo/chapters/01-总体实施方案.md \
  --ssot-config examples/minimal-demo/ssot.json \
  --charts-dir out/charts \
  --out-docx out/01-总体实施方案_单章分册.docx \
  --mode final --cover-mode chapter --two-pass

# 4. 一体化 Word 终验门禁（含目录页码逐条复核）+ 全书硬事实横切对账提取
python3 scripts/verify_docx.py \
  --docx out/示例技术响应文件_合订本.docx \
  --ssot-config examples/minimal-demo/ssot.json \
  --check-toc --input-dir examples/minimal-demo/chapters

python3 scripts/extract_fact_matrix.py \
  --input-dir examples/minimal-demo/chapters \
  --charts-html-dir examples/minimal-demo/charts_html \
  --docx out/示例技术响应文件_合订本.docx \
  --ssot-config examples/minimal-demo/ssot.json \
  --pack xinchuang \
  --out-md out/fact_matrix.md
```

#### 运行端到端自动化测试

```bash
python3 tests/smoke_test.py
```

---

## 可插拔行业包协议（Core vs Pack）

核心脚本默认以 `--pack none` 运行（纯通用标书模式，不含任何行业假设）。如需针对特定行业启用高危词上下文审计、跨文件一致性规则与指纹专项检查，只需在 `configs/packs/<domain>.json` 按如下契约声明并传入 `--pack <domain>`（内置参考实现：[configs/packs/xinchuang.json](configs/packs/xinchuang.json)）：

```json
{
  "pack_name": "<domain>",
  "context_risk_terms": [
    { "term": "高危组件", "severity": "P1", "reason": "说明", "allowed_context_regex": "(替代|禁用)" }
  ],
  "cross_file_consistency_rules": [
    { "category": "口径缺漏", "severity": "P1", "require_all_terms": ["条件A", "条件B"], "missing_term": "必需项C", "message": "提示" }
  ],
  "fact_matrix_rules": {
    "watch_terms": ["关键技术词"],
    "cipher_suite_regex": "",
    "partial_coverage_standards": [],
    "mutually_exclusive_pairs": [
      { "code": "TERM_MIX", "terms": ["互斥词A", "互斥词B"], "message": "同时出现「{t0}」({c0})与「{t1}」({c1})" }
    ]
  }
}
```

配套行业知识卡片放置于 `knowledge/packs/<domain>/`，由 `scripts/index_materials.py` 自动索引。

---

## 仓库结构

```text
bid-writing-skill/
├── SKILL.md                  # Agent 入口协议、五条硬红线与三档路由
├── configs/                  # 通用禁词规则、国标真值库、行业包（含 xinchuang）与 SSOT 示例
├── knowledge/                # 可插拔行业知识卡片库
├── references/               # Stage 0～6 分阶段操作手册与实战避坑错题本
├── scripts/                  # 7 个跨平台确定性脚本（拆标/索引/体检/指纹/出图/排版/终验）
├── templates/                # A/B/C/D 四套纯白高清图母版、Word 版式配置与 SSOT 模板
├── examples/minimal-demo/    # 30 秒可运行全链路脱敏最小示例
└── tests/smoke_test.py       # 端到端冒烟测试与开源隐私门禁
```

---

## 使用边界与开源协议

- **私有数据隔离**：企业资质、历史业绩与人员画像（`company_profile.yaml`）仅在项目本地目录按需挂载，切勿提交到公开仓库；提交 PR 前请运行 `python3 tests/smoke_test.py`。
- **涉密合规边界**：涉密采购项目的涉密正文合册、盖章与印制请在合规离线环境人工完成，本框架仅负责脱敏工程化方法与通用排版验证。
- **License**：[MIT License](LICENSE)
