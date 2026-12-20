# 标书制作 Skill (`bid-writing-skill` V2.3)

面向政企招投标、软件系统集成与信创适配改造的**开源工程化标书编制框架**（MIT License），支持 **Windows / macOS / Linux**，适配 Antigravity、Claude Code、Cursor、Codex 等支持 Agent Skills 的工具环境。

## 安装与接入

```bash
# 1. 克隆仓库到本地
git clone https://github.com/cpsa3/bid-writing-skill.git

# 2. 按所用工具任选其一建立软链（让 Agent 自动发现 SKILL.md）
ln -s "$(pwd)/bid-writing-skill" ~/.gemini/config/skills/bid-writing-skill   # Antigravity / Gemini
ln -s "$(pwd)/bid-writing-skill" ~/.agents/skills/bid-writing-skill          # Codex / 通用 Agent Skills
ln -s "$(pwd)/bid-writing-skill" ~/.claude/skills/bid-writing-skill          # Claude Code
```

> 企业私有画像（`company_profile.yaml`）与私有案例素材在运行时从项目本地目录按需挂载，切勿提交到公开仓库。

## V2.3 核心特性

- **零企业绑定、零敏感数据硬编码**：开源仓库仅保留方法论、规则真值库、确定性脚本、脱敏母版与可运行最小示例；内置 `tests/smoke_test.py` 自动执行全库隐私零泄露扫描。
- **核心引擎 + 可插拔行业包**：内置 `xinchuang`（政务信创适配改造、GB/T 39786 密评、等保三级、涉密采购防微信/OCR）扩展包，按需新增 `configs/packs/<domain>.json` 与 `knowledge/packs/<domain>/` 即可扩展至医疗、金融、智慧城市、工程等行业。
- **Stage 0 确定性拆标与合同底线摘录（`extract_rfp.py`）**：一键抽取 `★/▲` 实质性条款、**合同关键约束条款原文**（质保起算与重算、人员更换锁定、交付时限、违约金）、评分表线索与功能表精确行数（根除肉眼估数失实），同步产出核对骨架与 `project_ssot.draft.json`。
- **`★` 实质性条款防火墙 ＋ 补丁回归双核**：`★` 实质性条款 100% 无条件响应（严禁附加前提条件或顺延保留）；若合同一般条款与 `★` 条款存在时间差，优先采用取严双口径安全兜底；非 `★` 工程亮点采用主动内部吸收弹性口径，防止履约反咬。
- **9 合 1 双源确定性体检（`bid_quality_check.py --charts-html-dir`）**：0-Token 同步扫描 Markdown 正文与配图 HTML/SVG 源码，拦截 `★` 附加条件、已废止国标/行标（`GM/T 0054-2018` / `GM/T 0115-2021`）、开源许可/离线禁词、行业禁词、历史脏词、方案 B 三级去 AI 味、中英文语义重复与 N-gram 查重。
- **零历史成品盲审 ＋ 七桶硬事实横切指纹（`extract_fact_matrix.py`）**：将正文、全部配图源码、Word 封面 XML 与可选 `--rfp-md` 招标原文压缩为 **7 大横切桶**（数字/时限、技术栈/国标/套件、悬空表图引用、逐图数字、正文格式 vs Word 封面 XML、**桶 6 全套配图文案导出与重复编号/密级书名号/赘词扫描**、**桶 7 挂空附件与跨网域/招标零命中角色反向溯源**），交由零写作历史终审官排雷。
- **工业级多样式高清出图（`render_diagrams.py`）**：内置 A（工程架构）、B（咨询路线治理）、D（国标泳道时序）、C（可选 2.5D 门面总图）四套纯白去网页化母版，跨平台调用 Chrome/Edge 3x 渲染自动裁边并做**黑白激光打印灰度对比度体检**。
- **零弹窗纯 OOXML Word 精排与双终验门禁（`build_docx.py` + `verify_docx.py` + `verify_toc_pages.py`）**：
  - `--cover-mode auto|merged|chapter|none`：合订本带 `正本 / 副本`、`GB/T 9704-2012` 左上角顶格三号黑体无框 `机密★长期`、`法定代表人` 签字栏；单章分册自动去正副本与空白签字栏并生成增强型单章评标索引（含原生 `PAGEREF` 动态页码域）；
  - `--two-pass` **优先调用本机真实 Microsoft Word（macOS AppleScript / Windows COM）静默排版取页**，无 Word 时自动退回 LibreOffice（并打印跨引擎提醒）；预填充原生 TOC 与 `PAGEREF` 缓存且**不写 `updateFields`/`dirty`**，实现打开零弹窗、免手动按 F9；
  - 卷首“评标索引对照表 / 目录”不占用 `Heading1` 大纲级别（防后续按 F9 误收进目录），自动刷新 `core_properties` 时间戳清除 2013 出厂日期；
  - `verify_toc_pages.py` 对成品二次重导出 PDF 并逐条比对目录缓存页码（0 偏差放行，支持 `--require-word`）。

## 环境准备（Windows / macOS / Linux）

仅运行拆标（`.docx/.txt/.md`）、知识索引、质量体检与七桶指纹提取无需第三方依赖（纯 Python 3.9+ 标准库）；若需构建 `.docx`、执行终验门禁、处理 `.pdf` 或做图表裁边/灰度体检，安装依赖：

```bash
pip install -r requirements.txt
# 或使用 uv 免污染全局环境：
# uv run --with-requirements requirements.txt python3 ...
```

可选本地工具（跨平台自动探测，也支持环境变量覆盖）：
- **Chrome / Chromium / Microsoft Edge**（用于 `render_diagrams.py` HTML/SVG 3x 渲染，可设 `CHROME_BIN`）；
- **Microsoft Word（推荐）或 LibreOffice `soffice`**（用于 `build_docx.py --two-pass` 与 `verify_toc_pages.py` 真实物理页码校准与复核，可设 `SOFFICE_BIN`）。

## 30 秒快速体验（内置最小可运行示例）

仓库内置完全脱敏的 2 章节示例 [`examples/minimal-demo/`](examples/minimal-demo/)，开箱即可走通全链路：

```bash
# 1. 双源 9 合 1 确定性体检（正文 + 配图 HTML 源码同步校验）
python3 scripts/bid_quality_check.py \
  --input-dir examples/minimal-demo/chapters \
  --charts-html-dir examples/minimal-demo/charts_html \
  --ssot-config examples/minimal-demo/ssot.json \
  --pack xinchuang \
  --out-md out/quality_report.md

# 2. 渲染示例高清架构图（需本机 Chrome/Edge）并做黑白灰度打印体检
python3 scripts/render_diagrams.py \
  --input-dir examples/minimal-demo/charts_html \
  --out-dir out/charts
python3 scripts/render_diagrams.py --audit-pngs out/charts

# 3. 构建多章合订终稿（--cover-mode merged）与单章分册终稿（--cover-mode chapter）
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

# 4. 运行 Word 终验门禁 + 目录页码独立复核 + 七桶硬事实横切指纹提取
python3 scripts/verify_docx.py \
  --docx out/示例技术响应文件_合订本.docx \
  --ssot-config examples/minimal-demo/ssot.json

python3 scripts/verify_toc_pages.py \
  --docx out/示例技术响应文件_合订本.docx \
  --input-dir examples/minimal-demo/chapters

python3 scripts/extract_fact_matrix.py \
  --input-dir examples/minimal-demo/chapters \
  --charts-html-dir examples/minimal-demo/charts_html \
  --docx out/示例技术响应文件_合订本.docx \
  --ssot-config examples/minimal-demo/ssot.json \
  --out-md out/fact_matrix.md
```

### Stage 0 招标文件确定性拆标与素材索引

```bash
python3 scripts/extract_rfp.py \
  --input /path/to/招标文件.docx \
  --out-md out/招标原文核对骨架.md \
  --out-ssot-draft out/project_ssot.draft.json

python3 scripts/index_materials.py --project-dir /path/to/项目工作目录
```

### 运行自动化端到端冒烟测试

```bash
python3 tests/smoke_test.py
```

自动覆盖 `extract_rfp.py`（含合同约束提取与精确计数）、`bid_quality_check.py` 双源正反用例、`build_docx.py` + `verify_docx.py`（双封面零弹窗、非 `Heading1` 目录标题与元数据时间净化）、`verify_toc_pages.py` 目录页码校验、`extract_fact_matrix.py` 7 桶横切扫描及全仓库开源隐私合规扫描。

## 仓库目录结构

```text
bid-writing-skill/
├── SKILL.md                  # Agent 入口指令、核心铁律与三档路由
├── README.md                 # 使用指南、安装方法与快速上手
├── LICENSE                   # MIT 开源协议
├── requirements.txt          # Python 依赖清单
├── .github/workflows/ci.yml  # GitHub Actions 自动化冒烟测试与隐私门禁
├── configs/                  # 通用规则库、国标真值库、行业包与 SSOT 示例
├── knowledge/                # 可插拔行业知识卡片库（内置 xinchuang）
├── references/               # 6 份按需加载分阶段操作手册与实战错题本
├── scripts/                  # 8 个跨平台确定性自动化脚本
│   ├── extract_rfp.py        # Stage 0 招标拆标、合同条款摘录与精确计数
│   ├── index_materials.py    # 知识卡与本地素材库按需索引
│   ├── bid_quality_check.py  # 9 合 1 双源（正文+配图）质量体检
│   ├── extract_fact_matrix.py# Stage 5.5 七桶硬事实横切指纹提取器
│   ├── render_diagrams.py    # 工业级 3x 出图与黑白灰度打印体检
│   ├── build_docx.py         # 零弹窗纯 OOXML 精排构建（Word 优先取页）
│   ├── verify_docx.py        # Word 出版级结构与合规终验门禁
│   └── verify_toc_pages.py   # 目录页码独立复核（成品重导逐条比对）
├── templates/                # A/B/C/D 四套高清图母版、Word 版式配置与 SSOT 模板
├── examples/minimal-demo/    # 30 秒可运行全链路脱敏最小示例
└── tests/smoke_test.py       # 7 项端到端冒烟测试与开源隐私扫描
```

## 开源协议与扩展贡献

- 本项目基于 [MIT License](LICENSE) 开源。
- 欢迎提 PR 扩充 `configs/standards_truth.json` 国标真值库，或提交新的行业包（`configs/packs/<行业>.json` + `knowledge/packs/<行业>/`）。
- 提交前请务必运行 `python3 tests/smoke_test.py`，确保不包含任何真实招标人涉密信息、企业资质编号、个人联系方式、客户名称或本机绝对路径。
