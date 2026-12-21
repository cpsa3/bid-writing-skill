---
name: bid-writing-skill
description: >-
  Use when analyzing government or enterprise RFP tender documents (招标文件),
  planning bid structures, drafting or revising technical proposals (技术标书 /
  投标文件 / 信创改造 / 密评 / 等保 / 涉密保密 / 数据迁移 / 应急保障), auditing
  drafts for disqualification risks, AI writing tells, or post-win feasibility
  gaps, or packaging polished Word (.docx) bid deliverables with architecture
  diagrams.
---

# 标书制作 Skill（`bid-writing-skill` v1.0）

> 面向政企招投标与软件/集成项目的**开源工程化标书编制框架**（支持 **Windows / macOS / Linux**）。核心引擎默认**行业无关（`--pack none`）**；按需加载 `configs/packs/` 行业包（内置 `xinchuang` 政务信创/密评包）。

## 五条硬红线（不可妥协）

1. **`★` 实质性条款零附加条件 + 补丁双核**：`★` 及《符合性审查表》硬条款必须 100% 无条件响应，严禁附设前提条件或排期顺延保留；防过满承诺（“留活口”）仅适用于非 `★` 亮点与外部依赖缓冲。凡修改涉及 `★` 或合同条款的措辞，改完必须回头与原 `★` 逐字双核，存在时间/宽严差时取严双口径兜底。
2. **风控隔离与硬事实零编造**：分值提示、废标预警与内部策略严禁进入正文和配图；资质号、业绩、人名/社保、实测数据及未移交字典的物理表名严禁编造；模块/菜单数量必用 `extract_rfp.py` 确定性计数。
3. **写审物理隔离 + 两轮封顶停手**：写稿会话不兼任终审裁判；经补丁修订的终稿打交付包前，必须跑 `extract_fact_matrix.py` 并交由 1 名零历史只读 Subagent 完成排雷。全流程**最多审 2 轮**，硬红线清零即输出 `PASS / NO_CHANGES_NEEDED` 冻版封箱，严禁无休止返工。
4. **改一处必全库广播 + 分段接力**：修改任意硬数字、时限、选型或封面格式声明时，必须全库 `grep` 全部章节 `.md` 与配图 `.html/.svg` 同步刷新并重绘/重编；单会话最多写 1～2 章（≤ 4～5 万字）防衰减；去 AI 味走**方案 B**（只杀翻译腔与空心段，不误杀政企地道术语）。
5. **确定性门禁先于人工放行 + 隐私边界**：封标前必过 `bid_quality_check.py --charts-html-dir` 与 `verify_docx.py --check-toc`（有 Word 的机器加 `--require-word`）；公共 Skill 永不存真实客户/企业涉密信息，涉密采购终稿须提醒用户在离线合规环境合册。

---

## 三档换挡执行路由（按项目复杂度做减法）

跑完 Stage 0 `extract_rfp.py` 后立即定档，不对小微标的强套重装流程：

| 档位 | 适用标的 | 必须执行 | 可直接跳过 |
| :--- | :--- | :--- | :--- |
| **`light`（轻量）** | 单系统适配、常规比选/询价、小额短周期 | 拆标红线与评分目录 → 精准撰写与 `★` 防火墙 → `bid_quality_check.py` + `build_docx.py` + `verify_docx.py` | 控标深研、书面澄清、多轮接力、复杂多轨出图、全套红队 |
| **`standard`（标准）** | 常规公开招标、多模块开发或系统改造 | 拆标 + 1 页 SSOT 基准 → 分章撰写 + 重点架构图 → 双源体检 + 1 轮红队对账 + 精排终验 | 非暗标/非涉密/无 Demo 演示时跳过对应专项 |
| **`heavy`（重装）** | 多系统整合重构、高预算旗舰标、涉密或含等保/密评/三测 | 全 7 阶段 4 门禁完整执行（含参考资料四维清洗、零历史红队 + Stage 5.5 横切指纹排雷、高清出图、Word 精排与页码复核） | 未触发暗标或现场 Demo 答辩的专项按需跳过 |

---

## 7 阶段 4 门禁工作流（支持任意阶段切入）

```mermaid
flowchart TD
    S0["Stage 0: extract_rfp.py 确定性拆标\n★/▲红线 · 合同底线 · 模块行数 · 档位定级"] --> G1{"Gate G1 人工拍板\nGo/No-Go · 硬承诺边界"}
    G1 --> S1["Stage 1: SSOT基准 + 评分镜像目录 + 风控隔离"] --> G2{"Gate G2 人工拍板\n锁定目录 · 商技边界"}
    G2 --> S2["Stage 2: 知识索引 & 历史资料四维清洗"] --> S3["Stage 3: 分章接力撰写\n★防火墙 · 方案B去AI味"]
    S3 --> S4["Stage 4: bid_quality_check.py 双源体检"] --> S5["Stage 5: 零历史红队纵审（最多1轮）"]
    S5 --> S55["Stage 5.5: extract_fact_matrix.py 横切排雷\n硬伤清零即 PASS 停手"] --> G3{"Gate G3 人工拍板\nP0/P1清零 · 商务回填"}
    G3 --> S6["Stage 6: 高清出图 + Word精排 + 统一终验\nrender_diagrams → build_docx → verify_docx --check-toc"] --> G4{"Gate G4 标后复盘\n真坑沉淀 05-pitfalls.md"}
```

> **存量项目切入**：已有初稿时直接从当前阶段（如 Stage 4 体检、Stage 5/5.5 审校或 Stage 6 出图排版）切入。

---

## 按需加载参考手册（只读当前阶段所需）

| 阶段 / 场景 | 参考文档 | 关联配置 / 模板 |
| :--- | :--- | :--- |
| **Stage 0～1 · 拆标、换挡、澄清与 SSOT** | [references/01-parsing-and-ssot.md](references/01-parsing-and-ssot.md) | [templates/ssot-baseline-template.md](templates/ssot-baseline-template.md)、[configs/project_ssot.example.json](configs/project_ssot.example.json) |
| **Stage 2～3 · `★` 防火墙、资料清洗与撰写** | [references/02-writing-protocol.md](references/02-writing-protocol.md) | [knowledge/README.md](knowledge/README.md)、[configs/base_forbidden_rules.json](configs/base_forbidden_rules.json) |
| **Stage 5～5.5 · 红队审校、停手规矩与横切排雷** | [references/03-redteam-audit-protocol.md](references/03-redteam-audit-protocol.md) | [configs/packs/xinchuang.json](configs/packs/xinchuang.json)（信创按需加载） |
| **按需触发 · 奥卡姆剃刀瘦身去重** | [references/03-redteam-audit-protocol.md](references/03-redteam-audit-protocol.md)（第四节） | 仅用户显式要求“奥卡姆剃刀/瘦身/去重”时加载，先诊断拍板再动刀 |
| **Stage 6 · 工业级出图与零弹窗 Word 精排** | [references/04-diagrams-and-docx-spec.md](references/04-diagrams-and-docx-spec.md) | `templates/diagrams/style-{A,B,D,C}-*.html`、[templates/reference-styles-spec.json](templates/reference-styles-spec.json) |
| **按需拓展 · Demo 答辩、封标与标后交底** | [references/06-defense-sealing-and-handover.md](references/06-defense-sealing-and-handover.md) | 仅需答辩/封标核验/标后交底时读取 |
| **全周期避坑错题本（通用 + 信创）** | [references/05-pitfalls.md](references/05-pitfalls.md) | [configs/standards_truth.json](configs/standards_truth.json) |

---

## 确定性脚本工具箱（`scripts/`，共 7 个）

全部支持 `--help` 与跨平台运行；前 4 个仅依赖 Python 3 标准库，后 3 个依赖 `requirements.txt`：

| 脚本 | 职责 | 核心用法 |
| :--- | :--- | :--- |
| `scripts/extract_rfp.py` | **Stage 0 确定性拆标**：提取 `★/▲`、合同约束原文、评分表与功能表精确行数 | `python3 scripts/extract_rfp.py --input <招标.docx> --out-md <核对骨架.md> --out-ssot-draft <ssot.draft.json>` |
| `scripts/index_materials.py` | 索引 `knowledge/` 与本地 `素材库/` 生成按需行区间索引 | `python3 scripts/index_materials.py --project-dir <项目目录>` |
| `scripts/bid_quality_check.py` | **9 合 1 双源体检**：同步扫正文与 `--charts-html-dir` 配图源码（默认 `--pack none` 通用模式；信创项目传 `--pack xinchuang`；`--profile-bloat` 输出篇幅遥测） | `python3 scripts/bid_quality_check.py --input-dir <正文目录> --charts-html-dir <配图HTML目录> --ssot-config <ssot.json> [--pack xinchuang] --out-md <报告.md>` |
| `scripts/extract_fact_matrix.py` | **Stage 5.5 七桶横切指纹**：汇总跨章数字/选型/悬空表图/配图全量文案与硬错/封面 XML/挂空附件与外部角色反向溯源（信创传 `--pack xinchuang`） | `python3 scripts/extract_fact_matrix.py --input-dir <正文目录> --charts-html-dir <配图HTML目录> --docx <成品.docx> --ssot-config <ssot.json> --rfp-md <核对骨架.md> [--pack xinchuang] --out-md <指纹表.md>` |
| `scripts/render_diagrams.py` | HTML/SVG 3x 高清出图、自动裁白边及黑白激光打印灰度对比度体检 | `python3 scripts/render_diagrams.py --input-dir <图源目录> --out-dir <charts>`；体检：`--audit-pngs <charts>` |
| `scripts/build_docx.py` | 零弹窗纯 OOXML 精排（`--cover-mode auto\|merged\|chapter\|none`、`--two-pass` 优先本机真实 Word 排版取页） | `python3 scripts/build_docx.py --input-dir <正文目录> --ssot-config <ssot.json> --charts-dir <charts> --out-docx <成品.docx> --mode final --cover-mode auto --two-pass` |
| `scripts/verify_docx.py` | **Word 统一终验门禁**：查图片防裁切、零 `updateFields` 弹窗、ECMA 表格、元数据与防 F9 误收目录，加 `--check-toc` 同步做目录页码逐条复核 | `python3 scripts/verify_docx.py --docx <成品.docx> --ssot-config <ssot.json> --check-toc --input-dir <正文目录> [--require-word]` |

---

## 高频红灯（触发即停）

| 常见偷懒借口 | 硬要求 |
| :--- | :--- |
| “为了留活口，在 `★` 工期/质保旁边加《前提条件确认表》或‘同步微调排期’” | 直接触碰附加条件废标红线 → `★` 100% 无条件响应，仅非 `★` 亮点走内部吸收弹性口径 |
| “修了一下合同一般条款里的质保/工期，不用再核原 `★` 条款” | 极易修漏撞破原 `★` 红线 → 凡涉及 `★` 条款的修改必须逐字双核，取严双口径兜底 |
| “模块清单很长目测个总数 / 顺手编几个压测值或英文表名” | 属数字失实或弄虚作假 → 数量必跑 `extract_rfp.py`，无源数据进 `【待补充】`，未交字典写中文逻辑对象 |
| “脚本全绿了 / 刚改完正文这几处，直接封标不用再审也不用改图” | 脚本拦不住跨章语义冲突与图内旧字 → 必全库 `grep` 联动配图源码，终稿必过 `extract_fact_matrix.py` + 零历史成品排雷 |
| “为去重把 15 分以上高分大章里评分点名的子项写‘详见第 X 章’” | 评委按单章打分直接判缺项掉档 → 高分大章必含子项须在本章自成完整闭环 |
| “刚审完 2 轮还是不放心，再换个模型从头到尾重审第 3、4 轮” | 陷入无限审校内耗、改出新错 → 严格遵守 [03-redteam-audit-protocol.md](references/03-redteam-audit-protocol.md) 停手规矩，硬伤清零即冻版 |
