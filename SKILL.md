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

# 标书制作 Skill（`bid-writing-skill` V2.3）

> 面向政企招投标与系统集成/信创改造的**开源工程化标书编制框架**（支持 **Windows / macOS / Linux**）。核心引擎与具体公司、具体行业完全解耦；内置 `xinchuang`（政务信创改造）行业扩展包，可通过 `configs/packs/` 与 `knowledge/packs/` 扩展至任意行业。

**核心铁律（违反条文等于违反精神）**：
1. **`★` 实质性条款防附加条件与补丁回归红线铁律**：招标标 `★` 或纳入《符合性审查表》的硬条款（工期、地点、付款、质保年限与起算点、法定验收程序）**必须 100% 无条件正向响应**，严禁附加“前提条件确认表”、排期顺延保留或“以合同约定为准”触发废标；防过满承诺（“留活口”）**仅适用于非 `★` 自加工程亮点与外部依赖缓冲**，且须以我方主动内部吸收（Mock 解耦、仿真预演、总部增援）表述。**凡因响应审核意见修改涉及 `★` 条款的措辞，改完必须强制回头与原 `★` 条款逐字双核；合同一般条款与 `★` 条款存在时间差或宽严差时，优先采用取严双口径安全兜底，绝不允许修补一般条款时撞破 `★` 红线**。
2. **风控与正文物理隔离**：分值提示（如“18分”）、废标预警、内部策略与竞品分析仅留存于统筹台账，**严禁进入交付正文与配图源码**。
3. **绝不编造硬事实与模块数量**：资质号、软著、合同业绩、人员姓名/社保、实测数据及未移交源码/字典时的存量英文物理表名严禁编造；模块/菜单总数必须用 `scripts/extract_rfp.py` 确定性逐行计数，拒绝肉眼估数。
4. **写审物理隔离 ＋ 成品交付物零历史盲审硬门禁**：撰写正文的会话**禁止兼任终审裁判**，**严禁用“脚本全绿（`P0=0 / verify_docx PASS`）”替代最终审稿**；终审先由零历史独立只读 Subagent 输出四大必选板块（含《招标原文逐项对账表》与单列外部法规核查），**凡经过一轮或多轮补丁修订、在打最终交付包前，必须运行 `scripts/extract_fact_matrix.py`（建议加 `--rfp-md`）生成最终《全书硬事实横切指纹对账表（含全套配图文案与反向溯源桶）》，并派发 1 名零历史只读终审 Subagent，结合《招标原文核对骨架》与最终章节文本完成 1 轮高信噪比成品排雷**。
5. **长文分段接力防衰减**：单会话最多撰写 **1～2 个主章节（≤ 4～5 万字）**，后续章节换干净上下文，仅加载 `SSOT 基准表 + 当章评分镜像 + 命中卡片 + 相邻章衔接摘要`。
6. **确定性检查先于人工放行**：交付前必须跑通 `bid_quality_check.py`（含 `--charts-html-dir` 同步扫正文与配图源码）、`verify_docx.py`（零 P0 阻断）及 `verify_toc_pages.py`（成品重新排版后目录页码零偏差；有 Microsoft Word 的机器加 `--require-word`），禁止用“肉眼看过没问题”替代脚本校验。
7. **去 AI 味不搞一刀切**：按**方案 B 三级分诊**执行（保留地道政企公文语域，严守信息保真，仅对亮灯的翻译腔、空心大词段与套娃列表做局部靶向改写）。
8. **涉密与隐私边界**：公共 Skill 目录永不保存真实企业或项目涉密信息；涉密采购项目须提醒用户在合规离线环境完成最终涉密内容合册与印制。
9. **企业参考资料先四维清洗后精准吸收**：凡工作区提供历史项目、监理归档或企业制度资料（含 `.rar`/`.zip`/`.doc`），动笔前必须执行**内容、结构、语言表达、图表版式**四维解包体检（含内嵌原图抽检），输出白名单与黑名单并反哺 `project_ssot.json`。
10. **补丁广播与上下游联动铁律**：凡在改稿/审校期间修改任意硬数字、时限、否定句、技术选型或标准号，**禁止只改被点名的单章**——必须全库 `grep` 全部章节 `.md` 与配图 `.html/.svg` 源码，并按上下游联动清单（总体↔全图、适配/商密↔迁库/测试、保密↔应急、正文格式声明↔Word XML）同步刷新。

---

## 三档换挡执行路由（按项目复杂度做减法，防流程过重）

> **执行原则**：按标的复杂度与风险等级换挡，绝不对轻量小标强套重装流程；默认从 Stage 0 跑完 `extract_rfp.py` 判定档位后即锁定执行路径。

| 执行档位 | 适用标的典型特征 | 必须执行的精简动作 | 可直接跳过的模块 |
| :--- | :--- | :--- | :--- |
| **轻量档（`light`）** | 单系统轻量适配、常规比选/询价、短周期小额标的 | ① `extract_rfp.py` 抽提废标红线 + 评分镜像目录；② 聚焦正文精准响应与 `★` 防火墙；③ 跑通 `bid_quality_check.py` + `build_docx.py` / `verify_docx.py` | 跳过控标深研、书面澄清函、多轮分段接力、复杂多轨出图与独立红队全审 |
| **标准档（`standard`）** | 常规公开招标、多模块软件建设或系统适配改造 | ① Stage 0 `extract_rfp.py` + 控标快判 + 澄清草稿；② 锁定 1 页 SSOT 基准；③ 分章撰写 + 重点架构图；④ `bid_quality_check.py --charts-html-dir` + 1 轮红队逐项对账 + 精排终验 | 若招标未要求 Demo 演示、非暗标、非涉密，跳过对应专项模块 |
| **重装档（`heavy`）** | 多系统重构整合、高预算旗舰标、涉密采购、含等保/密评/三方测评同步或高违约金条款 | **全 7 阶段 4 门禁完整执行**：确定性拆标 + 标前控标澄清 + 参考资料四维清洗 + 分章接力撰写 + 9 合 1 双源体检 + 零历史四大板块独立红队（逐项对账 + 四级缺陷 + 外部法规核查 + CTO 防过满）+ 多样式高清出图 + 零弹窗精排 Word 终验；按需加载答辩/封标/交底手册 | 未触发暗标或现场 Demo 答辩的专项检查按需跳过 |

---

## 7 阶段 4 门禁工作流（支持任意阶段切入）

```mermaid
flowchart TD
    S0["Stage 0: extract_rfp.py 确定性拆标与精确计数\n★/▲红线 · 模块行数 · SSOT初稿 · 档位定级"] --> G1{"Gate G1 人工拍板\nGo/No-Go · 硬承诺边界 · 技术栈"}
    G1 --> S1["Stage 1: SSOT基准 + 赢标主线 + 评分镜像目录\n+ 补遗Diff + bid_date/行业禁词 + 风控台账隔离"]
    S1 --> G2{"Gate G2 人工拍板\n锁定目录 · 商技边界 · 防重分工"}
    G2 --> S2["Stage 2: 知识卡片索引 & 企业参考资料四维清洗\nindex_materials.py + 白名单/黑名单门禁"]
    S2 --> S3["Stage 3: 分章接力撰写\n★防火墙 + 法规/国标底线 + 深度六问 + 方案B去AI味"]
    S3 --> S4["Stage 4: 9合1确定性脚本双源体检\nbid_quality_check.py --charts-html-dir"]
    S4 --> S5["Stage 5: 零历史红队四大板块纵审\n逐项对账 + P0～P3 + 外部法规 + 架构边界防回归"]
    S5 --> S55["Stage 5.5: 全书横切合龙总校\nextract_fact_matrix.py 3页指纹表 → 横切总校官扫跨章/图文/封面言行"]
    S55 --> G3{"Gate G3 人工拍板\nP0/P1清零 · 真实商务/产品料回填"}
    G3 --> S6["Stage 6: 高清出图 + 零弹窗精排Word交付 + 终验\nrender_diagrams → build_docx --cover-mode → verify_docx"]
    S6 --> G4{"Gate G4 封标后沉淀\n真坑回写 references/05-pitfalls.md"}
```

> **存量项目切入规则**：若用户已在推进标书并产出部分初稿，跳过已完成阶段，直接从当前所在阶段（如 Stage 4 双源脚本体检、Stage 5 独立红队审校或 Stage 6 出图与 Word 精排）切入。

---

## 按需加载参考手册（Progressive Disclosure）

执行对应阶段前，**只读取当前阶段所需手册**，严禁开局一次性全读浪费上下文：

| 阶段 / 场景 | 必须读取的参考文档 | 关键配置 / 模板 |
| :--- | :--- | :--- |
| **Stage 0～1 · 拆标、换挡、标前侦察与统筹** | [references/01-parsing-and-ssot.md](references/01-parsing-and-ssot.md) | [templates/ssot-baseline-template.md](templates/ssot-baseline-template.md)、[configs/project_ssot.example.json](configs/project_ssot.example.json) |
| **Stage 2～3 · `★` 防火墙、国标底线、素材检索与撰写** | [references/02-writing-protocol.md](references/02-writing-protocol.md) | [knowledge/README.md](knowledge/README.md)、[configs/base_forbidden_rules.json](configs/base_forbidden_rules.json) |
| **Stage 5 · 独立红队四大板块与防回归审校** | [references/03-redteam-audit-protocol.md](references/03-redteam-audit-protocol.md) | [configs/packs/xinchuang.json](configs/packs/xinchuang.json)（按行业切换） |
| **按需触发 · 奥卡姆剃刀精简去重审查** | [references/03-redteam-audit-protocol.md](references/03-redteam-audit-protocol.md)（第四节） | 用户显式触发（“奥卡姆剃刀审查 / 标书瘦身 / 去重精简”）时加载，先诊断拍板再动刀 |
| **Stage 6 · 工业级出图与零弹窗 Word 精排** | [references/04-diagrams-and-docx-spec.md](references/04-diagrams-and-docx-spec.md) | `templates/diagrams/style-{A,B,D,C}-*.html`、[templates/reference-styles-spec.json](templates/reference-styles-spec.json) |
| **按需拓展 · Demo 答辩、物理封标与标后交底** | [references/06-defense-sealing-and-handover.md](references/06-defense-sealing-and-handover.md) | 仅在含 Demo/述标答辩、封标前人工终核或中标后交底时读取（常规撰稿 0 Token 占用） |
| **全周期避坑与复盘（通用 Part A / 信创 Part B）** | [references/05-pitfalls.md](references/05-pitfalls.md) | [configs/standards_truth.json](configs/standards_truth.json) |

---

## 确定性脚本工具箱（`scripts/`）

所有脚本均支持 `--help` 查看完整参数，支持 **Windows / macOS / Linux**，核心命令速查：

| 脚本 | 作用 | 典型调用方式 |
| :--- | :--- | :--- |
| `scripts/extract_rfp.py` | **Stage 0 确定性拆标与精确计数**：提取 `★/▲` 实质性条款、数字约束、评分表、功能表精确行数，输出对账骨架与 `project_ssot.draft.json` | `python3 scripts/extract_rfp.py --input <招标.docx> --out-md <核对骨架.md> --out-ssot-draft <ssot.draft.json>` |
| `scripts/index_materials.py` | 索引内置 `knowledge/` 与项目目录 `素材库/`，生成按需行区间 `.index.json` | `python3 scripts/index_materials.py --project-dir <项目目录>` |
| `scripts/bid_quality_check.py` | **9 合 1 双源确定性体检**：`★` 附加条件 P0 拦截、已废止国标/行标（如 `GM/T 0054-2018` / `GM/T 0115-2021`）P0 拦截、开源许可/闭源及受控桌面禁词（`XXL-JOB` / `iText` / `MapboxGL` / `静默注入`）、申威 `SW64` 多架构一致性、行业禁词、脏词泄露、方案 B 去 AI 味、语义重复与 N-gram 查重，支持 `--charts-html-dir` 同步扫描配图源码 | `python3 scripts/bid_quality_check.py --input-dir <正文目录> --charts-html-dir <配图HTML目录> --ssot-config <ssot.json> --pack xinchuang --out-md <报告.md>` |
| `scripts/extract_fact_matrix.py` | **Stage 5.5 全书硬事实横切指纹提取器（零依赖）**：将正文 + 全部配图源码 + Word 封面（及可选 `--rfp-md` 招标原文）压缩为 7 大横切桶《全书硬事实指纹表》（数字/时限、技术栈/国标/套件矩阵、悬空表/图引用、逐图数字指纹、正文格式宣称 vs Word 封面 XML、**桶 6 全套配图文案全量导出与字面硬错扫描**、**桶 7 挂空附件与网络域/外部角色词反向溯源**），专供零历史终审官扫雷 | `python3 scripts/extract_fact_matrix.py --input-dir <正文目录> --charts-html-dir <配图HTML目录> --docx <合订本.docx> --ssot-config <ssot.json> --rfp-md <核对骨架.md> --out-md <指纹表.md>` |
| `scripts/render_diagrams.py` | **工业级高清出图与灰度体检**：支持 A/B/D/C 样式 HTML/SVG 3x 渲染（跨平台自动探测 Chrome/Edge/Chromium）、自动裁白边、宽长比及黑白激光打印灰度对比度校验 | `python3 scripts/render_diagrams.py --input-dir <图表源目录> --out-dir <charts目录>`；体检：`--audit-pngs <charts目录> --save-gray-dir <灰度目录>` |
| `scripts/build_docx.py` | **零弹窗纯 OOXML 精排构建**：`--cover-mode auto\|merged\|chapter\|none`（单章自动剥离正副本与空白签字栏 + 增强型单章评标索引；涉密封面严格按国标左上角顶格三号黑体 16pt 无框直写 `机密★长期`）、`--two-pass` 预填充原生 TOC 与 `PAGEREF`（不写 `updateFields`/`dirty`）、`bid_date` 与元数据净化 | `python3 scripts/build_docx.py --input-dir <正文目录> --ssot-config <ssot.json> --charts-dir <charts目录> --out-docx <成品.docx> --mode final --cover-mode auto --two-pass` |
| `scripts/verify_docx.py` | **Word 终验门禁**：校验图片无裁切、无 `updateFields` 弹窗、表格 ECMA-376/重复表头/防断行、页码、零草稿/风控/`★`附加条件/行业禁词泄露与元数据净化 | `python3 scripts/verify_docx.py --docx <成品.docx> --ssot-config <ssot.json>` |
| `scripts/verify_toc_pages.py` | **目录页码独立复核**：把成品重新导出一次 PDF（优先真实 Microsoft Word），和 `.docx` 里缓存的目录页码逐条比对；页码对不上退出码 1，无法复核退出码 2。`--require-word` 要求必须由真实 Word 排版 | `python3 scripts/verify_toc_pages.py --docx <成品.docx> --input-dir <正文目录或单个.md> --require-word` |

> **跨平台环境提示**：`extract_rfp.py`（`.docx/.txt/.md`）、`index_materials.py`、`bid_quality_check.py` 仅依赖 Python 3 标准库；`build_docx.py`、`verify_docx.py`、`render_diagrams.py`（裁边/灰度体检）及 PDF 读页需安装 `requirements.txt`（`pip install -r requirements.txt` 或 `uv run --with-requirements requirements.txt`）。Windows/macOS/Linux 均可自动探测 Chrome/Edge 与 LibreOffice `soffice`（或通过 `CHROME_BIN` / `SOFFICE_BIN` 覆盖）。

---

## 反合理化对照表（Red Flags — 触发即停）

| 常见偷懒借口 | 真实后果与硬要求 |
| :--- | :--- |
| “为了防过满承诺，我在工期/质保条款旁边加一张《前提条件确认表》或写‘同步微调阶段排期’” | 直接触发《符合性审查表》“附加条件”一票废标 → **严守 `★` 实质性条款防火墙：`★` 100% 无条件响应，仅对非 `★` 亮点采用主动内部吸收弹性口径** |
| “模块清单很长，我目测一下写‘80 余个功能模块’就行” | 实测精确数量若为 67 个会被评委/红队当场抓穿数字失实 → **Stage 0 必须运行 `extract_rfp.py` 精确逐行计数** |
| “刚写完 7 章我顺手自己审一遍更快，或者只按章分头审完就封标” | 同源盲区 + 分章纵审看不到跨章数字打架（`≤1s` vs `≤1.5s`）、补丁漂移与配图旧数字 → **必须先纵审、补丁后跑 `extract_fact_matrix.py` 交由零历史「全书横切总校官」合龙** |
| “改完正文里的错词和过满承诺就行了，图不用管” | 已烘焙进 PNG/HTML 配图的旧词与死承诺会造成严重图文打架 → **必须跑 `bid_quality_check.py --charts-html-dir` 双源复验并重绘受影响配图** |
| “把‘赋能/闭环/抓手’全批量替换掉就算去 AI 味” | 破坏政企地道公文语域（如招标原话“闭环管理”） → **严格走方案 B：只杀 L1 翻译腔，对 L2 控密度查证据** |
| “为了显得专业我顺手补个 99.99% 压测值或英文表名” | 财政采购中虚构数据属“弄虚作假”禁入红线，自造表名极易穿帮 → **无源数据一律走 `【待补充】` 台账，未交字典一律写中文逻辑对象** |
| “单章导出顺手用合订本封面模板也没事” | 单章残留 `正本 / 副本` 与空白 `法定代表人` 签字栏易引发合并装订漏签废标 → **统一使用 `build_docx.py --cover-mode auto`** |
| “为了去重，我把 15 分以上高分大章里评分办法点名的某子项直接写‘详见第 X 章’” | 评委按单章独立打分时直接判缺项掉档 → **高分大章（≥15 分）评分点名的每个必含子项必须在本章自成完整技术闭环，严禁整段外甩** |
| “顺手把 `XXL-JOB / iText / MapboxGL` 或“静默注入根证书”写进信创架构很常见” | GPL/AGPL 许可冲突、闭源强制联网或被国产桌面 KYSEC/独立 NSS 库拦截 → **按 V2.1 开源与受控桌面红线替换为合规开源/国产组件与签名授权导入，并核对申威 `SW64` 多架构与现行密评标准** |
| “脚本全绿（`P0=0 / verify_docx PASS`）且刚才已经打完补丁了，直接打包封标吧” | 脚本抓不到语义矛盾、挂空附件与补丁引入的新破口 → **严守铁律 A：凡经补丁修订、打最终包前必须派发 1 名零历史只读终审 Subagent，输入最终指纹表（含桶 6/7）+ 招标骨架 + 最终正文做 1 轮成品排雷** |
| “按合同一般条款口径修了一下质保起算点/工期表述，不用再回头核 `★` 条款了” | 修补一般条款时极易无意撞破原 `★` 实质性红线引发废标 → **严守铁律 B：涉及 `★` 条款的任何改稿必须回头与原 `★` 逐字双核，存在时间/宽严差时采用取严双口径安全兜底** |
| “参考资料太杂或怕串台，干脆不看直接重写（或直接改名照抄）” | 不看丢企业工程血肉，照抄带入过期国标/冲突条款/脏图 → **先跑四维清洗输出白/黑名单并反哺 `project_ssot.json` 后精准嫁接** |
