---
name: tender-analysis
display_name: 灵燕标书·解析分析
display_name_en: Bid Analysis (Parse & Outline)
description: "分析招标文件：解析全文、提取要点与登记表、全扫废标条款、梳理评分办法与资格门槛、登记澄清清单、规划响应文件与投标目录。适用于：分析标书、解读招标文件、查废标风险、梳理评分办法、资格门槛、投标目录、要点提取、投标要准备哪些材料，公司资料库入库与检索——把历史标书、公司资料存进资料库（脱敏副本），按投标主体检索素材供写标书复用。用户要写整本标书时由入口技能路由到本技能做前置分析。"
description_zh: "标书分析环节：只分析不写正文——废标条款全扫、评分办法与资格门槛成表、澄清清单逐条带出处、响应文件与投标目录成形，分析结论可被写作环节直接承接。"
description_en: "Tender analysis stage: parse the full tender document, extract key points into registry tables, scan all disqualification clauses, map scoring criteria and eligibility thresholds, register clarifications with provenance, and plan response volumes and the bid outline. Analysis only — no body writing."
examples_zh:
  - "帮我分析这份招标文件，废标风险有哪些"
  - "把评分办法和资格门槛整理成表"
  - "规划这个项目的投标目录"
examples_en:
  - "Analyze this tender document and list the disqualification risks"
  - "Turn the scoring criteria and eligibility thresholds into tables"
  - "Plan the bid response outline for this project"
version: 2.9.2
author: 灵燕智能
---

# 解析、分析与目录（第零步–第三步）

开始前先载入入口技能 tender-writing-suite：红线、确认门、工作目录与回复口径
以它为准；本文件只讲本环节做法。

## 上游检查

产物落在当前工作目录 `work/`：

- `work/parse/sources.json` 缺失 → 从第一步开始；
- 已存在 → 解析已完成，从要点提取续接；
- `work/outline/tender-response-docs.md` 已存在 → 本环节已完成，载入
  tender-writing 进入写作准备。

## 第零步：单轮问答与体检（不进建书流程）

用户只要答案、不要标书（废标风险/资格门槛/评分办法/要备哪些材料）时走本步：
解析（同第一步，含来源确认）→ 读 @tender-writing-suite/references/evidence-rules.md
→ 按 @references/analysis-lite.md 出本次要用的登记表 → 同一命令产出只读分析报告
（分析阶段唯一交付面，见 @tender-review/references/review-workbench.md）→ 逐条带
出处直接回答，末尾点明已检查范围，提示「要生成完整投标文件，回复开始写标书」。
不做目录、不写正文、不合册；已出登记表全流程沿用，缺的第二步补齐。涉公司家底
按家底确认纪律先确认再答；判断不了再问一句。

## 第一步：解析招标文件

1. **来源确认**：多份文件先问清哪份是**主文件**（结构骨架基准）、其余各是什么
   角色（补遗/澄清/附录/无关）；不明确按最可能者先行并声明假设；同名不同扩展
   以 docx 为准。结果写 `work/parse/sources.json`（main / supplements /
   excluded）。
2. **并行解析**：同一条消息里对每份来源文件并行发
   `python3 scripts/parse_document.py "<文件路径>"`（幂等）。扫描件返回
   `[解析转写待办]` → 按 @references/transcribe-scans.md 誊录后重跑（超页数上限
   先停轮确认）。主文件失败→说清原因停止；补充文件失败→声明降级不可引用。
   素材文件（历史标书/公司资料）为 docx 的也在此一并解析。
   **不支持的附件格式不得静默跳过**：招标包内出现 `.xlsx/.xls`（报价表常见）
   等 `parse_document.py` 不收的格式时，用环境可用的表格工具读取，把表名/
   关键字段/金额结构摘进 analysis；做不到就在报告与指针里点名「该附件未入库，
   需人工提供或确认」，不许只在收尾提一句。
   **源文件是 `.doc`**：先转成 `.docx` 才能解析。**超过 5MB 的 `.doc` 脚本不自动转**
   （LibreOffice 转大文件可能很久都转不完）：脚本直接退出（退出码 2），请用户在 Word/WPS
   里另存为 `.docx`，这一步不要替用户自动化；转好后带 `--converted <那份 .docx>` 重跑
   解析。5MB 以内：脚本先找本机 LibreOffice，找到就自动转（超过 300 秒没转完或转换失败时，
   脚本会终止转换并退出，同样请用户另存后带 `--converted` 重跑）；没找到会列出检测到的 Office
   套件后退出（退出码 2）——由你选本机最可行的办法转成 `.docx`（Word、WPS、Pages 的
   自动化另存或导出，宿主自带的文档转换能力），转好后同样带 `--converted <那份 .docx>`
   重跑解析，来源登记与解析目录照原样走；都没有再请用户另存为 `.docx`。LibreOffice
   体积大、不少用户装不了，不要一上来就让用户安装。
   已经解析过且产物完好时，没有转换器也直接沿用。
3. **G1 门（异常门——仅异常时停轮）**：解析无警示且来源角色已决 → **不产报告
   不停轮**，直接进第二步（解析概况并入 G2 的报告与指针交付）；有解析警示
   （识别降级/可信度低/扫描件待誊录）或来源角色未决 → 待确认事项登记
   `work/analysis/clarifications.md`（编号与第二步续排），生成分析报告
   （`python3 tender-review/scripts/build_review.py --work work --pages report`）
   交付即停——交付链接用回显的 [交付链接]（分析报告页直链；服务未起时为静态文件
   路径），概况与警示全量在报告，对话只留指针。

## 第二步：要点提取

读 @tender-writing-suite/references/evidence-rules.md（执行前必读），按
@references/analysis-lite.md 产出四张登记表 + 废标全扫 + 澄清清单；收尾跑
`python3 tender-writing/scripts/check_writing.py --analysis` 校验
（coverage 与出处引用；`--work` 默认 `work`）。定位纪律：行号区间或关键词检索，**按区间定点读取，
不整读解析 md**。过 G2 门：刷新分析报告（正常路径的首次报告交付——第一节
概况表即解析结论；交付链接用 build_review 回显的 [交付链接]＝分析报告页直链，
评审台是 G3 起的确认面，勿拿评审台链接标成报告交付）；对话指针开头带解析概况一句（主文件/规模/识别方式），关键
要点（废标最严几条、评分框架、
资格硬门槛）在对话给结论级摘要（只述事实与出处，不作商业评价），六张分析表与
澄清清单全量只在报告；澄清处理用 `python3 tender-review/scripts/apply_review.py`
记录；未处理项默认先行（批注标注）。用户对分析的明确要求（要什么颗粒度、重点
关注什么）原话落 `work/用户要求.md`；追问本公司得分/资料缺口按家底确认纪律
先确认再答。

## 第三步：目录树

1. **响应文件分解**（@references/response-files.md）：划分结论（拟分 N 册及册
   名）必报——方案唯一也报；多方案或证据不明**停下来问一次**（用户刚说过
   「继续」也要问——那是对上一道门的答复，不是对拆分方案的选择）；只有用户
   明确说「你定/按你的判断」时才按最合理方案先行并声明理由。
2. **目录初稿**（@references/outline-generate.md + @references/outline-annotation.md）：
   每响应文件补全 `## 目录`、`## 来源标注`、`## 目录说明` 三段；来源 ID 只引用
   analysis 已有编号；树首固定 `- 封面`，其后 `- 目录`（合册机械生成）；骨架按
   评分表铺——评分项各成一章、要点拆分里每个要点一节、节名用原词。
3. **三道清理**（@references/outline-cleanup.md，①查漏补缺 → ②评分对齐 →
   ③走查定稿；无对应输入跳过并声明）；清理后跑
   `python3 tender-writing/scripts/check_writing.py --outline`
   对账（悬空/未引用来源 ID；评分项与每个要点的落点、废标条款的落点），点名了
   先改树。
4. **G3 门（评审台首建）**：先起服务
   `python3 tender-review/scripts/serve_review.py --work work`（用宿主的后台任务
   机制在单独一次工具调用里起），下一次工具调用再跑
   `python3 tender-review/scripts/build_review.py --work work`（不带
   `--pages report`）取回显的 [交付链接]（带 `?v=`），打开目录 tab 停轮等确认；
   用户改目录落盘后按增量走查回流（页面规程见
   @tender-review/references/review-workbench.md）。

**树格式红线**：每行 `- ` 开头、无编号前缀、每级缩进 2 空格、独立附件号条目
平级、不用代码块包裹——违反的行合册时不会被解析。

## 链尾 HARD-GATE

G3 交付并停轮收指针后，进入第四步写作准备：只载入 tender-writing 一个环节
技能。用户明确只要分析/体检（不要标书）时，第零步交付即止，不载入下一环。
