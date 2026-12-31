---
name: tender-docx
display_name: 灵燕标书·整本交付
display_name_en: Bid Assembly & Delivery
description: "标书文档检查与整本交付（各节正文写好之后的环节；从招标文件做出整本标书由入口技能接手）：单独检查投标文件——查内容缺失、前后矛盾、金额验算，出文字结论加一张表；把逐节写好的正文自动编号合成整本 Word，实测目录页码，处理格式件前置分页与导出检查，输出收尾汇报；也管理公司版式——用户说「以后都按这个样式」时，把 Word 版历史标书读成版式规格表、确认后登记，后面的标书自动按它出，改版式用对话修订。只适用于招投标相关文档（标书、投标文件、响应文件）；与招投标无关的文档（总结报告、合同、通知等）的排版调整与格式统一不适用。适用于：单独检查投标文件、检查 Word 有没有缺失或前后矛盾、金额验算、文档检查，正文写好后合成整本、合成整本 Word、生成最终 Word、编章节页码、目录页码、导出 PDF、交付前检查、按公司标书样式出稿、版式读取、登记公司版式。还没开始写、要把招标文件做成一本能递交的标书（用户常说「把标书／响应文件整理成一本 Word」「做一份能直接递交的投标文件」）时由入口技能从头接手，本技能不接。"
description_zh: "标书交付环节：把逐节写成的正文合成整本 Word——章节编号与目录页码由整本自动生成，待办批注原样保留，导出「标题→页码」对照供评分索引表回填；内容要改回各节文件改，再生成一次整本。收尾逐条点名待办批注、素材异议与导出提醒，交付物口径=整本 Word 文档。"
description_en: "Bid assembly stage, after the sections are written: assemble section docx files into the final numbered volume with measured TOC page numbers, migrate pending comments, export a heading-to-page map, and deliver the closing report. Requests that start from a tender document and should produce a complete submittable bid (users say things like 'turn the tender or response file into one Word document' or 'make a bid document ready to submit') go to the entry skill from the start; this skill does not take them."
examples_zh:
  - "把各节合成整本并生成目录页码"
  - "合成整本 Word 后导出 PDF 预览"
  - "交付前检查一遍待办批注"
examples_en:
  - "Assemble all sections into the final volume with TOC page numbers"
  - "Export a PDF preview of the final Word document"
  - "Check pending comments before delivery"
version: 2.9.3
author: 灵燕智能
---

# 合册与交付（第七步）

开始前先载入入口技能 tender-writing-suite：红线与门行为以它为准；本文件只讲
合册与交付。环境依赖与工作目录约定同在入口技能。

## 上游检查

`work/body/<节>.docx`、`work/body/写作指引.md`、`work/body/关键事实与承诺.md`
是合册输入；节未全部完成 → 载入 tender-writing 回到第五步。`work/review/`
评审台与 G6 校验结果应在合册前刷新过（见 @tender-writing-suite/references/stage-gates.md
G6 条）；合册回显「先跑全局校验」时照办。

## 第七步：合册整本

```bash
python3 tender-docx/scripts/docx_toolkit.py assemble --work work
python3 tender-docx/scripts/docx_toolkit.py toc-pages "投标文件-<项目>-<公司>.docx" --pdf work/preview/预览.pdf --map work/pagemap.json
python3 tender-docx/scripts/docx_toolkit.py inspect --work work     # 整本检查（只读）：页码回填后跑，结果随收尾汇报交给用户
```

**成品落工作目录根目录**：单册 `投标文件-<项目>-<公司>.docx`，多册
`投标文件-<册名>-<项目>-<公司>.docx`（名字取自登记表与承诺清单；要简称带
`--project`/`--entity`）。

`--numbering`、`--toc-depth` 缺省跟登记的公司版式（没登记用 chapter 与 3 级）——
招标文件对编号、目录层级有要求时才明给，方案说明见 `--help`；`--flat-outline` 把节内
小标题摘出导航窗格（导航降噪用，
默认关——开了 F9 刷目录会丢二级以下条目）。`--map` 导出纯标题+层级+起止页的
pagemap（文档顺序）；有索引表加 `--backfill-index <节名>` 自动回填→重出整本→复测
至稳定（需先跑过一次新版 assemble）。**页码口径**（常规做法，招标文件另有要求时按招标的来）：封面/前置/目录不编页码，正文分节
自第 1 页起编。**整本是派生产物**：编号与目录页由合册机械生成、待办批注原样
迁移；改内容回节文件层改再合册（直接手改整本会被覆盖）；返回的警告逐条点名。

**合册前先核对招标格式件**：列数/标签/整表/列宽比例/合并格与原件对不上即拒绝合册
（入口红线 8；用户明确同意改结构的节加 `--allow-format-change` 放行）；超版心自动
等比缩宽、参考格式节（原件写明仅供参考/自拟）可拆合并/删空行。

`toc-pages` 是**实测→回填→复测**（默认至多 5 轮，`--max-rounds` 调）：
回填会改目录占行、正文跟着再漂，两轮实测一致才算完成；没收敛就整体回滚、不
写出错页码，并明确告诉用户本轮页码没测稳。收敛后顺带核对表格里「第X章」交叉引用（只报事实，章号写错或
章节增删未同步会被点名）。

**终稿字体固化（合册固定执行）**：theme 东亚字形补显式 + 样式层归一 + run 级
剥主题字体属性并固化 eastAsia——模板会被 skill 更新覆盖、拷入的历史标书 run 里
主题字体属性会顶掉显式设置，合册收尾统一固化。节内容里直写的杂字体（素材拷入的
微软雅黑/等线）归一到版式给这个位置定的字体，封面节与格式件节不动；标题段直挂的
列表编号（导航窗格里的圆点）一并剥除——回显 `[字体固化]` `[标题编号]` 两行。

版式：缺省用登记的公司版式（没登记用内置基准模板 `templates/base-template.docx`），
建节与合册回显 `[版式]` 一行点名用的是哪份。**招标明文排版要求是义务**：`work/analysis/
requirements-format.md` 有「四、明文排版要求」节时，建节与合册带 `--tender-format` 指它——
招标写明的项优先于公司版式，没写的照旧；写法错开工前被拦（退出码 2）；`--ignore-layout`
只关公司版式，招标要求照常生效；显式 `--template` 时不自动套（回显点名）。用户明说用
某份模板才传 `--template`，模板里的样式与页面设置原样沿用。模板缺 Normal／Heading 1-4
时脚本按内置样式补建并回显 `[模板标题样式]`（历史标书多是字体直写、没有标题样式，直接
拿来当模板就是这个情形）；用户要按公司样式，请先在模板里定义这些标题样式。
需重建模板时跑
`python3 tender-docx/scripts/make_template.py`。中文字体链路起建时自动归一；
用户模板带日文主题语言时建节回显 `[模板中文字体]` 一行，用户报「标题字体不对」
先看它。

## 版式与图片工具

- **页数压缩** `compact --docx <file> [--line-pt 22]`：正文段固定行距（exact）。
  大字号段、含图段、目录段受保护不可关（exact 行距会压扁 36pt 封面标题、把图裁成
  一条）。表格与页眉页脚不动。
- **图片方向核对** `image-scan --docx <file>`：导出全部内嵌图片的缩略图网格
  （带序号），人眼扫一遍核方向——证件方向自动判定不可靠；发现错向记序号，
  `image-rotate --docx <file> --index N --deg 90|180|270` 就地旋转（自动按新
  比例重算引用处 extent，不会拉伸变形）。

## 出图与图注

图示按写作指引图示列的计划出图：`diagram` 出真图（甘特/分层/流程/泳道/矩阵/数据——
模型只填 spec JSON，**工具由脚本选**，流程走 mermaid 自动排版）；整页架构图这类
天花板形态写 HTML/SVG 配宿主截图（先 `figure-style` 出 CSS 变量内联，字体跟整本
一致）。`diagram`/`figure-style` 的落盘路径须以 .png／.css 结尾（防呆，不是开关）。
题注用 `image --caption`，**题注不手写「图X-Y」前缀**——合册加 `--number-figures`
机械编号，正文引用写「见图1-1」，收尾按 inspect 的对账点名改（悬空引用、没人引用的
图题都会点名）。spec 字段、纸面字号与拆图、真图阶梯与边界：@references/figures.md。

## 文档检查（只读）

检查只负责发现：不改被检查的文件、不拦流程。输出是一行结论加一张表（位置、问题、依据、
确定还是疑似），用户要求修订时才动文件；检查表随收尾汇报原样贴给用户。`--json`／`--out`
是落盘路径，不是开关；**金额验算是重点**——读不出的格、认出是报价表却没有一行能验算成的
必须点名（不声不响地没查比误报更危险）。命令与全部检查项、整本对账、读表口径细则：
@references/document-check.md。**格式合规对照**（招标给了明文排版要求时合册后跑一次）：
`format-check --tender work/analysis/requirements-format.md 整本.docx --out work/格式合规.md`
——只比招标明说了的项，满足／不满足（点名差在哪）／读不出；有不满足也退出码 0，对照表
随收尾贴给用户（「招标要求 X、成品是 Y」），用户要改才动文件。

## 公司版式（按用户公司的样式出稿）

用户给一份 Word 版历史标书、说「以后都按这个样式」时，走**读取 → 确认 → 登记**三步。
登记之后建节、合册不用指定模板，自动按公司版式出——用户只通过对话表达意图，模板与
参数由你处理，不让用户碰（也不替用户手工写脚本搭模板）。

```bash
python3 tender-docx/scripts/docx_toolkit.py layout-read "历史标书.docx" --out work/版式规格.md
python3 tender-docx/scripts/docx_toolkit.py layout-adopt work/版式规格.md --source "历史标书.docx"   # 用户点头后登记
python3 tender-docx/scripts/docx_toolkit.py layout-show                      # 「现在用的什么版式」
python3 tender-docx/scripts/docx_toolkit.py layout-forget                    # 「别用公司版式了」
```

- **读取**（只读，不改被读取的文件；原件不复制——历史标书里有价格与人名）。
  `--out` / `--json` 是落盘路径，不是开关。
- **触发**：用户明说「按这个样式做」「这是我们公司的标准」才读；只说「这是历史
  标书」是给素材，读文字不读版式。
- **只收 .docx/.doc**：PDF 读不准字体与磅值，请用户给 Word 版。`.doc` 先转成 `.docx` 再读：
  5MB 以内本机有 LibreOffice 自动转，没有就由你选本机可用的办法转；**超过 5MB 不自动转**，
  请用户在 Word/WPS 里另存；转换超时/失败脚本会终止转换并退出，同样请用户另存。转好后对
  那份 `.docx` 重跑同一条命令（LibreOffice 体积大，不要一上来就让用户安装；「把文字抽出来
  重新拼成 docx 不算转换」与不规整文档的处置细则见 @references/company-layout.md「输入口径」）。
- **输出**：一行结论 + 分组规格表（项目｜取值｜依据｜确定/疑似）+ 事实行 + 封面文字
  逐行标记（→ = 像会变的字）+ 已检查范围。「依据」列写着样本数，转述时带上。读数按生效
  格式（直写→样式链→文档默认→主题），页边距与页码取正文所在节。
- **确认**：把表交给用户过目——读得准的照报，几种写法并存的（表里标「疑似」的）点名
  请用户挑，用户没说就按排在前面的出。
- **登记**：用户点头后跑 `layout-adopt`，**带上 `--source` 那份历史标书**——封面整页与页眉
  （logo／文字／横线）要从里面取件，不带则这两项「还没接上」（重登一次就能接）。规格表就是
  公司版式的本体，存在用户目录下；回显的生效项／需要看一眼的项／还没接上的项照实转告，末行
  「对用户怎么说」可以直接用。登记后建节、合册自动按它出；表格列宽跟版式走（只认「均分」
  形态）；招标给了格式件、封面样例、明文排版要求的仍按招标的来——编号、目录层级用
  `--numbering`、`--toc-depth` 明给。
- **对话修订**：用户说「标题改成黑体三号加粗」这类，用
  `layout-adopt <登记目录>/layout.md --set "标题一级=中文黑体、西文 Times New Roman｜三号（16 磅）｜加粗｜居中"`，
  取值写法跟规格表一致，写错会被拒收并给出这个项目的写法样例；直接改登记的规格表也行，
  下一次出稿按改后的表读。
- **这次不用**：用户说这份不按公司版式，建节、合册加 `--ignore-layout`（招标明文排版要求
  照常生效）；用户明说用某份模板才传 `--template`（传了就不按公司版式）。
- **读出什么报什么**：取值由用户确认。看着不合习惯的读数（标题跟正文同形、目录缩进打在
  文字里）也是用户公司的版式，照报并带上样本数；不替用户改良、不推荐「更好看」的写法。
  回显末尾的 `[下一步]`、`[取值]` 两行就是这几条纪律。
- 细则（读取清单、规格表示例、确定线、判读注意、登记目录与还没接上的项）：
  @references/company-layout.md。

## 人工修改与回流

节文件、写作指引、关键事实与承诺、目录树都是**普通文件**，可任意编辑器直改；
**评审页面是推荐的修改入口**（`tender-review/scripts/serve_review.py` 起服务后
页面直改，保存落盘出 diff 报告，规程见
@tender-review/references/review-workbench.md）。回流规则：改了节 .docx →
重新 `assemble`；改了目录树 → 重新 `assemble`（缺失节会被点名）；改指引/承诺 →
重跑 `tender-writing/scripts/check_writing.py` 对账。

**修改入口口径与停服务联动**：本地服务收尾即 `--stop` 关停，停后评审页面链接
失效——交付/收尾消息里修改与批注销号的入口只写 Word 批注（批注在文档里，不
依赖服务）；用户想用页面改，给离线文件路径（`work/review/评审台.html` 浏览器
直接打开）或重起服务命令——已停服务的链接别再当可用入口发给用户。

## 收尾汇报

- **递交前自检置顶**：全局校验的〔递交前自检〕块原样放最前——红灯逐条（缺的材料向
  用户点名）、人工核对清单（签字盖章、密封、份数这类脚本核不了的）原样列出；没跑过
  全局校验的先补跑；
- 各节完成情况、未写节及原因、整本 Word 文档（回显 `[交付文件]` 的路径按可点击的文件链接
  给出，有几册给几个）——**对话口径=整本 Word 文档，不说「合册」**（reply-style 硬规则 9）；
- **待办批注逐条点名**（缺什么/要用户定什么）；素材异议点名（节名 + 不符点 +
  建议）；图示计划 vs 实际产出对账；
- **文档检查表**：把 `inspect --work` 的表原样贴给用户（金额、版式、批注对账这几类），
  请用户定哪些要修——用户说修才回节文件改、重新生成整本；招标有明文排版要求的把
  格式合规对照表一并贴上；
- **沉淀建议**（口径见 @tender-writing-suite/references/reply-style.md，只列
  清单不擅动库）；
- **导出提醒（必报）**：不自动生成 PDF 交付稿——终稿前通常还要人工调整；交付 PDF 由
  用户定稿后从 Word/WPS 导出（目录域自动刷新），LibreOffice 导出的宋体被换黑体、只作
  内部预览（`toc-pages --pdf` 的预览即此类）。

## 链尾

交付完成，无下一环。用户提出改正文，或要求修订文档检查表里的某处 → 回
tender-writing 写作环节改节文件后重新合册（招标格式件的版式问题除外：表不能改，
提示用户手动处理）。**交付后用户补发材料**（证书、截图、扫描件等物理附件）同样回
tender-writing：先认出它属于哪个附件位（写作指引的【缺：…】与节内批注就是待补
清单），再按其「上游检查」的后补收尾清单贴进对应节并重新合册——不直接改成品文件。
