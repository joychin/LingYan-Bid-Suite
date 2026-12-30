#!/usr/bin/env python3
"""make_demo_shots.py — README 演示截图生成器（重出 docs/ 下六张图）。

用当前引擎从一份合成的招标文件做一本演示投标文件，再把封面、目录和四页正文截成图。
动作序列照入口 SKILL.md 的写作主链路：

    解析（chain_fixture 的合成招标文件）→ 目录树 / 写作指引 / 承诺清单
    → 建节（表格、甘特图、分层架构图；三个格式件节 copy-from 原件）→ 全局校验
    → 合册 → 目录页码实测 → 回填评分索引表 → 整本检查 → 转图、裁掉页底空白

主体「云澜市 / 星灵创科 / YLCG-2026-GK-0387」是 README 的虚构演示口径，与真实机构无关。

版式与资料登记目录一律指到临时目录，不读本机真实的公司版式登记——否则真实公司的封面
会被带进公开截图。缺省按内置版式出：合成招标文件里那句「正文仿宋」是给版式通道的测试用
的，开发机没装仿宋，截出来是替代字体，不代表用户看到的样子（要连招标排版要求一起套，
加 --tender-format）。

用法：python3 tests/make_demo_shots.py [--out docs] [--keep 目录] [--tender-format]
产物：docs/demo-{cover,toc,req-table,arch,gantt,team}.png。纯本地，不联网。
需要 python-docx 一族的运行依赖与本机 LibreOffice（目录页码实测靠它）。
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TK = ROOT / "tender-docx" / "scripts" / "docx_toolkit.py"
CW = ROOT / "tender-writing" / "scripts" / "check_writing.py"

PROJECT = "云澜市数据公式标注服务采购项目"
VENDOR = "星灵创科科技有限公司"
CODE = "YLCG-2026-GK-0387"
DATE = "二〇二六年十二月"
CHAPTERS = ("需求理解", "总体技术方案", "实施进度计划", "项目团队配置")
# 目录树顺序。目录之前的非封面节点是前置页（评分索引表按惯例排在目录前，不占章号）
# 目录树是平级的：带节文件的子节点照样按「第X章」往下编，挂两层并不会编成 5.1、5.2
NODES = ("封面", "评分索引表", "目录", *CHAPTERS, "其他资信资料", "授权委托书")
COPIES = {"评分索引表": "评分", "其他资信资料": "资信", "授权委托书": "授权"}   # 格式件节 → 解析行号区间键
TAGS = {  # 目录「来源标注」：每个来源编号都要挂到节点上，否则 --outline 报未引用
    "封面": "TPL-03", "评分索引表": "TPL-02", "需求理解": "SCORE-02", "总体技术方案": "SCORE-02",
    "实施进度计划": "SCORE-01, SCORE-02", "项目团队配置": "SCORE-01",
    "其他资信资料": "MAND-01, TPL-01", "授权委托书": "TPL-04",
}
BRIEF = {
    "封面": "项目名/投标人/日期", "目录": "每册章节清单页", "评分索引表": "评分因素与页码索引",
    "需求理解": "采购需求理解与逐条响应", "总体技术方案": "总体架构与本期建设内容",
    "实施进度计划": "总进度安排与关键里程碑", "项目团队配置": "团队构成与到岗安排",
    "其他资信资料": "单位概况表", "授权委托书": "法定代表人授权委托书",
}
DPI = 150
PAD = 56        # 裁白后四边留的像素（经验值：图外看着不贴边）
FOOT = 0.90     # 页底这一比例以下是页码，不进截图
SIDE = 0.112    # 左右各裁掉这一比例的页宽（经验值：版心从页宽 15% 起，留一点白）

# 截哪一页：文件名后缀 → 页内定位文字。封面取首页，目录取以「目录」起头的那页，
# 其余取含定位文字的最后一页（标题在目录页也出现一次，正文页在后）
SHOTS = {
    "cover": "投标文件",
    "toc": "目录",
    "req-table": "商务技术要求逐条响应",
    "arch": "总体技术架构",
    "gantt": "总体进度安排",
    "team": "团队构成",
}

GANTT = {"unit": "周", "tasks": [
    {"name": "进场准备与环境核查", "start": 0, "end": 1},
    {"name": "标注规范与口径词典编制", "start": 1, "end": 3},
    {"name": "试点批次标注", "start": 3, "end": 5},
    {"name": "试点质检与规范修订", "start": 5, "end": 6},
    {"name": "全量公式标注", "start": 6, "end": 11},
    {"name": "交叉复核与抽样审计", "start": 8, "end": 12},
    {"name": "公式资产入库与质量报告", "start": 11, "end": 12},
    {"name": "系统联调与回归测试", "start": 12, "end": 13},
    {"name": "培训、移交与整体验收", "start": 12, "end": 13},
]}
ARCH = {"layers": [   # 自上而下
    {"name": "服务层", "items": ["公式资产目录", "标注任务看板", "质量报告"]},
    {"name": "质检管控层", "items": ["规则校验", "交叉复核", "抽样审计"]},
    {"name": "标注作业层", "items": ["公式录入", "口径标注", "版本管理"]},
    {"name": "数据接入层", "items": ["政务数据源", "口径词典", "历史公式库"]},
]}


def p(text: str, style: str | None = None) -> dict:
    return {"text": text, "style": style} if style else {"text": text}


def table(header: list, rows: list) -> dict:
    return {"type": "table", "header": header, "rows": rows}


def bodies(tf: bool) -> dict:
    """各节正文（节名 → blocks）。数字只出自下面的承诺清单。"""
    return {
        "封面": [p("投标文件", "cover-title"), p(f"项目名称：{PROJECT}", "cover-sub"),
               p(f"招标编号：{CODE}", "cover-sub"), p(f"投标人：{VENDOR}（盖章）", "cover-sub"),
               p(DATE, "cover-sub")],
        "需求理解": [
            p(f"采购人本次采购数据公式标注服务，目标是把政务数据中分散的口径与计算规则，"
              "整理成可查、可复用、可追溯的公式资产。"),
            p("项目概况与理解", "h2"),
            p("本项目工期为合同签订之日起 90 日历天。数据公式的标注不是单纯的录入工作：同一条"
              "口径在不同业务系统里往往有几种写法，先统一口径、再批量标注，是按期交付的前提。"),
            p("基于这一判断，我们把 90 日历天分成「定规范、做试点、全量标注、验收移交」四段，"
              "前两段把口径争议解决在少量数据上，后面才敢放开批量作业。"),
            p("商务技术要求逐条响应", "h2"),
            p("我方对招标文件的商务技术要求逐条响应如下。"),
            table(["序号", "招标要求", "响应情况", "响应说明"], [
                ["1", "交付工期：自合同签订之日起 90 日历天内完成全部交付并通过验收", "完全响应",
                 "第 13 周末完成全量交付并通过整体验收，详见实施进度计划"],
            ] + ([["2", "排版要求：正文中文仿宋、西文 Times New Roman；标题一级中文黑体，小二（18 磅）",
                   "完全响应", "整本按招标文件第七章的排版要求出稿，递交前逐项对照"]] if tf else [])),
        ],
        "总体技术方案": [
            p("标注作业在一套四层的标注体系上完成，数据自下而上流动，逐层把关。"),
            p("总体架构", "h2"),
            p("四层自上而下见图2-1。"),
            p("本期建设内容", "h2"),
            p("各层的组成与作用见下表。"),
            table(["层次", "组成", "作用"], [
                ["服务层", "资产目录、任务看板", "提供检索与进度视图"],
                ["质检管控层", "规则校验、交叉复核", "标注准确率不低于 98%"],
                ["标注作业层", "公式录入、口径标注", "按规范作业，变更留痕"],
                ["数据接入层", "政务数据源、口径词典", "统一接入，口径有出处"],
            ]),
        ],
        "实施进度计划": [
            p("项目总工期 90 日历天，按 13 周编排，自合同签订并完成进场准备之日起算。"),
            p("总体进度安排", "h2"),
            p("进度按「先定规范、再做试点、后全量」的顺序编排：规范编制与试点标注首尾相接，"
              "试点结论直接修订规范；全量标注期间复核与审计同步进行，不等到最后集中返工。"
              "各阶段安排见图3-1。"),
            p("关键里程碑", "h2"),
            p("共设四个里程碑，每个里程碑都有可验收的交付物。"),
            table(["里程碑", "计划时点", "交付物"], [
                ["M1 标注规范定稿", "第 3 周末", "标注规范与口径词典"],
                ["M2 试点批次验收", "第 6 周末", "试点批次标注成果与质检报告"],
                ["M3 全量交付", "第 12 周末", "全量公式资产与质量报告"],
                ["M4 整体验收", "第 13 周末", "验收报告、培训记录与移交清单"],
            ]),
        ],
        "项目团队配置": [
            p("我方为本项目组建 12 人的专项团队，其中 2 人常驻采购人现场，负责需求对接、问题"
              "跟踪与培训。"),
            p("团队构成", "h2"),
            p("团队按「规范、作业、质量、现场」四类岗位配置，人员安排如下表。"),
            table(["岗位", "人数", "资历与经验", "本项目分工"], [
                ["项目经理", "1", "十年以上数据治理项目管理经验", "统筹计划、资源与对外沟通"],
                ["标注规范工程师", "2", "熟悉政务数据口径与指标体系", "编制标注规范与口径词典，裁定争议口径"],
                ["数据标注工程师", "5", "两年以上公式标注经验", "公式录入、口径标注与版本维护"],
                ["质量校验工程师", "2", "熟悉规则校验与抽样审计", "交叉复核、抽样审计与质量报告"],
                ["现场支持工程师", "2", "常驻采购人现场", "需求对接、问题跟踪与用户培训"],
            ]),
            p("到岗安排", "h2"),
            p("合同签订后 3 日历天内项目经理与现场支持工程师到岗，其余人员随阶段进场：规范"
              "工程师第 1 周到岗，标注工程师与质量工程师在试点开始前到岗。项目期间人员保持"
              "稳定，确需更换的，替换人员资历不低于原人员并事先报采购人同意。"),
        ],
    }


PROMISES = [  # 「事项｜值｜说明」：正文里的数字只从这里取
    ("项目名称", PROJECT, "招标文件 第一章"),
    ("投标主体", VENDOR, "用户对话拍板"),
    ("工期", "90 日历天", "招标文件 第二章"),
    ("项目团队人数", "12 人", "用户对话拍板"),
    ("现场常驻人数", "2 人", "用户对话拍板"),
    ("标注准确率", "不低于 98%", "用户对话拍板"),
]


def write_artifacts(work: Path, ranges: dict) -> None:
    """目录树 / 写作指引 / 承诺清单：按本演示的章节重写基线工作区里的那三份。"""
    nodes = [n.strip() for n in NODES]
    content = bodies(False)
    form = {n: ("正文编写" if n in content or n in CHAPTERS else "模板或附件填充") for n in nodes}
    why = {"封面": ("格式件", "TPL-03"), "目录": ("目录页（合册机械生成，不写节文件）", ""),
           "评分索引表": ("格式件", "TPL-02"),
           "其他资信资料": ("资格证明材料", "MAND-01"), "授权委托书": ("格式件", "TPL-04")}
    lines = ["# 响应文件：投标文件", "", "## 目录"] + [f"- {n}" for n in NODES]
    lines += ["", "## 来源标注"] + [f"- {n} :: {TAGS[n]}" for n in nodes if n in TAGS]
    lines += ["", "## 目录说明"]
    for n in nodes:
        reason, origin = why[n] if n in why else ("响应项", TAGS[n].split(", ")[0])
        lines.append(f"- {n} :: 交付形态={form[n]} | 归位理由={reason} | 理由来源={origin} | 概述={BRIEF[n]}")
    (work / "outline" / "tender-response-docs.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

    figures = {"需求理解": "表:商务技术要求逐条响应表", "总体技术方案": "图:总体技术架构（分层）",
               "实施进度计划": "图:实施进度计划（甘特）；表:关键里程碑", "项目团队配置": "表:项目团队配置表"}
    rows = []
    for n in nodes:
        if n in COPIES:
            a, b = ranges[COPIES[n]]
            mode, basis, src, gap = "格式跟随", TAGS[n], f"招标文件.docx L{a}-L{b}", "—"
            if n == "评分索引表":
                gap = "页码待整本生成后回填"
        else:
            mode = "推理撰写" if n in content else "—"
            basis, src, gap = TAGS.get(n, "—"), "—", "—"
            if n == "封面":
                gap = "排版页：项目名/投标人/日期；投标人值走承诺清单"
            elif n == "目录":
                gap = "目录页：合册机械生成，不建节"
        rows.append((n, mode, basis, src, figures.get(n, "—"), gap))
    (work / "body" / "写作指引.md").write_text(
        "| 节 | 模式 | 依据 | 素材 | 图示 | 缺口/备注 |\n|---|---|---|---|---|---|\n"
        + "".join("| " + " | ".join(r) + " |\n" for r in rows), encoding="utf-8")

    (work / "body" / "关键事实与承诺.md").write_text(
        "# 关键事实与承诺\n\n| 事项 | 值 | 说明 |\n|---|---|---|\n"
        + "".join(f"| {a} | {b} | {c} |\n" for a, b, c in PROMISES), encoding="utf-8")


def crop(pil):
    """裁到正文内容：先遮掉页底的页码，再找非白像素的上下边界，上下各留 PAD。左右按固定
    比例裁掉大部分页边距（版心约落在页宽 15%–85% 之间，各留一点白）——README 里两列排，
    每张只显示到 360 像素左右宽，留着整页宽等于把正文又缩小一截；六张同宽，比例一致。"""
    from PIL import Image, ImageChops, ImageOps
    w, h = pil.size
    gray = pil.convert("L")
    gray.paste(255, (0, int(h * FOOT), w, h))
    diff = ImageChops.difference(gray, Image.new("L", pil.size, 255)).point(lambda v: 255 if v > 28 else 0)
    box = diff.getbbox()
    if not box:
        return pil
    _, y0, _, y1 = box
    out = pil.crop((int(w * SIDE), max(0, y0 - PAD), w - int(w * SIDE), min(h, y1 + PAD)))
    return ImageOps.expand(out, border=1, fill=(208, 217, 224))


def flatten(v, out: dict) -> None:
    """pagemap.json → {标题: 页码}（不依赖它的嵌套形态）。"""
    if isinstance(v, dict):
        for k, x in v.items():
            if isinstance(x, (int, str)) and not isinstance(x, bool) and isinstance(k, str):
                out.setdefault(k, x)
            else:
                flatten(x, out)
    elif isinstance(v, list):
        for x in v:
            flatten(x, out)


def main() -> int:
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description="README 演示截图生成器（出 docs/ 下六张图）")
    ap.add_argument("--out", default=str(ROOT / "docs"), help="截图输出目录（缺省 docs/）")
    ap.add_argument("--keep", default="", help="把工作区留在这个目录里（缺省用完即删）")
    ap.add_argument("--tender-format", action="store_true",
                    help="连招标文件的明文排版要求一起套（开发机没装仿宋，截图字体是替代的）")
    a = ap.parse_args()

    sys.path.insert(0, str(ROOT / "tests"))
    import chain_fixture as cf   # 夹具：合成招标文件 + 基线工作区（隔离环境沿用它的口径）

    base = Path(a.keep) if a.keep else Path(tempfile.mkdtemp(prefix="demo-bid-"))
    base.mkdir(parents=True, exist_ok=True)
    env = cf._iso_env(base)

    def run(label: str, *args, check: bool = True) -> str:
        r = subprocess.run([sys.executable, "-B", *map(str, args)], capture_output=True,
                           text=True, errors="replace", env=env)
        out = (r.stdout + r.stderr).strip()
        print(f"[{label}] 退出码 {r.returncode}")
        if check and r.returncode != 0:
            raise SystemExit(f"{label} 失败：\n{out[:1500]}")
        return out

    try:
        s = cf.seed(base)
        work, ranges, tf = s["work"], s["ranges"], a.tender_format
        fmt = (("--tender-format", work / "analysis" / "requirements-format.md") if tf else ())
        write_artifacts(work, ranges)
        cf.write_decisions(work, gates=("G1", "G2", "G3", "G4", "G6"))
        cf.open_panel(work)                      # 首开进度面板（写节闸）

        figs = work / "figures"
        figs.mkdir(exist_ok=True)
        for kind, spec, name in (("gantt", GANTT, "实施进度计划"), ("layered", ARCH, "总体技术架构")):
            (figs / f"{name}.json").write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
            run(f"出图 {name}", TK, "diagram", figs / f"{name}.png", "--kind", kind, "--spec", figs / f"{name}.json")

        body = work / "body"
        shots = {"总体技术方案": [("四层自上而下见图2-1", figs / "总体技术架构.png", "总体技术架构")],
                 "实施进度计划": [("进度按「先定规范、再做试点、后全量」", figs / "实施进度计划.png", "实施进度计划")]}
        content = bodies(tf)
        for name in CHAPTERS:
            sec = body / f"{name}.docx"
            bj = base / f"{name}.json"
            bj.write_text(json.dumps(content[name], ensure_ascii=False), encoding="utf-8")
            run(f"建节 {name}", TK, "create", sec, "--title", name, "--body", bj, "--ignore-layout", *fmt)
            for anchor, img, caption in shots.get(name, ()):
                view = run(f"读 {name}", TK, "read", sec)
                nums = [int(m.group(1)) for m in re.finditer(r"^\[P(\d+)\](?:（[^）]*）)?(.*)$", view, re.M)
                        if m.group(2).startswith(anchor)]
                if not nums:
                    raise SystemExit(f"{name} 里找不到锚点段「{anchor}」：\n{view[:800]}")
                run(f"插图 {img.name}", TK, "image", sec, "--img", img, "--after-para", f"P{nums[0]}",
                    "--caption", caption)
        cover = body / "封面.docx"
        cj = base / "封面.json"
        cj.write_text(json.dumps(content["封面"], ensure_ascii=False), encoding="utf-8")
        run("建节 封面", TK, "create", cover, "--title", "封面", "--body", cj, "--ignore-layout", *fmt)
        for name, key in COPIES.items():
            sec = body / f"{name}.docx"
            lo, hi = ranges[key]
            run(f"建节 {name}", TK, "create", sec, "--title", name, "--ignore-layout", *fmt)
            run(f"拷原件 {name}", TK, "copy-from", s["tender"], sec, "--lines", f"L{lo}-L{hi}",
                "--parse", s["parse"])

        print(run("全局校验", CW, "--work", work, "--json", work / "review" / "check-result.json", check=False))

        def assemble() -> Path:
            out = run("合册", TK, "assemble", "--work", work, "--ignore-layout", "--number-figures",
                      "--project", "云澜市数据公式标注服务", "--entity", "星灵创科", *fmt)
            m = re.search(r"^\[交付文件\] (.+)$", out, re.M)
            if not m:
                raise SystemExit(f"合册回显里没有 [交付文件] 行：\n{out[:1500]}")
            return Path(m.group(1).strip())

        def measure(book: Path) -> None:
            run("目录页码", TK, "toc-pages", book, "--pdf", work / "preview" / "预览.pdf",
                "--map", work / "pagemap.json")

        book = assemble()
        measure(book)
        pages: dict = {}
        _pm = json.loads((work / "pagemap.json").read_text(encoding="utf-8"))
        if isinstance(_pm, dict) and isinstance(_pm.get("entries"), list):
            pages = {e["title"]: e["page"] for e in _pm["entries"] if e.get("title")}
        else:
            flatten(_pm, pages)
        index = body / "评分索引表.docx"
        # 原件第二行是横跨两列的组行（一、履约能力），不能往合并区里写：数据写第三行，
        # 行不够由引擎克隆一行出来（格式件只填空格、不加列，列数与标签不变）
        page = lambda title: str(next(v for k, v in pages.items() if title in k))   # noqa: E731
        for cell, val in (("T1R3C2", "项目团队配置"), ("T1R3C3", page("项目团队配置"))):
            run(f"回填评分索引表 {cell}", TK, "revise", index, "--cell", cell, "--text", val)
        run("评分索引表增一行", TK, "revise", index, "--cell", "T1R3C3", "--mode", "insert_after")
        for cell, val in (("T1R4C1", "2"), ("T1R4C2", "需求理解、总体技术方案、实施进度计划"),
                          ("T1R4C3", page("需求理解"))):
            run(f"回填评分索引表 {cell}", TK, "revise", index, "--cell", cell, "--text", val)
        book = assemble()
        measure(book)
        print(run("整本检查", TK, "inspect", "--work", work, check=False))

        import pypdfium2 as pdfium
        pdf = pdfium.PdfDocument(str(work / "preview" / "预览.pdf"))
        texts, images = [], []
        for i in range(len(pdf)):
            page = pdf[i]
            texts.append(page.get_textpage().get_text_bounded())
            images.append(page.render(scale=DPI / 72).to_pil().convert("RGB"))
        pick = {"cover": 0,
                "toc": next(i for i, t in enumerate(texts) if t.strip().startswith("目录"))}
        for key, needle in SHOTS.items():
            if key not in pick:
                pick[key] = max(i for i, t in enumerate(texts) if needle in t.replace(" ", ""))
        out = Path(a.out)
        out.mkdir(parents=True, exist_ok=True)
        for key, i in pick.items():
            im = crop(images[i])
            im.save(out / f"demo-{key}.png", optimize=True)
            print(f"[截图] demo-{key}.png ← 第 {i + 1} 页，{im.size[0]}×{im.size[1]}")
        print(f"[完成] 整本 {len(pdf)} 页：{book}")
    finally:
        if not a.keep:
            shutil.rmtree(base, ignore_errors=True)
        else:
            print(f"[工作区] {base}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
