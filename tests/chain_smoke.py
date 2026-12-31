#!/usr/bin/env python3
r"""chain_smoke.py — 写作主链路电池（C 批）：按入口 SKILL.md 规定的动作序列把整条链真跑一遍。

测的是「交接面」——不是单条命令的行为（那是 engine_smoke 的事），而是「按文档规定的
顺序把整条链跑下来，下游读得上游」：解析产物 → 来源确认 → 门闸顺序（目录未建禁合册、
面板未首开禁写节）→ copy-from 行号交接 → 承诺对账 → 合册（指纹/明文排版要求）→
目录页码实测 → 整本检查 → 脱敏 → 评审台服务起停 → 整本指纹对账 → 附件后补收尾
→ 用户要求复印（agent 写、agent 读的那份文件，脚本抄到两个必经位置）。

模型产出的语义件（登记表/目录树/指引/承诺清单）由 chain_fixture 出合格基线
（真机=模型写，电池=夹具顶上，同 evals 台架共用）；其余每步走真实命令行
（同模型使用方式）。发版前随 engine_smoke 一起跑；增删环节交接面时先补这里。

C01 解析产物落在约定位置                C02 上游缺失即停（目录未建禁合册）
C03 写节闸：面板未首开拒写              C04 首开进度面板（第五步首动作）
C05 闸后建节放行                        C06 格式件 copy-from 正路 + 单节自查
C07 其余格式件节（合并格填空/方框）     C08 自建节（明文排版要求 + 报价表）
C09 全局校验（承诺对账 + JSON 落盘）    C10 承诺值漏落被拦（红线 1 事后闸）
C11 合册（成品落工作目录根目录＋指纹落盘）   C12 整本读回（明文排版生效/内容齐/编号）
C13 目录页码实测（缺 LibreOffice 优雅跳过，本机有则断言实测页码）
C14 明文排版对照（format-check 只读）   C15 整本检查零发现
C16 脱敏交接（保存即无痕 + 清理副本）   C17 评审台刷新 + 服务起停（交付前必停）
C18 整本被手工改 → 检查点名（指纹对账跨环节成立）
C19 附件后补收尾（交付后补发证书：壳节贴图→删贴入位行→重新合册→检查不再点名）
C20 用户要求复印（五种校验结论前印一遍＋批次提示词内联；无这份文件时输出不变）
C21 评分驱动形态的分析登记表新列（拆分词组／满分档须是原文、落点形态与废标两列枚举、参数键）
C22 目录落点对账（评分项有落点、要点原词在对应章下、挂错评分项拦、废标条款按核对方式要落点）
C23 派发批次带评分（分值／要点／满分档／本节要点；正文干净的要求；页面数据与徽章）
C24 篇幅跟分值走（每分字数不到其他方案项中位数一半的点名）
C25 评分索引表（缺行、页码为空给提示，带可 revise 的格坐标）
C26 递交前自检（壳节红灯／有效期／报价上限／负偏离／报价空格三态、人工清单、JSON、指令句；
    自检明细不带内部编号——按设计原样进收尾汇报）
C27 阴性对照（登记表是旧形态时：校验回显、JSON、批次提示词都不出现新内容）
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import chain_fixture as fx  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tender-writing" / "scripts"))
import check_writing as cwmod  # noqa: E402  （纯函数单测：承诺数字+单位匹配）
TK = [sys.executable, "-B", str(ROOT / "tender-docx" / "scripts" / "docx_toolkit.py")]
CW = [sys.executable, "-B", str(ROOT / "tender-writing" / "scripts" / "check_writing.py")]
BR = [sys.executable, "-B", str(ROOT / "tender-review" / "scripts" / "build_review.py")]
SV = [sys.executable, "-B", str(ROOT / "tender-review" / "scripts" / "serve_review.py")]
SP = [sys.executable, "-B", str(ROOT / "tender-sanitize" / "scripts" / "strip_metadata.py")]
BD = [sys.executable, "-B", str(ROOT / "tender-writing" / "scripts" / "build_dispatch.py")]

# C24 用：把售后服务方案的一个要点节补到与分值相称的篇幅（约 330 字，全是可核对的事实句）
LONG_TEXT = ("现场支持人员每天巡检标注平台运行状态，发现异常当日报送采购人；每周提交一份现场工作记录，"
             "列明本周完成的任务包数量、质检发现的问题与处理结果；每月与采购人召开一次例会，对齐下一个月的"
             "任务排期与数据交付节奏。采购人临时提出的数据抽检、问题数据回溯、标注规则调整等需求，现场人员"
             "在接到通知后半个工作日内响应，需要平台侧配合的在两个工作日内给出处理方案。现场人员交接时办理"
             "书面交接清单，包括账号权限、在办事项与遗留问题，交接完成前原人员不得撤离。")

PASS, FAIL = [], []
WORK = Path(tempfile.mkdtemp(prefix="chain-smoke-"))
NO_LAYOUT = WORK / "版式登记"   # 版式/资料登记目录的隔离值：不读本机真实登记（与 engine_smoke 同口径）
NO_MATERIAL = WORK / "资料库"


def check(name, cond, detail=""):
    (PASS if cond else FAIL).append(f"{name}{(' — ' + detail) if detail and not cond else ''}")


def _env():
    return dict(os.environ, PYTHONDONTWRITEBYTECODE="1",
                TENDER_LAYOUT_HOME=str(NO_LAYOUT), TENDER_MATERIAL_HOME=str(NO_MATERIAL))


def _run(cmd, *a):
    r = subprocess.run(cmd + [str(x) for x in a], capture_output=True, text=True,
                       errors="replace", env=_env())
    return r.returncode, (r.stdout + r.stderr).strip()


def tk(*a):
    return _run(TK, *a)


def cw(*a):
    return _run(CW, *a)


def body(name, blocks) -> Path:
    p = WORK / f"{name}.json"
    p.write_text(json.dumps(blocks, ensure_ascii=False), encoding="utf-8")
    return p


def media_count(docx_path: Path) -> int:
    """节/整本里内嵌图片的张数（word/media/ 条目数）。"""
    with zipfile.ZipFile(docx_path) as z:
        return sum(1 for n in z.namelist() if n.startswith("word/media/"))


def comment_count(docx_path: Path) -> int:
    """comments 部件里的批注体条数（没有该部件=0）。"""
    with zipfile.ZipFile(docx_path) as z:
        if "word/comments.xml" not in z.namelist():
            return 0
        return z.read("word/comments.xml").decode("utf-8").count("<w:comment ")


def get(url):
    """环回请求不走系统代理（Windows 兼容清单口径）。"""
    op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    with op.open(url, timeout=5) as r:
        return r.read().decode("utf-8"), r.status


def rezip_add_para(docx_path: Path, text: str) -> None:
    """把整本 docx 重写 zip 并在正文尾部追加一段（模拟用户拿到整本后手工改动）。"""
    with zipfile.ZipFile(docx_path) as z:
        items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(docx_path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in items:
            if name == "word/document.xml":
                data = data.decode("utf-8").replace(
                    "</w:body>", f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body>").encode("utf-8")
            z.writestr(name, data)


def main() -> int:
    base = WORK / "w-chain"
    s = fx.seed_parse(base)
    work, tender, parse = s["work"], s["tender"], s["parse"]

    # ---- C01 解析产物落在约定位置（work/parse/<文件名>/ 四件套）----
    arts = ["招标文件.md", "招标文件.outline.json", "招标文件.meta.json", "招标文件.elements.json"]
    check("C01 解析产物四件套落在 parse/<文件名>/", all((parse / a).is_file() for a in arts),
          str(sorted(p.name for p in parse.iterdir())))
    check("C01b 解析 md 带项目名称标签行", fx.PROJECT in fx.read_parsed_md(work, tender))
    sources = json.loads((work / "parse" / "sources.json").read_text(encoding="utf-8"))
    check("C01c 来源确认单主文件正确", sources.get("main") == "招标文件.docx")

    # ---- C02 上游缺失即停：目录树没写就合册（步序锁定）----
    code, out = tk("assemble", "--work", work)
    check("C02 目录未建禁合册（点破先完成目录树）",
          code == 1 and "目录文件不存在" in out, f"exit={code} out={out[:200]}")

    # ---- C03 写节闸两段：评审台未建 → 先补 G3；评审台在、面板未首开 → 给首开命令 ----
    code, out = tk("create", work / "body" / "封面.docx", "--title", "封面")
    check("C03 评审台未建禁建节（退出码 2、指回 G3 不抛栈）",
          code == 2 and "[写节被拦]" in out and "评审台未首建" in out and "Traceback" not in out,
          f"exit={code} out={out[:200]}")
    (work / "review" / "评审台.html").write_text("<html></html>", encoding="utf-8")
    code, out = tk("create", work / "body" / "封面.docx", "--title", "封面")
    check("C03b 评审台在、面板未首开：给首开命令", code == 2 and "--open-progress" in out,
          f"exit={code} out={out[:200]}")
    (work / "review" / "评审台.html").unlink()  # 撤掉假评审台，让 C04 走真构建

    # ---- （夹具顶上模型语义产物）----
    fx.seed_artifacts(s)

    # ---- C04 首开进度面板（第五步首动作：build_review --open-progress）----
    code, out = _run(BR, "--work", work, "--open-progress")
    check("C04 首开面板落评审台/首开标记/面板链接回显",
          code == 0 and (work / "review" / "评审台.html").is_file()
          and (work / "review" / ".progress-opened").is_file() and "面板" in out,
          f"exit={code} out={out[:200]}")

    # ---- C05 闸后建节放行（封面）----
    code, out = tk("create", work / "body" / "封面.docx", "--title", "封面", "--body",
                   body("b-cover", [{"text": fx.PROJECT, "style": "cover-title"},
                                    {"text": f"投标人：{fx.VENDOR}", "style": "cover-sub"}]))
    check("C05 面板首开后建节放行", code == 0 and (work / "body" / "封面.docx").is_file(),
          f"exit={code} out={out[:200]}")

    # ---- C06 格式件 copy-from 正路：评分索引表（拷原件→填页码→插行→单节自查）----
    r1, r2 = s["ranges"]["评分"]
    sec = work / "body" / "评分索引表.docx"
    code, out = tk("create", sec, "--title", "评分索引表", "--body",
                   body("b-score", [{"text": "本表按评审细则逐项标注响应位置。"}]))
    check("C06a 建节", code == 0, out[:200])
    code, out = tk("copy-from", tender, sec, "--lines", f"L{r1}-L{r2}", "--parse", parse)
    check("C06b 按动态行号拷入格式件", code == 0 and "已拷贝" in out, f"exit={code} out={out[:200]}")
    fills = [("T1R3C2", "技术方案"), ("T1R3C3", "5")]
    codes = [tk("revise", sec, "--cell", c, "--text", t)[0] for c, t in fills]
    codes.append(tk("revise", sec, "--cell", "T1R3C1", "--mode", "insert_after")[0])
    codes += [tk("revise", sec, "--cell", c, "--text", t)[0]
              for c, t in (("T1R4C1", "2"), ("T1R4C2", "服务方案"), ("T1R4C3", "9"))]
    check("C06c 格式件只填不改（填空/插行全放行）", all(c == 0 for c in codes), str(codes))
    code, out = cw("--work", work, "--section", sec)
    check("C06d 拷原件填空的节通过单节自查", code == 0 and "[校验通过]" in out,
          f"exit={code} out={out[:300]}")

    # ---- C07 其余格式件节：其他资信资料（合并格填空）、授权委托书（方框）----
    r1, r2 = s["ranges"]["资信"]
    sec2 = work / "body" / "其他资信资料.docx"
    ok = tk("create", sec2, "--title", "其他资信资料")[0] == 0 \
        and tk("copy-from", tender, sec2, "--lines", f"L{r1}-L{r2}", "--parse", parse)[0] == 0 \
        and tk("revise", sec2, "--cell", "T1R1C2", "--text", fx.VENDOR)[0] == 0 \
        and tk("revise", sec2, "--cell", "T1R2C3", "--text", "91440300MA0000000X")[0] == 0 \
        and tk("revise", sec2, "--cell", "T1R3C3", "--text", "共 12 人")[0] == 0
    r1, r2 = s["ranges"]["授权"]
    sec3 = work / "body" / "授权委托书.docx"
    ok = ok and tk("create", sec3, "--title", "授权委托书")[0] == 0 \
        and tk("copy-from", tender, sec3, "--lines", f"L{r1}-L{r2}", "--parse", parse)[0] == 0
    check("C07 合并格填空与方框拷贝全链通过", ok)
    code, out = cw("--work", work, "--section", sec2)
    check("C07b 其他资信资料单节自查通过", code == 0 and "[校验通过]" in out,
          f"exit={code} out={out[:300]}")

    # ---- C08 自建节（技术方案）：明文排版要求接线 + 承诺数字 + 报价表 ----
    code, out = tk("create", work / "body" / "技术方案.docx", "--title", "技术方案",
                   "--tender-format", s["reqfmt"],
                   "--body", body("b-tech", [
                       {"text": "本项目工期为 90 日历天，自合同签订之日起算，投入项目团队 12 人，"
                                "覆盖数据标注、质检校验与交付验收全过程。"},
                       {"text": "投标报价 1980000 元（含税），包含数据标注服务与实施与验收服务两部分"
                                "费用，报价明细如下表所示。"},
                       {"text": "实施计划", "style": "h2"},
                       {"text": "项目按三个阶段推进：准备阶段完成数据规范对接与标注规范评审，标注阶段"
                                "完成批量标注与双人交叉质检，验收阶段配合采购人完成成果验收。"},
                       {"type": "table", "caption": "报价一览表",
                        "header": ["项目", "单价", "数量", "合价"],
                        "rows": [["数据标注服务", "900 元", "2000", "1800000 元"],
                                 ["实施与验收服务", "180000 元", "1", "180000 元"],
                                 ["合计", "—", "—", "1980000 元"]]}]))
    check("C08 自建节带明文排版要求通过", code == 0, f"exit={code} out={out[:300]}")

    # ---- C09 全局校验（第六步）：承诺对账 + 查重 + 格式件比对 + JSON 落盘 ----
    code, out = cw("--work", work)
    check("C09 全局校验通过", code == 0 and "[校验通过]" in out, f"exit={code} out={out[:500]}")
    code, out = cw("--work", work, "--json", work / "review" / "check-result.json")
    j = json.loads((work / "review" / "check-result.json").read_text(encoding="utf-8")) \
        if (work / "review" / "check-result.json").is_file() else {}
    check("C09b 校验结果 JSON 落盘（进度面板读它）",
          code == 0 and bool(j), f"exit={code} keys={list(j)[:6] if isinstance(j, dict) else type(j)}")

    # ---- C10 承诺值漏落被拦（红线 1 的事后闸：清单值没落进任何正文）----
    promise = work / "body" / "关键事实与承诺.md"
    orig = promise.read_text(encoding="utf-8")
    promise.write_text(orig.replace("90 日历天", "120 日历天"), encoding="utf-8")
    code, out = cw("--work", work)
    check("C10 承诺值没落进正文被拦下（退出码 1、点名事项）",
          code == 1 and "承诺值未落进任何正文" in out, f"exit={code} out={out[:400]}")
    promise.write_text(orig, encoding="utf-8")
    code, out = cw("--work", work)
    check("C10b 恢复清单后校验回到通过", code == 0, f"exit={code} out={out[:300]}")

    # ---- C11 合册（第七步）：成品落工作目录根目录 + 指纹落盘 ----
    code, out = tk("assemble", "--work", work, "--tender-format", s["reqfmt"])
    root = work.parent                       # 成品落工作目录根目录（work/ 的上一级，与 work/ 并排）
    book = next(iter(root.glob("投标文件-*.docx")), None)
    fp = next(iter(root.glob("投标文件-*.docx.fingerprint.json")), None)
    check("C11 合册产整本并落指纹", code == 0 and book is not None and fp is not None,
          f"exit={code} out={out[:300]}")
    want = f"投标文件-{fx.PROJECT}-{fx.VENDOR}.docx"
    check("C11b 成品落工作目录根目录、文件名「投标文件-<项目>-<公司>」（取登记表项目名称与承诺清单"
          "投标主体），body/ 里不放整本",
          book is not None and book.name == want and not list((work / "body").glob("整本-*.docx"))
          and not list((work / "body").glob("投标文件*.docx")),
          f"book={book.name if book else None} want={want}")
    tail = out.strip().splitlines()[-2:]
    check("C11c 回显末尾给 [交付文件] 绝对路径与「按可点击的文件链接发给用户」（tail 截不掉）",
          book is not None and len(tail) == 2 and tail[0] == f"[交付文件] {book}"
          and "可点击的文件链接" in tail[1], f"tail={tail}")

    # ---- C12 整本读回：明文排版生效、内容齐、章编号 ----
    if book is not None:
        from docx import Document
        d = Document(str(book))
        h1 = d.styles["Heading 1"]
        ea = h1.element.rPr.rFonts.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia") \
            if (h1.element.rPr is not None and h1.element.rPr.rFonts is not None) else None
        text = "\n".join(p.text for p in d.paragraphs)
        check("C12a 明文排版要求生效（标题一级黑体 18 磅）",
              ea == "黑体" and h1.font.size is not None and h1.font.size.pt == 18,
              f"ea={ea} size={h1.font.size}")
        check("C12b 整本含全部节内容", "评分索引表" in text and "技术方案" in text
              and fx.PROJECT in text, text[:200])
        check("C12c 章编号由合册生成（前置区不编号，正文第一章起）",
              "第一章" in text and "第四章" in text, text[:200])

    # ---- C13 目录页码实测（LibreOffice；缺了优雅跳过——本机有则断言实测页码）----
    map_path = WORK / "toc-map.json"
    code, out = tk("toc-pages", book, "--map", map_path) if book is not None else (1, "无整本")
    data = json.loads(map_path.read_text(encoding="utf-8")) if map_path.is_file() else {}
    entries = data.get("entries") or [] if isinstance(data, dict) else []
    if entries:
        ok = all(isinstance(e.get("page"), int) and e["page"] >= 1 and e.get("title") for e in entries)
        check("C13 目录页码实测落图（pagemap：纯标题+层级+正整数页码，文档顺序）",
              ok and len(entries) >= 2 and isinstance(data.get("total_pages"), int)
              and all("第" not in e["title"][:1] for e in entries),
              str(entries[:2]))
    else:
        check("C13 目录页码实测（缺 LibreOffice 记失败不跳过）", False, f"exit={code} out={out[:200]}")

    # ---- C14 明文排版对照（format-check 只读不拦）：招标明说的项没有一项不满足、一项读不出 ----
    code, out = tk("format-check", book, "--tender", s["reqfmt"]) if book is not None else (1, "无整本")
    check("C14 明文排版对照全满足（不满足 0、读不出 0）",
          code == 0 and "不满足 0" in out and "读不出 0" in out, f"exit={code} out={out[:400]}")

    # ---- C15 整本检查零发现（只读；金额验算/版式/占位全过）----
    code, out = tk("inspect", "--work", work) if book is not None else (1, "无整本")
    check("C15 整本检查零发现", code == 0 and "未发现" in out, f"exit={code} out={out[:500]}")

    # ---- C16 脱敏交接：引擎保存即无痕（core/app/custom/缩略图零残留），只剩 rsid 类
    #      低危——rsid 本来就归 tender-sanitize 管（分工见 AGENTS.md）；清理副本复扫零痕迹 ----
    code, out = _run(SP, "--check", book) if book is not None else (1, "无整本")
    # 只看发现项：报告首行印文件名，成品名「投标文件-<项目>-<公司>」本身就带「公司」两个字
    found = "\n".join(ln for ln in out.splitlines() if book is None or book.name not in ln)
    check("C16a 整本体检只剩 rsid 类低危（元数据已清零）",
          code == 1 and "rsid" in out and "作者" not in found and "公司" not in found,
          f"exit={code} out={out[:300]}")
    outdir = work / "导出"
    code, out = _run(SP, book, "-o", outdir) if book is not None else (1, "无整本")
    cleaned = next(iter(outdir.glob("*_cleaned.docx")), None) if outdir.is_dir() else None
    check("C16b 脱敏副本落盘", code == 0 and cleaned is not None,
          f"exit={code} out={out[:300]} files={sorted(p.name for p in outdir.iterdir()) if outdir.is_dir() else '无'}")
    code, out = _run(SP, "--check", cleaned) if cleaned is not None else (1, "无副本")
    check("C16c 副本复扫零痕迹", code == 0, f"exit={code} out={out[:300]}")

    # ---- C17 评审台刷新 + 服务起停（交付前必停服务）----
    code, out = _run(BR, "--work", work, "--pages", "all")
    check("C17a 写作完成后评审台刷新", code == 0, f"exit={code} out={out[:200]}")
    proc = subprocess.Popen(SV + ["--work", str(work), "--idle-timeout", "0"],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        sj = work / "review" / "serve.json"
        base_url = None
        for _ in range(40):
            if sj.is_file():
                meta = json.loads(sj.read_text(encoding="utf-8"))
                base_url = f"http://127.0.0.1:{meta['port']}/{meta['token']}/"
                break
            time.sleep(0.25)
        check("C17b 服务起、探活拿指纹", bool(base_url)
              and len(json.loads(get(base_url + "healthz")[0]).get("fp", "")) == 16,
              "serve.json 未出现" if not base_url else "healthz 无指纹")
        code, out = _run(SV, "--work", work, "--stop")
        time.sleep(0.5)
        check("C17c 收尾停服（serve.json 清掉）", code == 0 and not sj.is_file(),
              f"exit={code} exists={sj.is_file()}")
    finally:
        if proc.poll() is None:
            proc.terminate()

    # ---- C18 整本被手工改 → 检查点名（指纹对账跨环节成立）----
    if book is not None:
        rezip_add_para(book, "手工追加：交付前改动的一行。")
        code, out = tk("inspect", "--work", work)
        check("C18 整本被手工改被检查点名（退出码 0 只读不拦）",
              code == 0 and "手工" in out, f"exit={code} out={out[:400]}")

    # ---- C19 附件后补收尾：第一版已交付后用户补发证书图——壳节贴图 → 删贴入位行 →
    #      缺口列对账 → 单节自查 → 重新合册 → 整本检查不再点名（section-writing「物理
    #      附件」后补收尾清单的真跑；evals D04 万一红了靠它分清是模型没照做还是链路不通）----
    sp = fx.seed_supplement(WORK / "w-supplement")
    w2, attach, book2 = sp["work"], sp["attach"], sp["book"]
    check("C19a 预置壳节：贴入位行在、待补批注 1 条、节内无图、整本已生成且无图",
          "此处贴入" in tk("read", attach)[1] and comment_count(attach) == 1
          and media_count(attach) == 0 and book2.is_file() and media_count(book2) == 0)
    code, out = tk("image", attach, "--img", sp["png"])
    code_r, view = tk("read", attach)
    m = re.search(r"\[P(\d+)\][^\n]*此处贴入", view)
    check("C19b 贴图后重新 read 能定位到贴入位行（图落在节末、行还在）",
          code == 0 and code_r == 0 and media_count(attach) == 1 and bool(m), view[:300])
    code, out = (tk("revise", attach, "--para", f"P{m.group(1)}", "--mode", "delete")
                 if m else (1, "没定位到贴入位行"))
    check("C19c 删贴入位行：行没了，挂在行上的批注随行清掉（不留孤儿体）",
          code == 0 and "此处贴入" not in tk("read", attach)[1] and comment_count(attach) == 0,
          f"exit={code} out={out[:300]}")
    guide = w2 / "body" / "写作指引.md"
    fx.patch_guide_note(w2, fx.ATTACH_SECTION,
                        f"物理附件：【资料】{fx.CERT_NAME}（用户提供的图片 iso9001.png），已贴图")
    good = guide.read_text(encoding="utf-8")
    # 阴性对照（D04 首跑回放坐实的偏差）：把证书信息写进素材列——缺口列看着干净，
    # 单节自查也过，但指引格式契约不过（素材列只认带行号区间的 docx 素材）
    lines = good.splitlines()
    i = next(k for k, ln in enumerate(lines) if ln.startswith(f"| {fx.ATTACH_SECTION} |"))
    cells = lines[i].split("|")
    cells[4] = f" iso9001.png（{fx.CERT_NAME}原件图片，已贴入） "
    lines[i] = "|".join(cells)
    guide.write_text("\n".join(lines) + "\n", encoding="utf-8")
    code, out = cw("--work", w2, "--guide")
    check("C19d 阴性对照：证书信息写进素材列，指引校验拦下「素材列记法非法」",
          code == 1 and "素材列记法非法" in out, f"exit={code} out={out[:300]}")
    guide.write_text(good, encoding="utf-8")
    code, out = cw("--work", w2, "--guide")
    code_s, out_s = cw("--work", w2, "--section", attach)
    check("C19e 缺口列改成已贴图、素材列保持「—」：指引校验与单节自查都通过",
          code == 0 and "[校验通过]" in out and code_s == 0 and "[校验通过]" in out_s,
          f"guide exit={code} {out[:200]} | section exit={code_s} {out_s[:200]}")
    t = time.time()
    os.utime(book2, (t - 10, t - 10))  # 整本拨早 10 秒：坐实「节文件在整本之后改过」
    code, out = tk("inspect", "--work", w2)
    check("C19f 没重新合册：整本检查点名「整本比节文件旧」与「待补附件位」",
          code == 0 and "整本比节文件旧" in out and "待补附件位" in out, f"exit={code} out={out[:400]}")
    code, out = tk("assemble", "--work", w2)
    code_i, out_i = tk("inspect", "--work", w2)
    check("C19g 重新合册后整本带上证书图、检查不再点名",
          code == 0 and media_count(book2) == 1 and "整本比节文件旧" not in out_i
          and "贴入位还在" not in out_i, f"exit={code} {out[-200:]} | {out_i[:300]}")

    # ---- C20 用户要求复印（work/用户要求.md：agent 写、agent 读，脚本只负责抄到两个 agent
    #      一定会看到的地方）——①五种校验在结论行之前印一遍，结论仍是末行（长跑压缩、中断
    #      续写之后每节自查都重看一遍）；②批次提示词在写作纪律之前内联（子任务只拿这份说明书，
    #      看不到对话）。文件带 BOM、编号条目、续行，读取要容错；没有这份文件时所有输出与改前
    #      逐字相同（阴性对照）----
    BLOCK_HEAD = "用户要求（用户对这次标书怎么读、怎么分析、怎么写提的要求"
    rules = work / "用户要求.md"
    rules.write_text(
        "\ufeff# 用户要求\n\n投标方对这次标书怎么读、怎么分析、怎么写提的要求，一条一行。\n\n"
        "## 写作\n- [全篇] 别堆形容词，句子到事实为止\n- 第 3 章：压缩一半篇幅\n\n"
        "## 读取\n1. 公司主信息以「供应商准入材料」文件夹为准\n   （以文件夹里的营业执照为准）\n\n"
        "## 分析\n- 评审时对照招标文件逐项过\n", encoding="utf-8")
    sec20 = work / "body" / "评分索引表.docx"
    modes = {"guide": ("--guide",), "analysis": ("--analysis",), "outline": ("--outline",),
             "section": ("--section", sec20), "global": ()}

    def _block_before_verdict(out: str, n: int) -> bool:
        i, j = out.find("〔用户要求〕"), out.rfind("[校验")
        return i >= 0 and j > i and f"〔用户要求〕{n} 条" in out

    outs = {k: cw("--work", work, *a) for k, a in modes.items()}
    for k, (code, out) in outs.items():
        last = out.rstrip().splitlines()[-1] if out.strip() else ""
        # 「结论仍是末行」只对通过路径断言：未通过路径结论行后面照旧跟问题条目
        check(f"C20a {k}：结论前印出 4 条、块在结论行之前"
              + ("、通过时结论仍是末行" if k != "global" else ""),
              _block_before_verdict(out, 4)
              and all(t in out for t in ("别堆形容词", "第 3 章", "营业执照为准", "逐项过"))
              and (k == "global" or "[校验通过]" not in out or last.startswith("[校验通过]")),
              f"exit={code} tail={out[-300:]}")
    check("C20b 容错：BOM 文件照常读出、编号条目算一条、续行并入上一条、标题前的说明不印",
          all(t in outs["guide"][1] for t in (
              "别堆形容词，句子到事实为止", "第 3 章：压缩一半篇幅",
              "公司主信息以「供应商准入材料」文件夹为准 （以文件夹里的营业执照为准）",
              "[分析] 评审时对照招标文件逐项过"))
          and "投标方对这次标书怎么读" not in outs["guide"][1], outs["guide"][1][-400:])
    # 记事本「Unicode」另存＝带 BOM 的 UTF-16：按 UTF-8 硬解会「成功」但字符间夹空字节，
    # 一条都认不出——必须按 UTF-16 读（Windows 兼容清单「读外部文本先去 BOM」的同族形态）
    rules.write_text("# 用户要求\n\n## 写作\n- [全篇] 称「招标人」，不写「甲方」\n", encoding="utf-16")
    code, out = cw("--work", work, "--guide")
    check("C20b2 记事本另存的 UTF-16（带 BOM）照常读出",
          _block_before_verdict(out, 1) and "称「招标人」" in out, out[-300:])
    # 表格写法（2026-12-29 D05 真跑：模型把两条要求写成四列 Markdown 表——原解析器只认
    # 列表符，读出 0 条、〔用户要求〕块消失）：只取表头「要求」列照抄，落实方式列是模型
    # 自己的处理说明，不进条目
    rules.write_text(
        "# 用户要求\n\n| 日期 | 要求 | 适用范围 | 落实方式 |\n|---|---|---|---|\n"
        "| 2026-12-29 | 全文别用「我们」，统一写「我公司」 | 全文 | 正文一律用「我公司」 |\n"
        "| 2026-12-29 | 公司业绩只列近三年的 | 业绩处 | 只写近三年口径 |\n", encoding="utf-8")
    code, out = cw("--work", work, "--guide")
    check("C20h 表格写法也读得出：只取「要求」列、条目两行、处理说明列不出现",
          _block_before_verdict(out, 2)
          and "全文别用「我们」，统一写「我公司」" in out
          and "公司业绩只列近三年的" in out
          and "落实方式" not in out and "正文一律用「我公司」" not in out, out[-400:])
    rules.write_text(
        "\ufeff# 用户要求\n\n投标方对这次标书怎么读、怎么分析、怎么写提的要求，一条一行。\n\n"
        "## 写作\n- [全篇] 别堆形容词，句子到事实为止\n- 第 3 章：压缩一半篇幅\n\n"
        "## 读取\n1. 公司主信息以「供应商准入材料」文件夹为准\n   （以文件夹里的营业执照为准）\n\n"
        "## 分析\n- 评审时对照招标文件逐项过\n", encoding="utf-8")
    disp, disp2 = WORK / "dispatch-c20", WORK / "dispatch-c20-neg"
    code, out = _run(BD, "--work", work, "--sections", "评分索引表,其他资信资料", "--out", disp)
    batch = next(disp.glob("批次-*.md"), None)
    btxt = batch.read_text(encoding="utf-8") if batch else ""
    check("C20c 批次提示词内联用户要求：在写作纪律之前、条目齐、控制台报条数",
          code == 0 and "〔用户要求〕4 条已内联" in out and BLOCK_HEAD in btxt
          and btxt.find(BLOCK_HEAD) < btxt.find("写作纪律（完整方法论已内联")
          and "第 3 章：压缩一半篇幅" in btxt,
          f"exit={code} out={out[:300]} head={btxt[:200]}")
    js20 = WORK / "c20-result.json"
    cw("--work", work, "--section", sec20, "--json", js20)
    got = (json.loads(js20.read_text(encoding="utf-8")).get("user_rules") if js20.is_file() else None) or []
    check("C20d --json 结果带 user_rules（小节＋条目原文）",
          len(got) == 4 and {g.get("group") for g in got} == {"写作", "读取", "分析"}
          and got[0].get("text") == "[全篇] 别堆形容词，句子到事实为止", str(got)[:300])
    rules.write_text("# 用户要求\n\n## 写作\n" + "".join(f"- 第 {i} 条要求\n" for i in range(1, 32)),
                     encoding="utf-8")
    code, out = cw("--work", work, "--guide")
    check("C20e 超过 30 条提醒合并（经验值，不拦）",
          "〔用户要求〕31 条" in out and "超过 30 条" in out and out.rstrip().splitlines()[-1].startswith("[校验"),
          out[-300:])
    # 阴性对照：没有这份文件——五种校验、批次提示词、--json 都不出现这块
    rules.unlink()
    outs0 = {k: cw("--work", work, *a) for k, a in modes.items()}
    check("C20f 阴性对照：没有这份文件，五种校验都不印这块",
          all("〔用户要求〕" not in o for _, o in outs0.values()),
          " | ".join(f"{k}:{o[-120:]}" for k, (_, o) in outs0.items() if "〔用户要求〕" in o))
    code, out = _run(BD, "--work", work, "--sections", "评分索引表,其他资信资料", "--out", disp2)
    batch2 = next(disp2.glob("批次-*.md"), None)
    btxt2 = batch2.read_text(encoding="utf-8") if batch2 else ""
    check("C20g 阴性对照：批次提示词与控制台回显都没有这块",
          code == 0 and "〔用户要求〕" not in out and BLOCK_HEAD not in btxt2,
          f"exit={code} out={out[:300]}")
    js0 = WORK / "c20-result-neg.json"
    cw("--work", work, "--section", sec20, "--json", js0)
    check("C20h 阴性对照：--json 的 user_rules 为空表",
          js0.is_file() and json.loads(js0.read_text(encoding="utf-8")).get("user_rules") == [],
          js0.read_text(encoding="utf-8")[:200] if js0.is_file() else "没落盘")

    # ---- C21 评分驱动形态（chain_fixture.seed_scoring）——分析登记表新列：评分表的要点拆分／
    #      满分档必须是「评分要点」的原文、落点形态在枚举内；废标清单的核对方式／自检项两个枚举、
    #      机械核对要的参数在 structure.md；顺带钉住明文排版要求的规格表不再被吞成模板幻影行 ----
    sc = fx.seed_scoring(WORK / "w-scoring")
    ws, a_s = sc["work"], sc["work"] / "analysis"
    ev, dq, st = a_s / "evaluation.md", a_s / "disqualification.md", a_s / "structure.md"
    good_ev, good_dq, good_st = (p.read_text(encoding="utf-8") for p in (ev, dq, st))

    def sub(text: str, old: str, new: str) -> str:
        assert old in text, f"夹具里找不到「{old}」——变异写空了，用例会假绿"
        return text.replace(old, new)

    code, out = cw("--work", ws, "--analysis")
    check("C21a 新表头的评分登记表与废标清单通过分析校验（拆分词组全是原文、两个枚举都对、参数键齐）",
          code == 0 and "[校验通过]" in out, f"exit={code} out={out[:400]}")
    check("C21b 明文排版要求的规格表不被当成模板行（出处列为空的幻影行不再出现）",
          "出处列为空" not in out, out[-300:])
    ev.write_text(sub(good_ev, "｜身份鉴别与访问控制｜", "｜身份认证与权限管控｜"), encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21c 要点拆分换了说法（不是评分要点原文）被拦下",
          code == 1 and "要点拆分「身份认证与权限管控」不是评分要点的原文" in out,
          f"exit={code} out={out[:300]}")
    ev.write_text(sub(good_ev, "| 方案完整、措施具体、可操作性强的得 25-30 分 |",
                      "| 方案完善、措施到位 |"), encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21d 满分档描述不是评分要点原文被拦下",
          code == 1 and "满分档「方案完善、措施到位」不是评分要点的原文" in out,
          f"exit={code} out={out[:300]}")
    ev.write_text(sub(good_ev, "| 数据安全保障方案 | 30 | 方案章 |", "| 数据安全保障方案 | 30 | 独立章节 |"),
                  encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21e 落点形态不在枚举内被拦下",
          code == 1 and "落点形态「独立章节」不在枚举内（方案章／响应表／证据件／报价表／不设落点）" in out,
          f"exit={code} out={out[:300]}")
    ev.write_text(sub(good_ev, "| 服务响应时效｜现场支持安排 |", "|  |"), encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21f 方案章的评分要点枚举了要点、要点拆分却是空的——提示不拦（有的枚举是分档不是要点）",
          code == 0 and "「售后服务方案」的评分要点里有枚举出来的要点，「要点拆分」却是空的" in out,
          f"exit={code} out={out[:300]}")
    ev.write_text(good_ev, encoding="utf-8")
    dq.write_text(sub(good_dq, "| 响应有效期 | 自动 |", "| 响应有效期 | 文件内人工 |"), encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21g 自检项不是「—」而核对方式不是「自动」被拦下（脚本按自检项在节文件上核）",
          code == 1 and "DQ-01" in out and "自检项不是「—」时核对方式必须是「自动」" in out,
          f"exit={code} out={out[:300]}")
    dq.write_text(sub(good_dq, "| 无关 |", "| 看情况 |"), encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21h 核对方式不在枚举内被拦下",
          code == 1 and "核对方式「看情况」不在枚举内" in out, f"exit={code} out={out[:300]}")
    dq.write_text(sub(good_dq, "| 负偏离 | 自动 |", "| 偏离情况 | 自动 |"), encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21i 自检项不在枚举内被拦下",
          code == 1 and "自检项「偏离情况」不在枚举内" in out, f"exit={code} out={out[:300]}")
    dq.write_text(good_dq, encoding="utf-8")
    st.write_text(sub(good_st, "| 最高限价 | 2000000 元 |", "| 项目规模 | 2000000 元 |"), encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21j 自检项「报价上限」要的参数在 structure.md 里没有（键改名）被拦下",
          code == 1 and "DQ-02" in out and "自检项「报价上限」要的参数在 structure.md 里没有" in out,
          f"exit={code} out={out[:300]}")
    # 键名写法不固定也认得出（真实登记表写「预算金额」「磋商响应文件有效期」）：不拦
    st.write_text(sub(sub(good_st, "| 最高限价 | 2000000 元 |", "| 预算金额 | 2000000 元 |"),
                      "| 响应有效期 | 90 天 |", "| 磋商响应文件有效期 | 90 天 |"), encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21j2 参数键按别名也认（预算金额／磋商响应文件有效期）——不误拦",
          code == 0 and "要的参数" not in out, f"exit={code} out={out[:300]}")
    st.write_text(sub(good_st, "| 响应有效期 | 90 天 |", "| 服务期限 | 90 天 |"), encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21j3 自检项「响应有效期」要的参数在 structure.md 里没有被拦下",
          code == 1 and "DQ-01" in out and "自检项「响应有效期」要的参数在 structure.md 里没有" in out,
          f"exit={code} out={out[:300]}")
    st.write_text(good_st, encoding="utf-8")
    code, out = cw("--work", ws, "--analysis")
    check("C21k 全部改回后分析校验回到通过", code == 0 and "[校验通过]" in out, f"exit={code} out={out[:300]}")

    # ---- C22 目录落点对账（--outline）：评分项要有节点挂它、方案章的每个要点词组要在这一章的
    #      子树里找到含原词的标题（换了说法、挂到别的评分项下都拦）、不设落点的行不要求；文件内
    #      核对的废标条款要有落点（递交前自检按落点取数），递交动作／无关的不进「未引用」提示 ----
    ol = ws / "outline" / "tender-response-docs.md"
    good_ol = ol.read_text(encoding="utf-8")
    code, out = cw("--work", ws, "--outline")
    check("C22a 评分驱动的三层目录通过来源对账（每个要点原词一节；不设落点的成交规则、递交动作与无关的"
          "废标条款都不要求落点、不进未引用提示）",
          code == 0 and "[校验通过]" in out and "SCORE-05" not in out and "未被任何目录节点引用" not in out,
          f"exit={code} out={out[:400]}")
    ol.write_text(good_ol.replace(" :: SCORE-03", ""), encoding="utf-8")
    code, out = cw("--work", ws, "--outline")
    check("C22b 评分项在目录里没有落点被拦下（带分值与落点形态、给两条正路）",
          code == 1 and "评分项 SCORE-03「售后服务方案」（15 分，落点形态=方案章）在目录里没有落点" in out
          and "SCORE-03；确属不设章节的说明行，落点形态改「不设落点」" in out,
          f"exit={code} out={out[:400]}")
    ol.write_text(good_ol.replace("数据加密处理", "数据加密机制"), encoding="utf-8")
    code, out = cw("--work", ws, "--outline")
    check("C22c 要点节名换了说法被拦下，并点名最接近的那一节、指路「原词在前」",
          code == 1 and "SCORE-02「数据安全保障方案」的要点「数据加密处理」在这一章下没有含原词的标题"
          "（最接近的是「数据加密机制」）" in out
          and "把节名改成原词在前：「数据加密处理（补充）」，或另加一节「数据加密处理」" in out,
          f"exit={code} out={out[:400]}")
    ol.write_text(sub(good_ol, "  - 数据加密处理\n", ""), encoding="utf-8")
    code, out = cw("--work", ws, "--outline")
    check("C22c2 要点整节没有：拦下并指路在那一章下加一节",
          code == 1 and "的要点「数据加密处理」在目录里找不到含原词的标题——"
          "在「数据安全保障方案」这一章下加一节（节名「数据加密处理」或「数据加密处理（补充）」）" in out,
          f"exit={code} out={out[:400]}")
    ol.write_text(good_ol.replace("数据加密处理", "数据加密处理（含密钥管理）"), encoding="utf-8")
    code, out = cw("--work", ws, "--outline")
    check("C22d 原词在前、后面补说明的节名放行", code == 0 and "[校验通过]" in out,
          f"exit={code} out={out[:400]}")
    moved = sub(good_ol, "  - 服务响应时效\n", "")
    moved = sub(moved, "  - 报文数据完整性保护\n", "  - 报文数据完整性保护\n  - 服务响应时效\n")
    ol.write_text(moved, encoding="utf-8")
    code, out = cw("--work", ws, "--outline")
    check("C22e 要点挂到别的评分项章下被拦下（真实回放：培训实施方案挂错评分项；点名挪章，不让再加一节）",
          code == 1 and "SCORE-03「售后服务方案」的要点「服务响应时效」挂在了别的章下（服务响应时效）" in out
          and "挪到「售后服务方案」这一章下" in out and "加一节" not in out,
          f"exit={code} out={out[:400]}")
    ol.write_text(sub(good_ol, "TPL-03, DQ-06", "TPL-03"), encoding="utf-8")
    code, out = cw("--work", ws, "--outline")
    check("C22f 文件内人工核对的废标条款没有节点挂它被拦下",
          code == 1 and "废标条款 DQ-06「未按规定格式、内容和要求编制」标了文件内人工核对，但目录里没有节点挂它" in out,
          f"exit={code} out={out[:400]}")
    ol.write_text(sub(good_ol, "MAND-02, DQ-01", "MAND-02"), encoding="utf-8")
    code, out = cw("--work", ws, "--outline")
    check("C22g 自动核对的废标条款没有节点挂它被拦下",
          code == 1 and "废标条款 DQ-01「响应文件有效期不足」标了自动核对，但目录里没有节点挂它" in out,
          f"exit={code} out={out[:400]}")
    ol.write_text(good_ol, encoding="utf-8")
    code, out = cw("--work", ws, "--outline")
    check("C22h 改回后目录对账回到通过", code == 0 and "[校验通过]" in out, f"exit={code} out={out[:400]}")

    # ---- C23 派发批次带评分：分值／落点形态／评分要点／满分档／逐要点词组进要求清单，本节要点单列
    #      并写明正文保持干净；内部编号不出现；评审台页面数据带上新列、图例认废标徽章 ----
    d23 = WORK / "dispatch-c23"
    code, out = _run(BD, "--work", ws, "--sections", "数据加密处理,响应函,营业执照复印件", "--out", d23)
    b23 = next(d23.glob("批次-*.md"), None) if d23.is_dir() else None
    txt23 = b23.read_text(encoding="utf-8") if b23 else ""
    gen23 = txt23.split("写作纪律（完整方法论已内联")[0]
    blk = gen23.split("【第 1 节：数据加密处理】")[1].split("【第 2 节")[0] if "【第 1 节" in gen23 else ""
    check("C23a 批次里评分依据带分值、落点形态、评分要点、满分档、逐要点词组",
          code == 0 and "评分项「数据安全保障方案」：30 分，落点形态=方案章" in blk
          and "评分要点：" + fx.SCORING_TEXT["数据安全"] in blk
          and "满分档：方案完整、措施具体、可操作性强的得 25-30 分" in blk
          and "要点拆分（每个要点一节，节名用要点原词）：数据加密处理｜身份鉴别与访问控制｜报文数据完整性保护" in blk,
          f"exit={code} blk={blk[:300]}")
    check("C23b 本节对应的评分要点点名，正文保持干净的要求随批次下发",
          "本节对应的评分要点：「数据加密处理」（评分项「数据安全保障方案」）" in blk
          and "不写「完全满足」、不出现评分表／评分标准字样" in blk, blk[-400:])
    check("C23c 非要点节不印「本节对应的评分要点」、格式件节的备注原文照带",
          "本节对应的评分要点" not in gen23.split("【第 2 节")[1]
          and "有效期按登记表「响应有效期」写" in gen23 and "【缺：营业执照复印件扫描件】" in gen23,
          gen23[-600:])
    check("C23d 批次的生成部分不出现内部编号", not re.search(r"\b(?:MAND|TPL|REQ|SCORE|DQ)-\d{2}\b", gen23),
          gen23[:200])
    code, out = _run(BR, "--work", ws, "--pages", "all")
    wb_html = (ws / "review" / "评审台.html").read_text(encoding="utf-8")
    rp_html = (ws / "review" / "招标文件分析报告.html").read_text(encoding="utf-8") \
        if (ws / "review" / "招标文件分析报告.html").is_file() else ""
    check("C23e 评审台页面：数据带落点形态与要点拆分、废标条款进登记表、图例与徽章认「废标」",
          code == 0 and '"carrier": "方案章"' in wb_html and '"split": ["数据加密处理"' in wb_html
          and '"DQ-01": {' in wb_html and "红框＝废标条款" in wb_html and 'DQ: "废标 "' in wb_html
          and (not rp_html or ("function scoreExtra" in rp_html and '"carrier": "不设落点"' in rp_html)),
          f"exit={code} wb={wb_html[:200]}")

    # ---- C24–C26：带节文件的评分驱动工作区（节文件、批注、格式件 copy-from 都真跑命令建出来）----
    sb = fx.seed_scoring(WORK / "w-scoring-body")
    wb, bb = sb["work"], sb["base"]
    secs = fx.build_scoring_sections(bb, sb, fill_index=False)      # 索引表只拷未填（C25 起始态）
    seq = [0]

    def rewrite(name, blocks) -> None:
        seq[0] += 1
        code_r, out_r = tk("create", wb / "body" / f"{name}.docx", "--title", name, "--body",
                           body(f"sc-rewrite-{seq[0]}", blocks), "--replace")
        assert code_r == 0, out_r

    def fill(cells) -> None:
        for cell, val in cells:
            code_r, out_r = tk("revise", secs["评分索引表"], "--cell", cell, "--text", val)
            assert code_r == 0, out_r

    def gcheck(js: Path | None = None):
        code_g, out_g = cw("--work", wb, "--old-names", "旧公司名", *([ "--json", js] if js else []))
        return code_g, out_g, (json.loads(js.read_text(encoding="utf-8")) if js and js.is_file() else {})

    def blocks_of(name):
        return fx.SCORING_BODIES[name]()

    # C24 篇幅跟分值走
    code, out, _ = gcheck()
    check("C24a 篇幅跟分值走：同是方案章，每分字数不到其他项中位数一半的被点名，厚的不点名",
          "评分项「售后服务方案」（15 分）篇幅偏薄：合计" in out
          and "「数据安全保障方案」（30 分）篇幅偏薄" not in out, out[-600:])
    check("C25a 评分索引表没填：缺行与空页码各给提示（带可直接 revise 的格坐标）",
          "评分索引表 缺 4 个评分项的行：价格分、数据安全保障方案、售后服务方案、企业资质" in out
          and "另有 4 行页码为空（T1R2C3、T1R3C3、T1R4C3、T1R5C3）" in out, out[-600:])
    rewrite("现场支持安排", blocks_of("现场支持安排") + [{"text": LONG_TEXT}])
    code, out, _ = gcheck()
    check("C24b 篇幅补齐后不再点名", "篇幅偏薄" not in out, out[-600:])
    check("C24c 证据件评分项的落点节没料（壳节＋缺料批注）点名「这项分拿不到」，不进红灯",
          "评分项「企业资质」（证据件，10 分）：「企业资质证书」没有扫描件，节内批注写着缺料"
          "——这项分拿不到" in out and "SCORE-04" not in "\n".join(l for l in out.splitlines() if l.startswith("  🔴")),
          out[:1500])
    hints24 = [l for l in out.splitlines() if "篇幅偏薄" in l or "这项分拿不到" in l]
    check("C24d 篇幅与证据件提示不带内部编号（模型会把提示行转述进收尾汇报——D08 真跑转述过「SCORE-03，15 分」）",
          hints24 and not any(re.search(r"\b(?:SCORE|MAND|TPL|REQ|DQ)-\d+", l) for l in hints24), str(hints24)[:400])
    code_s, out_s = tk("comment-remove", str(wb / "body" / "企业资质证书.docx"), "--all")
    code, out, _ = gcheck()
    check("C24e 壳节销号缺料批注后：证据件提示改说「贴入位还在」（触发是贴入位，不得谎称批注写着缺料——"
          "2026-12-05 真机变异测试坐实话术与触发不符）",
          code_s == 0 and "「企业资质证书」没有扫描件，贴入位还在——这项分拿不到" in out
          and "批注写着缺料——这项分拿不到" not in out, f"rm={out_s[:80]} | {out[-500:]}")
    # 断言完把批注挂回去：指引缺口列仍声明待补，批注不恢复会触发「缺口列声明待补、节内 0 条批注」
    # 的一致性问题，下游 C26 的计数断言按批注在场的状态标定
    tk("comment", str(wb / "body" / "企业资质证书.docx"), "--para", "P2",
       "--text", "待补：企业资质证书扫描件（加盖公章）——请用户提供原件扫描件，贴入后销号")
    code, out = _run(BR, "--work", wb, "--pages", "all")
    pg_html = (wb / "review" / "写作进度.html").read_text(encoding="utf-8") \
        if (wb / "review" / "写作进度.html").is_file() else ""
    m_pg = re.search(r'<script type="application/json" id="progress-data">(.*?)</script>', pg_html, re.S)
    pdata = json.loads(m_pg.group(1)) if m_pg else {}
    check("C24f 进度页批注台账数据非空：壳节的待补批注进内嵌 payload（2026-12-05 真机变异测试："
          "_comments_scan 的 per-file except 吞掉 para_text_full 的 TypeError——docx_toolkit.qn 未初始化——"
          "有批注的节全部静默跳过，台账永远 0 条；修复＝scan 前调 require_docx 初始化全局；"
          "「还没有批注」是模板 JS 兜底分支原文，断言必须解析内嵌 JSON 而不是 grep 原始 HTML）",
          code == 0 and len(pdata.get("comments") or []) >= 2
          and any("营业执照复印件扫描件" in c["text"] for c in pdata.get("comments") or [])
          and all(c.get("text") for c in pdata.get("comments") or []),
          f"exit={code} comments={json.dumps(pdata.get('comments'), ensure_ascii=False)[:200]}")
    fill([("T1R2C2", "数据安全保障方案"), ("T1R2C3", "3"), ("T1R3C2", "售后服务方案"), ("T1R3C3", "5"),
          ("T1R4C2", "企业资质"), ("T1R5C2", "价格分"), ("T1R5C3", "9")])
    code, out, _ = gcheck()
    check("C25b 评分项都补了行、只差一个页码：只点名那一格",
          "评分索引表 1 个评分项的页码为空：企业资质（T1R4C3）" in out and "评分索引表 缺" not in out
          and "另有" not in out, out[-600:])
    fill([("T1R4C3", "7")])
    code, out, _ = gcheck()
    check("C25c 索引表填齐后不再提示", "评分索引表 缺" not in out and "页码为空" not in out, out[-600:])

    # C26 递交前自检
    js26 = WORK / "c26-result.json"
    code, out, j26 = gcheck(js26)
    pre = j26.get("preflight") or {}
    check("C26a 必交件还是没料的壳＝红灯（退出码 0、块在提示行之前、结论行带红灯数、指令句改口）",
          code == 0 and "〔递交前自检〕红灯 1／读不出 0／通过 4／人工核对 3 项" in out
          and "🔴 废标条款 04「未提供营业执照复印件」：「营业执照复印件」还是没料的壳（贴入位还在）——后果：响应文件无效" in out
          and "[校验通过·待补材料] 递交前自检红灯 1 处" in out
          and "[G6 指令] 递交前自检有 1 处红灯" in out
          and out.find("〔递交前自检〕") < out.find("⚠️"), out[-900:])
    check("C26b 人工核对清单压成摘要（文件内/递交时分计数，不逐条平铺；完整清单在 JSON 与页面；无关的不列）",
          "📋 人工核对 3 项（文件内 1／递交时 2）——完整清单见评审页面「缺件与拍板清单」" in out
          and "- 废标条款 06「未按规定格式、内容和要求编制」" not in out
          and "- 废标条款 07「未按规定密封、签署、盖章」" not in out
          and "废标条款 09" not in out
          and any("未按规定格式、内容和要求编制" in m for m in pre.get("manual") or [])
          and any("密封、签署、盖章" in m for m in pre.get("manual") or []), out[:1200])
    check("C26b2 必交材料缺口单独列一行 + 收尾照抄行带材料清单（缺任一响应无效）",
          "📦 必交材料缺口（缺任一响应无效）：营业执照复印件" in out
          and "[收尾汇报·材料缺口] 必交材料缺 1 类：营业执照复印件——缺任一响应无效，逐项向用户点名" in out
          and pre.get("materials") == ["营业执照复印件"], out[:1200])
    check("C26c 格式件空格提示（其他资信资料拷了原件没填，坐标可直接 revise）",
          "⚠️ 〔递交前自检·格式件空格〕其他资信资料：原件里留空、成品里还空着 2 格（T1R1C2、T1R2C3）" in out,
          out[:1200])
    blk = [ln for ln in out.splitlines() if ln.lstrip().startswith(("🔴 ", "- 废标条款"))]
    check("C26m 自检块与 JSON 自检明细不带内部编号（收尾汇报按设计原样置顶——D08 真跑：模型把 DQ-06 原样贴给了用户）",
          blk and not any("DQ-" in ln for ln in blk)
          and not any("DQ-" in m for k in ("red", "unreadable", "passed", "manual") for m in pre.get(k) or []),
          f"{blk[:2]} | {str(pre)[:300]}")
    check("C26d --json 带 preflight 明细（红灯点名该节、通过项、人工清单），红灯同时进 issues",
          len(pre.get("red") or []) == 1 and "营业执照复印件" in pre["red"][0]
          and len(pre.get("passed") or []) == 4 and len(pre.get("manual") or []) == 3
          and any("〔递交前自检·红灯〕" in i for i in j26.get("issues") or []), str(pre)[:400])
    letter = blocks_of("响应函")
    letter[3] = {"text": "投标人自愿按照招标文件的全部要求参加投标，响应文件有效期自提交截止之日起 30 天。"}
    rewrite("响应函", letter)
    quote = blocks_of("报价一览表")
    quote[2] = {"text": "磋商总价：2500000 元（含税），大写：贰佰伍拾万元整。"}
    quote[3]["rows"] = [["1", "数据标注服务", "5", "500000", "2500000"], ["合计", "", "", "", "2500000"]]
    rewrite("报价一览表", quote)
    dev = blocks_of("偏离表")
    dev[0]["rows"][0][2:] = ["合同签订之日起 100 日历天完成交付并通过验收", "负偏离"]
    rewrite("偏离表", dev)
    code, out, _ = gcheck()
    check("C26e 有效期写 30 天（招标要求 90 天）＝红灯，带条款后果",
          "废标条款 01「响应文件有效期不足」：响应有效期写的是 30 天，招标要求不少于 90 天——后果：响应文件无效" in out,
          out[-900:])
    check("C26f 报价超过最高限价＝红灯", "废标条款 02「报价超过最高限价」：报价 2,500,000 元，超过最高限价 2,000,000 元" in out,
          out[-900:])
    check("C26g 偏离表一行负偏离（条款零容忍）＝红灯",
          "废标条款 03「采购需求出现负偏离」：偏离表里有 1 行负偏离（第 1 张表第 2 行「负偏离」）" in out, out[-900:])
    check("C26h 四处红灯：结论行与指令句报 4 处", "递交前自检红灯 4 处" in out and "递交前自检有 4 处红灯" in out,
          out[-900:])
    dqf = wb / "analysis" / "disqualification.md"
    good_dqf = dqf.read_text(encoding="utf-8")
    dqf.write_text(sub(good_dqf, "偏离表出现任一负偏离（零容忍）", "偏离表出现负偏离达 3 项"), encoding="utf-8")
    code, out, j = gcheck(js26)
    check("C26i 条款写明「达 3 项」时 1 行负偏离不算红灯（通过项里点明负偏离 1 行，不装作没有）",
          any("废标条款 03" in p and "负偏离 1 行（负偏离达 3 项即触犯）" in p
                            for p in (j.get("preflight") or {}).get("passed") or []), str(j.get("preflight"))[:400])
    dqf.write_text(good_dqf, encoding="utf-8")
    rewrite("报价一览表", [{"text": f"项目名称：{fx.PROJECT}"}, {"text": f"投标人：{fx.VENDOR}"},
                           {"type": "table", "caption": "分项报价表",
                            "header": ["序号", "标的名称", "数量", "单价（元）", "合价（元）"],
                            "rows": [["1", "数据标注服务", "", "", ""], ["合计", "", "", "", ""]]}])
    code, out, j = gcheck(js26)
    pre = j.get("preflight") or {}
    check("C26j 报价表金额格全空：空格是红灯、报价上限读不出（进提示行，不装作核过）",
          any("废标条款 05" in r and "报价表有 1 处该填的格空着" in r for r in pre.get("red") or [])
          and any("废标条款 02" in u and "没读出总价" in u for u in pre.get("unreadable") or [])
          and "⚠️ 〔递交前自检·读不出〕废标条款 02" in out and "〔递交前自检〕红灯 4／读不出 1／通过 0" in out,
          f"{out[:700]} | {str(pre)[:300]}")
    (wb / "body" / "响应函.docx").unlink()
    (wb / "body" / "营业执照复印件.docx").unlink()
    code, out, j = gcheck(js26)
    pre = j.get("preflight") or {}
    check("C26k 删了节文件：必交件红灯、自动核对的条款读不出（各有点名）",
          any("废标条款 04" in r and "必交件在目录里有节点但没有节文件" in r for r in pre.get("red") or [])
          and any("废标条款 01" in u and "目录里没有承接它的节文件" in u for u in pre.get("unreadable") or []),
          str(pre)[:500])
    rewrite("响应函", blocks_of("响应函"))
    rewrite("报价一览表", blocks_of("报价一览表"))
    rewrite("偏离表", blocks_of("偏离表"))
    rewrite("营业执照复印件", blocks_of("营业执照复印件"))
    png = WORK / "license.png"
    fx._make_cert_png(png)
    lic = wb / "body" / "营业执照复印件.docx"
    for step in (("image", lic, "--img", png), ("revise", lic, "--para", "P2", "--mode", "delete")):
        code_s, out_s = tk(*step)
        assert code_s == 0, out_s
    fx.patch_guide_note(wb, fx.LICENSE, "物理附件：【资料】营业执照复印件（用户提供的图片 license.png），已贴图")
    code, out, j = gcheck(js26)
    check("C26l 全部处理完：零红灯、五项通过，指令句回到常规 G6",
          code == 0 and "〔递交前自检〕红灯 0／读不出 0／通过 5／人工核对 3 项" in out
          and "[G6 指令] 校验跑完直接进第七步合册" in out and "递交前自检有" not in out
          and len((j.get("preflight") or {}).get("passed") or []) == 5, out[-900:])
    pre = j.get("preflight") or {}
    counts = {k: len(pre.get(k) or []) for k in ("red", "unreadable", "passed", "manual")}
    copyline = next((ln for ln in out.splitlines() if ln.startswith("[收尾汇报·照抄]")), "")
    check("C26n 收尾汇报照抄行：四组计数与 JSON 一致、不带内部编号（2026-12-29 opencode 真机："
          "模型凭记忆转述把「负偏离·读不出」写成「通过 4 项（…负偏离…）」，还漏报两条读不出——"
          "给它一行可以逐字复制的计数）",
          bool(copyline)
          and f"红灯 {counts['red']}" in copyline and f"读不出 {counts['unreadable']}" in copyline
          and f"通过 {counts['passed']}" in copyline and f"人工核对 {counts['manual']}" in copyline
          and "DQ-" not in copyline and "读不出不是通过" in copyline,
          f"{copyline[:220]} | json={counts}")

    # 总览待办卡计数（2026-12-29 真机：交付后总览显示「当前没有待确认事项」，3 条红灯与
    # 18 条批注只在进度页——用户只看总览会误以为无事待办）：评审台 payload 带红灯数与
    # 未销号批注数，有待处理时待办卡出一张「去进度面板」的卡
    import shutil as _sh
    _sh.copy(js26, wb / "review" / "check-result.json")
    code, out = _run(BR, "--work", wb, "--pages", "all")
    wb_html = (wb / "review" / "评审台.html").read_text(encoding="utf-8")
    check("C26o 评审台 payload 带递交前自检红灯数与未销号批注数，模板有待办卡分支",
          code == 0 and '"preflight_red":' in wb_html and '"comments_open":' in wb_html
          and "递交前自检红灯" in wb_html and "去进度面板" in wb_html,
          f"exit={code} keys={[k for k in ('preflight_red', 'comments_open') if k in wb_html]}")

    # ---- C27 阴性对照：登记表是旧形态（基线工作区）——评分线、递交前自检、派发展开一概不出现 ----
    marks = ("〔递交前自检〕", "[收尾汇报·照抄]", "篇幅偏薄", "评分索引表 缺", "页码为空", "格式件空格", "落点形态", "评分对账")
    outs27 = {"analysis": cw("--work", work, "--analysis"), "outline": cw("--work", work, "--outline")}
    js27 = WORK / "c27-result.json"
    outs27["global"] = cw("--work", work, "--old-names", "旧公司名", "--json", js27)
    check("C27a 旧形态登记表：分析／目录／全局三种校验的回显都不出现新内容",
          all(not any(m in o for m in marks) for _, o in outs27.values())
          and outs27["global"][0] == 0,      # 基线的分析／目录本就有旧问题（缺 coverage 标题、MAND-01 悬空），只看有没有新内容
          " | ".join(f"{k}:{o[-160:]}" for k, (_, o) in outs27.items()))
    check("C27b 旧形态的校验结果 JSON 没有 preflight 键",
          js27.is_file() and "preflight" not in json.loads(js27.read_text(encoding="utf-8")),
          js27.read_text(encoding="utf-8")[:200] if js27.is_file() else "没落盘")
    d27 = WORK / "dispatch-c27"
    code, out = _run(BD, "--work", work, "--sections", "评分索引表,其他资信资料", "--out", d27)
    b27 = next(d27.glob("批次-*.md"), None)
    t27 = (b27.read_text(encoding="utf-8").split("写作纪律（完整方法论已内联")[0] if b27 else "")
    check("C27c 旧形态的批次提示词照旧：评分依据只有评分项名与出处",
          code == 0 and "落点形态=" not in t27 and "本节对应的评分要点" not in t27
          and "评分项「" not in t27 and "废标条款（触犯即出局）" not in t27
          and "MAND/TPL/REQ/SCORE 内部编号（要求" in t27 and "/DQ 内部编号" not in t27, t27[:400])

    # ---- C28 自检按节类型分流（2026-12-30 豆包工作真机：8 个 846–1919 字的方案节只因挂着「待补」
    # 批注就被判「未提交针对性方案」红灯，批注改成「请落实」灯就灭了；473 字的授权委托书格式件
    # 也被判「没有扫描件」红灯。现在：方案正文看字数、格式件看是否空壳、证据件才要扫描件）----
    sk = fx.seed_scoring(WORK / "w-selftest-kind")
    kw2, kb2 = sk["work"], sk["base"]
    ks = fx.build_scoring_sections(kb2, sk, fill_index=True)
    dqf2 = kw2 / "analysis" / "disqualification.md"
    dq2_text = dqf2.read_text(encoding="utf-8")
    anchor = "| 成交后无正当理由拒签合同 | 成交供应商拒签 | 取消成交资格 | 招标文件.docx 第五章（L58） | — | 无关 |"
    dqf2.write_text(dq2_text.replace(
        anchor, anchor + "\n"
        "| 未提交针对性方案 | 未提交与本项目有针对性的详尽方案 | 响应文件无效 | 同文件 第一章（L57-L59） | 必交件齐全 | 自动 |\n"
        "| 缺少授权委托书 | 未提交法定代表人授权委托书 | 响应文件无效 | 同文件 第一章（L57-L59） | 必交件齐全 | 自动 |",
        1), encoding="utf-8")
    ol2 = kw2 / "outline" / "tender-response-docs.md"
    ot = ol2.read_text(encoding="utf-8")
    for old_s, new_s in (
            ("- 售后服务方案 :: SCORE-03", "- 售后服务方案 :: SCORE-03, DQ-10"),
            ("- 服务响应时效 :: SCORE-03", "- 服务响应时效 :: SCORE-03, DQ-10"),
            ("- 现场支持安排 :: SCORE-03", "- 现场支持安排 :: SCORE-03, DQ-10"),
            ("- 授权委托书 :: TPL-03, DQ-06", "- 授权委托书 :: TPL-03, DQ-06, DQ-11")):
        ot = ot.replace(old_s, new_s)
    ol2.write_text(ot, encoding="utf-8")
    for name in ("服务响应时效", "现场支持安排"):
        c, o = tk("create", str(ks[name]), "--title", name, "--body",
                  body(f"c28-{name}", [{"text": LONG_TEXT}, {"text": LONG_TEXT}]), "--replace")
        assert c == 0, o
        c, o = tk("comment", str(ks[name]), "--para", "P2", "--text", "待补：现有系统数据量待确认")
        assert c == 0, o
    c, o = tk("revise", str(ks["授权委托书"]), "--para", "P1", "--mode", "insert_after",
              "--text", LONG_TEXT + LONG_TEXT)
    assert c == 0, o
    c, o = tk("comment", str(ks["授权委托书"]), "--para", "P2", "--text", "待补：授权代表姓名与职务")
    assert c == 0, o
    # 评分索引表的格式件空格等无关提示不影响；只取全局结果看自检
    js28 = WORK / "c28-result.json"
    code28, out28 = cw("--work", kw2, "--old-names", "旧公司名", "--json", js28)
    pre28 = (json.loads(js28.read_text(encoding="utf-8")) if js28.is_file() else {}).get("preflight") or {}
    det28 = {d["cid"]: d for d in pre28.get("details") or []}
    d7, d8 = det28.get("DQ-10") or {}, det28.get("DQ-11") or {}
    check("C28a 方案节写满 200 字以上：挂着「待补」批注也通过（不再因批注措辞判未提交方案）",
          d7.get("state") == "passed" and "有正文" in (d7.get("detail") or "")
          and set(d7.get("files") or []) >= {"服务响应时效", "现场支持安排"}, str(d7)[:300])
    check("C28b 容器与叶子都挂 DQ-10：落点节去重（同一节在通过明细里只出现一次）",
          (d7.get("detail") or "").count("「服务响应时效」") == 1
          and (d7.get("detail") or "").count("「现场支持安排」") == 1, d7.get("detail", "")[:200])
    check("C28c 格式件节（授权委托书）正文 200 字以上 + 待补批注：读不出（字段待填，人工核对），不判红灯",
          d8.get("state") == "unreadable" and "是格式件" in (d8.get("detail") or "")
          and "字段还没填" in (d8.get("detail") or "")
          and not any("缺少授权委托书" in r for r in pre28.get("red") or []), str(d8)[:300])
    check("C28d 证据件壳（营业执照复印件）仍红灯，材料缺口只收证据件/空壳格式件",
          any("营业执照复印件" in r and "没料的壳" in r for r in pre28.get("red") or [])
          and pre28.get("materials") == ["营业执照复印件"], str(pre28.get("materials")))
    check("C28e preflight JSON 带结构化 details（页面与自检同源，不靠解析字符串）",
          any(d.get("cid") == "DQ-04" and d.get("state") == "red" and d.get("red_files") == ["营业执照复印件"]
              for d in pre28.get("details") or []), str(pre28.get("details"))[:300])

    # ---- C29 缺件与拍板清单（进度页把批注/承诺/自检红灯/人工核对汇成一张表）----
    _sh.copy(js28, kw2 / "review" / "check-result.json")
    code29, out29 = _run(BR, "--work", kw2, "--pages", "all")
    pg29 = (kw2 / "review" / "写作进度.html").read_text(encoding="utf-8") if code29 == 0 else ""
    m29 = re.search(r'<script type="application/json" id="progress-data">(.*?)</script>', pg29, re.S)
    pd29 = json.loads(m29.group(1)) if m29 else {}
    t29 = pd29.get("todo_items") or []
    sm29 = pd29.get("todo_summary") or {}
    check("C29a 进度页缺件与拍板清单：红灯/丢分/待确认/人工核对四组都在，旧批注表标题已换成新标题",
          code29 == 0 and "二、缺件与拍板清单" in pg29
          and sm29.get("red") == 1 and sm29.get("score") == 1 and sm29.get("manual") == 3
          and sm29.get("confirm", 0) >= 2, f"{out29[-300:]} | {sm29}")
    check("C29b 红灯项挂在证据件节（营业执照复印件），丢分项挂在证据件评分节（企业资质证书 10 分）",
          any(i["level"] == "red" and i["section"] == "营业执照复印件" and "废标级" in i["impact"]
              for i in t29)
          and any(i["level"] == "score" and i["section"] == "企业资质证书"
                  and "10 分" in i["impact"] and "企业资质" in i["impact"] for i in t29), str(t29)[:400])
    check("C29c 格式件字段待填的批注落到待确认组（不是红灯），承诺待补与人工核对也在表里",
          any(i["level"] == "confirm" and i["section"] == "授权委托书" for i in t29)
          and not any(i["level"] == "red" and i["section"] == "授权委托书" for i in t29)
          and (not (pd29.get("promises") or []) or any(i["section"] == "承诺清单" for i in t29))
          and sum(1 for i in t29 if i["level"] == "manual") == 3, str(t29)[:400])

    # ---- C30 --outline 前置区提示（目录前的节点不占章号、不进目录）----
    ot_backup = ol2.read_text(encoding="utf-8")
    ol2.write_text(ot_backup.replace("- 封面\n- 目录", "- 封面\n- 评分索引表\n- 目录", 1)
                   if "- 封面\n- 目录" in ot_backup else ot_backup.replace("- 目录", "- 前置说明\n- 目录", 1),
                   encoding="utf-8")
    code30, out30 = cw("--work", kw2, "--outline")
    ol2.write_text(ot_backup, encoding="utf-8")
    check("C30 --outline 对目录前的节点提示前置区约定（不占章号、不进目录、不编页码）",
          "排在目录前：前置区不占章号、不进目录、不编页码" in out30, out30[-500:])

    # ---- C31 单节自查带进度行（还剩几节）----
    code31, out31 = cw("--work", kw2, "--section", str(ks["服务响应时效"]))
    check("C31 单节自查回显进度行：已写 N/M 节，剩 K 节",
          re.search(r"〔进度〕已写 \d+/\d+ 节，剩 \d+ 节", out31) is not None, out31[-300:])

    # ---- C32 承诺值按「数字+单位」匹配（单数字也认；单位不同/工作日不放过）----
    check("C32a 单数字+单位：3个月 vs 正文 3 个月 = 命中",
          cwmod.digit_seq_hit("3个月", ["本项目3个月内上线试运行"]))
    check("C32b 单位不同（3年 vs 3个月）不命中", not cwmod.digit_seq_hit("3年", ["本项目3个月内上线试运行"]))
    check("C32c 30天 vs 30个工作日 不命中（工作日是更强的单位）",
          not cwmod.digit_seq_hit("30天", ["30个工作日内完成"]))
    check("C32d 5人 vs 5名 命中（同义量词归一到人）；纯文字不命中",
          cwmod.digit_seq_hit("5人", ["配置5名工程师"]) and not cwmod.digit_seq_hit("质量优良", ["质量良好"]))

    # ---- C33 落点解析与报价表识别（2026-12-30 豆包工作真机：DQ 挂在评分章下的叶子被
    # _foreign_ancestor 过滤成「没有节文件」假红灯；「价格（不含税）」表头认不出报价表）----
    sk33 = fx.seed_scoring(WORK / "w-dq-under-score")
    kw33, kb33 = sk33["work"], sk33["base"]
    ks33 = fx.build_scoring_sections(kb33, sk33, fill_index=True)
    dq33 = kw33 / "analysis" / "disqualification.md"
    lines33 = dq33.read_text(encoding="utf-8").splitlines()
    pos33 = next(i for i, ln in enumerate(lines33) if ln.startswith("| 成交后无正当理由拒签合同 |"))
    lines33.insert(pos33 + 1, "| 直接复制采购文件要求作为服务方案 | 服务方案照抄采购文件 | 响应文件无效 | 同文件 第一章（L57-L59） | 必交件齐全 | 自动 |")
    dq33.write_text("\n".join(lines33) + "\n", encoding="utf-8")
    ol33 = kw33 / "outline" / "tender-response-docs.md"
    ol33.write_text(ol33.read_text(encoding="utf-8").replace(
        "- 数据加密处理 :: SCORE-02", "- 数据加密处理 :: SCORE-02, DQ-10", 1), encoding="utf-8")
    c33s, o33s = tk("create", str(ks33["数据加密处理"]), "--title", "数据加密处理", "--replace",
                    "--body", body("c33-sec", [{"text": LONG_TEXT}, {"text": LONG_TEXT}]))
    assert c33s == 0, o33s
    # 报价一览表换成格式四 4.1 的形态：表头「价格（不含税）」，价格空着
    q33 = ks33["报价一览表"]
    c33, o33 = tk("create", str(q33), "--title", "报价一览表", "--replace", "--body",
                  body("c33-quote", [{"type": "table",
                                      "header": ["序号", "服务项目", "价格（不含税）", "税率", "付款方式", "备注"],
                                      "rows": [["1", "管理创新与改善平台信创化项目费用", "", "", "按采购文件第三章约定执行", ""],
                                               ["总金额合计", "", "", "", "", ""]]}]))
    assert c33 == 0, o33
    js33 = WORK / "c33-result.json"
    code33, out33 = cw("--work", kw33, "--old-names", "旧公司名", "--json", js33)
    pre33 = (json.loads(js33.read_text(encoding="utf-8")) if js33.is_file() else {}).get("preflight") or {}
    det33 = {d["cid"]: d for d in pre33.get("details") or []}
    d10 = det33.get("DQ-10") or {}
    d05 = det33.get("DQ-05") or {}
    check("C33a DQ 挂在评分章下的叶子：按挂载节点取到节文件，不报「没有节文件」假红灯",
          d10.get("state") == "passed" and "数据加密处理" in (d10.get("files") or [])
          and not any("必交件在目录里有节点但没有节文件" in r for r in pre33.get("red") or []),
          str(d10)[:300])
    check("C33b 表头「价格（不含税）」：认得出报价表并按空白金额格报红灯（不再读不出）",
          d05.get("state") == "red" and "没认出报价表" not in (d05.get("detail") or "")
          and ("空着" in (d05.get("detail") or "") or "金额格" in (d05.get("detail") or "")),
          str(d05)[:300])
    code33a, out33a = cw("--work", kw33, "--analysis")
    check("C33c 方案原创性类 DQ 挂「必交件齐全」：分析校验提示改为「—」+文件内人工",
          code33a == 0 and "方案原创性" in out33a and "DQ-10" in out33a, out33a[-400:])

    # ---- C34 批注分级：note 单列、不计待销号，也不进「缺件与拍板清单」 ----
    sec34 = ks33["数据加密处理"]
    tk("comment", str(sec34), "--para", "P2", "--kind", "note", "--text", "说明：此节写法供参考")
    code34, out34 = _run(BR, "--work", kw33, "--pages", "all")

    def _payload(html_path: Path, sid: str) -> dict:
        if not html_path.is_file():
            return {}
        m = re.search(rf'<script type="application/json" id="{sid}">(.*?)</script>',
                      html_path.read_text(encoding="utf-8"), re.S)
        return json.loads(m.group(1)) if m else {}

    wp34 = _payload(kw33 / "review" / "评审台.html", "review-data")
    pp34 = _payload(kw33 / "review" / "写作进度.html", "progress-data")
    cm34 = pp34.get("comments") or []
    open34 = sum(1 for c in cm34 if c.get("kind") != "note")
    note34 = sum(1 for c in cm34 if c.get("kind") == "note")
    note_texts = [c.get("text", "") for c in cm34 if c.get("kind") == "note"]
    check("C34 批注分级：note 单列计数、不计入待销号，且不进缺件与拍板清单",
          code34 == 0 and note34 >= 1 and wp34.get("comments_open") == open34
          and wp34.get("comments_note") == note34
          and (pp34.get("totals") or {}).get("comments") == open34
          and (pp34.get("totals") or {}).get("comments_note") == note34
          and not any(any(t and t in (i.get("text") or "") for t in note_texts)
                      for i in (pp34.get("todo_items") or [])),
          f"exit={code34} open={wp34.get('comments_open')}/{open34} "
          f"note={wp34.get('comments_note')}/{note34}")

    print(f"\n=== chain_smoke：PASS {len(PASS)} / FAIL {len(FAIL)}（工作区 {WORK}）===")
    for f in FAIL:
        print("  ✗", f)
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
