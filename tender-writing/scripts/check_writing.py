#!/usr/bin/env python3
"""check_writing.py — 正文机器校验（提示不是门禁，收尾前必须全绿）。

五种模式：
    python3 check_writing.py --guide                 校验写作指引（格式契约）
    python3 check_writing.py --analysis              校验分析登记表（coverage + 出处引用三层）
    python3 check_writing.py --outline               目录来源标注对账（悬空/未引用来源ID）
    python3 check_writing.py --section <节.docx>     单节自查（占位/残字/素材使用率/残留/格式件保真）
    python3 check_writing.py [--old-names "a,b"]     全局：承诺比对 + 节间查重 + 占位清点 + 残留
                                                     + 格式件保真（红线：挂 TPL 的节表格须同原件）

单节自查与全局校验后面跟一段**文档检查**（金额验算、表格版式、图片、内部对账编号等，
引擎在 docx_toolkit.inspect_docx）：只出文字结论 + 一张表，不改变退出码——检查只负责发现，
拦不拦是红线的事；用户要求修订才动文件。

五种模式的结论行之前印一块「用户要求」（work/用户要求.md 的条目；没有这份文件不印，
老工作区输出不变）：那份文件是 agent 写、agent 读的，脚本只负责复印到必经位置——
长跑压缩、中断续写之后，每节自查都重看一遍。只复印，不解析意思、不判断照没照办。

本模块同时是共用纯函数的落点（build_review / apply_review / build_dispatch 从这里
import，依赖方向恒为 上游→本模块，禁止反向）：table_rows / _read / _resolve_source /
_split_tables / _registry_payload / _parse_annotations / ID_RE / LNUM_RE /
load_user_rules / format_user_rules。

依赖：python-docx。
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
import time
import zipfile
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
# 环节间共享模块解析（三形态）：单技能扁平包（全部环节脚本同目录）→ 五技能
# 平级 ../<环节> → stages/<环节> 收纳布局；都缺才报错。
# 本段是发货源码：打包器不再装配时替换——本地电池测到的就是发货版。
_SCRIPTS_DIR = Path(__file__).resolve().parent
_STAGE_ROOT = _SCRIPTS_DIR.parent
# tender-review 这一项给 _stage_gate 的指路话用（缺了它，「面板未首开」的提示语自己会抛
# KeyError——闸拦住了，路没指）
_SENTINEL = {"tender-docx": "docx_toolkit.py", "tender-writing": "check_writing.py",
             "tender-review": "build_review.py"}


def _sibling_scripts(name: str) -> Path:
    if (_SCRIPTS_DIR / _SENTINEL[name]).is_file():
        return _SCRIPTS_DIR
    for cand in (_STAGE_ROOT.parent / name, _STAGE_ROOT / "stages" / name):
        scripts = cand / "scripts"
        if scripts.is_dir():
            return scripts
    raise SystemExit(
        f"缺少兄弟环节 {name}（单包 / 平级 / stages 三形态均未找到）：{_STAGE_ROOT.parent}"
    )


_DOCX_SCRIPTS = _sibling_scripts("tender-docx")
sys.path.append(str(_DOCX_SCRIPTS))
from docx_toolkit import (  # noqa: E402
    _LOWER_RE, _ROW_PLACEHOLDER, _cn_amount, _num, _work_docx, allow_format_set, build_tree,
    cell_text_full, ff_outline_tpl, ff_tpl_registry, format_fidelity, format_findings,
    guard_dump_path, inspect_docx, inspect_files, iter_blocks, para_text_full, parse_outline,
    require_docx, sanitize_name,
)

# python-docx 惰性加载：顶层 import 会让未装依赖的环境（沙箱评测、纯净解释器）
# 在启动第一步就崩，--help 都出不来。用到 docx 符号的函数经 _load_docx() 取。
Document = None  # type: ignore[assignment]
qn = None


def _load_docx() -> None:
    """幂等加载 python-docx 到本模块全局（缺依赖由 require_docx 给中文提示后退出）。"""
    global Document, qn
    if Document is not None:
        return
    require_docx()
    import docx as _docx
    from docx.oxml.ns import qn as _qn
    Document, qn = _docx.Document, _qn


PLACEHOLDER = re.compile(r"【\s*(待补|待澄清|待确认|待补充|待定|待核验)[^】]*】|TODO|FIXME")
MD_RESIDUE = re.compile(r"^(#{1,6}\s|\||\*\*|```)")
WEAK_MD = re.compile(r"^-\s")
MATERIAL_TOKEN = re.compile(r"^(.+\.docx)\s+L(\d+)(?:-L?(\d+))?$")
# 指引缺口/备注列的待办标记——列里声明了缺口或批注待办，节 docx 就必须带
# Word 批注（散文参数化回避不替代批注：待拍板事项要以批注台账为载体点给用户）
GAP_MARK = re.compile(r"【缺|批注")
# 承诺说明列实现腔（warning 级）：说明列会原样展示给用户，「须用户确认××」
# 「决定/影响××」开头的是判定逻辑不是问句——用户不知道该怎么答
PROMISE_NOTE_IMPL = re.compile(r"须用户(确认|核实|提供)|^(决定|影响)")
# 小标题自带编号形态（一、/（一）/1. 式）——合册按树深度接续节号，会双重编号
HEADING_NUMBERING = re.compile(r"^[一二三四五六七八九十]+、|^[（(][一二三四五六七八九十]+[)）]|^\d+[.、]")
LEGAL_MODES = {"素材修订", "格式跟随", "推理撰写", "—"}


def _base_name(tok_path: str) -> str:
    """素材 token 的文件名：剥目录前缀，/ 与 \\ 都认（Windows 环境的 agent 可能
    写反斜杠路径——Path().name 在 posix 下不认 \\，归一失效会重新绕开核对与查重）。"""
    return re.split(r"[/\\]", tok_path)[-1]
FIGURE_ORDER = ("表", "分层", "甘特", "流程", "泳道", "矩阵", "数据")
LEGAL_FIGURES = set(FIGURE_ORDER)
# 语言纪律七条的可字面匹配子集（提示不是门禁，warning 级）
AI_FLAVOR = re.compile(
    r"标志着|至关重要|彰显了?|奠定[了]?坚实基础|保驾护航|行业专家认为|"
    r"大量实践证明|业界普遍(?:认为|认同)|有信心、有能力")
PROMISE_SNAPSHOT = "关键事实与承诺.snapshot.json"

# ---- 登记表与目录标注共用常量（原 build_review / apply_review 定义，1.8.0 下沉）----
ID_RE = re.compile(r"^(MAND|TPL|REQ|SCORE|DQ)-\d{1,3}$", re.I)
LNUM_RE = re.compile(r"L(\d+)")
# 评分登记表的「落点形态」（analysis-lite §4）：这个评分项在目录里用什么承载——方案章=写方案、
# 按要点开节；响应表=偏离表/逐条响应表；证据件=证书业绩等复印件；报价表=价格分的承载；
# 不设落点=成交规则等说明行，目录里不要求落点。旧登记表没有这一列时，落点对账整段不跑
SCORE_CARRIERS = ("方案章", "响应表", "证据件", "报价表", "不设落点")
# 废标条款的「自检项」与「核对方式」（analysis-lite §5）：自检项决定递交前自检跑哪个检查器
# （「—」=没有机械核对）；自动=脚本在节文件上核，文件内人工/递交动作=进收尾的人工核对
# 清单，无关=履约、现场行为这类与标书正文无关的条款
SELF_CHECKS = ("响应有效期", "报价上限", "负偏离", "报价表空格", "必交件齐全", "—")
DQ_MODES = ("自动", "文件内人工", "递交动作", "无关")
# 方案原创性/质量类条款（「直接复制采购文件要求作为服务方案」「照抄」等）——机械核对只能看
# 文件在不在，核不了照抄，不能挂「必交件齐全」。注意别把「复制件/复印件」这类材料措辞扫进来。
PLAGIARISM_RE = re.compile(r"照抄|抄袭|套用|直接复制|原样复制|复制(?:采购|招标|磋商)文件")
# 评分要点里的枚举形态（「包括但不限于 A、B、C」「①②③」「1. 2. 3.」）——方案章评分类
# 见到枚举而要点拆分为空时提醒（提醒不是门：有的枚举是分档描述不是要点）
_SCORE_ENUM = re.compile(r"包括但不限于|[①-⑳]|(?:^|[、；;，,]\s*)(?:[1-9]|1[0-9])[、.．)）]")
ANALYSIS_FILES = ("structure.md", "requirements-format.md", "requirements-business.md",
                  "evaluation.md", "disqualification.md")
# 出处单元格里的独立文件名形态（「招标文件.docx L…」「xx.docx（L…）」）
_FILENAME_LIKE = re.compile(r"^(?P<fn>[^\s（();；/]+?\.(?:docx|pdf|txt|md))(?=[\s（(]|$)")
# coverage 段头（兼容「## coverage」「## coverage 声明」「四、coverage 声明」各形态）
_COVERAGE_HEAD = re.compile(
    r"^#{2,6}\s*(?:[一二三四五六七八九十]+[、.．]?\s*)?coverage\s*(?:声明)?\s*[:：]?\s*$", re.I)
# 缺口/备注列读者分离（warning 级）：该列会被摘出独立展示给用户——实现名词与
# 代词回指摘出后读不通（真机用户反馈「真看不懂」换来的两条）
NOTE_TOOL_RE = re.compile(r"parse_document|docx_toolkit|check_writing|build_review"
                          r"|serve_review|apply_review|build_dispatch|python3|--\w+")
NOTE_ANAPHORA_RE = re.compile(r"上述|以上|前述|上表|前面|前文")
# 指引缺口/备注列里的格式件结构变更（warning 级）：「改为两列」「重排为可填表」是
# 擅自改招标格式件的决定，写进指引就等于下达施工令（之江实验室项目真机事故：
# 备注一句「改为两列项目/内容表」，两列键值表一路写到交付稿）。硬拦在节文件层的
# 格式件保真核对，这里只在决定刚落纸时提醒一句
NOTE_FORMAT_RESTRUCTURE = re.compile(
    r"(?:改为|改成|重排为|重做成|调整为|简化为|换为)[^，；。|]{0,10}"
    r"(?:两列|三列|多列|键值|可填表|简表|项目[／/]内容)"
    r"|(?:无法|不能|没法)[^，；。|]{0,6}(?:逐格|按原表|原样)")
# 格式件保真问题在问题清单里的识别（红线指令替换「校验跑完直接合册」用）
FORMAT_ISSUE_RE = re.compile(r"招标格式件")


def die(msg: str, code: int = 1):
    print(f"[校验失败] {msg}")
    sys.exit(code)


def norm(s: str) -> str:
    return re.sub(r"\s+", "", s or "")


_UNIT_SYN = {"个月": "月", "小时": "时", "日": "天", "名": "人"}
_UNIT_TEXT = {"天": "天|日", "月": "月", "时": "时|小时", "人": "人|名",
              "年": "年", "周": "周", "%": "%", "份": "份", "次": "次", "工作日": "工作日"}


def _unit_pairs(value: str) -> list[tuple[str, str]]:
    """承诺值里的「数字+单位」对（个月/小时/日/名 归一，工作日单独保留）。"""
    out = []
    for m in re.finditer(r"(\d+(?:\.\d+)?)(个月|工作日|小时|天|日|月|年|周|%|人|名|份|次)", value):
        d, u = m.group(1), m.group(2)
        out.append((d, "工作日" if u == "工作日" else _UNIT_SYN.get(u, u)))
    return out


def digit_seq_hit(value: str, texts: list[str]) -> bool:
    """承诺比对：数字序列按原顺序出现在任一正文里，且「数字+单位」对得上（「30 天」不放过
    正文「30 个工作日」——单位异是真差异；「个月/月」「小时/时」「日/天」「名/人」同义归
    一）。单数字值也走这条（「3 个月」「5 人」）；没有单位的纯数字仍要求两位以上，纯文字值
    不算命中——真漏写不能被洗掉。2026-12-30 复盘：逐字比对逼得模型改清单去迁就正文，
    改为数字+单位默认匹配。"""
    runs = re.findall(r"\d+(?:\.\d+)?", value)
    if not runs:
        return False
    pairs = _unit_pairs(value)
    strong_num = sum(len(d) for d in runs) >= 2
    if not pairs and not strong_num:
        return False
    for t in texts:
        tseq = re.findall(r"\d+(?:\.\d+)?", t)
        it = iter(tseq)
        if not all(any(d == x for x in it) for d in runs):
            continue
        if pairs:
            ok = True
            for d, u in pairs:
                alts = _UNIT_TEXT.get(u, re.escape(u))
                if not re.search(re.escape(d) + r"(?:个)?(?:" + alts + r")", t):
                    ok = False
                    break
            if ok:
                return True
        elif strong_num:
            return True
    return False


def shingles(text: str, k: int = 10) -> set[str]:
    t = norm(text)
    return {t[i:i + k] for i in range(0, max(0, len(t) - k + 1))} if len(t) >= k else ({t} if t else set())


def docx_text(path: Path) -> tuple[str, list[tuple[str, str]]]:
    """全文 + 定位片段列表（P#/T#R#C → 文本）。"""
    doc = Document(str(path))
    labeled: list[tuple[str, str]] = []
    pi = ti = 0
    for block in iter_blocks(doc):
        if hasattr(block, "rows"):
            ti += 1
            seen: list = []
            for ri, row in enumerate(block.rows, 1):
                for ci, cell in enumerate(row.cells, 1):
                    if any(cell._tc is t for t in seen):
                        continue
                    seen.append(cell._tc)
                    labeled.append((f"T{ti}R{ri}C{ci}", cell_text_full(cell)))
            continue
        pi += 1
        labeled.append((f"P{pi}", para_text_full(block._p)))
    return "\n".join(t for _, t in labeled), labeled


def table_rows(md_text: str) -> list[list[str]]:
    rows = []
    for line in md_text.splitlines():
        s = line.strip()
        if not (s.startswith("|") and s.endswith("|")):
            continue
        cells = [c.strip() for c in s[1:-1].split("|")]
        if all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
            continue
        rows.append(cells)
    return rows


def scan_ai_flavor(name: str, labeled: list[tuple[str, str]]) -> list[str]:
    """AI 腔词表扫描（warning 级，每份文件最多列 3 处，指向语言纪律七条）。"""
    hits: list[str] = []
    for loc, frag in labeled:
        for m in AI_FLAVOR.finditer(frag):
            ctx = frag[max(0, m.start() - 12):m.end() + 12].replace("\n", " ").strip()
            hits.append(f"{name}:{loc} 疑似 AI 腔「{m.group(0)}」：…{ctx}…（改写见 section-writing 语言纪律）")
            if len(hits) >= 3:
                return hits
    return hits


# ---------------------------------------------------------------- 共用纯函数（下沉）

def _read(path: Path) -> str:
    """读文件文本；不存在返回空串（登记表缺失按各校验自己点名）。"""
    return path.read_text(encoding="utf-8") if path.is_file() else ""


# ---------------------------------------------------------------- 用户要求（复印）
# work/用户要求.md 记的是用户明确表达的、关于这次标书怎么读/怎么分析/怎么写的要求
# （口径在入口 references/stage-gates.md「用户要求」节）。这份文件 agent 写、agent 读；
# 脚本只负责复印：五种模式结论行之前印一遍，build_dispatch 内联进批次提示词（子任务只拿
# 那份说明书，看不到对话）。不解析意思、不检查照没照办；没有这份文件时什么都不印。
# 条数超过 RULES_WARN（经验值，不是标定值）提醒合并：条目越多，子任务越读不进去。
RULES_RELPATH = "用户要求.md"
RULES_WARN = 30
_RULE_BULLET = re.compile(r"^(?:[-*+]|\d+[.、)])\s+(.*)$")


def load_user_rules(work: Path) -> list[tuple[str, str]]:
    """读 work/用户要求.md → [(小节, 条目原文)]；没有文件、读不出或没有条目返回空表。

    ## / ### 标题设小节名，# 标题清空；列表符（- * + 1.）起一条，其余非空行并入上一条
    （续行）；第一个标题之前的说明文字不读。Markdown 表格行也读：表头认「要求／事项」列，
    数据行只取那一列照抄（其余列是模型自己的处理说明，不进条目；没有该列的表格整张跳过
    ——2026-12-29 D05 真跑：模型把两条要求写成「日期｜要求｜适用范围｜落实方式」四列表，
    原解析器读出 0 条，〔用户要求〕块消失）。先按 UTF-8（去 BOM）读，失败退 GB18030——
    用户在中文 Windows 的记事本里改过这份文件，不能让整个校验跟着崩。
    """
    path = Path(work) / RULES_RELPATH
    try:
        if not path.is_file():
            return []
        raw = path.read_bytes()
    except OSError:
        return []
    text = ""
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = raw.decode("utf-16")  # 记事本「Unicode」另存的是带 BOM 的 UTF-16
    else:
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            text = raw.decode("utf-8-sig", errors="replace")
    rules: list[tuple[str, str]] = []
    group = ""
    table_hdr: list[str] | None = None   # 当前 Markdown 表的表头；None＝不在表里
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if line.startswith("##"):
            group = line.lstrip("#").strip()
            table_hdr = None
            continue
        if line.startswith("#"):
            group = ""
            table_hdr = None
            continue
        if line.startswith("|") or line.startswith("｜"):
            cells = [c.strip() for c in re.split(r"[|｜]", line)]
            if cells and cells[0] == "":
                cells = cells[1:]
            if cells and cells[-1] == "":
                cells = cells[:-1]
            if not cells:
                continue
            if all(re.fullmatch(r":?-{2,}:?", c) for c in cells):
                continue                      # 表头分隔行
            if table_hdr is None:
                table_hdr = cells             # 首个表行按表头处理
                continue
            take = None
            for i, h in enumerate(table_hdr):
                if ("要求" in h or "事项" in h) and i < len(cells) and cells[i]:
                    take = i
                    if "事项" in h and "要求" not in h and i + 1 < len(cells) and cells[i + 1]:
                        take = i + 1          # 「事项｜内容」键值形态：取值列
                    break
            if take is not None:
                rules.append((group, cells[take]))
            continue
        table_hdr = None
        m = _RULE_BULLET.match(line)
        if m:
            if m.group(1).strip():
                rules.append((group, m.group(1).strip()))
        elif rules:
            rules[-1] = (rules[-1][0], f"{rules[-1][1]} {line}")
    return rules


def format_user_rules(rules: list[tuple[str, str]], head: str) -> str:
    """把条目排成一块回显文字；首行由调用方给（check_writing 与 build_dispatch 的说法不同）。"""
    lines = [head]
    lines += [f"  · {(f'[{group}] ') if group else ''}{text}" for group, text in rules]
    if len(rules) > RULES_WARN:
        lines.append(f"  ⚠️ 超过 {RULES_WARN} 条——同一意思合并、只管一次的删掉；条目越多，子任务越读不进去")
    return "\n".join(lines)


_LEN_RANGE = re.compile(r"(\d{2,4})\s*[-–—~～至到]\s*(\d{2,4})\s*字")


def _user_length_range(rules: list[tuple[str, str]]) -> tuple[int, int] | None:
    """用户要求条目里的字数区间（「每节正文写简短一些，300 到 500 字就够」）→ (下限, 上限)；
    没给区间返回 None。只认两数区间——「至少 X 字」「X 字左右」这类单边说法不核。"""
    for _, text in rules:
        m = _LEN_RANGE.search(text)
        if m:
            lo, hi = int(m.group(1)), int(m.group(2))
            if 0 < lo < hi:
                return lo, hi
    return None


def _guide_rows(work: Path) -> dict[str, dict]:
    """写作指引 → {sanitize_name(节名): {mode, note}}（缺文件或没有「模式」列表头返回空表——阴性口径）。
    模式定节类型（格式件／方案正文），缺口/备注列认物理附件（扫描件页）——自检按类型分流用。"""
    rows = table_rows(_read(work / "body" / "写作指引.md"))
    if not rows or not any("模式" in c for c in rows[0]):
        return {}
    header = [c.strip() for c in rows[0]]
    mi = next((i for i, c in enumerate(header) if "模式" in c), None)
    ni = next((i for i, c in enumerate(header) if "缺口" in c or "备注" in c), None)
    out: dict[str, dict] = {}
    for r in rows[1:]:
        key = (r[0] or "").strip() if r else ""
        if not key:
            continue
        out[sanitize_name(key)] = {
            "mode": (r[mi] or "").strip() if mi is not None and mi < len(r) else "",
            "note": (r[ni] or "").strip() if ni is not None and ni < len(r) else "",
        }
    return out


def _guide_modes(work: Path) -> dict[str, str]:
    """写作指引 → {节名: 模式}（缺文件或没有「模式」列表头返回空表——阴性口径）。"""
    return {k: v["mode"] for k, v in _guide_rows(work).items()}


def _tpl_leaf_names(work: Path) -> set[str]:
    """挂了模板编号的叶子节名（sanitize_name 后）——格式件节与 format_fidelity 同口径：
    只认目录「来源标注」里的 TPL，登记表里查得到。"""
    outline = _read(work / "outline" / "tender-response-docs.md")
    registry = ff_tpl_registry(work)
    if not outline or not registry:
        return set()
    return {sanitize_name(title) for _, title, ids in ff_outline_tpl(outline)
            if any(i in registry for i in ids)}


def _section_kind(work: Path, name: str, tpl_leaves: set[str] | None = None) -> str:
    """节类型：form（格式件／模板）／narrative（方案正文）／evidence（物理附件扫描页）／unknown。

    优先级 form > narrative > evidence > unknown：
    - 「主要人员简历与资质」这种推理撰写 + 物理附件提示按 narrative 走——缺证书扫描件是
      评分证据件的事，不在「未提交针对性方案」这类必交件自检里误红；
    - 模式是「—」且缺口/备注写物理附件/扫描件/复印件/贴入的才是 evidence（营业执照这类壳节）。
    """
    key = sanitize_name(name)
    tpl = tpl_leaves if tpl_leaves is not None else _tpl_leaf_names(work)
    if key in {sanitize_name(t) for t in tpl}:
        return "form"
    g = _guide_rows(work).get(key, {})
    mode, note = g.get("mode", ""), g.get("note", "")
    if "格式" in mode or "模板" in mode:
        return "form"
    if "推理" in mode or "正文" in mode:
        return "narrative"
    if re.search(r"物理附件|扫描件|复印件|贴入", note):
        return "evidence"
    return "unknown"


def _check_user_length(work: Path, rules: list[tuple[str, str]],
                       texts: dict, warnings: list[str]) -> None:
    """用户要求条目里写了「300 到 500 字」这类区间时，对写作指引标「推理撰写」的节核篇幅
    （封面/目录与格式件不算；多册按「册名/节名」键对上）。低于下限/超上限各一条提示，提示级
    不拦；用户没提字数、没有指引时零输出（阴性）。2026-12-29 opencode 真机：用户说了
    「每节 300 到 500 字」，26 个方案节里 15 节不足 300 字，收尾没提。"""
    _load_docx()
    rng = _user_length_range(rules)
    if not rng:
        return
    modes = _guide_modes(work)
    targets = {n for n, m in modes.items() if "推理" in m and n not in ("封面", "目录")}
    if not targets:
        return
    lo, hi = rng
    below: list[str] = []
    above: list[str] = []
    for p, (full, _) in texts.items():
        key = p.stem if p.parent.name == "body" else f"{p.parent.name}/{p.stem}"
        if key not in targets and p.stem not in targets:
            continue
        n = len(re.sub(r"\s+", "", full))
        if n < lo:
            below.append(f"{p.stem}（{n} 字）")
        elif n > hi:
            above.append(f"{p.stem}（{n} 字）")
    if below:
        more = "…" if len(below) > 8 else ""
        warnings.append(f"用户要求正文 {lo}–{hi} 字：{len(below)} 节低于下限"
                        f"（{'、'.join(below[:8])}{more}）——对照评分要点把措施细节补实；"
                        f"用户没提字数要求时不核这条")
    if above:
        more = "…" if len(above) > 8 else ""
        warnings.append(f"用户要求正文 {lo}–{hi} 字：{len(above)} 节超过上限"
                        f"（{'、'.join(above[:8])}{more}）——压缩或把内容拆到别的节")


def _check_user_length_section(work: Path, section: Path,
                               rules: list[tuple[str, str]], warnings: list[str]) -> None:
    """单节自查的字数区间版：本节在指引里标「推理撰写」且区间外才提示（区间内零输出）。"""
    _load_docx()
    rng = _user_length_range(rules)
    if not rng:
        return
    modes = _guide_modes(work)
    mode = modes.get(section.stem)
    if not mode or "推理" not in mode or section.stem in ("封面", "目录"):
        return
    text, _ = docx_text(section)
    n = len(re.sub(r"\s+", "", text))
    lo, hi = rng
    if n < lo:
        warnings.append(f"用户要求正文 {lo}–{hi} 字：本节 {n} 字，低于下限——对照评分要点把措施细节补实")
    elif n > hi:
        warnings.append(f"用户要求正文 {lo}–{hi} 字：本节 {n} 字，超过上限——压缩或把内容拆到别的节")


def _resolve_source(cell: str, last_file: str) -> tuple[str, str, int | None]:
    """出处线索 → (展示串, 文件名, 首行号)。「同文件」回填最近出现的文件名。"""
    cell = (cell or "").strip()
    m = re.match(r"^(\S+\.(?:docx|pdf|txt|md))\s+(.*)$", cell)
    if m:
        fname, rest = m.group(1), m.group(2)
    elif cell.startswith("同文件") and last_file:
        fname, rest = last_file, cell[len("同文件"):].strip()
    else:
        fname, rest = (last_file or ""), cell
    lm = LNUM_RE.search(rest)
    return f"{fname} {rest}".strip(), fname, (int(lm.group(1)) if lm else None)


def _split_tables(rows: list[list[str]], header_kw: list[str]) -> list[dict]:
    """按表头关键词拆分同文件的多张登记表；其它「序号」表头行会关闭当前表
    （requirements-format.md 里 MAND 表与 TPL 表相邻，不关表会把对方的行吞进来）。"""
    tables, cur = [], None
    for r in rows:
        joined = "".join(r)
        is_sep = all(re.fullmatch(r":?-{2,}:?", c.strip()) for c in r if c.strip())
        has_src = any("出处" in c or "线索" in c for c in r)
        # 明文排版要求的规格表（「项目|取值|依据|确定/疑似」）紧跟在模板表后面、表头不带
        # 「出处」——不关表就被吞成 TPL-05 起的幻影行（出处列为空、来源对账多出一串）
        spec_hdr = {"项目", "取值"} <= {c.strip() for c in r}
        if any(k in c for c in r for k in header_kw) and has_src:
            cur = {"header": [c.strip() for c in r], "rows": []}
            tables.append(cur)
        elif is_sep:
            continue
        elif cur is not None and (spec_hdr or (has_src and (
                "序号" in joined or len(r) != len(cur["header"])))):
            # 另一张登记表的表头（「序号」式，或如「▲条款|内容要点|出处」无序号
            # 式——列数与当前表不符即关表，防其表头与数据被吞进当前表错列校验）
            cur = None
        elif cur is not None:
            cur["rows"].append([c.strip() for c in r])
    return tables


def _dq_registry(work: Path) -> dict[str, dict]:
    """废标清单（新形态：表头含「核对方式」）→ DQ-xx 条目，行序即编号。触发条件与后果
    一并带上——自检报红灯时把后果原文写进报错。旧四列清单不产出编号：那是一张给人读的
    清单，落点对账与递交前自检都不介入，老工作区的输出不变。"""
    out: dict[str, dict] = {}
    path = Path(work) / "analysis" / "disqualification.md"
    if not path.is_file():
        return out
    for t in _split_tables(table_rows(_read(path)), ["条款摘要"]):
        header = t["header"]
        ci_mode = _hdr_col(header, "核对方式")
        if ci_mode is None:
            continue
        ci_text = _hdr_col(header, "条款摘要") or 0
        ci_trig, ci_cons = _hdr_col(header, "触发"), _hdr_col(header, "后果")
        ci_check, si = _hdr_col(header, "自检项"), _hdr_col(header, "出处")
        last_file = ""
        for n, r in enumerate(t["rows"], 1):
            r = (r + [""] * len(header))[:len(header)]

            def cell(i: int | None) -> str:
                return r[i].strip() if i is not None and i < len(r) else ""

            shown, fname, line = _resolve_source(cell(si), last_file)
            if fname:
                last_file = fname
            out[f"DQ-{n:02d}"] = {"type": "DQ", "text": cell(ci_text), "source": shown,
                                  "file": fname or None, "line": line,
                                  "trigger": cell(ci_trig), "consequence": cell(ci_cons),
                                  "mode": cell(ci_mode), "selfcheck": cell(ci_check)}
    return out


def _registry_payload(work: Path) -> tuple[dict, list[dict]]:
    """登记表：编号=清单行序（outline-annotation 约定）。

    评分登记表带「落点形态／要点拆分／满分档」列时，条目多出 carrier／split／band
    （scores 行同步带出）；没有这几列=旧形态，条目字段与改前逐字相同。"""
    registry: dict[str, dict] = {}
    scores: list[dict] = []
    specs = [  # (文件, 表头须含, ID 前缀, 内容列名, 出处列名候选, 分值列名)
        ("analysis/requirements-format.md", ["章节名称"], "MAND", "章节名称", ["原文出处线索"], None),
        ("analysis/requirements-format.md", ["模板名称"], "TPL", "模板名称", ["原文出处线索"], None),
        ("analysis/requirements-business.md", ["需求"], "REQ", "需求", ["出处"], None),
        ("analysis/evaluation.md", ["评分项"], "SCORE", "评分项", ["出处"], "分值"),
    ]
    for relpath, header_kw, prefix, text_col, src_cols, score_col in specs:
        path = work / relpath
        if not path.is_file():
            continue
        tables = _split_tables(table_rows(_read(path)), header_kw)
        for t in tables:
            header = t["header"]
            last_file = ""
            # 评分登记表的新列按表头关键词取（没有这几列就不往条目里加字段）
            extra = ({"carrier": _hdr_col(header, "落点"), "split": _hdr_col(header, "拆分"),
                      "band": _hdr_col(header, "满分档")} if score_col else {})
            for n, r in enumerate(t["rows"], 1):
                r = (r + [""] * len(header))[:len(header)]
                cid = f"{prefix}-{n:02d}"
                ti = next((i for i, c in enumerate(header) if text_col in c), 0)
                si = next((i for i, c in enumerate(header) for sc in src_cols if sc in c), len(header) - 1)
                text = r[ti] if ti < len(r) else ""
                source_raw = r[si] if si < len(r) else ""
                shown, fname, line = _resolve_source(source_raw, last_file)
                if fname:
                    last_file = fname
                entry = {"type": prefix, "text": text, "source": shown,
                         "file": fname or None, "line": line}
                if score_col:
                    sci = next((i for i, c in enumerate(header) if score_col in c), None)
                    if sci is not None and sci < len(r):
                        entry["score"] = r[sci]
                    row = {"id": cid, "item": text, "score": entry.get("score", ""),
                           "points": next((r[i] for i, c in enumerate(header)
                                           if "评分要点" in c and i < len(r)), "")}
                    if extra["carrier"] is not None:
                        entry["carrier"] = r[extra["carrier"]].strip()
                        entry["points"] = row["points"]   # 派发批次展开评分依据用（旧形态不带）
                    if extra["split"] is not None:
                        entry["split"] = _split_phrases(r[extra["split"]])
                    if extra["band"] is not None:
                        entry["band"] = r[extra["band"]].strip()
                    row.update({k: entry[k] for k in ("carrier", "split", "band") if k in entry})
                    scores.append(row)
                registry[cid] = entry
    registry.update(_dq_registry(work))
    return registry, scores


def _parse_annotations(lines: list[str]) -> dict[int, dict]:
    """每卷的 来源标注/目录说明 `名称 :: 内容` 映射（按文件行序）。"""
    result: dict[int, dict] = {}
    vi, sec = -1, None
    for ln in lines:
        if ln.startswith("# 响应文件："):
            vi += 1
            sec = None
            result[vi] = {"name": ln[len("# 响应文件："):].strip(), "src:": {}, "desc:": {}}
        elif ln.startswith("## ") and vi >= 0:
            sec = ln[3:].strip()
        elif vi >= 0 and sec in ("来源标注", "目录说明") and ln.lstrip().startswith("- "):
            body = ln.strip()[2:]
            if " :: " in body:
                name, rest = body.split(" :: ", 1)
                result[vi]["src:" if sec == "来源标注" else "desc:"].setdefault(
                    name.strip(), rest.strip())
    return result


def _norm_id(s: str) -> str:
    """来源 ID 归一：MAND-1 / mand-01 → MAND-01（对账两侧同规）。"""
    m = re.match(r"^(MAND|TPL|REQ|SCORE|DQ)-0*(\d{1,3})$", s.strip(), re.I)
    return f"{m.group(1).upper()}-{int(m.group(2)):02d}" if m else s.strip().upper()


def _hdr_col(header: list[str], kw: str) -> int | None:
    """表头里第一个含 kw 的列下标（取列口径与登记表一致：关键词包含、先到先得）。"""
    return next((i for i, c in enumerate(header) if kw in c), None)


def _split_phrases(cell: str) -> list[str]:
    """「要点拆分」格 → 原文词组列表（全角「｜」分隔；词组自身可含顿号）。"""
    return [p.strip() for p in (cell or "").split("｜") if p.strip() and p.strip() != "—"]


def _structure_rows(work: Path) -> dict[str, str]:
    """structure.md「字段｜值｜出处」→ {字段: 值}（同名字段先到先得）。递交前自检的参数
    （最高限价、响应有效期）从这里取——登记表是唯一事实源，取不到就按读不出报。"""
    p = Path(work) / "analysis" / "structure.md"
    out: dict[str, str] = {}
    if p.is_file():
        for r in table_rows(_read(p)):
            r = (r + ["", ""])[:2]
            k = r[0].strip()
            if k and k not in ("字段", "项目", "条目"):
                out.setdefault(k, r[1].strip())
    return out


# ---------------------------------------------------------------- --analysis

# 登记表头部声明行（本包约定：> 来源文件：`xxx.docx`…。下表「同文件」即指该文件。
# 尾巴兼容「`（注释…）」「`。下表…」与裸行尾三种形态）
_HDR_SOURCE_RE = re.compile(r"^>\s*来源文件[：:]\s*`?([^`（(\n]+?)`?\s*(?:[（(。；]|$)")


def _declared_source(text: str) -> str:
    """登记表头部的来源文件声明名（不看集合——是否合法由调用方对账）。"""
    for ln in text.splitlines()[:12]:
        m = _HDR_SOURCE_RE.match(ln.strip())
        if m:
            return m.group(1).strip()
    return ""


def _split_top(cell: str, seps: str) -> list[str]:
    """只在括号深度 0 处按 seps 分割——括号内的「；」是行文注释不是多出处分隔。"""
    out: list[str] = []
    buf: list[str] = []
    depth = 0
    for ch in cell:
        if ch in "（(":
            depth += 1
        elif ch in "）)":
            depth = max(0, depth - 1)
        if ch in seps and depth == 0:
            out.append("".join(buf))
            buf = []
        else:
            buf.append(ch)
    out.append("".join(buf))
    return [s.strip() for s in out if s.strip()]


def _known_sources(work: Path) -> tuple[list[str], dict[str, int], str]:
    """sources.json → (确认来源文件名集合, 各来源解析 md 总行数, 降级提示)。"""
    path = work / "parse" / "sources.json"
    known: list[str] = []
    src_lines: dict[str, int] = {}
    note = ""
    if not path.is_file():
        return known, src_lines, "sources.json 不存在——文件名集合与行号上限校验跳过"
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return known, src_lines, "sources.json 无法解析——文件名集合与行号上限校验跳过"

    def fname_of(entry) -> str:
        if isinstance(entry, str):
            return entry.strip()
        if isinstance(entry, dict):
            v = entry.get("path") or entry.get("file") or ""
            return Path(str(v)).name if v else ""
        return ""

    main_e = data.get("main")
    known += [fname_of(x) for x in main_e] if isinstance(main_e, list) else [fname_of(main_e)]
    known += [fname_of(s) for s in (data.get("supplements") or [])]
    known = [k for k in known if k]
    for fn in known:
        md = work / "parse" / fn / (Path(fn).stem + ".md")
        if md.is_file():
            src_lines[fn] = len(md.read_text(encoding="utf-8", errors="replace").splitlines())
    return known, src_lines, note


def _check_citation(cell: str, known: list[str], src_lines: dict[str, int],
                    table_anchor: dict) -> list[str]:
    """出处单元格三层校验：①锚定（「；」分段独立锚、「/」继承、「同文件」回填
    表级锚）②文件名 ∈ 来源集合 ③L 行号 ≤ 解析 md 总行数。返回问题列表。"""
    msgs: list[str] = []
    for part in _split_top(cell, "；"):
        anchor: str | None = None
        for seg in (s.strip() for s in part.split("/") if s.strip()):
            fn_hit = next((fn for fn in known
                           if seg == fn or seg.startswith(fn + " ")
                           or seg.startswith(fn + "（") or seg.startswith(fn + "(")), "")
            if fn_hit:
                anchor = fn_hit
                table_anchor["file"] = fn_hit
            elif seg.startswith("同文件"):
                if not table_anchor["file"]:
                    msgs.append("用了「同文件」但本表此前没有出现任何文件名锚——首个出处须写全文件名")
                    anchor = ""
                else:
                    anchor = table_anchor["file"]
            elif _FILENAME_LIKE.match(seg):
                msgs.append(f"文件名「{_FILENAME_LIKE.match(seg).group('fn')}」不在已确认来源"
                            f"集合（{'、'.join(known) if known else '空'}）——核对拼写，"
                            f"不得引用未确认或编造的文件")
                anchor = ""
            elif anchor is None:
                msgs.append("缺文件名或「同文件」前缀——每段出处须能独立定位到文件")
            if anchor:
                nums = [int(x) for x in LNUM_RE.findall(seg)]
                if not nums:
                    msgs.append("缺 L 行号引用（如 L97 / L18-L22）")
                elif anchor in src_lines:
                    over = [n for n in nums if n > src_lines[anchor]]
                    if over:
                        msgs.append(f"行号 L{min(over)} 超出「{anchor}」解析结果总行数 "
                                    f"{src_lines[anchor]}——行号只能来自实际读取的区段")
                else:
                    msgs.append(f"引用的「{anchor}」没有解析产物（解析失败降级的文件不可引用）")
    return msgs


def _coverage_section(text: str) -> str | None:
    """coverage 段文本（段头行到下一个 # 行之前）；没有返回 None。"""
    lines = text.splitlines()
    for i, ln in enumerate(lines):
        if _COVERAGE_HEAD.match(ln.strip()):
            seg = [ln]
            for ln2 in lines[i + 1:]:
                if ln2.lstrip().startswith("#"):
                    break
                seg.append(ln2)
            return "\n".join(seg)
    return None


# --analysis 的表规格：(文件名, 表头关键词, 出处列名候选)
_ANALYSIS_TABLE_SPECS = [
    ("structure.md", ["字段"], ["出处"]),
    ("requirements-format.md", ["章节名称"], ["出处", "线索"]),
    ("requirements-format.md", ["模板名称"], ["出处", "线索"]),
    ("requirements-business.md", ["需求"], ["出处"]),
    ("evaluation.md", ["评分项"], ["出处"]),
    ("disqualification.md", ["条款摘要"], ["出处"]),
]


def _check_score_table(ti: int, header: list[str], rows: list[list[str]],
                       issues: list[str], warnings: list[str]) -> None:
    """评分登记表新列的校验（旧四列表没有这些列，整段不跑）：要点拆分的每个词组、满分档
    描述都必须是同行「评分要点」的原文——评标人手里拿的是评分表原文，目录标题按这些词组
    对，转述过就对不上。落点形态须在枚举内。"""
    ci_c, ci_p = _hdr_col(header, "落点"), _hdr_col(header, "评分要点")
    ci_s, ci_b = _hdr_col(header, "拆分"), _hdr_col(header, "满分档")
    ci_name = _hdr_col(header, "评分项")
    if ci_c is None and ci_s is None and ci_b is None:
        return
    for ri, r in enumerate(rows, 1):
        r = (r + [""] * len(header))[:len(header)]
        where = f"analysis/evaluation.md 表{ti}行{ri}"
        item = r[ci_name].strip()[:24] if ci_name is not None else r[0].strip()[:24]
        points = norm(r[ci_p]) if ci_p is not None else ""
        carrier = r[ci_c].strip() if ci_c is not None else ""
        if carrier and carrier not in SCORE_CARRIERS:
            issues.append(f"{where} 落点形态「{carrier}」不在枚举内（{'／'.join(SCORE_CARRIERS)}）")
        if ci_s is not None:
            for ph in _split_phrases(r[ci_s]):
                if norm(ph) not in points:
                    issues.append(f"{where} 要点拆分「{ph}」不是评分要点的原文——照抄「评分要点」"
                                  f"格里的原词组（全角「｜」分隔）")
            raw = r[ci_s].strip()
            if (not raw and carrier == "方案章" and ci_p is not None and _SCORE_ENUM.search(r[ci_p])):
                warnings.append(f"{where} 评分项「{item}」的评分要点里有枚举出来的要点，「要点拆分」"
                                f"却是空的——逐个要点拆开（原文词组），目录才能逐要点开节；"
                                f"枚举的是分档不是要点的，在拆分格写「—」")
        if ci_b is not None and r[ci_b].strip() not in ("", "—") and norm(r[ci_b]) not in points:
            issues.append(f"{where} 满分档「{r[ci_b].strip()[:24]}」不是评分要点的原文——照抄最高档那一句")


def _check_dq_table(ti: int, header: list[str], rows: list[list[str]],
                    structure: dict[str, str], issues: list[str],
                    warnings: list[str]) -> None:
    """废标清单新列的校验（旧四列清单没有「核对方式」列，整段不跑）：两个枚举；自检项
    不是「—」的条款由脚本自动核；机械核对要的参数（最高限价、响应有效期）须在 structure.md；
    方案原创性类条款挂「必交件齐全」给提示（机械核对核不了照抄）。"""
    ci_mode, ci_check = _hdr_col(header, "核对方式"), _hdr_col(header, "自检项")
    if ci_mode is None:
        return
    ci_text = _hdr_col(header, "条款摘要") or 0
    ci_trig = _hdr_col(header, "触发条件")
    need_key = _PARAM_HAS
    for ri, r in enumerate(rows, 1):
        r = (r + [""] * len(header))[:len(header)]
        where = f"analysis/disqualification.md 表{ti}行{ri}（DQ-{ri:02d}「{r[ci_text].strip()[:16]}」）"
        mode = r[ci_mode].strip()
        check = r[ci_check].strip() if ci_check is not None else ""
        if mode not in DQ_MODES:
            issues.append(f"{where} 核对方式「{mode}」不在枚举内（{'／'.join(DQ_MODES)}）")
        if check and check not in SELF_CHECKS:
            issues.append(f"{where} 自检项「{check}」不在枚举内（{'／'.join(SELF_CHECKS)}）")
        if check not in ("", "—") and mode != "自动":
            issues.append(f"{where} 自检项不是「—」时核对方式必须是「自动」——脚本按自检项在节文件"
                          f"上核；核不了的，自检项写「—」、核对方式改「文件内人工」")
        _semantics = f"{r[ci_text].strip()} {r[ci_trig].strip() if ci_trig is not None else ''}"
        if check == "必交件齐全" and PLAGIARISM_RE.search(_semantics):
            warnings.append(f"{where} 条款是方案原创性/质量要求，不是缺材料——自检项写「—」、"
                            f"核对方式改「文件内人工」；挂「必交件齐全」只能核文件在不在，"
                            f"核不了照抄，硬门槛还会把它当缺材料要东西")
        key = need_key.get(check)
        if key and not _structure_value(structure, key):
            issues.append(f"{where} 自检项「{check}」要的参数在 structure.md 里没有——补一行 "
                          f"「| {key} | <原文取值> | <出处> |」，自检按它比")


def check_analysis(work: Path) -> tuple[list[str], list[str]]:
    """分析登记表机器校验：五表存在性 + coverage 声明 + 出处引用三层。
    移植自客户端 validate_analysis（列形按本包六表契约适配）。"""
    issues: list[str] = []
    warnings: list[str] = []
    adir = work / "analysis"
    if not adir.is_dir():
        return ["work/analysis/ 不存在——先走第二步要点提取"], warnings
    known, src_lines, src_note = _known_sources(work)
    if src_note:
        warnings.append(src_note)
    structure = _structure_rows(work)

    present = sorted(p.name for p in adir.glob("*.md"))
    for f in ANALYSIS_FILES:
        if f not in present:
            issues.append(f"analysis/{f} 缺失（五张登记表必查——对应环节未跑或被删）")
    if "clarifications.md" not in present:
        warnings.append("analysis/clarifications.md 不存在——本项按无澄清处理（确有澄清请登记）")
    for extra in present:
        if extra not in ANALYSIS_FILES and extra != "clarifications.md":
            warnings.append(f"analysis/ 未识别的文件（不在登记表清单）：{extra}")

    n_cited = 0
    for fname, header_kw, src_cols in _ANALYSIS_TABLE_SPECS:
        path = adir / fname
        if not path.is_file():
            continue
        text = _read(path)
        # 头部「> 来源文件：」声明 = 文件级锚种子（本包约定，比客户端多一层；
        # 声明了但不在来源集合 → 照跑但降级点名）
        declared = _declared_source(text)
        if declared and known and declared not in known:
            warnings.append(f"analysis/{fname} 头部声明的来源文件不在 sources.json 集合："
                            f"{declared}——核对是改名还是登记表引用了未确认来源")
        seed = declared if declared in known else ""
        for ti, t in enumerate(_split_tables(table_rows(text), header_kw), 1):
            header = t["header"]
            si = next((i for i, c in enumerate(header)
                       for sc in src_cols if sc in c), -1)
            if si < 0:
                issues.append(f"analysis/{fname} 第{ti}张表缺出处列（列头须含 {'/'.join(src_cols)}）")
                continue
            table_anchor = {"file": seed}  # 表级文件名锚（种子=头部声明），跨行继承
            for ri, r in enumerate(t["rows"], 1):
                r = (r + [""] * len(header))[:len(header)]
                cell = (r[si] or "").strip()
                if not cell:
                    # 空出处只在「实质数据行」上点名——表内分节小标题行（如
                    # 「|技术分|…|」短行）不拦，防真实评分表的嵌行误报
                    if len(norm("".join(r))) >= 8:
                        issues.append(f"analysis/{fname} 表{ti}行{ri} 出处列为空——"
                                      f"每行证据都必须能独立定位到文件")
                    continue
                for msg in _check_citation(cell, known, src_lines, table_anchor):
                    issues.append(f"analysis/{fname} 表{ti}行{ri} {msg}")
                n_cited += 1
            if fname == "evaluation.md":
                _check_score_table(ti, header, t["rows"], issues, warnings)
            elif fname == "disqualification.md":
                _check_dq_table(ti, header, t["rows"], structure, issues, warnings)

    for f in ANALYSIS_FILES:
        path = adir / f
        if not path.is_file():
            continue
        seg = _coverage_section(_read(path))
        if seg is None:
            issues.append(f"analysis/{f} 缺「## coverage」段——「未发现」只能对已检查范围"
                          f"成立，范围必须声明（已检查：…；未检查：…）")
            continue
        missing = [m for m in ("已检查", "未检查") if m not in seg]
        if missing:
            issues.append(f"analysis/{f} coverage 段缺标记 {'、'.join(missing)}"
                          f"（未检查为无也要写「未检查：无」）")
    if not issues:
        print(f"[分析登记表] 出处引用共 {n_cited} 条完成三层校验"
              + ("" if known else "（来源集合降级，仅锚定层生效）"))
    return issues, warnings


# ---------------------------------------------------------------- --outline

def _outline_nodes(work: Path) -> list[dict]:
    """目录树节点表（按册、按文件序）：{vol, text, depth, parent, children, src}。
    src=该节点「来源标注」里的编号（归一后）；parent/children 供落点对账算子树。"""
    path = Path(work) / "outline" / "tender-response-docs.md"
    if not path.is_file():
        return []
    text = path.read_text(encoding="utf-8")
    ann = _parse_annotations(text.split("\n"))
    out: list[dict] = []
    for vi, vol in enumerate(parse_outline(text)):
        src = (ann.get(vi) or {}).get("src:", {})

        def walk(ns: list[dict], parent: dict | None, depth: int) -> None:
            for n in ns:
                ids = {_norm_id(tok) for tok in re.split(r"[,，、]", src.get(n["text"], ""))
                       if tok.strip() and ID_RE.match(tok.strip())}
                node = {"vol": vol["name"], "text": n["text"], "depth": depth,
                        "parent": parent, "children": [], "src": ids}
                out.append(node)
                if parent is not None:
                    parent["children"].append(node)
                walk(n["children"], node, depth + 1)

        walk(build_tree(vol["nodes"]), None, 1)
    return out


def _subtree(node: dict) -> list[dict]:
    """节点及其全部后代。"""
    return [node] + [d for c in node["children"] for d in _subtree(c)]


def _foreign_ancestor(node: dict, cid: str) -> dict | None:
    """往上找挂了别的**评分项**编号的祖先——要点节被挪到别的评分项章下时返回那一章。
    只对 SCORE-xx 生效：DQ/MAND/REQ 的落点允许挂在评分章下面（防照抄这类条款天然
    落在方案章里）；对它们套评分项规则会把真实存在的节文件滤成「没有节文件」，
    报出「必交件在目录里有节点但没有节文件」的假红灯。"""
    if not str(cid).startswith("SCORE-"):
        return None
    p = node["parent"]
    while p is not None:
        if any(s != cid and s.startswith("SCORE-") for s in p["src"]):
            return p
        p = p["parent"]
    return None


def _near(phrase: str, title: str, ratio: float = 0.6) -> bool:
    """措辞近似（只用来指路，不用来放行）：最长公共子串／较短一方的长度 ≥ ratio（章内指路 0.6、
    别处找 misplaced 节 0.75，都是经验值），且短的一方不少于 4 字——「身份访问控制」对
    「身份认证与访问控制」算近；「质量保障措施」对「安全保障措施」（只共一个后缀，是另一个
    评分项的章）在 0.75 这档不算近。"""
    if min(len(phrase), len(title)) < 4:
        return False
    best = 0
    for i in range(len(phrase)):
        for j in range(len(title)):
            k = 0
            while i + k < len(phrase) and j + k < len(title) and phrase[i + k] == title[j + k]:
                k += 1
            best = max(best, k)
    return best >= ratio * min(len(phrase), len(title))


def _under_any(node: dict, roots: list[dict]) -> bool:
    """node 是否落在 roots 里某个节点的子树内（按身份比——节点经 parent/children 互相引用，
    按字典相等会递归到爆栈）。"""
    return any(node is d for r in roots for d in _subtree(r))


def _landing_issues(work: Path, registry: dict) -> list[str]:
    """评分项与废标条款的目录落点对账（登记表是新形态才跑；旧形态返回空、输出不变）。

    评分项：落点形态不是「不设落点」的，必须有节点挂它的编号；方案章的每个要点词组还要在
    「挂了它的节点的子树」里找到含原词的标题——评标人按评分表的原词找答案（用户 2026-12-04
    定：明确响应全做在标题上，正文不点题）。真实回放坐实的两种丢分：要点写了但标题换了
    说法（常州成品 25 个要点 2 个找不到原词）、要点挂到了别的评分项下面（培训实施方案）。
    豁免只有一条路：删掉登记表里那个要点词组——不给绕过参数，免得为消检查硬挂来源。"""
    issues: list[str] = []
    nodes = _outline_nodes(work)
    if not nodes:
        return issues
    for cid, e in sorted(registry.items()):
        if e["type"] != "SCORE" or "carrier" not in e:
            continue
        carrier = e["carrier"]
        if carrier not in SCORE_CARRIERS or carrier == "不设落点":
            continue
        landing = [n for n in nodes if cid in n["src"]]
        if not landing:
            hint = {"方案章": "加一章（章名用评分项原名），或把已有的章挂上",
                    "响应表": "偏离表／逐条响应表那个节点挂上",
                    "证据件": "放证据件的节挂上",
                    "报价表": "报价表节点挂上"}.get(carrier, "把承接它的节点挂上")
            issues.append(f"评分项 {cid}「{e['text']}」（{e.get('score') or '—'} 分，落点形态={carrier}）"
                          f"在目录里没有落点——{hint} {cid}；确属不设章节的说明行，落点形态改「不设落点」")
            continue
        if carrier == "方案章":
            # 章节点＝挂了本评分项、且不是嵌在别的评分项章下面的节点。要点节自己也挂评分项编号，
            # 被挪到别的章下时它不算这一章的落点（真实回放：培训实施方案挂到了项目实施方案下）
            stray = {id(n): _foreign_ancestor(n, cid) for n in landing}
            chapters = [n for n in landing if stray[id(n)] is None]
            if not chapters:
                issues.append(f"评分项 {cid}「{e['text']}」（{e.get('score') or '—'} 分，落点形态=方案章）"
                              f"的落点全挂在别的评分项章下（"
                              f"{'、'.join(sorted({stray[id(n)]['text'] for n in landing}))}）"
                              f"——把承接它的章挂上 {cid}")
                continue
            titles = [d["text"] for n in chapters for d in _subtree(n)]
            for ph in e.get("split") or []:
                if any(norm(ph) in norm(t) for t in titles):
                    continue
                # 这一章里有措辞近似的节（节名换了说法）：点名最接近的那个，指路「原词在前」
                inside = sorted({t for t in titles if _near(norm(ph), norm(t))})
                if inside:
                    issues.append(f"评分项 {cid}「{e['text']}」的要点「{ph}」在这一章下没有含原词的标题"
                                  f"（最接近的是「{inside[0]}」）——把节名改成原词在前：「{ph}（补充）」，"
                                  f"或另加一节「{ph}」；确属评分要点里没有的词，删掉登记表「要点拆分」里的这一条")
                    continue
                # 要点节存在、只是挂错了章：点名它现在在哪，别让模型再加一节写出重复内容
                cands = [n for n in nodes if _near(norm(ph), norm(n["text"]), 0.75)
                         and not _under_any(n, chapters)]
                # 只点最具体的那几个（它上面的章跟着近似时不重复列）
                elsewhere = sorted({n["text"] for n in cands
                                    if not any(d is not n and _under_any(d, [n]) for d in cands)})
                if elsewhere:
                    issues.append(f"评分项 {cid}「{e['text']}」的要点「{ph}」挂在了别的章下"
                                  f"（{'、'.join(elsewhere[:3])}）——挪到「{e['text']}」这一章下；"
                                  f"确属评分要点里没有的词，删掉登记表「要点拆分」里的这一条")
                else:
                    issues.append(f"评分项 {cid}「{e['text']}」的要点「{ph}」在目录里找不到含原词的标题——"
                                  f"在「{e['text']}」这一章下加一节（节名「{ph}」或「{ph}（补充）」）；"
                                  f"确属评分要点里没有的词，删掉登记表「要点拆分」里的这一条")
    for cid, e in sorted(registry.items()):
        if e["type"] != "DQ" or e.get("mode") not in ("自动", "文件内人工"):
            continue
        if not any(cid in n["src"] for n in nodes):
            issues.append(f"废标条款 {cid}「{e['text'][:24]}」标了{e['mode']}核对，但目录里没有节点挂它——"
                          f"把承接它的节挂上 {cid}（递交前自检按落点取数）")
    return issues


def check_outline(work: Path) -> tuple[list[str], list[str]]:
    """目录来源标注对账：悬空 ID=标注引用了登记表没有的编号（issue，多为行序
    漂移或拼写错）；未引用 ID=登记表有条目但目录从未承接（warning，须逐条处置
    点名——移植自客户端 assemble_tender lineage_check）。登记表是新形态时另跑
    落点对账（评分项与要点、文件内核对的废标条款——见 _landing_issues）。"""
    issues: list[str] = []
    warnings: list[str] = []
    outline_path = work / "outline" / "tender-response-docs.md"
    if not outline_path.is_file():
        return ["目录文件不存在（work/outline/tender-response-docs.md）"], warnings
    registry, _scores = _registry_payload(work)
    if not registry:
        return ["登记表为空（analysis/ 四表未产出）——来源标注无从对账"], warnings
    referenced: set[str] = set()
    for ann in _parse_annotations(outline_path.read_text(encoding="utf-8").split("\n")).values():
        for rest in ann.get("src:", {}).values():
            for tok in re.split(r"[,，、]", rest):
                tok = tok.strip()
                if tok and ID_RE.match(tok):
                    referenced.add(_norm_id(tok))
    reg_ids = {cid.upper() for cid in registry}
    dangling = sorted(referenced - reg_ids)
    issues += _landing_issues(work, registry)
    # 未引用提示只管旧形态的评分行与 MAND/TPL/REQ：新形态的评分行与废标编号由落点对账
    # 点名（递交动作、无关的废标条款本就不该有落点，不进「未引用」）
    legacy = {cid.upper() for cid, e in registry.items()
              if e["type"] in ("MAND", "TPL", "REQ")
              or (e["type"] == "SCORE" and "carrier" not in e)}
    unused = sorted(legacy - referenced)
    if dangling:
        issues.append(f"悬空来源ID（标注引用但登记表不存在，多为清单行序漂移或编号拼写"
                      f"错误）：{'、'.join(dangling)}——修正标注或登记表后重跑")
    if unused:
        warnings.append(f"未被任何目录节点引用的来源ID（{len(unused)} 个）："
                        f"{'、'.join(unused[:12])}" + ("…" if len(unused) > 12 else "")
                        + "——逐条处置：能归位的修订目录；确属无需对应章节的（扣分项/"
                          "后续轮次报价等）收尾汇报必须点名列出，不得只字不提。"
                          "不要为消警告硬挂来源或改交付形态（如封面样例是图片却改成"
                          "「模板或附件填充」）——未引用本身不是错误，处置理由要经得起"
                          "原文核对")
    # 前置区约定显式化（F5 拍板：由 agent 权衡，不加引擎特例）：目录前的节点不占章号、
    # 不进目录，也不编页码——排错了要等合册看见目录缺条目才发现
    try:
        for vol in parse_outline(outline_path.read_text(encoding="utf-8")):
            for top in build_tree(vol["nodes"]):
                if top["text"] == "目录":
                    break
                if top["text"] == "封面":
                    continue
                warnings.append(f"「{top['text']}」排在目录前：前置区不占章号、不进目录、不编页码；"
                                f"要它进目录/占章号就移到目录后（招标给了格式顺序的按招标，"
                                f"两可时由你权衡）")
    except Exception:  # noqa: BLE001
        pass
    return issues, warnings


# ---------------------------------------------------------------- --guide

def check_guide(work: Path) -> tuple[list[str], list[str]]:
    issues: list[str] = []
    warnings: list[str] = []
    outline_path = work / "outline" / "tender-response-docs.md"
    guide_path = work / "body" / "写作指引.md"
    if not outline_path.is_file():
        return ["目录文件不存在（work/outline/tender-response-docs.md）"], warnings
    if not guide_path.is_file():
        return ["写作指引不存在（work/body/写作指引.md）"], warnings

    volumes = parse_outline(outline_path.read_text(encoding="utf-8"))
    multi = len(volumes) > 1
    expected: dict[str, str] = {}      # 全部节点（含容器章）——指引行写容器章也合法
    leaf_keys: set[str] = set()        # 仅叶子——缺行警示只对需要产文件的节
    container_keys: set[str] = set()   # 容器章——被排了写作模式即为硬伤（正文会丢）
    for vol in volumes:
        # parse_outline 的 nodes 是扁平列表（children 恒空），须先建树再遍历层级
        def walk(ns: list[dict]) -> None:
            for node in ns:
                key = f"{vol['name']}/{node['text']}" if multi else node["text"]
                expected[key] = node["text"]
                if node["children"]:
                    container_keys.add(key)
                    walk(node["children"])
                else:
                    leaf_keys.add(key)
        walk(build_tree(vol["nodes"]))

    rows = table_rows(guide_path.read_text(encoding="utf-8"))
    if not rows or len(rows[0]) < 6:
        return ["指引表缺失或表头列数不足（须为 6 列：节|模式|依据|素材|图示|缺口/备注）"], warnings
    rows = rows[1:]

    seen_keys: set[str] = set()
    material_use: dict[str, list[str]] = {}
    for r in rows:
        r = (r + [""] * 6)[:6]
        key, mode, material, figure = r[0], r[1], r[3], r[4]
        if key not in expected:
            issues.append(f"指引行「{key}」不在目录树节点中（节名须与目录逐字一致"
                          + ("，多册写「册名/标题」" if multi else "") + "）")
            continue
        seen_keys.add(key)
        if mode not in LEGAL_MODES and not all(
                m in {"素材修订", "格式跟随", "推理撰写"} for m in mode.split("+")):
            issues.append(f"「{key}」模式非法：{mode}（素材修订/格式跟随/推理撰写，可 + 组合；非正文节点写 —）")
        if mode.strip() not in ("", "—") and key in container_keys:
            issues.append(f"「{key}」在目录树中是容器章（有子节）——容器章合册只产章标题、"
                          f"不并入节文件，按本行写的正文会整节丢失；模式只能为「—」。"
                          f"要写正文：把其子节提升为平级使它成叶子，或把内容挪进子节行")
        if material and material != "—":
            if re.search(r"\.docx\s+L\d+(?:-L?\d+)?\s*、", material):
                # 完整 token 后跟顿号 = 拿顿号当分隔符；文件名内含顿号（顿号在 .docx 前）不受影响
                issues.append(f"「{key}」素材列多个区间用中文逗号分隔（顿号是图示列的分隔符）：{material}")
            else:
                for tok in [t.strip() for t in material.split("，") if t.strip()]:
                    m = MATERIAL_TOKEN.match(tok)
                    if tok == "【缺】":
                        continue
                    if not m:
                        issues.append(f"「{key}」素材列记法非法：{tok}（应为 素材文件.docx L120-L260 / 【缺】 / —）")
                        continue
                    use_key = f"{_base_name(m.group(1))}:L{m.group(2)}-L{m.group(3) or m.group(2)}"
                    material_use.setdefault(use_key, []).append(key)
        if figure and figure != "—":
            for tok in [t.strip() for t in figure.split("、") if t.strip()]:
                kind = tok.split(":", 1)[0]
                if kind not in LEGAL_FIGURES:
                    issues.append(f"「{key}」图示记法非法：{tok}（类型词表：{'/'.join(FIGURE_ORDER)}）")
        note = r[5] if len(r) > 5 else ""
        if NOTE_TOOL_RE.search(note):
            warnings.append(f"「{key}」缺口/备注列含脚本名或调用参数——该列会摘出独立展示给"
                            f"用户，只写缺口本身，不写实现词")
        if NOTE_ANAPHORA_RE.search(note):
            warnings.append(f"「{key}」缺口/备注列代词回指（上述/以上/前述）——摘出独立展示"
                            f"后读不通，写具体字段名")
        if ("格式跟随" in mode or "TPL" in r[2].upper()) and NOTE_FORMAT_RESTRUCTURE.search(note):
            warnings.append(f"「{key}」缺口/备注列写了格式件结构变更——招标格式件的表只拷不改"
                            f"（擅自改格式是废标级红线），删掉这句；原件表格再难填也只写怎么填，"
                            f"版面问题在节内加批注请用户手动处理")
    for use_key, where in material_use.items():
        if len(where) > 1:
            issues.append(f"同一素材区间进多节（{use_key}）：{'、'.join(where)}——同一内容区间不得进两节")
    missing = sorted(leaf_keys - seen_keys)
    if missing:
        warnings.append(f"目录叶子无指引行（{len(missing)} 个）：{'、'.join(missing[:8])}"
                        + ("…" if len(missing) > 8 else ""))
    return issues, warnings


# ---------------------------------------------------------------- 图示对账

def figure_gaps(stem: str, row: list[str] | None, doc: Document,
                fallback: bool = False) -> list[str]:
    """指引图示列计划 vs 节内实收（表格 + DrawingML 图片引用）对账（warning 级，
    移植自客户端 validate_body 图示对账）：计划了没产出→点名；没计划却产出且是
    推理撰写节→点名（计划先行）；素材修订/格式跟随节的表图来自注入拷贝，不背
    计划的账（与客户端豁免一致）。"""
    if not row or len(row) < 5:
        return []
    plan = [t.strip() for t in (row[4] or "").split("、")
            if t.strip() and t.strip() != "—"]
    actual = len(doc.tables) + len(doc.element.body.findall(".//" + qn("a:blip")))
    mode = row[1] if len(row) > 1 else ""
    tail = "（单节自查漏跑，收尾兜底）" if fallback else ""
    out: list[str] = []
    if plan and actual < len(plan):
        out.append(f"{stem} 〔图示〕指引计划 {len(plan)} 项、节内表格/图片实收 {actual} 项"
                   f"——未产出项补齐或同步改指引图示列：{'；'.join(plan[:5])}{tail}")
    elif not plan and actual and "推理撰写" in mode:
        out.append(f"{stem} 〔图示〕指引未计划图示、节内有 {actual} 项表格/图片——推理撰写"
                   f"节请补进指引图示列（计划先行），或收尾说明理由{tail}")
    return out


# ---------------------------------------------------------------- --section

def check_section(work: Path, section: Path, allow: set[str] | None = None) -> tuple[list[str], list[str]]:
    issues: list[str] = []
    warnings: list[str] = []
    text, labeled = docx_text(section)

    for loc, frag in labeled:
        for line in frag.splitlines():
            if PLACEHOLDER.search(line):
                issues.append(f"{loc} 占位文字（会随交付稿出去，改用 Word 批注）：{line.strip()[:40]}")
            if MD_RESIDUE.match(line.strip()):
                issues.append(f"{loc} Markdown 残字：{line.strip()[:40]}")
            elif WEAK_MD.match(line.strip()):
                warnings.append(f"{loc} 疑似列表残字（正文应为完整句）：{line.strip()[:40]}")
    warnings += scan_ai_flavor(section.stem, labeled)

    sec_doc = Document(str(section))
    h1 = [pp.text.strip() for pp in sec_doc.paragraphs
          if (pp.style.name or "").startswith(("Heading 1", "标题 1")) and pp.text.strip()]
    if len(h1) > 1:
        issues.append(f"节内有 {len(h1)} 个一级标题（{'、'.join(h1[:3])}）——"
                      f"素材拷贝带入的源章标题未删，合册后会出现双章标题，删到只剩本节标题")
    numbered = [pp.text.strip() for pp in sec_doc.paragraphs
                if (pp.style.name or "").startswith(("Heading 2", "Heading 3", "Heading 4",
                                                     "标题 2", "标题 3", "标题 4"))
                and HEADING_NUMBERING.match(pp.text.strip())]
    if numbered:
        issues.append(f"小标题自带编号（{'、'.join(t[:24] for t in numbered[:3])}）——"
                      f"合册按树深度接续节号，会双重编号；改为陈述性短语，层级用 Heading 2/3 表达")

    # 尾部空段（表后规范空段豁免 1 个；建节不补尾空段，多余的是合册空白页来源）
    kids = [c for c in sec_doc.element.body if c.tag != qn("w:sectPr")]
    tail = 0
    for c in reversed(kids):
        if c.tag != qn("w:p"):
            break
        if any((t.text or "").strip() for t in c.findall(".//" + qn("w:t"))):
            break
        if c.findall(".//" + qn("w:drawing")) or c.findall(".//" + qn("w:commentReference")):
            break
        tail += 1
    if tail:
        prev = kids[len(kids) - tail - 1] if tail < len(kids) else None
        allowed = 1 if prev is not None and prev.tag == qn("w:tbl") else 0
        if tail > allowed:
            warnings.append(f"节尾有 {tail} 个空段落（表后规范空段已豁免）——多余空段在合册"
                            f"分页后会顶出空白页，删掉")

    # 素材使用率与残留提示（从指引行取该节的素材区间）
    guide_path = work / "body" / "写作指引.md"
    leaf_title = section.stem
    if guide_path.is_file():
        rows = table_rows(guide_path.read_text(encoding="utf-8"))
        row = next((r for r in rows if r and norm(r[0].rsplit("/", 1)[-1]) == norm(leaf_title)), None)
        # 缺口 × 批注交叉：指引声明了待补/批注待办，节内就必须有 Word 批注
        if row and len(row) >= 6 and GAP_MARK.search(row[5] or ""):
            n_ref = len(sec_doc.element.body.findall(".//" + qn("w:commentReference")))
            if n_ref == 0:
                issues.append("指引缺口/备注列声明了待补或批注待办，节内 0 条 Word 批注——"
                              "缺料处逐点补批注（参数化措辞回避不替代批注，待拍板项要进"
                              "批注台账）；缺口已解决的先同步清理指引缺口列")
        if row:
            warnings += figure_gaps(section.stem, row, sec_doc)
        if row and len(row) >= 4 and row[3] not in ("", "—", "【缺】"):
            sec_shingles = shingles(text)
            for tok in [t.strip() for t in row[3].split("，") if t.strip()]:
                m = MATERIAL_TOKEN.match(tok)
                if not m:
                    continue
                fname = _base_name(m.group(1))
                lo, hi = int(m.group(2)), int(m.group(3) or m.group(2))
                src_md = work / "parse" / fname / (Path(fname).stem + ".md")
                if not src_md.is_file():
                    warnings.append(f"素材文件未解析，使用率无法核对：{tok}")
                    continue
                lines = src_md.read_text(encoding="utf-8", errors="replace").splitlines()
                seg = "\n".join(lines[lo - 1:hi])
                seg = re.sub(r"^\s*\|?[\s:|-]*-{2,}[\s:|-]*$", "", seg, flags=re.M).replace("|", " ")
                src_shingles = shingles(seg)
                if not sec_shingles or not src_shingles:
                    continue
                overlap = len(sec_shingles & src_shingles) / min(len(sec_shingles), len(src_shingles))
                if overlap < 0.10:
                    warnings.append(f"素材使用率过低（{overlap:.0%}）：{tok}——疑似未实质使用（拷贝后未改写或凭空自写）")
                stem_hint = Path(fname).stem
                if len(stem_hint) >= 4 and norm(stem_hint) not in norm("招标文件") and stem_hint in text:
                    warnings.append(f"疑似残留（素材文件名主干出现在正文）：{stem_hint}——逐条核对，通用术语在收尾说明")
    # 格式件保真（红线）：挂了 TPL 的节，节内表格须与招标原件格式表同一网格
    issues += format_fidelity(work, allow=allow, only=section)
    # 用户要求字数区间（提示级）：本节标「推理撰写」且区间外才提示
    try:
        _check_user_length_section(work, section, load_user_rules(work), warnings)
    except Exception as exc:
        warnings.append(f"用户要求字数核对未能执行（{type(exc).__name__}）——请人工对照指引核对本节篇幅")
    return issues, warnings


# ---------------------------------------------------------------- 全局

def _section_progress(work: Path) -> str | None:
    """单节自查回显的一行进度：已写 N/M 节、剩 K 节——长任务里模型每节自查都能读到
    「还剩什么」，不用用户靠「继续」试探（2026-12-30 复盘「用户侧确定性」）。"""
    try:
        nodes = [n for n in _outline_nodes(work) if not n["children"]
                 and n["text"] not in ("封面", "目录")]
    except Exception:  # noqa: BLE001
        return None
    if not nodes:
        return None
    multi = len({n["vol"] for n in nodes}) > 1
    done = 0
    pending: list[str] = []
    for d in nodes:
        p = work / "body" / (sanitize_name(d["vol"]) if multi else "") / f"{sanitize_name(d['text'])}.docx"
        if p.is_file():
            done += 1
        else:
            pending.append(d["text"])
    left = len(nodes) - done
    tail = f"（下一节：{pending[0]}）" if pending else ""
    return f"〔进度〕已写 {done}/{len(nodes)} 节，剩 {left} 节{tail}"


def _section_files(work: Path) -> list[Path]:
    """参与校验的节文件（单册在 body/ 根、多册在 body/<册名>/）。
    ~$节.docx / .~节.docx 是 Word/WPS 打开节文件时落的占用锁文件（隐藏）：不是 zip，
    当节文件读会直接抛 PackageNotFoundError 拖垮整次全局校验；整本-*.docx 是合册产物。"""
    body_dir = Path(work) / "body"
    if not body_dir.is_dir():
        return []
    return sorted(
        p for p in list(body_dir.glob("*.docx")) + list(body_dir.rglob("*/*.docx"))
        if not p.name.startswith(("整本-", "~$", ".~"))
    )


def deviation_gaps(gdocs: dict, work: Path) -> list[str]:
    """偏离表完整性（warning 级，报告不是门）：响应列空行点名 + 与 REQ 登记条数对账。

    偏离表缺商务条款靠人工发现的事故：REQ 登记表是偏离表逐条响应的数据源，
    行数对不上即有条款没进偏离表；表内响应列留空在评标时按漏项处理。"""
    analysis = work / "analysis"
    req_ids: set[str] = set()
    if analysis.is_dir():
        for fname in ANALYSIS_FILES:
            p = analysis / fname
            if not p.is_file():
                continue
            for row in table_rows(p.read_text(encoding="utf-8")):
                if row and ID_RE.match(row[0] or "") and row[0][:3].upper() == "REQ":
                    req_ids.add(row[0].upper())
    n_rows = 0
    empties: list[str] = []
    for pname, gdoc in gdocs.items():
        for ti, tbl in enumerate(gdoc.tables, 1):
            if not tbl.rows:
                continue
            header = [cell_text_full(c).strip() for c in tbl.rows[0].cells]
            if not any("偏离" in h for h in header):
                continue
            resp_cols = [i for i, h in enumerate(header)
                         if ("响应" in h or "说明" in h) and "要求" not in h and "条款" not in h]
            if not resp_cols:
                continue
            for ri, row in enumerate(tbl.rows[1:], 1):
                cells = [cell_text_full(c).strip() for c in row.cells]
                n_rows += 1
                if any(not cells[i] for i in resp_cols if i < len(cells)):
                    empties.append(f"{pname} T{ti} 第{ri} 行")
    warnings: list[str] = []
    if empties:
        more = "…" if len(empties) > 3 else ""
        warnings.append(f"偏离表 {len(empties)} 行响应列未填写（{'、'.join(empties[:3])}{more}）"
                        f"——空响应在评标时按漏项处理，逐条补齐")
    if req_ids and n_rows < len(req_ids):
        warnings.append(f"偏离表仅 {n_rows} 行，REQ 登记表 {len(req_ids)} 条——差 "
                f"{len(req_ids) - n_rows} 条未逐条响应（对照 requirements-*.md 核商务与"
                f"格式条款是否漏进偏离表）")
    if n_rows >= 60:
        warnings.append(f"偏离表铺到 {n_rows} 行——把全部采购需求逐条展开会让整本篇幅失控"
                        f"（真机 223 行占 90 页）；偏离表只列主要/关键条款、其余写「完全响应」，"
                        f"招标明确要求逐条列全时才逐条展开")
    return warnings


# ---------------------------------------------------------------- 评分线（篇幅／评分索引表）

def _new_form_scores(registry: dict) -> list[tuple[str, dict]]:
    """新形态的评分条目（登记表带「落点形态」列）——旧形态返回空，下游整段不跑、输出不变。"""
    return [(cid, e) for cid, e in sorted(registry.items())
            if e["type"] == "SCORE" and "carrier" in e]


def _score_num(s: str | None) -> float | None:
    """分值取数：只认纯数字或「30 分」；区间、公式、定性、通过制一律读不出（None）。"""
    m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*分?\s*", s or "")
    return float(m.group(1)) if m else None


def _landing_sections(work: Path, nodes: list[dict], cid: str) -> list[Path]:
    """评分项落点子树里的叶子对应的节文件（单册 body/<节>.docx，多册 body/<册名>/<节>.docx）。
    章节点口径同落点对账：嵌在别的评分项章下面的节点不算。"""
    chapters = [n for n in nodes if cid in n["src"] and _foreign_ancestor(n, cid) is None]
    multi = len({n["vol"] for n in nodes}) > 1
    out: list[Path] = []
    for d in (d for c in chapters for d in _subtree(c) if not d["children"]):
        p = work / "body" / (sanitize_name(d["vol"]) if multi else "") / f"{sanitize_name(d['text'])}.docx"
        if p.is_file() and p not in out:
            # 保序去重：容器和它的叶子都挂同一个编号时（真机：公司资格证明文件 + 营业执照
            # 都标 DQ-22），子树会把同一节收两遍，红灯里同一个材料名重复出现
            out.append(p)
    return out


def score_landing_hints(work: Path, registry: dict, texts: dict) -> list[str]:
    """篇幅跟分值走（提示级）：方案章评分项按落点节文件汇总字数（段落加表格、合并格只算一次），
    每分字数不到其他方案项中位数一半、且低于绝对下限 100 字/分的才点名。真实标定：之江同为
    5 分的节 605–3,106 字；常州售后服务方案 7 分 2,765 字，相邻 8–9 分项 7,130–11,861 字。
    绝对下限是为了不拿跨项比值逼已经不薄的章灌水（2026-12-30 真机：40 分章 5,864 字/147 字
    每分被点名后扩到 1.1 万字；它还有 20 多个支撑方案章在别的节点下）。评标按要点给分，薄了
    就是按缺项扣。两个可比项时「中位数」就是另一项；节文件还没建的评分项不参与（漏写另有检查）。"""
    nodes = _outline_nodes(work)
    per: dict[str, tuple[float, int]] = {}
    for cid, e in _new_form_scores(registry):
        score = _score_num(e.get("score"))
        if e.get("carrier") != "方案章" or not score or not nodes:
            continue
        files = [p for p in _landing_sections(work, nodes, cid) if p in texts]
        if not files:
            continue
        chars = sum(len(norm(texts[p][0])) for p in files)
        per[cid] = (chars / score, chars)
    if len(per) < 2:
        return []
    out: list[str] = []
    for cid, (pp, chars) in per.items():
        others = sorted(v for k, (v, _c) in per.items() if k != cid)
        mid = len(others) // 2
        med = others[mid] if len(others) % 2 else (others[mid - 1] + others[mid]) / 2
        if pp < med / 2 and pp < 100:
            e = registry[cid]
            # 提示行会被模型转述进收尾汇报（D08 真跑转述过「SCORE-03，15 分」）——不带内部编号
            out.append(f"评分项「{e['text']}」（{e.get('score') or '—'} 分）篇幅偏薄：合计 {chars} 字"
                       f"（每分 {pp:.0f} 字），不到其他方案项每分中位数（{med:.0f} 字）的一半"
                       f"——对照评分要点与满分档补齐措施细节，缺的资料用批注点名，不编造")
    return out


def evidence_hints(work: Path, registry: dict, gdocs: dict, texts: dict) -> list[str]:
    """证据件评分项的落点节没有扫描件、节内批注写着缺料或贴入位还在（提示级）：这是丢分不是
    废标——真实回放里缺的证书节没有贴入位行，只有两段说明和一条「缺料」批注，不点名就随成品
    交付。触发理由照实说：有缺料批注说批注，批注销号后只剩贴入位就说贴入位（2026-12-05 真机
    变异测试：销号后话术仍称「批注写着缺料」，与实际触发不符）。"""
    nodes = _outline_nodes(work)
    out: list[str] = []
    for cid, e in _new_form_scores(registry):
        if e.get("carrier") != "证据件" or not nodes:
            continue
        lacking = []
        why = []
        for p in _landing_sections(work, nodes, cid):
            if p not in gdocs:
                continue
            n_img = len(gdocs[p].element.body.findall(".//" + qn("a:blip")))
            note = next((c for c in _comment_texts(p)
                         if re.search(r"缺料|待补|尚未|未提供|没有|无材料|暂无", c)), "")
            if not n_img and (note or "此处贴入" in texts.get(p, ("",))[0]):
                lacking.append(f"「{p.stem}」")
                why.append("节内批注写着缺料" if note else "贴入位还在")
        if lacking:
            out.append(f"评分项「{e['text']}」（证据件，{e.get('score') or '—'} 分）：{'、'.join(lacking)}"
                       f"没有扫描件，{'、'.join(dict.fromkeys(why))}——这项分拿不到："
                       f"有材料就贴，没有就向用户点名确认是否放弃")
    return out


def _item_core(name: str) -> str:
    """评分项名的芯（去空白；去掉「技术分——」这类分组前缀与「（主观分）」「（10 分）」这类括注）——
    评分索引表的行名写的是芯，登记表里的名字有时带着前缀。"""
    s = norm(name)
    s = re.sub(r"^[^—–-]{1,8}[—–-]+", "", s)
    return re.sub(r"[（(][^（）()]{0,12}[）)]", "", s)


def scoring_index_gaps(work: Path, gdocs: dict, registry: dict, nodes: list[dict]) -> list[str]:
    """评分索引表逐项有行、有页码（提示级）：节文件名含「评分索引」「评审索引」才跑。招标要求
    附索引表时评标人按它找每个评分项的响应位置——缺行按未响应处理，页码空等于没填。行匹配＝
    评分项名（去空白）出现在该行页码列以外的单元格里；页码列认前两行里含「页码」的表头，
    认不出就明说没查。坐标与 revise --cell 同一套（T表R行C列，列按网格数）。"""
    idx = [p for p in sorted(gdocs) if "索引" in p.stem and ("评分" in p.stem or "评审" in p.stem)]
    if not idx:
        return []
    names = {p.stem for p in idx}
    scores = []
    for cid, e in _new_form_scores(registry):
        if e["carrier"] == "不设落点":
            continue
        # 落点就是索引表自己的行（「按评分表样式逐条列出证明材料所在页码」这类对索引表本身的要求）
        # 不要求它在索引表里再占一行
        if nodes and any(d["text"] in names for d in
                         (x for c in [n for n in nodes if cid in n["src"] and _foreign_ancestor(n, cid) is None]
                          for x in _subtree(c))):
            continue
        scores.append((cid, e))
    if not scores:
        return []
    out: list[str] = []
    for p in idx:
        tables = [t for t in gdocs[p].tables if t.rows]
        if not tables:
            out.append(f"{p.stem} 节里没有表格——按 copy-from 拷招标原件后，照评分表逐项补行、填页码")
            continue
        found: dict[str, str] = {}                 # 评分项编号 → 页码为空的那一格（填了页码是空串）
        other_blank: list[str] = []                # 非评分项行的空页码格
        header_seen = False
        for ti, t in enumerate(tables, 1):
            hr, page_g = 0, None
            for ri, row in enumerate(t.rows[:2], 1):
                g = next((g for g, c in enumerate(row.cells) if "页码" in cell_text_full(c)), None)
                if g is not None:
                    hr, page_g = ri, g
                    break
            if page_g is None:
                continue
            header_seen = True
            for ri, row in enumerate(t.rows, 1):
                if ri <= hr:
                    continue
                cells = row.cells
                # 整行跨列合并＝分组行（「商务分」「技术分」），不是评分项行——不计入
                # 「页码为空」（2026-12-29 opencode 真机：云栖索引表分组行＋模板空行
                # 全被算成「另有 6 行页码为空」）；全空模板行保留提醒「不用的空行删掉」。
                if len(cells) > 1 and len({id(c._tc) for c in cells}) == 1:
                    continue
                page = cell_text_full(cells[page_g]).strip() if page_g < len(cells) else ""
                body = norm("".join(cell_text_full(c) for g, c in enumerate(cells) if g != page_g))
                hit = [cid for cid, e in scores if _item_core(e["text"]) in body]
                if re.search(r"\d", page):
                    for cid in hit:
                        found[cid] = ""
                    continue
                coord = f"T{ti}R{ri}C{page_g + 1}"
                for cid in hit:
                    found.setdefault(cid, coord)
                if not hit:
                    other_blank.append(coord)
        if not header_seen:
            out.append(f"{p.stem} 里没找到带「页码」的表头——页码列认不出，索引表逐项有行有页码请人工核对")
            continue
        missing = [e["text"] for cid, e in scores if cid not in found]
        if missing:
            out.append(f"{p.stem} 缺 {len(missing)} 个评分项的行：{'、'.join(missing)}"
                       f"——评标人按索引表找响应位置，缺行按未响应处理；照评分表逐项补行")
        empty = [(cid, coord) for cid, coord in found.items() if coord]
        if empty:
            out.append(f"{p.stem} {len(empty)} 个评分项的页码为空："
                       + "、".join(f"{registry[cid]['text']}（{coord}）" for cid, coord in empty)
                       + "——整本生成后跑 toc-pages --backfill-index <索引表节名>"
                       "（自动回填页码、重出整本并复测）")
        if other_blank:
            more = "…" if len(other_blank) > 8 else ""
            out.append(f"{p.stem} 另有 {len(other_blank)} 行页码为空（{'、'.join(other_blank[:8])}{more}）"
                       f"——索引表填满，不用的空行删掉")
    return out


# ---------------------------------------------------------------- 递交前自检（废标清单 → 核对表）

# 响应有效期的两种写法：「有效期自提交截止之日起 90 天」「提交截止之日起 90 天内有效」
_VALID_POST = re.compile(r"(?:有效期|有效期限)[^。；;\n]{0,40}?(\d{1,3})\s*(?:天|日)")
_VALID_PRE = re.compile(r"(\d{1,3})\s*(?:天|日)[^。；;\n]{0,10}?有效")
_NEG_OK = re.compile(r"无负偏离|^(?:无|没有|不存在|零|0)")
_UNIT_YUAN = {"万亿元": 1e12, "亿元": 1e8, "万元": 1e4, "元": 1}
# 偏离表里「没有偏离」的写法与空值写法；认不出的值不当没问题，按读不出报
_NO_DEV = re.compile(r"无偏离|无偏差|负偏离(?:为)?0|^(?:无|没有|不偏离|不偏差|完全响应|完全符合|正偏离|正偏差|优于|0)")
_BLANK_VAL = {"", "/", "／", "—", "-", "－", "＼"}   # 「无」不是空值：偏离表说明写着「如无偏离写“无”」
# 键值式报价表的标签格（「磋商总价」「投标报价（小写）」）：右边那格是值
_KV_LABEL = re.compile(r"总价|总报价|报价|合计|金额")


def _int_param(raw: str | None) -> int | None:
    """登记表参数里的整数（「90 天」「90」）；读不出 None。"""
    m = re.search(r"\d{1,4}", raw or "")
    return int(m.group()) if m else None


def _money(raw: str | None) -> float | None:
    """登记表「最高限价」取值 → 元数（「2000000 元」「200 万元」「2,000,000.00 元」）；读不出 None。"""
    m = re.search(r"(\d[\d,，]*(?:\.\d+)?)\s*(万亿元|亿元|万元|元)", raw or "")
    if m:
        return float(m.group(1).replace(",", "").replace("，", "")) * _UNIT_YUAN[m.group(2)]
    m = re.fullmatch(r"\s*[¥￥]?\s*([\d,，]+(?:\.\d+)?)\s*", raw or "")
    return float(m.group(1).replace(",", "").replace("，", "")) if m else None


# 递交前自检两个参数在 structure.md 里的别名：真实登记表的键名写法不固定（「磋商响应文件有效期」
# 「预算金额 / 最高限价」），按这些词认
_PARAM_ALIAS = {"响应有效期": ("有效期",), "最高限价": ("限价", "预算", "控制价")}
_PARAM_HAS = {"响应有效期": "响应有效期", "报价上限": "最高限价"}   # 自检项 → 它要的参数键


def _structure_value(structure: dict[str, str], key: str) -> str:
    """structure.md 取参数值：字段名精确命中优先，不然互相包含，再不然按别名词认
    （「响应有效期」认得出「磋商响应文件有效期」）。都没有返回空串。"""
    if key in structure:
        return structure[key]
    hit = next((v for k, v in structure.items() if key in k or k in key), None)
    if hit is not None:
        return hit
    return next((v for k, v in structure.items() if any(a in k for a in _PARAM_ALIAS.get(key, ()))), "")


def _fm_money(v: float) -> str:
    return f"{v:,.0f}" if abs(v - round(v)) < 0.005 else f"{v:,.2f}"


def _quote_tables(doc) -> list:
    """偏离表（表头带「偏离」列）——返回 [(表序号, [偏离列下标], 行)]."""
    out = []
    for ti, t in enumerate(doc.tables, 1):
        if not t.rows:
            continue
        header = [cell_text_full(c) for c in t.rows[0].cells]
        cols = [g for g, h in enumerate(header) if "偏离" in h]
        if cols:
            out.append((ti, cols, t.rows[1:]))
    return out


def _landing_names(files: list) -> str:
    return "、".join(p.stem for p in files[:3]) + ("…" if len(files) > 3 else "")


def _check_validity(files: list, ctx: dict) -> tuple[str, list[str]]:
    """响应有效期：落点节里「有效期…N 天」的 N 小于规定天数＝红灯；参数或写法读不出＝读不出。"""
    texts, structure = ctx["texts"], ctx["structure"]
    need = _int_param(_structure_value(structure, "响应有效期"))
    if not need:
        return "unreadable", ["structure.md 里没有「响应有效期」行（或没写天数），自检没有比对的数"]
    days = sorted({int(n) for p in files if p in texts for n in
                   _VALID_POST.findall(texts[p][0]) + _VALID_PRE.findall(texts[p][0])})
    if not days:
        return "unreadable", [f"落点节（{_landing_names(files)}）里没找到「有效期 N 天」的写法"
                              f"——找不到不等于没问题，请对照招标格式件人工核对"]
    both = f"（各处写法：{'、'.join(map(str, days))} 天，前后不一致）" if len(days) > 1 else ""
    if days[0] < need:
        return "red", [f"响应有效期写的是 {days[0]} 天，招标要求不少于 {need} 天{both}"]
    return "passed", [f"响应有效期 {days[0]} 天（要求不少于 {need} 天）{both}"]


def _comment_texts(path: Path) -> list[str]:
    """节文件里全部批注的正文（word/comments.xml；没有批注部件返回空表）。"""
    try:
        with zipfile.ZipFile(path) as z:
            if "word/comments.xml" not in z.namelist():
                return []
            xml = z.read("word/comments.xml").decode("utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        return []
    return [norm(re.sub(r"<[^>]+>", "", m))
            for m in re.findall(r"<w:comment\b[^>]*>(.*?)</w:comment>", xml, re.S)]


def _kv_quote_cells(doc) -> list[tuple[str, str, str]]:
    """键值式报价表（「磋商总价｜（空）」「投标报价（小写）｜（空）」这种两列表）→
    [(标签, 值格文字, 坐标)]。标签格须含「总价／总报价／报价／合计／金额」且不是说明文字。"""
    out: list[tuple[str, str, str]] = []
    for ti, t in enumerate(doc.tables, 1):
        try:
            two_col = len(t.columns) == 2      # 只认两列表；明细表里的「合计」行值在最右列，不算键值
        except Exception:  # noqa: BLE001
            two_col = False
        if not two_col:
            continue
        for ri, row in enumerate(t.rows, 1):
            cells, seen = [], []
            for g, c in enumerate(row.cells):
                if any(c._tc is tc for tc in seen):
                    continue
                seen.append(c._tc)
                cells.append((g, c))
            for (g, c), (g2, c2) in zip(cells, cells[1:]):
                label = norm(cell_text_full(c))
                if len(label) <= 24 and _KV_LABEL.search(label) and not re.search(r"说明|备注|注[:：]", label):
                    out.append((label, cell_text_full(c2).strip(), f"T{ti}R{ri}C{g2 + 1}"))
    return out


def _kv_value(text: str) -> tuple[float | None, str]:
    """键值格里的金额 → (元数, 大写读出的数)；「小写：¥250,000.00 大写：贰拾伍万元整」都认，读不出 (None, "")。"""
    m = _LOWER_RE.search(text)
    low = _num(m.group(1).strip()) if m and m.group(1).strip() else None
    if low is None:
        low2 = _money(text)
        low = low2
    up = None
    mu = re.search(r"大\s*写\s*[)）]?\s*[：:]?\s*([^（(\n]{2,40})", text)
    if mu:
        cu = _cn_amount(mu.group(1).strip())
        up = float(cu) if cu is not None else None
    return (None if low is None else float(low)), ("" if up is None else f"{up:.0f}")


def _check_cap(files: list, ctx: dict) -> tuple[str, list[str]]:
    """报价上限：落点节的总价（成品检查的总价采集＋键值式报价表的「总价」格）超过最高限价＝红灯；
    读不出总价或限价＝读不出。"""
    cap = _money(_structure_value(ctx["structure"], "最高限价"))
    if not cap:
        return "unreadable", ["structure.md 里没有「最高限价」行（或没写数），自检没有比对的数"]
    totals: list[dict] = []
    vals: set[float] = set()
    blank_kv: list[str] = []
    for p in files:
        inspect_docx(p, core_placeholders=False, props=False, totals=totals, scope={})
        doc = ctx["gdocs"].get(p)
        if doc is not None:
            for label, text, _coord in _kv_quote_cells(doc):
                v, _up = _kv_value(text)
                if v is not None:
                    vals.add(v)
                elif not text:
                    blank_kv.append(f"「{label}」")
    vals |= {float(x["value"]) for x in totals
             if x.get("cat") in ("first", "final") and x.get("value") is not None}
    if not vals:
        what = f"「{'」「'.join(blank_kv[:3])}」格空着——报价没填" if blank_kv else "没读出总价——报价没填，或写法认不出"
        return "unreadable", [f"落点节（{_landing_names(files)}）里{what}（文档检查表里点名的金额格一并看），请人工核对"]
    both = f"（各处总价：{'、'.join(_fm_money(v) for v in sorted(vals))} 元，前后不一致）" if len(vals) > 1 else ""
    if max(vals) > cap:
        return "red", [f"报价 {_fm_money(max(vals))} 元，超过最高限价 {_fm_money(cap)} 元{both}"]
    return "passed", [f"报价 {_fm_money(min(vals))} 元，最高限价 {_fm_money(cap)} 元{both}"]


def _check_deviation(files: list, ctx: dict) -> tuple[str, list[str]]:
    """负偏离：偏离表「偏离／偏差」列里出现负偏离（「无偏离」不算）达到条款的项数＝红灯；
    没有偏离表、偏离列空着或写着认不出的值＝读不出。"""
    trigger = ctx["entry"].get("trigger") or ""
    m = re.search(r"负偏离[^。；;\n]{0,12}?(\d{1,3})\s*项", trigger)
    limit = int(m.group(1)) if m else None          # 条款没给项数＝零容忍
    neg: list[str] = []
    odd: list[str] = []
    n_rows = n_blank = 0
    for p in files:
        doc = ctx["gdocs"].get(p)
        if doc is None:
            continue
        for ti, t in enumerate(doc.tables, 1):
            if not t.rows:
                continue
            cols = [g for g, c in enumerate(t.rows[0].cells)
                    if re.search(r"偏离|偏差", cell_text_full(c))]
            if not cols:
                continue
            for ri, row in enumerate(t.rows[1:], 2):
                cells = row.cells
                # 整行跨列合并＝分组标题行（「一、交付要求」这类），不是数据行；全空行＝
                # 模板预留行（2026-12-29 opencode 真机：云栖偏离表 3 个合并分组行被当成
                # 「认不出的值」数据行，DQ-06/DQ-11 误报读不出）。数据行的空格照旧计。
                if len(cells) > 1 and len({id(c._tc) for c in cells}) == 1:
                    continue
                if not any(cell_text_full(c).strip() for c in cells):
                    continue
                n_rows += 1
                val = norm("".join(cell_text_full(cells[g]) for g in cols if g < len(cells)))
                if val in _BLANK_VAL:
                    n_blank += 1
                elif "负偏离" in val or "负偏差" in val:
                    if not _NEG_OK.search(val):
                        neg.append(f"第 {ti} 张表第 {ri} 行「{val[:16]}」")
                elif not _NO_DEV.search(val):
                    odd.append(f"第 {ti} 张表第 {ri} 行「{val[:16]}」")
    if not n_rows:
        return "unreadable", [f"落点节（{_landing_names(files)}）里没有带「偏离」或「偏差」列的表格"
                              f"——偏离表没拷原件或没填，请人工核对"]
    rule = f"负偏离达 {limit} 项即触犯" if limit else "条款没给项数，按零容忍看"
    if neg and (limit is None or len(neg) >= limit):
        return "red", [f"偏离表里有 {len(neg)} 行负偏离（{'、'.join(neg[:4])}"
                       f"{'…' if len(neg) > 4 else ''}）；条款：{trigger or rule}"]
    if n_blank and re.search(r"缺项|漏项|漏填|未提供|不齐", trigger):
        return "red", [f"偏离表 {n_blank} 行偏离列空着（缺项漏项）——条款：{trigger}"]
    if n_blank or odd:
        return "unreadable", [f"偏离表 {n_rows} 行：{n_blank} 行偏离列空着"
                              + (f"、{len(odd)} 行写的是认不出的值（{'、'.join(odd[:3])}）" if odd else "")
                              + "——空着在评标时按漏项处理，请人工核对"]
    return "passed", [f"偏离表 {n_rows} 行，负偏离 {len(neg)} 行（{rule}）"]


def _check_quote_blanks(files: list, ctx: dict) -> tuple[str, list[str]]:
    """报价表空格：落点节的成品检查发现里有空金额格、键值式报价表的总价格空着＝红灯；
    既没有带金额列的表、也没有总价格＝读不出。"""
    findings: list[dict] = []
    scope: dict = {}
    kv_blank: list[str] = []
    n_kv = 0
    for p in files:
        findings += inspect_docx(p, core_placeholders=False, props=False, scope=scope)
        doc = ctx["gdocs"].get(p)
        if doc is not None:
            for label, text, coord in _kv_quote_cells(doc):
                n_kv += 1
                if not text:
                    kv_blank.append(f"{label}（{coord}）")
    blanks = [f"{f['where']}（{f['what']}）" for f in findings if f["kind"] == "amount_blank"]
    if blanks or kv_blank:
        where = "、".join((blanks + kv_blank)[:4]) + ("…" if len(blanks) + len(kv_blank) > 4 else "")
        return "red", [f"报价表有 {len(blanks) + len(kv_blank)} 处该填的格空着：{where}"]
    if not scope.get("amount_tables") and not n_kv:
        return "unreadable", [f"落点节（{_landing_names(files)}）里没认出报价表"
                              f"（表头须有数量／单价／金额这类列，或有「总价／报价」行），空格没法核，请人工核对"]
    return "passed", [f"报价表 {scope.get('amount_tables', 0)} 张带金额列、{n_kv} 个总价格，没有空着"]


def _check_required(files: list, ctx: dict) -> tuple[str, list[str]]:
    """必交件齐全：按节类型分流——证据件节要求扫描件；格式件/方案节按正文判，批注只作提示。

    改前只看「没图 + 批注含缺料/待补」：方案节写满 800–1900 字、只因事实缺口挂着「待补」
    批注就被判「未提交针对性方案」红灯，把批注改成「请落实」灯就灭了——校验可被措辞洗白
    （2026-12-30 豆包工作真机：16 个方案节 8 个中招；授权委托书是 473 字格式件也被判
    「没有扫描件」）。现在的口径：
    - evidence（物理附件扫描页）：贴入位还在／没有图且批注写缺料＝红灯；没有图也没有缺料
      批注＝读不出（复印件应是扫描件，请人工核对）；
    - form（格式件）／narrative（方案正文）：有图或正文 ≥200 字＝通过；格式件字段没填
      （批注＋有正文）＝读不出（人工核对，不判红灯）；空壳（<200 字）＋缺料批注＝红灯；
    - 方案正文 ≥200 字一律通过——缺的事实由批注兜着，不因批注措辞判「未提交方案」。"""
    texts, gdocs = ctx["texts"], ctx["gdocs"]
    work = ctx.get("work")
    tpl = _tpl_leaf_names(work) if work is not None else set()
    reds, reads, oks = [], [], []
    states: dict[str, str] = {}
    ctx["_required_states"] = states
    for p in files:
        text = texts[p][0] if p in texts else docx_text(p)[0]
        n_img = len(gdocs[p].element.body.findall(".//" + qn("a:blip"))) if p in gdocs else 0
        chars = len(norm(text))
        lacking = next((c for c in _comment_texts(p) if re.search(r"缺料|待补|尚未|未提供|没有|无材料|暂无", c)), "")
        kind = _section_kind(work, p.stem, tpl) if work is not None else "unknown"
        if "此处贴入" in text:
            reds.append(f"「{p.stem}」还是没料的壳（贴入位还在）")
            states[p.stem] = "red"
        elif kind == "evidence":
            if n_img:
                oks.append(f"「{p.stem}」已贴入 {n_img} 张图")
                states[p.stem] = "passed"
            elif lacking:
                reds.append(f"「{p.stem}」里没有扫描件，节内批注写着「{lacking[:24]}…」——材料还没到位")
                states[p.stem] = "red"
            else:
                reads.append(f"「{p.stem}」里没有图片、也没有缺料批注——复印件应是扫描件，是不是没贴请人工核对")
                states[p.stem] = "unreadable"
        elif n_img:
            oks.append(f"「{p.stem}」已贴入 {n_img} 张图")
            states[p.stem] = "passed"
        elif chars >= 200:   # 经验值：没有扫描件形态、正文成篇的按文本件算
            if kind == "form" and lacking:
                reads.append(f"「{p.stem}」是格式件（正文 {chars} 字），字段还没填"
                             f"（批注：「{lacking[:24]}…」）——请人工核对")
                states[p.stem] = "unreadable"
            else:
                oks.append(f"「{p.stem}」有正文 {chars} 字")
                states[p.stem] = "passed"
        elif lacking:
            reds.append(f"「{p.stem}」正文只有 {chars} 字，节内批注写着「{lacking[:24]}…」——还没成篇")
            states[p.stem] = "red"
        else:
            reads.append(f"「{p.stem}」里没有图片、正文只有 {chars} 字——是不是没写/没贴请人工核对")
            states[p.stem] = "unreadable"
    return ("red", reds) if reds else ("unreadable", reads) if reads else ("passed", oks)


_CHECKERS = {"响应有效期": _check_validity, "报价上限": _check_cap, "负偏离": _check_deviation,
             "报价表空格": _check_quote_blanks, "必交件齐全": _check_required}


def preflight(work: Path, registry: dict, gdocs: dict, texts: dict) -> dict:
    """递交前自检：废标清单里标了自检项的条款逐条在落点节文件上核，三态——红灯（确定踩了条款）／
    读不出（没法下结论，点名请人工核对）／通过；文件内人工与递交动作的条款原样进人工核对清单。
    拿不准一律读不出：红灯只给确定性结论。清单是旧形态（没有「核对方式」列）时全部为空，
    输出不变。"""
    res: dict[str, list[str]] = {"red": [], "unreadable": [], "passed": [], "manual": [],
                                 "hints": [], "materials": [], "details": []}
    dqs = [(cid, e) for cid, e in sorted(registry.items()) if e["type"] == "DQ"]
    if not dqs:
        return res
    nodes = _outline_nodes(work)
    cache: dict[str, list[Path]] = {}
    tpl_leaves = _tpl_leaf_names(work)

    def landing(cid: str) -> list[Path]:
        if cid not in cache:
            cache[cid] = _landing_sections(work, nodes, cid) if nodes else []
        return cache[cid]

    for cid, e in dqs:
        # 这一块按设计会被模型原样放进收尾汇报（置顶），所以打印形式本身就是用户话：不带内部编号
        # （D08 真跑：模型把「DQ-06 …」原样贴给了用户），条款按清单行序叫「废标条款 06」
        tag = f"废标条款 {cid.split('-')[-1]}「{e['text'][:24]}」"
        cons = f"后果：{e['consequence']}" if e.get("consequence") else ""
        if e.get("mode") in ("文件内人工", "递交动作"):
            res["manual"].append(f"{tag}——人工核对（{'递交时' if e['mode'] == '递交动作' else '文件内'}）："
                                 f"{e.get('trigger') or e['text']}；{cons}")
            res["details"].append({"cid": cid, "tag": tag, "state": "manual",
                                   "selfcheck": e.get("selfcheck", ""), "mode": e.get("mode", ""),
                                   "files": [], "detail": e.get("trigger") or e["text"],
                                   "consequence": e.get("consequence", "")})
            continue
        fn = _CHECKERS.get(e.get("selfcheck"))
        if fn is None:
            continue
        files = landing(cid)
        if not files:
            key = "red" if e["selfcheck"] == "必交件齐全" else "unreadable"
            res[key].append(f"{tag}：{'必交件在目录里有节点但没有节文件' if key == 'red' else '目录里没有承接它的节文件，没法核'}"
                            f"——{cons}")
            res["details"].append({"cid": cid, "tag": tag, "state": key,
                                   "selfcheck": e.get("selfcheck", ""), "mode": e.get("mode", ""),
                                   "files": [], "detail": "目录里有节点但没有节文件" if key == "red"
                                   else "目录里没有承接它的节文件", "consequence": e.get("consequence", "")})
            continue
        ctx = {"texts": texts, "gdocs": gdocs, "structure": _structure_rows(work),
               "entry": e, "work": work}
        try:
            state, detail = fn(files, ctx)
        except Exception as exc:  # noqa: BLE001
            state, detail = "unreadable", [f"自检没能执行（{type(exc).__name__}）——请人工核对"]
        res[state].append(f"{tag}：{'；'.join(detail)}" + (f"——{cons}" if state == "red" else ""))
        fstates = ctx.get("_required_states") or {}
        red_files = [p.stem for p in files if fstates.get(p.stem) == "red"] if state == "red" else []
        res["details"].append({"cid": cid, "tag": tag, "state": state,
                               "selfcheck": e.get("selfcheck", ""), "mode": e.get("mode", ""),
                               "files": [p.stem for p in files], "red_files": red_files,
                               "detail": "；".join(detail), "consequence": e.get("consequence", "")})
        if state == "red" and e.get("selfcheck") == "必交件齐全":
            # 材料缺口清单：只收这一条里实际判红的节（同条落点里读不出的格式件不算缺料）
            fstates = ctx.get("_required_states") or {}
            for p in files:
                if fstates.get(p.stem) != "red":
                    continue
                kind = _section_kind(work, p.stem, tpl_leaves)
                if kind in ("evidence", "form") and p.stem not in res["materials"]:
                    res["materials"].append(p.stem)
    try:
        res["hints"] = format_blank_hints(work, gdocs)
    except Exception as exc:  # noqa: BLE001
        res["hints"] = [f"格式件空格核对没能执行（{type(exc).__name__}）——请人工核对格式件是否填全"]
    return res


def format_blank_hints(work: Path, gdocs: dict) -> list[str]:
    """格式件空格（提示级）：挂了模板编号的节，表格按网格位对齐原件——原件留空、成品里还空着的格
    点名。表格是 copy-from 拷来的，行数与原件不一致（插过行）就不比，免得错位报假格。"""
    outline_path = work / "outline" / "tender-response-docs.md"
    if not outline_path.is_file():
        return []
    tpl_reg = ff_tpl_registry(work)
    if not tpl_reg:
        return []
    text = outline_path.read_text(encoding="utf-8", errors="replace")
    multi = len(parse_outline(text)) > 1
    out: list[str] = []
    for ovol, title, ids in ff_outline_tpl(text):
        if "索引" in title and ("评分" in title or "评审" in title):
            continue   # 评分索引表的空格由 scoring_index_gaps 按评分项点名，这里不重复报
        p = work / "body" / (sanitize_name(ovol) if multi else "") / f"{sanitize_name(title)}.docx"
        entry = next((tpl_reg[i] for i in ids if i in tpl_reg), None)
        if p not in gdocs or not entry or not entry["ranges"] or not entry.get("file"):
            continue
        md = work / "parse" / entry["file"] / (Path(entry["file"]).stem + ".md")
        if not md.is_file():
            continue
        lo, hi = entry["ranges"][0]
        orig = table_rows("\n".join(md.read_text(encoding="utf-8", errors="replace").splitlines()[lo - 1:hi]))
        blanks: list[str] = []
        for ti, t in enumerate(gdocs[p].tables, 1):
            if len(t.rows) != len(orig):
                continue
            for ri, row in enumerate(t.rows, 1):
                seen: list = []
                for g, cell in enumerate(row.cells):
                    if any(cell._tc is tc for tc in seen):
                        continue
                    seen.append(cell._tc)
                    o = orig[ri - 1][g] if g < len(orig[ri - 1]) else None
                    if o == "" and not cell_text_full(cell).strip():
                        blanks.append(f"T{ti}R{ri}C{g + 1}")
        if blanks:
            more = "…" if len(blanks) > 8 else ""
            out.append(f"{title}：原件里留空、成品里还空着 {len(blanks)} 格（{'、'.join(blanks[:8])}{more}）"
                       f"——能填的填上（revise --cell 按坐标填），确实没有的项请用户确认能否留空")
    return out


def _promise_value(work: Path, key: str) -> str:
    """承诺清单（work/body/关键事实与承诺.md，「事项｜值｜说明」行）取值：事项含 key 的
    第一行取值列。Markdown 半角表格与全角「｜」竖线两种写法都认（模板示例与 agent 产物是
    半角表格——2026-12-29 opencode 真机：只认全角时主体行读成空，登记库在而残留扫描静默
    跳过，还谎称「承诺清单没有投标主体行」）。值是占位（待补／—／？）不算读到；
    读不出为空——清单是唯一事实源，清单上没有就当没有。"""
    p = work / "body" / "关键事实与承诺.md"
    try:
        for ln in p.read_text(encoding="utf-8-sig").splitlines():
            if "|" not in ln and "｜" not in ln:
                continue
            cells = [x.strip() for x in re.split(r"[|｜]", ln)]
            for i, c in enumerate(cells[:-1]):
                if c and key in c and cells[i + 1] and not _ROW_PLACEHOLDER.match(cells[i + 1]):
                    return cells[i + 1]
    except Exception:  # noqa: BLE001
        pass
    return ""


def _has_library() -> bool:
    home_s = os.environ.get("TENDER_MATERIAL_HOME", "").strip()
    home = Path(home_s) if home_s else Path.home() / ".lingyan" / "tender-materials"
    return (home / "索引.json").is_file()


def _library_old_names(work: Path) -> list[str]:
    """登记资料库的旧名清单自动载入（2026-11-28 设计讨论拍板）：其他主体的登记名与
    素材旧名候选，供残留扫描当疑似级线索。本次主体从承诺清单「投标主体」行读——
    没有主体行不载入（不确定谁在投就不猜，宁可漏检也不把自家名字当残留误报）；
    自己主体的条目不进扫描；与本次项目名相同的候选剔除（素材恰好是本项目旧稿时不误报）。
    读登记库任何出错都按没有处理，不影响主流程。"""
    subject = _promise_value(work, "投标主体")
    if not subject:
        return []
    home_s = os.environ.get("TENDER_MATERIAL_HOME", "").strip()
    home = Path(home_s) if home_s else Path.home() / ".lingyan" / "tender-materials"
    try:
        idx = json.loads((home / "索引.json").read_text(encoding="utf-8"))
        mats = idx.get("materials") if isinstance(idx, dict) else None
        if not isinstance(mats, list):
            return []
    except Exception:  # noqa: BLE001
        return []
    proj = _promise_value(work, "项目名称")
    names: list[str] = []
    for m in mats:
        if not isinstance(m, dict):
            continue
        if subject in (str(m.get("entity") or "").strip(), str(m.get("entity_display") or "").strip()):
            continue
        for k in ("entity_display", "entity"):
            v = str(m.get(k) or "").strip()
            if len(v) >= 2 and v not in names:
                names.append(v)
        for v in m.get("old_names") or []:
            v = str(v).strip()
            if len(v) >= 2 and v not in names and v != proj:
                names.append(v)
    # 短名是长名的子串时丢弃短名（「星灵」⊂「星灵创科」），避免同一处文字双重点名
    return [n for n in names if not any(n != o and n in o for o in names)]


def check_global(work: Path, old_names: list[str], allow: set[str] | None = None,
                 lib_names: list[str] | None = None, pre: dict | None = None) -> tuple[list[str], list[str]]:
    """pre 给了一个字典时，递交前自检的结果明细经它带回（red／unreadable／passed／manual／hints
    五个列表；登记表是旧形态时保持为空）。"""
    issues: list[str] = []
    warnings: list[str] = []
    body_dir = work / "body"
    if not body_dir.is_dir():
        return ["work/body/ 不存在"], warnings
    sections = _section_files(work)
    if not sections:
        warnings.append("work/body/ 下没有节文件")

    texts: dict[Path, tuple[str, list[tuple[str, str]]]] = {}
    for p in sections:
        texts[p] = docx_text(p)

    # 占位清点 + AI 腔扫描 + 双章标题兜底（单节自查漏跑时收尾仍拦得住）
    n_ph = 0
    gdocs: dict[Path, Document] = {}
    for p, (_, labeled) in texts.items():
        for loc, frag in labeled:
            for line in frag.splitlines():
                if PLACEHOLDER.search(line):
                    issues.append(f"{p.name}:{loc} 占位文字：{line.strip()[:40]}")
                    n_ph += 1
        warnings += scan_ai_flavor(p.stem, labeled)
        gdoc = Document(str(p))
        gdocs[p] = gdoc
        h1 = [pp.text.strip() for pp in gdoc.paragraphs
              if (pp.style.name or "").startswith(("Heading 1", "标题 1")) and pp.text.strip()]
        if len(h1) > 1:
            issues.append(f"{p.name} 内有 {len(h1)} 个一级标题（{'、'.join(h1[:3])}）——"
                          f"素材拷贝带入的源章标题未删，合册后会出现双章标题，删到只剩本节标题")
        numbered = [pp.text.strip() for pp in gdoc.paragraphs
                    if (pp.style.name or "").startswith(("Heading 2", "Heading 3", "Heading 4",
                                                         "标题 2", "标题 3", "标题 4"))
                    and HEADING_NUMBERING.match(pp.text.strip())]
        if numbered:
            issues.append(f"{p.name} 小标题自带编号（{'、'.join(t[:24] for t in numbered[:3])}）——"
                          f"合册按树深度接续节号，会双重编号；改为陈述性短语")

    # 缺口 × 批注交叉兜底：指引声明了待补/批注待办的节，docx 里 0 条批注即点名
    # （单节自查漏跑时收尾仍拦得住）
    guide_md = body_dir / "写作指引.md"
    if guide_md.is_file():
        gap_rows = table_rows(guide_md.read_text(encoding="utf-8"))
        for p, gdoc in gdocs.items():
            row = next((r for r in gap_rows if r and norm(r[0].rsplit("/", 1)[-1]) == norm(p.stem)), None)
            if row and len(row) >= 6 and GAP_MARK.search(row[5] or "") \
                    and not gdoc.element.body.findall(".//" + qn("w:commentReference")):
                issues.append(f"{p.name} 指引缺口/备注列声明了待补或批注待办，节内 0 条 Word 批注"
                              f"——缺料处逐点补批注；缺口已解决的先同步清理指引缺口列")
            warnings += figure_gaps(p.name, row, gdoc, fallback=True)

    # 偏离表完整性（报告不是门）：响应列空行 + 与 REQ 登记条数对账
    warnings += deviation_gaps(gdocs, work)

    # 评分线（登记表是新形态才跑——旧形态输出逐字不变）：篇幅跟分值走、评分索引表逐项有行有页码。
    # 核对自身出错只告警，不拖垮收尾校验
    try:
        registry, _scores = _registry_payload(work)
        warnings += score_landing_hints(work, registry, texts)
        warnings += scoring_index_gaps(work, gdocs, registry, _outline_nodes(work))
        warnings += evidence_hints(work, registry, gdocs, texts)
    except Exception as exc:  # noqa: BLE001
        warnings.append(f"评分对账（篇幅／评分索引表）未能执行（{type(exc).__name__}），请人工核对")

    # 递交前自检（废标清单带「核对方式」列才跑）：红灯进问题清单——退出码 1、合册照常不拦，
    # 怎么处置由结论行后面的指令句给；读不出与格式件空格进提示。明细经 pre 交给 main 印块、落 JSON
    if pre is not None:
        try:
            pf = preflight(work, registry, gdocs, texts)
        except Exception as exc:  # noqa: BLE001
            pf = {"red": [], "unreadable": [f"递交前自检没能执行（{type(exc).__name__}）"
                                            f"——废标清单里的条款请人工逐条核对"],
                  "passed": [], "manual": [], "hints": []}
        if any(pf.values()):
            pre.update(pf)
            issues += [f"〔递交前自检·红灯〕{m}" for m in pf["red"]]
            warnings += [f"〔递交前自检·读不出〕{m}" for m in pf["unreadable"]]
            warnings += [f"〔递交前自检·格式件空格〕{m}" for m in pf["hints"]]

    # 格式件保真（红线）：挂了 TPL 的节，节内表格须与招标原件格式表同一网格。
    # 核对自身出错只告警——保真核对是防线，不许反过来拖垮收尾校验
    try:
        issues += format_fidelity(work, allow=allow)
    except Exception as exc:  # noqa: BLE001
        warnings.append(f"格式件保真核对未能执行（{type(exc).__name__}），"
                        f"请人工确认格式件表格与招标原件一致")

    # 承诺比对 + 旧值快照（清单值变更时旧值自动纳入残留扫描）
    promise_path = body_dir / "关键事实与承诺.md"
    if promise_path.is_file():
        rows = table_rows(promise_path.read_text(encoding="utf-8"))
        current_values: set[str] = set()
        for r in rows:
            r = (r + [""] * 3)[:3]
            item, value = r[0], r[1]
            if PROMISE_NOTE_IMPL.search(r[2]):
                warnings.append(f"承诺说明列是实现腔：{item}——写成用户能直接回答的问句"
                                f"（含选项/示例），如「投标主体是哪种：企业/事业单位/"
                                f"个体工商户/自然人？」")
            if not value or value in ("—", "值") or re.search(r"待补|待确认|待定", value):
                continue
            v = norm(value)
            if len(v) < 2:
                continue
            current_values.add(v)
            hit = any(v in norm(full) for full, _ in texts.values())
            if not hit and digit_seq_hit(v, [norm(full) for full, _ in texts.values()]):
                # 数字+单位吻合＝已落值（措辞差异不算问题：逐字比对会逼模型改清单迁就正文）
                hit = True
            if not hit:
                issues.append(f"承诺值未落进任何正文：{value}（事项：{item}）——该节未写或值被改写")
        snap_path = body_dir / PROMISE_SNAPSHOT
        prev: set[str] | None = None
        if snap_path.is_file():
            try:
                prev = set(json.loads(snap_path.read_text(encoding="utf-8")))
            except Exception:
                prev = None
        if prev is not None:
            for old in sorted(prev - current_values):
                for p, (_, labeled) in texts.items():
                    for loc, frag in labeled:
                        if old in norm(frag):
                            issues.append(f"{p.name}:{loc} 承诺旧值残留「{old}」：{frag.strip()[:50]}"
                                          f"——承诺清单已更新，正文该处未同步")
        snap_path.write_text(json.dumps(sorted(current_values), ensure_ascii=False),
                             encoding="utf-8")
    else:
        warnings.append("关键事实与承诺.md 不存在，承诺比对跳过")

    # 用户要求里的字数区间照办核（提示级，2026-12-29 真机：说了「300 到 500 字」15 节不足
    # 下限而收尾没提）——只对指引标「推理撰写」的节核，没提字数/没有指引时零输出
    try:
        _check_user_length(work, load_user_rules(work), texts, warnings)
    except Exception as exc:
        warnings.append(f"用户要求字数核对未能执行（{type(exc).__name__}）——请人工对照指引核对各节篇幅")

    # 节间查重（先剔样板：出现在 ≥max(3, ⌈节数/3⌉) 的 10 字 shingle 视为落款/
    # 格式套语。真实项目实测：落款/封面类样板常只覆盖约半数节（如 17/33），
    # 75% 档阈值剔不动；⌈n/3⌉ 档实测误报趋零且真重叠保留——真拷贝对几乎总是
    # 恰好 2 节共享，与样板阈值之间留有判别空间。剔除后有效特征 <30 的节对
    # 〔短格式件〕不参与——防「短节被长节包含」误报。
    # 多册按册分组比对（不跨册——跨册同名材料是目录阶段已裁量的边界问题），
    # 封面/目录节不参与节间比对（封面按册仅一份、模板性强，互比必高重叠）。）
    counts: Counter[str] = Counter()
    for _, (full, _) in texts.items():
        counts.update(shingles(full))
    boiler_floor = max(3, math.ceil(len(texts) / 3))
    boiler = {s for s, c in counts.items() if c >= boiler_floor}
    dedup_targets = [p for p in sections if p.stem not in ("封面", "目录")]
    sig = {p: shingles(texts[p][0]) - boiler for p in dedup_targets}
    groups: dict[str, list[Path]] = {}
    for p in dedup_targets:
        rel = p.parent.relative_to(body_dir)
        groups.setdefault(rel.parts[0] if rel.parts else ".", []).append(p)
    for members in groups.values():
        items = sorted((p, sig[p]) for p in members)
        for i in range(len(items)):
            for j in range(i + 1, len(items)):
                (pa, sa), (pb, sb) = items[i], items[j]
                if min(len(sa), len(sb)) < 30:
                    continue
                ov = len(sa & sb) / min(len(sa), len(sb))
                if ov >= 0.5:
                    issues.append(f"节间大面积重叠（{ov:.0%}）：{pa.name} × {pb.name}——同一素材进多节或原文照搬，拆改其一")

    # 残留扫描
    if old_names:
        for name in old_names:
            name = name.strip()
            if len(name) < 2:
                continue
            for p, (_, labeled) in texts.items():
                for loc, frag in labeled:
                    if name in frag:
                        issues.append(f"{p.name}:{loc} 旧名残留「{name}」：{frag.strip()[:50]}——必须清零")
    # 登记资料库旧名（其他主体/历史项目）→ 疑似级线索，不拦流程：业绩章节里合法引用
    # 别的项目的名字是常态，机械分不清「漏改」还是「引用」，交模型与用户判
    if lib_names:
        for name in lib_names:
            if len(name) < 2 or name in old_names:
                continue
            hits = 0
            for p, (_, labeled) in texts.items():
                for loc, frag in labeled:
                    if name in frag:
                        warnings.append(f"{p.name}:{loc} 疑似其他主体/历史项目痕迹「{name}」"
                                        f"（来源：登记资料库旧名清单）——核对是引用性质（业绩/背书）"
                                        f"还是漏改：{frag.strip()[:50]}")
                        hits += 1
                        break
                if hits >= 3:
                    break
    return issues, warnings


_G6_DIRECTIVE = ("[G6 指令] 校验跑完直接进第七步合册（载入 tender-docx，秒级重跑），"
                 "不向用户问「合册还是先补齐」类岔口；补齐项以 Word 批注承载，"
                 "收尾汇报逐条点名并带写作进度面板 Markdown 链接。对话口径：交付物="
                 "整本 Word 文档——「合册」是内部动作，不进对话、不作提问。")
# 缺料类问题带批注照常合册；招标格式件被改结构是废标级红线，不在此列——
# 有格式件问题时用这条替换 G6 指令（合册自身也会拒绝）
_FORMAT_REDLINE_DIRECTIVE = ("[红线指令] 招标格式件表格与原件不一致——擅自改格式件是废标级红线："
                             "把点名的节按 copy-from 拷原件、revise 只往空格里填重做，"
                             "复检通过后再进第七步合册（合册同样会拒绝）；"
                             "版面难看不改表，加 Word 批注请用户手动处理；"
                             "用户已在对话里明确同意改结构的节，加 --allow-format-change \"<节名>\" 放行。")
# 递交前自检有红灯：先处理（回节文件改，或把缺的材料向用户点名），再合册交付——合册本身不拦
_PREFLIGHT_DIRECTIVE = ("[G6 指令] 递交前自检有 {k} 处红灯——先逐条处理：写错的回节文件改，"
                        "缺的材料向用户点名；确实要等用户给材料的照常进第七步合册，"
                        "但收尾汇报必须置顶逐条点名红灯与人工核对清单，不许不声不响地带着红灯交付。"
                        "不向用户问「合册还是先补齐」类岔口。对话口径：交付物=整本 Word 文档"
                        "——「合册」是内部动作，不进对话、不作提问。")


def format_preflight(pre: dict) -> str:
    """〔递交前自检〕块：一行计数，下面逐条列红灯，材料缺口与人工核对压成摘要（完整清单在
    JSON 与评审页面「缺件与拍板清单」——17 条人工核对平铺会把真正有用的红灯和材料缺口埋掉）。
    模型常只看回显的尾巴——红灯同时进问题清单，结论行后面还会再列一遍。末尾固定
    [收尾汇报·照抄] 计数行（2026-12-29 opencode 真机：模型凭记忆转述把「负偏离·读不出」
    写成「通过 4 项（…负偏离…）」，还漏报两条读不出）；有材料缺口时再给一行可逐字复制的
    材料缺口清单（2026-12-30 豆包工作真机：5 类材料缺口埋在红灯与人工清单里）。"""
    n = {k: len(pre.get(k) or []) for k in ("red", "unreadable", "passed", "manual")}
    lines = [f"〔递交前自检〕红灯 {n['red']}／读不出 {n['unreadable']}／通过 {n['passed']}"
             f"／人工核对 {n['manual']} 项（废标清单里标了自检项的条款，逐条在节文件上核）"]
    lines += [f"  🔴 {m}" for m in pre.get("red") or []]
    mats = pre.get("materials") or []
    if mats:
        lines.append(f"  📦 必交材料缺口（缺任一响应无效）：{'、'.join(mats)}")
    if pre.get("manual"):
        m_in = sum(1 for m in pre["manual"] if "（文件内）" in m)
        m_out = sum(1 for m in pre["manual"] if "（递交时）" in m)
        lines.append(f"  📋 人工核对 {n['manual']} 项（文件内 {m_in}／递交时 {m_out}）"
                     f"——完整清单见评审页面「缺件与拍板清单」；收尾汇报报条数即可，"
                     f"递交前逐条核对")
    lines.append(f"[收尾汇报·照抄] 递交前自检：红灯 {n['red']}／读不出 {n['unreadable']}／"
                 f"通过 {n['passed']}／人工核对 {n['manual']}——收尾汇报以本行为准逐字转述，"
                 f"读不出不是通过，逐条写明「请人工核对」。")
    if mats:
        lines.append(f"[收尾汇报·材料缺口] 必交材料缺 {len(mats)} 类：{'、'.join(mats)}"
                     f"——缺任一响应无效，逐项向用户点名")
    return "\n".join(lines)


def _stage_gate(work: Path) -> None:
    """--section 前置硬闸（与 docx_toolkit 写节闸同源，兜住绕开工具闸的写法）：
    评审台未首建、或写作进度面板未首开（work/review/.progress-opened 标记缺失，
    build_review.py --open-progress 写入）即拒查——监视面倒置为事后交付物是
    真机事故，单节自查是每节必经点，闸挂在这里。"""
    review = work / "review"
    if not (review / "评审台.html").is_file():
        die("评审台未首建禁写节（入口红线）——回入口技能补 G3：目录确认 → "
            "首建评审台 → 发链接 → 停轮，再进第五步。", 2)
    if not (review / ".progress-opened").is_file():
        die(f"写作进度面板未首开——监视面必须先给到用户，开写第一动作：\n"
            f"  python3 {_sibling_scripts('tender-review') / 'build_review.py'} "
            f"--work {work} --open-progress\n"
            f"把回显的面板链接以 Markdown 发给用户，再写节（标记 "
            f"{review / '.progress-opened'} 落盘后放行，只拦首节前）。", 2)


def main() -> None:
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(errors="replace")  # 中文 Windows 管道（GBK）下 ⚠️ 会编码崩，降级输出
    ap = argparse.ArgumentParser(description="正文机器校验")
    ap.add_argument("--work", default="work")
    ap.add_argument("--guide", action="store_true", help="校验写作指引")
    ap.add_argument("--analysis", action="store_true",
                    help="校验分析登记表（coverage 声明 + 出处引用三层）")
    ap.add_argument("--outline", action="store_true",
                    help="目录来源标注对账（悬空/未引用来源ID）")
    ap.add_argument("--section", help="单节自查（.docx 路径）")
    ap.add_argument("--old-names", default="", help="残留扫描旧名清单（逗号分隔）；不给则不扫残留并在结果中提示")
    ap.add_argument("--json", default="", metavar="结果.json",
                    help="把校验结果写成 JSON 文件——后面跟落盘路径（须 .json；写作进度面板读它展示，"
                         "推荐 work/review/check-result.json），不是开关；控制台输出与退出码不变")
    ap.add_argument("--allow-format-change", default="",
                    help="用户已在对话里明确同意改表格式的节名，逗号分隔（节文件名主干）——"
                         "格式件保真核对对这些节放行；擅自改招标格式件是废标级红线，无用户同意不得使用")
    args = ap.parse_args()
    _load_docx()  # --help 已在 parse_args 内退出；本命令全部校验都读 docx
    work = Path(args.work)
    if args.json:
        # --json 是结果落盘路径（.json），不是开关：指到节文件或整本上，校验跑完就把它覆盖
        # 了。防呆放在一切校验之前——拦下时什么都还没读（与 docx_toolkit inspect 同一道闸）
        guard_dump_path(args.json, [Path(args.section)] if args.section else _work_docx(work),
                        ".json", "--json",
                        hint="check_writing.py --work work --json work/review/check-result.json")
    allow = allow_format_set(args.allow_format_change)
    pre: dict = {}   # 递交前自检明细（只有全局模式、登记表是新形态时才非空）

    if args.guide:
        issues, warnings = check_guide(work)
    elif args.section:
        sec = Path(args.section)
        if not sec.is_file():
            die(f"节文件不存在：{sec}")
        _stage_gate(work)
        issues, warnings = check_section(work, sec, allow)
    elif args.analysis:
        issues, warnings = check_analysis(work)
    elif args.outline:
        issues, warnings = check_outline(work)
    else:
        old_names = [x for x in args.old_names.split(",") if x.strip()]
        lib_names = _library_old_names(work)
        issues, warnings = check_global(work, old_names, allow, lib_names=lib_names, pre=pre)
        if not old_names and not lib_names:
            # 名单没人负责时这是常态——不许没查装查过（警告不拦流程：没有素材复用的标书
            # 合法地没有名单），进结果 JSON 随收尾汇报交给模型处置。登记库在而主体悬空时
            # 点破真正缺的是「投标主体」，不是旧名清单
            if _has_library():
                warnings.append("残留扫描未执行——登记资料库在，但承诺清单没有「投标主体」行："
                                "先向用户确认本次投标主体并落进承诺清单，再重跑校验；"
                                "或用 --old-names 「旧公司名,旧项目名」显式给清单")
            else:
                warnings.append("残留扫描未执行——没给旧名清单：用 --old-names 「旧公司名,旧项目名」"
                                "把素材来源项目的招标方、我方曾用名等传进来再查一遍")

    # 文档检查（只读、不阻断）：单节查这一节，全局查全部节文件（各节写的总价放在一起对账）。
    # 【待补】类占位已是上面的红线问题，这里不重复列；节文件的文档属性不看（交付的是整本，
    # 整本的属性在生成时已清，整本对账走 docx_toolkit inspect --work）。检查自身出错只告警。
    scope: dict = {}
    findings: list[dict] = []
    n_files = 0
    if args.section or not (args.guide or args.analysis or args.outline):
        try:
            if args.section:
                n_files = 1
                findings = inspect_docx(Path(args.section), core_placeholders=False, props=False, scope=scope)
            else:
                secs = _section_files(work)
                n_files = len(secs)
                findings = inspect_files(secs, core_placeholders=False, props=False, scope=scope) if secs else []
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"文档检查未能执行（{type(exc).__name__}），金额与版式请人工核对")

    # 用户要求复印：五种模式都带，放在结论行之前（结论仍是末行——模型爱 tail，末行不让位）
    rules = load_user_rules(work)
    if args.json:
        out = Path(args.json)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps({
            "at": time.strftime("%Y-%m-%d %H:%M"),
            "mode": ("guide" if args.guide else "section" if args.section
                     else "analysis" if args.analysis else "outline" if args.outline
                     else "global"),
            "issues": issues, "warnings": warnings, "findings": findings, "scope": scope,
            "user_rules": [{"group": g, "text": t} for g, t in rules],
            **({"preflight": pre} if pre else {}),   # 递交前自检明细（登记表是新形态才有）
        }, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[结果已落盘] {out}")

    is_global = not (args.guide or args.section or args.analysis or args.outline)
    n_red = len(pre.get("red") or [])
    if pre:
        print(format_preflight(pre))
        print()
    for w in warnings:
        print(f"⚠️ {w}")
    if findings:
        # 表格直接可转述给用户（位置／问题／依据／确定还是疑似），定位行供修订时取坐标
        print()
        print(format_findings(findings, n_files, scope))
    if rules:
        print()
        print(format_user_rules(
            rules, f"〔用户要求〕{len(rules)} 条（用户对这次标书明确提的要求，照办；与招标文件"
                   "硬要求冲突时以招标文件为准"
                   + ("；收尾汇报里原样列给用户" if is_global else "") + "）。"))
    if args.section:
        prog = _section_progress(work)
        if prog:
            print()
            print(prog)
    # 递交前自检红灯（缺料/未拍板）单独拆出：退出码 0、逐条列出、指引照常——
    # 这些是「等用户给材料/拍板」，不是「模型写错了要修」；shell && 链与看退出码的宿主
    # 不再被卡死，收尾汇报照常置顶逐条点名（2026-12-30 豆包真机复盘）
    pf_reds = [i for i in issues if i.startswith("〔递交前自检·红灯〕")]
    blockers = [i for i in issues if not i.startswith("〔递交前自检·红灯〕")]
    if not blockers:
        if pf_reds:
            extra = f"；文档检查查出 {len(findings)} 处（见上表，不阻断流程）" if findings else ""
            print(f"[校验通过·待补材料] 递交前自检红灯 {len(pf_reds)} 处{extra}"
                  f"（缺材料/未拍板——收尾汇报置顶逐条点名，用户补齐前不递交）：")
            for i in pf_reds:
                print(f"- {i}")
        else:
            print(f"[校验通过] 红线与承诺校验无问题；文档检查查出 {len(findings)} 处，见上表"
                  "（不阻断流程，随收尾汇报交给用户处置）" if findings else "[校验通过] 全部合规")
        if is_global:
            print(_PREFLIGHT_DIRECTIVE.format(k=len(pf_reds)) if pf_reds else _G6_DIRECTIVE)
        sys.exit(0)
    print(f"[校验未通过] 共 {len(blockers)} 处问题"
          + (f"（另有递交前自检红灯 {n_red} 处待补材料）" if n_red else "") + "：")
    for i in blockers:
        print(f"- {i}")
    for i in pf_reds:
        print(f"- {i}")
    if is_global:
        print(_FORMAT_REDLINE_DIRECTIVE if any(FORMAT_ISSUE_RE.search(i) for i in blockers)
              else _PREFLIGHT_DIRECTIVE.format(k=n_red) if n_red
              else _G6_DIRECTIVE)
    sys.exit(1)


if __name__ == "__main__":
    main()
