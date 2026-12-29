#!/usr/bin/env python3
"""review_smoke.py — 评审台服务生命周期回归电池（跨平台，零第三方依赖）。

每条用例对应一个已坐实过的缺陷，走真实模块/命令行（同模型使用方式）。
背景：Windows 下 os.kill(pid, 0) 不是探活——信号 0 就是 CTRL_C_EVENT，走的是
GenerateConsoleCtrlEvent：目标不是进程组组长就抛 WinError 87（OSError），是组长
（宿主以新进程组起后台任务时）就等于给评审台发 Ctrl+C。2.2.0 真机日志里 --status
对活着的服务即因此 traceback。

R01 pid=0/负值/非整数不当作存活（Windows 下 os.kill(0,0) 会 WinError 87）
R02 os.kill 抛 OSError（Windows 真机形态）时 _pid_alive 返回 False，不抛
R03 已退出子进程的 pid 不当作存活
R04 _serve_url 拒绝缺字段/非法端口的残留 serve.json
R05 do_status 遇失效 serve.json：退出码 1、清理残留、不抛
R06 do_stop 遇 os.kill OSError：不抛、清理残留（收尾必做路径）
R07 真进程：起服务 → --status 识别运行中 → --stop 正常退出并清理
R08 Windows 分支确实走 _pid_alive_windows（OpenProcess），且查询异常不抛
R09 残留 serve.json 的 pid 被无关进程复用：--stop 先验身份（healthz 应答）再结束，
   不应答就只清记录——Windows 进程号回收快，收尾必做路径不得误杀别的程序
R10 环回探活不走代理：系统代理未豁免 127.0.0.1 时（Windows 注册表代理常见）
   start/--status/--stop 仍能探到服务，不误判「未运行」
R11 服务起过但已不在运行（2026-12-02 WorkBuddy 真机：模型在同一次工具调用里用 ( … & )
   起服务、sleep 2 后跑 build_review，宿主在工具调用结束回收了服务，回显的 [交付链接]
   是死链）：build_review 不得拿 serve.json 拼直链——服务在才回显直链，记录在而进程
   不在（SIGKILL/宿主回收，没走 SIGTERM 的清理）只给静态路径或不可用提示，并指引重起
R12 记录的 pid 被别的进程占着但不回应探活（Windows 进程号回收快）：同 R11，不拼直链
R13 复制工作区带来的 serve.json（别的工作目录的服务还活着）：不拿它当本工作区的链接
R14 live_base 四种结果：没有记录 none／记录在进程不在 dead／记录属于别的工作目录
   foreign／在运行给基址——start 复用、--status、build_review 交付链接三处同口径
R15 「服务和本命令在同一次工具调用里」的判定（_same_tool_call）：不同进程组不算；同组但
   没有控制终端不算（ZCode 走管道、不按组清，( … & ) 起的服务活得过调用）；同组且是控制
   终端的前台组才算（WorkBuddy 每次工具调用一个伪终端、一个进程组，调用结束 kill(-pgid)
   整组清掉——sandbox-cli 的字串与 2026-12-02 沙箱日志时序坐实）。判为同一次调用时只影响
   交付链接，start 复用与 --status 照常认服务在运行
R16 事故命令原样复现（伪终端下 ( … & ) 起服务、sleep 2、同一次调用里跑 build_review）：
   不回显直链并点破同一次工具调用、指引分成两次调用；宿主清掉进程组后的下一次调用里
   只给静态路径。Windows 没有伪终端，本条不适用、明说跳过
"""
import io
import json
import os
import socket
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

try:
    import pty  # POSIX only
except ImportError:  # Windows
    pty = None

ROOT = Path(__file__).resolve().parent.parent
SERVE = ROOT / "tender-review" / "scripts" / "serve_review.py"
BUILD = ROOT / "tender-review" / "scripts" / "build_review.py"
sys.path.insert(0, str(SERVE.parent))
import serve_review  # noqa: E402

PASS, FAIL = [], []


def check(name, cond, detail=""):
    if cond:
        PASS.append(name)
    else:
        FAIL.append(f"{name}{(' — ' + detail) if detail else ''}")


def run(name, fn):
    """一条用例出错只记它自己失败，后面的用例照跑。"""
    try:
        fn()
    except Exception as exc:  # noqa: BLE001
        FAIL.append(f"{name} — 用例异常 {type(exc).__name__}: {exc}")


def _serve_json(work: Path, pid: int = 123456, port: int = 17199) -> Path:
    d = work / "review"
    d.mkdir(parents=True, exist_ok=True)
    p = d / "serve.json"
    p.write_text(json.dumps({"work": str(work.resolve()), "port": port,
                             "token": "smoke", "pid": pid}), encoding="utf-8")
    return p


def _free_port() -> int:
    """先占后放：取一个此刻无人监听的环回端口。"""
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def _build(work: Path, *extra: str) -> str:
    """照模型的使用方式真跑 build_review，回 stdout+stderr。"""
    r = subprocess.run([sys.executable, "-B", str(BUILD), "--work", str(work), *extra],
                       capture_output=True, text=True, errors="replace",
                       env=dict(os.environ, PYTHONDONTWRITEBYTECODE="1"))
    return r.stdout + r.stderr


def _link_line(out: str) -> str:
    return next((ln for ln in out.splitlines() if ln.startswith("[交付链接]")), "")


def _start_server(work: Path) -> tuple:
    """真起一个服务并等到 healthz 应答；返回 (Popen, 基址)。"""
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1")
    proc = subprocess.Popen(
        [sys.executable, "-B", str(SERVE), "--work", str(work), "--idle-timeout", "0"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=env)
    spath = work / "review" / "serve.json"
    base = ""
    for _ in range(100):
        if spath.is_file():
            try:
                cand = serve_review._serve_url(json.loads(spath.read_text(encoding="utf-8")))
                if cand and serve_review.probe(cand):
                    base = cand
                    break
            except Exception:  # noqa: BLE001
                pass
        time.sleep(0.1)
    return proc, base


def _kill(proc) -> None:
    if proc.poll() is None:
        proc.kill()
    proc.wait()


def _run_under_pty(cmd: str) -> str:
    """照 WorkBuddy 沙箱的形态跑一条命令：伪终端下起 shell（会话首进程），shell 退出后关掉终端。"""
    pid, master = pty.fork()
    if pid == 0:  # noqa: PYI003 — pty.fork 的子进程分支
        os.execv("/bin/zsh", ["/bin/zsh", "-f", "-c", cmd])
    buf = b""
    try:
        while True:
            chunk = os.read(master, 65536)
            if not chunk:
                break
            buf += chunk
    except OSError:  # 终端挂断后读端 EIO
        pass
    os.close(master)
    _, status = os.waitpid(pid, 0)
    return buf.decode("utf-8", errors="replace") + f"\n[shell 退出状态 {status}]"


def t01():
    check("R01a pid=0 不存活", serve_review._pid_alive(0) is False)
    check("R01b 负 pid 不存活", serve_review._pid_alive(-1) is False)
    check("R01c 非整数 pid 不存活", serve_review._pid_alive("123") is False)
    check("R01d 超大 pid 不抛", serve_review._pid_alive(10 ** 20) is False)


def t02():
    with mock.patch.object(serve_review.os, "kill", side_effect=OSError(22, "参数错误")):
        got = serve_review._pid_alive(123456)
    check("R02 os.kill 抛 OSError 时按不存活处理", got is False)


def t03():
    p = subprocess.Popen([sys.executable, "-c", "pass"])
    p.wait()
    check("R03 已退出子进程 pid 不存活", serve_review._pid_alive(p.pid) is False)


def t04():
    check("R04a 合法 serve.json 出基址",
          serve_review._serve_url({"port": 17199, "token": "abc"})
          == "http://127.0.0.1:17199/abc/")
    check("R04b 缺 token 返回空", serve_review._serve_url({"port": 17199}) == "")
    check("R04c 端口 0 返回空", serve_review._serve_url({"port": 0, "token": "abc"}) == "")
    check("R04d 缺 port 返回空", serve_review._serve_url({"token": "abc"}) == "")


def t05():
    work = Path(tempfile.mkdtemp(prefix="review-smoke-status-"))
    spath = _serve_json(work)
    with mock.patch.object(serve_review.os, "kill", side_effect=OSError(22, "参数错误")), \
            redirect_stdout(io.StringIO()):
        rc = serve_review.do_status(work)
    check("R05a 失效 serve.json 退出码 1", rc == 1)
    check("R05b 残留 serve.json 被清理", not spath.exists())


def t06():
    work = Path(tempfile.mkdtemp(prefix="review-smoke-stop-"))
    spath = _serve_json(work)
    with mock.patch.object(serve_review, "_pid_alive", return_value=True), \
            mock.patch.object(serve_review, "probe", return_value=True), \
            mock.patch.object(serve_review.os, "kill", side_effect=OSError(22, "参数错误")), \
            mock.patch.object(serve_review.time, "sleep", return_value=None), \
            redirect_stdout(io.StringIO()):
        rc = serve_review.do_stop(work)
    check("R06a kill 抛 OSError 不崩", rc == 0)
    check("R06b 残留 serve.json 被清理", not spath.exists())


def t07():
    work = Path(tempfile.mkdtemp(prefix="review-smoke-live-"))
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1")
    proc, base = _start_server(work)
    spath = work / "review" / "serve.json"
    try:
        check("R07a 服务起来了", bool(base), "serve.json / healthz 未就绪")
        if base:
            r = subprocess.run(
                [sys.executable, "-B", str(SERVE), "--work", str(work), "--status"],
                capture_output=True, text=True, errors="replace", env=env)
            check("R07b --status 识别运行中",
                  r.returncode == 0 and "运行中" in r.stdout,
                  (r.stdout + r.stderr).strip())
            dead = {"http_proxy": "http://127.0.0.1:9", "HTTP_PROXY": "http://127.0.0.1:9",
                    "no_proxy": "", "NO_PROXY": ""}
            with mock.patch.dict(os.environ, dead), \
                    mock.patch.object(serve_review.urllib.request, "_opener", None):  # 丢掉已建的缺省 opener
                check("R10 代理指向无人监听端口时探活仍为真", serve_review.probe(base) is True)
        r = subprocess.run(
            [sys.executable, "-B", str(SERVE), "--work", str(work), "--stop"],
            capture_output=True, text=True, errors="replace", env=env)
        check("R07c --stop 正常退出", r.returncode == 0,
              (r.stdout + r.stderr).strip())
        check("R07d --stop 清理 serve.json", not spath.exists())
        for _ in range(30):
            if proc.poll() is not None:
                break
            time.sleep(0.1)
        check("R07e 服务进程已退出", proc.poll() is not None)
    finally:
        if proc.poll() is None:
            proc.terminate()
            try:
                proc.wait(timeout=3)
            except subprocess.TimeoutExpired:
                proc.kill()


def t08():
    with mock.patch.object(serve_review.os, "name", "nt"), \
            mock.patch.object(serve_review, "_pid_alive_windows", return_value=True) as m:
        got = serve_review._pid_alive(123)
    check("R08a Windows 分支走 OpenProcess 查询", got is True)
    check("R08b 查询函数收到原 pid", m.call_args[0] == (123,))
    with mock.patch.object(serve_review.os, "name", "nt"), \
            mock.patch.object(serve_review, "_pid_alive_windows",
                              side_effect=OSError(22, "参数错误")):
        got = serve_review._pid_alive(123)
        check("R08c Windows 查询异常按不存活处理", got is False)


def t09():
    work = Path(tempfile.mkdtemp(prefix="review-smoke-reuse-"))
    bystander = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(60)"],
                                 stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        spath = _serve_json(work, pid=bystander.pid, port=_free_port())
        with redirect_stdout(io.StringIO()):
            rc = serve_review.do_stop(work)
        time.sleep(0.3)
        check("R09a 被复用 pid 的无关进程不被 --stop 结束", bystander.poll() is None)
        check("R09b 残留 serve.json 被清理", not spath.exists())
        check("R09c 退出码 0", rc == 0)
    finally:
        if bystander.poll() is None:
            bystander.kill()
        bystander.wait()


def t11():
    work = Path(tempfile.mkdtemp(prefix="review-smoke-dead-")).resolve()
    spath = work / "review" / "serve.json"
    proc, base = _start_server(work)
    try:
        check("R11a 服务起来了", bool(base), "serve.json / healthz 未就绪")
        if not base:
            return
        static = str(work / "review" / "招标文件分析报告.html")
        out = _build(work, "--pages", "report")
        line = _link_line(out)
        check("R11b 服务在：报告页回显直链", line.startswith(f"[交付链接] {base}report.html?v="), line)
        out = _build(work)
        line = _link_line(out)
        check("R11c 服务在：全量回显评审台直链", line.startswith(f"[交付链接] {base}?v="), line)
        # 宿主回收的形态：SIGKILL 不走 SIGTERM 的清理——记录还在、进程没了
        _kill(proc)
        check("R11d 被杀后记录仍在（真机现场形态）", spath.is_file())
        out = _build(work, "--pages", "report")
        line = _link_line(out)
        check("R11e 服务已死：报告页只给静态路径，不拿记录拼直链",
              line.startswith("[交付链接] ") and static in line and base not in out, line)
        check("R11f 回显点破服务起过但已不在运行", "不在运行" in line, line)
        check("R11g 回显给出起服务的正确方式", "后台任务机制" in line, line)
        out = _build(work)
        line = _link_line(out)
        check("R11h 服务已死：全量不回显直链", base not in out and "后台任务机制" in line, line)
        # 没起过服务（记录被 --status／--stop 清掉）——事故的起点是这条回显邀请模型去起服务却没说怎么起
        spath.unlink()
        line = _link_line(_build(work, "--pages", "report"))
        check("R11i 没起过：报告页静态路径可交付，邀请起服务时带上起法",
              static in line and "后台任务机制" in line, line)
        line = _link_line(_build(work))
        check("R11j 没起过：全量提示里带上起法", "后台任务机制" in line, line)
    finally:
        _kill(proc)


def t12():
    work = Path(tempfile.mkdtemp(prefix="review-smoke-hijack-"))
    bystander = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(60)"],
                                 stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        port = _free_port()
        spath = _serve_json(work, pid=bystander.pid, port=port)
        check("R12a 现场形态：pid 活着、端口没人听", serve_review._pid_alive(bystander.pid)
              and not serve_review.probe(serve_review._serve_url(json.loads(spath.read_text(encoding="utf-8")))))
        out = _build(work)
        line = _link_line(out)
        check("R12b pid 被占但不回应探活：不拼直链",
              "http://127.0.0.1" not in out and f":{port}/" not in line and "后台任务机制" in line, line)
    finally:
        if bystander.poll() is None:
            bystander.kill()
        bystander.wait()


def t13():
    src = Path(tempfile.mkdtemp(prefix="review-smoke-src-")).resolve()
    copy = Path(tempfile.mkdtemp(prefix="review-smoke-copy-")).resolve()
    proc, base = _start_server(src)
    try:
        check("R13a 源工作区服务起来了", bool(base), "serve.json / healthz 未就绪")
        if not base:
            return
        # 复制工作区把 serve.json 一起带走；拷贝件的工作目录以相对路径 work/ 交给 build_review
        # （模型的使用方式——探活要把相对路径解析到真实目录再与记录比对）
        (copy / "work" / "review").mkdir(parents=True, exist_ok=True)
        (copy / "work" / "review" / "serve.json").write_text(
            (src / "review" / "serve.json").read_text(encoding="utf-8"), encoding="utf-8")
        out = subprocess.run([sys.executable, "-B", str(BUILD), "--work", "work"],
                             capture_output=True, text=True, errors="replace", cwd=copy,
                             env=dict(os.environ, PYTHONDONTWRITEBYTECODE="1"))
        line = _link_line(out.stdout + out.stderr)
        check("R13b 别的工作区的记录不当本工作区的链接", base not in out.stdout and "后台任务机制" in line,
              line)
    finally:
        _kill(proc)


def t14():
    work = Path(tempfile.mkdtemp(prefix="review-smoke-reasons-"))
    check("R14a 没有记录 → none", serve_review.live_base(work) == ("", "none"))
    gone = subprocess.Popen([sys.executable, "-c", "pass"])
    gone.wait()
    spath = _serve_json(work, pid=gone.pid, port=_free_port())
    check("R14b 记录在、进程不在 → dead", serve_review.live_base(work) == ("", "dead"))
    other = Path(tempfile.mkdtemp(prefix="review-smoke-other-"))
    (other / "review").mkdir(parents=True, exist_ok=True)
    (other / "review" / "serve.json").write_text(spath.read_text(encoding="utf-8"), encoding="utf-8")
    check("R14c 记录属于别的工作目录 → foreign", serve_review.live_base(other) == ("", "foreign"))


def t15():
    has = hasattr(serve_review.os, "getpgid") and hasattr(serve_review.os, "tcgetpgrp")
    mine = os.getpgrp() if has else 0
    with mock.patch.object(serve_review.os, "getpgid", return_value=mine + 7, create=True):
        got = serve_review._same_tool_call(123)
    check("R15a 不同进程组 → 不算同一次调用", got is False)
    with mock.patch.object(serve_review.os, "getpgid", return_value=mine, create=True), \
            mock.patch.object(serve_review.os, "open", side_effect=OSError(6, "Device not configured")), \
            mock.patch.object(serve_review.os, "close", return_value=None):
        got = serve_review._same_tool_call(123)
    check("R15b 同组、没有控制终端（ZCode 管道形态）→ 不算", got is False)
    if has:
        with mock.patch.object(serve_review.os, "getpgid", return_value=mine), \
                mock.patch.object(serve_review.os, "open", return_value=987654), \
                mock.patch.object(serve_review.os, "tcgetpgrp", return_value=mine), \
                mock.patch.object(serve_review.os, "close", return_value=None):
            got = serve_review._same_tool_call(123)
        check("R15c 同组、是控制终端的前台组（WorkBuddy 伪终端形态）→ 算", got is True)
    else:
        print("  跳过 R15c：本平台没有 getpgid／tcgetpgrp（Windows 不适用）")
    # 判为同一次调用只管交付链接：服务活着，live_base／--status 照常认
    work = Path(tempfile.mkdtemp(prefix="review-smoke-samecall-")).resolve()
    proc, base = _start_server(work)
    try:
        check("R15d 服务起来了", bool(base), "serve.json / healthz 未就绪")
        if not base:
            return
        with mock.patch.object(serve_review, "_same_tool_call", return_value=True):
            check("R15e 同一次调用：交付链接这边不给基址、原因 samecall",
                  serve_review.link_base(work) == ("", "samecall"))
            check("R15f 同一次调用：存活判定不受影响", serve_review.live_base(work) == (base, ""))
            r = subprocess.run([sys.executable, "-B", str(SERVE), "--work", str(work), "--status"],
                               capture_output=True, text=True, errors="replace",
                               env=dict(os.environ, PYTHONDONTWRITEBYTECODE="1"))
            check("R15g 同一次调用：--status 照常报运行中", r.returncode == 0 and "运行中" in r.stdout,
                  (r.stdout + r.stderr).strip())
    finally:
        _kill(proc)


def t16():
    if pty is None:
        print("  跳过 R16：本平台没有伪终端，这个形态不存在（Windows 不适用）")
        return
    work = Path(tempfile.mkdtemp(prefix="review-smoke-pty-")).resolve()
    # 2026-12-02 WorkBuddy 真机那条命令的形态：同一次工具调用里 ( … & ) 起服务、sleep 2、跑 build_review。
    # 宿主在调用结束时清进程组那一步（sandbox-cli 的 kill(-pgid)）本机复现不了，由下面的 kill 代劳
    out = _run_under_pty(f"(python3 {SERVE} --work {work} --idle-timeout 0 >/dev/null 2>&1 &) ; sleep 2; "
                         f"python3 {BUILD} --work {work} --pages report")
    line = _link_line(out)
    check("R16a 事故形态：同一次调用里服务活着也不回显直链，点破同一次工具调用",
          "http://127.0.0.1" not in out and "同一次工具调用" in line, line)
    check("R16b 指引分成两次工具调用", "两次工具调用" in line, line)
    spath = work / "review" / "serve.json"
    pid = json.loads(spath.read_text(encoding="utf-8")).get("pid", 0) if spath.is_file() else 0
    if pid and serve_review._pid_alive(pid):
        os.kill(pid, 9)
    line = _link_line(_build(work, "--pages", "report"))
    check("R16c 宿主清掉进程组后的下一次调用：服务不在运行，只给静态路径",
          "http://127.0.0.1" not in line and "不在运行" in line, line)
    # 对照：服务由另一次调用起（_start_server 是另一个会话）时，本进程组不同——R11b 已证给直链


def t17():
    """context 路由按解析目录解析（2026-12-29 opencode 真机）：解析产物在
    work/parse/<源文件名>/<stem>.md 子目录里，路由原来只在 work/parse/ 根下找 fname——
    评审台「点标签看原文」的原文上下文对真实工作区永远 404（传 .docx 名与 .md 名都一样）。"""
    work = Path(tempfile.mkdtemp(prefix="review-smoke-context-")).resolve()
    stem = "招标文件-数据公式标注项目"
    pdir = work / "parse" / f"{stem}.docx"
    pdir.mkdir(parents=True)
    md = pdir / f"{stem}.md"
    md.write_text("\n".join(f"第{i}行 内容{i}" for i in range(1, 21)), encoding="utf-8")
    pd = (work / "parse").resolve()
    f = serve_review._resolve_parse_file(pd, f"{stem}.docx")
    check("R17a docx 名映射到 parse/<源目录>/<stem>.md", f == md, str(f))
    f = serve_review._resolve_parse_file(pd, f"{stem}.docx/{stem}.md")
    check("R17b 相对子路径（parse/<目录>/<stem>.md）也能解析", f == md, str(f))
    check("R17c 路径穿越拒绝", serve_review._resolve_parse_file(pd, f"../{stem}.md") is None, "")
    check("R17d 不存在的文件返回 None", serve_review._resolve_parse_file(pd, "没有.docx") is None, "")
    proc, base = _start_server(work)
    try:
        if not base:
            check("R17e 服务未就绪", False, "healthz 未应答")
            return

        def get(qs):
            opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
            req = urllib.request.Request(base + "context?" + qs)
            try:
                with opener.open(req, timeout=5) as r:
                    return r.status, json.loads(r.read().decode("utf-8"))
            except urllib.error.HTTPError as e2:
                return e2.code, json.loads(e2.read().decode("utf-8") or "{}")

        st, body_j = get("file=" + urllib.parse.quote(f"{stem}.docx") + "&line=3")
        texts = " ".join(x.get("text", "") for x in body_j.get("lines") or [])
        check("R17f HTTP context：docx 名拿到原文切片（行号窗口含第 3 行前后）",
              st == 200 and body_j.get("ok") and "第3行" in texts and "第2行" in texts and "第4行" in texts,
              f"{st} {str(body_j)[:160]}")
        st, body_j = get("file=" + urllib.parse.quote("没有.docx") + "&line=1")
        check("R17g 不存在的文件 404 且明说", st == 404 and not body_j.get("ok"),
              f"{st} {str(body_j)[:120]}")
    finally:
        _kill(proc)


for _name, _fn in [("R01", t01), ("R02", t02), ("R03", t03), ("R04", t04),
                   ("R05", t05), ("R06", t06), ("R07", t07), ("R08", t08), ("R09", t09),
                   ("R11", t11), ("R12", t12), ("R13", t13), ("R14", t14),
                   ("R15", t15), ("R16", t16), ("R17", t17)]:
    run(_name, _fn)

print(f"\n{len(PASS)} 通过 / {len(FAIL)} 失败")
for f in FAIL:
    print("  FAIL:", f)
sys.exit(1 if FAIL else 0)
