"""专利查新：把技术方案发给 Hopkit 的专利检索服务，检索相近专利、逐条对比技术特征，生成查新报告（Word）和对比表。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  novelty             查新。每次约 ¥25，先停下请用户同意，加 --confirm 才开始；约 4～6 分钟
  detail 公开号        查一件专利的著录项、权利要求和法律状态，每次约 ¥1.73
"""

from __future__ import annotations

import argparse
import base64
import json
import os
import re
import sys
import time
from datetime import date
from pathlib import Path

import zhiyan_cost

BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
UA = "zhiyan-patent-check/1.0"
NOVELTY, DETAIL = "patent-novelty", "patent-detail"
PRICE = {NOVELTY: 25.0, DETAIL: 1.73}
MIN_INPUT, MAX_INPUT = 30, 5000
CONNECT_PHASE = 20  # 这么快就断的，多半请求还没送到服务
TEXT_EXT = {".txt", ".md", ".docx"}
PN = re.compile(r"^[A-Za-z]{2}[A-Za-z0-9.\-]{3,30}$")
NOTE = ("查新结果是检索加 AI 对比得出的参考，不是科技查新机构出具的正式查新报告，也不是专利代理师的法律意见；"
        "检索范围以专利数据库收录的为准，不保证穷尽。申请、答辩、投资等重要决定前请找专业人士复核。")


class UserError(Exception):
    pass


# ---------------------------------------------------------------- 密钥与接口

def resolve_key() -> tuple[str, str]:
    for env in ("ZHIYAN_API_KEY", "OPENAI_API_KEY"):
        if os.environ.get(env):
            return os.environ[env].strip(), f"环境变量 {env}"
    p = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex") / "auth.json"
    if p.exists():
        try:
            k = json.loads(p.read_text(encoding="utf-8")).get("OPENAI_API_KEY")
            if k:
                return k.strip(), "~/.codex/auth.json"
        except (OSError, ValueError):
            pass
    raise UserError("没有找到 Hopkit 密钥。请先让 Codex、Claude Code 或 OpenCode 接入 Hopkit，"
                    "或设置环境变量 ZHIYAN_API_KEY。")


def _keepalive_adapter():
    """连接几分钟没有数据时，路由器可能把它当成断了；打开 TCP 保活。"""
    import socket

    from requests.adapters import HTTPAdapter
    from urllib3.connection import HTTPConnection
    opts = list(HTTPConnection.default_socket_options) + [(socket.SOL_SOCKET, socket.SO_KEEPALIVE, 1)]
    idle = getattr(socket, "TCP_KEEPIDLE", None) or getattr(socket, "TCP_KEEPALIVE", None)
    with socket.socket() as probe:
        for name, val in ((idle, 30), (getattr(socket, "TCP_KEEPINTVL", None), 15), (getattr(socket, "TCP_KEEPCNT", None), 8)):
            try:
                if name is not None:
                    probe.setsockopt(socket.IPPROTO_TCP, name, val)
                    opts.append((socket.IPPROTO_TCP, name, val))
            except OSError:
                pass

    class KeepAlive(HTTPAdapter):
        def init_poolmanager(self, *a, **kw):
            kw["socket_options"] = opts
            super().init_poolmanager(*a, **kw)
    return KeepAlive()


def _session(key: str, long: bool):
    """要等几分钟的请求：系统开了代理、而直连也通的，这次直连（不少代理会掐断几分钟没数据的连接）。"""
    import requests
    s = requests.Session()
    s.headers.update({"Authorization": f"Bearer {key}", "User-Agent": UA})
    if long and requests.utils.get_environ_proxies(BASE_URL):
        s.trust_env = False
        try:
            s.get(f"{BASE_URL}/models", timeout=8).raise_for_status()
        except requests.RequestException:
            s.trust_env = True
    s.mount("https://", _keepalive_adapter())
    s.mount("http://", _keepalive_adapter())
    return s


def call(model: str, spec: dict, key: str, timeout: int) -> dict:
    """调一次按次计费的专利模型，返回解析好的结果。服务报错时不扣费。"""
    import requests
    payload = {"model": model, "stream": False,
               "messages": [{"role": "user", "content": json.dumps(spec, ensure_ascii=False)}]}
    t0 = time.monotonic()
    try:
        r = _session(key, timeout > 120).post(f"{BASE_URL}/chat/completions", json=payload, timeout=(15, timeout))
    except requests.RequestException as e:
        if isinstance(e, requests.ConnectTimeout) or time.monotonic() - t0 < CONNECT_PHASE:
            raise UserError(f"连不上 Hopkit（{type(e).__name__}），请检查网络或代理后再试。"
                            "请求没有送到，一般不会扣费。") from None
        raise UserError(f"等结果时连接断开了（{type(e).__name__}，已等 {int(time.monotonic() - t0)} 秒）。"
                        "可能已经扣费：先到 Hopkit 控制台「使用日志」看有没有这一笔，有的话请联系客服，"
                        "不要直接重跑（重跑会再扣一次）。") from None
    if r.status_code == 200:
        CHARGED.append(r.headers.get("X-Oneapi-Request-Id", ""))
        try:
            content = r.json()["choices"][0]["message"]["content"]
            return json.loads(content)
        except (ValueError, KeyError, IndexError, TypeError):
            raise UserError("服务返回的内容看不懂。请到 Hopkit 控制台「使用日志」看是否扣费，并联系客服。") from None
    try:
        err = r.json().get("error") or {}
        msg = err.get("message") if isinstance(err, dict) else str(err)
    except ValueError:
        msg = ""
    msg = str(msg or r.text[:200]).strip()
    if r.status_code == 401:
        raise UserError("Hopkit 密钥无效（401）。请检查接入的是不是 Hopkit 的密钥。")
    if r.status_code in (402, 403) or re.search(r"quota|余额|额度|insufficient", msg, re.I):
        raise UserError(f"Hopkit 余额不足或没有专利服务的权限（HTTP {r.status_code}）。请到 Hopkit 控制台充值后重试。")
    if r.status_code == 400:
        raise UserError(f"{msg or '参数不符合要求'}（没有扣费）")
    raise UserError(f"{msg or '专利服务暂时不可用'}（HTTP {r.status_code}，没有扣费），请过几分钟再试。")


CHARGED: list[str] = []  # 本次返回成功（会扣费）的请求 id，跑完按 id 到使用日志里对扣费
QUOTA_PER_YUAN = 500000


def _charges(key: str, ids: list[str]) -> float | None:
    """到这个密钥的使用日志里找这几笔请求，返回扣费合计（元）；找不全返回 None。"""
    import requests
    want = set(ids)
    origin = BASE_URL[:-3] if BASE_URL.endswith("/v1") else BASE_URL
    for wait in (1, 3, 6):  # 平台记账有几秒延迟
        time.sleep(wait)
        rows = None
        for direct in (False, True):  # 系统代理不通时再试直连
            s = requests.Session()
            s.trust_env = not direct
            try:
                r = s.get(f"{origin}/api/log/token", timeout=(10, 40),
                          headers={"Authorization": f"Bearer {key}", "User-Agent": UA, "Accept": "application/json"})
            except requests.RequestException:
                continue
            if r.status_code != 200:
                return None
            try:
                rows = r.json().get("data") or []
            except ValueError:
                return None
            break
        if rows is None:
            continue
        hit = {x["request_id"]: x.get("quota") or 0 for x in rows
               if isinstance(x, dict) and x.get("type") == 2 and x.get("request_id") in want}
        if len(hit) == len(want):
            return sum(hit.values()) / QUOTA_PER_YUAN
    return None


def report_cost(key: str, price: float) -> None:
    """跑完报本次扣费：只算本次这几笔请求，同一个密钥同时在用的对话费用不算进来。"""
    import zhiyan_cost
    n = len(CHARGED)
    if not n:
        print("本次没有扣费")
        return
    ids = [i for i in CHARGED if i]
    got = _charges(key, ids) if len(ids) == n else None
    times = f"（{n} 次）" if n > 1 else ""
    if got is not None:
        print(f"本次实际扣费 {zhiyan_cost.money(got)}{times}")
    else:
        print(f"本次按次计费{times}，约 {zhiyan_cost.money(price * n)}，实际以 Hopkit 控制台「使用日志」为准")


# ---------------------------------------------------------------- 输入输出

def read_text(a) -> tuple[str, Path | None]:
    if a.text:
        return a.text.strip(), None
    if not a.file:
        raise UserError("请给出技术方案：--text \"方案文字\" 或 --file 方案.docx")
    p = Path(a.file).expanduser().resolve()
    if not p.is_file():
        raise UserError(f"找不到「{a.file}」。请告诉 Codex 文件的准确位置")
    if p.suffix.lower() not in TEXT_EXT:
        raise UserError(f"「{p.name}」不支持，请给 .txt、.md 或 .docx（PDF 请先复制文字到 txt 里）")
    if p.suffix.lower() == ".docx":
        import docx
        d = docx.Document(str(p))
        text = "\n".join(x.text for x in d.paragraphs if x.text.strip())
    else:
        raw = p.read_bytes()
        for enc in ("utf-8-sig", "utf-16", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise UserError(f"「{p.name}」读不出文字，请另存为 UTF-8 的 txt 再试")
    return text.strip(), p


def day(s: str | None, what: str) -> str:
    if not s:
        return ""
    v = re.sub(r"[-/.年月日]", "", s.strip())
    if len(v) == 4 and v.isdigit():
        v += "0101" if what == "起" else "1231"
    if not re.fullmatch(r"\d{8}", v):
        raise UserError(f"公开日{what}「{s}」看不懂，请写成 2015-01-01 这样")
    try:
        date(int(v[:4]), int(v[4:6]), int(v[6:]))
    except ValueError:
        raise UserError(f"公开日{what}「{s}」不是有效日期") from None
    return v


def safe_name(s: str, n: int = 40) -> str:
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', "", s).strip() or "技术方案"
    return s[:n]


def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while (p := path.with_name(f"{path.stem}_{i}{path.suffix}")).exists():
        i += 1
    return p


def _cell(s) -> str:
    return str(s or "").replace("|", "／").replace("\n", " ").strip()


def novelty_md(out: dict, src: str) -> str:
    refs = out.get("references") or []
    st = out.get("stats") or {}
    lines = [f"# 专利查新对比表：{out.get('title', '')}", "",
             f"查询日期 {date.today().isoformat()}；检索 {st.get('searches', 0)} 轮，比对文献 {st.get('compared', 0)} 篇，"
             f"挑出最接近的 {len(refs)} 篇做逐条特征对比。", ""]
    s = out.get("summary") or {}
    if any(s.values()):
        lines += ["## 技术方案摘要（服务整理）", ""]
        for k, name in (("tech_subject", "主题"), ("tech_problem", "要解决的问题"),
                        ("tech_solution", "技术方案"), ("tech_efficacy", "效果")):
            if s.get(k):
                lines.append(f"- **{name}**：{s[k]}")
        lines.append("")
    feats = out.get("features") or []
    if feats:
        lines += ["## 拆出的技术特征", "", "| 编号 | 技术特征 |", "|---|---|"]
        lines += [f"| {_cell(f.get('n'))} | {_cell(f.get('text'))} |" for f in feats]
        lines.append("")
    lines += ["## 对比文献", "", "| 序号 | 公开号 | 标题 | 申请人 | 公开日 | 相似度 | 已公开特征 |", "|---|---|---|---|---|---|---|"]
    for r in refs:
        fs = r.get("features") or []
        hit = sum(1 for f in fs if f.get("disclosed"))
        mark = "（最接近）" if r.get("closest") else ""
        lines.append(f"| {r.get('n')} | {_cell(r.get('pn')) or '—'}{mark} | {_cell(r.get('title')) or '—'} | "
                     f"{_cell('、'.join(r.get('applicants') or [])) or '—'} | {_cell(r.get('pub_date')) or '—'} | "
                     f"{float(r.get('score') or 0):.2f} | {hit}/{len(fs)} |")
    lines.append("")
    for r in refs:
        fs = r.get("features") or []
        if not fs:
            continue
        lines += [f"### {r.get('n')}. {r.get('pn') or r.get('patent_id')} {r.get('title') or ''}", "",
                  "| 技术特征 | 是否公开 | 对比文献原文 | 理由 |", "|---|---|---|---|"]
        lines += [f"| {_cell(f.get('feature'))} | {'已公开' if f.get('disclosed') else '未公开'} | "
                  f"{_cell(f.get('evidence')) or '—'} | {_cell(f.get('reason')) or '—'} |" for f in fs]
        lines.append("")
    lines += ["---", "", f"技术方案来源：{src}", "", NOTE, ""]
    return "\n".join(lines)


def detail_md(d: dict) -> str:
    lg = d.get("legal") or {}
    rows = [("公开号", d.get("pn")), ("标题", d.get("title")), ("申请号", d.get("application_no")),
            ("申请日", d.get("app_date")), ("公开日", d.get("pub_date")), ("类型", d.get("type")),
            ("申请人", "、".join(d.get("applicants") or [])), ("当前权利人", "、".join(d.get("assignees") or [])),
            ("发明人", "、".join(d.get("inventors") or [])), ("IPC 主分类", d.get("ipc")), ("CPC 主分类", d.get("cpc")),
            ("法律状态", "、".join(lg.get("status") or [])),
            ("最近法律事件", "、".join(lg.get("events") or []) + (f"（{lg['date']}）" if lg.get("date") else ""))]
    lines = [f"# {d.get('pn', '')} {d.get('title', '')}", "", f"查询日期 {date.today().isoformat()}", "",
             "| 项目 | 内容 |", "|---|---|"]
    lines += [f"| {k} | {_cell(v) or '—'} |" for k, v in rows]
    lines += ["", "## 摘要", "", d.get("abstract") or "（无）", "",
              f"## 权利要求（共 {d.get('claim_count') or '?'} 项）", "", d.get("claims") or "（无）", "",
              "---", "", "法律状态以国家知识产权局等官方公布的为准。", ""]
    return "\n".join(lines)


# ---------------------------------------------------------------- 命令

def cmd_doctor(a) -> int:
    import platform
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, pkg, use in (("requests", "requests", "调用专利服务"), ("docx", "python-docx", "读 Word 格式的技术方案")):
        try:
            __import__(mod)
            print(f"  ✓ {pkg} {version(pkg)}：{use}")
        except (ImportError, PackageNotFoundError):
            ok = False
            print(f"  ✗ {pkg} 没有安装（{use}）。请让 Codex 用技能自带的方式运行，会自动安装")
    try:
        key, where = resolve_key()
        print(f"  ✓ 找到 Hopkit 密钥（来自 {where}）")
    except UserError as e:
        print(f"  ✗ {e}")
        print("结论：暂不可用，见上面的 ✗。")
        return 2
    import requests
    try:
        r = requests.get(f"{BASE_URL}/models", timeout=30, headers={"Authorization": f"Bearer {key}", "User-Agent": UA})
    except requests.RequestException as e:
        print(f"  ⚠ 连不上 Hopkit（{type(e).__name__}），请检查网络")
        print("检查只查询可用服务，不扣费。")
        return 0
    if r.status_code == 401:
        ok = False
        print("  ✗ 密钥无效（401）。请检查接入的是不是 Hopkit 的密钥")
    elif r.status_code == 200:
        ids = {m.get("id") for m in (r.json().get("data") or [])}
        for m, name in ((NOVELTY, "专利查新"), (DETAIL, "专利详情")):
            if m in ids:
                print(f"  ✓ 可以用{name}（约 {zhiyan_cost.money(PRICE[m])} / 次）")
            else:
                ok = False
                print(f"  ✗ 密钥有效，但用不了{name}。请联系 Hopkit 客服开通")
    else:
        print(f"  ⚠ 检查时服务返回 HTTP {r.status_code}，使用时再看")
    print("检查只查询可用服务，不扣费。")
    print("结论：" + ("可以使用。" if ok else "暂不可用，见上面的 ✗。"))
    return 0 if ok else 2


def cmd_novelty(a) -> int:
    text, src = read_text(a)
    if len(text) < MIN_INPUT:
        raise UserError(f"技术方案只有 {len(text)} 字，至少要 {MIN_INPUT} 字：写清楚由哪些部分组成、怎么连接或怎么做、达到什么效果")
    if len(text) > MAX_INPUT:
        raise UserError(f"技术方案有 {len(text)} 字，超过 {MAX_INPUT} 字。请压缩成核心方案（背景和实施例可以删掉）再查")
    spec = {"input": text, "lang": "en" if a.lang == "en" else "cn"}
    for k, v, what in (("pbd_start", a.since, "起"), ("pbd_end", a.until, "止")):
        v = day(v, what)
        if v:
            spec[k] = v
    if spec.get("pbd_start") and spec.get("pbd_end") and spec["pbd_start"] > spec["pbd_end"]:
        raise UserError("公开日的开始晚于结束，请检查")
    if a.title:
        spec["title"] = a.title.strip()[:60]
    out_dir = Path(a.out).expanduser().resolve() if a.out else (src.parent if src else Path.cwd())

    print(f"技术方案 {len(text)} 字；公开日范围："
          f"{spec.get('pbd_start', '不限')} ～ {spec.get('pbd_end', '不限')}")
    print(f"费用：每次约 {zhiyan_cost.money(PRICE[NOVELTY])}（按次计费，从 Hopkit 余额扣；服务报错、没检索到结果不扣费）")
    print("技术方案会发给 Hopkit 的专利检索服务处理。还没公开的核心技术细节，请自己权衡要不要写进去。")
    key, _ = resolve_key()
    before = zhiyan_cost.account(BASE_URL, key)
    if not zhiyan_cost.check(PRICE[NOVELTY], a.confirm, before):
        return 0
    if before and before["balance"] < PRICE[NOVELTY]:
        raise UserError("余额不够一次查新，请先到 Hopkit 控制台充值")

    print("开始查新：检索、对比要 4～6 分钟，请耐心等待，不要中断……", flush=True)
    res = call(NOVELTY, spec, key, timeout=660)
    report = res.pop("report", None) or {}
    base = safe_name(res.get("title") or text[:30])
    out_dir.mkdir(parents=True, exist_ok=True)
    files = []
    if report.get("base64"):
        p = unique(out_dir / f"{base}-查新报告.docx")
        p.write_bytes(base64.b64decode(report["base64"]))
        files.append(p)
    p = unique(out_dir / f"{base}-对比表.md")
    p.write_text(novelty_md(res, src.name if src else "对话里给的文字"), encoding="utf-8")
    files.append(p)
    p = unique(out_dir / f"{base}-查新结果.json")
    p.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    files.append(p)

    refs = res.get("references") or []
    print(f"\n查新完成：比对 {(res.get('stats') or {}).get('compared', 0)} 篇，挑出最接近的 {len(refs)} 篇。")
    for r in refs:
        fs = r.get("features") or []
        hit = sum(1 for f in fs if f.get("disclosed"))
        print(f"  {r.get('n')}. {r.get('pn') or r.get('patent_id')} {r.get('title') or ''}"
              f"{'（最接近）' if r.get('closest') else ''}：{hit}/{len(fs)} 个特征已公开")
    print("生成的文件：")
    for f in files:
        print(f"  {f}")
    report_cost(key, PRICE[NOVELTY])
    print(NOTE)
    return 0


def cmd_detail(a) -> int:
    pn = a.number.strip().replace(" ", "")
    if not PN.match(pn):
        raise UserError(f"「{a.number}」不像公开号，请写成 CN120334744A 这样（国家代码 + 号码 + 类型）")
    key, _ = resolve_key()
    before = zhiyan_cost.account(BASE_URL, key)
    print(f"查 {pn.upper()} 的著录项、权利要求和法律状态，约 {zhiyan_cost.money(PRICE[DETAIL])}（没查到不扣费）")
    if not zhiyan_cost.check(PRICE[DETAIL], a.confirm, before):
        return 0
    d = call(DETAIL, {"patent": pn}, key, timeout=120)
    out_dir = Path(a.out).expanduser().resolve() if a.out else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    p = unique(out_dir / f"专利_{safe_name(d.get('pn') or pn)}.md")
    p.write_text(detail_md(d), encoding="utf-8")
    lg = d.get("legal") or {}
    print(f"\n{d.get('pn')} {d.get('title')}")
    print(f"  申请人：{'、'.join(d.get('applicants') or []) or '—'}；公开日 {d.get('pub_date') or '—'}；"
          f"法律状态：{'、'.join(lg.get('status') or []) or '—'}；权利要求 {d.get('claim_count') or '?'} 项")
    print(f"已保存：{p}")
    report_cost(key, PRICE[DETAIL])
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="专利查新、专利详情（按次从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    n = sub.add_parser("novelty", help="专利查新，约 ¥25 / 次")
    n.add_argument("--text", help="技术方案文字")
    n.add_argument("--file", help="技术方案文件（.txt .md .docx）")
    n.add_argument("--since", help="只查这天以后公开的，如 2015-01-01")
    n.add_argument("--until", help="只查这天以前公开的，如 2025-10-01")
    n.add_argument("--title", help="报告标题，不写由服务按方案拟")
    n.add_argument("--lang", choices=["cn", "en"], default="cn", help="技术方案的语言")
    n.add_argument("--out", help="结果放哪个文件夹，默认放在方案文件旁边（给文字的放当前文件夹）")
    n.add_argument("--confirm", action="store_true", help="用户同意费用后加上")
    d = sub.add_parser("detail", help="专利详情，约 ¥1.73 / 次")
    d.add_argument("number", help="公开号，如 CN120334744A")
    d.add_argument("--out", help="结果放哪个文件夹，默认当前文件夹")
    d.add_argument("--confirm", action="store_true", help=argparse.SUPPRESS)
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "novelty": cmd_novelty, "detail": cmd_detail}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 2
    except KeyboardInterrupt:
        print("已中断。查新已经提交的话可能已扣费，请到 Hopkit 控制台「使用日志」查看。")
        return 3


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
