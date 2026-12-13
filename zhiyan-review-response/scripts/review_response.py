"""审稿意见处理：把审稿意见拆成一条条，逐条定类型、找稿件里要改的位置、写回应草稿，程序核对后生成处理表和回复信。

  extract  读审稿意见和稿件，按段编号，自动拆出每条意见，生成回应.json 草稿框架
  find     按关键词在稿件里找段落（也能证明「稿件里没有这个词」）
  check    核对：每段意见都有回应、引用的稿件原文逐字存在、新数据没有被编出来
  build    生成审稿意见处理表.xlsx、回复信.docx、稿件_批注版.docx、修改清单.md
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import rr_report as report  # noqa: E402
import zy_privacy as zp  # noqa: E402
from rr_check import TYPES, check_response, load_json  # noqa: E402
from rr_read import (COMMENT_SUFFIX, MS_SUFFIX, UserError, check_suffix, is_cjk_text, md5_of,  # noqa: E402
                     propose_items, read_comments, read_manuscript)

SETTINGS = "设置.json"
RESP = "回应.json"


def _cmd(*parts):
    sk = str(HERE.parent)
    tail = " ".join(f'"{p}"' for p in parts)
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/review_response.py" {tail}'


class Workspace:
    def __init__(self, out: Path):
        self.out = out
        self.cache = out / ".cache"
        path = out / SETTINGS
        if path.exists():
            d, err = load_json(path)
            if d is None:
                raise UserError(f"{path} {err}")
            self.settings = d
        else:
            self.settings = {}

    @classmethod
    def open(cls, out: str) -> "Workspace":
        p = Path(out).expanduser().resolve()
        if not (p / SETTINGS).exists():
            raise UserError(f"{p} 不是审稿回复的结果目录（里面没有 {SETTINGS}）。请先运行 extract：\n  "
                            f"{_cmd('extract', '<审稿意见文件>', '--manuscript', '<稿件>')}")
        return cls(p)

    def save(self):
        self.settings["更新时间"] = time.strftime("%Y-%m-%d %H:%M:%S")
        (self.out / SETTINGS).write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")

    def comments(self) -> tuple[list[dict], dict]:
        d = json.loads((self.cache / "comments.json").read_text(encoding="utf-8"))
        return d["units"], d["meta"]

    def manuscript(self) -> tuple[list[dict], str]:
        d = json.loads((self.cache / "manuscript.json").read_text(encoding="utf-8"))
        return d["units"], d["title"]

    @property
    def zh(self) -> bool:
        return self.settings.get("语言") == "中文"


# ---------- extract ----------

def cmd_extract(a):
    cpaths = [Path(x).expanduser().resolve() for x in a.comments]
    for p in cpaths:
        check_suffix(p, COMMENT_SUFFIX, "审稿意见")
    if not a.manuscript:
        raise UserError("请用 --manuscript 写上稿件文件（投稿用的 .docx 或 .tex）。回应要对照稿件原文，没有稿件做不了")
    mpath = Path(a.manuscript).expanduser().resolve()
    check_suffix(mpath, MS_SUFFIX, "稿件")
    if mpath in cpaths:
        raise UserError("审稿意见和稿件写成了同一个文件")
    zp.require(a, [*cpaths, mpath], mode="marks")

    cunits, meta = read_comments(cpaths)
    body = [u for u in cunits if u["类别"] == "正文"]
    if not body:
        raise UserError("审稿意见文件里没有读到意见内容")
    zh = is_cjk_text([u["文本"] for u in body])
    munits, title = read_manuscript(mpath)

    out = Path(a.out).expanduser().resolve() if a.out else mpath.parent / f"审稿回复_{mpath.stem}"
    out.mkdir(parents=True, exist_ok=True)
    ws = Workspace(out)
    s = ws.settings
    if s.get("稿件") and Path(s["稿件"]) != mpath:
        raise UserError(f"这个结果目录对应的是另一份稿件：{s['稿件']}。请用 --out 换一个结果目录")
    changed = []
    if s.get("稿件md5") and s["稿件md5"] != md5_of(mpath):
        changed.append("稿件")
    old_c = s.get("意见md5") or {}
    if old_c and any(old_c.get(str(p)) not in (None, md5_of(p)) for p in cpaths):
        changed.append("审稿意见")
    s.update({"稿件": str(mpath), "稿件格式": mpath.suffix.lower(), "稿件md5": md5_of(mpath),
              "意见文件": [str(p) for p in cpaths], "意见md5": {str(p): md5_of(p) for p in cpaths},
              "语言": "中文" if zh else "英文"})
    s.setdefault("创建时间", time.strftime("%Y-%m-%d %H:%M:%S"))
    ws.cache.mkdir(parents=True, exist_ok=True)
    (ws.cache / "comments.json").write_text(json.dumps({"units": cunits, "meta": meta}, ensure_ascii=False), encoding="utf-8")
    (ws.cache / "manuscript.json").write_text(json.dumps({"units": munits, "title": title}, ensure_ascii=False), encoding="utf-8")
    ws.save()

    items = propose_items(cunits, zh)
    write_raw(ws, cunits, munits, items, mpath)
    rp = out / RESP
    fresh = not rp.exists()
    if fresh:
        rp.write_text(json.dumps(blank_response(items, meta, title), ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"结果目录：{out}")
    if meta:
        print("稿件信息：" + "；".join(f"{k} {v}" for k, v in meta.items()))
    groups: dict[str, list[str]] = {}
    for it in items:
        groups.setdefault(it["审稿人"], []).append(it["编号"])
    print(f"审稿意见 {len(cunits)} 段，自动拆出 {len(items)} 条意见：")
    for name, ids in groups.items():
        print(f"  {name}：{len(ids)} 条（{'、'.join(ids)}）")
    if any(it["编号"].endswith("-0") for it in items):
        print("  其中「-0」是审稿人在编号条目之前写的总体评价，里面如果有具体要求也要回应；纯客套话放进「不需回应的段」")
    if not any(u["类别"] == "审稿人" for u in cunits):
        print("注意：没认出「Reviewer 1」「审稿人 1」这样的审稿人标题，全部意见算在一起。如果有几位审稿人，"
              "请在审稿意见文件里每位审稿人的意见前加一行「Reviewer 1」再重新运行 extract")
    if not any(u["标记"] for u in body):
        print("注意：意见没有编号（如 1.、R1-1、Comment 1），按段落拆成了每段一条。请读「原文/审稿意见.md」检查拆分是否合适，"
              "在回应.json 里合并或拆开")
    nh = sum(1 for u in munits if u["标题"])
    print(f"稿件：{mpath.name}，{len(munits)} 段，认出 {nh} 个章节标题" + (f"；题目：{title[:80]}" if title else ""))
    if nh == 0:
        print("注意：稿件里没认出章节标题，回复信里的修改位置只能写段落内容，请作者改完稿件后自己补节号")
    if mpath.suffix.lower() != ".docx":
        print("稿件不是 Word（.docx），不生成「稿件_批注版.docx」；其余结果照常生成")
    if changed:
        print(f"注意：{'和'.join(changed)}的内容变了，段号已重新编排。请运行 check，按提示改回应.json 里的段号")
    if not fresh:
        print(f"{RESP} 已经存在，保留原内容没有覆盖")
    print("\n提醒用户：处理过程中审稿意见和稿件内容会发送给 Codex 使用的模型服务；未发表的稿件是否可以这样处理，请用户自己判断。")
    print(f"\n下一步：读「原文/审稿意见.md」和「原文/稿件.md」，按 SKILL.md 填写 {RESP}，然后运行 check：\n  {_cmd('check', out)}")


def blank_response(items: list[dict], meta: dict, title: str) -> dict:
    return {
        "稿件信息": {"稿件编号": meta.get("稿件编号", ""), "题目": meta.get("题目") or title, "期刊": meta.get("期刊", ""),
                 "通讯作者": ""},
        "不需回应的段": [],
        "作者提供的新数据": [],
        "意见": [{"编号": it["编号"], "审稿人": it["审稿人"], "意见段": it["意见段"], "意见要点": "", "类型": "",
                "新实验或新数据": "", "修改位置": [], "依据": [], "回应思路": "", "回应草稿": "", "待作者决定": ""}
               for it in items],
    }


def write_raw(ws: Workspace, cunits, munits, items, mpath: Path):
    d = ws.out / "原文"
    d.mkdir(exist_ok=True)
    first = {it["意见段"][0]: it["编号"] for it in items}
    lines = ["# 审稿意见", "",
             f"共 {len(cunits)} 段。【第 n 段｜…】是段号和程序认出的审稿人；「建议编号」是自动拆分的结果，可以在回应.json 里调整。",
             "回应.json 的「意见段」写这里的段号；依据引用审稿意见原话时，从这里逐字复制。", "", "---", ""]
    for u in cunits:
        if u["类别"] == "正文":
            tag = "｜".join(x for x in (u["审稿人"], f"建议编号 {first[u['段']]}" if u["段"] in first else "接上一条") if x)
        else:
            tag = u["类别"]
        lines += [f"【第 {u['段']} 段｜{tag}】{u['文本']}", ""]
    (d / "审稿意见.md").write_text("\n".join(lines), encoding="utf-8")
    lines = [f"# 稿件（{mpath.name}）", "",
             f"共 {len(munits)} 段。【第 n 段｜章节】是段号和所在章节，标题段标了「标题」。",
             "回应.json 的「修改位置」「依据」里的「原文」从这里逐字复制（可以只取一段里连续的一部分），「段」写对应段号。", "", "---", ""]
    for u in munits:
        tag = "标题" if u["标题"] else (u["章节"] or "开头")
        lines += [f"【第 {u['段']} 段｜{tag}】{u['文本']}", ""]
    (d / "稿件.md").write_text("\n".join(lines), encoding="utf-8")


# ---------- find ----------

def _matcher(word: str):
    if re.search(r"[㐀-鿿]", word):
        return lambda t: word.lower() in t.lower()
    flags = 0 if any(c.isupper() for c in word) else re.I
    left = r"(?<![A-Za-z0-9])" if word[:1].isalnum() else ""
    right = r"(?![A-Za-z0-9])" if len(word) <= 3 and word[-1:].isalnum() else ""
    rx = re.compile(left + re.escape(word) + right, flags)
    return lambda t: bool(rx.search(t))


def cmd_find(a):
    ws = Workspace.open(a.out)
    if not a.words:
        raise UserError("请写关键词")
    tests = [_matcher(w) for w in a.words]
    if a.comments:
        units, _ = ws.comments()
        where = "审稿意见"
    else:
        units, _ = ws.manuscript()
        where = "稿件"
    hits = 0
    for u in units:
        if all(t(u["文本"]) for t in tests):
            tag = u.get("章节") or u.get("审稿人") or ""
            print(f"【第 {u['段']} 段" + (f"｜{tag}" if tag else "") + f"】{u['文本'][:500]}")
            hits += 1
            if hits >= 40:
                print("\n结果太多，请多加一个关键词缩小范围")
                return
    words = "」「".join(a.words)
    if not hits:
        print(f"{where}里没有同时包含「{words}」的段落（英文按整词、区分大小写写法查找）。"
              f"如果要以此作为依据（比如「稿件没有引用某篇文献」），可以写进依据的说明里")
    else:
        print(f"\n共 {hits} 段")


# ---------- check / build ----------

def run_check(ws: Workspace):
    cunits, _ = ws.comments()
    munits, _ = ws.manuscript()
    resp, err = load_json(ws.out / RESP)
    return resp, check_response(resp, err, cunits, munits, ws.zh)


def _stale(ws: Workspace) -> list[str]:
    out = []
    p = Path(ws.settings.get("稿件", ""))
    if p.exists() and md5_of(p) != ws.settings.get("稿件md5"):
        out.append(f"稿件「{p.name}」在 extract 之后改过了。回应是按改之前的稿件核对的；"
                   f"如果想按新稿件核对，重新运行 extract（回应.json 会保留），再 check 按提示改段号")
    return out


def cmd_check(a):
    ws = Workspace.open(a.out)
    for w in _stale(ws):
        print(f"提醒：{w}")
    resp, res = run_check(ws)
    if not res.filled:
        print(f"{RESP} 还没有填。请按 SKILL.md 逐条填写「类型」「意见要点」「修改位置」「依据」「回应思路」「回应草稿」，再运行 check。")
        return
    for e in res.errors:
        print(f"要改：{e}")
    for w in res.warnings:
        print(f"提醒：{w}")
    for it in res.items:
        r = res.by_id[it["编号"]]
        if r.errors or r.warnings:
            print(f"\n{it['编号']}（{it['类型'] or '未定类型'}）：" + (f"{len(r.errors)} 处要改" if r.errors else "通过"))
            for e in r.errors:
                print(f"  要改：{e}")
            for w in r.warnings:
                print(f"  提醒：{w}")
    n = len(res.items)
    bad = sum(1 for r in res.by_id.values() if r.errors)
    cnt = {t: sum(1 for it in res.items if it["类型"] == t) for t in TYPES}
    new = sum(1 for it in res.items if it["新实验或新数据"])
    dec = sum(1 for it in res.items if it["待作者决定"])
    print(f"\n核对了 {n} 条意见：{n - bad} 条通过，{bad} 条要改" + ("；另有全局问题要改" if res.errors else ""))
    print("类型：" + "、".join(f"{t} {c}" for t, c in cnt.items() if c) + (f"；要补实验或新数据 {new} 条" if new else "")
          + (f"；需要作者决定 {dec} 条" if dec else ""))
    if res.ok:
        print(f"全部通过。先把每条的类型、回应思路和「待作者决定」列给用户确认，再生成结果：\n  {_cmd('build', ws.out)}")


def cmd_build(a):
    ws = Workspace.open(a.out)
    resp, res = run_check(ws)
    if not res.filled:
        raise UserError(f"{RESP} 还没有填")
    if not res.ok:
        raise UserError(f"还有 {res.n_errors()} 处要改，先运行 check 按提示改好：\n  {_cmd('check', ws.out)}")
    cunits, meta = ws.comments()
    munits, title = ws.manuscript()
    data = report.collect(resp, res, meta, title, ws.zh)
    paths = [report.write_excel(ws.out, data), report.write_letter(ws.out, data)]
    if ws.settings.get("稿件格式") == ".docx":
        p = Path(ws.settings["稿件"])
        if not p.exists():
            print(f"提醒：找不到稿件 {p}，没有生成批注版")
        else:
            paths.append(report.write_annotated(ws.out, p, data))
    md = report.checklist_md(data, ws.settings)
    (ws.out / report.CHECKLIST).write_text(md, encoding="utf-8")
    paths.append(ws.out / report.CHECKLIST)
    for w in _stale(ws):
        print(f"提醒：{w}")
    print(md)
    print("已生成：\n" + "\n".join(f"  {p}" for p in paths))


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="review_response.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("extract", help="读审稿意见和稿件，拆出每条意见，生成回应.json")
    e.add_argument("comments", nargs="+", help="审稿意见文件（.txt / .md / .docx），几位审稿人分开存的可以写多个")
    e.add_argument("--manuscript", help="稿件（.docx / .tex / .md / .txt）")
    e.add_argument("--out", help="结果目录，默认在稿件旁边新建「审稿回复_稿件名」")
    zp.add_args(e, full=False)
    f = sub.add_parser("find", help="按关键词在稿件里找段落")
    f.add_argument("out", help="结果目录")
    f.add_argument("words", nargs="*", help="关键词，多个词表示同时包含")
    f.add_argument("--comments", action="store_true", help="在审稿意见里找")
    c = sub.add_parser("check", help="核对回应.json")
    c.add_argument("out", help="结果目录")
    b = sub.add_parser("build", help="生成处理表、回复信、批注版稿件、修改清单")
    b.add_argument("out", help="结果目录")
    a = ap.parse_args(argv)
    try:
        {"extract": cmd_extract, "find": cmd_find, "check": cmd_check, "build": cmd_build}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法写入 {err.filename}。" + ("如果这个文件正在 Excel / WPS / Word 里打开，请先关掉再运行。"
                                                 if name.endswith((".xlsx", ".docx")) else ""), file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
