"""拒稿复盘：把拒稿信里的每条原因归到五类（选题价值、方法缺陷、写作表达、期刊错配、格式硬伤），
写下这次的教训和下一步，累积进个人的「拒稿复盘表」，下次投稿前提醒反复出现的老问题。

  extract  读拒稿信（和稿件，可不给），按段编号，拆出每条意见，生成 复盘.json 框架
  check    核对 复盘.json：每条都归了类、类型依据是信里的原话、教训和下一步写了
  build    生成 拒稿复盘.docx / .md，把这次记进拒稿复盘表（默认 文档/拒稿复盘表.xlsx）
  history  看拒稿复盘表里反复出现的老问题（投稿前跑一下）
"""

from __future__ import annotations

import argparse
import datetime as _dt
import json
import secrets
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import reject_core as rc  # noqa: E402
import zy_privacy as zp  # noqa: E402
from rr_read import (COMMENT_SUFFIX, MS_SUFFIX, UserError, check_suffix, is_cjk_text,  # noqa: E402
                     propose_items, read_comments, read_manuscript)

REC = "复盘.json"
REPORT = "拒稿复盘"
TABLE = "拒稿复盘表.xlsx"
DATA_SHEET = "_data"
TABLE_HEADS = ("日期", "期刊", "题目", "结果", *rc.REASONS, "主要原因", "要点", "教训", "去向", "来源")


def _cmd(*parts):
    sk = str(HERE.parent)
    tail = " ".join(f'"{p}"' for p in parts)
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/reject_review.py" {tail}'


def default_table() -> Path:
    docs = Path.home() / "Documents"
    return (docs if docs.is_dir() else Path.home()) / TABLE


def _today() -> str:
    return _dt.date.today().isoformat()


# ---------- extract ----------

def cmd_extract(a):
    cpaths = [Path(x).expanduser().resolve() for x in a.letters]
    for p in cpaths:
        check_suffix(p, COMMENT_SUFFIX, "拒稿信")
    mpath = None
    if a.manuscript:
        mpath = Path(a.manuscript).expanduser().resolve()
        check_suffix(mpath, MS_SUFFIX, "稿件")
        if mpath in cpaths:
            raise UserError("拒稿信和稿件写成了同一个文件")
    zp.require(a, [*cpaths, mpath], mode="marks")
    units, meta = read_comments(cpaths)
    rc.mark_courtesy(units)
    body = [u for u in units if u["类别"] == "正文"]
    if not body:
        raise UserError("拒稿信里没有读到内容")
    zh = is_cjk_text([u["文本"] for u in body])
    heads = propose_items(units, zh)
    munits, title = read_manuscript(mpath) if mpath else ([], "")
    out = Path(a.out).expanduser().resolve() if a.out else cpaths[0].parent / f"拒稿复盘_{cpaths[0].stem}"
    out.mkdir(parents=True, exist_ok=True)
    write_material(out, units, heads, munits, mpath)
    info = {"期刊": a.journal or meta.get("期刊", ""), "题目": meta.get("题目") or title, "日期": a.date or _today()}
    (out / ".cache").mkdir(exist_ok=True)
    cache = out / ".cache" / "letter.json"
    try:
        rid = json.loads(cache.read_text(encoding="utf-8")).get("id") or secrets.token_hex(6)
    except (OSError, ValueError):
        rid = secrets.token_hex(6)
    cache.write_text(json.dumps({"id": rid, "units": units, "heads": heads, "meta": meta, "zh": zh,
                                 "letters": [str(p) for p in cpaths], "manuscript": str(mpath or "")},
                                ensure_ascii=False), encoding="utf-8")
    rp = out / REC
    fresh = not rp.exists()
    if fresh:
        rp.write_text(json.dumps(blank(heads, info), ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"结果目录：{out}")
    print(f"拒稿信 {len(units)} 段，拆出 {len(heads)} 条：" + "、".join(h["编号"] for h in heads))
    if mpath:
        print(f"稿件：{mpath.name}，{len(munits)} 段")
    if not fresh:
        print(f"{REC} 已经存在，保留原内容没有覆盖")
    hist = load_table(Path(a.table).expanduser() if a.table else default_table())
    if hist:
        print("\n" + "\n".join(rc.reminder(hist)))
    print("\n提醒用户：处理过程中拒稿信和稿件内容会发送给你的 AI 助手所用的模型服务；未发表的稿件是否可以这样处理，请用户自己判断。")
    print(f"\n下一步：读「原文/拒稿信.md」，按 references/reject_review.md 填写 {REC}，然后运行 check：\n  {_cmd('check', out)}")


def write_material(out: Path, units: list, heads: list, munits: list, mpath: Path | None):
    d = out / "原文"
    d.mkdir(exist_ok=True)
    first = {h["意见段"][0]: h["编号"] for h in heads}
    lines = ["# 拒稿信", "", f"共 {len(units)} 段。【第 n 段｜…】是段号；「编号」是程序拆出的条目，{REC} 里每个编号都要填。",
             "「类型依据」的原文从这里逐字复制。", "", "---", ""]
    for u in units:
        if u["类别"] == "正文":
            tag = "｜".join(x for x in (u["审稿人"], f"编号 {first[u['段']]}" if u["段"] in first else "接上一条") if x)
        else:
            tag = u["类别"]
        lines += [f"【第 {u['段']} 段｜{tag}】{u['文本']}", ""]
    (d / "拒稿信.md").write_text("\n".join(lines), encoding="utf-8")
    if mpath:
        lines = [f"# 稿件（{mpath.name}）", "", "只用来理解审稿人说的是哪部分，不用逐字引用。", "", "---", ""]
        lines += [f"【第 {u['段']} 段｜{'标题' if u['标题'] else (u['章节'] or '开头')}】{u['文本']}\n" for u in munits]
        (d / "稿件.md").write_text("\n".join(lines), encoding="utf-8")


def blank(heads: list, info: dict) -> dict:
    return {**info, "拒稿类型": "", "类型依据": {"段": None, "原文": ""},
            "意见": [{"编号": h["编号"], "审稿人": h["审稿人"], "意见段": h["意见段"], "原因": "", "分量": "", "要点": "",
                    "下一版怎么改": ""} for h in heads],
            "这次的教训": [], "下一步": {"去向": "", "理由": ""}}


# ---------- check ----------

class Work:
    def __init__(self, out: str):
        self.out = Path(out).expanduser().resolve()
        cache = self.out / ".cache" / "letter.json"
        if not cache.is_file():
            raise UserError(f"{self.out} 不是拒稿复盘的结果目录。请先运行 extract：\n  {_cmd('extract', '<拒稿信文件>')}")
        d = json.loads(cache.read_text(encoding="utf-8"))
        self.units, self.heads, self.meta = d["units"], d["heads"], d["meta"]
        self.id = d.get("id") or ""
        self.letter = {u["段"]: u["文本"] for u in self.units}

    def rec(self) -> dict:
        try:
            return json.loads((self.out / REC).read_text(encoding="utf-8"))
        except FileNotFoundError:
            raise UserError(f"没有 {REC}，请先运行 extract") from None
        except ValueError as e:
            raise UserError(f"{REC} 不是合法的 JSON：{e}") from None

    def check(self) -> tuple[dict, list[str], dict[str, list[str]]]:
        rec = self.rec()
        errs, items = rc.check(rec, self.heads, self.letter)
        return rec, errs, items


def cmd_check(a):
    w = Work(a.out)
    try:
        rec = w.rec()
    except UserError as e:
        if a.json:
            print(json.dumps({"ok": False, "errors": [str(e)], "items": {}}, ensure_ascii=False))
            return
        raise
    errs, items = rc.check(rec, w.heads, w.letter)
    ok = not errs and not items
    if a.json:
        print(json.dumps({"ok": ok, "errors": errs, "items": items}, ensure_ascii=False))
        return
    if ok:
        print(f"核对通过。下一步：先把归类和下一步讲给用户听，用户同意后运行 build：\n  {_cmd('build', w.out)}")
        return
    print("核对没通过，改完再运行 check：")
    for e in errs:
        print(f"- {e}")
    for i, ps in items.items():
        for p in ps:
            print(f"- {i}：{p}")


# ---------- 复盘表 ----------

def load_table(path: Path, backup: bool = False) -> list[dict]:
    """读拒稿复盘表 xlsx 里的隐藏页；没有文件或读不出返回 []。backup：读不出时把原表另存一份（马上要覆盖它）。"""
    if not path.is_file():
        return []
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True)
        if DATA_SHEET not in wb.sheetnames:
            return []
        out = []
        for row in wb[DATA_SHEET].iter_rows(values_only=True):
            if row and isinstance(row[0], str) and row[0].startswith("{"):
                try:
                    r = rc.clean_record(json.loads(row[0]))
                except ValueError:
                    r = None
                if r:
                    out.append(r)
        return out
    except Exception as e:  # noqa: BLE001 表被别的软件改坏了：当作没有，不挡复盘
        msg = f"提醒：没读出 {path}（{type(e).__name__}），这次当作没有历史记录"
        if backup:
            import shutil
            bak = path.with_name(f"{path.stem}.读不出-{_dt.datetime.now():%Y%m%d%H%M%S}{path.suffix}")
            shutil.copy2(path, bak)
            msg += f"；原表另存为 {bak.name}"
        print(msg, file=sys.stderr)
        return []


def write_table(path: Path, history: list[dict]) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    hist = sorted(history, key=lambda h: h["日期"])
    wb = Workbook()
    ws = wb.active
    ws.title = "拒稿记录"
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1B5C95")
    wrap = Alignment(wrap_text=True, vertical="top")
    widths = (11, 22, 30, 16, *([9] * len(rc.REASONS)), 14, 50, 40, 14, 8)

    def header(sh, heads, ws_):
        sh.append(list(heads))
        for c in sh[1]:
            c.font, c.fill, c.alignment = head_font, head_fill, Alignment(vertical="center", wrap_text=True)
        for i, w in enumerate(ws_, 1):
            sh.column_dimensions[get_column_letter(i)].width = w
        sh.freeze_panes = "A2"

    header(ws, TABLE_HEADS, widths)
    for h in hist:
        ws.append([h["日期"], h["期刊"], h["题目"], rc.DECISIONS[h["拒稿类型"]]["name"],
                   *[h["原因"][r] or "" for r in rc.REASONS], "、".join(h["主要原因"]), "\n".join(h["要点"]),
                   "\n".join(h["教训"]), h["去向"], h["来源"]])
        for c in ws[ws.max_row]:
            c.alignment = wrap
    ws2 = wb.create_sheet("老问题")
    header(ws2, ("原因", "出现次数", "这类问题是什么", "最近一次", "投稿前自查"), (11, 10, 36, 30, 70))
    for o in rc.old_issues(hist):
        ws2.append([o["原因"] + ("（老问题）" if o["老问题"] else ""), f"{o['次数']} / {o['共']}", o["说明"], o["最近"],
                    "\n".join(o["自查"])])
        for c in ws2[ws2.max_row]:
            c.alignment = wrap
    ws3 = wb.create_sheet(DATA_SHEET)
    ws3["A1"] = "下面每行是一次拒稿的原始记录，程序靠它累计，请不要改。"
    for h in hist:
        ws3.append([json.dumps(h, ensure_ascii=False)])
    ws3.sheet_state = "hidden"
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


# ---------- build ----------

def cmd_build(a):
    from zy_docx import md_to_docx

    w = Work(a.out)
    rec, errs, items = w.check()
    if errs or items:
        raise UserError(f"{REC} 还没通过核对，先运行 check 按提示改：\n  {_cmd('check', w.out)}")
    rec = rc.normalize(rec, w.heads)
    rec["日期"] = rec["日期"] or _today()
    new = rc.clean_record(rc.record(rec, _today(), rid=w.id))
    table = None
    if a.history:  # 网页版：历史记录由服务器给，表写到结果目录
        try:
            raw = json.loads(Path(a.history).read_text(encoding="utf-8"))
        except (OSError, ValueError) as e:
            raise UserError(f"读不出历史记录：{e}") from None
        old = [r for r in (rc.clean_record(x) for x in raw if isinstance(raw, list)) if r] if isinstance(raw, list) else []
        hist = rc.merge(old, new)
        table = Path(a.table) if a.table else w.out / TABLE
    elif a.no_table:
        hist = [new]
    else:
        table = Path(a.table).expanduser() if a.table else default_table()
        hist = rc.merge(load_table(table, backup=True), new)
    md = rc.report_md(rec, hist)
    (w.out / f"{REPORT}.md").write_text(md, encoding="utf-8")
    md_to_docx(md, w.out / f"{REPORT}.docx")
    (w.out / ".cache" / "record.json").write_text(json.dumps(new, ensure_ascii=False), encoding="utf-8")
    paths = [w.out / f"{REPORT}.docx", w.out / f"{REPORT}.md"]
    if table:
        write_table(table, hist)
        paths.append(table)
    if a.json:
        print(json.dumps({"record": new, "history": len(hist), "lines": rc.summary_lines(rec, hist)}, ensure_ascii=False))
        return
    print("\n".join(rc.summary_lines(rec, hist)))
    print("\n已生成：\n" + "\n".join(f"  {p}" for p in paths))
    if table and not a.history:
        print(f"\n这次已记进拒稿复盘表（共 {len(hist)} 次）。下次投稿前可以运行：\n  {_cmd('history')}")


def cmd_history(a):
    table = Path(a.table).expanduser() if a.table else default_table()
    hist = load_table(table)
    if a.json:
        print(json.dumps({"table": str(table), "records": hist, "issues": rc.old_issues(hist),
                          "reminder": rc.reminder(hist)}, ensure_ascii=False))
        return
    if not hist:
        print(f"还没有拒稿复盘记录（{table}）。")
        return
    print(f"拒稿复盘表：{table}")
    for h in sorted(hist, key=lambda h: h["日期"]):
        print(f"- {h['日期']} {h['期刊'] or '（没写期刊）'}：{rc.DECISIONS[h['拒稿类型']]['name']}，"
              f"主要原因 {'、'.join(h['主要原因']) or '没写'}")
    print("\n" + "\n".join(rc.reminder(hist)))


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="reject_review.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("extract", help="读拒稿信，拆出每条意见，生成 复盘.json")
    e.add_argument("letters", nargs="+", help="拒稿信（.txt / .md / .docx），审稿意见分开存的可以写多个")
    e.add_argument("--manuscript", help="稿件（可不给）")
    e.add_argument("--journal", help="投的期刊")
    e.add_argument("--date", help="收到拒稿的日期，YYYY-MM-DD，默认今天")
    e.add_argument("--out", help="结果目录，默认在拒稿信旁边新建「拒稿复盘_文件名」")
    e.add_argument("--table", help=f"拒稿复盘表的位置，默认 {default_table()}")
    zp.add_args(e, full=False)
    c = sub.add_parser("check", help="核对 复盘.json")
    c.add_argument("out")
    c.add_argument("--json", action="store_true", help=argparse.SUPPRESS)
    b = sub.add_parser("build", help="生成拒稿复盘，记进拒稿复盘表")
    b.add_argument("out")
    b.add_argument("--table", help=f"拒稿复盘表的位置，默认 {default_table()}")
    b.add_argument("--no-table", action="store_true", help="这次不记进拒稿复盘表")
    b.add_argument("--history", help=argparse.SUPPRESS)
    b.add_argument("--json", action="store_true", help=argparse.SUPPRESS)
    h = sub.add_parser("history", help="看拒稿复盘表里反复出现的老问题")
    h.add_argument("--table", help=f"拒稿复盘表的位置，默认 {default_table()}")
    h.add_argument("--json", action="store_true", help=argparse.SUPPRESS)
    a = ap.parse_args(argv)
    try:
        {"extract": cmd_extract, "check": cmd_check, "build": cmd_build, "history": cmd_history}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        print(f"出错了：没法写入 {err.filename}。如果这个文件正在 Excel / WPS / Word 里打开，请先关掉再运行。", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
