#!/usr/bin/env python3
"""zhiyan-ip-review：复盘与计划。

子命令：
  doctor                                 检查 IP 档案、复盘表、选题库
  import 导出文件… [--platform] [--map 列对照.json] [--asof 日期]
                                         读平台后台导出的表，原件存进 复盘/导入/，写进 复盘.xlsx
  add 手填.json                          没有导出的平台、私信这类手填的数
  week [--week 2026-W44]                 算一周的数，写 复盘/周复盘/2026-W44.md 和「周汇总」表
  plan [--start 日期] [--per-week N]      建 30 天计划骨架：复盘结论、选题库里待写的选题
  check [文件]                           核对周复盘或 30 天计划；通过的写进 复盘.xlsx
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import sys
from decimal import Decimal
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import quote_check as qc  # noqa: E402
import rv_book as rb  # noqa: E402
import rv_table as rt  # noqa: E402
import rv_week as rw  # noqa: E402
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402

IMPORT_DIR = "导入"
WEEK_DIR = "周复盘"
PLAN_DIR = "30天计划"
TODO_DIR = "手填"
PICK_RX = re.compile(r"选题库\s+([A-Z]\d{2,3})")
CAUSAL = re.compile(r"因为|导致|所以|证明了?|说明了|决定了|原因是|关键在于|秘诀|一定是|肯定是|必然")
WAN = {"万": Decimal(10000), "w": Decimal(10000), "W": Decimal(10000), "千": Decimal(1000), "k": Decimal(1000), "亿": Decimal(10**8)}
WAN_RX = re.compile(r"(\d+(?:\.\d+)?)\s*(万|亿|千|[wWk](?![a-zA-Z]))")
OPT = rt.SPEC["选项"]
TH = rt.SPEC["阈值"]


class Report:
    def __init__(self):
        self.items: list[tuple[str, str, str]] = []

    def add(self, level: str, where: str, msg: str):
        self.items.append((level, where, msg))

    @property
    def bad(self) -> bool:
        return any(lv == "✗" for lv, _, _ in self.items)


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def today() -> dt.date:
    return rb.now().date()


def print_report(rep: Report) -> None:
    groups: dict[tuple[str, str], list[str]] = {}
    for lv, where, msg in rep.items:
        groups.setdefault((lv, msg), []).append(where)
    for (lv, msg), wheres in groups.items():
        if len(wheres) > 2:
            print(f"  {lv} {'、'.join(wheres)}（{len(wheres)} 处）：{msg}")
        else:
            for where in wheres:
                print(f"  {lv} {where}：{msg}")


def conclude(rep: Report) -> int:
    bad = sum(lv == "✗" for lv, _, _ in rep.items)
    warn = sum(lv == "⚠" for lv, _, _ in rep.items)
    print(f"结论：{'有 ' + str(bad) + ' 处必须改（✗）' if bad else '没有必须改的'}" + (f"，{warn} 处建议看看（⚠）" if warn else "") + "。")
    return 1 if bad else 0


def grams(s: str) -> set[str]:
    c = zm.canon(s)
    return {c[i:i + 2] for i in range(len(c) - 1)} if len(c) > 1 else {c}


def similar(a: str, b: str) -> float:
    ga, gb = grams(a), grams(b)
    if not a or not b or not ga or not gb:
        return 0.0
    return 2 * len(ga & gb) / (len(ga) + len(gb))


def parse_date(s: str | None, what: str) -> dt.date | None:
    if not s:
        return None
    t = rt.to_time(s)
    if not t:
        raise zm.UserError(f"{what}写成 2026-11-02（写的是 {s}）")
    return t.date()


# ---------------------------------------------------------------- 对上内容包和选题库

def pack_titles(ws: Path) -> list[tuple[str, str, str]]:
    """内容包：(包名, 选题编号, 用来比对的标题文字)。标题取 brief、draft 和各平台版本的第一行标题。"""
    lib = ws / zm.LIBRARY_DIR
    out = []
    for pack in sorted(p for p in lib.iterdir() if p.is_dir()) if lib.is_dir() else []:
        code = ""
        titles = []
        files = [pack / "brief.md", pack / "draft.md", *sorted((pack / "platforms").glob("*.md"))]
        for f in files:
            if not f.exists():
                continue
            txt = f.read_text(encoding="utf-8", errors="replace")
            if f.name == "brief.md":
                m = PICK_RX.search(txt)
                code = m.group(1) if m else ""
            h = next((ln.lstrip("# ").strip() for ln in txt.splitlines() if ln.startswith("# ")), "")
            if h and "待填写" not in h:
                titles.append(h)
        for t in dict.fromkeys(titles):
            out.append((pack.name, code, t))
    return out


def link_works(bk: rb.Book, ws: Path, bank: rb.TopicBank) -> tuple[list[str], list[str]]:
    """没填选题编号 / 内容包的作品，按标题对上；对上选题编号的，选题库状态改成「已发」。"""
    packs = pack_titles(ws)
    linked, published = [], []
    for r in bk.rows("作品数据"):
        title = str(r.get("标题") or "")
        if not title:
            continue
        if not r.get("内容包"):
            best = max(((similar(title, t), name, code) for name, code, t in packs), default=(0, "", ""))
            if best[0] >= 0.6:
                bk.set("作品数据", r["_row"], "内容包", best[1])
                r["内容包"] = best[1]
                if best[2] and not r.get("选题编号"):
                    bk.set("作品数据", r["_row"], "选题编号", best[2])
                    r["选题编号"] = best[2]
                linked.append(f"「{title[:16]}」→ {best[1]}")
        if not r.get("选题编号") and bank.ok:
            best = max(((similar(title, b.get("选题", "")), b["编号"]) for b in bank.rows), default=(0, ""))
            if best[0] >= 0.6:
                bk.set("作品数据", r["_row"], "选题编号", best[1])
                r["选题编号"] = best[1]
                linked.append(f"「{title[:16]}」→ 选题库 {best[1]}")
        code = str(r.get("选题编号") or "")
        if code and bank.ok and bank.mark_published(code):
            published.append(code)
    return linked, published


def print_linked(linked: list[str], published: list[str]) -> None:
    if linked:
        print(f"  · 按标题对上 {len(linked)} 条（对错了在复盘.xlsx 里改「选题编号」「内容包」）：")
        for x in linked:
            print(f"      {x}")
    if published:
        print(f"  · 选题库里改成「已发」：{'、'.join(published)}")


# ---------------------------------------------------------------- 写进表

def work_key(r: dict) -> tuple:
    d = rw.day(r.get("发布时间"))
    return (r.get("平台") or "", zm.canon(str(r.get("标题") or ""))[:30], d)


def upsert(bk: rb.Book, kind: str, recs: list[dict], asof: dt.date, source: str) -> tuple[int, int, int]:
    """返回（新加，更新，跳过的旧数据）。本人填的选题编号、内容包、备注不动。"""
    rows = bk.rows(kind)
    if kind == "作品数据":
        index = {work_key(r): r for r in rows}
        loose = {}
        for r in rows:
            loose.setdefault(work_key(r)[:2], []).append(r)
    else:
        index = {(r.get("平台"), rw.day(r.get("日期"))): r for r in rows}
    asof_dt = dt.datetime(asof.year, asof.month, asof.day)
    new = upd = old = 0
    nums = rt.WORK_NUMS if kind == "作品数据" else rt.DAY_NUMS
    for rec in recs:
        if kind == "作品数据":
            k = work_key(rec)
            hit = index.get(k)
            if hit is None and k[2] is None and len(loose.get(k[:2], [])) == 1:  # 新表没有发布时间，只按标题对
                hit = loose[k[:2]][0]
            if hit is None and k[2] is not None:  # 旧行没有发布时间
                cand = [r for r in loose.get(k[:2], []) if rw.day(r.get("发布时间")) is None]
                hit = cand[0] if len(cand) == 1 else None
        else:
            hit = index.get((rec.get("平台"), rw.day(rec.get("日期"))))
        if hit is not None:
            prev = rw.day(hit.get("数据截至"))
            if prev and prev > asof:
                old += 1
                continue
            for f in nums + (["发布时间", "形式"] if kind == "作品数据" else []):
                if rec.get(f) is not None and (f not in ("发布时间", "形式") or not hit.get(f)):
                    bk.set(kind, hit["_row"], f, rec[f])
            if kind == "作品数据":
                rr = {**hit, **{f: rec[f] for f in nums if rec.get(f) is not None}}
                bk.set(kind, hit["_row"], "互动率", rt.engagement(rr))
            bk.set(kind, hit["_row"], "数据截至", asof_dt)
            srcs = [s for s in str(hit.get("来源") or "").split("；") if s and s != source]
            bk.set(kind, hit["_row"], "来源", "；".join(srcs[-2:] + [source]))
            upd += 1
        else:
            row = {**rec, "数据截至": asof_dt, "来源": source}
            if kind == "作品数据":
                row["互动率"] = rt.engagement(rec)
            r = bk.append(kind, row)
            row["_row"] = r
            if kind == "作品数据":
                index[work_key(row)] = row
                loose.setdefault(work_key(row)[:2], []).append(row)
            else:
                index[(row.get("平台"), rw.day(row.get("日期")))] = row
            new += 1
    return new, upd, old


# ---------------------------------------------------------------- 命令

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        rb.openpyxl()
        print("  ✓ openpyxl")
    except zm.UserError as e:
        print(f"  ✗ {e}")
    try:
        ws = zm.find_workspace(a.workspace)
    except zm.UserError as e:
        print(f"  ✗ {e}")
        print("结论：先建 IP 档案（复盘要对照档案里的定位和「不写」的方向）。")
        return 2
    zm.remember_workspace(ws)
    print(f"  ✓ 工作区：{ws}")
    bank = rb.TopicBank(ws)
    print(f"  {'✓' if bank.ok else '·'} 选题库：" + (f"{len(bank.rows)} 条，待写 {sum(r.get('状态') in ('', '待写') for r in bank.rows)} 条"
                                                  if bank.ok else "没有（30 天计划里的选题就不能按编号核对，建议先用 zhiyan-topic-bank 建）"))
    print(f"  · 内容包 {len({p for p, _, _ in pack_titles(ws)})} 个（导入时按标题对上）")
    p = rb.xlsx_path(ws)
    if not p.exists():
        print(f"  · 复盘表：还没有，第一次 import 时建（{p}）")
    else:
        try:
            bk = rb.Book(ws, create=False)
        except zm.UserError as e:
            print(f"  ✗ {e}")
            return 2
        works = bk.rows("作品数据")
        print(f"  ✓ 复盘表：{p}（作品 {len(works)} 条，账号每日 {len(bk.rows('账号每日'))} 行）")
        for plat in sorted({w.get("平台") for w in works if w.get("平台")}):
            mine = [w for w in works if w.get("平台") == plat]
            pub = [d for d in (rw.day(w.get("发布时间")) for w in mine) if d]
            got = [d for d in (rw.day(w.get("数据截至")) for w in mine) if d]
            span = "" if not pub else f"，发布时间 {min(pub)}" + (f" ～ {max(pub)}" if max(pub) != min(pub) else "")
            print(f"    {plat}：{len(mine)} 条{span}" + (f"，最近数据截至 {max(got)}" if got else ""))
        weeks = sorted((rb.review_dir(ws) / WEEK_DIR).glob("*.md")) if (rb.review_dir(ws) / WEEK_DIR).is_dir() else []
        if weeks:
            print(f"  · 周复盘 {len(weeks)} 份，最近：{weeks[-1].stem}")
    print("程序只在本机读写文件，不登录平台、不联网、不调用模型、不花钱。")
    print("结论：可以用。")
    return 0


def cmd_import(a) -> int:
    ws = zm.find_workspace(a.workspace)
    asof = parse_date(a.asof, "--asof ") or today()
    mapping = None
    if a.map:
        mp = Path(a.map).expanduser()
        try:
            mapping = json.loads(zm.read_text_file(mp))
        except (OSError, ValueError) as e:
            raise zm.UserError(f"{mp.name} 读不了（{e}）：多半是少了逗号或用了中文引号") from None
    if a.platform and a.platform not in OPT["平台"]:
        raise zm.UserError(f"--platform 写这几个之一：{'、'.join(OPT['平台'])}")
    files = []
    for x in a.files:
        p = Path(x).expanduser()
        if p.is_dir():
            files += sorted(f for f in p.iterdir() if f.suffix.lower() in (".xlsx", ".csv", ".xls") and not f.name.startswith(("~$", ".")))
        elif p.exists():
            files.append(p)
        else:
            raise zm.UserError(f"找不到：{x}")
    if not files:
        raise zm.UserError("没有可导入的 .xlsx / .csv")
    tables, stuck = [], []
    for f in files:
        t = rt.Table(f, a.platform, mapping)
        if not t.kind or not t.platform:
            stuck.append(t)
        else:
            tables.append(t)
    for t in stuck:
        why = "认不出平台" if t.kind else "认不出是哪种表（找不到标题列，也不是按天的账号数据）"
        print(f"✗ {t.path.name}：{why}")
        print(f"  表头（第 {t.hi + 1} 行）：{' | '.join(h for h in t.header if h)}")
        sample = next((r for r in t.rows[t.hi + 1:] if any(c not in (None, '') for c in r)), [])
        if sample:
            print(f"  第一行数据：{' | '.join('' if c is None else str(c)[:20] for c in sample)}")
        if t.cols:
            print(f"  认出的列：{'、'.join(f'{k}={t.header[i]}' for k, i in t.cols.items())}")
    if stuck:
        print("下一步：平台认不出的加 --platform；列认不出的写一份列对照 JSON（照原表头一字不差）再导入：")
        print('  {"平台": "小红书", "表": "作品", "列": {"标题": "原表头", "发布时间": "原表头", "播放": "原表头", "点赞": "原表头"}}')
        print(f"  能写的字段：{'、'.join(rt.FIELDS)}；「表」写 作品 或 账号每日")
        if not tables:
            return 1

    bk = rb.Book(ws)
    imp = rb.review_dir(ws) / IMPORT_DIR
    imp.mkdir(parents=True, exist_ok=True)
    total = []
    for t in tables:
        recs, skipped = t.records()
        if not recs:
            print(f"✗ {t.path.name}：表头认出来了，但没有一行能用（{'；'.join(skipped[:3]) or '数据是空的'}）")
            continue
        if t.path.parent.resolve() != imp.resolve():
            dst = zm.unique(imp / f"{asof:%Y%m%d}-{t.platform}-{t.path.name}")
            shutil.copy2(t.path, dst)
            src = dst.name
        else:
            src = t.path.name
        kind = "作品数据" if t.kind == "作品" else "账号每日"
        new, upd, old = upsert(bk, kind, recs, asof, src)
        total.append((t, kind, recs, new, upd, old, skipped))
    bank = rb.TopicBank(ws)
    linked, published = link_works(bk, ws, bank)
    bk.save()
    bank.save()
    zm.remember_workspace(ws)
    for t, kind, recs, new, upd, old, skipped in total:
        got = [k for k in rt.FIELDS if k in t.cols]
        print(f"✓ {t.path.name}：{t.platform}（{t.how}认的）{kind}，{len(recs)} 行 → 新加 {new}，更新 {upd}"
              + (f"，{old} 行比表里的旧没用" if old else ""))
        print(f"  认出的列：{'、'.join(got)}")
        miss = [k for k in (["播放", "点赞", "收藏", "评论"] if kind == "作品数据" else ["涨粉"]) if k not in t.cols]
        if miss:
            print(f"  · 没有这几列：{'、'.join(miss)}（平台没导出就算了；有但叫别的名字的，用 --map 指定）")
        if t.unknown:
            print(f"  · 没用上的列：{'、'.join(t.unknown[:12])}{' …' if len(t.unknown) > 12 else ''}")
        if kind == "作品数据" and "发布时间" not in t.cols:
            print("  · 没有发布时间：这些作品算不进哪一周，在复盘.xlsx 里补上或换一份带发布时间的导出")
        for s in skipped[:3]:
            print(f"  · 跳过：{s}")
    print_linked(linked, published)
    print(f"复盘表：{bk.path}（数据截至 {asof}；原件存在 {imp}）")
    print("下一步：week 算这周的数。")
    return 1 if stuck else 0


def cmd_add(a) -> int:
    ws = zm.find_workspace(a.workspace)
    p = Path(a.file).expanduser()
    if not p.exists():
        p = rb.review_dir(ws) / TODO_DIR / a.file
    if not p.exists():
        raise zm.UserError(f"找不到：{a.file}")
    try:
        data = json.loads(zm.read_text_file(p))
    except ValueError as e:
        raise zm.UserError(f"{p.name} 不是合法的 JSON（{e}）：多半是少了逗号或用了中文引号") from None
    if isinstance(data, list):
        data = {"作品": data}
    asof = parse_date(str(data.get("数据截至") or ""), "「数据截至」") or today()
    rep = Report()
    out = {"作品数据": [], "账号每日": []}
    for kind, key in (("作品数据", "作品"), ("账号每日", "账号每日")):
        for i, x in enumerate(data.get(key) or [], 1):
            where = f"{key}第 {i} 条"
            if not isinstance(x, dict):
                rep.add("✗", where, "要写成 {\"平台\": …, …}")
                continue
            plat = str(x.get("平台") or "").strip()
            if plat not in OPT["平台"]:
                rep.add("✗", where, f"平台「{plat}」要写成：{'、'.join(OPT['平台'])}")
                continue
            r = {"平台": plat}
            bad = [k for k in x if k not in rt.FIELDS and k not in ("平台", "备注")]
            if bad:
                rep.add("⚠", where, f"{'、'.join(bad)} 不是能认的字段，没用（能写：{'、'.join(rt.FIELDS)}）")
            for f in rt.NUM_FIELDS:
                if x.get(f) not in (None, ""):
                    v = rt.to_num(x[f], f)
                    if v is None:
                        rep.add("✗", where, f"{f}「{x[f]}」不是数")
                    r[f] = v
            if kind == "作品数据":
                r["标题"] = str(x.get("标题") or "").strip()
                r["发布时间"] = rt.to_time(x.get("发布时间"))
                if not r["标题"]:
                    rep.add("✗", where, "没写标题（和平台上的标题一样，才能和导出的数据对上）")
                if x.get("发布时间") and not r["发布时间"]:
                    rep.add("✗", where, f"发布时间「{x['发布时间']}」写成 2026-10-28 20:00")
                r["形式"] = rt.norm_form(x.get("形式"), plat, r)
                if x.get("备注"):
                    r["备注"] = str(x["备注"])
            else:
                r["日期"] = rt.to_time(x.get("日期"))
                if not r["日期"]:
                    rep.add("✗", where, "日期写成 2026-10-28")
            out[kind].append(r)
    if not out["作品数据"] and not out["账号每日"] and not rep.items:
        raise zm.UserError(f"{p.name} 里没有「作品」或「账号每日」列表")
    if rep.bad:
        print_report(rep)
        print("没有写进复盘表：按上面的 ✗ 改好再 add。")
        return 1
    bk = rb.Book(ws)
    msgs = []
    for kind, recs in out.items():
        if recs:
            new, upd, old = upsert(bk, kind, recs, asof, f"手填 {p.name}")
            msgs.append(f"{kind}：新加 {new}，更新 {upd}" + (f"，{old} 条比表里的旧没用" if old else ""))
    bank = rb.TopicBank(ws)
    linked, published = link_works(bk, ws, bank)
    bk.save()
    bank.save()
    print_report(rep)
    print("✓ " + "；".join(msgs))
    print_linked(linked, published)
    return 0


def load_week(ws: Path, week: str | None) -> tuple[rb.Book, rw.Week, rb.TopicBank]:
    bk = rb.Book(ws, create=False)
    bank = rb.TopicBank(ws)
    label, mon = rw.parse_week(week, today())
    return bk, rw.Week(label, mon, bk.rows("作品数据"), bk.rows("账号每日"), bank), bank


def cmd_week(a) -> int:
    ws = zm.find_workspace(a.workspace)
    bk, wk, _ = load_week(ws, a.week)
    if not wk.this and not wk.days:
        dates = sorted(rw.day(w.get("发布时间")) for w in bk.rows("作品数据") if rw.day(w.get("发布时间")))
        hint = f"表里作品的发布时间是 {dates[0]} ～ {dates[-1]}，用 --week 指定那几周" if dates else "先 import"
        raise zm.UserError(f"{wk.label}（{wk.mon} ～ {wk.sun}）没有作品和账号数据：{hint}")
    path = rb.review_dir(ws) / WEEK_DIR / f"{wk.label}.md"
    created = rw.write_md(path, wk)
    old = {r.get("平台"): r for r in bk.rows("周汇总") if r.get("周") == wk.label}
    for s in wk.summary_rows():
        r = old.pop(s["平台"], None)
        if r:
            for k, v in s.items():
                bk.set("周汇总", r["_row"], k, v)
        else:
            bk.append("周汇总", s)
    bk.delete("周汇总", [r["_row"] for r in old.values() if not any(r.get(k) for k in ("观察", "本人的判断", "下周试什么"))])
    bk.save()
    zm.remember_workspace(ws)
    print(f"{wk.label}（{wk.mon} ～ {wk.sun}）：发布 {len(wk.this)} 条，前 {TH['对比周数']} 周 {len(wk.base)} 条用来对比")
    young = [w for w in wk.this if wk.young(w) is not None]
    if young:
        print(f"  · {len(young)} 条发布不满 {TH['新发天数']} 天就导出了，数还在涨：比较时说清楚，或者过几天重新导出再 week")
    if len(wk.base) < TH["最少条数"]:
        print(f"  · 前 {TH['对比周数']} 周只有 {len(wk.base)} 条，还不够和自己比：这周只看数，不下结论；导入更早的数据会更有用")
    if wk.undated:
        print(f"  · {len(wk.undated)} 条作品没有发布时间，没算进来")
    print(f"周复盘：{path}（{'新建' if created else '已更新数据部分，「观察」以后的没动'}）")
    print("下一步：读周复盘，写「观察」「下周试什么」，「本人的判断」问本人；写完 check。")
    return 0


def latest(d: Path) -> Path | None:
    fs = sorted(d.glob("*.md")) if d.is_dir() else []
    return fs[-1] if fs else None


def cmd_plan(a) -> int:
    ws = zm.find_workspace(a.workspace)
    start = parse_date(a.start, "--start ") or (today() + dt.timedelta(days=(7 - today().weekday()) % 7 or 7))
    end = start + dt.timedelta(days=TH["计划天数"] - 1)
    d = rb.review_dir(ws) / PLAN_DIR
    d.mkdir(parents=True, exist_ok=True)
    path = d / f"计划-{start:%Y-%m-%d}.md"
    if path.exists():
        print(f"已经有了：{path}（不覆盖）。直接改它，改完 check。")
        return 0
    bank = rb.TopicBank(ws)
    wk_md = latest(rb.review_dir(ws) / WEEK_DIR)
    tries = []
    if wk_md:
        secs = zm.sections(zm.strip_comments(wk_md.read_text(encoding="utf-8")))
        tries = [x for x in zm.bullet_items(zm.find_section(secs, "下周试什么")) if "待填写" not in x]
    todo = [r for r in bank.rows if r.get("状态") in ("", "待写")] if bank.ok else []
    order = {"高": 0, "中": 1, "低": 2}
    todo.sort(key=lambda r: (order.get(r.get("优先级", ""), 1), r["编号"]))
    per = f"{a.per_week} 条" if a.per_week else "【待填写：本人说的，比如 3 条】"
    L = [f"# 30 天计划（{start:%Y-%m-%d} ～ {end:%m-%d}）", "",
         ("<!-- Codex 和本人一起定。每周条数按本人说的产能排，宁少勿多；选题优先从选题库挑，写编号；"
          "每条写「验证什么」：接着复盘里要验证的事。check 通过后写进 复盘.xlsx 的「30天计划」表 -->"), "",
         "## 产能", "", f"- 每周：{per}", "- 平台：【待填写：主平台 / 辅平台】", "",
         "## 这个月要验证的", "",
         *([f"- {x}（来自 {wk_md.stem}）" for x in tries] or ["- 【待填写：1～3 条，从周复盘的「下周试什么」来】"]), "",
         "## 目标（本人自己的，不写进对外文案）", "", "- 【待填写：本人定；不定也可以删掉这一节】", "",
         "## 排期", "", "| 日期 | 平台 | 形式 | 选题编号 | 选题 | 验证什么 |", "|---|---|---|---|---|---|",
         "| 【待填写】 |  |  |  |  |  |", "",
         f"<!-- 选题库里待写的（优先级高的在前，共 {len(todo)} 条）："]
    for r in todo[:30]:
        L.append(f"  {r['编号']}【{r.get('分类', '')}】{r.get('选题', '')}（{r.get('平台', '')} {r.get('形式', '')} 优先级{r.get('优先级') or '—'}）")
    L.append("-->" if todo else "  选题库里没有待写的：先用 zhiyan-topic-bank 补选题 -->")
    path.write_text("\n".join(L) + "\n", encoding="utf-8")
    zm.remember_workspace(ws)
    print(f"建好了：{path}")
    print(f"  · 要验证的：{len(tries)} 条（来自 {wk_md.stem if wk_md else '—'}）；选题库待写 {len(todo)} 条（列在文末注释里）")
    if not a.per_week:
        print("  · 每周发几条没写：先问本人")
    print("下一步：和本人定产能，从选题库挑选题排进「排期」，写完 check。")
    return 0


# ---------------------------------------------------------------- check

def limit_terms(ws: Path) -> tuple[list[str], list[str]]:
    items = ck.profile_limits(zm.profile_dir(ws))
    terms = []
    for it in items:
        for t in re.split(r"[、，,；;/]|以及|和", it):
            t = re.sub(r"^(如|比如|例如)", "", t.strip().strip("「」“”\"'"))
            if len(zm.canon(t)) >= 3 and "待填写" not in t:
                terms.append(t)
    return items, terms


def wording(text: str, where: str, rep: Report, terms: list[str], promise_lv: str = "✗") -> None:
    for r, hit in zm.find_phrases(text, zm.PROMISE):
        rep.add(promise_lv, where, f"「{hit}」（{r.label}）：" + (r.fix if promise_lv == "✗" else "这是你自己的目标，不要写进对外文案"))
    for r, hit in zm.find_phrases(text, zm.ABSOLUTE):
        rep.add("⚠", where, f"「{hit}」：{r.fix}")
    m = ck.SELF_AI.search(text)
    if m:
        rep.add("✗", where, f"出现了「{m.group(0)}」")
    for t in terms:
        if zm.canon(t) in zm.canon(text):
            rep.add("✗", where, f"碰到了档案里不写的「{t}」")


def wan_found(num: str, unit: Decimal, idx) -> bool:
    """「1.6 万」：数据里有四舍五入后等于它的数（15710）就算找到。"""
    want, q = Decimal(num), Decimal(1).scaleb(-len(num.partition(".")[2]))
    for k in idx.exact:
        try:
            if (Decimal(k) / unit).quantize(q) == want:
                return True
        except ArithmeticError:
            continue
    return False


def check_week(ws: Path, path: Path, rep: Report, terms: list[str]) -> tuple[str, dict] | None:
    label = path.stem
    _, wk, _ = load_week(ws, label)
    raw = path.read_text(encoding="utf-8")
    parts = rw.split_md(raw)
    if not parts:
        rep.add("✗", path.name, f"找不到「{rw.MD_SPLIT}」这一节：不要改小标题（删掉文件重跑 week 会重建）")
        return None
    data, tail = parts
    if zm.canon(zm.strip_comments(data)) != zm.canon(zm.strip_comments(wk.data_md())):
        rep.add("⚠", "数据部分", "和复盘表算出来的不一样（改过，或者之后又导入了数据）：重跑 week 会更新，「观察」以后的不动")
    secs = zm.sections(zm.strip_comments(tail))
    obs = zm.find_section(secs, "观察") or ""
    mine = zm.find_section(secs, "本人的判断") or ""
    nxt = zm.find_section(secs, "下周试什么") or ""
    for name, body in (("观察", obs), ("下周试什么", nxt)):
        if not body.strip() or zm.placeholders(body):
            rep.add("✗", name, "还没写（有【待填写】）")
    if not mine.strip() or zm.placeholders(mine):
        rep.add("·", "本人的判断", "本人还没写：问本人这周有什么程序不知道的事；本人说不写就删掉【待填写】")
    units = [("周复盘数据", wk.data_md())]
    for w in wk.recent:
        units.append((w.get("标题", ""), " ".join(str(v) for k, v in w.items() if isinstance(v, (int, float)))
                      + " " + " ".join(f"{v * 100:.1f}" for k, v in w.items() if k in ("完播率", "互动率") and isinstance(v, float))))
    units += [("账号", " ".join(str(v) for d in wk.days for v in d.values() if isinstance(v, (int, float))))]
    idx = qc.NumberIndex(units)
    for name, body in (("观察", obs), ("下周试什么", nxt), ("本人的判断", mine)):
        if name != "本人的判断":
            for s, pct in dict.fromkeys(qc.numbers_in(WAN_RX.sub(" ", zm.nfkc(body)))):
                if not idx.find(s, pct)[0]:
                    rep.add("✗", name, f"数字「{s}{'%' if pct else ''}」在这周的数据里找不到：只用周复盘上面和复盘.xlsx 里有的数")
            for m in WAN_RX.finditer(zm.nfkc(body)):
                if not wan_found(m[1], WAN[m[2]], idx):
                    rep.add("✗", name, f"「{m[0]}」在这周的数据里找不到：只用周复盘上面和复盘.xlsx 里有的数")
            for sent in zm.sentences(body):
                m = CAUSAL.search(sent)
                if m and not re.search(r"验证|试试|看看|可能|也许|待|是不是|猜", sent):
                    rep.add("⚠", name, f"「{sent[:30]}」用了「{m.group(0)}」：一周几条数据看不出因果，写成「共同点，下周验证」")
        wording(body, name, rep, terms)
    for dim, v, ws_ in wk.groups():
        if len(ws_) < TH["最少条数"] and v and v in obs:
            for sent in zm.sentences(obs):
                if v in sent and not re.search(r"不下结论|太少|只有|再看|验证|不够", sent):
                    rep.add("⚠", "观察", f"「{v}」只有 {len(ws_)} 条，「{sent[:24]}」：条数太少，写成「再看几周」")
                    break
    items = zm.bullet_items(nxt)
    if len(items) > 3:
        rep.add("⚠", "下周试什么", f"{len(items)} 条：一周只改一两个地方，才看得出是哪个起的作用")
    for it in items:
        if zm.char_count(it) < 8:
            rep.add("⚠", "下周试什么", f"「{it}」太短：写清楚改什么、怎么看结果")
    if not wk.this:
        rep.add("⚠", label, "这周没有发布的作品：复盘只能写账号数据")
    return label, {"观察": "；".join(zm.bullet_items(obs)) or obs.strip(),
                   "本人的判断": "" if zm.placeholders(mine) else ("；".join(zm.bullet_items(mine)) or mine.strip()),
                   "下周试什么": "；".join(items) or nxt.strip()}


def parse_plan_table(body: str) -> list[dict]:
    rows, head = [], None
    for ln in body.splitlines():
        if not ln.strip().startswith("|"):
            continue
        cells = [c.strip() for c in ln.strip().strip("|").split("|")]
        if head is None:
            head = cells
            continue
        if all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
            continue
        rows.append(dict(zip(head, cells + [""] * (len(head) - len(cells)))))
    return rows


def check_plan(ws: Path, path: Path, rep: Report, terms: list[str]) -> tuple[str, list[dict]] | None:
    raw = path.read_text(encoding="utf-8")
    m = re.search(r"(\d{4}-\d{2}-\d{2})", path.stem)
    start = dt.date.fromisoformat(m.group(1)) if m else today()
    end = start + dt.timedelta(days=TH["计划天数"] - 1)
    secs = zm.sections(zm.strip_comments(raw))
    cap = zm.find_section(secs, "产能") or ""
    mm = re.search(r"每周[：:]\s*(\d+)", cap)
    if not mm:
        rep.add("✗", "产能", "「每周：N 条」没写：先问本人一周能发几条，按这个排")
    per = int(mm.group(1)) if mm else None
    goal = zm.find_section(secs, "目标")
    if goal is None:
        rep.add("·", "目标", "这一节被删了：要先问本人这个月有没有自己的目标，本人不定就保留标题、只删【待填写】")
    goal = goal or ""
    if zm.placeholders(goal):
        rep.add("·", "目标", "还是【待填写】：本人不定目标就删掉这一节的【待填写】")
    wording(goal, "目标", rep, terms, promise_lv="⚠")
    verify = zm.find_section(secs, "要验证") or ""
    if zm.placeholders(verify):
        rep.add("✗", "这个月要验证的", "还没写（有【待填写】）")
    rows = parse_plan_table(zm.find_section(secs, "排期") or "")
    rows = [r for r in rows if any(v for v in r.values())]
    if not rows or any("待填写" in "".join(r.values()) for r in rows):
        rep.add("✗", "排期", "还没排（有【待填写】或是空的）")
    bank = rb.TopicBank(ws)
    out, per_week, seen = [], {}, {}
    for i, r in enumerate(rows, 1):
        where = f"排期第 {i} 行"
        d = rt.to_time(r.get("日期", ""))
        if not d:
            rep.add("✗", where, f"日期「{r.get('日期', '')}」写成 2026-11-03")
        elif not start <= d.date() <= end:
            rep.add("✗", where, f"{d.date()} 不在这个计划的 {start} ～ {end} 里")
        else:
            y, w, _ = d.date().isocalendar()
            per_week[f"{y}-W{w:02d}"] = per_week.get(f"{y}-W{w:02d}", 0) + 1
        plat = r.get("平台", "")
        if plat and plat not in OPT["平台"]:
            rep.add("⚠", where, f"平台「{plat}」不在选项里（{'、'.join(OPT['平台'])}）")
        code = r.get("选题编号", "").upper()
        title = r.get("选题", "")
        if code:
            b = bank.get(code) if bank.ok else None
            if not bank.ok:
                rep.add("⚠", where, f"{code}：没有选题库，核对不了编号")
            elif not b:
                rep.add("✗", where, f"选题库里没有 {code}：用 zhiyan-topic-bank 的 list 看编号；新选题先 add 进选题库")
            else:
                if b.get("状态") == "放弃":
                    rep.add("⚠", where, f"{code} 在选题库里是「放弃」")
                elif b.get("状态") == "已发":
                    rep.add("⚠", where, f"{code} 已经发过了：是换个平台再发吗？是的话写进「验证什么」")
                if title and similar(title, b.get("选题", "")) < 0.3:
                    rep.add("⚠", where, f"选题「{title[:16]}」和 {code}「{b.get('选题', '')[:16]}」对不上：编号写错了？")
                title = title or b.get("选题", "")
            if code in seen:
                rep.add("⚠", where, f"{code} 和第 {seen[code]} 行重复")
            seen.setdefault(code, i)
        elif title:
            rep.add("⚠", where, "没写选题编号：新选题先用 zhiyan-topic-bank add 进选题库，以后才能对上数据")
        else:
            rep.add("✗", where, "没写选题")
        if not r.get("验证什么"):
            rep.add("⚠", where, "「验证什么」没写：这条发出去想看什么")
        wording(title + " " + r.get("验证什么", ""), where, rep, terms)
        out.append({"计划": path.stem, "周": (f"{d.date().isocalendar()[0]}-W{d.date().isocalendar()[1]:02d}" if d else ""),
                    "日期": d, "平台": plat, "形式": r.get("形式", ""), "选题编号": code, "选题": title, "验证什么": r.get("验证什么", "")})
    if per:
        for w, n in sorted(per_week.items()):
            if n > per:
                rep.add("✗", w, f"排了 {n} 条，本人说每周 {per} 条：删掉或挪到别的周")
    return path.stem, out


def cmd_check(a) -> int:
    ws = zm.find_workspace(a.workspace)
    rd = rb.review_dir(ws)
    if a.file:
        p = Path(a.file).expanduser()
        if not p.exists():
            p = next((x for x in (rd / WEEK_DIR / a.file, rd / WEEK_DIR / f"{a.file}.md", rd / PLAN_DIR / a.file) if x.exists()), p)
        if not p.exists():
            raise zm.UserError(f"找不到：{a.file}")
        files = [p]
    else:
        files = [x for x in (latest(rd / WEEK_DIR), latest(rd / PLAN_DIR)) if x]
        if not files:
            raise zm.UserError("还没有周复盘和 30 天计划：先 week 或 plan")
    items, terms = limit_terms(ws)
    worst = 0
    for f in files:
        rep = Report()
        is_plan = f.parent.name == PLAN_DIR or f.stem.startswith("计划")
        res = check_plan(ws, f, rep, terms) if is_plan else check_week(ws, f, rep, terms)
        print(f"{'30 天计划' if is_plan else '周复盘'}：{f}")
        if items:
            print(f"  档案里不写 / 不能公开：{'；'.join(items)}（字面碰到的已检查，意思相近的请本人看一眼）")
        print_report(rep)
        code = conclude(rep)
        worst = max(worst, code)
        if code == 0 and res:
            bk = rb.Book(ws, create=False)
            if is_plan:
                name, rows = res
                old = {(r.get("日期"), r.get("选题编号") or r.get("选题")): r for r in bk.rows("30天计划") if r.get("计划") == name}
                keep = {k: r.get("状态") for k, r in old.items() if r.get("状态")}
                bk.delete("30天计划", [r["_row"] for r in old.values()])
                for r in rows:
                    k = (r["日期"], r["选题编号"] or r["选题"])
                    bk.append("30天计划", {**r, "状态": keep.get(k)})
                print(f"  ✓ 写进了 复盘.xlsx 的「30天计划」（{len(rows)} 条）")
            else:
                label, conc = res
                rows = [r for r in bk.rows("周汇总") if r.get("周") == label]
                tgt = next((r for r in rows if r.get("平台") == "全部"), rows[0] if len(rows) == 1 else None)
                if tgt:
                    for k, v in conc.items():
                        if v:
                            bk.set("周汇总", tgt["_row"], k, v)
                    print("  ✓ 观察、下周试什么写进了 复盘.xlsx 的「周汇总」")
            bk.save()
    return worst


# ---------------------------------------------------------------- main

def main(argv=None) -> int:
    setup_stdout()
    ap = argparse.ArgumentParser(prog="ip_review", description="复盘与计划")
    ap.add_argument("--workspace", help="放 IP档案 的文件夹（第一次用、档案不在默认位置时写）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor")
    p = sub.add_parser("import")
    p.add_argument("files", nargs="+", help="平台后台导出的 .xlsx / .csv，或放它们的文件夹")
    p.add_argument("--platform", help="认不出平台时指定：" + "、".join(OPT["平台"]))
    p.add_argument("--map", help="列对照 JSON（认不出的表用）")
    p.add_argument("--asof", help="数据是哪天导出的，默认今天")
    p = sub.add_parser("add")
    p.add_argument("file", help="手填的 JSON")
    p = sub.add_parser("week")
    p.add_argument("--week", help="2026-W44，或这周里的任一天；不写就是最近一个过完的周")
    p = sub.add_parser("plan")
    p.add_argument("--start", help="计划从哪天开始，默认下周一")
    p.add_argument("--per-week", type=int, help="本人说的每周发几条")
    p = sub.add_parser("check")
    p.add_argument("file", nargs="?", help="周复盘或计划的 md；不写就查最近的一份周复盘和一份计划")
    for sp in sub.choices.values():
        sp.add_argument("--workspace", default=argparse.SUPPRESS)
    a = ap.parse_args(argv)
    a.workspace = getattr(a, "workspace", None)
    cmds = {"doctor": cmd_doctor, "import": cmd_import, "add": cmd_add, "week": cmd_week, "plan": cmd_plan, "check": cmd_check}
    try:
        return cmds[a.cmd](a)
    except zm.UserError as e:
        print(f"✗ {e}")
        return 2


if __name__ == "__main__":
    sys.exit(main())
