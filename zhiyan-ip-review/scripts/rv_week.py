"""算周数据：每条作品和本人前 4 周中位数比、分组对比、账号涨粉；生成周复盘的数据部分。"""
from __future__ import annotations

import datetime as dt
import re
import statistics
from pathlib import Path

import zy_media as zm
from rv_table import SPEC, engagement

TH = SPEC["阈值"]
MD_SPLIT = "## 观察"
SPLIT_RX = re.compile(r"^## 观察", re.M)


def split_md(text: str) -> tuple[str, str] | None:
    """按行首的「## 观察」切成（数据部分，观察及以后）；没有这一节返回 None。"""
    m = SPLIT_RX.search(text)
    return (text[:m.start()], text[m.start():]) if m else None


def parse_week(s: str | None, today: dt.date) -> tuple[str, dt.date]:
    """返回（2026-W44，那周周一）。不写时：周日算本周，其余算上一周（最近一个过完的周）。"""
    if not s:
        d = today if today.isoweekday() == 7 else today - dt.timedelta(days=7)
    else:
        s = zm.nfkc(s).strip().upper()
        m = re.fullmatch(r"(\d{4})-?W(\d{1,2})", s)
        if m:
            try:
                d = dt.date.fromisocalendar(int(m[1]), int(m[2]), 1)
            except ValueError:
                raise zm.UserError(f"没有这一周：{s}") from None
        else:
            try:
                d = dt.date.fromisoformat(s)
            except ValueError:
                raise zm.UserError(f"--week 写成 2026-W44，或这周里的任一天 2026-10-28（写的是 {s}）") from None
    y, w, _ = d.isocalendar()
    mon = dt.date.fromisocalendar(y, w, 1)
    return f"{y}-W{w:02d}", mon


def day(v) -> dt.date | None:
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def med(xs: list) -> float | None:
    xs = [x for x in xs if isinstance(x, (int, float))]
    return statistics.median(xs) if xs else None


def fi(x) -> str:
    return "—" if x is None else f"{round(x):d}"


def fp(x) -> str:
    return "—" if x is None else f"{x * 100:.1f}%"


def ratio(x, base) -> str:
    if x is None or not base:
        return "—"
    return f"×{x / base:.1f}"


def category(code: str | None, bank) -> str:
    if not code or not bank or not bank.ok:
        return ""
    r = bank.get(str(code))
    return (r or {}).get("分类", "")


class Week:
    def __init__(self, label: str, monday: dt.date, works: list[dict], days: list[dict], bank):
        self.label, self.mon = label, monday
        self.sun = monday + dt.timedelta(days=6)
        self.bank = bank
        for w in works:
            if w.get("互动率") is None:
                w["互动率"] = engagement(w)
            w["_cat"] = category(w.get("选题编号"), bank)
        base_from = monday - dt.timedelta(days=7 * TH["对比周数"])
        self.this = sorted((w for w in works if day(w.get("发布时间")) and monday <= day(w["发布时间"]) <= self.sun),
                           key=lambda w: w["发布时间"])
        self.base = [w for w in works if day(w.get("发布时间")) and base_from <= day(w["发布时间"]) < monday]
        self.prev = [w for w in self.base if day(w["发布时间"]) >= monday - dt.timedelta(days=7)]
        self.recent = self.this + self.base
        self.undated = [w for w in works if not day(w.get("发布时间"))]
        self.days = [d for d in days if day(d.get("日期")) and monday <= day(d["日期"]) <= self.sun]
        self.platforms = sorted({w["平台"] for w in self.this} | {d["平台"] for d in self.days})

    def baseline(self, w: dict) -> list[dict]:
        same = [b for b in self.base if b["平台"] == w["平台"] and b.get("形式") == w.get("形式")]
        return same if len(same) >= TH["最少条数"] else [b for b in self.base if b["平台"] == w["平台"]]

    def young(self, w: dict) -> int | None:
        p, c = day(w.get("发布时间")), day(w.get("数据截至"))
        if p and c and (c - p).days < TH["新发天数"]:
            return (c - p).days
        return None

    def account(self, plat: str) -> dict:
        ds = sorted((d for d in self.days if d["平台"] == plat), key=lambda d: d["日期"])
        net = [d.get("净增粉丝") if d.get("净增粉丝") is not None else d.get("涨粉") for d in ds]
        total = next((d.get("总粉丝") for d in reversed(ds) if d.get("总粉丝") is not None), None)
        return {"天数": len(ds), "净增": sum(x for x in net if x is not None) if any(x is not None for x in net) else None,
                "总粉丝": total, "主页访问": sum(d.get("主页访问") or 0 for d in ds) if any(d.get("主页访问") is not None for d in ds) else None}

    def summary_rows(self) -> list[dict]:
        out = []
        for plat in self.platforms + (["全部"] if len(self.platforms) > 1 else []):
            ws = [w for w in self.this if plat == "全部" or w["平台"] == plat]
            acc = self.account(plat) if plat != "全部" else {"净增": None}
            if plat == "全部":
                nets = [self.account(p)["净增"] for p in self.platforms]
                acc["净增"] = sum(n for n in nets if n is not None) if any(n is not None for n in nets) else None
            out.append({
                "周": self.label, "起止": f"{self.mon:%m-%d}～{self.sun:%m-%d}", "平台": plat, "发布条数": len(ws),
                "播放合计": sum(w.get("播放") or 0 for w in ws) if ws else None,
                "播放中位数": med([w.get("播放") for w in ws]),
                "互动率中位数": med([w.get("互动率") for w in ws]),
                "完播率中位数": med([w.get("完播率") for w in ws]),
                "作品涨粉": sum(w.get("涨粉") or 0 for w in ws) if any(w.get("涨粉") is not None for w in ws) else None,
                "账号净增": acc["净增"],
                "私信": sum(w.get("私信") or 0 for w in ws) if any(w.get("私信") is not None for w in ws) else None,
            })
        return out

    def groups(self) -> list[tuple[str, str, list[dict]]]:
        out = []
        for dim, key in (("分类", "_cat"), ("平台", "平台"), ("形式", "形式")):
            vals = sorted({w.get(key) for w in self.recent if w.get(key)})
            if len(vals) < 2:
                continue
            for v in vals:
                out.append((dim, v, [w for w in self.recent if w.get(key) == v]))
        return out

    def data_md(self) -> str:
        L = [f"# {self.label} 周复盘（{self.mon:%Y-%m-%d} ～ {self.sun:%m-%d}）", "",
             ("<!-- 「观察」这一节之前是程序算的，week 重跑会更新；「观察」「下周试什么」Codex 写、check 核对，"
              "「本人的判断」本人写。数字只能用这里和复盘.xlsx 里有的 -->"), "", "## 这周的数", ""]
        if not self.this:
            L.append("- 这周没有发布的作品（或还没导入这周的数据）")
        for s in self.summary_rows():
            bits = [f"发布 {s['发布条数']} 条"]
            if s["播放合计"] is not None:
                bits.append(f"播放 / 阅读合计 {fi(s['播放合计'])}，中位数 {fi(s['播放中位数'])}")
            if s["互动率中位数"] is not None:
                bits.append(f"互动率中位数 {fp(s['互动率中位数'])}")
            if s["完播率中位数"] is not None:
                bits.append(f"完播率中位数 {fp(s['完播率中位数'])}")
            if s["作品涨粉"] is not None:
                bits.append(f"作品带来涨粉 {fi(s['作品涨粉'])}")
            if s["账号净增"] is not None:
                bits.append(f"账号净增粉丝 {fi(s['账号净增'])}")
            if s["私信"] is not None:
                bits.append(f"私信 {fi(s['私信'])}")
            L.append(f"- {s['平台']}：" + "；".join(bits))
        if self.prev:
            pp = med([w.get("播放") for w in self.prev])
            L.append(f"- 上周：发布 {len(self.prev)} 条，播放 / 阅读中位数 {fi(pp)}")
        for plat in self.platforms:
            a = self.account(plat)
            if a["总粉丝"] is not None:
                L.append(f"- {plat} 周末总粉丝 {fi(a['总粉丝'])}（账号数据 {a['天数']} 天）")
        if self.this:
            L += ["", f"## 每条作品（和本人前 {TH['对比周数']} 周同平台的中位数比）", "",
                  "| 平台 | 标题 | 形式 | 播放 / 阅读 | 比中位数 | 互动率 | 比中位数 | 完播率 | 涨粉 | 私信 | 选题 | 说明 |",
                  "|---|---|---|---|---|---|---|---|---|---|---|---|"]
            for w in self.this:
                base = self.baseline(w)
                ok = len(base) >= TH["最少条数"]
                bp, be = med([b.get("播放") for b in base]), med([b.get("互动率") for b in base])
                note = []
                if not ok:
                    note.append(f"前 {TH['对比周数']} 周只有 {len(base)} 条，不比")
                y = self.young(w)
                if y is not None:
                    note.append(f"发布 {y} 天，数还在涨")
                code = w.get("选题编号") or ""
                L.append(f"| {w['平台']} | {w['标题'][:30]} | {w.get('形式') or ''} | {fi(w.get('播放'))} | "
                         f"{ratio(w.get('播放'), bp) if ok else '—'} | {fp(w.get('互动率'))} | {ratio(w.get('互动率'), be) if ok else '—'} | "
                         f"{fp(w.get('完播率'))} | {fi(w.get('涨粉'))} | {fi(w.get('私信'))} | "
                         f"{code}{('（' + w['_cat'] + '）') if w.get('_cat') else ''} | {'；'.join(note)} |")
            L += ["", "前 4 周同平台中位数：" + "；".join(
                f"{p} 播放 {fi(med([b.get('播放') for b in self.base if b['平台'] == p]))}、"
                f"互动率 {fp(med([b.get('互动率') for b in self.base if b['平台'] == p]))}"
                f"（{sum(b['平台'] == p for b in self.base)} 条）" for p in sorted({w['平台'] for w in self.this}))]
        gs = self.groups()
        if gs:
            L += ["", f"## 分组对比（近 {TH['对比周数'] + 1} 周，共 {len(self.recent)} 条）", "",
                  "| 按 | 组 | 条数 | 播放中位数 | 互动率中位数 | 能不能下结论 |", "|---|---|---|---|---|---|"]
            for dim, v, ws in gs:
                enough = "可以看" if len(ws) >= TH["最少条数"] else f"只有 {len(ws)} 条，不下结论"
                L.append(f"| {dim} | {v} | {len(ws)} | {fi(med([w.get('播放') for w in ws]))} | "
                         f"{fp(med([w.get('互动率') for w in ws]))} | {enough} |")
        if self.undated:
            L += ["", f"- 另有 {len(self.undated)} 条没有发布时间，没算进哪一周（在复盘.xlsx 里补上发布时间再 week）"]
        return "\n".join(L) + "\n"


TAIL = f"""{MD_SPLIT}

<!-- Codex 写：这周表现好的和差的各有什么共同点（标题、开头、形式、选题类、发布时间），写成「下周验证」，不写成因果；某组不到 {TH['最少条数']} 条的不下结论；数字只用上面和复盘.xlsx 里有的 -->

- 【待填写】

## 本人的判断

<!-- 本人写：数据背后你知道、程序不知道的事（那天发晚了、蹭了热点、标题改过……） -->

- 【待填写：本人写】

## 下周试什么

<!-- 1～3 条，每条写清楚改什么、怎么看结果；只改一两个地方，才看得出是不是它起的作用 -->

- 【待填写】
"""


def write_md(path: Path, wk: Week) -> bool:
    """写周复盘：已有的只换「## 观察」之前的数据部分。返回是否新建。"""
    data = wk.data_md()
    if path.exists():
        parts = split_md(path.read_text(encoding="utf-8"))
        path.write_text(data + "\n" + (parts[1] if parts else TAIL), encoding="utf-8")
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(data + "\n" + TAIL, encoding="utf-8")
    return True
