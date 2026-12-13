"""表格数据：读列、按备注剔除、分组统计，并把每次计算写进「计算记录.md」以便追溯。"""

from __future__ import annotations

import datetime as dt
import math
import statistics
from dataclasses import dataclass
from pathlib import Path

from materials import read_table_rows

NOTE_HEADERS = ("备注", "说明", "注释", "note", "remark", "comment")
EXCLUDE_WORDS = ("剔除", "排除", "不计入", "不纳入", "作废", "exclude", "discard")


class DataError(Exception):
    pass


@dataclass
class Table:
    path: Path
    header: list[str]
    rows: list[list[str]]
    sheet: str

    def col(self, name: str) -> int:
        if name in self.header:
            return self.header.index(name)
        norm = lambda s: s.replace(" ", "").lower()  # noqa: E731
        for i, h in enumerate(self.header):
            if norm(h) == norm(name):
                return i
        raise DataError(f"{self.path.name} 里没有「{name}」这一列。现有列：{'、'.join(self.header)}")

    def note_cols(self) -> list[int]:
        return [i for i, h in enumerate(self.header) if any(k in h.lower() for k in NOTE_HEADERS)]


def load_table(path: Path, sheet: str | None = None) -> Table:
    if not path.exists():
        raise DataError(f"找不到数据文件：{path}")
    tables = read_table_rows(path)
    if not tables:
        raise DataError(f"{path.name} 是空的")
    if sheet:
        if sheet not in tables:
            raise DataError(f"{path.name} 里没有工作表「{sheet}」。现有：{'、'.join(tables)}")
        name = sheet
    else:
        name = next(iter(tables))
    rows = tables[name]
    width = len(rows[0])
    body = [r + [""] * (width - len(r)) for r in rows[1:]]
    return Table(path, rows[0], body, name)


def to_num(s: str) -> float | None:
    s = s.strip().replace(",", "").rstrip("%")
    if not s:
        return None
    try:
        v = float(s)
    except ValueError:
        return None
    return v if math.isfinite(v) else None


def decimals_of(values: list[str]) -> int:
    d = 0
    for s in values:
        s = s.strip()
        if "." in s and to_num(s) is not None:
            d = max(d, len(s.split(".")[1].rstrip("%")))
    return d


def split_excluded(t: Table, keep_all: bool) -> tuple[list[list[str]], list[tuple[str, str]]]:
    """返回 (保留的行, [(行标识, 剔除理由)])。备注里写了「剔除」等字样的行默认不进统计。"""
    if keep_all:
        return t.rows, []
    notes = t.note_cols()
    kept, dropped = [], []
    for r in t.rows:
        reason = next((r[i] for i in notes if any(w in r[i].lower() for w in EXCLUDE_WORDS)), None)
        if reason:
            dropped.append((r[0], reason))
        else:
            kept.append(r)
    return kept, dropped


@dataclass
class GroupStat:
    group: str
    n: int
    mean: float
    sd: float | None
    se: float | None
    median: float
    min: float
    max: float


def group_stats(t: Table, rows: list[list[str]], value: str, group: str | None) -> list[GroupStat]:
    vi = t.col(value)
    gi = t.col(group) if group else None
    buckets: dict[str, list[float]] = {}
    for r in rows:
        v = to_num(r[vi])
        if v is None:
            continue
        key = r[gi] if gi is not None else "全部"
        buckets.setdefault(key, []).append(v)
    if not buckets:
        raise DataError(f"「{value}」这一列没有可用的数值")
    out = []
    for g, vals in buckets.items():
        sd = statistics.stdev(vals) if len(vals) > 1 else None
        out.append(GroupStat(g, len(vals), statistics.fmean(vals), sd, sd / math.sqrt(len(vals)) if sd is not None else None,
                             statistics.median(vals), min(vals), max(vals)))
    return out


def fmt(v: float | None, d: int) -> str:
    return "—" if v is None else f"{v:.{d}f}"


def stats_markdown(t: Table, rel: str, value: str, group: str | None, stats: list[GroupStat],
                   dropped: list[tuple[str, str]], baseline: str | None, src_dec: int, purpose: str = "") -> str:
    d = src_dec + 2
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    head = f"## {now} · {rel} · {value}" + (f" 按「{group}」分组" if group else "") + (f"（{purpose}）" if purpose else "")
    lines = [head, "", f"- 数据：{rel}" + (f" 工作表「{t.sheet}」" if t.path.suffix.lower() in {'.xlsx', '.xlsm'} else "") + f"，共 {len(t.rows)} 行"]
    if dropped:
        lines.append(f"- 按备注剔除 {len(dropped)} 行：" + "；".join(f"{k}（{why}）" for k, why in dropped))
    else:
        lines.append("- 没有剔除任何行")
    lines.append("- 标准差为样本标准差（n−1），标准误 = 标准差 / √n")
    base = next((s for s in stats if s.group == baseline), None) if baseline else None
    if baseline and not base:
        raise DataError(f"找不到基准组「{baseline}」。现有组：{'、'.join(s.group for s in stats)}")
    cols = ["组别" if group else "范围", "n", "均值", "标准差", "标准误", "中位数", "最小值", "最大值"]
    if base:
        cols += [f"与{baseline}差值", "相对变化(%)"]
    lines += ["", "| " + " | ".join(cols) + " |", "|" + "---|" * len(cols)]
    for s in stats:
        cells = [s.group, str(s.n), fmt(s.mean, d), fmt(s.sd, d), fmt(s.se, d), fmt(s.median, d), fmt(s.min, src_dec), fmt(s.max, src_dec)]
        if base:
            diff = s.mean - base.mean
            rel_chg = diff / base.mean * 100 if base.mean else None
            cells += [fmt(diff, d), fmt(rel_chg, 2)]
        lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines) + "\n"


def append_record(out_dir: Path, block: str) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    rec = out_dir / "计算记录.md"
    if not rec.exists():
        rec.write_text("# 计算记录\n\n汇报里用到的统计数字都在这里留底，可以对照原始数据复查。\n\n", encoding="utf-8")
    with rec.open("a", encoding="utf-8") as f:
        f.write("\n" + block)
    return rec
