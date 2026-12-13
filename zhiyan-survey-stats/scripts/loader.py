"""读取问卷导出文件、识别量表选项、按列名查找列。"""
from __future__ import annotations

import difflib
import re
from pathlib import Path

import numpy as np
import pandas as pd


class UserError(Exception):
    """给用户看的错误：说明哪里不对、怎么改。"""


LIKERT_SETS = [
    ["非常不同意", "比较不同意", "一般", "比较同意", "非常同意"],
    ["非常不同意", "不同意", "一般", "同意", "非常同意"],
    ["完全不同意", "比较不同意", "一般", "比较同意", "完全同意"],
    ["完全不同意", "不同意", "不确定", "同意", "完全同意"],
    ["非常不同意", "不同意", "不确定", "同意", "非常同意"],
    ["非常不同意", "不同意", "中立", "同意", "非常同意"],
    ["完全不符合", "比较不符合", "不确定", "比较符合", "完全符合"],
    ["完全不符合", "比较不符合", "一般", "比较符合", "完全符合"],
    ["非常不符合", "比较不符合", "一般", "比较符合", "非常符合"],
    ["完全不符合", "不太符合", "不确定", "比较符合", "完全符合"],
    ["从不", "很少", "有时", "经常", "总是"],
    ["从不", "偶尔", "有时", "经常", "总是"],
    ["非常不满意", "比较不满意", "一般", "比较满意", "非常满意"],
    ["非常不满意", "不满意", "一般", "满意", "非常满意"],
    ["非常不重要", "不太重要", "一般", "比较重要", "非常重要"],
    ["非常不同意", "不同意", "有点不同意", "中立", "有点同意", "同意", "非常同意"],
    ["完全不同意", "不同意", "有点不同意", "不确定", "有点同意", "同意", "完全同意"],
    ["完全不符合", "不符合", "有点不符合", "不确定", "有点符合", "符合", "完全符合"],
]
MISSING_MARKS = {"", "(空)", "（空）", "(跳过)", "（跳过）", "-3", "-2", "N/A", "nan", "NaN", "None"}
META_HINTS = ("序号", "编号", "提交答卷时间", "开始时间", "提交时间", "所用时间", "答题时长", "来源", "来自IP", "IP", "用户ID", "昵称", "总分")


def read_table(path: Path, sheet: str | None = None) -> pd.DataFrame:
    path = Path(path)
    if not path.exists():
        raise UserError(f"找不到数据文件：{path}")
    suf = path.suffix.lower()
    if suf in (".xlsx", ".xlsm"):
        try:
            df = pd.read_excel(path, sheet_name=sheet or 0, dtype=object)
        except ValueError as e:
            names = pd.ExcelFile(path).sheet_names
            raise UserError(f"Excel 里没有工作表「{sheet}」，现有：{'、'.join(names)}") from e
    elif suf == ".csv":
        df = None
        for enc in ("utf-8-sig", "gb18030"):
            try:
                df = pd.read_csv(path, dtype=object, encoding=enc)
                break
            except UnicodeDecodeError:
                continue
        if df is None:
            raise UserError(f"{path.name} 的编码无法识别，请在 Excel 里另存为 .xlsx 再试")
    elif suf == ".xls":
        raise UserError("不支持旧版 .xls，请在 Excel 里另存为 .xlsx")
    elif suf == ".sav":
        raise UserError("不支持 SPSS 的 .sav 文件，请在 SPSS 里导出为 Excel（文件 → 导出 → Excel）")
    else:
        raise UserError(f"不支持 {suf} 文件，请用问卷平台导出的 .xlsx 或 .csv")
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")
    for c in df.columns:
        df[c] = df[c].map(lambda v: v.strip() if isinstance(v, str) else v)
    return df.reset_index(drop=True)


def code_of(i: int) -> str:
    return f"V{i + 1}"


def resolve(df: pd.DataFrame, ref, what: str = "列") -> str:
    """按「完整列名」「V 编号」「唯一包含的文字」三种方式找列。"""
    ref = str(ref).strip()
    cols = list(df.columns)
    if ref in cols:
        return ref
    m = re.fullmatch(r"[Vv](\d+)", ref)
    if m and 1 <= int(m.group(1)) <= len(cols):
        return cols[int(m.group(1)) - 1]
    hits = [c for c in cols if ref in c]
    if len(hits) == 1:
        return hits[0]
    if len(hits) > 1:
        raise UserError(f"「{ref}」同时匹配到多个{what}：{'；'.join(hits[:6])}。请写完整列名或 V 编号")
    near = difflib.get_close_matches(ref, cols, n=5, cutoff=0.3)
    tip = f"最接近的是：{'；'.join(near)}" if near else "请对照「数据概览.md」里的列名或 V 编号"
    raise UserError(f"数据里没有「{ref}」这一{what}。{tip}")


def is_missing(v) -> bool:
    if v is None:
        return True
    if isinstance(v, float) and np.isnan(v):
        return True
    return str(v).strip() in MISSING_MARKS


def clean_values(s: pd.Series) -> pd.Series:
    return s.map(lambda v: np.nan if is_missing(v) else v)


def as_number(v):
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v)
    t = str(v).strip()
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)(?:分)?", t)
    if m:
        return float(m.group(1))
    m = re.match(r"^(\d+)[\.、:：\s]", t)
    if m:
        return float(m.group(1))
    return None


def detect_levels(s: pd.Series) -> list[str] | None:
    vals = {str(v).strip() for v in clean_values(s).dropna()}
    if not vals:
        return None
    for lv in LIKERT_SETS:
        if vals <= set(lv):
            return lv
    return None


def numeric_share(s: pd.Series) -> float:
    vals = clean_values(s).dropna()
    if not len(vals):
        return 0.0
    return sum(as_number(v) is not None for v in vals) / len(vals)


def to_score(s: pd.Series, levels: list[str] | None, name: str) -> pd.Series:
    """把一列量表题转成 1..k 的分数。"""
    s = clean_values(s)
    if levels is None:
        levels = detect_levels(s)
    if levels is not None and not all(as_number(v) is not None for v in s.dropna()):
        idx = {lab: i + 1 for i, lab in enumerate(levels)}
        bad = sorted({str(v) for v in s.dropna() if str(v).strip() not in idx})
        if bad:
            raise UserError(f"「{name}」里有不认识的选项：{'、'.join(bad[:5])}。请在分析方案的 levels 里写出完整选项顺序")
        return s.map(lambda v: np.nan if pd.isna(v) else float(idx[str(v).strip()]))
    out = s.map(lambda v: np.nan if pd.isna(v) else as_number(v))
    bad = sorted({str(v) for v, o in zip(s, out) if not pd.isna(v) and o is None})
    if bad:
        raise UserError(f"「{name}」里有无法换算成分数的内容：{'、'.join(bad[:5])}。"
                        "文字选项请在分析方案的 levels 里写出从低到高的完整顺序")
    return out.astype(float)


def parse_seconds(v):
    if is_missing(v):
        return np.nan
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v)
    t = str(v).strip()
    m = re.fullmatch(r"(?:(\d+)\s*小时)?\s*(?:(\d+)\s*分(?:钟)?)?\s*(?:(\d+(?:\.\d+)?)\s*秒)?", t)
    if m and any(m.groups()):
        h, mi, se = (float(x) if x else 0.0 for x in m.groups())
        return h * 3600 + mi * 60 + se
    m = re.fullmatch(r"(\d+):(\d{1,2}):(\d{1,2})", t)
    if m:
        h, mi, se = map(float, m.groups())
        return h * 3600 + mi * 60 + se
    m = re.fullmatch(r"(\d+):(\d{1,2})", t)
    if m:
        return float(m.group(1)) * 60 + float(m.group(2))
    try:
        return float(t)
    except ValueError:
        return np.nan


def is_meta(col: str) -> bool:
    return any(h in col for h in META_HINTS) and not re.match(r"^\d+[、.．(（]", col)


def question_no(col: str) -> str | None:
    m = re.match(r"^(?:第)?(\d+)(?:题)?[、.．(（\s:：-]", col)
    return m.group(1) if m else None
