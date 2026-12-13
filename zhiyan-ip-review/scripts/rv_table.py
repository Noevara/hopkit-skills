"""读平台后台导出的数据表：认表头、认平台、把「1.2万」「35.2%」「1分23秒」这类写法换成数。"""
from __future__ import annotations

import csv
import datetime as dt
import io
import json
import re
from pathlib import Path

import zy_media as zm

HERE = Path(__file__).resolve().parent
SPEC = json.loads((HERE.parent / "assets" / "columns.json").read_text(encoding="utf-8"))
FIELDS: dict[str, list[str]] = SPEC["字段"]
TEXT_FIELDS = {"标题", "发布时间", "日期", "形式"}
PCT_FIELDS = {"完播率"}
TIME_FIELDS = {"平均观看时长"}
NUM_FIELDS = [k for k in FIELDS if k not in TEXT_FIELDS]
WORK_NUMS = ["曝光", "播放", "完播率", "平均观看时长", "点赞", "收藏", "评论", "分享", "涨粉", "私信", "主页访问"]
DAY_NUMS = ["曝光", "播放", "涨粉", "掉粉", "净增粉丝", "总粉丝", "主页访问"]
VIDEO_PLATFORMS = {"抖音", "视频号", "B站", "快手"}


def head_key(h: str) -> str:
    """表头去掉括号里的单位、空白和符号再比，「播放量（次）」「完播率(%)」都能认。"""
    h = re.sub(r"[（(\[【][^）)\]】]*[）)\]】]", "", str(h or ""))
    return zm.canon(h)


ALIAS = {f: [head_key(a) for a in names] for f, names in FIELDS.items()}
KNOWN = {a for names in ALIAS.values() for a in names}


# ---------------------------------------------------------------- 读文件

def read_rows(path: Path) -> list[list]:
    suf = path.suffix.lower()
    if suf == ".xls":
        raise zm.UserError(f"{path.name} 是旧版 .xls：用 Excel / WPS 打开后另存为 .xlsx 再导入")
    if suf in (".xlsx", ".xlsm"):
        try:
            import openpyxl as ox
        except ImportError:
            raise zm.UserError("缺少 openpyxl：请用 SKILL.md 里写的 zhiyan_env.mjs run 命令运行（会自动装好）") from None
        try:
            wb = ox.load_workbook(path, read_only=True, data_only=True)
        except PermissionError:
            raise zm.UserError(f"{path.name} 打不开：可能正在 Excel / WPS 里开着，关掉后重试") from None
        except Exception as e:  # noqa: BLE001
            raise zm.UserError(f"{path.name} 读不了（{e}）：带密码的先去掉密码；不是 xlsx 的另存为 xlsx") from None
        best = []
        for sh in wb.worksheets:  # 有的导出第一张是说明，取认得出表头最多的那张
            rows = [list(r) for r in sh.iter_rows(values_only=True)]
            if score_header(rows)[1] > score_header(best)[1]:
                best = rows
        wb.close()
        return best
    if suf in (".csv", ".tsv", ".txt"):
        text = zm.read_text_file(path)
        try:
            dialect = csv.Sniffer().sniff(text[:4000], delimiters=",\t;")
        except csv.Error:
            dialect = csv.excel_tab if suf == ".tsv" or text.count("\t") > text.count(",") else csv.excel
        return [row for row in csv.reader(io.StringIO(text), dialect)]
    raise zm.UserError(f"{path.name}：只认 .xlsx 和 .csv（平台后台「导出数据」下载的那个文件）")


def score_header(rows: list[list]) -> tuple[int, int]:
    """前 15 行里认得出的列最多的那一行当表头：返回（行号，认出几列）。"""
    best = (0, 0)
    for i, row in enumerate(rows[:15]):
        n = sum(1 for c in row if c is not None and head_key(c) in KNOWN)
        if n > best[1]:
            best = (i, n)
    return best


def map_columns(header: list) -> dict[str, int]:
    keys = [head_key(c) for c in header]
    out = {}
    for f, aliases in ALIAS.items():
        for a in aliases:  # 别名按优先级排，排前面的先用
            if a in keys:
                out[f] = keys.index(a)
                break
    return out


def detect_platform(path: Path, header: list) -> tuple[str, str]:
    name = path.name.lower()
    for plat, feat in SPEC["平台特征"].items():
        if any(k.lower() in name for k in feat["文件名"]):
            return plat, "文件名"
    keys = {head_key(c) for c in header}
    scores = {p: sum(head_key(h) in keys for h in f["表头"]) for p, f in SPEC["平台特征"].items()}
    plat, n = max(scores.items(), key=lambda kv: kv[1])
    if n and list(scores.values()).count(n) == 1:
        return plat, "表头"
    return "", ""


# ---------------------------------------------------------------- 值

def to_num(v, field: str = "", header: str = ""):
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
        if field in PCT_FIELDS and ("%" in header or "％" in header or x > 1):
            x /= 100
        if field in TIME_FIELDS and "分" in header:
            x *= 60
        return x
    s = zm.nfkc(str(v)).strip().replace(",", "").replace(" ", "")
    s = re.sub(r"^[<>≈约~]+", "", s)
    if not s or s in ("-", "--", "—", "/", "N/A", "null", "暂无", "无"):
        return None
    if field in TIME_FIELDS:
        m = re.fullmatch(r"(?:(\d+):)?(\d+):(\d+(?:\.\d+)?)", s)
        if m:
            return int(m[1] or 0) * 3600 + int(m[2]) * 60 + float(m[3])
        m = re.fullmatch(r"(?:(\d+(?:\.\d+)?)(?:分钟|分|min|m))?(?:(\d+(?:\.\d+)?)(?:秒|s|sec))?", s, flags=re.I)
        if m and (m[1] or m[2]):
            return float(m[1] or 0) * 60 + float(m[2] or 0)
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)(万|w|W|千|k|K|亿)?(%)?", s)
    if not m:
        return None
    x = float(m[1]) * {"万": 1e4, "w": 1e4, "W": 1e4, "千": 1e3, "k": 1e3, "K": 1e3, "亿": 1e8}.get(m[2] or "", 1)
    if m[3] or (field in PCT_FIELDS and ("%" in header or x > 1)):
        x /= 100
    if field in TIME_FIELDS and "分" in header:
        x *= 60
    return x


def to_time(v) -> dt.datetime | None:
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.replace(tzinfo=None)
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)) and 30000 < v < 80000:  # Excel 日期序号
        return dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))
    s = zm.nfkc(str(v)).strip()
    m = re.match(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?", s)
    if m:
        try:
            return dt.datetime(int(m[1]), int(m[2]), int(m[3]), int(m[4] or 0), int(m[5] or 0), int(m[6] or 0))
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if m:
        try:
            return dt.datetime(int(m[1]), int(m[2]), int(m[3]))
        except ValueError:
            return None
    return None


def norm_form(v: str, platform: str, row: dict) -> str:
    s = str(v or "")
    if re.search(r"视频|video|直播", s, flags=re.I):
        return "视频"
    if re.search(r"图文|笔记|图片|normal", s, flags=re.I):
        return "图文"
    if re.search(r"文章|长文|回答", s):
        return "长文"
    if platform in VIDEO_PLATFORMS:
        return "视频"
    if platform in ("公众号", "知乎"):
        return "长文"
    if row.get("完播率") is not None or row.get("平均观看时长") is not None:
        return "视频"
    return "图文"


def engagement(r: dict):
    play = r.get("播放")
    if not play:
        return None
    acts = [r.get(k) for k in ("点赞", "收藏", "评论", "分享")]
    if all(a is None for a in acts):
        return None
    return sum(a or 0 for a in acts) / play


# ---------------------------------------------------------------- 一张表

class Table:
    def __init__(self, path: Path, platform: str | None, mapping: dict | None):
        self.path = path
        self.rows = read_rows(path)
        if not self.rows:
            raise zm.UserError(f"{path.name} 是空的")
        self.kind = ""
        if mapping:
            self._from_map(mapping)
        else:
            self.hi = score_header(self.rows)[0]
            hi = self.hi
            self.header = ["" if c is None else str(c).strip() for c in self.rows[hi]]
            self.cols = map_columns(self.header)
        self.platform, self.how = (platform, "指定") if platform else detect_platform(path, self.header)
        if mapping and mapping.get("平台"):
            self.platform, self.how = mapping["平台"], "列对照"
        if "标题" in self.cols:
            self.kind = "作品"
        elif ("日期" in self.cols or "发布时间" in self.cols) and any(k in self.cols for k in DAY_NUMS):
            self.kind = "账号每日"
        self.unknown = [h for i, h in enumerate(self.header) if h and i not in self.cols.values()]

    def _from_map(self, m: dict):
        cols = m.get("列") or {}
        if not isinstance(cols, dict) or not cols:
            raise zm.UserError("列对照里没有「列」：写成 {\"平台\": \"小红书\", \"列\": {\"标题\": \"原表头\", …}}")
        bad = [k for k in cols if k not in FIELDS]
        if bad:
            raise zm.UserError(f"列对照里的 {'、'.join(bad)} 不是能认的字段（能写：{'、'.join(FIELDS)}）")
        want = {str(v).strip() for v in cols.values()}
        hi = next((i for i, r in enumerate(self.rows[:15])
                   if want <= {str(c).strip() for c in r if c is not None}), None)
        if hi is None:
            hi, _ = max(((i, len(want & {str(c).strip() for c in r if c is not None})) for i, r in enumerate(self.rows[:15])),
                        key=lambda x: x[1])
            have = {str(c).strip() for c in self.rows[hi] if c is not None}
            raise zm.UserError(f"列对照里的这几列在 {self.path.name} 的表头里没有：{'、'.join(sorted(want - have))}（要照原表头一字不差地写）")
        self.hi = hi
        self.header = ["" if c is None else str(c).strip() for c in self.rows[hi]]
        self.cols = {k: self.header.index(str(v).strip()) for k, v in cols.items()}
        if m.get("表") in ("作品", "账号每日"):
            self.kind = m["表"]

    def records(self) -> tuple[list[dict], list[str]]:
        """返回（记录，跳过的行的原因）。"""
        out, skipped = [], []
        for n, raw in enumerate(self.rows[self.hi + 1:], self.hi + 2):
            if not any(c not in (None, "") for c in raw):
                continue
            def get(f, raw=raw):
                return raw[self.cols[f]] if f in self.cols and self.cols[f] < len(raw) else None
            r = {"平台": self.platform}
            for f in NUM_FIELDS:
                if f in self.cols:
                    r[f] = to_num(get(f), f, self.header[self.cols[f]])
            first = str(raw[0] or "").strip()
            if re.fullmatch(r"(合计|总计|汇总|平均|均值|total)\S*", first, flags=re.I):
                continue
            if self.kind == "作品":
                title = re.sub(r"\s+", " ", str(get("标题") or "")).strip()
                if not title:
                    skipped.append(f"第 {n} 行没有标题")
                    continue
                r["标题"] = title[:120]
                r["发布时间"] = to_time(get("发布时间") or get("日期"))
                r["形式"] = norm_form(get("形式"), self.platform, r)
            else:
                d = to_time(get("日期") or get("发布时间"))
                if not d:
                    skipped.append(f"第 {n} 行日期认不出（{get('日期') or get('发布时间')}）")
                    continue
                r["日期"] = d
                if r.get("净增粉丝") is None and r.get("涨粉") is not None and "掉粉" in self.cols:
                    r["净增粉丝"] = (r.get("涨粉") or 0) - (r.get("掉粉") or 0)
            out.append(r)
        return out, skipped
