"""复盘.xlsx：按表头文字找列，本人改过的格子不覆盖；写入前备份，保留最近 10 份。"""
from __future__ import annotations

import datetime as dt
import shutil
from pathlib import Path

import zy_media as zm
from rv_table import SPEC

REVIEW_DIR = "复盘"
XLSX = "复盘.xlsx"
BAK_DIR = "备份"
SHEETS = ("作品数据", "账号每日", "周汇总", "30天计划")
HEAD_FILL = "1B5C95"
CST = dt.timezone(dt.timedelta(hours=8))

HELP = {
    "平台": "程序从文件名或表头认的；认错了改 import 时加 --platform",
    "标题": "导出表里的标题，程序按它和发布时间认同一条作品",
    "播放": "视频是播放，图文是阅读或观看，平台叫法不同",
    "完播率": "只有视频有；图文留空",
    "互动率": "（点赞 + 收藏 + 评论 + 分享）÷ 播放，程序算的",
    "选题编号": "程序按标题对上选题库和内容包；没对上的可以自己填",
    "数据截至": "这一行数据是哪天导出的；同一条作品以最新一次为准",
    "来源": "从哪个导出文件来的（原件存在 复盘/导入/）",
    "备注": "随便写；程序不动",
    "观察": "这周几条作品的共同点，写成「下周验证」，不写成因果结论",
    "本人的判断": "本人自己写：数据背后你知道的事（比如那天发得晚、蹭了热点）",
    "状态": "本人填：已发 / 推迟 / 换题",
}


def now() -> dt.datetime:
    return dt.datetime.now(CST)


def openpyxl():
    try:
        import openpyxl as ox
    except ImportError:
        raise zm.UserError("缺少 openpyxl：请用 SKILL.md 里写的 zhiyan_env.mjs run 命令运行（会自动装好）") from None
    return ox


def cols(kind: str) -> list[dict]:
    return SPEC[kind]["columns"]


def review_dir(ws: Path) -> Path:
    return ws / REVIEW_DIR


def xlsx_path(ws: Path) -> Path:
    return review_dir(ws) / XLSX


def cell_value(v):
    if isinstance(v, str):
        v = v.strip()
        return v or None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def build_xlsx(path: Path) -> None:
    ox = openpyxl()
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = ox.Workbook()
    wb.remove(wb.active)
    font, fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=HEAD_FILL)
    for kind in SHEETS:
        sh = wb.create_sheet(SPEC[kind]["sheet"])
        sh.append([c["label"] for c in cols(kind)])
        for i, c in enumerate(cols(kind), 1):
            cell = sh.cell(1, i)
            cell.font, cell.fill = font, fill
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            sh.column_dimensions[get_column_letter(i)].width = c["width"]
            if HELP.get(c["key"]):
                cell.comment = Comment(HELP[c["key"]], "说明")
        sh.row_dimensions[1].height = 30
        sh.freeze_panes = "C2" if kind == "作品数据" else "A2"
        sh.auto_filter.ref = f"A1:{get_column_letter(len(cols(kind)))}2000"
        sh.page_setup.orientation = "landscape"
        sh.page_setup.paperSize = sh.PAPERSIZE_A4
        sh.page_setup.fitToWidth, sh.page_setup.fitToHeight = 1, 0
        sh.sheet_properties.pageSetUpPr.fitToPage = True
        sh.print_title_rows = "1:1"
    sh = wb.create_sheet("说明")
    sh.column_dimensions["A"].width = 14
    sh.column_dimensions["B"].width = 90
    lines = [
        ("这份表", "是你的。可以改、加备注；程序按表头文字找列，只更新它自己算的数，不动你写的备注和判断。"),
        ("作品数据", "每条作品一行。从各平台后台「导出数据」下载表格，在 Codex 里说「导入这几个文件」。同一条作品多次导出，以最新一次为准。"),
        ("账号每日", "按天的账号数据（新增粉丝、总粉丝、主页访问），平台后台的「账号数据」导出。"),
        ("周汇总", "每周一行汇总（平台写「全部」的是所有平台加起来），后三列是复盘结论：观察写共同点、你的判断你自己写、下周试什么。"),
        ("30天计划", "下一个 30 天发什么、验证什么。选题从选题库挑，每周条数按你自己说的产能排。"),
        ("只和自己比", "程序只拿你过去 4 周的中位数做对比，不编「行业平均」。一类只有一两条的不下结论。"),
        ("不抓数据", "程序不登录平台、不抓数据，只读你自己下载的导出文件和你手填的数。"),
        ("备份", f"每次程序写入前，旧版存在「{BAK_DIR}」文件夹，保留最近 10 份。"),
    ]
    for k, v in lines:
        sh.append([k, v])
    for row in sh.iter_rows():
        row[0].font = Font(bold=True)
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(path)


class Book:
    def __init__(self, ws: Path, create: bool = True):
        self.path = xlsx_path(ws)
        if not self.path.exists():
            if not create:
                raise zm.UserError("还没有复盘表：先 import 导入一份平台导出的数据")
            self.path.parent.mkdir(parents=True, exist_ok=True)
            build_xlsx(self.path)
        ox = openpyxl()
        try:
            self.wb = ox.load_workbook(self.path)
        except PermissionError:
            raise zm.UserError(f"{self.path.name} 打不开：可能正在 Excel / WPS 里开着，关掉后重试") from None
        except Exception as e:  # noqa: BLE001
            raise zm.UserError(f"{self.path.name} 读不了（{e}）。可以从 {REVIEW_DIR}/{BAK_DIR}/ 里拿最近的备份换回来") from None
        self.idx: dict[str, dict[str, int]] = {}
        for kind in SHEETS:
            name = SPEC[kind]["sheet"]
            if name not in self.wb.sheetnames:
                raise zm.UserError(f"{self.path.name} 里没有「{name}」这张表：表名不要改；改过的请改回来")
            sh = self.wb[name]
            head = {str(c.value).strip(): c.column for c in sh[1] if c.value}
            miss = [c["label"] for c in cols(kind) if c["label"] not in head]
            if miss:
                raise zm.UserError(f"「{name}」表少了这几列：{'、'.join(miss)}。表头文字不要改（要改列名请改 assets/columns.json）")
            self.idx[kind] = {c["key"]: head[c["label"]] for c in cols(kind)}
        self.fmt = {kind: {c["key"]: c.get("format") for c in cols(kind)} for kind in SHEETS}

    def sheet(self, kind: str):
        return self.wb[SPEC[kind]["sheet"]]

    def rows(self, kind: str) -> list[dict]:
        sh, ix = self.sheet(kind), self.idx[kind]
        out = []
        for r in range(2, sh.max_row + 1):
            row = {k: cell_value(sh.cell(r, c).value) for k, c in ix.items()}
            if any(v is not None for v in row.values()):
                row["_row"] = r
                out.append(row)
        return out

    def set(self, kind: str, r: int, key: str, value) -> None:
        cell = self.sheet(kind).cell(r, self.idx[kind][key], value)
        if self.fmt[kind].get(key):
            cell.number_format = self.fmt[kind][key]

    def append(self, kind: str, row: dict) -> int:
        r = max([x["_row"] for x in self.rows(kind)] or [1]) + 1
        for k in self.idx[kind]:
            if row.get(k) is not None and row.get(k) != "":
                self.set(kind, r, k, row[k])
        return r

    def delete(self, kind: str, rows: list[int]) -> None:
        for r in sorted(rows, reverse=True):
            self.sheet(kind).delete_rows(r)

    def save(self) -> None:
        bak = self.path.parent / BAK_DIR
        bak.mkdir(exist_ok=True)
        shutil.copy2(self.path, bak / f"复盘-{now().strftime('%Y%m%d-%H%M%S')}.xlsx")
        for old in sorted(bak.glob("复盘-*.xlsx"))[:-10]:
            old.unlink(missing_ok=True)
        try:
            self.wb.save(self.path)
        except PermissionError:
            raise zm.UserError(f"{self.path.name} 写不进去：正在 Excel / WPS 里开着。关掉后重跑同一条命令") from None


# ---------------------------------------------------------------- 选题库（zhiyan-topic-bank 建的）

TB_DIR, TB_XLSX = "选题库", "选题库.xlsx"


class TopicBank:
    """只读写选题库里「编号、分类、选题、状态、优先级、平台、形式」几列，其余不碰。"""

    def __init__(self, ws: Path):
        self.path = ws / TB_DIR / TB_XLSX
        self.rows: list[dict] = []
        self.wb = None
        if not self.path.exists():
            return
        ox = openpyxl()
        try:
            self.wb = ox.load_workbook(self.path)
        except Exception:  # noqa: BLE001  选题库打不开不影响复盘，只是对不上编号
            self.wb = None
            return
        if "选题库" not in self.wb.sheetnames:
            self.wb = None
            return
        self.sh = self.wb["选题库"]
        self.ix = {str(c.value).strip(): c.column for c in self.sh[1] if c.value}
        if "编号" not in self.ix or "选题" not in self.ix:
            self.wb = None
            return
        for r in range(2, self.sh.max_row + 1):
            row = {k: str(cell_value(self.sh.cell(r, c).value) or "") for k, c in self.ix.items()}
            if row.get("编号"):
                row["_row"] = r
                self.rows.append(row)
        self.changed = False

    @property
    def ok(self) -> bool:
        return self.wb is not None

    def get(self, code: str) -> dict | None:
        return next((r for r in self.rows if r["编号"].upper() == code.upper()), None)

    def mark_published(self, code: str) -> bool:
        r = self.get(code)
        if not r or "状态" not in self.ix or r.get("状态") in ("已发", "放弃"):
            return False
        self.sh.cell(r["_row"], self.ix["状态"], "已发")
        r["状态"] = "已发"
        self.changed = True
        return True

    def save(self) -> None:
        if not self.ok or not self.changed:
            return
        bak = self.path.parent / BAK_DIR
        bak.mkdir(exist_ok=True)
        shutil.copy2(self.path, bak / f"选题库-{now().strftime('%Y%m%d-%H%M%S')}.xlsx")
        for old in sorted(bak.glob("选题库-*.xlsx"))[:-10]:
            old.unlink(missing_ok=True)
        try:
            self.wb.save(self.path)
        except PermissionError:
            raise zm.UserError("选题库.xlsx 写不进去：正在 Excel / WPS 里开着。关掉后重跑同一条命令（复盘表已经写好了）") from None
