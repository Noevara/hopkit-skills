"""施工图会审检查清单：读图纸清单（图号、专业、版本、出图日期、会审日期、问题数）和问题记录
（图号、专业、位置、问题描述、建议、责任人、状态、提出日、关闭日），按建筑/结构/机电/给排水/
暖通/电气/消防出会审核对清单（每个专业内置常见核对项），算问题关闭率、平均关闭天数，
按专业和责任人汇总，逐图核对问题数；查图号重复、版本倒退、专业不在枚举、责任人缺失、
关闭日早于提出日、问题记录里的图号不在图纸清单。
出会审核对清单、问题跟踪表、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("会审清单按专业内置常见核对项，图号、版本、问题数按表里的记录核对；"
            "能不能满足规范、现场能不能施工，要专业会审人逐条签。")

MAJORS = ("建筑", "结构", "机电", "给排水", "暖通", "电气", "消防")
P_STATUS = ("待处理", "处理中", "已关闭")
CLOSED = "已关闭"

# ---------- 内置核对项 ----------

CHECKLIST = {
    "建筑": [
        ("总平面定位", "总平面坐标、尺寸链与单体定位是否闭合，±0.000 标高是否统一"),
        ("标高与层高", "各层建筑标高与结构标高是否对应，层高、净高与剖面是否一致"),
        ("轴网", "轴网尺寸、轴线编号、附加轴线与结构图是否完全一致"),
        ("门窗表", "门窗编号、洞口尺寸、数量、开启方向与平面图是否逐条对应"),
        ("墙体与材料", "外墙做法、隔墙材料及燃烧性能是否满足规范，材料表是否齐全"),
        ("防火分区", "分区面积、防火墙、防火门等级、卷帘位置与平面是否一致"),
        ("疏散设计", "疏散宽度、疏散距离、楼梯数量与形式、安全出口数量是否满足"),
        ("屋面与防水", "排水坡度、天沟、落水口、防水做法、女儿墙高度是否标清"),
        ("节点详图", "楼梯、坡道、变形缝、栏杆、台阶等节点是否齐全并索引到详图"),
        ("图纸目录与说明", "图纸目录、图例、用料说明、设计依据、图签签字是否完整"),
    ],
    "结构": [
        ("荷载取值", "各层恒载、活载、风载、雪载取值是否与建筑做法和使用功能一致"),
        ("结构体系", "结构选型、抗震等级、设防烈度、场地类别是否在设计说明中写明"),
        ("配筋", "梁柱板配筋与计算书、平法标注是否一致，钢筋级别是否分区标注"),
        ("节点构造", "梁柱节点、剪力墙边缘构件、锚固长度、搭接长度是否完整"),
        ("基础设计", "基础形式、埋深、地基承载力是否与地质勘察报告对应"),
        ("变形缝", "沉降缝、伸缩缝、抗震缝的位置和宽度是否与建筑图一致"),
        ("预留洞口", "结构留洞、预埋件的位置尺寸是否与机电图冲突"),
        ("楼梯与电梯", "梯板厚度、梯梁位置、电梯井道尺寸是否与建筑图一致"),
        ("材料等级", "混凝土强度等级、钢筋级别、砌体材料是否按部位标注清楚"),
        ("说明与图集", "结构总说明、标准图集引用、施工要求是否齐全可执行"),
    ],
    "机电": [
        ("管综碰撞", "风管、水管、桥架交叉处是否碰撞，净高是否满足吊顶要求"),
        ("预留洞口", "机电穿越结构的洞口位置、尺寸、标高是否与结构图一致"),
        ("设备机房", "机房位置、面积、净高、检修通道是否满足设备安装与检修"),
        ("竖井贯通", "管井、电井、风井尺寸与各层平面是否一致并上下贯通"),
        ("综合净高", "吊顶内管线排布层次、支吊架空间、检修口位置是否留够"),
        ("支吊架", "大管径管道、大吨位设备的支吊架是否有做法和荷载说明"),
        ("专业界面", "水、暖、电各专业之间的界面划分与责任范围是否写清"),
        ("系统与平面", "系统图的管径、编号、设备与平面图是否一一对应"),
        ("设备表", "设备型号、参数、数量与图纸标注、材料表是否一致"),
        ("末端排布", "风口、灯具、喷头、烟感等末端与吊顶造型是否协调"),
    ],
    "给排水": [
        ("管径", "给水、排水、消防管径与水力计算、系统图是否一致"),
        ("管道坡度", "排水横管坡度、坡向、通气管设置是否满足规范"),
        ("立管布置", "立管编号、位置、转换层处理是否与各层平面一致"),
        ("水泵水箱", "生活水泵、水箱容积、位置、吸水方式是否满足用水量"),
        ("卫生器具", "器具数量、给排水点位、存水弯是否与建筑平面对应"),
        ("室外管网", "排水检查井、化粪池、接市政管的标高和管径是否标清"),
        ("管材保温", "管材、连接方式、防结露保温做法是否注明"),
        ("阀门附件", "阀门、水表、倒流防止器、减压阀的位置和型号是否明确"),
        ("试验验收", "水压试验、灌水试验、通球试验的要求是否写明"),
    ],
    "暖通": [
        ("风量计算", "各系统送风、排风量、换气次数是否与负荷计算一致"),
        ("风管设计", "风管尺寸、材质、保温厚度、防火阀位置是否标注"),
        ("风口选型", "风口型号、尺寸、风量与平面位置是否一一对应"),
        ("空调设备", "冷热源、空调机组、风机盘管选型与设备表是否一致"),
        ("防排烟", "防烟分区、排烟量、补风量、挡烟垂壁是否满足规范"),
        ("风井机房", "风井尺寸、机房面积、进出风通道是否满足"),
        ("水系统", "冷冻水、冷凝水管径、坡度、保温、补水定压是否标注"),
        ("控制联动", "温度控制、风机联动、消防联动逻辑是否写清"),
        ("消声减振", "消声器、减振基础、软接、隔振支吊架是否设置"),
    ],
    "电气": [
        ("配电回路", "配电箱系统图回路编号、容量、保护整定与平面图是否一致"),
        ("桥架路由", "桥架规格、路由、与水管风管的间距是否满足"),
        ("接地系统", "接地形式、接地电阻要求、等电位联结是否写清"),
        ("负荷计算", "计算负荷、需要系数、变压器容量是否与说明一致"),
        ("电缆选型", "电缆型号、截面、敷设方式、防火封堵是否标注"),
        ("照明设计", "照度标准、灯具型号、控制方式、应急照明是否满足"),
        ("防雷设计", "防雷等级、接闪带、引下线、均压环是否完整"),
        ("弱电系统", "火灾报警、综合布线、监控点位是否与平面图对应"),
        ("配电房竖井", "变配电室位置、尺寸、进出线通道、电缆沟是否满足"),
    ],
    "消防": [
        ("安全疏散", "疏散楼梯形式、疏散宽度、疏散距离、安全出口数量是否满足"),
        ("防火分隔", "防火分区面积、防火墙、防火门、防火卷帘是否与平面一致"),
        ("自动喷淋", "喷头选型、布置间距、作用面积、水流指示器、末端试水是否完整"),
        ("消火栓", "栓口压力、保护半径、数量与位置、系统分区是否满足"),
        ("火灾报警", "探测器选型与布置、手动报警、声光警报、模块是否对应"),
        ("防排烟", "排烟口位置、补风口、风机风量与联动控制是否明确"),
        ("消防水池泵房", "水池容积、泵组参数、吸水管路、稳压设施是否满足"),
        ("灭火器配置", "灭火器类型、规格、数量、摆放位置是否标注"),
        ("消防电梯", "数量、前室面积、迫降功能、排水设施是否满足"),
        ("消防电源", "双电源切换、应急照明、疏散指示、线路敷设是否满足"),
    ],
}

# ---------- 表头 ----------

DWG_ALIASES = {
    "dwg": ("图号", "图纸编号", "图纸号", "图号编号", "编号", "施工图号", "图纸代号", "图名编号"),
    "major": ("专业", "专业类别", "设计专业", "所属专业", "专业名称", "图别"),
    "ver": ("版本", "版本号", "版次", "修订", "修订号", "出图版本", "当前版本"),
    "issue_date": ("出图日期", "出图日", "出版日期", "绘制日期", "设计日期", "出图时间"),
    "review_date": ("会审日期", "会审日", "评审日期", "图纸会审日期", "会审时间", "审核日期"),
    "pcount": ("问题数", "问题数量", "提出问题数", "本图问题数", "问题条数", "会审问题数"),
}
DWG_ORDER = ["dwg", "major", "ver", "issue_date", "review_date", "pcount"]
DWG_NAME = {"dwg": "图号", "major": "专业", "ver": "版本", "issue_date": "出图日期",
            "review_date": "会审日期", "pcount": "问题数"}

ISS_ALIASES = {
    "dwg": ("图号", "图纸编号", "图纸号", "图号编号", "编号", "施工图号"),
    "major": ("专业", "专业类别", "设计专业", "所属专业", "专业名称"),
    "pos": ("位置", "部位", "位置楼层", "轴线位置", "所在部位", "楼层位置", "位置部位"),
    "desc": ("问题描述", "问题", "问题内容", "描述", "问题说明", "内容", "问题点", "意见"),
    "advice": ("建议", "修改建议", "处理建议", "解决方案", "处理意见", "整改建议", "处理措施"),
    "owner": ("责任人", "负责", "指派", "处理人", "责任人姓名", "设计人", "负责专业"),
    "status": ("状态", "处理状态", "当前状态", "进展", "处理情况"),
    "open_date": ("提出日", "提出日期", "提出时间", "发现日期", "会审提出日"),
    "close_date": ("关闭日", "关闭日期", "关闭时间", "完成日期", "解决日期", "销项日期"),
}
ISS_ORDER = ["dwg", "major", "pos", "desc", "advice", "owner", "status", "open_date", "close_date"]
ISS_NAME = {"dwg": "图号", "major": "专业", "pos": "位置", "desc": "问题描述", "advice": "建议",
            "owner": "责任人", "status": "状态", "open_date": "提出日", "close_date": "关闭日"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
NUM_RE = re.compile(r"[-+]?\d+(?:\.\d+)?")
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s　]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in aliases[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_dwg(cols):
    if "dwg" not in cols:
        return -1
    return (len(cols) + (3 if "major" in cols else 0) + (2 if "ver" in cols else 0)
            + (2 if "pcount" in cols else 0) + (1 if "review_date" in cols else 0))


def score_iss(cols):
    if "dwg" not in cols or "desc" not in cols:
        return -1
    return (len(cols) + (2 if "owner" in cols else 0) + (2 if "status" in cols else 0)
            + (1 if "close_date" in cols else 0))


def find_header(rows, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, DWG_ALIASES if scorer is score_dwg else ISS_ALIASES,
                              DWG_ORDER if scorer is score_dwg else ISS_ORDER)
        sc = scorer(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def load_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        out = []
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 日期、数字 ----------

def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                return date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
        if 20000 <= x <= 80000:
            return EXCEL_EPOCH + timedelta(days=x)
        return None
    s = str(v).strip()
    m = DATE_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def parse_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if float(v).is_integer() else None
    m = NUM_RE.search(str(v).replace(",", ""))
    if not m:
        return None
    try:
        d = Decimal(m.group(0))
    except InvalidOperation:
        return None
    return int(d) if d == d.to_integral_value() else None


def ver_key(v):
    """版本号比大小：V1.10 > V1.9，字母版 A < B < C"""
    t = str(v or "").strip()
    if not t:
        return None
    nums = re.findall(r"\d+", t)
    if nums:
        return tuple(int(x) for x in nums)
    m = re.search(r"[A-Za-z]", t)
    if m:
        return (ord(m.group(0).upper()) - 64,)
    return None


def g(x, nd=2):
    if x is None:
        return ""
    q = Decimal(x).quantize(Decimal("1." + "0" * nd), rounding=ROUND_HALF_UP)
    s = f"{q:.{nd}f}".rstrip("0").rstrip(".")
    if (not s or s == "0") and Decimal(x) != 0:      # 0.0001 这种别显示成 0
        return f"{float(Decimal(x)):g}"
    return s or "0"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- 读表 ----------

def cell(r, cols, role):
    j = cols.get(role)
    if j is None or j >= len(r):
        return None
    v = r[j]
    if isinstance(v, str):
        v = v.strip()
    return v


def parse_drawings(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        vals = {k: cell(r, cols, k) for k in DWG_ORDER}
        if all(v in (None, "") for v in vals.values()):
            continue
        out.append({
            "row": i + 1,
            "dwg": str(vals["dwg"]) if vals["dwg"] not in (None, "") else "",
            "major": str(vals["major"]) if vals["major"] not in (None, "") else "",
            "ver": str(vals["ver"]) if vals["ver"] not in (None, "") else "",
            "vkey": ver_key(vals["ver"]),
            "issue_date": parse_date(vals["issue_date"]),
            "review_date": parse_date(vals["review_date"]),
            "pcount": parse_int(vals["pcount"]),
            "issues": [],
        })
    return out


def parse_problems(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        vals = {k: cell(r, cols, k) for k in ISS_ORDER}
        if all(v in (None, "") for v in vals.values()):
            continue
        out.append({
            "row": i + 1,
            "dwg": str(vals["dwg"]) if vals["dwg"] not in (None, "") else "",
            "major": str(vals["major"]) if vals["major"] not in (None, "") else "",
            "pos": str(vals["pos"]) if vals["pos"] not in (None, "") else "",
            "desc": str(vals["desc"]) if vals["desc"] not in (None, "") else "",
            "advice": str(vals["advice"]) if vals["advice"] not in (None, "") else "",
            "owner": str(vals["owner"]) if vals["owner"] not in (None, "") else "",
            "status": str(vals["status"]) if vals["status"] not in (None, "") else "",
            "open_date": parse_date(vals["open_date"]),
            "close_date": parse_date(vals["close_date"]),
            "days": None, "exists": False, "issues": [],
        })
    return out


# ---------- 算 ----------

def analyze(drawings, problems):
    issues = []

    def add(lv, no, row, what, fix):
        issues.append({"lv": lv, "no": no, "row": row, "what": what, "fix": fix})

    seen, uniq = {}, {}
    last_ver = {}
    for d in drawings:
        if not d["dwg"]:
            add("⚠", "", d["row"], "图号空着", "补上图号，问题记录靠它对上图纸")
            continue
        if d["dwg"] in seen:
            add("✘", d["dwg"], d["row"], f"图号和第 {seen[d['dwg']]['row']} 行重复",
                "同一张图只留一条最新版；不一样就改成不同图号")
            d["issues"].append("图号重复")
            # 图纸目录里同一个图号取版本最高的那条
            if d["vkey"] and (uniq[d["dwg"]]["vkey"] is None or d["vkey"] > uniq[d["dwg"]]["vkey"]):
                uniq[d["dwg"]] = d
        else:
            seen[d["dwg"]] = d
            uniq[d["dwg"]] = d
        if d["major"] and d["major"] not in MAJORS:
            add("✘", d["dwg"], d["row"], f"专业「{d['major']}」不认识",
                f"只认 {'/'.join(MAJORS)}，改成其中一个")
            d["issues"].append("专业不认识")
        if d["vkey"] is None:
            add("⚠", d["dwg"], d["row"], "版本号空着或认不出，没法比新旧", "写 V1.0、V1.1 这种，或者写 A、B")
            d["issues"].append("版本认不出")
        else:
            prev = last_ver.get(d["dwg"])
            if prev is not None and d["vkey"] < prev[0]:
                add("✘", d["dwg"], d["row"],
                    f"版本倒退：第 {prev[1]} 行已经是 {prev[2]}，这一行写 {d['ver']}",
                    "同一图号按版本从旧到新排；旧版不该再进会审清单")
                d["issues"].append("版本倒退")
            last_ver[d["dwg"]] = (d["vkey"], d["row"], d["ver"] or "（空）")
        if d["issue_date"] and d["review_date"] and d["issue_date"] > d["review_date"]:
            add("⚠", d["dwg"], d["row"],
                f"出图日期 {fmt_d(d['issue_date'])} 晚于会审日期 {fmt_d(d['review_date'])}",
                "核对是不是把日期填反了")
            d["issues"].append("出图晚会审")

    for p in problems:
        if p["dwg"] and p["dwg"] in uniq:
            p["exists"] = True
            if p["major"] and uniq[p["dwg"]]["major"] and p["major"] != uniq[p["dwg"]]["major"]:
                add("⚠", p["dwg"], p["row"],
                    f"专业写的是「{p['major']}」，图纸清单里这张图是「{uniq[p['dwg']]['major']}」",
                    "按图纸清单的专业改，或者核对是不是写错了图号")
                p["issues"].append("专业和图号对不上")
        elif p["dwg"]:
            add("✘", p["dwg"], p["row"], f"图号「{p['dwg']}」不在图纸清单里",
                "补进图纸清单，或者把问题记录里的图号改对")
            p["issues"].append("图号对不上")
        else:
            add("⚠", "", p["row"], "问题记录没写图号", "补上图号，不然对不到哪张图")
            p["issues"].append("缺图号")
        if p["major"] and p["major"] not in MAJORS:
            add("✘", p["dwg"], p["row"], f"专业「{p['major']}」不认识",
                f"只认 {'/'.join(MAJORS)}")
            p["issues"].append("专业不认识")
        if not p["owner"]:
            add("⚠", p["dwg"], p["row"], f"没指派责任人：{p['desc'][:20] or '（没写问题）'}",
                "会审当场指派到人，没人认的问题等于没提")
            p["issues"].append("责任人缺失")
        if not p["desc"]:
            add("⚠", p["dwg"], p["row"], "问题描述空着", "写清是什么问题、在哪、应该怎么改")
            p["issues"].append("问题描述空")
        if p["status"] and p["status"] not in P_STATUS:
            add("✘", p["dwg"], p["row"], f"状态「{p['status']}」不认识",
                f"只认 {'/'.join(P_STATUS)}")
            p["issues"].append("状态不认识")
        if p["open_date"] and p["close_date"]:
            if p["close_date"] < p["open_date"]:
                add("✘", p["dwg"], p["row"],
                    f"关闭日 {fmt_d(p['close_date'])} 早于提出日 {fmt_d(p['open_date'])}",
                    "核对日期；倒挂的这条不算关闭天数，也不算已关闭")
                p["issues"].append("日期倒挂")
            else:
                p["days"] = (p["close_date"] - p["open_date"]).days
        if p["status"] == CLOSED and not p["close_date"]:
            add("⚠", p["dwg"], p["row"], "标了已关闭但没写关闭日", "补关闭日期，关闭天数要算")
            p["issues"].append("缺关闭日")
        if p["status"] and p["status"] != CLOSED and p["close_date"] and "日期倒挂" not in p["issues"]:
            add("⚠", p["dwg"], p["row"], f"写了关闭日但状态还是「{p['status']}」", "确认是不是漏改状态")
            p["issues"].append("关闭日有状态没改")
        if p["status"] == "":
            add("⚠", p["dwg"], p["row"], "状态空着", f"填 {'/'.join(P_STATUS)} 之一")
            p["issues"].append("状态空")

    # 关闭情况
    closed = [p for p in problems if p["status"] == CLOSED and "日期倒挂" not in p["issues"]]
    days_ok = [p for p in closed if p["days"] is not None]
    overall = {
        "drawings": len(drawings),
        "dwg_uniq": len(uniq),
        "problems": len(problems),
        "closed": len(closed),
        "rate": (Decimal(len(closed)) / Decimal(len(problems))).quantize(Decimal("0.001"))
        if problems else None,
        "avg_days": (Decimal(sum(p["days"] for p in days_ok)) / Decimal(len(days_ok)))
        .quantize(Decimal("0.1")) if days_ok else None,
        "open": len(problems) - len(closed),
        "st_待处理": sum(1 for p in problems if p["status"] == "待处理"),
        "st_处理中": sum(1 for p in problems if p["status"] == "处理中"),
        "st_已关闭": len(closed),
    }

    def stat(group):
        c = [p for p in group if p["status"] == CLOSED and "日期倒挂" not in p["issues"]]
        d = [p for p in c if p["days"] is not None]
        return {
            "n": len(group), "closed": len(c), "open": len(group) - len(c),
            "rate": (Decimal(len(c)) / Decimal(len(group))).quantize(Decimal("0.001")) if group else None,
            "avg_days": (Decimal(sum(p["days"] for p in d)) / Decimal(len(d))).quantize(Decimal("0.1"))
            if d else None,
        }

    by_major = []
    for m in MAJORS:
        g1 = [p for p in problems if p["major"] == m]
        by_major.append((m, stat(g1), sum(1 for d in uniq.values() if d["major"] == m)))

    owners = []
    for p in problems:
        k = p["owner"] or "（未指派）"
        if k not in owners:
            owners.append(k)
    by_owner = [(o, stat([p for p in problems if (p["owner"] or "（未指派）") == o])) for o in owners]

    by_dwg = []
    for d in uniq.values():
        actual = [p for p in problems if p["dwg"] == d["dwg"]]
        expect = d["pcount"]
        diff = (len(actual) - expect) if expect is not None else None
        by_dwg.append({"dwg": d["dwg"], "major": d["major"], "ver": d["ver"],
                       "expect": expect, "actual": len(actual), "diff": diff,
                       "closed": sum(1 for p in actual
                                     if p["status"] == CLOSED and "日期倒挂" not in p["issues"])})
        if diff:
            add("⚠", d["dwg"], d["row"],
                f"图纸清单写问题数 {expect}，问题记录里有 {len(actual)} 条（差 {diff:+d}）",
                "补记漏掉的问题，或者把清单里的问题数改对")

    counts = {"✘": 0, "⚠": 0, "·": 0}
    for p in issues:
        counts[p["lv"]] = counts.get(p["lv"], 0) + 1
    return {"drawings": drawings, "problems": problems, "uniq": uniq,
            "issues": issues, "counts": counts, "overall": overall,
            "by_major": by_major, "by_owner": by_owner, "by_dwg": by_dwg}


# ---------- Excel ----------

def styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "blue": PatternFill("solid", fgColor="DDEBF7"),
        "gray": PatternFill("solid", fgColor="F2F2F2"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center", wrap_text=True),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "bold": Font(bold=True),
        "title": Font(bold=True, size=12),
    }


def head_row(ws, r, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(r, j, h)
        c.font = st["bold"]
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]


def widths(ws, ws_widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(ws_widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def build_checklist(out, res, meta):
    from openpyxl import Workbook

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "会审核对清单"
    total_items = sum(len(v) for v in CHECKLIST.values())
    ws["A1"] = f"施工图会审核对清单（{len(CHECKLIST)} 个专业 {total_items} 条）"
    ws["A1"].font = st["title"]
    ws["A2"] = ("工程名称：________________　　会审日期：____________　　"
                "主持：__________　　记录：__________　　参会专业：____________________")
    ws.merge_cells("A2:G2")
    ws["A3"] = meta["note"]
    ws["A3"].alignment = st["wrap"]
    ws.merge_cells("A3:G3")

    head = ["序号", "专业", "涉及图号数", "核对项", "核对要点", "结论（√ / × / NA）", "备注"]
    head_row(ws, 5, head, st)
    r = 6
    n = 0
    fill = {"建筑": st["green"], "结构": st["blue"], "机电": st["gray"], "给排水": st["green"],
            "暖通": st["blue"], "电气": st["gray"], "消防": st["yellow"]}
    for major in MAJORS:
        cnt = sum(1 for d in res["uniq"].values() if d["major"] == major)
        for i, (item, point) in enumerate(CHECKLIST[major], 1):
            n += 1
            for j, v in enumerate([n, major, cnt, item, point, "", ""], 1):
                c = ws.cell(r, j, v)
                c.border = st["box"]
                c.alignment = st["center"] if j in (1, 2, 3) else st["wrap"]
                if j == 2:
                    c.fill = fill[major]
                if i == 1 and j in (2, 4):
                    c.font = st["bold"]
            r += 1
    widths(ws, [6, 9, 10, 16, 62, 18, 18])
    ws.freeze_panes = "A6"

    ws2 = wb.create_sheet("图纸目录")
    ws2["A1"] = "送审图纸目录（按图号去重，版本取清单里出现的那条）"
    ws2["A1"].font = st["title"]
    head2 = ["序号", "图号", "专业", "版本", "出图日期", "会审日期", "清单问题数", "已提问题数"]
    head_row(ws2, 3, head2, st)
    for i, d in enumerate(res["uniq"].values(), 1):
        actual = sum(1 for p in res["problems"] if p["dwg"] == d["dwg"])
        for j, v in enumerate([i, d["dwg"], d["major"], d["ver"], fmt_d(d["issue_date"]),
                               fmt_d(d["review_date"]),
                               d["pcount"] if d["pcount"] is not None else "", actual], 1):
            c = ws2.cell(i + 3, j, v)
            c.border = st["box"]
            c.alignment = st["center"]
        if d["pcount"] is not None and d["pcount"] != actual:
            ws2.cell(i + 3, 7).fill = st["yellow"]
    widths(ws2, [6, 14, 9, 9, 12, 12, 11, 11])
    wb.save(str(out))


def build_tracking(out, res, meta):
    from openpyxl import Workbook

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "问题明细"
    ws["A1"] = f"问题跟踪（共 {len(res['problems'])} 条，已关闭 {res['overall']['closed']} 条）"
    ws["A1"].font = st["title"]
    ws["A2"] = meta["note"]
    ws["A2"].alignment = st["wrap"]
    ws.merge_cells("A2:L2")
    head = ["序号", "图号", "专业", "位置", "问题描述", "建议", "责任人", "状态",
            "提出日", "关闭日", "关闭天数", "备注"]
    head_row(ws, 3, head, st)
    for i, p in enumerate(res["problems"], 1):
        row = i + 3
        vals = [i, p["dwg"], p["major"], p["pos"], p["desc"], p["advice"],
                p["owner"] or "（未指派）", p["status"], fmt_d(p["open_date"]),
                fmt_d(p["close_date"]), p["days"] if p["days"] is not None else "",
                "；".join(p["issues"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            c.border = st["box"]
            c.alignment = st["wrap"] if j in (4, 5, 6, 12) else st["center"]
        if p["status"] == CLOSED and "日期倒挂" not in p["issues"]:
            ws.cell(row, 8).fill = st["green"]
        elif p["status"] == "处理中":
            ws.cell(row, 8).fill = st["blue"]
        else:
            ws.cell(row, 8).fill = st["yellow"]
        if any(k in " ".join(p["issues"]) for k in ("图号对不上", "专业不认识", "日期倒挂", "状态不认识")):
            ws.cell(row, 12).fill = st["red"]
        elif p["issues"]:
            ws.cell(row, 12).fill = st["yellow"]
    widths(ws, [6, 14, 9, 14, 40, 30, 10, 9, 12, 12, 9, 22])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("按图号核对")
    ws2["A1"] = "逐图核对：图纸清单写的问题数和问题记录里的条数对不对得上"
    ws2["A1"].font = st["title"]
    head2 = ["序号", "图号", "专业", "版本", "清单问题数", "记录问题数", "差额", "已关闭", "判定"]
    head_row(ws2, 3, head2, st)
    for i, d in enumerate(res["by_dwg"], 1):
        row = i + 3
        judge = "对得上" if d["diff"] == 0 else (
            "没写问题数" if d["expect"] is None else ("记录多了" if d["diff"] > 0 else "记录少了"))
        vals = [i, d["dwg"], d["major"], d["ver"],
                d["expect"] if d["expect"] is not None else "", d["actual"],
                d["diff"] if d["diff"] is not None else "", d["closed"], judge]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(row, j, v)
            c.border = st["box"]
            c.alignment = st["center"] if j != 9 else st["wrap"]
        if d["diff"]:
            ws2.cell(row, 7).fill = st["yellow"]
            ws2.cell(row, 9).fill = st["yellow"]
        else:
            ws2.cell(row, 9).fill = st["green"]
    widths(ws2, [6, 14, 9, 9, 11, 11, 8, 9, 12])
    wb.save(str(out))


def build_summary(out, res, meta):
    from openpyxl import Workbook

    st = styles()
    o = res["overall"]
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = "施工图会审总览"
    ws["A1"].font = st["title"]
    ws["A2"] = meta["note"]
    ws["A2"].alignment = st["wrap"]
    ws.merge_cells("A2:D2")
    rows = [
        ("送审图号（去重）", o["dwg_uniq"], "图纸清单里有几条记录就按图号去重算"),
        ("图纸清单记录数", o["drawings"], "含同一图号的不同版本"),
        ("问题总数", o["problems"], "问题记录里的条数"),
        ("已关闭", o["closed"], "状态为「已关闭」且日期没倒挂"),
        ("未关闭", o["open"], "待处理 + 处理中"),
        ("关闭率", float(o["rate"]) if o["rate"] is not None else "", "已关闭 ÷ 问题总数，百分比格式"),
        ("平均关闭天数", float(o["avg_days"]) if o["avg_days"] is not None else "",
         "只算已关闭且关闭日不早于提出日的"),
        ("待处理", o["st_待处理"], "还没人动"),
        ("处理中", o["st_处理中"], "改图中"),
        ("已关闭（条数）", o["st_已关闭"], "同上"),
    ]
    head_row(ws, 4, ["项目", "数值", "口径"], st)
    for i, (k, v, note) in enumerate(rows, 5):
        for j, val in enumerate([k, v, note], 1):
            c = ws.cell(i, j, val)
            c.border = st["box"]
            c.alignment = st["center"] if j == 2 else st["wrap"]
        if k == "关闭率":
            ws.cell(i, 2).number_format = "0.0%"
    widths(ws, [20, 12, 46])

    ws2 = wb.create_sheet("按专业")
    ws2["A1"] = "按专业汇总"
    ws2["A1"].font = st["title"]
    head = ["专业", "图号数", "问题数", "已关闭", "未关闭", "关闭率", "平均关闭天数"]
    head_row(ws2, 3, head, st)
    for i, (m, s, nd) in enumerate(res["by_major"], 4):
        vals = [m, nd, s["n"], s["closed"], s["open"],
                float(s["rate"]) if s["rate"] is not None else "",
                float(s["avg_days"]) if s["avg_days"] is not None else ""]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            c.border = st["box"]
            c.alignment = st["center"]
        ws2.cell(i, 6).number_format = "0.0%"
        if s["n"] == 0:
            for j in range(1, 8):
                ws2.cell(i, j).fill = st["gray"]
    widths(ws2, [10, 9, 9, 9, 9, 10, 13])

    ws3 = wb.create_sheet("按责任人")
    ws3["A1"] = "按责任人汇总"
    ws3["A1"].font = st["title"]
    head3 = ["责任人", "问题数", "已关闭", "未关闭", "关闭率", "平均关闭天数"]
    head_row(ws3, 3, head3, st)
    for i, (name, s) in enumerate(res["by_owner"], 4):
        vals = [name, s["n"], s["closed"], s["open"],
                float(s["rate"]) if s["rate"] is not None else "",
                float(s["avg_days"]) if s["avg_days"] is not None else ""]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            c.border = st["box"]
            c.alignment = st["center"]
        ws3.cell(i, 5).number_format = "0.0%"
        if name == "（未指派）":
            for j in range(1, 7):
                ws3.cell(i, j).fill = st["yellow"]
    widths(ws3, [14, 9, 9, 9, 10, 13])
    wb.save(str(out))


# ---------- 命令 ----------

def load_pair(a):
    f1 = hk.need_file(a.drawings, ".xlsx", ".xlsm", ".csv")
    f2 = hk.need_file(a.issues, ".xlsx", ".xlsm", ".csv")
    sh1 = load_book(f1, a.dwg_sheet)
    if a.dwg_sheet:
        n1, rows1 = sh1[0]
    else:
        best = (-1, None)
        for nm, rows in sh1:
            _, _, sc = find_header(rows, score_dwg)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("图纸清单里没找到「图号」列；表头放在前几行，别合并单元格")
        n1, rows1 = best[1]
    h1, c1, s1 = find_header(rows1, score_dwg)
    if h1 is None:
        raise hk.UserError(f"「{n1}」里没找到图纸清单表头：至少要有「图号」，最好还有「专业」「版本」「问题数」")

    sh2 = load_book(f2, a.issue_sheet)
    if a.issue_sheet:
        n2, rows2 = sh2[0]
    else:
        best = (-1, None)
        for nm, rows in sh2:
            _, _, sc = find_header(rows, score_iss)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("问题记录里没找到「图号」和「问题描述」两列")
        n2, rows2 = best[1]
    h2, c2, s2 = find_header(rows2, score_iss)
    if h2 is None:
        raise hk.UserError(f"「{n2}」里没找到问题记录表头：至少要有「图号」「问题描述」")

    return (f1, n1, c1, parse_drawings(rows1, h1, c1),
            f2, n2, c2, parse_problems(rows2, h2, c2))


def cmd_review(a):
    f1, n1, c1, drawings, f2, n2, c2, problems = load_pair(a)
    if not drawings:
        raise hk.UserError(f"「{n1}」里只有表头，没有图纸记录；先跑 sample 看看表该怎么填")
    if not problems:
        raise hk.UserError(f"「{n2}」里只有表头，没有问题记录；先跑 sample 看看表该怎么填")
    res = analyze(drawings, problems)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "会审核对清单.xlsx")
    x2 = hk.new_path(out_dir / "问题跟踪表.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {"note": (f"数据来源：{f1.name}（工作表「{n1}」）+ {f2.name}（工作表「{n2}」）；"
                     "核对项为内置常见项，按本项目补充。")}
    build_checklist(x1, res, meta)
    build_tracking(x2, res, meta)
    build_summary(x3, res, meta)

    summary(res, f1, n1, c1, f2, n2, c2)
    print("\n已生成：")
    print(f"  {x1}")
    print(f"    会审核对清单（{sum(len(v) for v in CHECKLIST.values())} 条，结论列留空供打印勾选）+ 图纸目录")
    print(f"  {x2}")
    print("    问题明细 + 按图号核对（清单问题数 vs 记录条数）")
    print(f"  {x3}")
    print("    总览 + 按专业 + 按责任人")
    print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def summary(res, f1, n1, c1, f2, n2, c2):
    o = res["overall"]
    print(f"读表：{f1.name}（工作表「{n1}」）+ {f2.name}（工作表「{n2}」）")
    print("图纸清单认出 " + str(len(c1)) + " 列：" + "、".join(DWG_NAME[r] for r in DWG_ORDER if r in c1))
    print("问题记录认出 " + str(len(c2)) + " 列：" + "、".join(ISS_NAME[r] for r in ISS_ORDER if r in c2))
    print(f"\n一、总量：图号 {o['dwg_uniq']} 个（清单记录 {o['drawings']} 条），问题 {o['problems']} 条")
    print(f"二、关闭情况：已关闭 {o['closed']} 条、未关闭 {o['open']} 条，关闭率 "
          + (f"{float(o['rate']) * 100:.1f}%" if o["rate"] is not None else "—")
          + "，平均关闭 "
          + (f"{g(o['avg_days'], 1)} 天" if o["avg_days"] is not None else "—"))
    print("三、状态分布：待处理 " + str(o["st_待处理"]) + "、处理中 " + str(o["st_处理中"])
          + "、已关闭 " + str(o["st_已关闭"]))
    print(f"四、问题：✘ {res['counts']['✘']} 条必须改、⚠ {res['counts']['⚠']} 条留意")
    rows = []
    for m, s, nd in res["by_major"]:
        if s["n"] == 0 and nd == 0:
            continue
        rows.append([m, str(nd), str(s["n"]), str(s["closed"]),
                     f"{float(s['rate']) * 100:.0f}%" if s["rate"] is not None else "—",
                     g(s["avg_days"], 1) if s["avg_days"] is not None else "—"])
    print()
    print_table(["专业", "图号", "问题", "已关", "关闭率", "平均天数"], rows)


def cmd_check(a):
    """不带文件：内置小例子自检；带文件：只体检不写文件"""
    if not a.drawings:
        return selftest()
    if not a.issues:
        raise hk.UserError("check 带文件时要给两个：check 图纸清单.xlsx 问题记录.xlsx")
    f1, n1, c1, drawings, f2, n2, c2, problems = load_pair(a)
    res = analyze(drawings, problems)
    summary(res, f1, n1, c1, f2, n2, c2)
    if res["issues"]:
        print("\n问题逐条：")
        order = {"✘": 0, "⚠": 1, "·": 2}
        for p in sorted(res["issues"], key=lambda p: (order.get(p["lv"], 9), p["row"])):
            where = f"第{p['row']}行 " if p["row"] else ""
            who = f"{p['no']} " if p["no"] else ""
            print(f"  {p['lv']} {where}{who}{p['what']}　→ {p['fix']}")
    else:
        print("\n没查出问题：图纸清单和问题记录对得上，直接跑 review 出表。")
    print(f"\n要出三个 Excel 跑：review {f1.name} {f2.name}")
    if a.strict and res["counts"]["✘"]:
        return 1
    return 0


# ---------- 自检 ----------

def D(row, dwg, major="建筑", ver="V1.0", issue=None, review=None, pcount=None):
    return {"row": row, "dwg": dwg, "major": major, "ver": ver, "vkey": ver_key(ver),
            "issue_date": issue, "review_date": review, "pcount": pcount, "issues": []}


def P(row, dwg, desc="有问题", major="建筑", owner="张工", status="待处理",
      open_d=None, close_d=None, pos="三层", advice="改"):
    return {"row": row, "dwg": dwg, "major": major, "pos": pos, "desc": desc,
            "advice": advice, "owner": owner, "status": status,
            "open_date": open_d, "close_date": close_d,
            "days": None, "exists": False, "issues": []}


def selftest():
    """内置小例子：算得对不对，不依赖任何文件"""
    print("内置例子自检（施工图会审检查清单）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    D0 = date(2026, 11, 5)
    dd = lambda n: D0 + timedelta(days=n)

    print("\n例子 1：关闭率与平均关闭天数（3 关 2 未关，关闭用了 2/4/6 天）")
    res = analyze([D(4, "建施-01", pcount=5)], [
        P(4, "建施-01", status="已关闭", open_d=dd(0), close_d=dd(2)),
        P(5, "建施-01", status="已关闭", open_d=dd(0), close_d=dd(4)),
        P(6, "建施-01", status="已关闭", open_d=dd(0), close_d=dd(6)),
        P(7, "建施-01", status="处理中", open_d=dd(0)),
        P(8, "建施-01", status="待处理", open_d=dd(0)),
    ])
    o = res["overall"]
    ok(o["closed"] == 3 and o["open"] == 2, f"已关闭 {o['closed']}、未关闭 {o['open']}（应 3 / 2）")
    ok(o["rate"] == Decimal("0.600"), f"关闭率 = 3 ÷ 5 = {float(o['rate']) * 100:.0f}%（应 60%）")
    ok(o["avg_days"] == Decimal("4.0"), f"平均关闭 = (2+4+6) ÷ 3 = {g(o['avg_days'], 1)} 天（应 4）")

    print("\n例子 2：关闭日早于提出日（日期倒挂）")
    res2 = analyze([D(4, "建施-01", pcount=1)], [
        P(4, "建施-01", status="已关闭", open_d=dd(10), close_d=dd(3)),
    ])
    ok(any("早于提出日" in p["what"] for p in res2["issues"]), "关闭日 11-08 早于提出日 11-15 → 报 ✘")
    ok(res2["problems"][0]["days"] is None and res2["overall"]["closed"] == 0,
       "倒挂这条不算关闭天数，也不算已关闭")

    print("\n例子 3：图号重复")
    res3 = analyze([D(4, "建施-01"), D(5, "建施-01"), D(6, "建施-02")], [P(4, "建施-01")])
    ok(any(p["lv"] == "✘" and "重复" in p["what"] and p["row"] == 5 for p in res3["issues"]),
       "建施-01 出现两次 → 第 5 行报 ✘ 重复")
    ok(res3["overall"]["dwg_uniq"] == 2, "去重后 2 个图号")

    print("\n例子 4：版本倒退（同一图号 V1.2 后面跟 V1.1）")
    res4 = analyze([D(4, "建施-02", ver="V1.2"), D(5, "建施-02", ver="V1.1")], [P(4, "建施-02")])
    ok(any(p["lv"] == "✘" and "版本倒退" in p["what"] and p["row"] == 5 for p in res4["issues"]),
       "V1.2 → V1.1 → 第 5 行报 ✘ 版本倒退")
    res4b = analyze([D(4, "建施-02", ver="V1.9"), D(5, "建施-02", ver="V1.10")], [P(4, "建施-02")])
    ok(not any("版本倒退" in p["what"] for p in res4b["issues"]),
       "V1.9 → V1.10 是升版，不报倒退（按数字比，不是按字符串比）")
    ok(ver_key("V1.10") > ver_key("V1.9"), "ver_key：V1.10 > V1.9")

    print("\n例子 5：专业不在枚举")
    res5 = analyze([D(4, "景施-01", major="景观")], [P(4, "景施-01", major="景观")])
    ok(any(p["lv"] == "✘" and "专业" in p["what"] and "不认识" in p["what"] for p in res5["issues"]),
       "专业「景观」→ 报 ✘ 不认识")

    print("\n例子 6：问题没指派责任人")
    res6 = analyze([D(4, "建施-01")], [P(4, "建施-01", owner="")])
    ok(any(p["lv"] == "⚠" and "责任人" in p["what"] for p in res6["issues"]), "责任人空 → 报 ⚠")
    ok(res6["by_owner"][0][0] == "（未指派）", "汇总里归到「（未指派）」")
    res6b = analyze([D(4, "建施-01")], [P(4, "建施-01", owner="张工")])
    ok(not any("责任人" in p["what"] for p in res6b["issues"]), "有责任人时不报")

    print("\n例子 7：问题记录里的图号不在图纸清单")
    res7 = analyze([D(4, "建施-01")], [P(4, "建施-99")])
    ok(any(p["lv"] == "✘" and "不在图纸清单" in p["what"] for p in res7["issues"]),
       "建施-99 → 报 ✘ 图号对不上")
    ok(res7["problems"][0]["exists"] is False, "这条标成「不存在」")

    print("\n例子 8：逐图核对问题数（清单 5 条、记录只有 3 条）")
    res8 = analyze([D(4, "建施-01", pcount=5)], [
        P(4, "建施-01"), P(5, "建施-01"), P(6, "建施-01"),
    ])
    row = res8["by_dwg"][0]
    ok(row["expect"] == 5 and row["actual"] == 3 and row["diff"] == -2,
       f"清单 5、记录 3、差额 {row['diff']:+d}（应 -2）")
    ok(any("差 -2" in p["what"] for p in res8["issues"]), "问题清单里报「差 -2」")

    print("\n例子 9：按专业 / 按责任人汇总")
    res9 = analyze([D(4, "建施-01", "建筑"), D(5, "结施-01", "结构")], [
        P(4, "建施-01", major="建筑", owner="张工", status="已关闭", open_d=dd(0), close_d=dd(2)),
        P(5, "结施-01", major="结构", owner="李工", status="待处理"),
        P(6, "结施-01", major="结构", owner="张工", status="已关闭", open_d=dd(0), close_d=dd(6)),
    ])
    bm = {m: (s, nd) for m, s, nd in res9["by_major"]}
    ok(bm["建筑"][0]["n"] == 1 and bm["结构"][0]["n"] == 2, "按专业：建筑 1、结构 2")
    ok(bm["建筑"][1] == 1 and bm["结构"][1] == 1, "按专业的图号数：建筑 1、结构 1")
    bo = dict(res9["by_owner"])
    ok(bo["张工"]["n"] == 2 and bo["张工"]["closed"] == 2, "张工 2 条、全关闭")
    ok(bo["张工"]["avg_days"] == Decimal("4.0"), f"张工平均 (2+6)÷2 = {g(bo['张工']['avg_days'], 1)} 天（应 4）")

    print("\n例子 10：内置核对项每个专业 8–12 条")
    ok(all(8 <= len(v) <= 12 for v in CHECKLIST.values()),
       "每个专业 " + "、".join(f"{k}{len(v)}" for k, v in CHECKLIST.items()))
    ok(sum(len(v) for v in CHECKLIST.values()) == 67,
       f"合计 {sum(len(v) for v in CHECKLIST.values())} 条（应 67）")
    ok(len(CHECKLIST) == 7, "七个专业齐全")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：关闭率、平均关闭天数、日期倒挂、图号重复、版本倒退、版本比大小、"
          "专业枚举、责任人缺失、图号对不上、问题数核对、专业和责任人汇总、核对项条数都对。")
    return 0


# ---------- 示例 ----------

# (图号, 专业, 版本, 出图天数偏移, 会审天数偏移, 问题数)
SAMPLE_DWG = [
    ("建施-01", "建筑", "V1.0", -40, -20, 4),
    ("建施-02", "建筑", "V1.2", -38, -20, 3),
    ("建施-02", "建筑", "V1.1", -42, -20, 3),        # 版本倒退：V1.2 后面跟 V1.1
    ("建施-03", "建筑", "V1.0", -35, -19, 2),
    ("建施-03", "建筑", "V1.1", -30, -19, 2),        # 图号重复
    ("结施-01", "结构", "V1.0", -39, -20, 5),
    ("结施-02", "结构", "V1.1", -37, -20, 4),
    ("结施-03", "结构", "V1.0", -14, -20, 0),        # 出图晚于会审
    ("机电-01", "机电", "V1.0", -33, -18, 6),
    ("水施-01", "给排水", "V1.0", -36, -19, 2),
    ("水施-02", "给排水", "V1.0", -36, -19, 1),
    ("暖施-01", "暖通", "V1.0", -34, -18, 3),
    ("电施-01", "电气", "V1.0", -32, -18, 4),
    ("电施-02", "电气", "V1.0", -32, -18, 2),
    ("消施-01", "消防", "V1.0", -31, -17, 3),
    ("消施-02", "消防", "V1.0", -31, -17, 1),        # 记录有 2 条，差 +1
    ("景施-01", "景观", "V1.0", -29, -17, 2),        # 专业不认识
]

# (图号, 专业, 位置, 问题描述, 建议, 责任人, 状态, 提出天数偏移, 关闭天数偏移)
SAMPLE_ISS = [
    ("建施-01", "建筑", "三层 轴 3-4", "门洞尺寸与门窗表不一致", "按门窗表 M1021 改洞口", "张工", "已关闭", -20, -16),
    ("建施-01", "建筑", "一层 轴 A", "外墙保温做法说明缺失", "补外墙保温做法表", "张工", "已关闭", -20, -15),
    ("建施-01", "建筑", "屋面", "排水坡度标注不清", "补 2% 坡度并标落水口", "李工", "处理中", -20, None),
    ("建施-01", "建筑", "卫生间", "无障碍门宽不足", "改为 900 宽", "李工", "待处理", -20, None),

    ("建施-02", "建筑", "二层", "防火分区面积超限", "调整防火墙位置", "王工", "已关闭", -20, -17),
    ("建施-02", "建筑", "楼梯间", "梯段净宽不足 1.1m", "改为 1.2m", "张工", "已关闭", -19, -13),
    ("建施-02", "建筑", "电梯厅", "前室面积不足", "调整隔墙", "王工", "处理中", -19, None),

    ("建施-03", "建筑", "首层出入口", "台阶高差过大", "改坡道", "李工", "已关闭", -19, -16),
    ("建施-03", "建筑", "屋面", "女儿墙高度不足", "改为 1.5m", "", "待处理", -19, None),

    ("结施-01", "结构", "基础", "地基承载力与地勘报告不符", "复核基础尺寸", "张工", "已关闭", -20, -5),
    ("结施-01", "结构", "三层梁", "梁配筋与计算书不符", "补强并复核", "张工", "处理中", -20, None),
    ("结施-01", "结构", "节点", "梁柱节点锚固长度不够", "改直锚", "陈工", "已关闭", -19, -17),
    ("结施-01", "结构", "楼板", "板厚不足", "加厚到 120", "陈工", "待处理", -19, None),
    ("结施-01", "结构", "沉降缝", "沉降缝位置与建筑图不一致", "对齐建筑图", "王工", "已关闭", -18, 6),

    ("结施-02", "结构", "剪力墙", "边缘构件配筋不全", "补全边缘构件", "张工", "已关闭", -20, -18),
    ("结施-02", "结构", "预留洞", "结构留洞与机电管线冲突", "与机电协调", "陈工", "处理中", -19, None),
    ("结施-02", "结构", "楼梯", "梯板厚度与建筑图不符", "统一为 120", "王工", "已关闭", -18, -15),
    ("结施-02", "结构", "基础", "基础埋深不足", "加深到设计标高", "陈工", "已关闭", -18, -23),  # 日期倒挂

    ("机电-01", "机电", "地下一层", "风管与桥架交叉碰撞", "调整标高让位", "陈工", "已关闭", -18, -10),
    ("机电-01", "机电", "机房", "检修通道不足 0.7m", "加宽到 0.9m", "陈工", "待处理", -18, None),
    ("机电-01", "机电", "竖井", "管井尺寸与各层不一致", "统一管井尺寸", "张工", "已关闭", -18, -13),
    ("机电-01", "机电", "二层", "吊顶内净高不足 2.4m", "调整管线排布", "王工", "处理中", -17, None),
    ("机电-01", "机电", "设备表", "设备型号与平面标注不符", "核对设备表", "李工", "已关闭", -17, -14),
    ("机电-01", "机电", "强电井", "强电井位置变更未标注", "补标注", "", "待处理", -17, None),

    ("水施-01", "给排水", "卫生间", "排水横管坡度不足", "改 2% 坡度", "李工", "已关闭", -19, -15),
    ("水施-01", "给排水", "立管", "立管编号与系统图不符", "统一编号", "张工", "待处理", -19, None),

    ("水施-02", "给排水", "屋顶", "水箱容积不足", "加大到设计容积", "王工", "已关闭", -19, -16),

    ("暖施-01", "暖通", "地下室", "排烟量不足", "复核风机选型", "陈工", "已关闭", -18, -12),
    ("暖施-01", "暖通", "风管", "保温厚度未标注", "补保温做法", "张工", "待处理", -18, None),
    ("暖施-01", "暖通", "机房", "风井尺寸不符", "调整风井", "王工", "已关闭", -17, -15),

    ("电施-01", "电气", "配电室", "回路编号与系统图不一致", "统一回路编号", "陈工", "已关闭", -18, -17),
    ("电施-01", "电气", "桥架", "桥架与水管间距不足", "调整桥架路由", "李工", "处理中", -18, None),
    ("电施-01", "电气", "接地", "接地电阻要求未写", "补接地说明", "张工", "已关闭", -17, 5),
    ("电施-01", "电气", "照明", "照度标准未标", "补照度表", "王工", "待处理", -17, None),

    ("电施-02", "电气", "屋顶", "防雷引下线数量不足", "补引下线", "陈工", "已关闭", -17, -12),
    ("电施-02", "电气", "弱电", "监控点位与平面不符", "核对点位", "", "待处理", -16, None),

    ("消施-01", "消防", "走道", "疏散距离超限", "调整安全出口", "王工", "已关闭", -17, -15),
    ("消施-01", "消防", "喷淋", "喷头间距过大", "加密喷头", "李工", "已关闭", -17, -10),
    ("消施-01", "消防", "水泵房", "消防水池容积不足", "加大水池", "陈工", "处理中", -16, None),

    ("消施-02", "消防", "前室", "消防电梯前室面积不足", "调整前室", "王工", "已关闭", -17, -13),
    ("消施-02", "消防", "报警", "探测器选型不符", "改用感烟探测器", "张工", "待处理", -16, None),

    ("建施-99", "建筑", "三层门厅", "图纸缺失，无法核对", "补出建施-99", "张工", "待处理", -20, None),  # 图号不在清单
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()
    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    f1 = hk.new_path(out_dir / "图纸清单.xlsx")
    f2 = hk.new_path(out_dir / "问题记录.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "图纸清单"
    ws["A1"] = "图纸清单（示例，图号、人名都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["图号", "专业", "版本", "出图日期", "会审日期", "问题数"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (dwg, major, ver, io, ro, pc) in enumerate(SAMPLE_DWG, 4):
        for j, v in enumerate([dwg, major, ver, today + timedelta(days=io),
                               today + timedelta(days=ro), pc], 1):
            c = ws.cell(i, j, v)
            if j in (4, 5):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([14, 9, 9, 13, 13, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "17 条图纸记录，七个专业里六个正常、一个专业写错。",
        "图号重复 1 处：建施-03 出现两次（V1.0 和 V1.1）。",
        "版本倒退 1 处：建施-02 先 V1.2 后 V1.1。",
        "专业不认识 1 条：景施-01 写的是「景观」（只认 建筑/结构/机电/给排水/暖通/电气/消防）。",
        "出图晚于会审 1 条：结施-03 出图日期在会审日期之后。",
        "跑 review 图纸清单.xlsx 问题记录.xlsx 看三张表。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 80
    wb.save(str(f1))

    wb2 = Workbook()
    w3 = wb2.active
    w3.title = "问题记录"
    w3["A1"] = "问题记录（示例，图号、人名都是编的）"
    w3["A1"].font = Font(bold=True, size=12)
    head3 = ["图号", "专业", "位置", "问题描述", "建议", "责任人", "状态", "提出日", "关闭日"]
    for j, h in enumerate(head3, 1):
        c = w3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (dwg, major, pos, desc, adv, owner, status, oo, co) in enumerate(SAMPLE_ISS, 4):
        for j, v in enumerate([dwg, major, pos, desc, adv, owner, status,
                               today + timedelta(days=oo),
                               today + timedelta(days=co) if co is not None else None], 1):
            c = w3.cell(i, j, v)
            if j in (8, 9):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([14, 9, 14, 34, 26, 10, 10, 13, 13], 1):
        w3.column_dimensions[get_column_letter(j)].width = w
    w3.freeze_panes = "A4"

    w4 = wb2.create_sheet("说明")
    w4["A1"] = "这份示例故意留了这些情况"
    w4["A1"].font = Font(bold=True, size=12)
    lines = [
        "42 条问题，覆盖七个专业，已关闭、处理中、待处理都有。",
        "没指派责任人 3 条：建施-03 女儿墙、机电-01 强电井、电施-02 监控点位。",
        "日期倒挂 1 条：结施-02 基础埋深，关闭日早于提出日。",
        "图号不在图纸清单 1 条：建施-99（图纸缺失）。",
        "问题数对不上 3 处：消施-02 清单写 1 实有 2、景施-01 清单写 2 实有 0、建施-99 清单里没有。",
        "跑 review 图纸清单.xlsx 问题记录.xlsx 出会审核对清单、问题跟踪表、汇总。",
    ]
    for i, t in enumerate(lines, 3):
        w4.cell(i, 1, t)
    w4.column_dimensions["A"].width = 84
    wb2.save(str(f2))

    print(f"已存：{f1}（图纸清单 {len(SAMPLE_DWG)} 条 + 说明）")
    print(f"已存：{f2}（问题记录 {len(SAMPLE_ISS)} 条 + 说明）")
    print("故意留的：图号重复 1、版本倒退 1、专业不认识 1、出图晚于会审 1、"
          "责任人缺失 3、日期倒挂 1、图号对不上 1、问题数对不上 3。")
    print("\n接着跑：review 图纸清单.xlsx 问题记录.xlsx")
    print("　　　　check 图纸清单.xlsx 问题记录.xlsx　（只体检，不写文件）")
    print("　　　　check　（内置例子自检）")
    return 0


# ---------- 环境 ----------

def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
        if not (_hk.ROOT / "references" / "routes.json").is_file():
            print("注意：没找到本技能的 references/routes.json，find / list 会跑不了")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    try:
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print(f"内置核对项 {len(CHECKLIST)} 个专业 {sum(len(v) for v in CHECKLIST.values())} 条。")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sgt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("review", help="出会审核对清单、问题跟踪表、汇总三份 Excel")
    c.add_argument("drawings", help="图纸清单（xlsx/csv）")
    c.add_argument("issues", help="问题记录（xlsx/csv）")
    c.add_argument("--dwg-sheet", help="图纸清单在 Excel 的第几张表")
    c.add_argument("--issue-sheet", help="问题记录在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件：内置例子自检；带文件：只体检不出文件")
    c.add_argument("drawings", nargs="?", help="图纸清单（不写就跑内置自检）")
    c.add_argument("issues", nargs="?", help="问题记录")
    c.add_argument("--dwg-sheet", help="图纸清单在 Excel 的第几张表")
    c.add_argument("--issue-sheet", help="问题记录在 Excel 的第几张表")
    c.add_argument("--strict", action="store_true", help="有 ✘ 时退出码 1")

    c = s.add_parser("sample", help="造示例 图纸清单.xlsx + 问题记录.xlsx（故意留了 8 类问题）")
    c.add_argument("--out", help="存到哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"review": cmd_review, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
