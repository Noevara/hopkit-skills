"""工程质量策划检查表：读项目信息（项目名称、结构类型、层数、建筑面积、工期天、质量目标、开工日）
和检查项（分部、检查项、责任人、计划完成、状态），按八个分部内置 83 个质量控制点，和用户的检查项
逐条比对算覆盖率并列出缺失控制点；算完成率（已完成 ÷ 适用项）、逾期项、责任人空缺；
看质量目标（合格/优良/鲁班奖）和检查项覆盖对不对得上（只提示，不判错）；
查分部不在枚举、状态不认识、计划日期早于开工、重复检查项、责任人空、工期不是正数。
出质量策划表、检查清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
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

DISCLAIM = ("质量策划表只按两张表里的项目信息和检查项算：覆盖率是「检查项里出现过的控制点」占"
            "「内置控制点」的比例，不代表现场实际做到了；现场质量以隐蔽验收记录、检验批和检测报告为准。")

# ---------- 归一化 ----------

_PUNCT = re.compile(r"[\s　（）()【】\[\]{}<>《》、,，。.；;：:！!？?/\\|·•\-—_\"'“”‘’~`@#$%^&*+=]+")


def norm(s):
    """去掉空白和标点，统一小写：只用来比对，不改用户的原文。"""
    if s is None:
        return ""
    return _PUNCT.sub("", str(s).strip().lower())


def blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def text_of(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


# ---------- 分部与控制点 ----------

DIVISIONS = ["地基基础", "主体结构", "建筑装饰装修", "屋面", "给排水", "电气", "通风空调", "消防"]

DIV_ALIAS = {
    "地基基础": ("地基基础", "地基与基础", "地基", "基础", "基础工程", "土方与基础"),
    "主体结构": ("主体结构", "主体", "结构", "混凝土结构", "砌体结构", "钢结构", "钢筋混凝土结构"),
    "建筑装饰装修": ("建筑装饰装修", "装饰装修", "建筑装饰", "装饰", "装修", "精装修", "室内装修"),
    "屋面": ("屋面", "屋面工程", "防水屋面", "屋面防水"),
    "给排水": ("给排水", "给水排水", "给水", "排水", "水暖", "室内给排水"),
    "电气": ("电气", "电气工程", "电气安装", "强电", "建筑电气"),
    "通风空调": ("通风空调", "通风与空调", "暖通", "暖通空调", "空调", "通风"),
    "消防": ("消防", "消防工程", "消防设施", "消防系统", "火灾自动报警"),
}

# 每个分部的内置质量控制点：(控制点, 认的关键词)
QC = {
    "地基基础": [
        ("地基验槽", ("验槽", "基槽验收", "地基验收")),
        ("土方回填压实", ("回填", "压实", "密实度")),
        ("基坑支护与降水", ("支护", "降水", "基坑")),
        ("桩基成桩质量检测", ("桩基", "静载", "低应变", "桩身完整性")),
        ("桩位偏差与桩顶标高", ("桩位", "桩顶标高", "桩顶")),
        ("地下防水层施工", ("地下防水", "防水层", "防水卷材")),
        ("垫层混凝土", ("垫层",)),
        ("基础钢筋隐蔽验收", ("基础钢筋", "钢筋隐蔽", "隐蔽验收")),
        ("基础混凝土浇筑与养护", ("基础混凝土", "混凝土浇筑", "大体积混凝土")),
        ("沉降观测", ("沉降观测", "沉降", "观测点")),
    ],
    "主体结构": [
        ("模板支撑体系", ("模板", "支撑体系", "支模")),
        ("钢筋原材复验", ("钢筋原材", "钢筋进场", "钢筋复验", "原材")),
        ("钢筋连接接头检验", ("钢筋连接", "接头", "机械连接", "焊接接头")),
        ("钢筋绑扎与保护层", ("钢筋绑扎", "保护层厚度", "钢筋安装")),
        ("混凝土配合比", ("配合比", "开盘鉴定")),
        ("混凝土试块与强度评定", ("试块", "强度评定", "混凝土强度")),
        ("现浇结构外观与尺寸偏差", ("外观质量", "尺寸偏差", "现浇结构")),
        ("砌体材料复验", ("砌体材料", "砌块", "砖进场")),
        ("砌体灰缝与拉结筋", ("灰缝", "拉结筋", "砌体")),
        ("预制构件进场与吊装", ("预制构件", "吊装", "装配式")),
        ("结构实体保护层检测", ("实体检测", "保护层检测", "结构实体")),
        ("钢结构焊缝与高强螺栓", ("钢结构", "焊缝", "高强螺栓", "探伤")),
    ],
    "建筑装饰装修": [
        ("抹灰基层与空鼓", ("抹灰", "空鼓")),
        ("饰面砖粘贴与拉拔", ("饰面砖", "面砖", "拉拔")),
        ("门窗安装与三性试验", ("门窗", "三性", "气密性")),
        ("吊顶龙骨与吊杆", ("吊顶", "龙骨", "吊杆")),
        ("轻质隔墙安装", ("隔墙", "轻钢龙骨隔墙", "板材隔墙")),
        ("饰面板安装", ("饰面板", "石材", "木饰面")),
        ("涂饰基层与观感", ("涂饰", "涂料", "乳胶漆")),
        ("地面平整度", ("地面", "地砖", "自流平", "地坪")),
        ("幕墙四性检测", ("幕墙", "四性", "打胶")),
        ("栏杆高度与防护", ("栏杆", "防护栏", "临空")),
    ],
    "屋面": [
        ("屋面找坡与排水", ("找坡", "排水坡度", "屋面排水")),
        ("保温层厚度", ("保温层", "保温", "含水率")),
        ("找平层与分格缝", ("找平层", "分格缝")),
        ("防水层施工与搭接", ("屋面防水", "防水搭接", "卷材搭接")),
        ("屋面淋水蓄水试验", ("淋水", "蓄水试验", "闭水")),
        ("天沟檐口落水口", ("天沟", "檐口", "落水口", "雨水口")),
        ("瓦屋面挂瓦", ("瓦屋面", "挂瓦", "瓦片")),
        ("屋面细部泛水", ("泛水", "女儿墙", "变形缝")),
    ],
    "给排水": [
        ("给水管道水压试验", ("给水管道", "水压试验", "打压")),
        ("排水管道灌水通球", ("灌水试验", "通球", "排水管道")),
        ("管道坡度与支架", ("坡度", "支架", "吊架")),
        ("卫生器具满水试验", ("卫生器具", "洁具", "满水试验")),
        ("给水冲洗消毒与水质", ("冲洗消毒", "水质", "消毒")),
        ("管道防腐保温", ("防腐", "管道保温", "刷漆")),
        ("水泵安装与试运转", ("水泵", "试运转")),
        ("水箱满水与消毒", ("水箱", "水池")),
        ("地漏水封", ("地漏", "存水弯", "水封")),
        ("套管与封堵", ("套管", "穿楼板", "封堵")),
    ],
    "电气": [
        ("防雷接地电阻测试", ("防雷", "接地电阻", "接地")),
        ("等电位联结", ("等电位",)),
        ("配电箱柜安装与绝缘", ("配电箱", "配电柜", "绝缘电阻")),
        ("桥架与线槽安装", ("桥架", "线槽")),
        ("电缆敷设与绝缘测试", ("电缆", "敷设")),
        ("管内穿线与导线连接", ("穿线", "导线", "配管")),
        ("照明灯具安装", ("灯具", "照明")),
        ("开关插座安装", ("开关插座", "插座", "面板")),
        ("应急照明与疏散指示", ("应急照明", "疏散指示")),
        ("母线槽安装与耐压", ("母线", "耐压试验")),
        ("送电调试", ("送电", "调试", "试运行")),
    ],
    "通风空调": [
        ("风管制作与漏风试验", ("风管", "漏风", "漏光")),
        ("风管保温", ("风管保温", "保温")),
        ("空调水管道水压试验", ("空调水", "冷冻水", "冷却水")),
        ("冷媒管气密性", ("冷媒", "气密性", "抽真空", "氟")),
        ("风机盘管试运转", ("风机盘管", "盘管")),
        ("风口安装与风量平衡", ("风口", "风量", "平衡阀")),
        ("空调机组安装", ("空调机组", "机组", "减振")),
        ("冷凝水管坡度", ("冷凝水", "凝结水")),
        ("防排烟风量测试", ("防排烟", "排烟", "正压送风")),
        ("通风系统联合试运转", ("联合试运转", "系统调试", "通风系统")),
    ],
    "消防": [
        ("消防管道水压试验", ("消防管道", "消防水压", "喷淋管道")),
        ("喷淋头安装与间距", ("喷淋头", "喷头", "洒水喷头")),
        ("报警阀组调试", ("报警阀", "湿式报警阀")),
        ("消火栓安装与试射", ("消火栓", "试射", "水枪")),
        ("火灾报警系统布线", ("报警系统布线", "火灾报警", "报警总线")),
        ("探测器安装与编码", ("探测器", "感烟", "感温", "编码")),
        ("水泵接合器安装", ("水泵接合器", "接合器")),
        ("防火卷帘与防火门", ("防火卷帘", "防火门")),
        ("消防联动调试", ("联动",)),
        ("灭火器配置", ("灭火器",)),
        ("安全出口与疏散通道", ("安全出口", "疏散通道", "疏散距离")),
        ("消防水池水箱", ("消防水池", "消防水箱", "水位")),
    ],
}

POINTS = [{"div": d, "name": n, "nname": norm(n), "kw": tuple(norm(k) for k in kws)}
          for d in DIVISIONS for n, kws in QC[d]]
N_POINTS = len(POINTS)

STATUSES = ["未开始", "进行中", "已完成", "不适用"]
STATUS_ALIAS = {
    "未开始": ("未开始", "未开工", "待开始", "未启动", "计划中", "待开工", "未进场"),
    "进行中": ("进行中", "施工中", "在建", "在施", "实施中", "正在做"),
    "已完成": ("已完成", "完成", "已完工", "已完", "已结束", "验收完成", "已做完"),
    "不适用": ("不适用", "不涉及", "无此项", "本工程不适用", "取消"),
}

TARGET_RULES = [("鲁班", 90), ("国优", 90), ("国家优质", 90), ("詹天佑", 90), ("金奖", 90),
                ("省优", 75), ("市优", 75), ("优良", 75), ("优质", 75), ("优秀", 75),
                ("合格", 60), ("达标", 60)]

PROJ_CN = {"name": "项目名称", "structure": "结构类型", "floors": "层数", "area": "建筑面积",
           "days": "工期天", "target": "质量目标", "start": "开工日"}

PROJ_ALIAS = {
    "name": ("项目名称", "工程名称", "项目名", "工程名", "项目全称"),
    "structure": ("结构类型", "结构形式", "结构体系", "结构"),
    "floors": ("层数", "总层数", "地上层数", "层数地上", "建筑层数", "楼层数"),
    "area": ("建筑面积", "总建筑面积", "建筑面积平方米", "面积"),
    "days": ("工期天", "工期", "合同工期", "计划工期", "工期日历天", "日历天", "总工期"),
    "target": ("质量目标", "质量等级", "质量要求", "质量目标等级", "质量验收目标"),
    "start": ("开工日", "开工日期", "计划开工日期", "开始日期", "开工时间", "进场日期"),
}

ITEM_CN = {"div": "分部", "item": "检查项", "owner": "责任人", "plan": "计划完成", "status": "状态"}

ITEM_ALIAS = {
    "div": ("分部", "分部工程", "分部分项", "分部分项工程", "专业", "工程分部", "部位"),
    "item": ("检查项", "检查项目", "检查内容", "质量控制点", "控制点", "检查点"),
    "owner": ("责任人", "负责人", "检查人", "经办人", "责任人姓名"),
    "plan": ("计划完成", "计划完成日期", "计划完成时间", "计划日期", "完成日期", "计划完成日"),
    "status": ("状态", "完成状态", "进度", "检查状态", "当前状态", "执行状态"),
}


def build_alias(alias):
    exact, subs = {}, []
    for key, names in alias.items():
        for a in names:
            na = norm(a)
            exact.setdefault(na, key)
            if len(na) >= 2:
                subs.append((na, key))
    subs.sort(key=lambda x: -len(x[0]))
    return {"exact": exact, "subs": subs}


PROJ_TABLE = build_alias(PROJ_ALIAS)
ITEM_TABLE = build_alias(ITEM_ALIAS)


def canon(cell, table):
    t = norm(cell)
    if not t:
        return None
    if t in table["exact"]:
        return table["exact"][t]
    for a, k in table["subs"]:
        if a in t:
            return k
    return None


def norm_div(v):
    t = norm(v)
    if not t:
        return None
    for suf in ("分部工程", "分部分项", "分部", "分项工程", "分项", "工程"):
        if t.endswith(suf) and len(t) > len(suf):
            t = t[: -len(suf)]
            break
    for d, names in DIV_ALIAS.items():
        for a in names:
            if t == norm(a):
                return d
    return None


def parse_status(v):
    t = norm(v)
    if not t:
        return None
    for s, names in STATUS_ALIAS.items():
        if t in {norm(n) for n in names}:
            return s
    return None


# ---------- 日期、数字 ----------

DATE_RE = re.compile(r"(?P<y>\d{4})\s*[-/.年]\s*(?P<m>\d{1,2})\s*[-/.月]\s*(?P<d>\d{1,2})")
DATE8_RE = re.compile(r"^(?P<y>\d{4})(?P<m>\d{2})(?P<d>\d{2})$")
NUM_RE = re.compile(r"[-+]?\d+(?:\.\d+)?")
EXCEL_EPOCH = date(1899, 12, 30)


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
    if m:
        try:
            return date(int(m.group("y")), int(m.group("m")), int(m.group("d")))
        except ValueError:
            return None
    m = DATE8_RE.match(s)
    if m:
        try:
            return date(int(m.group("y")), int(m.group("m")), int(m.group("d")))
        except ValueError:
            return None
    return None


def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    m = NUM_RE.search(str(v).replace(",", "").replace("，", ""))
    return Decimal(m.group()) if m else None


def parse_int(v):
    n = parse_num(v)
    if n is None:
        return None
    return int(n) if n == n.to_integral_value() else None


def fmt_d(d):
    return "—" if d is None else d.isoformat()


def num_text(x):
    if x is None:
        return ""
    if isinstance(x, Decimal):
        if x == x.to_integral_value():
            return f"{int(x):,}"
        return f"{x.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,}"
    return str(x)


def pct(a, b):
    if not b:
        return None
    return (Decimal(a) / Decimal(b) * 100).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def pct_text(p):
    return "—" if p is None else f"{p}%"


# ---------- 读文件 ----------

def open_book(f, sheet=None):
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


def find_header(rows, table, need):
    best = (None, -1, {})
    for i, row in enumerate(rows[:40]):
        cols = {}
        for j, c in enumerate(row):
            k = canon(c, table)
            if k and k not in cols:
                cols[k] = j
        if all(k in cols for k in need) and len(cols) > best[1]:
            best = (i, len(cols), cols)
    return best[0], best[2]


def _proj_score(rows):
    """这张表像不像项目信息：表头式看得几个键，一格一项式看有几行「名称 → 值」。"""
    hrow, cols = find_header(rows, PROJ_TABLE, ("name",))
    kv = sum(1 for r in rows[:60] if r and canon(r[0], PROJ_TABLE)
             and len([c for c in r if not blank(c)]) >= 2)
    return len(cols) + min(kv, 6)


def load_project(f, sheet=None):
    sheets = open_book(f, sheet)
    if sheet:
        name, rows = sheets[0]
    else:
        name, rows = max(sheets, key=lambda x: _proj_score(x[1]))

    hrow, cols = find_header(rows, PROJ_TABLE, ("name",))
    if hrow is not None and len(cols) >= 3:
        values = {}
        for i in range(hrow + 1, len(rows)):
            row = rows[i]
            if row and any(not blank(c) for c in row):
                for k, j in cols.items():
                    if k not in values and j < len(row) and not blank(row[j]):
                        values[k] = row[j]
                break
        mode = "一行一项"
    else:
        values = {}
        for row in rows[:80]:
            if not row or blank(row[0]):
                continue
            k = canon(row[0], PROJ_TABLE)
            if k and k not in values and len(row) > 1 and not blank(row[1]):
                values[k] = row[1]
        mode = "一格一项"
        if len(values) < 2:
            raise hk.UserError(
                f"「{name}」里没认出项目信息：要有 项目名称、结构类型、层数、建筑面积、工期天、质量目标、开工日，"
                "一行一项（左边写名称、右边写值）或者做成表头一行、下面一行的表")

    proj = {
        "name": text_of(values.get("name")),
        "structure": text_of(values.get("structure")),
        "floors": parse_int(values.get("floors")),
        "area": parse_num(values.get("area")),
        "days": parse_num(values.get("days")),
        "target": text_of(values.get("target")),
        "start": parse_date(values.get("start")),
        "start_raw": text_of(values.get("start")),
    }
    if not proj["name"]:
        raise hk.UserError(f"「{name}」里没找到项目名称：加一行「项目名称 | 你的项目名」")
    return proj, name, mode


def _item_score(rows):
    hrow, cols = find_header(rows, ITEM_TABLE, ("div", "item"))
    return len(cols)


def load_items(f, sheet=None):
    sheets = open_book(f, sheet)
    if sheet:
        name, rows = sheets[0]
        hrow, cols = find_header(rows, ITEM_TABLE, ("div", "item"))
        if hrow is None:
            raise hk.UserError(f"「{name}」里没找到检查项表头：需要「分部」「检查项」，"
                               "表头放在前几行，别合并单元格")
        return parse_items(rows, hrow, cols), name, hrow, cols

    name, rows = max(sheets, key=lambda x: _item_score(x[1]))
    hrow, cols = find_header(rows, ITEM_TABLE, ("div", "item"))
    if hrow is None:
        raise hk.UserError(f"「{f.name}」里没找到检查项表：表头里要有「分部」和「检查项」两列；"
                           "表头放在前几行，别合并单元格")
    return parse_items(rows, hrow, cols), name, hrow, cols


def mk_item(row, div_raw, item_raw, owner_raw, plan_raw, status_raw):
    item = text_of(item_raw)
    return {
        "row": row,
        "div_raw": text_of(div_raw),
        "div": norm_div(div_raw),
        "item": item,
        "txt": norm(item),
        "owner": text_of(owner_raw),
        "plan_raw": text_of(plan_raw),
        "plan": parse_date(plan_raw),
        "status_raw": text_of(status_raw),
        "status": parse_status(status_raw),
    }


def parse_items(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i]
        if not row or all(blank(c) for c in row):
            continue

        def g(k):
            j = cols.get(k)
            return row[j] if j is not None and j < len(row) else None

        if blank(g("div")) and blank(g("item")):
            continue
        out.append(mk_item(i + 1, g("div"), g("item"), g("owner"), g("plan"), g("status")))
    return out


# ---------- 算 ----------

def point_hit(it, p):
    if p["nname"] and p["nname"] in it["txt"]:
        return True
    return any(k in it["txt"] for k in p["kw"])


def target_need(raw):
    t = norm(raw)
    for key, val in TARGET_RULES:
        if norm(key) in t:
            return Decimal(val), key
    return Decimal("60"), None


def issue(lv, what, fix, row=None, div="", item="", src="检查项"):
    return {"lv": lv, "row": row, "div": div, "item": item, "what": what, "fix": fix, "src": src}


def analyze(proj, items, opt):
    today = opt["today"]
    min_cover = opt["min_cover"]
    issues = []

    # 项目信息（只给检查项表体检时跳过：那几项没数据可比）
    if not opt.get("no_proj"):
        if proj.get("days") is None:
            issues.append(issue("✘", "工期天认不出，没法算工期是否合理",
                                "工期天写数字（日历天），比如 420", src="项目信息", div="项目信息"))
        elif proj["days"] <= 0:
            issues.append(issue("✘", f"工期天是 {num_text(proj['days'])} 天",
                                "工期要大于 0；还没定就按合同工期填", src="项目信息", div="项目信息"))
        if proj.get("start") is None:
            issues.append(issue("⚠", f"开工日「{proj.get('start_raw') or '空'}」认不出",
                                "写成 2026-03-01 这种日期；缺了就没法查计划日期早于开工",
                                src="项目信息", div="项目信息"))
        lack = [PROJ_CN[k] for k in ("structure", "floors", "area") if blank(proj.get(k))]
        if lack:
            issues.append(issue("⚠", "项目信息缺：" + "、".join(lack),
                                "补齐这几项，策划表和汇总要用", src="项目信息", div="项目信息"))
        if blank(proj.get("target")):
            issues.append(issue("⚠", "质量目标空着", "填 合格 / 优良 / 鲁班奖 之类，覆盖率要求按它定",
                                src="项目信息", div="项目信息"))

    # 检查项
    seen = {}
    for it in items:
        r, div = it["row"], it["div_raw"]
        if not div:
            issues.append(issue("✘", "分部空着", "填八个分部之一：" + "、".join(DIVISIONS), row=r))
        elif it["div"] is None:
            issues.append(issue("✘", f"分部「{div}」不在枚举里",
                                "改成：" + "、".join(DIVISIONS), row=r, div=div))
        if not it["item"]:
            issues.append(issue("✘", "检查项空着", "写清楚要检查什么，比如「地基验槽记录」", row=r, div=div))
        if it["status"] is None:
            issues.append(issue("✘", f"状态「{it['status_raw'] or '空'}」不认识",
                                "只写 未开始 / 进行中 / 已完成 / 不适用", row=r, div=div, item=it["item"]))
        if it["plan"] is None:
            if not it["plan_raw"]:
                issues.append(issue("⚠", "计划完成没填", "补一个计划完成日期，逾期要靠它算",
                                    row=r, div=div, item=it["item"]))
            else:
                issues.append(issue("⚠", f"计划完成「{it['plan_raw']}」认不出",
                                    "写成 2027-08-15 这种日期", row=r, div=div, item=it["item"]))
        elif proj.get("start") and it["plan"] < proj["start"]:
            issues.append(issue("⚠", f"计划完成 {fmt_d(it['plan'])} 早于开工日 {fmt_d(proj['start'])}",
                                "开工前不可能完成，核对日期或换成计划节点",
                                row=r, div=div, item=it["item"]))
        if not it["owner"]:
            issues.append(issue("⚠", "责任人空着", "写一个人名，没人认领的控制点最后都没人做",
                                row=r, div=div, item=it["item"]))
        if it["div"] and it["txt"]:
            key = (it["div"], it["txt"])
            if key in seen:
                first = seen[key]
                issues.append(issue("⚠", f"和上面第 {first} 行重复（同一分部、同一检查项）",
                                    "留一条就行；确实要分两次检查就写清「第一次」「第二次」",
                                    row=r, div=div, item=it["item"]))
            else:
                seen[key] = r

    # 逾期
    overdue = []
    for it in items:
        if it["plan"] and it["status"] not in ("已完成", "不适用") and it["plan"] < today:
            days = (today - it["plan"]).days
            overdue.append(it)
            issues.append(issue(
                "⚠", f"计划完成 {fmt_d(it['plan'])} 早过基准日 {days} 天，状态还是{it['status_raw'] or '空'}",
                "确认做没做：做了改成「已完成」，没做改计划日期并说明原因",
                row=it["row"], div=it["div_raw"], item=it["item"]))

    # 覆盖率
    cov = {}
    for d in DIVISIONS:
        pts = [p for p in POINTS if p["div"] == d]
        rows = []
        for p in pts:
            hit = next((it for it in items if it["div"] == d and point_hit(it, p)), None)
            rows.append({"point": p, "item": hit})
        covered = sum(1 for x in rows if x["item"])
        cov[d] = {"points": rows, "total": len(pts), "covered": covered,
                  "rate": pct(covered, len(pts))}
    total_cov = sum(c["covered"] for c in cov.values())
    cover_rate = pct(total_cov, N_POINTS)

    # 分部可能填错（同一条检查项在别的分部能对上控制点）
    for it in items:
        if it["div"] is None or not it["txt"]:
            continue
        if any(point_hit(it, p) for p in POINTS if p["div"] == it["div"]):
            continue
        other = next((p for p in POINTS if p["div"] != it["div"] and point_hit(it, p)), None)
        if other:
            issues.append(issue("·", f"这条在「{it['div']}」里没有对应的控制点，倒更像「{other['div']}」的「{other['name']}」",
                                f"核对分部是不是该写「{other['div']}」",
                                row=it["row"], div=it["div_raw"], item=it["item"]))

    for d in DIVISIONS:
        c = cov[d]
        if c["rate"] is not None and c["rate"] < min_cover:
            miss = [x["point"]["name"] for x in c["points"] if not x["item"]]
            issues.append(issue("⚠", f"「{d}」覆盖率 {c['rate']}%，低于 {min_cover}%（缺 {len(miss)} 个控制点）",
                                "把缺的控制点补进检查项：" + "、".join(miss[:6]) + ("…" if len(miss) > 6 else ""),
                                src="覆盖率", div=d))
    if cover_rate is not None and cover_rate < min_cover:
        issues.append(issue("⚠", f"总覆盖率 {cover_rate}%，低于 {min_cover}%",
                            "按「质量策划表 - 分部覆盖」把缺失的控制点补进检查项",
                            src="覆盖率", div="全部"))

    # 状态统计
    counts = {s: 0 for s in STATUSES}
    unknown_status = 0
    for it in items:
        if it["status"] is None:
            unknown_status += 1
        else:
            counts[it["status"]] += 1
    applicable = len(items) - counts["不适用"]
    done = counts["已完成"]
    done_rate = pct(done, applicable)

    need, need_key = target_need(proj.get("target"))
    match = (cover_rate is not None and cover_rate >= need)

    order = {"✘": 0, "⚠": 1, "·": 2}
    issues.sort(key=lambda x: (0 if x["src"] == "项目信息" else 1, x["row"] or 10 ** 9, order[x["lv"]]))

    return {
        "proj": proj, "items": items, "issues": issues, "cov": cov,
        "cover_rate": cover_rate, "total_cover": total_cov, "n_points": N_POINTS,
        "counts": counts, "unknown_status": unknown_status,
        "applicable": applicable, "done": done, "done_rate": done_rate,
        "overdue": overdue, "no_owner": [it for it in items if not it["owner"]],
        "need": need, "need_key": need_key, "target_match": match,
        "target": proj.get("target") or "", "today": today, "min_cover": min_cover,
    }


# ---------- 打印 ----------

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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


def print_issues(issues):
    if not issues:
        print("\n没发现问题。")
        return
    print("\n问题：")
    for x in issues:
        line = f"  {x['lv']} {x['src']} "
        if x["row"]:
            line += f"第 {x['row']} 行 "
        if x["item"]:
            line += f"「{x['item']}」"
        print(line.rstrip() + "：" + x["what"])
        print(f"      → {x['fix']}")
    nbad = sum(1 for x in issues if x["lv"] == "✘")
    nwarn = sum(1 for x in issues if x["lv"] == "⚠")
    nnote = sum(1 for x in issues if x["lv"] == "·")
    print(f"\n汇总：✘ {nbad} 条、⚠ {nwarn} 条、· {nnote} 条")


def build_summary(res, meta):
    p = res["proj"]
    print(f"\n项目：{p['name']}（{p['structure'] or '结构类型没填'}，"
          f"{num_text(p['floors']) or '?'} 层，{num_text(p['area']) or '?'} ㎡，"
          f"工期 {num_text(p['days']) or '?'} 天，质量目标 {p['target'] or '没填'}）")
    print(f"开工：{fmt_d(p['start'])}　基准日（--today）：{fmt_d(res['today'])}")

    print("\n一、覆盖率（检查项里出现的控制点 ÷ 内置控制点）")
    rows = []
    for d in DIVISIONS:
        c = res["cov"][d]
        miss = [x["point"]["name"] for x in c["points"] if not x["item"]]
        rows.append([d, f"{c['total']}", f"{c['covered']}", pct_text(c["rate"]),
                     miss[0] if miss else "—"])
    print_table(["分部", "内置", "已覆盖", "覆盖率", "第一个缺口"], rows)
    print(f"合计：{res['total_cover']} / {res['n_points']} = {pct_text(res['cover_rate'])}"
          f"（要求 {res['min_cover']}%）")

    c = res["counts"]
    print("\n二、完成情况（适用项 = 总条数 − 不适用）")
    print(f"检查项 {len(res['items'])} 条：未开始 {c['未开始']}、进行中 {c['进行中']}、"
          f"已完成 {c['已完成']}、不适用 {c['不适用']}、状态不认识 {res['unknown_status']}")
    print(f"完成率 = {res['done']} ÷ {res['applicable']} = {pct_text(res['done_rate'])}")
    print(f"逾期 {len(res['overdue'])} 条、责任人空缺 {len(res['no_owner'])} 条")

    print("\n三、质量目标（只提示）")
    if res["need_key"]:
        gap = (res["cover_rate"] or Decimal(0)) - res["need"]
        line = (f"目标「{res['target']}」按 {res['need']}% 覆盖率要求，实际 {pct_text(res['cover_rate'])}，")
        line += f"达标（多 {gap} 个百分点）" if gap >= 0 else f"差 {abs(gap)} 个百分点"
    else:
        line = (f"目标「{res['target'] or '没填'}」没对上合格/优良/鲁班奖，先按合格 {res['need']}% 比，"
                f"实际 {pct_text(res['cover_rate'])}")
    print(line)
    if res["issues"]:
        print(f"问题 {len(res['issues'])} 条（✘ 必须改、⚠ 留意、· 看一眼），明细写在检查清单.xlsx 的问题清单")


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = border


def _setup():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def build_plan(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    s = _setup()
    Font, box, center, wrap = s["Font"], s["box"], s["center"], s["wrap"]
    p = res["proj"]

    wb = Workbook()
    ws = wb.active
    ws.title = "策划总览"
    ws["A1"] = f"工程质量策划表：{p['name']}"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = meta["note"]
    head = ["项目", "数值", "说明"]
    for j, h in enumerate(head, 1):
        ws.cell(4, j, h)
    _head(ws, 4, head, s["head_fill"], box, center)
    rows = [
        ("项目名称", p["name"], ""),
        ("结构类型", p["structure"] or "没填", ""),
        ("层数", num_text(p["floors"]) or "没填", "地上层数"),
        ("建筑面积（㎡）", num_text(p["area"]) or "没填", ""),
        ("工期（天）", num_text(p["days"]) or "没填", "工期要大于 0"),
        ("开工日", fmt_d(p["start"]), "计划日期早于它要提醒"),
        ("质量目标", p["target"] or "没填", f"按 {res['need']}% 覆盖率要求（只提示）"),
        ("内置控制点", res["n_points"], "八个分部，每个 8–12 条"),
        ("已覆盖控制点", res["total_cover"], "检查项里出现过的控制点"),
        ("覆盖率", pct_text(res["cover_rate"]), f"检查项覆盖 ÷ 内置控制点，要求 {res['min_cover']}%"),
        ("检查项条数", len(res["items"]), "用户表里的行数"),
        ("适用项", res["applicable"], "总条数 − 不适用"),
        ("已完成", res["done"], ""),
        ("完成率", pct_text(res["done_rate"]), "已完成 ÷ 适用项"),
        ("逾期", len(res["overdue"]), "计划完成早于基准日且没完成"),
        ("责任人空缺", len(res["no_owner"]), ""),
        ("问题条数", len(res["issues"]),
         "✘ " + str(sum(1 for x in res["issues"] if x["lv"] == "✘"))
         + " 条、⚠ " + str(sum(1 for x in res["issues"] if x["lv"] == "⚠"))
         + " 条、· " + str(sum(1 for x in res["issues"] if x["lv"] == "·")) + " 条"),
        ("质量目标匹配", "对得上" if res["target_match"] else "覆盖不够",
         f"目标「{res['target'] or '没填'}」需要 {res['need']}%，实际 {pct_text(res['cover_rate'])}；只是提示"),
    ]
    r = 5
    for k, v, note in rows:
        ws.cell(r, 1, k).font = Font(bold=True)
        ws.cell(r, 2, v)
        ws.cell(r, 3, note).alignment = wrap
        for j in (1, 2, 3):
            ws.cell(r, j).border = box
        r += 1
    for j, w in enumerate([18, 34, 62], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("分部覆盖")
    head2 = ["分部", "内置控制点", "已覆盖", "覆盖率", "要求", "结论", "缺失的控制点"]
    ws2.append(head2)
    _head(ws2, 1, head2, s["head_fill"], box, center)
    r = 2
    for d in DIVISIONS:
        c = res["cov"][d]
        miss = [x["point"]["name"] for x in c["points"] if not x["item"]]
        ok = c["rate"] is not None and c["rate"] >= res["min_cover"]
        ws2.cell(r, 1, d)
        ws2.cell(r, 2, c["total"])
        ws2.cell(r, 3, c["covered"])
        ws2.cell(r, 4, pct_text(c["rate"]))
        ws2.cell(r, 5, f"{res['min_cover']}%")
        ws2.cell(r, 6, "达标" if ok else "不足")
        ws2.cell(r, 7, "、".join(miss) if miss else "—").alignment = wrap
        for j in range(1, 8):
            ws2.cell(r, j).border = box
            if not ok and j in (4, 6):
                ws2.cell(r, j).fill = s["red"]
        r += 1
    ws2.cell(r, 1, "合计").font = Font(bold=True)
    ws2.cell(r, 2, res["n_points"]).font = Font(bold=True)
    ws2.cell(r, 3, res["total_cover"]).font = Font(bold=True)
    ws2.cell(r, 4, pct_text(res["cover_rate"])).font = Font(bold=True)
    ws2.cell(r, 5, f"{res['min_cover']}%")
    ws2.cell(r, 6, "达标" if (res["cover_rate"] or Decimal(0)) >= res["min_cover"] else "不足").font = Font(bold=True)
    for j in range(1, 8):
        ws2.cell(r, j).fill = s["green"]
        ws2.cell(r, j).border = box
    for j, w in enumerate([16, 12, 9, 9, 8, 8, 70], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("控制点对照")
    head3 = ["分部", "序号", "控制点", "是否覆盖", "对应检查项", "责任人", "计划完成", "状态"]
    ws3.append(head3)
    _head(ws3, 1, head3, s["head_fill"], box, center)
    r = 2
    for d in DIVISIONS:
        for i, x in enumerate(res["cov"][d]["points"], 1):
            it = x["item"]
            ws3.cell(r, 1, d)
            ws3.cell(r, 2, i)
            ws3.cell(r, 3, x["point"]["name"])
            ws3.cell(r, 4, "覆盖" if it else "缺")
            ws3.cell(r, 5, it["item"] if it else "—")
            ws3.cell(r, 6, it["owner"] if it else "")
            ws3.cell(r, 7, fmt_d(it["plan"]) if it else "")
            ws3.cell(r, 8, it["status_raw"] if it else "")
            for j in range(1, 9):
                ws3.cell(r, j).border = box
                if not it and j in (3, 4):
                    ws3.cell(r, j).fill = s["yellow"]
            r += 1
    for j, w in enumerate([14, 7, 26, 10, 30, 12, 13, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "D2"

    ws4 = wb.create_sheet("口径说明")
    ws4["A1"] = "这份策划表怎么算的"
    ws4["A1"].font = Font(bold=True, size=12)
    notes = [
        ("覆盖率", "检查项里出现过的内置控制点数 ÷ 该分部的内置控制点数；一条检查项可以覆盖一个控制点，按分部对号"),
        ("怎么算覆盖", "检查项文字里出现控制点名称或它的关键词就算覆盖（比如「承台混凝土浇筑」覆盖「基础混凝土浇筑与养护」）"),
        ("覆盖不等于做过", "覆盖率只看检查项表里写没写，现场做没做要看隐蔽验收、检验批和检测报告"),
        ("完成率", "已完成 ÷ 适用项；不适用不算，状态不认识的不算完成"),
        ("逾期", "计划完成早于基准日（--today）且状态不是已完成、不适用"),
        ("质量目标", "合格按 60%、优良/省优/市优按 75%、鲁班奖/国优/金奖按 90% 的覆盖率比，只是提示，不判错"),
        ("不覆盖也不影响", "某个分部本工程确实没有（比如没有通风空调），把整条标不适用即可，覆盖率仍按内置点算"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws4.cell(i, 1, k).font = Font(bold=True)
        ws4.cell(i, 2, v).alignment = wrap
        ws4.cell(i, 1).border = box
        ws4.cell(i, 2).border = box
    ws4.column_dimensions["A"].width = 16
    ws4.column_dimensions["B"].width = 82

    wb.save(str(out))
    return len(res["items"])


def build_list(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    s = _setup()
    Font, box, center, wrap = s["Font"], s["box"], s["center"], s["wrap"]

    wb = Workbook()
    ws = wb.active
    ws.title = "检查清单"
    ws["A1"] = f"检查清单：{res['proj']['name']}（共 {len(res['items'])} 条，逾期 {len(res['overdue'])} 条）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = meta["note"]
    head = ["序号", "分部", "检查项", "责任人", "计划完成", "状态", "是否逾期", "覆盖的控制点", "备注"]
    for j, h in enumerate(head, 1):
        ws.cell(4, j, h)
    _head(ws, 4, head, s["head_fill"], box, center)
    r = 5
    for i, it in enumerate(res["items"], 1):
        cov = [p["name"] for p in POINTS if p["div"] == it["div"] and point_hit(it, p)]
        over = it["plan"] and it["status"] not in ("已完成", "不适用") and it["plan"] < res["today"]
        note = []
        if it["status"] is None:
            note.append("状态不认识")
        if not it["owner"]:
            note.append("责任人空")
        if over:
            note.append(f"逾期 {(res['today'] - it['plan']).days} 天")
        if it["div"] is None:
            note.append("分部不在枚举")
        ws.cell(r, 1, i)
        ws.cell(r, 2, it["div_raw"])
        ws.cell(r, 3, it["item"])
        ws.cell(r, 4, it["owner"])
        ws.cell(r, 5, fmt_d(it["plan"])).alignment = center
        ws.cell(r, 6, it["status_raw"])
        ws.cell(r, 7, "是" if over else "")
        ws.cell(r, 8, "、".join(cov) if cov else "—").alignment = wrap
        ws.cell(r, 9, "；".join(note))
        for j in range(1, 10):
            ws.cell(r, j).border = box
        if it["div"] is None or it["status"] is None:
            for j in range(1, 10):
                ws.cell(r, j).fill = s["red"]
        elif over:
            ws.cell(r, 7).fill = s["yellow"]
        r += 1
    for j, w in enumerate([6, 16, 30, 12, 13, 11, 9, 30, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C5"

    ws2 = wb.create_sheet("问题清单")
    head2 = ["级别", "来源", "行", "分部", "检查项", "问题", "怎么改"]
    ws2.append(head2)
    _head(ws2, 1, head2, s["head_fill"], box, center)
    r = 2
    if res["issues"]:
        for x in res["issues"]:
            ws2.cell(r, 1, x["lv"])
            ws2.cell(r, 2, x["src"])
            ws2.cell(r, 3, x["row"] if x["row"] else "")
            ws2.cell(r, 4, x["div"])
            ws2.cell(r, 5, x["item"])
            ws2.cell(r, 6, x["what"]).alignment = wrap
            ws2.cell(r, 7, x["fix"]).alignment = wrap
            for j in range(1, 8):
                ws2.cell(r, j).border = box
            if x["lv"] == "✘":
                ws2.cell(r, 1).fill = s["red"]
            elif x["lv"] == "⚠":
                ws2.cell(r, 1).fill = s["yellow"]
            r += 1
    else:
        ws2.cell(2, 1, "·")
        ws2.cell(2, 6, "没发现问题")
        for j in range(1, 8):
            ws2.cell(2, j).border = box
    for j, w in enumerate([7, 10, 6, 16, 28, 56, 52], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    wb.save(str(out))
    return len(res["issues"])


def build_sum(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    s = _setup()
    Font, box, center, wrap = s["Font"], s["box"], s["center"], s["wrap"]
    c = res["counts"]

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    head = ["指标", "数值", "说明"]
    ws.append(head)
    _head(ws, 1, head, s["head_fill"], box, center)
    rows = [
        ("项目名称", res["proj"]["name"], ""),
        ("质量目标", res["proj"]["target"] or "没填", ""),
        ("内置控制点", res["n_points"], "八个分部"),
        ("已覆盖", res["total_cover"], ""),
        ("覆盖率", pct_text(res["cover_rate"]), f"要求 ≥ {res['min_cover']}%"),
        ("质量目标要求覆盖率", f"{res['need']}%", "合格 60、优良 75、鲁班奖 90（提示用）"),
        ("检查项", len(res["items"]), ""),
        ("适用项", res["applicable"], ""),
        ("已完成", c["已完成"], ""),
        ("进行中", c["进行中"], ""),
        ("未开始", c["未开始"], ""),
        ("不适用", c["不适用"], ""),
        ("状态不认识", res["unknown_status"], ""),
        ("完成率", pct_text(res["done_rate"]), "已完成 ÷ 适用项"),
        ("逾期", len(res["overdue"]), ""),
        ("责任人空缺", len(res["no_owner"]), ""),
        ("问题（✘）", sum(1 for x in res["issues"] if x["lv"] == "✘"), "必须改"),
        ("问题（⚠）", sum(1 for x in res["issues"] if x["lv"] == "⚠"), "留意"),
        ("问题（·）", sum(1 for x in res["issues"] if x["lv"] == "·"), "看一眼"),
    ]
    r = 2
    for k, v, note in rows:
        ws.cell(r, 1, k).font = Font(bold=True)
        ws.cell(r, 2, v)
        ws.cell(r, 3, note)
        for j in (1, 2, 3):
            ws.cell(r, j).border = box
        r += 1
    for j, w in enumerate([22, 40, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按分部")
    head2 = ["分部", "检查项", "已完成", "进行中", "未开始", "不适用", "状态不认识",
             "逾期", "责任人空", "覆盖率"]
    ws2.append(head2)
    _head(ws2, 1, head2, s["head_fill"], box, center)
    r = 2
    for d in DIVISIONS:
        mine = [it for it in res["items"] if it["div"] == d]
        ws2.cell(r, 1, d)
        ws2.cell(r, 2, len(mine))
        ws2.cell(r, 3, sum(1 for it in mine if it["status"] == "已完成"))
        ws2.cell(r, 4, sum(1 for it in mine if it["status"] == "进行中"))
        ws2.cell(r, 5, sum(1 for it in mine if it["status"] == "未开始"))
        ws2.cell(r, 6, sum(1 for it in mine if it["status"] == "不适用"))
        ws2.cell(r, 7, sum(1 for it in mine if it["status"] is None))
        ws2.cell(r, 8, sum(1 for it in res["overdue"] if it["div"] == d))
        ws2.cell(r, 9, sum(1 for it in mine if not it["owner"]))
        ws2.cell(r, 10, pct_text(res["cov"][d]["rate"]))
        for j in range(1, 11):
            ws2.cell(r, j).border = box
        r += 1
    other = [it for it in res["items"] if it["div"] is None]
    if other:
        ws2.cell(r, 1, "（分部不认识）").font = Font(bold=True)
        ws2.cell(r, 2, len(other))
        ws2.cell(r, 8, sum(1 for it in res["overdue"] if it["div"] is None))
        ws2.cell(r, 9, sum(1 for it in other if not it["owner"]))
        for j in range(1, 11):
            ws2.cell(r, j).border = box
            ws2.cell(r, j).fill = s["yellow"]
        r += 1
    for j, w in enumerate([16, 9, 8, 8, 8, 8, 11, 7, 10, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "口径"
    ws3["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        DISCLAIM,
        "覆盖率只看检查项表里写没写控制点，和现场实际做到没有无关。",
        "完成率 = 已完成 ÷ 适用项；标不适用和状态认识不出的不算完成。",
        "逾期按基准日（--today）算，默认今天；做月末检查时把基准日定在检查那天。",
        "质量目标只做提示：合格 60%、优良 75%、鲁班奖/国优 90% 的覆盖率，不替甲方做判定。",
        "内置的 83 个控制点按常见八个分部整理，项目实际有特殊分部时按不适用处理，或在检查项里补写。",
    ], 3):
        ws3.cell(i, 1, t).alignment = wrap
    ws3.column_dimensions["A"].width = 100
    wb.save(str(out))
    return True


# ---------- 命令 ----------

def options(a):
    raw = getattr(a, "today", None)
    today = parse_date(raw) if raw else date.today()
    if today is None:
        raise hk.UserError(f"--today 认不出：{raw}（写成 2026-12-07）")
    try:
        mc = Decimal(str(getattr(a, "min_cover", "60")))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--min-cover 要写数字：{getattr(a, 'min_cover', '')}")
    if mc < 0 or mc > 100:
        raise hk.UserError("--min-cover 要写 0–100 的百分数，比如 60")
    return {"today": today, "min_cover": mc}


def cmd_plan(a):
    opt = options(a)
    f1 = hk.need_file(a.proj, ".xlsx", ".xlsm", ".csv")
    f2 = hk.need_file(a.items, ".xlsx", ".xlsm", ".csv")
    proj, psch, pmode = load_project(f1, a.sheet)
    items, isch, hrow, cols = load_items(f2, a.item_sheet)
    if not items:
        raise hk.UserError(f"「{isch}」里只有表头，没有检查项；先跑 sample 看看表该怎么填")
    res = analyze(proj, items, opt)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "质量策划表.xlsx")
    xls2 = hk.new_path(out_dir / "检查清单.xlsx")
    xls3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {"note": (f"数据来源：{f1.name}（{pmode}）、{f2.name}（工作表「{isch}」）；"
                     f"基准日 {fmt_d(opt['today'])}；覆盖率要求 {opt['min_cover']}%。")}
    build_plan(xls1, res, meta)
    build_list(xls2, res, meta)
    build_sum(xls3, res, meta)

    print(f"读项目：{f1.name}（{pmode}）　读出：项目名称、结构类型、层数、建筑面积、工期天、质量目标、开工日")
    print(f"读检查项：{f2.name}（工作表「{isch}」）{len(items)} 条")
    print("认出列：" + "、".join(ITEM_CN[k] for k in ITEM_CN if k in cols))
    build_summary(res, meta)
    if res["issues"]:
        print_issues(res["issues"][:40])
        if len(res["issues"]) > 40:
            print(f"  …还有 {len(res['issues']) - 40} 条，看检查清单.xlsx 的问题清单")

    print("\n已生成：")
    print(f"  {xls1}")
    print("    策划总览 + 分部覆盖 + 控制点对照 + 口径说明")
    print(f"  {xls2}")
    print("    检查清单（逐条状态、逾期、覆盖了哪个控制点）+ 问题清单")
    print(f"  {xls3}")
    print("    总览 + 按分部 + 口径说明")
    print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def print_check_result(res, meta_line):
    print(meta_line)
    print(f"\n覆盖率 {pct_text(res['cover_rate'])}（要求 {res['min_cover']}%），"
          f"完成率 {pct_text(res['done_rate'])}（{res['done']}/{res['applicable']}），"
          f"逾期 {len(res['overdue'])} 条，责任人空缺 {len(res['no_owner'])} 条")
    low = [d for d in DIVISIONS if res["cov"][d]["rate"] is not None and res["cov"][d]["rate"] < res["min_cover"]]
    print("覆盖率不足的分部：" + ("、".join(low) if low else "没有"))
    print_issues(res["issues"])
    print("\n体检不改文件，也不出 Excel；要出三份表跑 plan。")


def cmd_check(a):
    if not a.proj:
        return check_self()
    opt = options(a)
    f1 = hk.need_file(a.proj, ".xlsx", ".xlsm", ".csv")
    if a.items:
        f2 = hk.need_file(a.items, ".xlsx", ".xlsm", ".csv")
        proj, psch, pmode = load_project(f1, a.sheet)
        items, isch, hrow, cols = load_items(f2, a.item_sheet)
        line = (f"体检：项目 {f1.name}（{pmode}），检查项 {f2.name}（工作表「{isch}」）{len(items)} 条，"
                f"基准日 {fmt_d(opt['today'])}")
    else:
        proj = {"name": "", "structure": "", "floors": None, "area": None, "days": None,
                "target": "", "start": None, "start_raw": ""}
        opt["no_proj"] = True
        items, isch, hrow, cols = load_items(f1, a.item_sheet)
        line = (f"体检：{f1.name}（工作表「{isch}」）{len(items)} 条检查项，基准日 {fmt_d(opt['today'])}；"
                "没给项目信息，工期、开工日、质量目标这几项查不了")
    if not items:
        raise hk.UserError(f"「{isch}」里只有表头，没有检查项")
    print("认出列：" + "、".join(ITEM_CN[k] for k in ITEM_CN if k in cols))
    res = analyze(proj, items, opt)
    print_check_result(res, line)
    return 0


def R(row, div, item, owner, plan, status):
    return mk_item(row, div, item, owner, plan, status)


def check_self():
    print("内置例子自检（工程质量策划检查表）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    proj = {"name": "测试楼", "structure": "砖混", "floors": 6, "area": Decimal("3200"),
            "days": Decimal("100"), "target": "合格", "start": date(2026, 1, 1), "start_raw": "2026-01-01"}
    opt = {"today": date(2026, 3, 1), "min_cover": Decimal("60")}

    print("\n例子 1：7 条检查项，含重复、不适用、状态不认识、分部不认识")
    items = [
        R(2, "地基基础", "地基验槽", "张三", "2026-01-10", "已完成"),
        R(3, "地基基础", "土方回填压实", "张三", "2026-01-20", "进行中"),
        R(4, "主体结构", "模板安装", "李四", "2026-01-15", "已完成"),
        R(5, "主体结构", "模板安装", "李四", "2026-01-25", "未开始"),
        R(6, "建筑装饰装修", "抹灰空鼓", "", "2026-02-05", "不适用"),
        R(7, "电气", "防雷接地电阻测试", "王五", "2025-12-30", "已验收"),
        R(8, "电梯", "井道验收", "赵六", "2026-02-10", "未开始"),
    ]
    r = analyze(proj, items, opt)
    ok(len(r["items"]) == 7, f"检查项 7 条（实际 {len(r['items'])}）")
    ok(r["applicable"] == 6, f"适用项 = 7 − 1 条不适用 = {r['applicable']}（应 6）")
    ok(r["done"] == 2, f"已完成 {r['done']} 条（应 2）")
    ok(r["done_rate"] == Decimal("33.3"), f"完成率 = 2 ÷ 6 = {pct_text(r['done_rate'])}（应 33.3%）")
    ok(len(r["overdue"]) == 4, f"逾期 4 条：01-20、01-25、2025-12-30、02-10（实际 {len(r['overdue'])}）")
    ok(len(r["no_owner"]) == 1, f"责任人空 1 条（实际 {len(r['no_owner'])}）")

    kinds = [x["what"] for x in r["issues"]]
    ok(any("不在枚举里" in w for w in kinds), "分部「电梯」不在枚举里 → ✘")
    ok(any("状态「已验收」不认识" in w for w in kinds), "状态「已验收」不认识 → ✘")
    ok(any("和上面第 4 行重复" in w for w in kinds), "第 5 行和第 4 行重复检查项 → ⚠")
    ok(any("早于开工日" in w for w in kinds), "2025-12-30 早于开工日 → ⚠")

    print("\n例子 2：覆盖率（检查项里出现的控制点 ÷ 内置控制点）")
    c = r["cov"]
    ok(c["地基基础"]["covered"] == 2 and c["地基基础"]["total"] == 10,
       f"地基基础覆盖 2 / 10（实际 {c['地基基础']['covered']}/{c['地基基础']['total']}）")
    ok(c["地基基础"]["rate"] == Decimal("20.0"), f"地基基础覆盖率 {pct_text(c['地基基础']['rate'])}（应 20.0%）")
    ok(c["主体结构"]["covered"] == 1 and c["主体结构"]["total"] == 12,
       "主体结构两条「模板安装」只算覆盖 1 个控制点（模板支撑体系）")
    ok(c["建筑装饰装修"]["covered"] == 1, "「抹灰空鼓」覆盖装饰装修的抹灰控制点（不适用也算写进策划了）")
    ok(r["total_cover"] == 5 and r["n_points"] == 83,
       f"合计覆盖 {r['total_cover']} / {r['n_points']}（应 5 / 83）")
    ok(r["cover_rate"] == Decimal("6.0"), f"总覆盖率 {pct_text(r['cover_rate'])}（应 6.0%）")

    print("\n例子 3：质量目标只做提示")
    ok(r["need"] == Decimal("60") and r["need_key"] == "合格", "目标「合格」→ 要求 60% 覆盖率")
    ok(r["target_match"] is False, "实际 6.0% < 60%，提示覆盖不够（不判错、不拦）")
    r2 = analyze({**proj, "target": "鲁班奖"}, items, opt)
    ok(r2["need"] == Decimal("90"), "目标「鲁班奖」→ 要求 90%")
    r3 = analyze({**proj, "target": "省优"}, items, opt)
    ok(r3["need"] == Decimal("75"), "目标「省优」→ 要求 75%")
    r4 = analyze({**proj, "target": "达到合同要求"}, items, opt)
    ok(r4["need"] == Decimal("60") and r4["need_key"] is None, "目标认不出时按合格 60% 比，并记下来")

    print("\n例子 4：低分部的覆盖率提醒、工期不是正数")
    ok(any(x["src"] == "覆盖率" and "地基基础" in x["what"] for x in r["issues"]),
       "地基基础 20% 低于 60% → ⚠ 覆盖率不足")
    bad = analyze({**proj, "days": Decimal("0")}, items, opt)
    ok(any("工期天是 0 天" in x["what"] for x in bad["issues"]), "工期 0 天 → ✘")
    nodate = analyze({**proj, "start": None, "start_raw": ""}, items, opt)
    ok(any("开工日" in x["what"] and "认不出" in x["what"] for x in nodate["issues"]),
       "开工日缺 → ⚠，并且不再报「早于开工」")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：覆盖率、完成率、逾期、责任人、分部、状态、重复、日期、目标阈值都对。")
    return 0


SAMPLE_PROJ = [
    ("项目名称", "滨江花园 3# 住宅楼"),
    ("结构类型", "框架剪力墙"),
    ("层数", 18),
    ("建筑面积", 21500),
    ("工期天", 420),
    ("质量目标", "优良"),
    ("开工日", "2026-03-01"),
]

SAMPLE_ITEMS = [
    ("地基基础", "地基验槽记录", "张建国", "2026-03-12", "已完成"),
    ("地基基础", "土方回填分层压实", "张建国", "2026-04-20", "已完成"),
    ("地基基础", "桩基低应变检测", "李明", "2026-04-05", "已完成"),
    ("地基基础", "地下防水层施工", "李明", "2026-05-10", "进行中"),
    ("地基基础", "基础钢筋隐蔽验收", "张建国", "2026-05-25", "未开始"),
    ("地基基础", "承台混凝土浇筑", "王强", "2026-05-30", "未开始"),
    ("主体结构", "模板支撑体系验收", "王强", "2026-07-10", "已完成"),
    ("主体结构", "钢筋原材进场复验", "赵红", "2026-06-20", "已完成"),
    ("主体结构", "钢筋连接接头检验", "赵红", "2026-07-15", "已完成"),
    ("主体结构", "混凝土配合比与开盘鉴定", "刘伟", "2026-07-20", "已完成"),
    ("主体结构", "混凝土试块留置", "刘伟", "2026-09-30", "进行中"),
    ("主体结构", "砌体灰缝与拉结筋", "陈刚", "2026-10-25", "未开始"),
    ("主体结构", "钢结构焊缝探伤", "孙磊", "2026-11-15", "未开始"),
    ("主体结构", "模板支撑体系验收", "王强", "2026-12-01", "未开始"),
    ("建筑装饰装修", "抹灰空鼓检查", "陈刚", "2027-01-15", "未开始"),
    ("建筑装饰装修", "门窗三性试验", "周敏", "2026-12-20", "未开始"),
    ("建筑装饰装修", "吊顶龙骨安装", "周敏", "2027-02-10", "未开始"),
    ("建筑装饰装修", "地面平整度检查", "陈刚", "2027-02-28", "未开始"),
    ("建筑装饰装修", "幕墙四性检测", "周敏", "2027-03-15", "未开始"),
    ("屋面", "屋面找坡与排水", "吴涛", "2027-03-20", "未开始"),
    ("屋面", "防水层施工与搭接", "吴涛", "2027-04-05", "未开始"),
    ("屋面", "屋面淋水试验", "吴涛", "2027-04-15", "未开始"),
    ("给排水", "给水管道水压试验", "郑霞", "2027-01-20", "未开始"),
    ("给排水", "排水管道通球试验", "郑霞", "2027-01-25", "未开始"),
    ("给排水", "卫生器具安装", "郑霞", "2027-02-20", "不适用"),
    ("给排水", "管道套管封堵", "郑霞", "2027-02-25", "未开始"),
    ("电气", "防雷接地电阻测试", "黄勇", "2026-12-10", "未开始"),
    ("电气", "桥架与线槽安装", "黄勇", "2026-12-28", "未开始"),
    ("电气", "管内穿线", "黄勇", "2027-01-10", "未开始"),
    ("电气", "开关插座安装", "", "2027-02-15", "未开始"),
    ("通风空调", "风管漏风试验", "马超", "2027-01-30", "未开始"),
    ("通风空调", "风机盘管试运转", "马超", "2027-02-28", "未开始"),
    ("通风空调", "冷凝水管坡度", "马超", "2027-03-10", "未开始"),
    ("消防", "消防管道水压试验", "何静", "2027-02-05", "未开始"),
    ("消防", "喷淋头安装", "何静", "2027-02-12", "未开始"),
    ("消防", "火灾报警系统布线", "何静", "2027-02-20", "未开始"),
    ("消防", "防火卷帘与防火门安装", "何静", "2027-03-05", "未开始"),
    ("消防", "灭火器配置", "", "2027-03-25", "未开始"),
    ("电梯", "电梯井道验收", "邹凯", "2026-04-15", "未开始"),
    ("电气", "配电箱安装", "黄勇", "2026-02-20", "已完成"),
    ("消防", "消防联动调试", "何静", "2026-02-25", "未开始"),
    ("主体结构", "结构实体保护层检测", "刘伟", "2026-11-30", "已验收"),
    ("给排水", "水箱满水试验", "郑霞", "2026-11-20", "已完成"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    p1 = hk.new_path(out_dir / "项目信息.xlsx")
    p2 = hk.new_path(out_dir / "检查项.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "项目信息"
    ws["A1"] = "项目基本信息（示例，名称和人名都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    for i, (k, v) in enumerate(SAMPLE_PROJ, 3):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v)
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 30
    wb.save(str(p1))

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "检查项"
    ws2["A1"] = "检查项（示例，故意留了问题，跑 plan / check 能看出来）"
    ws2["A1"].font = Font(bold=True, size=12)
    head = ["分部", "检查项", "责任人", "计划完成", "状态"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ITEMS, 4):
        for j, v in enumerate(r, 1):
            ws2.cell(i, j, v)
    for j, w in enumerate([16, 30, 12, 14, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A4"

    ws3 = wb2.create_sheet("说明")
    ws3["A1"] = "这份示例故意留了这些情况"
    ws3["A1"].font = Font(bold=True, size=12)
    lines = [
        "43 条检查项，八个分部都有，从开工排到 2027 年 4 月（工期 420 天）；表头在第 3 行，数据从第 4 行开始。",
        "第 17 行和第 10 行重复（主体结构「模板支撑体系验收」）→ 报重复检查项。",
        "第 42 行分部写「电梯」→ 不在八个分部里，报 ✘。",
        "第 45 行状态写「已验收」→ 不认识，报 ✘；这条也逾期了。",
        "第 43、44 行计划完成早于开工日 2026-03-01 → 报 ⚠。",
        "第 33、41 行责任人空着 → 报 ⚠。",
        "第 28 行标不适用（精装移交，卫生器具不在总包范围）。",
        "跑 plan 项目信息.xlsx 检查项.xlsx --today 2026-12-07 看覆盖率、逾期和问题清单。",
    ]
    for i, t in enumerate(lines, 3):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 76
    wb2.save(str(p2))

    print(f"已存：{p1}（项目信息 7 项）")
    print(f"已存：{p2}（检查项 43 条 + 说明）")
    print("故意留的：重复检查项 1 组、分部不认识 1 条、状态不认识 1 条、"
          "日期早于开工 2 条、责任人空 2 条、不适用 1 条。")
    print("\n接着跑：plan 项目信息.xlsx 检查项.xlsx --today 2026-12-07")
    print("　　　　check 项目信息.xlsx 检查项.xlsx --today 2026-12-07　（只看问题，不出文件）")
    print("　　　　check　（内置例子自检）")
    return 0


def cmd_doctor():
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
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    from decimal import Decimal as _D
    if _D("0.1") + _D("0.2") != _D("0.3"):
        ok = False
        print("Decimal 算得不对，Python 环境有问题")
    print(f"内置控制点 {N_POINTS} 个，八个分部：" + "、".join(f"{d} {len(QC[d])}" for d in DIVISIONS))
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="jzgc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = cmd_doctor

    c = s.add_parser("plan", help="比对内置控制点算覆盖率，算完成率、逾期，出质量策划表、检查清单、汇总")
    c.add_argument("proj", help="项目信息表（xlsx / csv）")
    c.add_argument("items", help="检查项表（xlsx / csv）")
    c.add_argument("--sheet", help="项目信息在 Excel 里的工作表名")
    c.add_argument("--item-sheet", help="检查项在 Excel 里的工作表名")
    c.add_argument("--today", help="逾期按哪天算，默认今天，比如 2026-12-07")
    c.add_argument("--min-cover", default="60", help="覆盖率低于多少算不足，默认 60（百分数）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检（只报问题，不改文件）")
    c.add_argument("proj", nargs="?", help="项目信息表；也可以直接给检查项表")
    c.add_argument("items", nargs="?", help="检查项表（项目信息单独一个文件时才填）")
    c.add_argument("--sheet")
    c.add_argument("--item-sheet")
    c.add_argument("--today", help="逾期按哪天算，默认今天")
    c.add_argument("--min-cover", default="60", help="覆盖率低于多少算不足，默认 60")

    c = s.add_parser("sample", help="造示例项目信息和检查项，故意留 6 类问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
