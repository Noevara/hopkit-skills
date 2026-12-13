"""装修预算：按房间尺寸算地面、墙面、刷漆、墙砖、防水、踢脚线、吊顶的面积和地砖块数、乳胶漆桶数，
出带公式的预算 Excel（施工、主材、定制和成品、管理费、不可预见费，单价随时改）；按户型估一张房间表；
核对装修报价单：金额算错、合计对不上、常漏项、按实际结算、不含项、没写品牌、单价离谱、面积报多。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import csv
import math
import re
import sys
from pathlib import Path

import hk_route as hk
import interior_rules as R

HEAD = ["房间", "类型", "长 (m)", "宽 (m)", "高 (m)", "门 (个)", "窗 (个)", "地面", "砖规格 (mm)", "墙面", "吊顶",
        "面积（不规则房间填）", "周长（不规则房间填）", "开关插座 (个)"]
FILL = "FCE4D6"


def show(issues, indent="  "):
    for lv, msg, tip in issues:
        print(f"{indent}{lv} {msg}" + (f"：{tip}" if tip else ""))


def up(x):
    return math.ceil(round(x, 6))


def num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "").replace("元", "")
    m = re.match(r"^-?\d+(?:\.\d+)?", s)
    return float(m[0]) if m else None


def read_rows(path):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".txt")
    if f.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(f, data_only=True, read_only=True)
        rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
        wb.close()
    else:
        text = hk.read_text(f)
        delim = "\t" if text.count("\t") > text.count(",") else ","
        rows = list(csv.reader(text.splitlines(), delimiter=delim))
    return f, [["" if c is None else c for c in r] for r in rows]


def find_head(rows, judge, need=2):
    for i, r in enumerate(rows[:15]):
        cols = {}
        for j, c in enumerate(r):
            k = judge(re.sub(r"\s+", "", str(c)))
            if k and k not in cols:
                cols[k] = j
        if len(cols) >= need:
            return i, cols
    return None, {}


# ---------------------------------------------------------------- 房间表

def room_col(h):
    h = re.sub(r"[（(].*?[)）]", "", h)
    if h in ("房间", "名称", "空间", "房间名", "位置", "房间名称"):
        return "name"
    if "类型" in h or h == "功能":
        return "type"
    if h.startswith("长") or h == "长度":
        return "L"
    if h.startswith("宽") or h == "宽度":
        return "W"
    if h.startswith("高") or h in ("层高", "净高"):
        return "H"
    if "规格" in h:
        return "spec"
    if "开关" in h or "插座" in h:
        return "sock"
    if h.startswith("门"):
        return "door"
    if h.startswith("窗"):
        return "win"
    if "地面" in h or h == "地":
        return "floor"
    if "墙面" in h:
        return "wall"
    if "吊顶" in h:
        return "ceil"
    if "面积" in h:
        return "area"
    if "周长" in h:
        return "perim"
    return None


def type_of(name, given):
    g = str(given or "").strip()
    for t in R.TYPES:
        if g and t in g:
            return t
    for t, words in R.TYPE_WORDS:
        if any(x in (g or str(name)) for x in words):
            return t
    for t, words in R.TYPE_WORDS:
        if any(x in str(name) for x in words):
            return t
    return None


def parse_spec(s):
    m = re.search(r"(\d+(?:\.\d+)?)\s*[x×*X/]\s*(\d+(?:\.\d+)?)", str(s or ""))
    if not m:
        return 0, 0
    a, b = float(m[1]), float(m[2])
    if max(a, b) < 200:  # 写的是厘米
        a, b = a * 10, b * 10
    return int(round(a)), int(round(b))


def norm_floor(s, t):
    s = str(s or "").strip()
    if not s:
        return R.DEFAULT[t][0]
    if re.search(r"砖|石|岩板|瓷", s):
        return "瓷砖"
    if "地板" in s or "SPC" in s.upper() or "木" in s:
        return "木地板"
    return "其他"


def norm_wall(s, t):
    s = str(s or "").strip()
    if not s:
        return R.DEFAULT[t][2]
    return "墙砖" if re.search(r"砖|瓷|岩板|石材", s) else "乳胶漆"


def norm_ceil(s, t):
    s = str(s if s is not None else "").strip()
    if not s:
        return R.DEFAULT[t][3]
    return "无" if re.search(r"^(无|否|不|没|N|n|0)", s) else "有"


def read_rooms(path):
    f, rows = read_rows(path)
    hi, cols = find_head(rows, room_col, 3)
    if hi is None or "name" not in cols:
        raise hk.UserError(f"{f.name} 没认出表头：第一行写 房间、长、宽、高、门、窗、地面……（可以先 sample 出一份照着填）")
    issues, rooms, unit_note = [], [], False
    for r in rows[hi + 1:]:
        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else ""
        name = str(g("name")).strip()
        if not name or re.search(r"合计|总计|小计", name):
            continue
        if (len(name) > 12 or re.search(r"[：；。]", name)) and not any(num(g(k)) for k in ("L", "W", "area")):
            continue  # 表格下面的说明文字
        t = type_of(name, g("type"))
        unknown = not t
        t = t or "卧室"
        d = R.DEFAULT[t]
        L, W, H, A, Pm = (num(g(k)) for k in ("L", "W", "H", "area", "perim"))
        vals = []
        for v in (L, W, H, Pm):
            if v and v >= 1000:
                v, unit_note = v / 1000, True
            elif v and v >= 30:
                v, unit_note = v / 100, True
            vals.append(v)
        L, W, H, Pm = vals
        if A and A > 300:
            issues.append(("提醒", f"「{name}」面积 {A:g}", "单位应该是 m²，看看是不是写错了"))
        if not (A and A > 0) and not (L and W):
            issues.append(("✘", f"「{name}」没有长宽，也没有面积", "量一下补上"))
            continue
        if unknown:
            issues.append(("提醒", f"「{name}」看不出是什么房间", "按卧室算；类型写 客厅、餐厅、卧室、书房、厨房、卫生间、阳台、过道、衣帽间"))
        if H is None or H == 0:
            H = 2.8
        elif not 2.2 <= H <= 5:
            issues.append(("提醒", f"「{name}」高 {H:g} m", "一般住宅净高 2.6～3.0 m，看看是不是写错了"))
        fl = norm_floor(g("floor"), t)
        sa, sb = parse_spec(g("spec")) if str(g("spec")).strip() else parse_spec(d[1])
        if fl == "瓷砖" and not sa:
            sa, sb = parse_spec(d[1] or "800x800")
        if fl != "瓷砖":
            sa = sb = 0
        wall = norm_wall(g("wall"), t)
        if re.search(r"墙布|壁纸|墙纸", str(g("wall"))):
            issues.append(("提醒", f"「{name}」贴墙布 / 壁纸", "基层按乳胶漆算了，墙布另外报价"))
        if t == "卫生间" and fl == "木地板":
            issues.append(("提醒", f"「{name}」卫生间铺木地板", "容易泡水，一般铺防滑砖"))
        door = num(g("door")) if str(g("door")).strip() != "" else d[4]
        win = num(g("win")) if str(g("win")).strip() != "" else d[5]
        sock = num(g("sock")) if str(g("sock")).strip() != "" else d[6]
        area = A if A and A > 0 else L * W
        if t in ("卧室", "书房") and area > 40:
            issues.append(("提醒", f"「{name}」{area:.1f} m²", "卧室这么大少见，看看长宽单位"))
        rooms.append({"name": name, "type": t, "L": L or 0, "W": W or 0, "H": H, "door": door or 0, "win": win or 0, "floor": fl,
                      "sa": sa, "sb": sb, "wall": wall, "ceil": norm_ceil(g("ceil"), t), "A": A or 0, "P": Pm or 0, "sock": sock or 0})
    if unit_note:
        issues.insert(0, ("提醒", "有的尺寸写成了厘米或毫米", "已换成米"))
    if not rooms:
        raise hk.UserError(f"{f.name} 里没读到房间")
    return f, rooms, issues


def p(name):
    return R.pval(name)


def calc_room(r):
    dw, dh, wa = p("门宽"), p("门高"), p("每扇窗面积")
    O = r["A"] if r["A"] > 0 else r["L"] * r["W"]
    P = r["P"] if r["P"] > 0 else (2 * (r["L"] + r["W"]) if r["L"] * r["W"] > 0 else 4 * math.sqrt(O))
    Q = max(0, P * r["H"] - r["door"] * dw * dh - r["win"] * wa)
    Rr = (0 if r["wall"] == "墙砖" else Q) + (0 if r["ceil"] == "有" else O)
    S = max(0, P * (r["H"] - (p("吊顶下沉") if r["ceil"] == "有" else 0)) - r["door"] * dw * dh - r["win"] * wa) if r["wall"] == "墙砖" else 0
    lo, hi_ = p("普通墙面防水高"), p("淋浴区防水高")
    if r["type"] == "卫生间":
        T = O + P * lo + p("每个卫生间淋浴区墙长") * (hi_ - lo)
    elif r["type"] in ("厨房", "阳台"):
        T = O + P * lo
    else:
        T = 0
    U = 0 if r["wall"] == "墙砖" else max(0, P - r["door"] * dw)
    V = O if r["ceil"] == "有" else 0
    if r["floor"] == "瓷砖" and r["sa"] * r["sb"] > 0:
        loss = p("大板损耗") if max(r["sa"], r["sb"]) >= 1200 else p("地砖损耗")
        Wk = up(O * (1 + loss) / (r["sa"] * r["sb"] / 1e6))
    else:
        Wk = 0
    Y = (r["L"] + r["W"] - 0.6 if r["L"] * r["W"] > 0 else 2 * math.sqrt(O) - 0.6) if r["type"] == "厨房" else 0
    return {"O": O, "P": P, "Q": Q, "R": Rr, "S": S, "T": T, "U": U, "V": V, "W": Wk, "Y": Y}


def totals(rooms, area=None):
    cs = [calc_room(r) for r in rooms]
    s = lambda k, cond=lambda r: True: sum(c[k] for r, c in zip(rooms, cs) if cond(r))  # noqa: E731
    k = {}
    k["地面积"] = s("O")
    k["建筑面积"] = area if area else round(k["地面积"] / 0.8, 1)
    k["防水面积"] = s("T")
    k["木地板面积"] = s("O", lambda r: r["floor"] == "木地板")
    k["地砖面积"] = s("O", lambda r: r["floor"] == "瓷砖")
    k["墙砖面积"] = s("S")
    k["刷漆面积"] = s("R")
    kw = lambda r: r["type"] in ("厨房", "卫生间")  # noqa: E731
    k["厨卫吊顶面积"] = s("V", kw)
    k["其他吊顶面积"] = s("V") - k["厨卫吊顶面积"]
    k["瓷砖面积合计"] = k["地砖面积"] + k["墙砖面积"]
    k["立管"] = sum(1 for r in rooms if kw(r))
    k["门"] = sum(r["door"] for r in rooms)
    k["窗"] = sum(r["win"] for r in rooms)
    k["地砖块数"] = s("W")
    k["地砖用量"] = sum(c["W"] * r["sa"] * r["sb"] for r, c in zip(rooms, cs)) / 1e6
    wsz = p("墙砖长") * p("墙砖宽") / 1e6
    k["墙砖块数"] = up(k["墙砖面积"] * (1 + p("墙砖损耗")) / wsz) if k["墙砖面积"] else 0
    k["墙砖用量"] = k["墙砖块数"] * wsz
    k["木地板用量"] = k["木地板面积"] * (1 + p("木地板损耗"))
    k["面漆桶"] = up(k["刷漆面积"] / p("每桶面漆"))
    k["底漆桶"] = up(k["刷漆面积"] / p("每桶底漆"))
    k["腻子袋"] = up(k["刷漆面积"] / p("每袋腻子"))
    k["踢脚线"] = s("U")
    k["踢脚线根"] = up(k["踢脚线"] * 1.05 / p("踢脚线每根长"))
    k["防水涂料"] = up(k["防水面积"] * p("防水涂料"))
    k["室内门"] = k["门"] - sum(r["door"] for r in rooms if r["type"] == "阳台")
    k["橱柜延米"] = s("Y")
    k["衣柜投影"] = sum(1 for r in rooms if r["type"] == "卧室") * p("每间卧室衣柜投影面积")
    k["卫生间"] = sum(1 for r in rooms if r["type"] == "卫生间")
    k["开关插座"] = sum(r["sock"] for r in rooms)
    k["房间"] = len(rooms)
    k["窗帘"] = sum(r["win"] for r in rooms if r["type"] in ("客厅", "卧室", "书房"))
    k["一"] = 1
    return cs, k


# 材料用量表：键、名称、单位、Excel 公式（{c} 换成列区间）
MAT = [
    ("地面积", "地面面积合计", "m²", "SUM({O})"),
    ("建筑面积", "建筑面积", "m²", "IF(参数!$B${p建筑面积}>0,参数!$B${p建筑面积},ROUND(SUM({O})/0.8,1))"),
    ("地砖面积", "铺地砖面积", "m²", "SUMIF({H},\"瓷砖\",{O})"),
    ("地砖块数", "地砖块数（含损耗）", "块", "SUM({W})"),
    ("地砖用量", "地砖用量（按块数折算）", "m²", "SUMPRODUCT({W},{I},{J})/1000000"),
    ("木地板面积", "铺木地板面积", "m²", "SUMIF({H},\"木地板\",{O})"),
    ("木地板用量", "木地板用量（含损耗）", "m²", "{r木地板面积}*(1+参数!$B${p木地板损耗})"),
    ("墙砖面积", "贴墙砖面积", "m²", "SUM({S})"),
    ("墙砖块数", "墙砖块数（含损耗）", "块", "IF({r墙砖面积}>0,ROUNDUP({r墙砖面积}*(1+参数!$B${p墙砖损耗})/(参数!$B${p墙砖长}*参数!$B${p墙砖宽}/1000000),0),0)"),
    ("墙砖用量", "墙砖用量（按块数折算）", "m²", "{r墙砖块数}*参数!$B${p墙砖长}*参数!$B${p墙砖宽}/1000000"),
    ("瓷砖面积合计", "瓷砖面积合计（美缝）", "m²", "{r地砖面积}+{r墙砖面积}"),
    ("刷漆面积", "墙顶面刷漆面积", "m²", "SUM({R})"),
    ("面漆桶", "乳胶漆面漆（5L）", "桶", "ROUNDUP({r刷漆面积}/参数!$B${p每桶面漆},0)"),
    ("底漆桶", "底漆（5L）", "桶", "ROUNDUP({r刷漆面积}/参数!$B${p每桶底漆},0)"),
    ("腻子袋", "腻子（20kg）", "袋", "ROUNDUP({r刷漆面积}/参数!$B${p每袋腻子},0)"),
    ("防水面积", "防水面积", "m²", "SUM({T})"),
    ("防水涂料", "防水涂料", "kg", "ROUNDUP({r防水面积}*参数!$B${p防水涂料},0)"),
    ("踢脚线", "踢脚线长度", "m", "SUM({U})"),
    ("踢脚线根", "踢脚线根数（含 5% 损耗）", "根", "ROUNDUP({r踢脚线}*1.05/参数!$B${p踢脚线每根长},0)"),
    ("厨卫吊顶面积", "厨卫吊顶面积", "m²", "SUMIF({B},\"厨房\",{V})+SUMIF({B},\"卫生间\",{V})"),
    ("其他吊顶面积", "其他房间吊顶面积", "m²", "SUM({V})-{r厨卫吊顶面积}"),
    ("立管", "要包的立管（每个厨卫按 1 根）", "根", "COUNTIF({B},\"厨房\")+COUNTIF({B},\"卫生间\")"),
    ("门", "门洞（过门石）", "个", "SUM({F})"),
    ("窗", "窗（窗台石）", "个", "SUM({G})"),
    ("室内门", "室内门（不含阳台）", "樘", "SUM({F})-SUMIF({B},\"阳台\",{F})"),
    ("橱柜延米", "橱柜（按 L 形估）", "延米", "SUM({Y})"),
    ("衣柜投影", "衣柜投影面积", "m²", "COUNTIF({B},\"卧室\")*参数!$B${p每间卧室衣柜投影面积}"),
    ("卫生间", "卫生间", "个", "COUNTIF({B},\"卫生间\")"),
    ("开关插座", "开关插座", "个", "SUM({X})"),
    ("房间", "房间", "间", "COUNTA({A})"),
    ("窗帘", "窗帘（客厅、卧室、书房的窗）", "扇", "SUMIF({B},\"客厅\",{G})+SUMIF({B},\"卧室\",{G})+SUMIF({B},\"书房\",{G})"),
    ("一", "（自己填的项目）", "", "1"),
]


def price(base, cat, tier, city):
    lab, mat = R.TIER[tier]
    f = (lab if cat in R.LABOR else mat) * R.CITY[city]
    v = base * f
    return int(round(v / 5) * 5) if v >= 20 else round(v, 1)


def write_budget(out, rooms, tier, city, area):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    bold, fill = Font(bold=True), PatternFill("solid", fgColor=FILL)
    inp = PatternFill("solid", fgColor="FFF2CC")

    def header(ws, row, widths):
        ws.append(row)
        for c in ws[ws.max_row]:
            c.font, c.fill = bold, fill
        for i, wd in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = wd
        ws.freeze_panes = "A2"

    # 预算
    bs = wb.active
    bs.title = "预算"
    # 参数
    ps = wb.create_sheet("参数")
    header(ps, ["参数", "值", "说明"], [30, 10, 40])
    for name, v, note in R.PARAMS:
        if name.startswith("建筑面积"):
            v = area or 0
        ps.append([name, v, note])
        ps.cell(ps.max_row, 2).fill = inp
    ps.append([])
    ps.append(["黄色格子都能改，改完预算自动重算。"])
    pr = {k: v for k, v in R.P_ROW.items()}

    # 房间工程量
    rs = wb.create_sheet("房间工程量")
    cols = HEAD[:13] + ["地面积", "周长", "墙净面积", "刷漆面积", "墙砖面积", "防水面积", "踢脚线 (m)", "吊顶面积", "地砖块数",
                        "开关插座 (个)", "橱柜延米"]
    header(rs, cols, [10, 8, 7, 7, 7, 7, 7, 8, 8, 8, 6, 10, 10] + [9] * 12)
    rs.cell(1, 9).value, rs.cell(1, 10).value = "砖长 (mm)", "砖宽 (mm)"
    n = len(rooms)
    P_ = lambda k: f"参数!$B${pr[k]}"  # noqa: E731
    for i, r in enumerate(rooms, 2):
        rs.append([r["name"], r["type"], r["L"] or None, r["W"] or None, r["H"], r["door"], r["win"], r["floor"], r["sa"] or None,
                   r["sb"] or None, r["wall"], r["ceil"], r["A"] or None])
        rs.cell(i, 14).value = r["P"] or None
        f = {
            15: f"=IF(M{i}>0,M{i},C{i}*D{i})",
            16: f"=IF(N{i}>0,N{i},IF(C{i}*D{i}>0,2*(C{i}+D{i}),4*SQRT(O{i})))",
            17: f"=MAX(0,P{i}*E{i}-F{i}*{P_('门宽')}*{P_('门高')}-G{i}*{P_('每扇窗面积')})",
            18: f"=IF(K{i}=\"墙砖\",0,Q{i})+IF(L{i}=\"有\",0,O{i})",
            19: f"=IF(K{i}=\"墙砖\",MAX(0,P{i}*(E{i}-IF(L{i}=\"有\",{P_('吊顶下沉')},0))-F{i}*{P_('门宽')}*{P_('门高')}-G{i}*{P_('每扇窗面积')}),0)",
            20: f"=IF(B{i}=\"卫生间\",O{i}+P{i}*{P_('普通墙面防水高')}+{P_('每个卫生间淋浴区墙长')}*({P_('淋浴区防水高')}-{P_('普通墙面防水高')}),"
                f"IF(OR(B{i}=\"厨房\",B{i}=\"阳台\"),O{i}+P{i}*{P_('普通墙面防水高')},0))",
            21: f"=IF(K{i}=\"墙砖\",0,MAX(0,P{i}-F{i}*{P_('门宽')}))",
            22: f"=IF(L{i}=\"有\",O{i},0)",
            23: f"=IF(AND(H{i}=\"瓷砖\",I{i}*J{i}>0),ROUNDUP(O{i}*(1+IF(MAX(I{i},J{i})>=1200,{P_('大板损耗')},{P_('地砖损耗')}))/(I{i}*J{i}/1000000),0),0)",
            25: f"=IF(B{i}=\"厨房\",IF(C{i}*D{i}>0,C{i}+D{i}-0.6,2*SQRT(O{i})-0.6),0)",
        }
        for c, v in f.items():
            rs.cell(i, c).value = v
            rs.cell(i, c).number_format = "0.00" if c not in (23,) else "0"
        rs.cell(i, 24).value = r["sock"]
        for c in list(range(1, 15)) + [24]:
            rs.cell(i, c).fill = inp
    last = n + 1
    rng = {c: f"房间工程量!${c}$2:${c}${last}" for c in "ABCDEFGHIJKLMNOPQRSTUVWXY"}
    rs.append([])
    rs.append(["黄色是填的（可以改、可以加行，加行后把公式往下拖，并把「材料用量」里的区间改大）；地面写 瓷砖 / 木地板 / 其他，墙面写 乳胶漆 / 墙砖，吊顶写 有 / 无。"])

    # 材料用量
    ms = wb.create_sheet("材料用量")
    header(ms, ["键", "项目", "数量", "单位"], [4, 30, 12, 8])
    ms.column_dimensions["A"].hidden = True
    mrow = {}
    for j, (key, label, unit, fm) in enumerate(MAT, 2):
        mrow[key] = j
    for key, label, unit, fm in MAT:
        txt = fm
        for c in rng:
            txt = txt.replace("{" + c + "}", rng[c])
        txt = re.sub(r"\{r(.+?)\}", lambda m: f"C{mrow[m[1]]}", txt)
        txt = re.sub(r"\{p(.+?)\}", lambda m: str(pr[m[1]]), txt)
        ms.append([key, label, "=" + txt, unit])
        ms.cell(ms.max_row, 3).number_format = "0" if unit in ("块", "桶", "袋", "根", "个", "樘", "间", "扇", "kg") else "0.00"

    # 预算
    header(bs, ["分类", "项目", "单位", "数量", "单价（元）", "金额（元）", "说明"], [12, 34, 6, 10, 11, 12, 38])
    sub = {}
    cats = list(dict.fromkeys(b[0] for b in R.BUDGET))
    for cat in cats:
        start = bs.max_row + 1
        for c_, item, unit, key, base, note in R.BUDGET:
            if c_ != cat:
                continue
            i = bs.max_row + 1
            bs.append([cat, item, unit, f"=材料用量!C{mrow[key]}", price(base, cat, tier, city), f"=D{i}*E{i}", note])
            bs.cell(i, 4).number_format = "0.00"
            bs.cell(i, 5).fill = inp
            bs.cell(i, 6).number_format = "#,##0"
        end = bs.max_row
        i = end + 1
        bs.append([cat, "小计", "", "", "", f"=SUM(F{start}:F{end})", ""])
        for c in bs[i]:
            c.font = bold
        bs.cell(i, 6).number_format = "#,##0"
        sub[cat] = i
    i = bs.max_row + 1
    bs.append(["费用", "管理费（按施工小计）", "", f"=F{sub['施工']}", 0.08, f"=D{i}*E{i}", "装修公司一般收 5%～10%，自己找工长可以不算"])
    mg = i
    i += 1
    bs.append(["费用", "不可预见费", "", "=" + "+".join(f"F{sub[c]}" for c in cats) + f"+F{mg}", 0.1, f"=D{i}*E{i}",
               "增项、涨价、返工，留 10% 左右"])
    ub = i
    for r_ in (mg, ub):
        bs.cell(r_, 4).number_format = "#,##0"
        bs.cell(r_, 5).number_format = "0%"
        bs.cell(r_, 5).fill = inp
        bs.cell(r_, 6).number_format = "#,##0"
    i += 1
    bs.append(["合计", "", "", "", "", "=" + "+".join(f"F{sub[c]}" for c in cats) + f"+F{mg}+F{ub}", ""])
    tot = i
    i += 1
    bs.append(["合计", "每平米（按建筑面积）", "元/m²", f"=材料用量!C{mrow['建筑面积']}", "", f"=F{tot}/D{i}", ""])
    for r_ in (tot, i):
        for c in bs[r_]:
            c.font = bold
        bs.cell(r_, 6).number_format = "#,##0"
    bs.append([])
    bs.append(["", f"单价是{city}城市{tier}的参考价，拿到报价后把黄色的单价改成实际的，金额自动重算。"])
    bs.append(["", "没算进去的：" + "、".join(R.ALSO)])
    for row in bs.iter_rows(min_row=2):
        row[6].alignment = Alignment(wrap_text=True, vertical="top")
    wb.move_sheet("房间工程量", offset=-1)
    wb.move_sheet("材料用量", offset=-1)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return mrow


def budget_numbers(k, tier, city):
    rows, sub = [], {}
    for cat, item, unit, key, base, note in R.BUDGET:
        pr = price(base, cat, tier, city)
        amt = k[key] * pr
        rows.append((cat, item, unit, k[key], pr, amt))
        sub[cat] = sub.get(cat, 0) + amt
    mg = sub.get("施工", 0) * 0.08
    ub = (sum(sub.values()) + mg) * 0.1
    return rows, sub, mg, ub, sum(sub.values()) + mg + ub


def cmd_calc(a):
    f, rooms, issues = read_rooms(a.file)
    tier = tier_of(a.tier)
    city = city_of(a.city)
    cs, k = totals(rooms, a.area)
    print(f"【{f.name}】{len(rooms)} 间，地面合计 {k['地面积']:.1f} m²，建筑面积 {k['建筑面积']:g} m²" +
          ("" if a.area else "（没给，按地面 ÷ 0.8 估；加 --area 写准）"))
    show(issues)
    print("\n  房间      地面   刷漆   墙砖   防水  踢脚线  地砖块")
    for r, c in zip(rooms, cs):
        print(f"  {r['name']:<6}{c['O']:>7.1f}{c['R']:>7.1f}{c['S']:>7.1f}{c['T']:>7.1f}{c['U']:>7.1f}{c['W']:>7d}")
    print("\n  材料：" + "；".join([
        f"地砖 {k['地砖块数']} 块（{k['地砖用量']:.1f} m²）" if k["地砖块数"] else "",
        f"墙砖 {k['墙砖块数']} 块（{k['墙砖用量']:.1f} m²）" if k["墙砖块数"] else "",
        f"木地板 {k['木地板用量']:.1f} m²" if k["木地板用量"] else "",
        f"面漆 {k['面漆桶']} 桶、底漆 {k['底漆桶']} 桶、腻子 {k['腻子袋']} 袋",
        f"踢脚线 {k['踢脚线根']} 根", f"防水涂料 {k['防水涂料']} kg"]).replace("；；", "；").strip("；"))
    rows, sub, mg, ub, tot = budget_numbers(k, tier, city)
    print(f"\n  预算（{city}城市、{tier}，参考价）：")
    for cat, v in sub.items():
        if v:
            print(f"    {cat}：{v:,.0f} 元")
    print(f"    管理费 8%：{mg:,.0f} 元；不可预见 10%：{ub:,.0f} 元")
    print(f"    合计约 {tot:,.0f} 元，每平米约 {tot / k['建筑面积']:,.0f} 元（不含家电家具）")
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_name(f.stem + "-预算.xlsx"))
    write_budget(out, rooms, tier, city, a.area)
    print("\n  提醒 没算进去：" + "、".join(R.ALSO))
    print("  提醒 单价是参考价，拿到报价后在 Excel 里改黄色的单价；水电按实际米数结算的要谈好封顶价")
    print(f"\n预算表：{out}（预算、房间工程量、材料用量、参数四页，全是公式，改尺寸、单价都会重算）")
    return 1 if any(x[0] == "✘" for x in issues) else 0


def tier_of(s):
    for k in R.TIER:
        if s and (k in s or s in k):
            return k
    if s and re.search(r"简|经济|低", s):
        return "简装"
    if s and re.search(r"高|豪", s):
        return "高档"
    if s and s not in ("中", "中等"):
        raise hk.UserError(f"档次写 简装、中档、高档（不认识「{s}」）")
    return "中档"


def city_of(s):
    if not s:
        return "二线"
    for k in sorted(R.CITY, key=len, reverse=True):
        if k in s:
            return k
    big = {"北京": "一线", "上海": "一线", "广州": "一线", "深圳": "一线", "杭州": "新一线", "成都": "新一线", "南京": "新一线",
           "武汉": "新一线", "苏州": "新一线", "西安": "新一线", "重庆": "新一线", "天津": "新一线", "长沙": "新一线",
           "郑州": "新一线", "东莞": "新一线", "青岛": "新一线", "宁波": "新一线", "合肥": "新一线", "佛山": "新一线"}
    for c, lv in big.items():
        if c in s:
            return lv
    if re.search(r"县|镇|乡", s):
        return "四线"
    if s.endswith("市") or len(s) <= 4:
        return "三线"
    raise hk.UserError(f"城市写 一线、新一线、二线、三线、四线，或者写城市名（不认识「{s}」）")


# ---------------------------------------------------------------- 按户型估房间表

CN = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6}


def layout_rooms(layout, area, height):
    def cnt(ch, d):
        m = re.search(r"([一二两三四五六\d])\s*" + ch, layout)
        return (int(m[1]) if m[1].isdigit() else CN[m[1]]) if m else d
    bed, hall, bath = cnt("室|房", 2), cnt("厅", 1), cnt("卫", 1)
    bal = cnt("阳台", 1)
    if not (1 <= bed <= 6 and 0 <= hall <= 3 and 1 <= bath <= 4):
        raise hk.UserError(f"户型「{layout}」不像住宅：写成 3室2厅2卫")
    inner = area * 0.78
    plan = [("客厅", "客厅", 22 if hall < 2 else 20)]
    if hall >= 2:
        plan.append(("餐厅", "餐厅", 9))
    for i in range(bed):
        plan.append(("主卧" if i == 0 else f"次卧{i}" if bed > 2 else "次卧", "卧室", 15 if i == 0 else 11))
    plan.append(("厨房", "厨房", 7))
    for i in range(bath):
        plan.append(("主卫" if bath > 1 and i == 0 else f"卫生间{i + 1}" if bath > 1 else "卫生间", "卫生间", 5 if i == 0 else 4))
    for i in range(bal):
        plan.append(("阳台" if bal == 1 else f"阳台{i + 1}", "阳台", 6))
    plan.append(("过道", "过道", 4 + bed))
    tw = sum(x[2] for x in plan)
    ratio = {"客厅": 1.4, "餐厅": 1.2, "卧室": 1.2, "厨房": 1.6, "卫生间": 1.5, "阳台": 3.0, "过道": 4.0}
    out = []
    for name, t, wgt in plan:
        A = inner * wgt / tw
        L = round(math.sqrt(A * ratio[t]), 1)
        W = round(A / L, 1)
        d = R.DEFAULT[t]
        out.append([name, t, L, W, height, d[4], d[5], d[0], d[1], d[2], d[3], None, None, d[6]])
    return out


def write_rooms(out, rows, note):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "房间"
    ws.append(HEAD)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor=FILL)
    for r in rows:
        ws.append(r)
    for i, wd in enumerate([10, 8, 7, 7, 7, 7, 7, 8, 12, 8, 6, 14, 14, 12]):
        ws.column_dimensions[chr(65 + i)].width = wd
    ws.freeze_panes = "A2"
    ws.append([])
    ws.append([note])
    ws.append(["地面写 瓷砖 / 木地板 / 其他；墙面写 乳胶漆 / 墙砖；吊顶写 有 / 无；L 形等不规则房间填面积和周长，长宽可以空着。"])
    wb.save(out)


def cmd_rooms(a):
    rows = layout_rooms(a.layout, a.area, a.height)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"房间表-{re.sub(r'[^0-9A-Za-z一-鿿]', '', a.layout)}.xlsx")
    write_rooms(out, rows, f"按 {a.layout}、建筑面积 {a.area:g} m² 估的尺寸（套内按 78%），量好以后改成实际的。")
    print(f"【{a.layout}，{a.area:g} m²】估了 {len(rows)} 间（套内约 {a.area * 0.78:.0f} m²）：")
    for r in rows:
        print(f"  {r[0]:<6}{r[2]:>5} × {r[3]:<5} m　{r[7]}，{r[9]}" + ("，吊顶" if r[10] == "有" else ""))
    print(f"\n房间表：{out}")
    print("尺寸是估的：量好每间的长宽高、门窗个数改进去，再 calc 出预算（--area 写建筑面积）。")
    return 0


# ---------------------------------------------------------------- 核对报价单

def quote_col(h):
    h = re.sub(r"[（(].*?[)）]", "", h)
    if h in ("序号", "编号", "No", "NO", "no"):
        return "no"
    if re.search(r"项目|名称|内容|工程项", h) and "说明" not in h:
        return "name"
    if h.startswith("单位"):
        return "unit"
    if re.search(r"^数量|工程量|^面积$|^数$", h):
        return "qty"
    if "单价" in h:
        return "price"
    if re.search(r"金额|合价|总价|小计|合计|价格", h):
        return "amt"
    if re.search(r"说明|备注|工艺|做法|材料|品牌|规格", h):
        return "note"
    return None


def read_quote(path):
    f, rows = read_rows(path)
    hi, cols = find_head(rows, quote_col, 3)
    if hi is None or "name" not in cols:
        raise hk.UserError(f"{f.name} 没认出表头：要有 项目、单位、数量、单价、金额 这几列（说明、备注可选）")
    items = []
    for n, r in enumerate(rows[hi + 1:], hi + 2):
        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else ""
        name = str(g("name") or "").strip()
        if not name:
            name = str(r[0] or "").strip() if r else ""
        if not name:
            continue
        note = " ".join(str(g(k) or "") for k in ("note",)).strip()
        extra = " ".join(str(c) for j, c in enumerate(r) if j not in cols.values() and c not in ("", None))
        items.append({"row": n, "name": name, "unit": str(g("unit") or "").strip(), "qty": num(g("qty")), "price": num(g("price")),
                      "amt": num(g("amt")), "note": (note + " " + extra).strip()})
    return f, items


def check_quote(items, rooms_k=None, area=None):
    iss = []
    body, total_rows = [], []
    seg = []
    for it in items:
        nm = re.sub(r"\s+", "", it["name"])
        if re.search(r"^(总计|合计|总价|工程总价|总造价|报价合计|含税总价)", nm) or re.search(r"(总计|总价|总造价)$", nm):
            total_rows.append(it)
            continue
        if re.search(r"小计$|^小计", nm):
            if it["amt"] is not None and seg:
                s = sum(x["amt"] or 0 for x in seg)
                if abs(s - it["amt"]) > max(1, 0.001 * s):
                    iss.append(("✘", f"第 {it['row']} 行 {it['name']} 写 {it['amt']:,.0f}，上面各项加起来 {s:,.0f}", "差 " + f"{it['amt'] - s:+,.0f} 元"))
            seg = []
            continue
        if it["qty"] is None and it["price"] is None and it["amt"] is None:
            seg = []  # 分类标题行
            continue
        body.append(it)
        seg.append(it)
        if it["qty"] is not None and it["price"] is not None and it["amt"] is not None:
            calc = it["qty"] * it["price"]
            if abs(calc - it["amt"]) > max(1, 0.005 * abs(calc)):
                iss.append(("✘", f"第 {it['row']} 行 {it['name']}：{it['qty']:g} × {it['price']:g} = {calc:,.2f}，表里写 {it['amt']:,.2f}",
                            f"差 {it['amt'] - calc:+,.2f} 元"))
        elif it["amt"] is None and it["qty"] is not None and it["price"] is not None:
            it["amt"] = it["qty"] * it["price"]
    if not body:
        raise hk.UserError("报价单里没读到有金额的项目")
    total = sum(x["amt"] or 0 for x in body)
    for t in total_rows[-1:]:
        if t["amt"] is not None and abs(t["amt"] - total) > max(1, 0.001 * total):
            iss.append(("✘", f"第 {t['row']} 行 {t['name']} 写 {t['amt']:,.0f}，各项加起来 {total:,.0f}", f"差 {t['amt'] - total:+,.0f} 元"))
    alltext = " ".join(x["name"] + " " + x["note"] for x in items)
    # 常漏项
    lack = [label for label, words in R.MISS if not any(w_ in alltext for w_ in words)]
    if re.search(r"木地板|实木|复合地板", alltext) and not re.search(r"找平|自流平", alltext):
        lack.append("地面找平（铺木地板的房间）")
    if lack:
        iss.append(("提醒", "报价里没看到：" + "、".join(lack), "问清楚是漏了、含在别的项目里，还是后面另收"))
    names = {}
    for it in body:
        text = it["name"] + " " + it["note"]
        nm = it["name"]
        names.setdefault(re.sub(r"\s+", "", nm), []).append(it["row"])
        if R.FLOAT.search(text):
            iss.append(("提醒", f"第 {it['row']} 行 {nm}：「{R.FLOAT.search(text)[0]}」", "结算时数量会变，写清单价和预估量，谈好封顶价"))
        if R.EXCLUDE.search(it["note"]):
            iss.append(("提醒", f"第 {it['row']} 行 {nm}：{it['note'][:40]}", "不含的东西要自己另外买或另外付，算进预算"))
        if it["unit"] in ("项", "套", "批", "式", "全包", "全屋") and (it["amt"] or 0) >= 3000 and not re.search(r"橱柜|卫浴|马桶|浴室柜|灯|门|家电|设计|管理费|税", nm):
            iss.append(("提醒", f"第 {it['row']} 行 {nm} 按「{it['unit']}」报 {it['amt']:,.0f} 元", "让对方写清楚面积或米数和单价，方便结算和比价"))
        if (R.BRAND_NEED.search(nm) and not R.BRAND_TEXT.search(text) and not re.search(r"人工|施工|铺贴|安装|贴|刷|拆|搬运", nm)
                and (it["unit"] in R.MAT_UNIT or re.search(r"主材|材料|品牌", nm))):
            iss.append(("提醒", f"第 {it['row']} 行 {nm} 没写品牌、型号或规格", "主材写清品牌型号规格，防止进场时换成便宜的"))
        if "防水" in nm and re.search(r"卫|淋浴|浴室", nm + it["note"]) and not re.search(r"1\.8|1800|180|到顶|满墙", text):
            iss.append(("提醒", f"第 {it['row']} 行 {nm} 没写防水高度", "淋浴区墙面不低于 1.8 m，其他墙面上翻 0.3 m"))
        unit = it["unit"].replace("平方米", "m²").replace("平米", "m²")
        for keys, units, lo, hi in R.REF:
            if any(k_ in nm for k_ in keys) and any(u in (unit or "") for u in units) and it["price"]:
                if it["price"] > hi * 2:
                    iss.append(("提醒", f"第 {it['row']} 行 {nm} 单价 {it['price']:g} 元/{it['unit']}", f"比常见的 {lo}～{hi} 高很多，问清含什么"))
                elif it["price"] < lo * 0.4:
                    iss.append(("提醒", f"第 {it['row']} 行 {nm} 单价 {it['price']:g} 元/{it['unit']}", f"比常见的 {lo}～{hi} 低很多，问清是不是只含人工、后面会不会加钱"))
                break
        if "管理费" in nm:
            base = sum(x["amt"] or 0 for x in body if "管理费" not in x["name"] and "税" not in x["name"])
            rate = it["price"] if it["price"] and it["price"] < 1 else (it["price"] / 100 if it["price"] and it["price"] <= 30 and it["unit"] in ("%", "％") else None)
            r_ = rate if rate else ((it["amt"] or 0) / base if base else 0)
            if r_ > 0.1:
                iss.append(("提醒", f"管理费约占 {r_:.0%}", "一般 5%～10%，可以谈"))
    for nm, rws in names.items():
        if len(rws) > 1 and not re.search(r"^(其他|备注|人工|辅料)$", nm):
            iss.append(("提醒", f"「{nm}」出现了 {len(rws)} 次（第 " + "、".join(map(str, rws)) + " 行）", "看看是不是重复收费"))
    if rooms_k:
        for key, words, units in R.AREA_KEYS:
            q = sum(x["qty"] or 0 for x in body if any(w_ in x["name"] for w_ in words) and any(u in x["unit"].replace("平米", "m²") for u in units)
                    and not re.search(r"人工费$", x["name"]))
            ref = {"刷漆": rooms_k["刷漆面积"], "地砖": rooms_k["地砖面积"], "墙砖": rooms_k["墙砖面积"], "防水": rooms_k["防水面积"]}[key]
            if key == "刷漆":
                q = max((x["qty"] or 0 for x in body if any(w_ in x["name"] for w_ in words)), default=0) if q > ref * 2.5 else q
            if q and ref and q > ref * 1.15:
                iss.append(("提醒", f"{key}报了 {q:g} m²，按房间尺寸算约 {ref:.1f} m²", f"多了 {q - ref:.1f} m²（{q / ref - 1:.0%}），让对方说明怎么量的"))
    if area:
        per = total / area
        iss.append(("提醒" if per > 3000 else "ok", f"每平米约 {per:,.0f} 元（{total:,.0f} ÷ {area:g}）", ""))
    return iss, body, total


def cmd_check(a):
    f, items = read_quote(a.file)
    rk = None
    if a.rooms:
        _, rooms, _ = read_rooms(a.rooms)
        _, rk = totals(rooms, a.area)
    iss, body, total = check_quote(items, rk, a.area)
    print(f"【{f.name}】{len(body)} 项，加起来 {total:,.0f} 元")
    real = [x for x in iss if x[0] != "ok"]
    for x in iss:
        if x[0] == "ok":
            print(f"  {x[1]}")
    if not real:
        print("  没发现问题。")
    show(sorted(real, key=lambda x: x[0] != "✘"))
    print(f"\n{sum(1 for x in real if x[0] == '✘')} 处算错，{sum(1 for x in real if x[0] != '✘')} 条提醒。" +
          ("" if a.rooms else "加 --rooms 房间表.xlsx 还能核对面积报没报多。"))
    print("签合同前：增项怎么算、付款节点（别一次付太多）、工期和延期赔偿、保修期（水电防水至少 5 年）写进合同。")
    return 1 if any(x[0] == "✘" for x in real) else 0


# ---------------------------------------------------------------- 示例

SAMPLE_ROOMS = [
    ["客厅", "客厅", 5.4, 3.9, 2.8, 0, 1, "瓷砖", "800x800", "乳胶漆", "无", None, None, 12],
    ["餐厅", "餐厅", 3.0, 2.8, 2.8, 0, 0, "瓷砖", "800x800", "乳胶漆", "无", None, None, 5],
    ["主卧", "卧室", 4.2, 3.6, 2.8, 1, 1, "木地板", "", "乳胶漆", "无", None, None, 8],
    ["次卧", "卧室", 3.6, 3.0, 2.8, 1, 1, "木地板", "", "乳胶漆", "无", None, None, 8],
    ["书房", "书房", 3.0, 2.7, 2.8, 1, 1, "木地板", "", "乳胶漆", "无", None, None, 6],
    ["厨房", "厨房", 3.2, 2.1, 2.8, 1, 1, "瓷砖", "600x600", "墙砖", "有", None, None, 10],
    ["卫生间", "卫生间", 2.4, 1.8, 2.8, 1, 1, "瓷砖", "300x600", "墙砖", "有", None, None, 5],
    ["阳台", "阳台", 3.9, 1.5, 2.8, 1, 1, "瓷砖", "600x600", "乳胶漆", "无", None, None, 3],
    ["过道", "过道", None, None, 2.8, 0, 0, "瓷砖", "800x800", "乳胶漆", "无", 5.2, 9.6, 3],
]
SAMPLE_QUOTE = [
    ["序号", "项目", "单位", "数量", "单价", "金额", "说明"],
    ["一", "基础工程", "", "", "", "", ""],
    [1, "成品保护", "m²", 70, 10, 700, ""],
    [2, "水电改造", "m", 260, 95, 24700, "按实际米数结算"],
    [3, "卫生间防水", "m²", 9, 85, 765, "刷两遍，墙面上翻 30cm"],
    [4, "厨房防水", "m²", 9, 85, 756, ""],
    ["", "小计", "", "", "", 26921, ""],
    ["二", "瓦工", "", "", "", "", ""],
    [5, "地砖铺贴", "m²", 52, 70, 3640, "800×800 正铺"],
    [6, "墙砖铺贴", "m²", 45, 75, 3375, ""],
    [7, "过门石", "块", 6, 180, 1080, ""],
    ["", "小计", "", "", "", 8095, ""],
    ["三", "木工油漆", "", "", "", "", ""],
    [8, "墙顶面乳胶漆", "m²", 380, 30, 11400, "两遍面漆一遍底漆"],
    [9, "乳胶漆", "桶", 8, 450, 3600, ""],
    [10, "客厅石膏板吊顶", "项", 1, 6800, 6800, ""],
    [11, "厨卫铝扣板吊顶", "m²", 9.4, 160, 1504, "灯具另计"],
    ["", "小计", "", "", "", 23304, ""],
    ["四", "其他", "", "", "", "", ""],
    [12, "开关插座安装", "个", 60, 10, 600, "面板业主自购"],
    [13, "垃圾清运", "项", 1, 1500, 1500, "运到小区指定地点"],
    [14, "管理费", "项", 1, 7500, 7500, ""],
    ["", "合计", "", "", "", 66420, ""],
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    out.mkdir(parents=True, exist_ok=True)
    r1 = hk.new_path(out / "示例-房间表.xlsx")
    write_rooms(r1, SAMPLE_ROOMS, "示例：89 m² 三室两厅一卫。过道是 L 形，填了面积和周长。")
    r2 = hk.new_path(out / "示例-报价单.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "报价"
    for r in SAMPLE_QUOTE:
        ws.append(r)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor=FILL)
    for i, wd in enumerate([6, 18, 6, 8, 8, 10, 24]):
        ws.column_dimensions[chr(65 + i)].width = wd
    wb.save(r2)
    print(f"示例房间表：{r1}")
    print(f"示例报价单：{r2}（故意留了几处问题）")
    print(f"试试：calc {r1.name} --area 89；check {r2.name} --rooms {r1.name} --area 89")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="interior.py", description=__doc__)
    s = ap.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("calc", help="按房间表算工程量、材料、预算")
    c.add_argument("file")
    c.add_argument("--area", type=float, help="建筑面积 m²")
    c.add_argument("--tier", default="中档", help="简装 / 中档 / 高档")
    c.add_argument("--city", default="二线", help="一线、新一线、二线、三线、四线，或城市名")
    c.add_argument("--out")
    c = s.add_parser("rooms", help="按户型估一张房间表")
    c.add_argument("--layout", required=True, help="3室2厅2卫")
    c.add_argument("--area", type=float, required=True, help="建筑面积 m²")
    c.add_argument("--height", type=float, default=2.8)
    c.add_argument("--out")
    c = s.add_parser("check", help="核对装修报价单")
    c.add_argument("file")
    c.add_argument("--rooms", help="房间表，核对面积报没报多")
    c.add_argument("--area", type=float, help="建筑面积 m²，算每平米")
    c = s.add_parser("sample", help="出示例房间表和报价单")
    c.add_argument("--out")
    return hk.run(ap, {"calc": cmd_calc, "rooms": cmd_rooms, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
