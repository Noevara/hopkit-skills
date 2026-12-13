"""穿搭·按身材场合搭配：教你量肩、胸、腰、臀（或按感觉选宽窄），判断身材类型（女：沙漏、梨形、苹果、倒三角、直筒；
男：倒三角、矩形、圆润），出修饰方向、推荐和要避开的单品；按场合（通勤、面试、约会、婚礼……）和气温出穿搭公式；
衣橱清单 Excel：缺哪些基础款、颜色太杂、很少穿的、季节和场合的空缺；出一周穿搭表 Excel。不联网、不看照片。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
from of_data import BASICS, BODIES, BODY_ALIAS, CATS, EXTRA, NEUTRAL, OCC_ALIAS, OCC_TAGS, OCCASIONS, SEASON_TEMP, TEMPS

WORD_W = {"宽": 100, "大": 100, "中": 92, "一般": 92, "窄": 85, "小": 85}
WORD_WAIST = {"细": 0.70, "中": 0.80, "一般": 0.80, "粗": 0.92, "明显": 0.98, "有肚子": 0.98}
DAYS = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]


def out_file(o, default):
    """--out：没写用默认名；写的是文件夹就放进去；没写后缀补上默认的后缀；文件夹不在就建；已有的文件不覆盖"""
    default = Path(default)
    if not o:
        return hk.new_path(default)
    p = Path(o).expanduser()
    if p.is_dir() or str(o).endswith(("/", "\\")):
        p = p / default.name
    elif not p.suffix:
        p = p.with_name(p.name + default.suffix)
    p.parent.mkdir(parents=True, exist_ok=True)
    return hk.new_path(p)


def pick_sex(s):
    s = (s or "女").strip()
    if s in ("女", "女生", "f", "F"):
        return "女"
    if s in ("男", "男生", "m", "M"):
        return "男"
    raise hk.UserError("--sex 写 女 或 男")


def pick_body(s, sex):
    s = (s or "").strip()
    bs = BODIES[sex]
    if s in bs:
        return s
    for k, v in BODY_ALIAS.items():
        if k in s.upper() if len(k) == 1 else k in s:
            if v in bs:
                return v
    if sex == "男" and s in ("梨形", "苹果形", "苹果", "O"):
        return "圆润形"
    if sex == "男" and s in ("直筒形", "直筒", "H"):
        return "矩形"
    raise hk.UserError(f"{sex}生的身材写：{'、'.join(bs)}（不知道就用 --bust --waist --hip 量一下）")


def pick_occ(s):
    s = (s or "通勤").strip()
    if s in OCCASIONS:
        return s
    for k, v in OCC_ALIAS.items():
        if k in s:
            return v
    raise hk.UserError(f"场合写：{'、'.join(OCCASIONS)}（也认 上班、相亲、喝喜酒、年会、爬山、出差 这类说法）")


def pick_temp(a):
    t = getattr(a, "temp", None)
    if t is not None:
        return float(t)
    s = getattr(a, "season", None)
    if s:
        s = s.strip()
        if s in SEASON_TEMP:
            return SEASON_TEMP[s]
        raise hk.UserError(f"--season 写 {'、'.join(SEASON_TEMP)}；或者用 --temp 写当天最高气温")
    return None


def temp_row(t):
    for row in TEMPS:
        if t >= row[0]:
            return row
    return TEMPS[-1]


def season_of(t):
    return "夏" if t >= 23 else ("春秋" if t >= 13 else "冬")


def num(v, words, what):
    v = str(v).strip().replace("厘米", "").replace("cm", "")
    try:
        x = float(v)
        if x <= 0:
            raise ValueError
        return x, True
    except ValueError:
        pass
    if v in words:
        return words[v], False
    raise hk.UserError(f"{what}写厘米数，或者写 {'／'.join(k for k in words if len(k) == 1)}")


def classify(a, sex):
    """→ (身材, 第二像的, 说明) 或 None"""
    got = [getattr(a, k, None) for k in ("bust", "waist", "hip")]
    if not any(got):
        return None
    if not all(got):
        raise hk.UserError("胸围、腰围、臀围三个都要给：--bust --waist --hip（厘米，或者 宽／中／窄 和腰 细／中／粗）")
    B, nb = num(got[0], WORD_W, "胸围")
    H, nh = num(got[2], WORD_W, "臀围")
    if nb != nh:
        raise hk.UserError("胸围和臀围要么都写厘米，要么都写宽／中／窄")
    if nb:
        W, _ = num(got[1], {}, "腰围")
        if not (60 <= B <= 160 and 55 <= H <= 160 and 45 <= W <= 160):
            raise hk.UserError("数看起来不对：胸围、臀围一般 75～120 厘米，腰围 55～110 厘米（量一圈，不是半圈）")
        how = f"胸围 {B:g}、腰围 {W:g}、臀围 {H:g} 厘米"
    else:
        r, _ = num(got[1], WORD_WAIST, "腰")
        W = r * (B + H) / 2
        how = f"上身 {got[0]}、腰 {got[1]}、下身 {got[2]}（按感觉）"
    S = None
    if getattr(a, "shoulder", None):
        S, ns = num(a.shoulder, WORD_W, "肩宽")
        if ns and not 30 <= S <= 60:
            raise hk.UserError("肩宽是两边肩头之间的直线距离，一般 35～50 厘米")
        if not ns:
            S = {100: 0.47, 92: 0.43, 85: 0.39}[S] * H
        how += f"、肩宽 {a.shoulder}"
    top = max(B, S / 0.43 if S else 0)  # 肩宽约是臀围的 0.43，换算到同一个尺度
    if sex == "男":
        sc = {"倒三角形": (top - W) / W - 0.12, "圆润形": (W / max(B, H)) - 0.95, "矩形": 0.02}
    else:
        wr = W / min(B, H)
        sc = {"沙漏形": (0.78 - wr) * 3 - abs(B - H) / H,
              "梨形": (H - top) / H - 0.05 + (0.78 - wr),
              "倒三角形": (top - H) / H - 0.05,
              "苹果形": wr - 0.88,
              "直筒形": 0.02 + (0.03 - abs(B - H) / H) - abs(wr - 0.80)}
    order = sorted(sc, key=lambda k: -sc[k])
    second = order[1] if sc[order[1]] > -0.04 else None
    return order[0], second, how


def resolve(a, need=True):
    sex = pick_sex(getattr(a, "sex", None))
    if getattr(a, "body", None):
        return sex, pick_body(a.body, sex), None, "自己说的"
    c = classify(a, sex)
    if c:
        return (sex,) + c
    if need:
        raise hk.UserError("先说身材：--body 梨形，或者量 --bust --waist --hip（跑 quiz 看怎么量）")
    return sex, None, None, None


def extras(s):
    out = []
    for x in re.split(r"[,，、/／\s]+", s or ""):
        if not x:
            continue
        hit = next((k for k, (kw, _) in EXTRA.items() if k in x or kw in x or x in k), None)
        if not hit:
            raise hk.UserError(f"不认识「{x}」；--extra 可以写：{'、'.join(EXTRA)}")
        if hit not in out:
            out.append(hit)
    return out


def auto_extra(a, sex, ex):
    h = getattr(a, "height", None)
    if h:
        h = float(h)
        if h < (158 if sex == "女" else 170) and "小个子" not in ex:
            ex.append("小个子")
        elif h >= (170 if sex == "女" else 183) and "高个子" not in ex:
            ex.append("高个子")
    return ex


# ---------- 输出 ----------

def body_md(sex, body, second, how, ex, occ=None, t=None):
    D = BODIES[sex][body]
    out = [f"# 穿搭建议：{body}（{sex}）", ""]
    if how:
        out += [f"> 按 {how} 判断" + (f"，也有点像{second}，两种的建议都可以看" if second else "") + "。身材类型只是个参考，穿着舒服、自己喜欢最重要。", ""]
    out += [f"**是什么样**：{D['look']}", "", f"**修饰方向**：{D['goal']}", "", "## 推荐", ""]
    out += [f"- **{n}**：{why}" for n, why in D["wear"]]
    out += ["", "## 少穿", ""]
    out += [f"- {'、'.join(kws)}：{why}" for kws, why in D["avoid"]]
    if ex:
        out += ["", "## 你的情况", ""] + [f"- **{k}**：{EXTRA[k][1]}" for k in ex]
    if occ:
        out += ["", occ_md(sex, body, occ, t, head=2)]
    out += ["", "---", "", "颜色：全身不超过三种颜色，黑白灰米驼这些基础色打底，一件有颜色的做亮点。"]
    return "\n".join(out)


def occ_md(sex, body, occ, t, head=1):
    O = OCCASIONS[occ]
    h = "#" * head
    out = [f"{h} {occ}怎么穿（{sex}）", "", f"**要点**：{O['rule']}", ""]
    for i, f in enumerate(O[sex], 1):
        out.append(f"{i}. {f}")
    out += ["", f"**别穿**：{O['avoid']}"]
    if t is not None:
        lo, word, layer, fw, fm = temp_row(t)
        out += ["", f"**{t:g}℃（{word}）**：{layer}；可以穿 {fw if sex == '女' else fm}"]
    if body:
        D = BODIES[sex][body]
        out += ["", f"**按{body}调整**：{D['goal']}；推荐{D['wear'][0][0]}、{D['wear'][1][0]}，少穿{'、'.join(D['avoid'][0][0])}"]
    return "\n".join(out)


# ---------- 衣橱 ----------

HEAD = ["类别", "单品", "颜色", "季节", "场合", "一年穿了几次", "备注"]
SAMPLE_ROWS = [
    ("上衣", "白衬衫", "白", "四季", "通勤,正式", 30, ""), ("上衣", "印花 T 恤", "红", "夏", "休闲", 12, ""),
    ("上衣", "亮片吊带", "金", "夏", "约会", 1, "买了只穿过一次"), ("上衣", "粉色卫衣", "粉", "春秋", "休闲", 20, ""),
    ("上衣", "绿色针织衫", "绿", "春秋", "通勤,休闲", 8, ""), ("上衣", "紫色衬衫", "紫", "春秋", "通勤", 2, ""),
    ("上衣", "橙色 T 恤", "橙", "夏", "休闲", 0, ""), ("上衣", "黄色卫衣", "黄", "秋冬", "休闲", 4, ""),
    ("下装", "紧身牛仔裤", "浅蓝", "四季", "休闲", 40, ""), ("下装", "白色铅笔裙", "白", "春夏", "通勤", 3, ""),
    ("外套", "羽绒服", "黑", "冬", "通勤,休闲", 50, ""), ("鞋", "小白鞋", "白", "四季", "休闲,通勤", 80, ""),
    ("鞋", "高跟鞋", "红", "四季", "约会", 1, "磨脚"),
]


def write_closet(out, sex, rows):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "我的衣橱"
    thin = Side(style="thin", color="C8D3CC")
    ws.append(HEAD)
    for r in rows:
        ws.append(list(r))
    for _ in range(max(0, 40 - len(rows))):
        ws.append([None] * len(HEAD))
    dv = DataValidation(type="list", formula1='"' + ",".join(CATS) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"A2:A{ws.max_row}")
    for i, w in enumerate([9, 22, 10, 10, 18, 13, 22], 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    for row in ws.iter_rows(min_row=1):
        for c in row:
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            c.alignment = Alignment(vertical="center", wrap_text=True)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    s2 = wb.create_sheet("怎么填")
    tips = [("类别", "、".join(CATS) + "（下拉选）"), ("单品", "写清楚款式，比如「高腰阔腿裤」「白衬衫」「短款牛仔外套」"),
            ("颜色", "一个主色：黑、白、灰、米、卡其、藏青、红……"), ("季节", "春、夏、秋、冬，可以写几个（春秋）或者 四季"),
            ("场合", "通勤、正式、约会、休闲、运动，可以写几个，逗号隔开"), ("一年穿了几次", "大概就行，用来找很少穿的"),
            ("", ""), ("填好以后", "跑 closet 这个文件 体检；跑 week --closet 这个文件 排一周穿搭")]
    s2.append(["一栏", "怎么写"])
    for t in tips:
        s2.append(list(t))
    s2.column_dimensions["A"].width = 14
    s2.column_dimensions["B"].width = 70
    for c in s2[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
    s3 = wb.create_sheet("基础款清单")
    s3.append(["类别", "基础款", "为什么", "有没有"])
    for cat, n, why in BASICS[sex]:
        s3.append([cat, n, why, ""])
    for i, w in enumerate([9, 30, 30, 8], 1):
        s3.column_dimensions[s3.cell(1, i).column_letter].width = w
    for c in s3[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
    for sh in (ws, s2, s3):
        for row in sh.iter_rows(min_row=1):
            for c in row:
                c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
                if c.row > 1:
                    c.alignment = Alignment(vertical="center", wrap_text=True)
        sh.page_setup.paperSize = sh.PAPERSIZE_A4
        sh.page_setup.fitToWidth, sh.page_setup.fitToHeight = 1, 0
        sh.sheet_properties.pageSetUpPr.fitToPage = True
        sh.print_title_rows = "1:1"
    wb.save(str(out))


def read_closet(f):
    from openpyxl import load_workbook
    f = hk.need_file(f, ".xlsx")
    wb = load_workbook(str(f), data_only=True)
    ws = wb["我的衣橱"] if "我的衣橱" in wb.sheetnames else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    hi = next((i for i, r in enumerate(rows[:10]) if r and any(str(c or "").strip() == "单品" for c in r)), None)
    if hi is None:
        raise hk.UserError("表里没找到「单品」这一栏：先跑 closet --init 出模板，照着填")
    head = [str(c or "").strip() for c in rows[hi]]
    col = {k: head.index(k) for k in HEAD if k in head}
    items = []
    for r in rows[hi + 1:]:
        g = lambda k: str(r[col[k]]).strip() if k in col and col[k] < len(r) and r[col[k]] is not None else ""
        name = g("单品")
        if not name:
            continue
        cat = g("类别") or guess_cat(name)
        worn = g("一年穿了几次")
        try:
            worn = float(worn) if worn else None
        except ValueError:
            worn = None
        items.append(dict(cat=cat, name=name, color=g("颜色"), season=g("季节") or "四季", occ=g("场合"), worn=worn, note=g("备注")))
    if not items:
        raise hk.UserError("衣橱表是空的：一行写一件")
    return f, items


def guess_cat(n):
    for cat, kws in (("连衣裙", "连衣裙|长裙"), ("下装", "裤|半裙|短裙|铅笔裙|百褶|A 字裙"), ("外套", "外套|大衣|风衣|羽绒|夹克|西装|开衫"),
                     ("鞋", "鞋|靴"), ("配饰", "包|腰带|皮带|围巾|帽|项链|耳环")):
        if re.search(kws, n):
            return cat
    return "上衣"


def is_neutral(c):
    return any(x in (c or "") for x in NEUTRAL) or not c


def fits_season(it, season):
    s = it["season"]
    if "四季" in s or not s:
        return True
    if season == "春秋":
        return bool(re.search("春|秋", s))
    return season in s


def has_basic(items, basic):
    """「白衬衫」「白 T、黑 T（各一件）」「乐福鞋或低跟鞋」→ 有没有"""
    b = re.sub(r"（.*?）", "", basic)
    for alt in re.split(r"[、或]", b):
        alt = alt.strip()
        color = next((c for c in sorted(NEUTRAL, key=len, reverse=True) if alt.startswith(c)), "")
        noun = alt[len(color):].strip() or alt
        noun = re.sub(r"^(?:素色|深色|直筒|中长|薄)", "", noun) if len(noun) > 2 else noun
        key = noun[-2:] if len(noun) >= 2 else noun
        if noun.replace(" ", "") in ("T", "T恤"):
            key = "T"
        for it in items:
            if key in it["name"] and (not color or color in it["color"] + it["name"]):
                return True
    return False


def closet_check(items, sex, body=None):
    res = []
    by = {}
    for it in items:
        by.setdefault(it["cat"], []).append(it)
    miss = [(c, n, why) for c, n, why in BASICS[sex] if not has_basic(items, n)]
    if miss:
        res.append(("⚠", f"缺 {len(miss)} 件基础款：" + "、".join(n for _, n, _ in miss[:8]) + ("……" if len(miss) > 8 else "")
                    + "；先补最常穿的场合要用的，别一次买齐"))
    tops = len(by.get("上衣", []))
    bottoms = len(by.get("下装", [])) + len(by.get("连衣裙", []))
    if tops and bottoms and tops >= bottoms * 3:
        res.append(("⚠", f"上衣 {tops} 件、下装 {bottoms} 件：下装太少，上衣再多也只能配那一两条；补一条深色直筒裤和一条半裙（或卡其裤）"))
    elif bottoms > tops * 2 and tops:
        res.append(("·", f"下装 {bottoms} 件比上衣 {tops} 件多一倍：补几件百搭上衣"))
    clothes = [it for it in items if it["cat"] in ("上衣", "下装", "连衣裙", "外套")]
    loud = [it for it in clothes if not is_neutral(it["color"])]
    if clothes and len(loud) / len(clothes) > 0.5:
        cs = list(dict.fromkeys(it["color"] for it in loud))
        res.append(("⚠", f"{len(loud)}/{len(clothes)} 件是彩色（{'、'.join(cs[:6])}）：彩色配彩色很难搭，下装和外套优先买黑白灰米驼藏青"))
    rare = [it for it in items if it["worn"] is not None and it["worn"] <= 2]
    if rare:
        res.append(("·", f"{len(rare)} 件一年穿不到 3 次：" + "、".join(f"{it['name']}（{it['worn']:g}）" for it in rare[:6])
                    + "；想想为什么不穿（不合身、不好搭、磨脚），以后少买这类；不要的捐掉或转卖"))
    for season, need in (("冬", "外套"), ("夏", "上衣"), ("春秋", "外套")):
        if not any(it["cat"] == need and fits_season(it, season) for it in items):
            res.append(("⚠", f"没有{season}天穿的{need}"))
    tags = "".join(it["occ"] for it in items)
    for occ, word in (("正式", "面试、婚礼、正式场合"), ("通勤", "上班")):
        if occ not in tags:
            res.append(("·", f"没有标「{occ}」的衣服：{word}可能没得穿"))
    shoes = by.get("鞋", [])
    if len(shoes) <= 1:
        res.append(("·", f"鞋只有 {len(shoes)} 双：至少一双休闲（小白鞋）、一双正式（皮鞋或乐福鞋）"))
    if body:
        bad = []
        for it in items:
            for kws, why in BODIES[sex][body]["avoid"]:
                if any(k.lower() in it["name"].lower() for k in kws):
                    bad.append((it["name"], why))
                    break
        if bad:
            res.append(("·", f"按{body}，这几件不太修饰身材：" + "；".join(f"{n}（{w}）" for n, w in bad[:4]) + "；不是不能穿，搭配时注意"))
    return sorted(res, key=lambda x: {"✘": 0, "⚠": 1}.get(x[0], 2))


# ---------- 一周穿搭 ----------

def day_plan(a):
    occ = pick_occ(a.occasion)
    if a.days:
        xs = [x.strip() for x in re.split(r"[,，、]", a.days) if x.strip()]
        if not 1 <= len(xs) <= 7:
            raise hk.UserError("--days 最多写 7 天，逗号隔开，比如 \"通勤,通勤,面试,通勤,约会,休闲,运动\"")
        return [(DAYS[i], pick_occ(x)) for i, x in enumerate(xs)]
    return [(d, occ if i < 5 else "休闲") for i, d in enumerate(DAYS)]


def avoid_hit(name, sex, body):
    if not body:
        return False
    return any(k.lower() in name.lower() for kws, _ in BODIES[sex][body]["avoid"] for k in kws)


def pick_item(pool, occ, used, sex, body, prefer_neutral=False, exclude=()):
    tags = OCC_TAGS[occ]
    best, bs = None, None
    for i, it in enumerate(pool):
        if it["name"] in exclude:
            continue
        s = 0
        for j, t in enumerate(tags):
            if t in it["occ"]:
                s += 3 - j
                break
        else:
            s -= 3
        s -= used.get(it["name"], 0) * 2.5
        if avoid_hit(it["name"], sex, body):
            s -= 2
        if prefer_neutral and is_neutral(it["color"]):
            s += 1.5
        if it["worn"] is not None:
            s += min(it["worn"], 30) / 30
        if bs is None or s > bs:
            best, bs = it, s
    return best


def week_rows(plan, items, sex, body, t):
    season = season_of(t)
    rows, used, warn = [], {}, set()
    for d, occ in plan:
        pool = lambda cat: [it for it in items if it["cat"] == cat and fits_season(it, season)] or \
            [it for it in items if it["cat"] == cat]
        top = pick_item(pool("上衣"), occ, used, sex, body)
        dress = pick_item(pool("连衣裙"), occ, used, sex, body) if sex == "女" else None
        use_dress = dress and (not top or (used.get(dress["name"], 0) == 0 and occ in ("约会", "婚礼", "聚会")))
        if use_dress:
            top, bottom = dress, None
        else:
            bottom = pick_item(pool("下装"), occ, used, sex, body, prefer_neutral=bool(top and not is_neutral(top["color"])))
        coats = [it for it in items if it["cat"] == "外套" and fits_season(it, season)]
        coat = pick_item(coats, occ, used, sex, body, prefer_neutral=True) if t < 23 else None
        shoe = pick_item(pool("鞋"), occ, used, sex, body)
        acc = pick_item(pool("配饰"), occ, used, sex, body)
        tip = []
        for it in (top, bottom, coat):
            if it:
                used[it["name"]] = used.get(it["name"], 0) + 1
        if shoe:
            used[shoe["name"]] = used.get(shoe["name"], 0) + 0.3
        colors = [it["color"] for it in (top, bottom, coat) if it and not is_neutral(it["color"])]
        if len(set(colors)) >= 2:
            tip.append(f"{'和'.join(dict.fromkeys(colors))}两个彩色，换一件基础色更稳")
        for it in (top, bottom, coat, shoe):
            if it and OCC_TAGS[occ][0] not in it["occ"] and not any(x in it["occ"] for x in OCC_TAGS[occ]):
                tip.append(f"「{it['name']}」没标{occ}，衣橱里没有更合适的")
                warn.add(occ)
        for it in (top, bottom, coat):
            if it and avoid_hit(it["name"], sex, body):
                tip.append(f"「{it['name']}」{body}少穿，别的地方按修饰方向配")
        if not (top and (bottom or use_dress)):
            tip.append("衣橱里缺上衣或下装")
        rows.append([d, occ, use_dress and top["name"] or (top["name"] if top else ""), "" if use_dress else (bottom["name"] if bottom else ""),
                     coat["name"] if coat else ("不用" if t >= 23 else f"缺{season}天的外套"), shoe["name"] if shoe else "", acc["name"] if acc else "",
                     "；".join(tip)])
    return rows, warn


def formula_rows(plan, sex, body, t):
    rows, k = [], {}
    lo, word, layer, fw, fm = temp_row(t)
    for d, occ in plan:
        fs = OCCASIONS[occ][sex]
        i = k.get(occ, 0)
        k[occ] = i + 1
        f = fs[i % len(fs)]
        rows.append([d, occ, f, layer, BODIES[sex][body]["goal"] if body else ""])
    return rows


def write_week(out, head, rows, widths, title, notes):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "一周穿搭"
    thin = Side(style="thin", color="C8D3CC")
    ws.append([title])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(head))
    ws["A1"].font = Font(bold=True, size=14, color="2E6B4F")
    ws.row_dimensions[1].height = 26
    ws.append(head)
    for r in rows:
        ws.append(r)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(2, i).column_letter].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            c.alignment = Alignment(vertical="center", wrap_text=True)
        if row[0].row > 2:
            ws.row_dimensions[row[0].row].height = 42
            if row[0].value in ("周六", "周日"):
                for c in row:
                    c.fill = PatternFill("solid", fgColor="F2F6F3")
    for c in ws[2]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    r = ws.max_row + 2
    for n in notes:
        ws.cell(r, 1, n).font = Font(size=9, color="666666")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(head))
        r += 1
    ws.freeze_panes = "A3"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(str(out))


# ---------- 命令 ----------

def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20] or "穿搭"


def cmd_quiz(a):
    print("""怎么量（穿贴身衣服，软尺放平，不勒紧）：
  胸围：最高点绕一圈（男生量胸最厚的地方）
  腰围：肚脐上方最细的地方绕一圈；没有明显的细处就量肚脐那一圈
  臀围：屁股最翘的地方绕一圈
  肩宽（可选）：两边肩头骨之间的直线距离
  身高（可选）：用来判断小个子、高个子

不想量：照镜子按感觉，上身（肩胸）和下身（胯臀）写 宽／中／窄，腰写 细／中／粗：
  body --bust 窄 --waist 细 --hip 宽

身材类型：""")
    for sex, bs in BODIES.items():
        for k, D in bs.items():
            print(f"  {sex}·{k}：{D['look']}")
    return 0


def cmd_body(a):
    sex, body, second, how = resolve(a)
    ex = auto_extra(a, sex, extras(a.extra))
    occ = pick_occ(a.occasion) if a.occasion else None
    t = pick_temp(a)
    md = body_md(sex, body, second, how, ex, occ, t)
    out = out_file(a.out, Path.cwd() / f"穿搭建议_{body}_{sex}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}")
    return 0


def cmd_look(a):
    sex, body, second, how = resolve(a, need=False)
    occ = pick_occ(a.occasion)
    t = pick_temp(a)
    print(occ_md(sex, body, occ, t))
    if body is None:
        print("\n（加 --body 或者量 --bust --waist --hip，会按身材再调整）")
    ex = auto_extra(a, sex, extras(a.extra))
    for k in ex:
        print(f"\n{k}：{EXTRA[k][1]}")
    return 0


def cmd_closet(a):
    sex = pick_sex(a.sex)
    if a.init or not a.file:
        out = out_file(a.out, Path.cwd() / "我的衣橱.xlsx")
        write_closet(out, sex, [])
        print(f"已存：{out}（衣橱模板：一行写一件；另有「基础款清单」可以打勾）\n填好以后跑 closet {out.name} 体检，跑 week --closet {out.name} 排一周穿搭")
        return 0
    f, items = read_closet(a.file)
    body = pick_body(a.body, sex) if a.body else None
    res = closet_check(items, sex, body)
    by = {}
    for it in items:
        by[it["cat"]] = by.get(it["cat"], 0) + 1
    print(f"【{f.name}】{len(items)} 件：" + "、".join(f"{k} {v}" for k, v in by.items()))
    print()
    for lv, m in res or [("✔", "基础款齐，颜色也好搭")]:
        print(f"{lv} {m}")
    return 0


def cmd_week(a):
    sex, body, second, how = resolve(a, need=False)
    t = pick_temp(a)
    if t is None:
        t = 18
    plan = day_plan(a)
    lo, word, layer, fw, fm = temp_row(t)
    title = f"一周穿搭（{sex}{'·' + body if body else ''}，约 {t:g}℃ {word}）"
    notes = [f"气温：{layer}；可以穿 {fw if sex == '女' else fm}。", "全身不超过三种颜色；前一天晚上把第二天的衣服挂出来，看看天气预报再换。"]
    if body:
        notes.insert(0, f"{body}：{BODIES[sex][body]['goal']}")
    if a.closet:
        f, items = read_closet(a.closet)
        rows, warn = week_rows(plan, items, sex, body, t)
        head = ["日子", "场合", "上衣／连衣裙", "下装", "外套", "鞋", "配饰", "提醒"]
        widths = [7, 8, 20, 18, 16, 14, 12, 34]
        if warn:
            notes.append(f"衣橱里适合{'、'.join(sorted(warn))}的衣服不够，跑 closet 体检看缺什么。")
        src = f"从 {f.name} 里挑"
    else:
        rows = formula_rows(plan, sex, body, t)
        head = ["日子", "场合", "穿搭公式", "气温", "身材"]
        widths = [7, 8, 46, 26, 34]
        src = "通用公式（给 --closet 衣橱表就从你自己的衣服里挑）"
    out = out_file(a.out, Path.cwd() / f"一周穿搭_{sex}.xlsx")
    write_week(out, head, rows, widths, title, notes)
    for r in rows:
        print("  " + "｜".join(str(x) for x in r if x))
    print(f"\n已存：{out}（{src}）")
    return 0


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path.cwd()
    out = hk.new_path(d / "示例衣橱.xlsx")
    write_closet(out, "女", SAMPLE_ROWS)
    print(f"已存：{out}（13 件，故意写了上衣太多、下装太少、颜色太杂、很少穿的、缺春秋外套和正式的）")
    print(f"跑 closet {out.name} --body 梨形 看看问题；跑 week --closet {out.name} --temp 18 排一周")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def body_args(c):
    c.add_argument("--sex", default="女", help="女 或 男，默认 女")
    c.add_argument("--body", help="已经知道身材：沙漏形、梨形、苹果形、倒三角形、直筒形（男：倒三角形、矩形、圆润形）")
    for k, h in (("bust", "胸围（厘米，或 宽／中／窄）"), ("waist", "腰围（厘米，或 细／中／粗）"), ("hip", "臀围（厘米，或 宽／中／窄）"),
                 ("shoulder", "肩宽（可选）"), ("height", "身高厘米（可选）")):
        c.add_argument("--" + k, help=h)
    c.add_argument("--extra", help="情况，逗号隔开：" + "、".join(EXTRA))


def main(argv=None):
    p = argparse.ArgumentParser(prog="of.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("quiz", help="怎么量身材，有哪几种身材")
    c = s.add_parser("body", help="判断身材，出推荐和少穿的")
    body_args(c)
    c.add_argument("--occasion")
    c.add_argument("--temp", type=float)
    c.add_argument("--season")
    c.add_argument("--out")
    c = s.add_parser("look", help="按场合和气温出穿搭公式")
    body_args(c)
    c.add_argument("--occasion", default="通勤")
    c.add_argument("--temp", type=float)
    c.add_argument("--season")
    c = s.add_parser("closet", help="出衣橱模板，或者给衣橱表体检")
    c.add_argument("file", nargs="?")
    c.add_argument("--init", action="store_true")
    c.add_argument("--sex", default="女")
    c.add_argument("--body")
    c.add_argument("--out")
    c = s.add_parser("week", help="出一周穿搭表 Excel")
    body_args(c)
    c.add_argument("--closet", help="衣橱表（从里面挑）")
    c.add_argument("--occasion", default="通勤", help="工作日的场合，默认 通勤")
    c.add_argument("--days", help="七天各是什么场合，逗号隔开")
    c.add_argument("--temp", type=float)
    c.add_argument("--season")
    c.add_argument("--out")
    c = s.add_parser("sample", help="出一份有问题的示例衣橱")
    c.add_argument("--out", help="存到哪个文件夹")
    return hk.run(p, {"quiz": cmd_quiz, "body": cmd_body, "look": cmd_look, "closet": cmd_closet, "week": cmd_week,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
