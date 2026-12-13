"""证书奖状批量生成：读名单 Excel（姓名、奖项/称号、单位、事由、日期，列名可配），按内置四种版式
（奖状、荣誉证书、结业证书、聘书；横版 A4，边框和标题全部用 Pillow 画，不用外部图片）逐人出 PNG，
自动编号（前缀-年份-流水号）、落款日期写成「二〇二六年十二月五日」，再出合订打印 PDF 和发放清单 Excel
（编号、姓名、奖项、文件名、领取签字栏）。全部在本机做，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import glob
import io
import os
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
EXCEL_EPOCH = datetime(1899, 12, 30)
FW = str.maketrans("０１２３４５６７８９．／－：　", "0123456789./-: ")

# ---------- 版式 ----------
# c1 主色、c2 金色、bg 底色、orn 边带花样、prefix 编号前缀
STYLES = {
    "奖状": {"title": "奖　状", "c1": (178, 34, 34), "c2": (201, 162, 39), "bg": (255, 251, 240),
             "orn": "star", "prefix": "JZ", "tail": "特发此状，以资鼓励。"},
    "荣誉证书": {"title": "荣誉证书", "c1": (140, 20, 30), "c2": (196, 154, 48), "bg": (253, 249, 238),
             "orn": "diamond", "prefix": "RY", "tail": "特发此证，以资鼓励。"},
    "结业证书": {"title": "结业证书", "c1": (31, 58, 104), "c2": (176, 141, 60), "bg": (248, 250, 252),
             "orn": "dot", "prefix": "JY", "tail": "特发此证。"},
    "聘书": {"title": "聘　书", "c1": (120, 20, 20), "c2": (190, 150, 60), "bg": (255, 250, 242),
             "orn": "key", "prefix": "PS", "tail": "特发此书。"},
}
STYLE_ALIAS = {
    "奖状": "奖状", "jiangzhuang": "奖状", "award": "奖状", "jz": "奖状",
    "荣誉": "荣誉证书", "荣誉证书": "荣誉证书", "rongyu": "荣誉证书", "honor": "荣誉证书", "ry": "荣誉证书",
    "结业": "结业证书", "结业证书": "结业证书", "jieye": "结业证书", "培训": "结业证书", "jy": "结业证书",
    "聘书": "聘书", "pinshu": "聘书", "聘任": "聘书", "ps": "聘书",
}

# A4 横版，150 dpi
DPI = 150
W, H = 1754, 1240
BODY_L, BODY_R = 250, W - 250
NAME_MAX = 16          # 名字超过这个字数排不下
NAME_WARN = 8          # 超过这个字数字号会自动缩小
AWARD_WARN = 30

# ---------- 字体 ----------
FONT_CANDIDATES = [
    # macOS
    "/System/Library/Fonts/Supplemental/Songti.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/STHeiti Medium.ttc",
    "/System/Library/Fonts/STHeiti Light.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/Library/Fonts/Songti.ttc",
    "/Library/Fonts/Arial Unicode.ttf",
    "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    # Windows
    "C:/Windows/Fonts/simsun.ttc",
    "C:/Windows/Fonts/STSONG.TTF",
    "C:/Windows/Fonts/msyh.ttc",
    "C:/Windows/Fonts/msyh.ttf",
    "C:/Windows/Fonts/simhei.ttf",
    "C:/Windows/Fonts/simkai.ttf",
    # Linux
    "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSerifCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/google-noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
    "/usr/share/fonts/wqy-zenhei/wqy-zenhei.ttc",
    "/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf",
]
FONT_GLOBS = ["/usr/share/fonts/**/*CJK*.tt[cf]", "/usr/share/fonts/**/*CJK*.otf",
              "/usr/share/fonts/**/wqy*.tt[cf]"]

FONT_TIP = ("用 --font 指定一个中文字体文件，例如：\n"
             "  macOS：--font /System/Library/Fonts/Supplemental/Songti.ttc\n"
             "  Windows：--font C:/Windows/Fonts/simsun.ttc（或 msyh.ttc）\n"
             "  Linux：先装 fonts-noto-cjk（apt install fonts-noto-cjk），"
             "再 --font /usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc\n"
             "字体文件后缀是 .ttf / .ttc / .otf，跑 doctor 能看到找没找到。")
FONT_HELP = "没找到能显示中文的字体。" + FONT_TIP

ALIASES = {
    "name": ("姓名", "名字", "获奖人", "获奖者", "学员姓名", "学员", "受聘人", "人员", "员工姓名", "学生姓名"),
    "award": ("奖项", "称号", "荣誉称号", "获奖名称", "奖项名称", "荣誉", "获奖等级", "课程", "课程名称",
              "培训项目", "培训名称", "职务", "聘任职务", "岗位", "聘任岗位"),
    "unit": ("单位", "部门", "所在单位", "工作单位", "班级", "学校", "所属部门", "院系"),
    "detail": ("事由", "活动", "活动名称", "赛事", "比赛", "项目", "评选活动", "培训时间", "学习期间", "聘期",
               "说明"),
    "date": ("日期", "颁发日期", "落款日期", "发证日期", "获奖日期", "颁奖日期", "结业日期", "聘任日期"),
    "no": ("编号", "证书编号", "证号"),
    "style": ("版式", "证书类型", "类型"),
}
FIELD_CN = {"name": "姓名", "award": "奖项", "unit": "单位", "detail": "事由", "date": "日期",
            "no": "编号", "style": "版式"}
FIELD_ORDER = ["name", "award", "unit", "detail", "date", "no", "style"]


# ---------- 小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "").replace("＊", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def clean_name(s):
    return re.sub(r"[\s　]+", "", str(s or ""))


def safe_file(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", str(s)).strip("_") or "未命名"


def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        f = float(v)
        if 20000 <= f <= 80000:
            return (EXCEL_EPOCH + timedelta(days=f)).date()
        if 19000101 <= int(f) <= 20991231:
            s = str(int(f))
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:]))
            except ValueError:
                return None
        return None
    s = str(v).strip().translate(FW).split("T")[0].split(" ")[0]
    m = re.fullmatch(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", s) or re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


CN_DIGIT = "〇一二三四五六七八九"


def cn_num(n):
    if n < 10:
        return CN_DIGIT[n]
    if n < 20:
        return "十" + (CN_DIGIT[n % 10] if n % 10 else "")
    return CN_DIGIT[n // 10] + "十" + (CN_DIGIT[n % 10] if n % 10 else "")


def cn_date(d):
    return "".join(CN_DIGIT[int(c)] for c in str(d.year)) + f"年{cn_num(d.month)}月{cn_num(d.day)}日"


def pick_style(text):
    if not text:
        return None
    return STYLE_ALIAS.get(str(text).strip().lower()) or STYLE_ALIAS.get(norm(text))


# ---------- 字体 ----------

def _has_cjk(font):
    """同一字体里两个不同的汉字画出来一样，说明都是方块（缺字）。"""
    from PIL import Image, ImageDraw

    def pic(ch):
        im = Image.new("L", (60, 60), 0)
        ImageDraw.Draw(im).text((5, 5), ch, font=font, fill=255)
        return im.tobytes()
    try:
        a, b = pic("证"), pic("书")
        return any(a) and a != b
    except Exception:  # noqa: BLE001
        return False


def _faces(path):
    from PIL import ImageFont
    out = []
    for i in range(16):
        try:
            f = ImageFont.truetype(path, 40, index=i)
        except Exception:  # noqa: BLE001
            break
        out.append((i, f.getname()))
        if not path.lower().endswith(".ttc"):
            break
    return out


def _choose(faces, want):
    for words in want:
        for i, (fam, sty) in faces:
            t = f"{fam} {sty}".lower()
            if all(w in t for w in words):
                return i
    return faces[0][0]


def find_font(user=None):
    """返回 {"path","body","title","names"}；找不到返回 None。"""
    from PIL import ImageFont
    paths = []
    if user:
        p = Path(user).expanduser()
        if not p.is_file():
            raise hk.UserError(f"--font 指定的字体文件不存在：{user}\n" + FONT_TIP)
        paths = [str(p)]
    else:
        paths = [p for p in FONT_CANDIDATES if os.path.isfile(p)]
        if not paths and os.path.isdir("/usr/share/fonts"):
            for g in FONT_GLOBS:
                paths += sorted(glob.glob(g, recursive=True))
    for p in paths:
        faces = _faces(p)
        if not faces:
            continue
        body = _choose(faces, [("songti sc", "regular"), ("stsong",), ("sc", "regular"), ("regular",)])
        title = _choose(faces, [("songti sc", "black"), ("songti sc", "bold"), ("sc", "bold"), ("sc", "medium"),
                                ("bold",), ("medium",)])
        if not _has_cjk(ImageFont.truetype(p, 40, index=body)):
            if user:
                raise hk.UserError(f"{Path(p).name} 里没有中文字形，画出来会是方块。\n" + FONT_TIP)
            continue
        names = {i: f"{a} {b}" for i, (a, b) in faces}
        return {"path": p, "body": body, "title": title, "names": names}
    if user:
        raise hk.UserError(f"{user} 打不开，不是能用的字体文件。\n" + FONT_TIP)
    return None


class Fonts:
    def __init__(self, info):
        self.info = info
        self.cache = {}

    def get(self, size, bold=False):
        from PIL import ImageFont
        k = (size, bold)
        if k not in self.cache:
            idx = self.info["title" if bold else "body"]
            self.cache[k] = ImageFont.truetype(self.info["path"], size, index=idx)
        return self.cache[k]


# ---------- 读表 ----------

def parse_map(text):
    """--map 姓名=学员,奖项=获奖名称"""
    out = {}
    if not text:
        return out
    cn2f = {v: k for k, v in FIELD_CN.items()}
    for part in re.split(r"[,，;；]", text):
        if not part.strip():
            continue
        if "=" not in part and "＝" not in part:
            raise hk.UserError(f"--map 写法不对：「{part}」。要写成 姓名=学员,奖项=获奖名称")
        k, v = re.split(r"[=＝]", part, maxsplit=1)
        k = k.strip()
        f = cn2f.get(k) or (k if k in FIELD_CN else None)
        if not f:
            raise hk.UserError(f"--map 里「{k}」不认识，能配的有：" + "、".join(FIELD_CN.values()))
        out[f] = v.strip()
    return out


def match_headers(cells, fixed):
    found, used = {}, set()
    for f, col in fixed.items():
        for j, raw in enumerate(cells):
            if norm(raw) == norm(col) and j not in used:
                found[f] = j
                used.add(j)
                break
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h or j in used:
            continue
        best, bs = None, (0, 0)
        for f in FIELD_ORDER:
            if f in found or f in fixed:
                continue
            for a in ALIASES[f]:
                a = norm(a)
                sc = 3 if h == a else 2 if len(a) >= 2 and h.startswith(a) else 1 if len(a) >= 2 and a in h else 0
                if sc and (sc, len(a)) > bs:
                    best, bs = f, (sc, len(a))
        if best:
            found[best] = j
            used.add(j)
    return found


def read_rows(f, sheet=None):
    if f.suffix.lower() == ".csv":
        text = hk.read_text(f)
        return {f.stem: [list(r) for r in csv.reader(io.StringIO(text))]}
    if f.suffix.lower() not in (".xlsx", ".xlsm"):
        raise hk.UserError(f"{f.name} 不是 .xlsx / .xlsm / .csv，名单请存成 Excel 或 CSV")
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}")
    names = wb.sheetnames
    if sheet:
        if sheet not in names:
            raise hk.UserError(f"{f.name} 里没有「{sheet}」这张表；现有：" + "、".join(names))
        names = [sheet]
    out = {nm: [list(r) for r in wb[nm].iter_rows(values_only=True)] for nm in names}
    wb.close()
    return out


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    fixed = parse_map(getattr(a, "map", None))
    best = None
    for nm, rows in read_rows(f, getattr(a, "sheet", None)).items():
        for i, r in enumerate(rows[:15]):
            cols = match_headers(r, fixed)
            if "name" not in cols:
                continue
            sc = len(cols) + (3 if "award" in cols else 0)
            if best is None or sc > best[0]:
                best = (sc, nm, rows, i, cols)
    if best is None:
        hint = "；--map 里配的列名也没对上" if fixed else ""
        raise hk.UserError(f"{f.name} 里没认出「姓名」列{hint}。第一行写 姓名、奖项、单位、事由、日期；"
                           "列名不一样用 --map 姓名=学员,奖项=获奖名称 指定。没有示例可以先跑 sample。")
    _, sheet, rows, hrow, cols = best
    recs = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue

        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None
        raw_date = g("date")
        recs.append({"row": i + 1, "name": clean_name(sval(g("name"))), "name_raw": sval(g("name")),
                     "award": sval(g("award")), "unit": sval(g("unit")), "detail": sval(g("detail")),
                     "raw_date": raw_date, "date": parse_date(raw_date), "no": sval(g("no")),
                     "style_raw": sval(g("style")), "style": pick_style(sval(g("style")))})
    return f, sheet, hrow, cols, recs


# ---------- 检查 ----------

def find_issues(recs, cols, default_date):
    out = []   # (级别, 行, 姓名, 问题, 怎么改)
    seen = {}
    for r in recs:
        seen.setdefault(r["name"], []).append(r)
    for r in recs:
        n = r["name"]
        if not n:
            out.append(("✘", r["row"], "（空）", "姓名空着", "补上姓名，或者删掉这一行"))
        elif len(n) > NAME_MAX:
            out.append(("✘", r["row"], n, f"名字 {len(n)} 个字，证书上排不下（最多 {NAME_MAX} 个字）",
                        "核对是不是把单位、备注写进了姓名格；外文名可以用简写"))
        elif len(n) > NAME_WARN:
            out.append(("⚠", r["row"], n, f"名字 {len(n)} 个字，字号会自动缩小", "出图后看一眼这一张"))
        if r["name_raw"] and r["name_raw"] != r["name"] and n:
            out.append(("⚠", r["row"], n, f"姓名里有空格「{r['name_raw']}」，证书上会去掉", "确认去掉空格没问题"))
        if "award" in cols and not r["award"]:
            out.append(("✘", r["row"], n or "（空）", "奖项/称号空着", "补上奖项，例如「优秀员工」「一等奖」"))
        elif len(r["award"]) > AWARD_WARN:
            out.append(("⚠", r["row"], n, f"奖项 {len(r['award'])} 个字，正文会挤", "能缩写就缩写，出图后看一眼"))
        if "date" in cols and sval(r["raw_date"]) and r["date"] is None:
            out.append(("✘", r["row"], n, f"日期「{sval(r['raw_date'])}」认不出",
                        "写成 2026-12-05、2026/12/5 或 2026年12月5日；只写月份不行"))
        elif r["date"] and abs((r["date"] - date.today()).days) > 366:
            out.append(("⚠", r["row"], n, f"日期 {r['date']} 离今天超过一年", "确认年份没写错"))
        if r["style_raw"] and not r["style"]:
            out.append(("✘", r["row"], n, f"版式「{r['style_raw']}」认不出", "写 奖状 / 荣誉证书 / 结业证书 / 聘书"))
    for n, rs in seen.items():
        if not n or len(rs) < 2:
            continue
        rows = "、".join(str(x["row"]) for x in rs)
        same = {(x["award"], x["unit"]) for x in rs}
        if len(same) < len(rs):
            out.append(("✘", rs[0]["row"], n, f"重复行：第 {rows} 行姓名、奖项、单位都一样", "删掉多余的行，否则会发两张"))
        else:
            out.append(("⚠", rs[0]["row"], n, f"重名：第 {rows} 行", "单位或奖项不同，确认是不是两个人；最好加单位列区分"))
    nos = {}
    for r in recs:
        if r["no"]:
            nos.setdefault(r["no"], []).append(str(r["row"]))
    for k, v in nos.items():
        if len(v) > 1:
            out.append(("✘", int(v[0]), k, f"编号重复：第 {'、'.join(v)} 行都是 {k}", "改成不同编号，或删掉编号列让脚本自动编"))
    if "date" not in cols:
        out.append(("⚠", 0, "—", f"没有日期列，落款日期统一用 {default_date}", "要别的日期加 --date 2026-12-20"))
    return sorted(out, key=lambda x: (x[0] != "✘", x[1]))


def print_issues(issues):
    for lv, row, n, what, fix in issues:
        where = f"第 {row} 行" if row else "整表"
        print(f"  {lv} {where}　{n}：{what}\n      → {fix}")


# ---------- 画图 ----------

def text_w(font, s):
    return font.getlength(s)


def draw_spaced(d, cx, y, s, font, fill, gap):
    total = sum(text_w(font, c) for c in s) + gap * (len(s) - 1)
    x = cx - total / 2
    for c in s:
        d.text((x, y), c, font=font, fill=fill)
        x += text_w(font, c) + gap
    return total


def star(d, cx, cy, r, fill):
    import math
    pts = []
    for k in range(10):
        ang = -math.pi / 2 + k * math.pi / 5
        rr = r if k % 2 == 0 else r * 0.42
        pts.append((cx + rr * math.cos(ang), cy + rr * math.sin(ang)))
    d.polygon(pts, fill=fill)


def diamond(d, cx, cy, r, fill, outline=None):
    d.polygon([(cx, cy - r), (cx + r, cy), (cx, cy + r), (cx - r, cy)], fill=fill, outline=outline)


def band(d, st, x0, y0, x1, y1):
    """在两道框之间画一圈花样。"""
    c1, c2, kind = st["c1"], st["c2"], st["orn"]
    step = 34
    mid_t, mid_b = (y0 + 66) , (y1 - 66)
    mid_l, mid_r = (x0 + 66), (x1 - 66)
    xs = range(int(x0 + 110), int(x1 - 100), step)
    ys = range(int(y0 + 110), int(y1 - 100), step)
    for x in xs:
        for y in (mid_t, mid_b):
            if kind == "diamond":
                diamond(d, x, y, 8, c2)
            elif kind == "dot":
                d.ellipse((x - 5, y - 5, x + 5, y + 5), fill=c2)
            elif kind == "star":
                star(d, x, y, 9, c2)
            else:
                d.rectangle((x - 9, y - 4, x + 9, y + 4), outline=c2, width=2)
    for y in ys:
        for x in (mid_l, mid_r):
            if kind == "diamond":
                diamond(d, x, y, 8, c2)
            elif kind == "dot":
                d.ellipse((x - 5, y - 5, x + 5, y + 5), fill=c2)
            elif kind == "star":
                star(d, x, y, 9, c2)
            else:
                d.rectangle((x - 4, y - 9, x + 4, y + 9), outline=c2, width=2)


def frame(d, st):
    c1, c2 = st["c1"], st["c2"]
    d.rectangle((30, 30, W - 30, H - 30), outline=c1, width=16)
    d.rectangle((50, 50, W - 50, H - 50), outline=c2, width=3)
    band(d, st, 50, 50, W - 50, H - 50)
    d.rectangle((96, 96, W - 96, H - 96), outline=c2, width=3)
    d.rectangle((104, 104, W - 104, H - 104), outline=c1, width=2)
    # 四个角
    for cx, cy in ((116, 116), (W - 116, 116), (116, H - 116), (W - 116, H - 116)):
        diamond(d, cx, cy, 34, c1)
        diamond(d, cx, cy, 22, c2)
        diamond(d, cx, cy, 10, st["bg"])
    for cx, cy in ((76, 76), (W - 76, 76), (76, H - 76), (W - 76, H - 76)):
        d.rectangle((cx - 14, cy - 14, cx + 14, cy + 14), fill=c1)
        d.rectangle((cx - 7, cy - 7, cx + 7, cy + 7), fill=c2)


def wrap(text, font, width, indent=0.0):
    """按像素宽度折行；句读不放行首。"""
    lines, cur, first = [], "", True
    no_head = "，。、；：！？」』）》,.;:!?)"
    for ch in text:
        lim = width - (indent if first else 0)
        if text_w(font, cur + ch) > lim and cur:
            if ch in no_head:
                cur += ch
                continue
            lines.append((cur, first))
            cur, first = ch, False
        else:
            cur += ch
    if cur:
        lines.append((cur, first))
    return lines


def body_text(style, r, org):
    award, detail = r["award"], r["detail"]
    tail = STYLES[style]["tail"]
    if style == "奖状":
        s = f"在{detail}中表现突出，荣获{award}。" if detail else f"荣获{award}。"
    elif style == "荣誉证书":
        s = f"在{detail}中成绩突出，被评为「{award}」。" if detail else f"被评为「{award}」。"
    elif style == "结业证书":
        s = (f"于{detail}参加{award}学习，" if detail else f"参加{award}学习，") + "完成全部课程，经考核合格，准予结业。"
    else:
        s = f"兹聘请您为{org or '本单位'}{award}" + (f"，聘期{detail}" if detail else "") + "。"
    return s + tail


def render(r, style, fonts, title, org, issue_date, number, suffix):
    from PIL import Image, ImageDraw
    st = STYLES[style]
    img = Image.new("RGB", (W, H), st["bg"])
    d = ImageDraw.Draw(img)
    frame(d, st)
    c1, c2 = st["c1"], st["c2"]
    ink = (40, 32, 28)

    # 编号
    fn = fonts.get(26)
    s = f"编号：{number}"
    d.text((W - 150 - text_w(fn, s), 140), s, font=fn, fill=(110, 100, 90))

    # 标题
    tt = title or st["title"]
    tsize = 128 if len(tt.replace("　", "")) <= 4 else max(72, int(128 * 4 / len(tt)))
    ft = fonts.get(tsize, bold=True)
    gap = 40 if len(tt) <= 4 else 12
    tw = draw_spaced(d, W / 2, 175, tt, ft, c1, gap)
    if tw > W - 420:
        raise hk.UserError(f"标题「{tt}」太长排不下，--title 控制在 10 个字以内")
    ly = 175 + tsize + 38
    d.line((W / 2 - 360, ly, W / 2 - 40, ly), fill=c2, width=3)
    d.line((W / 2 + 40, ly, W / 2 + 360, ly), fill=c2, width=3)
    if st["orn"] == "star":
        star(d, W / 2, ly, 22, c2)
        star(d, W / 2 - tw / 2 - 70, 175 + tsize * 0.55, 26, c2)
        star(d, W / 2 + tw / 2 + 70, 175 + tsize * 0.55, 26, c2)
    else:
        diamond(d, W / 2, ly, 16, c2)

    # 称呼行：单位 + 名字（大号）+ 称呼
    width = BODY_R - BODY_L
    y = ly + 70
    fb = fonts.get(46)
    name = r["name"]
    nsize = 76
    cap = width * 0.55
    fname = fonts.get(nsize, bold=True)
    while text_w(fname, name) > cap and nsize > 40:
        nsize -= 2
        fname = fonts.get(nsize, bold=True)
    if text_w(fname, name) > cap:
        raise hk.UserError(f"第 {r['row']} 行「{name}」太长，证书上排不下")
    pre = (r["unit"] + "　") if r["unit"] and style != "聘书" else ""
    if style == "聘书":
        pre = ""
    post = f" {suffix}：" if suffix else "："
    if text_w(fb, pre) + text_w(fname, name) + text_w(fb, post) > width:
        pre = ""
    x = BODY_L
    base = y + nsize            # 基线对齐
    d.text((x, base), pre, font=fb, fill=ink, anchor="ls")
    x += text_w(fb, pre)
    d.text((x, base), name, font=fname, fill=c1, anchor="ls")
    nw = text_w(fname, name)
    d.line((x - 6, base + 12, x + nw + 6, base + 12), fill=c2, width=2)
    x += nw
    d.text((x, base), post, font=fb, fill=ink, anchor="ls")

    # 正文
    sign_top = H - 330
    para = body_text(style, r, org)
    top = base + 50
    for size in range(46, 32, -2):
        fb = fonts.get(size)
        lh = int(size * 1.75)
        lines = wrap(para, fb, width, indent=text_w(fb, "　　"))
        if top + lh * len(lines) <= sign_top - 20:
            break
    else:
        raise hk.UserError(f"第 {r['row']} 行「{name}」奖项/事由太长，正文排不下，缩短一些再出")
    yy = top
    for s, first in lines:
        d.text((BODY_L + (text_w(fb, "　　") if first else 0), yy + size), s, font=fb, fill=ink, anchor="ls")
        yy += lh

    # 落款
    fs = fonts.get(42)
    dt = cn_date(issue_date)
    lines2 = [x for x in (org, dt) if x]
    cxr = BODY_R - 120
    wmax = max(text_w(fs, s) for s in lines2)
    cx = min(cxr, BODY_R - wmax / 2)
    sy = H - 290
    for s in lines2:
        d.text((cx, sy), s, font=fs, fill=ink, anchor="ma")
        sy += 70
    return img


# ---------- 命令 ----------

def default_date(a):
    if getattr(a, "date", None):
        d = parse_date(a.date)
        if not d:
            raise hk.UserError(f"--date「{a.date}」认不出，写成 2026-12-05")
        return d
    return date.today()


def cmd_check(a):
    f, sheet, hrow, cols, recs = load(a)
    dd = default_date(a)
    print(f"检查：{f.name}（工作表「{sheet}」，表头第 {hrow + 1} 行，名单 {len(recs)} 行）")
    print("认出：" + "、".join(f"{FIELD_CN[k]}" for k in FIELD_ORDER if k in cols))
    if "award" not in cols:
        print("提示：没认出「奖项」列，证书正文会缺奖项；列名不一样用 --map 奖项=你的列名。")
    if not recs:
        raise hk.UserError("表头下面没有名单，先把人填进去")
    issues = find_issues(recs, cols, dd)
    if not issues:
        print("\n没发现问题，可以直接 make。")
    else:
        print()
        print_issues(issues)
    nb = sum(1 for x in issues if x[0] == "✘")
    nw = len(issues) - nb
    print(f"\n汇总：{len(recs)} 人；✘ {nb} 条，⚠ {nw} 条")
    if nb:
        print("✘ 的行 make 时会跳过（完全重复的只出第一张），改完再出更省事。")
    info = find_font(a.font)
    print("字体：" + (f"{Path(info['path']).name}（{info['names'][info['body']]}）" if info else
                         "没找到中文字体，make 前要用 --font 指定"))
    return 0


def cmd_make(a):
    from PIL import Image
    f, sheet, hrow, cols, recs = load(a)
    if not recs:
        raise hk.UserError("表头下面没有名单，先把人填进去")
    base_style = pick_style(a.style) if a.style else "荣誉证书"
    if not base_style:
        raise hk.UserError(f"--style「{a.style}」认不出，写 奖状 / 荣誉证书 / 结业证书 / 聘书")
    info = find_font(a.font)
    if not info:
        raise hk.UserError(FONT_HELP)
    fonts = Fonts(info)
    dd = default_date(a)
    if a.title and len(a.title) > 10:
        raise hk.UserError("--title 太长，证书标题控制在 10 个字以内")
    issues = find_issues(recs, cols, dd)
    bad_rows = {}
    for lv, row, _, what, _ in issues:
        if lv == "✘" and row and row not in bad_rows and "重复" not in what:
            bad_rows[row] = what
    seen = set()
    for r in recs:                      # 完全重复的行只出第一张
        k = (r["name"], r["award"], r["unit"])
        if k in seen and r["row"] not in bad_rows:
            bad_rows[r["row"]] = "和前面某行姓名、奖项、单位完全一样，只出一张"
        seen.add(k)

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    imgdir = hk.new_path(outdir / "证书图片")
    imgdir.mkdir(parents=True)
    print(f"读表：{f.name}（工作表「{sheet}」）{len(recs)} 人；认出 " +
          "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    print(f"字体：{info['path']}（正文 {info['names'][info['body']]}，标题 {info['names'][info['title']]}）")

    counters, used_no = {}, {r["no"] for r in recs if r["no"]}
    done, skipped, pages = [], [], []
    for r in recs:
        if r["row"] in bad_rows:
            skipped.append((r, bad_rows[r["row"]]))
            continue
        style = r["style"] or base_style
        st = STYLES[style]
        d = r["date"] or dd
        if r["no"]:
            number = r["no"]
        else:
            prefix = a.prefix if a.prefix is not None else st["prefix"]
            k = (prefix, d.year)
            while True:
                counters[k] = counters.get(k, a.start - 1) + 1
                number = f"{prefix}-{d.year}-{counters[k]:03d}" if prefix else f"{d.year}-{counters[k]:03d}"
                if number not in used_no:
                    break
            used_no.add(number)
        try:
            img = render(r, style, fonts, a.title, a.org, d, number, a.suffix)
        except hk.UserError as e:
            skipped.append((r, str(e)))
            continue
        fn = f"{safe_file(number)}_{safe_file(r['name'])}.png"
        p = imgdir / fn
        img.save(str(p), dpi=(DPI, DPI))
        pages.append(p)
        done.append({"no": number, "name": r["name"], "unit": r["unit"], "award": r["award"], "style": style,
                     "date": d, "file": f"{imgdir.name}/{fn}"})
    if not done:
        raise hk.UserError("一张都没出：名单每行都有问题，先跑 check")

    pdf = hk.new_path(outdir / "证书合订.pdf")
    first = Image.open(pages[0]).convert("RGB")
    rest = (Image.open(p).convert("RGB") for p in pages[1:])
    first.save(str(pdf), "PDF", save_all=True, append_images=list(rest), resolution=DPI)

    xlsx = hk.new_path(outdir / "发放清单.xlsx")
    write_list(xlsx, done, skipped, f.name)

    print(f"\n已出 {len(done)} 张（{len({x['style'] for x in done})} 种版式），跳过 {len(skipped)} 行")
    print(f"  {imgdir}/　逐人 PNG（A4 横版 {W}×{H}，{DPI} dpi）")
    print(f"  {pdf}　合订打印 PDF，{len(done)} 页")
    print(f"  {xlsx}　发放清单（编号、姓名、奖项、文件名、领取签字栏）")
    for r, why in skipped:
        print(f"  ✘ 跳过第 {r['row']} 行「{r['name'] or '（空）'}」：{why}")
    print("\n打印：PDF 用 A4 横向、「实际大小」或「适合页面」打；先打一张对边框位置再批量打。"
          "落款处留白给盖章。")
    return 0


def write_list(out, done, skipped, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    thin = Side(style="thin", color="999999")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    ws = wb.active
    ws.title = "发放清单"
    ws.cell(1, 1, f"证书发放清单（来源：{src}，共 {len(done)} 张）").font = Font(bold=True, size=13)
    head = ["序号", "编号", "姓名", "单位", "奖项/称号", "版式", "落款日期", "文件名", "领取签字", "领取日期"]
    widths = [6, 16, 12, 16, 24, 10, 12, 34, 14, 12]
    for j, (h, w) in enumerate(zip(head, widths), 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bd
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, x in enumerate(done, 1):
        vals = [i, x["no"], x["name"], x["unit"], x["award"], x["style"], x["date"].strftime("%Y-%m-%d"),
                x["file"], "", ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(3 + i, j, v)
            c.border = bd
            c.alignment = Alignment(vertical="center", horizontal="center" if j in (1, 6, 7) else "left")
        ws.row_dimensions[3 + i].height = 28
    ws.freeze_panes = "A4"
    ws.print_title_rows = "3:3"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if skipped:
        w2 = wb.create_sheet("没出的")
        for j, h in enumerate(["行号", "姓名", "奖项", "原因"], 1):
            c = w2.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor=WARN_FILL)
        for i, (r, why) in enumerate(skipped, 2):
            for j, v in enumerate([r["row"], r["name"] or "（空）", r["award"], why], 1):
                w2.cell(i, j, v)
        for j, w in enumerate([8, 14, 24, 60], 1):
            w2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    today = date.today()
    rows = [
        ("张伟", "年度优秀员工", "销售一部", "2026年度先进评选", today),
        ("李娜", "年度优秀员工", "财务部", "2026年度先进评选", today),
        ("王强", "最佳新人奖", "研发中心", "2026年度先进评选", today),
        ("刘洋", "技术创新奖", "研发中心", "2026年度先进评选", today),
        ("陈静", "优秀管理者", "人力资源部", "2026年度先进评选", today),
        ("杨帆", "服务之星", "客服中心", "2026年度先进评选", today),
        ("赵敏", "销售冠军", "销售二部", "2026年度先进评选", today),
        ("黄磊", "安全生产先进个人", "生产部", "2026年度先进评选", today),
        ("周婷", "优秀团队贡献奖", "市场部", "2026年度先进评选", today),
        ("吴昊", "金牌讲师", "培训中心", "2026年度先进评选", today),
        ("阿依古丽·买买提", "年度优秀员工", "新疆分公司", "2026年度先进评选", today),
        ("张伟", "质量标兵", "生产部", "2026年度先进评选", today),
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "获奖名单"
    head = ["姓名", "奖项", "单位", "事由", "日期"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([18, 20, 14, 22, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    out = hk.new_path(outdir / "获奖名单.xlsx")
    wb.save(str(out))
    print(f"已存：{out}（{len(rows)} 人，落款日期都是今天 {today}）")
    print("里面故意留了两处提醒：")
    print("  1. 两个「张伟」（销售一部、生产部，奖项不同）——重名，确认是两个人")
    print("  2. 「阿依古丽·买买提」8 个字以上——字号会自动缩小")
    print("\n接着跑：check 获奖名单.xlsx　→　make 获奖名单.xlsx --style 荣誉 --org 某某科技有限公司")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import PIL
        from PIL import Image
        Image.new("RGB", (10, 10)).save(io.BytesIO(), "PDF")
        print(f"Pillow {PIL.__version__}：能画证书 PNG，能存多页 PDF")
    except ImportError:
        ok = False
        print("Pillow 没装：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"Pillow 能 import，但存 PDF 失败：{e}")
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读名单、能写发放清单")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    if ok:
        try:
            info = find_font(None)
        except hk.UserError:
            info = None
        if info:
            print(f"中文字体：{info['path']}")
            print(f"  正文用 {info['names'][info['body']]}，标题用 {info['names'][info['title']]}；"
                  "要换字体加 --font 字体文件路径")
        else:
            ok = False
            print(FONT_HELP)
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("file")
        c.add_argument("--sheet", help="Excel 里哪张表")
        c.add_argument("--map", help="列名不一样时指定：姓名=学员,奖项=获奖名称,单位=班级")
        c.add_argument("--date", help="名单里没日期时的落款日期（默认今天）")
        c.add_argument("--font", help="中文字体文件路径（.ttf/.ttc/.otf）")

    c = s.add_parser("make", help="批量出证书 PNG、合订 PDF、发放清单")
    common(c)
    c.add_argument("--style", help="奖状 / 荣誉证书 / 结业证书 / 聘书（默认荣誉证书）")
    c.add_argument("--title", help="换标题，例如「优秀学员」（10 字以内）")
    c.add_argument("--org", default="", help="落款单位，例如「某某科技有限公司」")
    c.add_argument("--suffix", default="同志", help="名字后的称呼（默认「同志」，可写「同学」，写 \"\" 去掉）")
    c.add_argument("--prefix", help="编号前缀（默认按版式：JZ/RY/JY/PS；写 \"\" 不要前缀）")
    c.add_argument("--start", type=int, default=1, help="流水号从几开始（默认 1）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="查名单：姓名空、重名、名字太长、奖项空、日期格式")
    common(c)

    c = s.add_parser("sample", help="造一份 12 人的示例获奖名单")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"make": cmd_make, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
