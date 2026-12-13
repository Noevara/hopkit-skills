"""宣传片脚本（门店、餐饮、学校、培训、企业、产品、活动、活动回顾、文旅、招聘）：按类型和秒数出脚本骨架（每段几秒、
几个镜头、景别、拍什么、旁白多少字、字幕）；检查脚本：没填的【】、时长、开头 3 秒、打招呼、广告用语（最、第一、国家级、
包过、根治）、学校宣传升学率、结尾有没有地址和报名方式、没写画面、景别单一、镜头太长、出镜的人要授权；
出分镜表 Excel（分镜、拍摄清单、准备清单、段落时长）、旁白字幕 srt 和配音用的纯旁白。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
from pv_data import ABSOLUTE, KIND_ALIAS, KINDS, MOVES, PAD, PEOPLE, PREP, PROMISE, SCHOOL, SHOT_SIZES

TEXT_EXT = (".md", ".txt", ".docx")
SPEED = 4.0  # 宣传片旁白比解说慢，每秒 4 个字左右
SUB_MAX = 16
LENGTHS = (15, 30, 60, 90, 120, 180)
VIS = re.compile(r"^\s*(?:[>*\-]\s*)?(?:画面|镜头|镜\s*\d+)\s*[：:]\s*(.*)$")
SAY = re.compile(r"^\s*(?:[>*\-]\s*)?(?:旁白|解说|口播|配音|同期声|采访)\s*[：:]\s*(.*)$")
CAP = re.compile(r"^\s*(?:[>*\-]\s*)?(?:字幕|花字|文字|标题)\s*[：:]\s*(.*)$")
MUS = re.compile(r"^\s*(?:[>*\-]\s*)?(?:音乐|配乐|BGM|音效)\s*[：:]\s*(.*)$", re.I)
SECS = re.compile(r"[（(]\s*(\d+(?:\.\d+)?)\s*(?:秒|s|S)\s*[）)]|(\d+(?:\.\d+)?)\s*(?:秒|s)\s*$")
PAREN_SECS = re.compile(r"[（(]([^（）()]*?)(\d+(?:\.\d+)?)\s*(?:秒|s|S)([^（）()]*)[）)]")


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


def take_secs(v):
    """画面行里的秒数：（3秒）、（特写 3秒）、行尾 3秒 都认；返回 (秒数, 去掉秒数的画面)"""
    m = PAREN_SECS.search(v)
    if m:
        rest = " ".join(x.strip(" ，,、") for x in (m.group(1), m.group(3)) if x.strip(" ，,、"))
        return float(m.group(2)), (v[:m.start()] + (f"（{rest}）" if rest else "") + v[m.end():]).strip()
    m = SECS.search(v)
    if m:
        return float(m.group(1) or m.group(2)), SECS.sub("", v).strip()
    return None, v.strip()


def count(s):
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"[A-Za-z]+|\d+(?:\.\d+)?", s))


def fmt_t(x):
    return f"{int(x // 60)}:{int(x % 60):02d}"


def fmt_srt(x):
    ms = int(round(x * 1000))
    return f"{ms // 3600000:02d}:{ms // 60000 % 60:02d}:{ms // 1000 % 60:02d},{ms % 1000:03d}"


def short(s, n=24):
    s = re.sub(r"\s+", " ", s or "").strip()
    return s if len(s) <= n else s[:n] + "…"


def get_kind(k, default="门店"):
    k = (k or "").strip()
    if not k:
        return default
    if k in KINDS:
        return k
    for a, v in KIND_ALIAS.items():
        if a in k:
            return v
    raise hk.UserError(f"--kind 写：{'、'.join(KINDS)}（写的是「{k}」）")


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20] or "宣传片"


# ---------- 骨架 ----------

def plan(kind, seconds):
    segs = KINDS[kind]["segs"]
    if seconds <= 20:
        keep = [s for s in segs if s[4]]
        if len(keep) < 3:
            keep = [segs[0], max(segs[1:-1], key=lambda s: s[1]), segs[-1]]
        elif len(keep) > 3:
            mid = max(keep[1:-1], key=lambda s: s[1])
            keep = [keep[0], mid, keep[-1]]
        segs = keep
    tot = sum(s[1] for s in segs)
    out, t = [], 0.0
    for i, (name, share, what, sizes, _) in enumerate(segs):
        sec = round(seconds * share / tot) if i < len(segs) - 1 else max(2, round(seconds - t))
        sec = max(2, sec)
        out.append(dict(name=name, what=what, sizes=sizes.split(), st=t, sec=sec))
        t += sec
    return out


def outline_md(kind, name, seconds, points, ratio, speed):
    k = KINDS[kind]
    segs = plan(kind, seconds)
    core = max(segs[1:-1] or segs, key=lambda s: s["sec"])
    budget = int(seconds * speed * 0.75)
    shots = 0
    body = []
    for s in segs:
        n = max(1, round(s["sec"] / 3.5))
        pts = points if s is core else []
        n = max(n, len(pts))
        per = round(s["sec"] / n, 1)
        body.append(f"## {s['name']}（{fmt_t(s['st'])}-{fmt_t(s['st'] + s['sec'])}，{s['sec']} 秒）")
        body.append("")
        body.append(f"> 拍什么：{s['what']}")
        body.append("")
        for i in range(n):
            size = s["sizes"][i % len(s["sizes"])]
            what = f"卖点「{pts[i]}」的画面" if i < len(pts) else (s["what"].split("：")[0] if i == 0 else "这一段的另一个镜头")
            body.append(f"画面：【{size}：{what}】（{per:g} 秒）")
            shots += 1
        chars = int(s["sec"] * speed * 0.75)
        if s is segs[0]:
            body.append("字幕：【一句话勾住人，10 字以内】")
            body.append("旁白：【一句，10 字以内，直接说最吸引人的；也可以不要旁白，只用字幕和现场声】")
        elif s is segs[-1]:
            body.append(f"字幕：{name or '【名字】'} · 【地址或报名方式】 · 【电话或营业时间】")
            body.append(f"旁白：【收住的一句话，加上怎么找到你，约 {chars} 字】")
        else:
            body.append(f"旁白：【这一段说什么，约 {chars} 字；说具体的事，不说「品质卓越」这种空话】")
        body.append("")
    head = [f"# {name or '【名字】'} 宣传片（{seconds} 秒）", "",
            f"> {kind} · {seconds} 秒 · {len(segs)} 段 · 约 {shots} 个镜头 · {ratio} · 旁白每秒 {speed:g} 字，全片旁白不超过 {budget} 字"
            "（留四分之一时间只给画面和音乐）", "", "## 拍之前", ""]
    if points:
        head.append(f"- 卖点：{'、'.join(points)}（放在「{core['name']}」，一个卖点一个镜头）")
    else:
        head.append(f"- 先想好两三个卖点（只有你们有的、看得见的），用 --points 写进来，会排到「{core['name']}」")
    head += [f"- 画面比例：{ratio}；音乐：{k['music']}，用有授权的", "- 一个镜头 2～4 秒，多拍特写和人的动作；旁白一行一句，口语",
             "- 「画面：」一行一个镜头，下面跟它的「旁白：」「字幕：」；（3 秒）写这个镜头多长", ""]
    tail = ["## 下一步", "", "1. 把【】换成要拍的画面和要说的话，删掉用不上的。",
            "2. 跑 check 这个文件 --seconds " + str(seconds) + "，看时长、开头、广告用语、结尾有没有联系方式。",
            "3. 跑 board 出分镜表和拍摄清单给摄影；跑 export 出纯旁白去配音。"]
    return "\n".join(head + body + tail)


# ---------- 读脚本 ----------

def parse_script(text):
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    title, part, shots, music = None, None, [], []
    cur = None
    for raw in text.split("\n"):
        l = raw.strip()
        if not l or re.match(r"^(?:>|-{3,}$|\|)", l):
            continue
        m = re.match(r"^(#{1,6})\s+(.+)$", l)
        if m:
            h = m.group(2).strip()
            if len(m.group(1)) == 1 and title is None and not shots:
                title = h
            elif h not in ("拍之前", "下一步"):
                part = re.sub(r"[（(].*?[）)]\s*$", "", h).strip()
            else:
                part = "__skip__"
            continue
        if part == "__skip__":
            continue
        if MUS.match(l):
            music.append(MUS.match(l).group(1).strip())
            continue
        mv = VIS.match(l)
        if mv:
            v = mv.group(1).strip()
            sec, v = take_secs(v)
            cur = dict(part=part, vis=v, sec_set=sec, say=[], cap=[])
            shots.append(cur)
            continue
        mc = CAP.match(l)
        ms = SAY.match(l)
        if mc or ms or count(l):
            if cur is None or cur["part"] != part:
                cur = dict(part=part, vis="", sec_set=None, say=[], cap=[])
                shots.append(cur)
            if mc:
                cur["cap"].append(mc.group(1).strip())
            else:
                s = (ms.group(1) if ms else re.sub(r"^\s*(?:[-*+]|\d+[.、．)])\s+", "", l)).strip()
                if count(s):
                    cur["say"].append(s)
    return title, shots, music


def analyze(shots, speed):
    t = 0.0
    for x in shots:
        say = "".join(x["say"])
        x["n"] = count(re.sub(r"【[^】]*】", "", say))
        need = x["n"] / speed + 0.4 if x["n"] else 0
        x["sec"] = max(x["sec_set"] or 0, need) or 3.0
        x["st"] = t
        t += x["sec"]
        v = x["vis"]
        x["size"] = next((s for s in SHOT_SIZES if s in v), "")
        x["move"] = "、".join(m for m in MOVES if m in v and not (m in "推拉摇移跟升降" and not re.search(
            m + r"(?:镜|近|远|过|拍|起|落|进|出|到)|(?:^|[\s，,、（(])" + m + r"(?=$|[\s，,、）)])", v)))
    return dict(total=t, chars=sum(x["n"] for x in shots))


# ---------- 检查 ----------

def check_script(text, shots, st, kind, seconds=None, speed=SPEED):
    res = []
    ph = re.findall(r"【[^】]*】", "\n".join(x["vis"] + "".join(x["say"]) + "".join(x["cap"]) for x in shots))
    if ph:
        res.append(("✘", f"还有 {len(ph)} 处没填的【】：{'、'.join(short(p, 18) for p in list(dict.fromkeys(ph))[:3])}"))
    say_all = re.sub(r"【[^】]*】", "", "".join(s for x in shots for s in x["say"]))
    all_t = re.sub(r"【[^】]*】", "", "".join(x["vis"] + "".join(x["say"]) + "".join(x["cap"]) for x in shots))
    first = shots[0]
    fs = first["say"][0] if first["say"] else ""
    if fs and re.search(PAD, fs, re.I):
        res.append(("⚠", f"开头在打招呼「{short(fs, 14)}」：宣传片前 3 秒决定看不看，先放最好看的画面或最打动人的一句"))
    elif fs and count(re.split(r"[，。！？,!?]", fs)[0]) / speed > 3.2:
        res.append(("⚠", f"第一句「{short(fs, 16)}」到第一个停顿约 {count(re.split(r'[，。！？,!?]', fs)[0]) / speed:.1f} 秒：前 3 秒说不完，砍到 12 个字以内"))
    if not first["vis"] and any(x["vis"] for x in shots):
        res.append(("·", "第一个镜头没写画面：开头靠画面抓人，写清楚拍什么、用什么景别"))
    if seconds:
        if st["total"] > seconds * 1.15:
            res.append(("⚠", f"按镜头和旁白估约 {st['total']:.0f} 秒，比目标 {seconds} 秒长：删镜头，旁白每段少说一句"))
        elif st["total"] < seconds * 0.7:
            res.append(("·", f"约 {st['total']:.0f} 秒，比目标 {seconds} 秒短：多拍几个特写和人的镜头，或者给镜头写上秒数"))
    hot = [x for x in shots if x["n"] and x["sec_set"] and x["n"] / speed + 0.4 > x["sec_set"] + 0.5]
    if hot:
        x = hot[0]
        res.append(("⚠", f"{len(hot)} 个镜头旁白比镜头长：{fmt_t(x['st'])}「{short(x['vis'], 12)}」写 {x['sec_set']:g} 秒，旁白 {x['n']} 字要 {x['n'] / speed:.1f} 秒；删字或加长镜头"))
    ab = list(dict.fromkeys(m.group(0) for m in re.finditer(ABSOLUTE, all_t, re.I)))
    if ab:
        res.append(("⚠", f"广告用语有风险：{'、'.join(ab[:6])}；《广告法》不让用「最」「第一」「国家级」这类词，换成具体的事实（熬 12 小时、开了 20 年）"))
    pr = list(dict.fromkeys(m.group(0) for m in re.finditer(PROMISE, all_t)))
    if pr:
        res.append(("⚠", f"承诺效果的说法：{'、'.join(pr[:5])}；培训不能承诺通过和就业，吃的用的不能说治病，换成真实的做法和案例"))
    sc = list(dict.fromkeys(m.group(0) for m in re.finditer(SCHOOL, all_t)))
    if sc and kind in ("学校", "培训"):
        res.append(("⚠", f"用了「{'」「'.join(sc[:3])}」：教育类广告不能拿升学率、考试名次做宣传，改成课堂、活动和老师"))
    tail = "".join(x["vis"] + "".join(x["say"]) + "".join(x["cap"]) for x in shots[-3:])
    must = KINDS[kind]["must"]
    if must and not re.search(must, tail):
        res.append(("⚠", "结尾没说怎么找到你：最后几个镜头的字幕写上地址、电话、营业时间或报名方式"))
    novis = [x for x in shots if not x["vis"]]
    if novis and len(novis) < len(shots):
        res.append(("·", f"{len(novis)} 处旁白前面没有「画面：」（如 {fmt_t(novis[0]['st'])}「{short(''.join(novis[0]['say']), 12)}」）：摄影不知道拍什么"))
    elif novis:
        res.append(("⚠", "整篇没写「画面：」：宣传片是拍出来的，每个镜头写一行「画面：景别 + 拍什么」"))
    sizes = {x["size"] for x in shots if x["size"]}
    if len(shots) >= 5 and len(sizes) <= 1:
        res.append(("·", f"景别{'都是' + next(iter(sizes)) if sizes else '没写'}：远景交代在哪儿、中景看人在做什么、特写看细节，换着来才不闷"))
    long_ = [x for x in shots if x["sec"] > 8]
    if long_:
        x = long_[0]
        res.append(("·", f"{len(long_)} 个镜头 8 秒以上（如 {fmt_t(x['st'])}「{short(x['vis'] or ''.join(x['say']), 12)}」{x['sec']:.0f} 秒）：拆成两三个镜头，或者加运镜"))
    longs = [s for x in shots for s in x["say"] if any(count(g) > 25 for g in re.split(r"[，。！？；、,.!?;：:…—\s]+", s))]
    if longs:
        res.append(("·", f"{len(longs)} 句旁白 25 字以上没停顿：「{short(longs[0], 16)}」；拆短，配音才喘得过气"))
    empty = list(dict.fromkeys(re.findall(r"品质卓越|匠心独运|精益求精|追求卓越|服务至上|客户至上|铸就辉煌|引领未来|行业标杆|值得信赖|一站式", say_all)))
    if empty:
        res.append(("·", f"空话：{'、'.join(empty[:4])}；换成看得见的事实（几点开门、用什么料、做了多少年）"))
    ppl = list(dict.fromkeys(re.findall(PEOPLE, all_t)))
    if ppl:
        res.append(("·", f"画面里有{'、'.join(ppl[:3])}：出镜的人要签同意书，未成年人要监护人同意；不同意的打码或换镜头"))
    if re.search(r"航拍|无人机", all_t):
        res.append(("·", "有航拍：先查当地能不能飞（机场、景区、市区常常禁飞），按规定报备"))
    return sorted(res, key=lambda x: {"✘": 0, "⚠": 1}.get(x[0], 2))


# ---------- 字幕、表格 ----------

def sub_chunks(say):
    segs = [s for s in re.split(r"(?<=[，。！？；、,.!?;：:…—])", say) if count(s)]
    out, cur = [], ""
    for s in segs:
        if cur and count(cur + s) > SUB_MAX:
            out.append(cur)
            cur = ""
        while count(s) > SUB_MAX:
            out.append(s[:SUB_MAX])
            s = s[SUB_MAX:]
        cur += s
    if cur:
        out.append(cur)
    return [re.sub(r"\s*[，、,；;：:]\s*", " ", re.sub(r"[，。；、,.;：:]+$", "", c)).strip() for c in out if count(c)]


def subtitles(shots, speed=SPEED):
    subs = []
    for x in shots:
        cs = [c for s in x["say"] for c in sub_chunks(s)]
        if not cs:
            continue
        tot = sum(count(c) for c in cs) or 1
        span = min(x["sec"], x["n"] / speed)
        t = x["st"] + max(0.0, (x["sec"] - span) / 2)
        for c in cs:
            d = span * count(c) / tot
            subs.append((t, t + d, c))
            t += d
    return subs


def write_srt(out, subs):
    rows = [f"{i}\n{fmt_srt(a)} --> {fmt_srt(b)}\n{c}\n" for i, (a, b, c) in enumerate(subs, 1)]
    out.write_text("\n".join(rows), encoding="utf-8")


def _sheet(ws, head, rows, widths, Font, PatternFill, Alignment, Border, Side, band_col=None, landscape=True):
    thin = Side(style="thin", color="C8D3CC")
    ws.append(head)
    for r in rows:
        ws.append(r)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    fills, part, k = ["FFFFFF", "F2F6F3"], None, 0
    for row in ws.iter_rows(min_row=1):
        if band_col is not None and row[0].row > 1 and row[band_col].value != part:
            part, k = row[band_col].value, k + 1
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            if band_col is not None and row[0].row > 1:
                c.fill = PatternFill("solid", fgColor=fills[k % 2])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    if landscape:
        ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"


def write_xlsx(out, title, shots, st, speed, music):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    sty = (Font, PatternFill, Alignment, Border, Side)
    wb = Workbook()
    ws = wb.active
    ws.title = "分镜表"
    rows = [[i, fmt_t(x["st"]), round(x["sec"], 1), x["part"] or "", x["size"], x["move"], x["vis"], "\n".join(x["say"]),
             "\n".join(x["cap"]), ""] for i, x in enumerate(shots, 1)]
    _sheet(ws, ["镜号", "开始", "秒", "段落", "景别", "运镜", "画面", "旁白", "字幕／花字", "备注"], rows,
           [6, 7, 6, 11, 7, 8, 34, 34, 22, 12], *sty, band_col=3)
    for row in ws.iter_rows(min_row=2):
        if not row[6].value:
            row[6].fill = PatternFill("solid", fgColor="FFF4D6")
    s2 = wb.create_sheet("拍摄清单")
    rows = [[i, x["part"] or "", x["vis"] or "（没写画面）", x["size"], x["move"], "2～3 条，头尾多留 2 秒", "", "☐"]
            for i, x in enumerate(shots, 1)]
    rows += [["空镜", "", "门头、招牌、环境、细节（多拍几个，剪的时候补画面）", "全景 特写", "", "5～10 个", "", "☐"]]
    _sheet(s2, ["镜号", "段落", "拍什么", "景别", "运镜", "拍几条", "要准备的人和道具", "拍了没"], rows,
           [6, 11, 40, 8, 8, 14, 22, 7], *sty, band_col=1)
    s3 = wb.create_sheet("准备清单")
    _sheet(s3, ["类别", "事项", "好了没"], [[a, b, "☐"] for a, b in PREP], [8, 70, 8], *sty, landscape=False)
    s4 = wb.create_sheet("段落时长")
    order, agg = [], {}
    for x in shots:
        p = x["part"] or "（没分段）"
        if p not in agg:
            order.append(p)
            agg[p] = [0, 0, 0.0, x["st"]]
        agg[p][0] += 1
        agg[p][1] += x["n"]
        agg[p][2] += x["sec"]
    rows = [[p, agg[p][0], agg[p][1], round(agg[p][2]), fmt_t(agg[p][3])] for p in order]
    rows.append(["合计", len(shots), st["chars"], round(st["total"]), f"旁白每秒 {speed:g} 字"])
    if music:
        rows.append(["音乐", "", "", "", "；".join(music)])
    _sheet(s4, ["段落", "镜头", "旁白字数", "秒", "开始"], rows, [16, 8, 10, 8, 28], *sty, landscape=False)
    for c in s4[len(order) + 2]:
        c.font = Font(bold=True)
    wb.save(str(out))


# ---------- 命令 ----------

SAMPLE = """# 老街面馆宣传片（30 秒）

## 开头

画面：中景，门头和店名招牌（4 秒）
旁白：大家好，欢迎来到老街面馆，今天带大家看看我们这家开了很多年的小店。

## 店和人

画面：中景，老板凌晨在后厨揉面、拉面，一直拍到面下锅（12 秒）
旁白：我们坚持品质卓越、匠心独运，用最正宗的手艺，做本市第一的牛肉面，每一碗面都是老板亲手拉出来的，从和面到出锅一共要经过十几道工序。

## 招牌

画面：中景，牛肉面端上桌（3 秒）
旁白：汤是牛骨熬的。
画面：中景，顾客吃面（3 秒）
旁白：顾客都说好吃。

## 结尾

画面：中景，门头（3 秒）
旁白：老街面馆，欢迎再来。
"""


def read_in(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not getattr(a, "file", None):
        raise hk.UserError("给脚本文件（md、txt、Word），或者用 --text 直接贴（换行写 \\n）")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def load(a):
    text, f = read_in(a)
    title, shots, music = parse_script(text)
    if not shots:
        raise hk.UserError("没读到镜头：一个镜头写一行「画面：……」，下面跟「旁白：」「字幕：」")
    st = analyze(shots, a.speed)
    return text, f, title or (f.stem if f else "宣传片"), shots, st, music


def no_ph(shots):
    ph = re.findall(r"【[^】]*】", "".join(x["vis"] + "".join(x["say"]) + "".join(x["cap"]) for x in shots))
    if ph:
        raise hk.UserError(f"还有没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}；填好或删掉再出")


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path.cwd()
    out = hk.new_path(d / "示例宣传片脚本.md" if d.is_dir() or not d.suffix else d)
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}（一家面馆 30 秒的脚本，故意写了开头打招呼、广告用语、空话、长镜头、景别单一、结尾没地址）")
    print(f"跑 check {out.name} --kind 餐饮 --seconds 30 看看问题")
    return 0


def cmd_kinds(a):
    for k, K in KINDS.items():
        print(f"【{k}】{K['who']}；音乐：{K['music']}")
        for name, share, what, sizes, keep in K["segs"]:
            print(f"  {name}（约 {int(share * 100)}%{'，短版也留' if keep else ''}）：{what}　景别：{sizes}")
        print()
    print(f"常用时长：{'、'.join(str(x) for x in LENGTHS)} 秒；旁白默认每秒 {SPEED:g} 字，--speed 改。")
    return 0


def cmd_outline(a):
    kind = get_kind(a.kind)
    if not 8 <= a.seconds <= 600:
        raise hk.UserError("--seconds 写 8～600 秒（常用 15、30、60、90、180）")
    points = [x.strip() for x in re.split(r"[,，、;；]", a.points or "") if x.strip()]
    md = outline_md(kind, a.name, a.seconds, points, a.ratio, a.speed)
    out = out_file(a.out, Path.cwd() / f"宣传片脚本_{safe(a.name or kind)}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}（把【】换成要拍的画面和要说的话，跑 check {out.name} --kind {kind} --seconds {a.seconds}）")
    return 0


def cmd_check(a):
    kind = get_kind(a.kind)
    text, f, title, shots, st, music = load(a)
    res = check_script(text, shots, st, kind, a.seconds, a.speed)
    print(f"【{f.name if f else '贴的脚本'}】{len(shots)} 个镜头、旁白 {st['chars']} 字，约 {st['total']:.0f} 秒（{kind}，旁白每秒 {a.speed:g} 字）")
    parts = []
    for x in shots:
        if not parts or parts[-1][0] != x["part"]:
            parts.append([x["part"], 0.0, 0])
        parts[-1][1] += x["sec"]
        parts[-1][2] += 1
    print("  " + "　".join(f"{p or '（没分段）'} {n} 个镜头 {s:.0f} 秒" for p, s, n in parts))
    print()
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    return 0


def cmd_board(a):
    text, f, title, shots, st, music = load(a)
    no_ph(shots)
    title = a.title or title
    base = Path(a.out).expanduser() if a.out else Path.cwd()
    if base.exists() and not base.is_dir():
        raise hk.UserError(f"--out 写一个文件夹（{base} 是个文件）")
    base.mkdir(parents=True, exist_ok=True)
    x = hk.new_path(base / f"分镜表_{safe(title)}.xlsx")
    write_xlsx(x, title, shots, st, a.speed, music)
    print(f"已存：{x}（4 页：分镜表 {len(shots)} 个镜头、拍摄清单、准备清单、段落时长；约 {st['total']:.0f} 秒，没写画面的标了黄色）")
    subs = subtitles(shots, a.speed)
    if subs:
        s = hk.new_path(base / f"旁白字幕_{safe(title)}.srt")
        write_srt(s, subs)
        print(f"已存：{s}（{len(subs)} 条，一条不超过 {SUB_MAX} 字；时间按语速估，配完音以配音的时间为准）")
    else:
        print("没有旁白，没出字幕文件（只用字幕和音乐也行）")
    return 0


def cmd_export(a):
    text, f, title, shots, st, music = load(a)
    no_ph(shots)
    lines = [s for x in shots for s in x["say"]]
    if not lines:
        raise hk.UserError("脚本里没有「旁白：」，没东西可配音")
    out = out_file(a.out, Path.cwd() / f"配音稿_{safe(title)}.txt")
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"已存：{out}（{len(lines)} 句旁白，一行一句，去掉了画面、字幕和秒数；旁白 {st['chars']} 字，念完约 {st['chars'] / a.speed:.0f} 秒）")
    print("配音用 hopkit-voiceover（收费，先报价）；配乐用 hopkit-bgm（收费，先报价）；自己录就照着念。")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pv.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一篇有问题的示例脚本")
    c.add_argument("--out", help="存到哪个文件夹")
    s.add_parser("kinds", help="几类宣传片分几段、每段拍什么")
    c = s.add_parser("outline", help="按类型和秒数出脚本骨架")
    c.add_argument("--kind", default="门店", help="、".join(KINDS))
    c.add_argument("--seconds", type=int, default=60, help="多长，默认 60 秒")
    c.add_argument("--name", help="店名、学校名、活动名")
    c.add_argument("--points", help="卖点，逗号隔开")
    c.add_argument("--ratio", default="竖屏 9:16", help="默认 竖屏 9:16；放官网、大屏写 横屏 16:9")
    c.add_argument("--speed", type=float, default=SPEED, help="旁白每秒几个字，默认 4")
    c.add_argument("--out", help="存成哪个文件")
    for name, h in (("check", "检查脚本"), ("board", "出分镜表 Excel 和旁白字幕 srt"), ("export", "出给配音用的纯旁白")):
        c = s.add_parser(name, help=h)
        c.add_argument("file", nargs="?")
        c.add_argument("--text")
        c.add_argument("--speed", type=float, default=SPEED, help="旁白每秒几个字，默认 4")
        if name == "check":
            c.add_argument("--kind", default="门店", help="、".join(KINDS))
            c.add_argument("--seconds", type=int, help="目标时长（秒）")
        if name == "board":
            c.add_argument("--title")
        if name != "check":
            c.add_argument("--out", help="board 是文件夹；export 是文件")
    return hk.run(p, {"sample": cmd_sample, "kinds": cmd_kinds, "outline": cmd_outline, "check": cmd_check,
                      "board": cmd_board, "export": cmd_export}, argv)


if __name__ == "__main__":
    sys.exit(main())
