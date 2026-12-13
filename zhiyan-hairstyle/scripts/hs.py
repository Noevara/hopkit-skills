"""发型·按脸型选发型：教你量脸（脸长、额头、颧骨、下颌）或者按感觉选宽窄，判断七种脸型（鹅蛋、圆、方、长、心形、菱形、梨形）；
按脸型、男女、想留的长度、发质发量出推荐发型、要避开的发型、刘海和分缝；查想剪的发型合不合适；出给理发师看的发型卡 Word
（跟理发师怎么说、别剪成什么、贴参考图的框）。不联网、不看照片。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
from hs_data import EXTRA, SHAPES, STYLE_ALIAS, TEXTURE, VOLUME

# 典型比例：(脸长/颧骨宽, 额头/颧骨, 下颌/颧骨, 下巴)
PROTO = {"鹅蛋脸": (1.42, 0.92, 0.80, "圆"), "圆脸": (1.15, 0.90, 0.82, "圆"), "方脸": (1.22, 0.97, 0.95, "方"),
         "长脸": (1.65, 0.92, 0.85, None), "心形脸": (1.35, 0.98, 0.70, "尖"), "菱形脸": (1.38, 0.80, 0.75, "尖"),
         "梨形脸": (1.30, 0.80, 1.02, None)}
WORD_W = {"宽": 1.05, "大": 1.05, "中": 0.92, "一般": 0.92, "窄": 0.80, "小": 0.80}
WORD_L = {"长": 1.65, "中": 1.40, "一般": 1.40, "短": 1.15}
ALIAS_SHAPE = {"鹅蛋": "鹅蛋脸", "椭圆": "鹅蛋脸", "瓜子": "心形脸", "倒三角": "心形脸", "心形": "心形脸", "圆": "圆脸",
               "国字": "方脸", "方": "方脸", "长": "长脸", "马脸": "长脸", "菱形": "菱形脸", "钻石": "菱形脸",
               "梨形": "梨形脸", "三角": "梨形脸", "由字": "梨形脸", "甲字": "心形脸", "申字": "菱形脸"}


def pick_shape(s):
    s = (s or "").strip()
    if s in SHAPES:
        return s
    for k, v in ALIAS_SHAPE.items():
        if k in s:
            return v
    raise hk.UserError(f"脸型写：{'、'.join(SHAPES)}（不知道就用 --len --forehead --cheek --jaw 量一下）")


def pick_sex(s):
    s = (s or "女").strip()
    if s in ("女", "女生", "f", "F", "female"):
        return "女"
    if s in ("男", "男生", "m", "M", "male"):
        return "男"
    raise hk.UserError("--sex 写 女 或 男")


def num_or_word(v, words, what):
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
    raise hk.UserError(f"{what}写厘米数（如 14），或者写{'／'.join(dict.fromkeys(k for k in words if len(k) == 1))}")


def measure(a):
    """→ (r, f, j, chin, 说明) 或 None"""
    got = [getattr(a, k, None) for k in ("len", "forehead", "cheek", "jaw")]
    if not any(got):
        return None
    if not all(got[1:]) or not got[0]:
        raise hk.UserError("脸长、额头、颧骨、下颌四个都要给：--len --forehead --cheek --jaw（厘米数或者宽／中／窄、长／中／短）")
    L, nl = num_or_word(got[0], WORD_L, "脸长")
    F, nf = num_or_word(got[1], WORD_W, "额头宽")
    C, nc = num_or_word(got[2], WORD_W, "颧骨宽")
    J, nj = num_or_word(got[3], WORD_W, "下颌宽")
    if len({nl, nf, nc, nj}) > 1:
        raise hk.UserError("四个数要么都写厘米，要么都写宽／中／窄（脸长写长／中／短）")
    if nl:
        if not (10 <= L <= 30 and all(6 <= x <= 22 for x in (F, C, J))):
            raise hk.UserError("数看起来不对：脸长（发际线到下巴）一般 16～23 厘米，额头、颧骨、下颌宽一般 9～16 厘米")
        r = L / C
    else:
        r = L
    f, j = F / C, J / C
    chin = None
    if getattr(a, "chin", None):
        chin = {"尖": "尖", "圆": "圆", "方": "方", "平": "方"}.get(a.chin.strip()[:1])
        if not chin:
            raise hk.UserError("--chin 写 尖、圆 或 方")
    how = (f"脸长 ÷ 颧骨宽 ≈ {r:.2f}，额头 ÷ 颧骨 ≈ {f:.2f}，下颌 ÷ 颧骨 ≈ {j:.2f}" if nl else
           f"脸{a.len}、额头{a.forehead}、颧骨{a.cheek}、下颌{a.jaw}") + (f"，下巴{chin}" if chin else "")
    return r, f, j, chin, how


def classify(r, f, j, chin):
    ds = []
    for k, (pr, pf, pj, pc) in PROTO.items():
        d = ((r - pr) / 0.1) ** 2 + ((f - pf) / 0.07) ** 2 + ((j - pj) / 0.07) ** 2
        if chin and pc and chin != pc:
            d += 2.0
        ds.append((d, k))
    ds.sort()
    return ds


def resolve(a, need=True):
    """→ (脸型, 第二像的或 None, 说明)"""
    m = measure(a)
    if m:
        r, f, j, chin, how = m
        ds = classify(r, f, j, chin)
        second = ds[1][1] if ds[1][0] - ds[0][0] < 1.5 else None
        return ds[0][1], second, how
    if getattr(a, "shape", None):
        return pick_shape(a.shape), None, "你自己说的脸型"
    if need:
        raise hk.UserError("给脸型 --shape 圆脸，或者量一下：--len --forehead --cheek --jaw（跑 quiz 看怎么量）")
    return None, None, ""


def recs(shape, sex, length=None):
    rs = SHAPES[shape][sex]
    if length:
        f = [x for x in rs if x[1] == length]
        if f:
            return f, True
    return rs, False


def notes(a):
    out = []
    if getattr(a, "texture", None):
        t = a.texture.strip()
        if t not in TEXTURE:
            raise hk.UserError(f"--texture 写：{'、'.join(TEXTURE)}")
        if TEXTURE[t]:
            out.append(TEXTURE[t])
    if getattr(a, "volume", None):
        v = a.volume.strip()
        if v not in VOLUME:
            raise hk.UserError(f"--volume 写：{'、'.join(VOLUME)}")
        if VOLUME[v]:
            out.append(VOLUME[v])
    for x in re.split(r"[,，、\s]+", getattr(a, "extra", None) or ""):
        if not x:
            continue
        hit = [v for k, v in EXTRA.items() if k in x or x in k]
        if not hit:
            raise hk.UserError(f"--extra 可写：{'、'.join(EXTRA)}")
        out += [h for h in hit if h not in out]
    return out


def pick_len(s):
    if not s:
        return None
    s = s.strip()
    for k in ("短", "中", "长"):
        if k in s:
            return k
    raise hk.UserError("--hair 写 短、中 或 长（想留多长）")


def advice_md(shape, second, how, sex, length, extra):
    d = SHAPES[shape]
    rs, ok = recs(shape, sex, length)
    out = [f"# 发型建议：{shape}（{sex}）", "", f"> 判断依据：{how}。" + (f"也有点像{second}，可以对照看。" if second else ""), "",
           f"**{shape}的特点**：{d['look']}", "", f"**修饰方向**：{d['goal']}", "", "## 推荐", ""]
    if length and not ok:
        out += [f"（{shape}的{sex}生推荐里没有「{length}」发，下面是全部推荐）", ""]
    for i, (n, ln, why, say) in enumerate(rs, 1):
        out += [f"### {i}. {n}（{ln}发）", "", f"- 为什么：{why}", f"- 跟理发师说：{say}", ""]
    if length and ok and len(rs) < len(d[sex]):
        out += ["别的长度：" + "、".join(f"{x[0]}（{x[1]}发）" for x in d[sex] if x not in rs), ""]
    out += ["## 别剪成这样", ""] + [f"- {show(k)}：{why}" for k, why in d["avoid"]]
    out += ["", "## 刘海和分缝", "", f"- 刘海：{d['bangs']}", f"- 分缝：{d['part']}"]
    if extra:
        out += ["", "## 你的情况", ""] + [f"- {x}" for x in extra]
    if second:
        s2 = SHAPES[second]
        out += ["", f"## 也像{second}", "", f"- 修饰方向：{s2['goal']}", f"- 推荐：{'、'.join(x[0] for x in s2[sex])}"]
    out += ["", "---", "", "这是按脸型的常见搭配，不是硬规定；头型、五官、气质也有影响，最后请理发师当面看一眼。"]
    return "\n".join(out)


def show(kws, n=None):
    """去掉被前面的词包含的：大背头、背头 → 大背头"""
    out = []
    for k in kws:
        if not any(k in x for x in out):
            out.append(k)
    return "、".join(out[:n] if n else out)


def try_style(shape, sex, style):
    d = SHAPES[shape]
    s = style.lower()
    canon = [v for k, v in STYLE_ALIAS.items() if k.lower() in s]
    text = s + " " + " ".join(canon)
    other = SHAPES[shape]["男" if sex == "女" else "女"]
    good = [x for x in d[sex] if x[0] in text] or [x for x in other if x[0] in text]
    if not good and len(style.strip()) >= 3:
        good = [x for x in d[sex] + other if style.strip() in x[0]]
    names = " ".join(x[0] for x in good)
    bad = []
    for kws, why in d["avoid"]:
        hit = [k for k in kws if k.lower() in text and k not in names]
        if hit:
            bad.append((hit[0], why))
    return good, bad


# ---------- Word ----------

def write_card(out, shape, how, sex, style, extra, name=None):
    from docx import Document
    from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    d = SHAPES[shape]
    n, ln, why, say = style
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    st.font.size = Pt(12)
    st.paragraph_format.space_after = Pt(3)

    def put(p, text, size=None, bold=False, color=None, font=None):
        r = p.add_run(text)
        r.bold = bold
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        if font:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        return r

    def shade(c, fill):
        tcPr = c._element.get_or_add_tcPr()
        x = OxmlElement("w:shd")
        x.set(qn("w:val"), "clear")
        x.set(qn("w:fill"), fill)
        tcPr.append(x)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    put(p, "发型卡" + (f"　{name}" if name else ""), 22, True, font="黑体")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    put(p, "给理发师看：我想剪成下面这样", 11, color="777777")
    rows = [("脸型", f"{shape}（{d['look']}）"), ("想剪", f"{n}（{ln}发）"), ("跟理发师说", say),
            ("别剪成", "；".join(f"{show(k, 2)}（{w}）" for k, w in d["avoid"][:3])),
            ("刘海", d["bangs"]), ("分缝", d["part"])]
    if extra:
        rows.append(("我的头发", " ".join(extra)))
    t = doc.add_table(rows=len(rows), cols=2)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    t.columns[0].width, t.columns[1].width = Cm(3.2), Cm(13.4)
    for i, (k, v) in enumerate(rows):
        a, b = t.cell(i, 0), t.cell(i, 1)
        a.width, b.width = Cm(3.2), Cm(13.4)
        shade(a, "E8F1EC")
        put(a.paragraphs[0], k, 12, True, "2E6B4F", "黑体")
        big = k in ("想剪", "跟理发师说")
        put(b.paragraphs[0], v, 15 if big else 11.5, big)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    put(p, "参考图（贴照片，或者手机存好给理发师看）", 12, True, font="黑体")
    g = doc.add_table(rows=1, cols=2)
    g.style = "Table Grid"
    g.alignment = WD_TABLE_ALIGNMENT.CENTER
    g.rows[0].height = Cm(7.5)
    g.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    for c, lab in zip(g.rows[0].cells, ("正面", "侧面／背面")):
        c.width = Cm(8.3)
        put(c.paragraphs[0], lab, 10, color="AAAAAA")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    put(p, "剪之前和理发师确认：", 11, True)
    for x in ("剪完大概多长（用手比一下位置）", "要不要打薄、剪层次", "平时怎么吹、要不要用发蜡／卷发棒", "多久来修一次"):
        q = doc.add_paragraph()
        put(q, "□ " + x, 11)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    put(p, f"为什么适合：{why}。判断依据：{how}。按脸型的常见搭配，最后以理发师当面看为准。", 9, color="888888")
    doc.save(str(out))


# ---------- 命令 ----------

QUIZ = """怎么量（两分钟）：
  1. 头发全部扎到后面，露出额头和耳朵，正对镜子或者拍一张正脸照。
  2. 用软尺（或者照片上用尺子比，量比例就行，不用真实厘米）量四个数：
     脸长：发际线中间到下巴尖
     额头宽：两边眉峰正上方、发际线那里，左右两端的距离
     颧骨宽：两边颧骨最高点之间，一般是脸最宽的地方
     下颌宽：两边下颌角（耳垂下方拐弯的地方）之间
  3. 看下巴：尖、圆，还是方（平）。

  跑：shape --len 19 --forehead 13 --cheek 14 --jaw 11 --chin 圆

不想量就按感觉选：
  脸长和脸宽比，是 长／中／短？　额头 宽／中／窄？　颧骨 宽／中／窄？　下颌 宽／中／窄？
  跑：shape --len 短 --forehead 中 --cheek 宽 --jaw 中 --chin 圆

再加上这些，推荐更准：
  --sex 女／男　--hair 短／中／长（想留多长）　--texture 细软／粗硬／自然卷　--volume 少／多
  --extra 眼镜、额头高、发际线、脖子短、懒（打理时间少），可以写几个"""


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20] or "发型"


def cmd_quiz(a):
    print(QUIZ)
    print("\n七种脸型：" + "；".join(f"{k}（{v['look'].split('，')[0]}）" for k, v in SHAPES.items()))
    return 0


def cmd_shape(a):
    shape, second, how = resolve(a)
    sex, length = pick_sex(a.sex), pick_len(a.hair)
    md = advice_md(shape, second, how, sex, length, notes(a))
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"发型建议_{shape}_{sex}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}（跑 card 加同样的参数，出给理发师看的发型卡）")
    return 0


def cmd_styles(a):
    sexes = [pick_sex(a.sex)] if a.sex else ["女", "男"]
    shapes = [pick_shape(a.shape)] if a.shape else list(SHAPES)
    for s in shapes:
        d = SHAPES[s]
        print(f"【{s}】{d['goal']}")
        for x in sexes:
            print(f"  {x}：" + "、".join(f"{n}（{ln}）" for n, ln, _, _ in d[x]))
        print("  别剪：" + "；".join(show(k, 2) for k, _ in d["avoid"]))
    return 0


def cmd_try(a):
    if not a.style:
        raise hk.UserError("用 --style 写想剪的发型，比如 --style \"齐刘海波波头\"")
    shape, second, how = resolve(a)
    sex = pick_sex(a.sex)
    print(f"{shape}（{how}）想剪「{a.style}」：\n")
    good, bad = try_style(shape, sex, a.style)
    for kw, why in bad:
        print(f"⚠ 「{kw}」：{why}")
    for n, ln, why, say in good:
        print(f"✔ 「{n}」适合{shape}：{why}\n  跟理发师说：{say}")
    if not good and not bad:
        print("· 没认出这款和你脸型有明显冲突，也不在推荐里；对照下面的修饰方向自己判断，或者问理发师")
    if bad:
        rs = SHAPES[shape][sex]
        print(f"\n可以换成：{'、'.join(x[0] for x in rs[:3])}（跑 shape 看详细）")
    print(f"\n{shape}的修饰方向：{SHAPES[shape]['goal']}")
    if second:
        g2, b2 = try_style(second, sex, a.style)
        if b2:
            print(f"（你也有点像{second}，按{second}看：{'；'.join(w for _, w in b2)}）")
    return 0


def cmd_card(a):
    shape, second, how = resolve(a)
    sex, length = pick_sex(a.sex), pick_len(a.hair)
    rs, _ = recs(shape, sex, length)
    style = rs[0]
    if a.style:
        good, bad = try_style(shape, sex, a.style)
        if bad and not good:
            raise hk.UserError(f"「{a.style}」不太适合{shape}：{bad[0][1]}。确实想剪就别用 --style，或者换成：{'、'.join(x[0] for x in rs)}")
        if good:
            style = good[0]
        else:
            style = (a.style, length or "中", "你自己选的", f"剪成{a.style}；{SHAPES[shape]['goal']}")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"发型卡_{safe(style[0])}.docx")
    write_card(out, shape, how, sex, style, notes(a), a.name)
    print(f"已存：{out}（{shape}、{style[0]}；剪头发时打开给理发师看，参考图框里贴照片）")
    if len(rs) > 1 and not a.style:
        print(f"别的推荐：{'、'.join(x[0] for x in rs[1:])}；用 --style 选")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不看照片、不用 Key。\n结论：可以用。")
    return 0


def face_args(c, card=False):
    c.add_argument("--shape", help="已经知道的脸型，如 圆脸")
    c.add_argument("--len", help="脸长：厘米，或 长／中／短")
    c.add_argument("--forehead", help="额头宽：厘米，或 宽／中／窄")
    c.add_argument("--cheek", help="颧骨宽：厘米，或 宽／中／窄")
    c.add_argument("--jaw", help="下颌宽：厘米，或 宽／中／窄")
    c.add_argument("--chin", help="下巴：尖、圆、方")
    c.add_argument("--sex", help="女 或 男，默认女")


def main(argv=None):
    p = argparse.ArgumentParser(prog="hs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("quiz", help="怎么量脸、要回答哪几个问题")
    c = s.add_parser("shape", help="判断脸型，出推荐和要避开的发型")
    face_args(c)
    for k, h in (("--hair", "想留多长：短、中、长"), ("--texture", "细软、粗硬、自然卷"), ("--volume", "发量：少、多"),
                 ("--extra", "眼镜、额头高、发际线、脖子短、懒"), ("--out", None)):
        c.add_argument(k, help=h)
    c = s.add_parser("styles", help="列出各脸型推荐的发型")
    c.add_argument("--shape")
    c.add_argument("--sex")
    c = s.add_parser("try", help="查想剪的发型合不合适")
    face_args(c)
    c.add_argument("--style", help="想剪的发型")
    c = s.add_parser("card", help="出给理发师看的发型卡 Word")
    face_args(c)
    for k, h in (("--hair", "想留多长：短、中、长"), ("--texture", None), ("--volume", None), ("--extra", None),
                 ("--style", "想剪哪一款，默认推荐第一款"), ("--name", "卡上写的名字"), ("--out", None)):
        c.add_argument(k, help=h)
    return hk.run(p, {"quiz": cmd_quiz, "shape": cmd_shape, "styles": cmd_styles, "try": cmd_try, "card": cmd_card}, argv)


if __name__ == "__main__":
    sys.exit(main())
