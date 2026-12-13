"""纹身设计·纹身稿：先想清楚再做——按部位出常见尺寸、疼不疼、显不显眼、会不会变形；
出设计简报（部位、尺寸、风格、构图、和纹身师怎么说）；按真实尺寸出 1:1 打印模板，剪下来贴在
身上比大小；出 AI 出图提示词；检查想法里的坑（太小放不下字、关节会变形、遮盖旧图要更大、
敏感符号、未成年）。不联网、不生成图案。真正出图转 hopkit-imagegen（收费）。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

DPI = 300
# 部位：常见尺寸范围 cm、形状、疼痛 1–5、显眼 1–5、变形风险
PLACES = {
    "前臂内侧": (6, 25, "长条", 3, 3, 1),
    "前臂外侧": (6, 25, "长条", 2, 4, 1),
    "大臂": (8, 30, "圆柱", 2, 4, 1),
    "肩膀": (8, 22, "圆弧", 3, 3, 1),
    "后背": (20, 60, "大平面", 3, 1, 2),
    "后腰": (8, 25, "横条", 3, 1, 2),
    "胸口": (8, 30, "平面", 4, 1, 2),
    "肋骨": (8, 25, "长条", 5, 1, 2),
    "手腕": (3, 9, "细长", 4, 5, 3),
    "手指": (1.5, 4, "细条", 4, 5, 5),
    "手背": (4, 12, "平面", 4, 5, 4),
    "脚踝": (4, 12, "细长", 3, 3, 3),
    "小腿": (10, 35, "圆柱", 2, 4, 1),
    "大腿": (10, 40, "大平面", 2, 1, 1),
    "膝盖": (6, 18, "圆弧", 5, 3, 5),
    "耳后": (2, 7, "小块", 4, 3, 2),
    "脖子": (3, 9, "竖条", 4, 5, 3),
    "锁骨": (5, 18, "横条", 4, 3, 2),
    "小腹": (8, 25, "平面", 4, 1, 2),
    "脚背": (4, 12, "平面", 3, 2, 4),
}
# 风格：最小建议尺寸 cm、线条、上色、褪色后的样子、适合小面积
STYLES = {
    "极简线条": (3, "细线 0.2–0.5mm", "黑白", "变浅但轮廓还在", 1),
    "细线 fine line": (4, "极细线 0.1–0.3mm", "黑白或单色", "几年后线条会晕开、变粗", 1),
    "黑灰写实": (12, "过渡细腻", "黑白灰", "细节会糊在一起", 0),
    "传统 old school": (6, "粗黑边 + 实色", "红黄蓝绿", "褪色成淡色，轮廓还在", 0),
    "新传统": (8, "粗细结合", "多色", "色彩层次会变淡", 0),
    "日式传统": (20, "块面 + 背景", "多色", "经得起时间，越久越有味道", 0),
    "几何": (4, "等宽直线", "黑白或单色", "线条会晕，直角处最先糊", 1),
    "点刺 dotwork": (5, "细点堆明暗", "黑白", "点会扩散、变糊", 1),
    "水彩": (8, "无线或极淡线", "多色", "最不耐久，色块会散", 0),
    "黑白插画": (6, "线条 + 排线", "黑白", "排线会糊", 0),
    "汉字书法": (4, "按笔画粗细", "黑白或朱红印章", "笔画会变粗", 1),
    "植物花卉": (5, "细线 + 少量点", "黑白或单色", "花瓣细节会丢", 1),
    "动物写实": (10, "写实明暗", "黑白灰或彩色", "眼睛和毛发最容易糊", 0),
}
SENSITIVE = {
    "卐": "纳粹符号在德国、奥地利等多国违法",
    "纳粹": "纳粹符号在德国、奥地利等多国违法",
    "帮派": "帮派标识有现实风险",
    "经文": "宗教经文要确认含义和写法，写错了不尊重",
    "梵文": "梵文要确认含义和写法，写错了不尊重",
    "佛": "宗教形象要确认用途和场合，别做不敬的位置（脚、腰下）",
    "菩萨": "宗教形象要确认用途和场合，别做不敬的位置（脚、腰下）",
    "国旗": "国旗图案在部分场合有规定，先确认用途",
}
TEXT_WORDS = ("文字", "字母", "英文", "汉字", "名字", "日期", "罗马数字", "拼音", "单词", "句子")
COLOR_WORDS = ("彩色", "上色", "红色", "蓝色", "金色", "绿色", "水彩", "多色")


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:24] or "纹身"


def out_file(o, default):
    return hk.new_path(Path(o).expanduser() if o else Path.cwd() / default)


def get_place(s):
    if not s:
        return None
    s = s.strip()
    if s in PLACES:
        return s
    for k in PLACES:
        if s in k or k in s:
            return k
    return None


def get_style(s):
    if not s:
        return None
    s = s.strip()
    if s in STYLES:
        return s
    for k in STYLES:
        if s in k or k in s:
            return k
    return None


# ---------- 简报 ----------

def brief_md(place, style, size, theme, color, cover, pname):
    pl = PLACES[place]
    st = STYLES[style]
    lo, hi, shape, pain, show, deform = pl
    min_size, line, ink, fade, small_ok = st
    lines = [f"# 纹身设计简报：{theme or '【想画什么】'}", "",
             f"部位：{place}（{shape}，常见 {lo}–{hi}cm）　尺寸：{size:g}cm　风格：{style}　"
             f"上色：{color or ink}　{pname}", "",
             "## 想清楚这几件事", ""]
    lines += [f"- 面积：{size:g}cm 在{place}上是" + ("偏小的一块" if size < lo + 3 else
                                                   ("比较大的作品" if size > (lo + hi) / 2 else "常见大小")) + "。",
              f"- 疼：{place}这一块疼感 {'★' * pain}{'☆' * (5 - pain)}（1 星最轻）。"
              + ("能忍，但靠近骨头的地方会酸。" if pain <= 3 else "比较疼，别安排在累的日子。"),
              f"- 显眼：{'★' * show}{'☆' * (5 - show)}。"
              + ("衣服能盖住，好找工作。" if show <= 3 else "夏天穿短袖就露出来，先想清楚场合。"),
              f"- 变形：{'★' * deform}{'☆' * (5 - deform)}。"
              + ("皮肤薄、动得多，几年后线条会走形。" if deform >= 4 else "基本不会走形。"), ""]
    lines += ["## 和纹身师怎么说", "",
              f"1. 位置和大小：{place}，大约 {size:g}cm（{shape}）。",
              f"2. 风格：{style}，{line}，{ink}。",
              "3. 构图：先定主体，再定周围留白；不要把整块面积塞满，留白比细节重要。",
              "4. 让纹身师先画一份大样的草图，放在你身上拍照给你看，确认了再动针。",
              "5. 问清楚：一次能不能做完、要不要分次、恢复期多久、补色怎么算钱。", "",
              "## 这个风格几年后会变成什么样", "",
              f"- {style}：{fade}。",
              "- 防晒是延长寿命最有效的办法：恢复好以后天天涂防晒，别暴晒。",
              "- 手、脚、手指、关节这些地方掉色最快，一两周就会缺色，要补。", "",
              "## 一定要问纹身店的", "",
              "- 有没有营业执照和卫生许可；针头、色料杯是不是一次性的，当着你面拆封。",
              "- 用的什么色料（要能说出品牌），有没有过敏史要提前说。",
              "- 恢复期怎么护理，给了什么药膏，出问题找谁。", ""]
    if cover:
        lines += ["## 遮盖旧图", "",
                  "- 遮盖的图必须比原来的大 30% 以上，否则盖不住。",
                  "- 旧图颜色越深越难盖：深黑能盖，红绿蓝要先打底色。",
                  "- 让纹身师看过旧图再报价，遮盖通常比新图贵、更费时。", ""]
    if re.search("|".join(TEXT_WORDS), theme or ""):
        lines += ["## 文字类特别提醒", "",
                  "- 让纹身师把文字打成打印稿，贴在身上、拍照、倒过来看，确认方向和字体。",
                  "- 拼写、标点、大小写，一个字一个字核对两遍；纹错了要用激光洗，很贵。",
                  "- 中文竖排从上往下读，英文横排从左往右读；手腕外侧的字别人看是反的。", ""]
    lines += ["> 本技能只帮你想清楚、出尺寸模板和提示词，不画图。真出图：`prompt` 出提示词交 hopkit-imagegen（收费）。", ""]
    return "\n".join(lines)


# ---------- 1:1 模板 ----------

def template_png(place, size, out):
    from PIL import Image, ImageDraw, ImageFont
    mm = lambda v: round(v / 25.4 * DPI)  # noqa: E731
    W, H = mm(210), mm(297)
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)
    f = font(28)
    fs = font(20)
    lo, hi, shape, pain, show, deform = PLACES[place]
    # 图形按部位的形状给长宽比
    ratio = {"长条": 0.42, "细长": 0.28, "细条": 0.22, "圆柱": 0.75, "圆弧": 0.85,
             "大平面": 0.8, "横条": 0.4, "平面": 0.8, "大平面2": 0.8, "竖条": 0.35, "小块": 0.9}.get(shape, 0.7)
    w_mm = size
    h_mm = size * ratio
    if h_mm > size:
        h_mm = size
    bw, bh = mm(w_mm), mm(h_mm)
    x0 = (W - bw) // 2
    y0 = mm(90)
    d.text((mm(20), mm(20)), f"1:1 尺寸模板　{place}　{w_mm:g}×{h_mm:.1f}cm", font=f, fill="black")
    d.text((mm(20), mm(32)), "打印时选「实际大小 / 100%」，不要选「适应页面」。印完用下面的 10cm 尺量一下。",
           font=fs, fill=(90, 90, 90))
    # 轮廓
    if shape in ("圆弧", "小块"):
        d.ellipse((x0, y0, x0 + bw, y0 + bh), outline=(40, 40, 40), width=4)
    else:
        d.rounded_rectangle((x0, y0, x0 + bw, y0 + bh), radius=mm(1), outline=(40, 40, 40), width=4)
    # 中心十字
    cx, cy = x0 + bw // 2, y0 + bh // 2
    d.line((cx - mm(1), cy, cx + mm(1), cy), fill=(200, 60, 60), width=2)
    d.line((cx, cy - mm(1), cx, cy + mm(1)), fill=(200, 60, 60), width=2)
    # 尺寸线
    d.line((x0, y0 - mm(6), x0 + bw, y0 - mm(6)), fill=(120, 120, 120), width=2)
    d.text((cx - mm(1.4), y0 - mm(11)), f"{w_mm:g}cm", font=fs, fill=(120, 120, 120))
    d.line((x0 + bw + mm(6), y0, x0 + bw + mm(6), y0 + bh), fill=(120, 120, 120), width=2)
    d.text((x0 + bw + mm(8), cy - mm(0.4)), f"{h_mm:.1f}cm", font=fs, fill=(120, 120, 120))
    # 10cm 标尺
    ry = H - mm(50)
    d.line((mm(20), ry, mm(20) + mm(10), ry), fill="black", width=3)
    for i in range(11):
        d.line((mm(20) + mm(i), ry, mm(20) + mm(i), ry - mm(0.6 if i % 5 else 1.1)), fill="black", width=2)
    d.text((mm(20), ry + mm(2)), "这条线印出来应该是 10.0cm，量不对就是打印缩放错了，重印。", font=fs, fill="black")
    # 说明
    d.text((mm(20), ry - mm(16)), "剪下来贴在身上，照镜子看大小和位置合不合适；也可以比在纸上画。",
           font=fs, fill=(90, 90, 90))
    d.text((mm(20), H - mm(16)), "hopkit-tattoo　本模板不生成图案，只用来确认尺寸。", font=fs, fill=(160, 160, 160))
    im.save(str(out), "PNG", dpi=(DPI, DPI))
    return out


_FONT_CACHE = {}


def font(size):
    if size in _FONT_CACHE:
        return _FONT_CACHE[size]
    from PIL import ImageFont
    paths = [("/System/Library/Fonts/Hiragino Sans GB.ttc", 0),
             ("/System/Library/Fonts/STHeiti Light.ttc", 1),
             ("C:/Windows/Fonts/msyh.ttc", 0), ("C:/Windows/Fonts/simhei.ttf", 0),
             ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
             ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", 0)]
    for p, i in paths:
        try:
            f = ImageFont.truetype(p, size, index=i)
            _FONT_CACHE[size] = f
            return f
        except (OSError, IOError):
            continue
    f = ImageFont.load_default()
    _FONT_CACHE[size] = f
    return f


# ---------- 提示词 ----------

EN_STYLE = {
    "极简线条": "minimalist line tattoo", "细线 fine line": "fine line tattoo",
    "黑灰写实": "black and grey realism tattoo", "传统 old school": "american traditional tattoo",
    "新传统": "neo traditional tattoo", "日式传统": "japanese irezumi tattoo",
    "几何": "geometric tattoo", "点刺 dotwork": "dotwork tattoo", "水彩": "watercolor tattoo",
    "黑白插画": "black and white illustration tattoo", "汉字书法": "chinese calligraphy tattoo",
    "植物花卉": "botanical tattoo", "动物写实": "realistic animal tattoo",
}


def prompt(theme, style, place, size, color):
    """中文在前（国内出图工具直接吃），英文附一份"""
    ink = "黑白线稿" if (color or STYLES[style][2]) == "黑白" else f"{color} 上色版"
    zh = (f"{theme}，{style}风格纹身设计，{ink}，{STYLES[style][1]}，"
          f"为{place}设计，约 {size:g}cm，构图干净，留白充足，纯色背景，不要文字，不要水印，高清细节")
    en = (f"{EN_STYLE[style]}, design of {theme}, {ink.replace('黑白线稿', 'black and white line art').replace('上色版', 'colored version')}, "
          f"for {place}, roughly {size:g}cm, clean composition, generous negative space, "
          f"plain background, no text, no watermark, high detail")
    return zh, en


def cmd_prompt(a):
    theme = a.theme
    if not theme:
        raise hk.UserError("说清楚想画什么：比如 一只猫、母亲的名字、山和海")
    style = get_style(a.style)
    if not style:
        raise hk.UserError(f"风格写：{'、'.join(STYLES)}")
    place = get_place(a.place) or "前臂外侧"
    zh, en = prompt(theme, style, place, a.size, a.color)
    print("中文提示词：\n" + zh)
    print("\n英文提示词：\n" + en)
    print("\n两版一起出（线稿版 + 完成稿）：")
    print("　" + zh.replace("黑白线稿", "纯黑线条线稿，不要阴影"))
    print("　" + zh.replace("黑白线稿", "完成稿，有明暗过渡"))
    out = out_file(a.out, f"纹身提示词_{safe(theme)}.md")
    out.write_text(f"# 纹身提示词：{theme}\n\n风格：{style}　部位：{place}　尺寸：{a.size:g}cm\n\n"
                   f"## 中文提示词\n\n{zh}\n\n## 英文提示词\n\n{en}\n\n"
                   f"## 中文说明\n\n{theme}，{style}，{place}，约 {a.size:g}cm，{STYLES[style][1]}，{STYLES[style][2]}，"
                   "留白要够，不要文字和水印。\n\n"
                   "> 出的图只当参考，最终由纹身师按你的皮肤和部位改稿。别直接把 AI 图当纹身稿用。\n",
                   encoding="utf-8")
    print(f"\n已存：{out}")
    print("拿去 hopkit-imagegen 出图（收费，先报价）。")
    return 0


# ---------- 检查 ----------

def cmd_check(a):
    text = a.text
    if a.file:
        text = hk.read_text(hk.need_file(a.file, ".md", ".txt", ".docx"))
    if not text or not text.strip():
        raise hk.UserError("给一段描述（--text）或者一个文件：想画什么、多大、在哪儿、什么颜色")
    issues = []
    place = get_place(a.place) or next((k for k in PLACES if k in text), None)
    style = get_style(a.style) or next((k for k in STYLES if k in text), None)
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:cm|厘米|公分)", text, re.I)
    size = float(m.group(1)) if m else (a.size or None)
    has_text = any(w in text for w in TEXT_WORDS)
    has_color = any(w in text for w in COLOR_WORDS)
    cover = any(w in text for w in ("遮盖", "盖住", "盖旧", "盖掉", "覆盖旧"))

    print(f"读到：部位 {place or '没写'}　尺寸 {f'{size:g}cm' if size else '没写'}　"
          f"风格 {style or '没写'}　{'有文字' if has_text else ''}{'　有颜色' if has_color else ''}")
    if not place:
        issues.append(("·", "没写部位；部位决定大小上限、疼不疼、会不会变形，先定下来"))
    if not size:
        issues.append(("·", "没写尺寸；纹身前一定用 cm 定大小，`template` 出 1:1 模板比在身上"))
    if not style:
        issues.append(("·", "没写风格；同一个题材，细线和写实做出来完全不一样"))

    if place and size:
        lo, hi, shape, pain, show, deform = PLACES[place]
        if size > hi:
            issues.append(("⚠", f"{place}一般做到 {hi}cm 就到头了，{size:g}cm 会包到别的部位，找出图时先说清楚"))
        if size < lo * 0.6:
            issues.append(("⚠", f"{place}上 {size:g}cm 很小；小面积放不下细节，做出来容易像一块糊"))
        if deform >= 4 and size > 6:
            issues.append(("⚠", f"{place}动得多、皮肤薄，{size:g}cm 的图几年后会走形；建议缩小或换部位"))
        if place in ("手指", "手背", "脚背", "脚踝", "手腕"):
            issues.append(("⚠", f"{place}摩擦多、掉色快，一两周就会缺色，要补色；第一次纹身不建议做这里"))
        if place == "膝盖":
            issues.append(("⚠", "膝盖弯得多，纹完伸直和弯曲两个形状会不一样，图和字都会变形"))
        if pain >= 4:
            issues.append(("·", f"{place}疼感 {pain}/5，第一次纹身的话做好心理准备，别一次做太久"))
        if show >= 4:
            issues.append(("·", f"{place}很显眼；想清楚工作、家里、以后的场合，洗纹身比纹贵得多"))

    if style and size:
        min_size, line, ink, fade, small_ok = STYLES[style]
        if size < min_size:
            issues.append(("⚠", f"{style}建议至少 {min_size}cm；{size:g}cm 做不出这个风格的层次，会糊成一团"))
        if small_ok == 0 and size < min_size * 1.3:
            issues.append(("·", f"{style}缩得太小，细节会丢；要么放大，要么换极简线条、点刺这类风格"))

    if has_text and size and size < 4:
        issues.append(("✘", f"{size:g}cm 放不下清楚的文字；汉字至少 4cm、英文单词至少 6cm，否则几年后糊成一条线"))
    if has_text:
        issues.append(("·", "文字类让纹身师出打印稿，贴身上拍照、倒过来看，拼写一个个核对；纹错了只能激光洗"))
    if has_color:
        issues.append(("·", "彩色比黑白褪得快，深肤色上冷色（蓝、绿、紫）不明显，先看纹身师在类似肤色上的作品"))

    if cover:
        issues.append(("·", "遮盖旧图要比原图大 30% 以上，深黑能盖、红绿蓝要先打底；先让纹身师看旧图再报价"))

    for k, why in SENSITIVE.items():
        if k in text:
            issues.append(("✘", f"出现「{k}」：{why}。换掉，或者先确认含义和场合再找纹身师"))
            break

    if re.search(r"未成年|孩子|学生|16岁|17岁|十五|十六|十七", text):
        issues.append(("✘", "未成年人：正规纹身店不做，本技能也不给未成年人出方案。成年以后再说"))

    print()
    for lv, msg in issues:
        print(f"{lv} {msg}")
    if not issues:
        print("✔ 没查出明显问题")
    print("\nsizes 看各部位的尺寸和疼痛；template 出 1:1 模板；prompt 出 AI 提示词（转 hopkit-imagegen，收费）。")
    return 0


def cmd_sizes(a):
    print(f"{'部位':<10}{'常见尺寸':<12}{'形状':<8}{'疼':<6}{'显眼':<6}变形")
    for k, (lo, hi, shape, pain, show, deform) in PLACES.items():
        print(f"{k:<10}{f'{lo}–{hi}cm':<12}{shape:<8}{'★' * pain:<6}{'★' * show:<6}{'★' * deform}")
    print("\n第一次纹身建议：前臂、大臂、小腿、大腿——面积够、疼得轻、衣服能盖。")
    print("不建议第一次做：手指、手背、脚背、肋骨、膝盖——掉色快、疼、变形。")
    return 0


def cmd_brief(a):
    place = get_place(a.place)
    if not place:
        raise hk.UserError(f"部位写：{'、'.join(PLACES)}")
    style = get_style(a.style)
    if not style:
        raise hk.UserError(f"风格写：{'、'.join(STYLES)}")
    md = brief_md(place, style, a.size, a.theme, a.color, a.cover, a.name)
    out = out_file(a.out, f"纹身简报_{safe(a.theme or place)}.md")
    out.write_text(md, encoding="utf-8")
    print(md)
    print(f"\n已存：{out}")
    return 0


def cmd_template(a):
    place = get_place(a.place)
    if not place:
        raise hk.UserError(f"部位写：{'、'.join(PLACES)}")
    lo, hi, *_ = PLACES[place]
    size = a.size or lo
    if size > 60:
        raise hk.UserError("尺寸写 cm 数，比如 12")
    out = out_file(a.out, f"纹身模板_{safe(place)}_{size:g}cm.png")
    template_png(place, size, out)
    print(f"已存：{out}（A4，300 dpi，1:1 实际尺寸）")
    print("打印时选「实际大小 / 100%」，印完量一下页脚的 10cm 尺；剪下来贴在身上看大小。")
    return 0


def cmd_sample(a):
    out = out_file(a.out, "纹身模板_示例_前臂外侧_12cm.png")
    template_png("前臂外侧", 12, out)
    print(f"已存：{out}\n再试：tt.py check --text \"前臂画一只猫，5cm，极简线条\"")
    return 0


def doctor():
    try:
        from PIL import Image
        v = getattr(Image, "__version__", "?")
    except ImportError:
        v = "没装"
    print(f"Python {sys.version.split()[0]}，Pillow {v}")
    print("这个技能在本机运行，不联网、不用 Key、不生成图案。")
    print("真正的图案要调模型：hopkit-imagegen（收费，先报价）。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="tt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("sizes", help="各部位的常见尺寸、疼痛、显眼、变形")
    c = s.add_parser("brief", help="出设计简报")
    c.add_argument("--place", required=True)
    c.add_argument("--style", required=True)
    c.add_argument("--size", type=float, default=10)
    c.add_argument("--theme", help="想画什么")
    c.add_argument("--color", help="黑白、彩色、单色")
    c.add_argument("--cover", action="store_true", help="遮盖旧图")
    c.add_argument("--name", help="给谁做的")
    c.add_argument("--out")
    c = s.add_parser("template", help="出 1:1 打印模板")
    c.add_argument("--place", required=True)
    c.add_argument("--size", type=float)
    c.add_argument("--out")
    c = s.add_parser("prompt", help="出 AI 出图提示词")
    c.add_argument("--theme", required=True)
    c.add_argument("--style", default="极简线条")
    c.add_argument("--place", default="前臂外侧")
    c.add_argument("--size", type=float, default=10)
    c.add_argument("--color", default="黑白")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查想法里的坑")
    c.add_argument("--text")
    c.add_argument("file", nargs="?")
    c.add_argument("--place")
    c.add_argument("--style")
    c.add_argument("--size", type=float)
    c = s.add_parser("sample", help="出一张示例模板")
    c.add_argument("--out")
    return hk.run(p, {"sizes": cmd_sizes, "brief": cmd_brief, "template": cmd_template,
                      "prompt": cmd_prompt, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
