"""写真·AI写真：证件照按规格裁切、换底色、排到 6 寸相纸上；写真先出拍摄方案（服装、妆容、
场景、光线、姿势）和 AI 出图提示词；检查自拍照能不能拿去出图（分辨率、清晰度、正脸、遮挡、
亮度、背景）。本机处理，照片不上传。真正生成写真要调模型，转到 hopkit-imagegen（收费）。"""
from __future__ import annotations

import argparse
import math
import re
import sys
from pathlib import Path

import hk_route as hk

DPI = 300
# 规格：宽×高（毫米）。证件照尺寸各机构略有差别，按常见版本给，报名前以官方要求为准。
SPECS = {
    "一寸": (25, 35), "二寸": (35, 49), "小一寸": (22, 32), "大一寸": (33, 48),
    "小二寸": (35, 45), "大二寸": (35, 53),
    "护照": (33, 48), "港澳通行证": (33, 48), "社保卡": (26, 32), "驾驶证": (22, 32),
    "美签": (51, 51), "日签": (45, 45), "申根签": (35, 45), "韩国签": (35, 45),
}
SPEC_NOTE = {
    "一寸": "最常用：简历、体检、各类表格",
    "二寸": "毕业证、学位证、职称、部分报名表",
    "小一寸": "驾驶证、部分证件",
    "大一寸": "部分职业资格、考试报名",
    "小二寸": "护照、港澳台通行证常用",
    "大二寸": "部分签证和证书",
    "护照": "中国普通护照：白底，33×48mm",
    "港澳通行证": "白底，33×48mm",
    "社保卡": "白底，26×32mm",
    "驾驶证": "白底，22×32mm",
    "美签": "2×2 英寸（51×51mm），白底，不戴眼镜",
    "日签": "45×45mm，白底",
    "申根签": "35×45mm，白底，头占画面 70%～80%",
    "韩国签": "35×45mm，白底",
}
BGS = {"白": "#FFFFFF", "蓝": "#438EDB", "浅蓝": "#C9E7F2", "红": "#FF0000", "灰": "#D9D9D9"}

STYLES = {
    "职业形象": ("求职、简历、领英、公司介绍", "衬衫、西装、纯色高领", "干净底妆、眉形清楚",
             "纯色背景或公司前台", "正面柔光，左右各一支", "正面站立、微侧 15 度、手交叉或扶桌", "职场、商务、讲师"),
    "证件照": ("护照、签证、各类报名", "深色有领上衣（不要白 T）", "不化浓妆、不戴美瞳、露出眉毛耳朵",
            "纯白或纯蓝背景", "平光，不要阴影", "正脸、双肩平、不笑或微收嘴角", "所有需要证件的场合"),
    "古风国风": ("写真、纪念、毕业", "汉服、旗袍、马面裙", "细眉、淡腮红、唇色偏低饱和",
             "庭院、竹林、老宅、影棚布景", "侧逆光、柔光", "执扇、回眸、倚栏、侧坐", "喜欢传统风格的人"),
    "婚纱": ("婚纱照、纪念日", "白纱、秀禾、礼服", "清透底妆、珠光眼影",
           "海边、草坪、教堂、影棚", "逆光轮廓、柔光", "牵手、拥抱、对视、裙摆飘起", "新人、纪念日"),
    "亲子": ("家庭记录、周岁", "同色系亲子装（米白、浅蓝）", "自然裸妆",
           "家里、公园、影棚", "自然光、窗边", "抱着、举高、并肩坐、一起看书", "有小孩的家庭"),
    "宠物": ("宠物纪念、领养", "不用换装或简单领结", "—",
           "家里、草地、纯色背景", "自然光、避免闪光吓到", "趴、坐、看向镜头、和人互动", "养宠物的人"),
    "毕业": ("毕业纪念、同学录", "学士服、校服、白衬衫", "清透、气色好",
           "校园、图书馆、操场", "午后侧光", "抛帽、走、并肩、回头看", "毕业生"),
    "法式复古": ("个人写真、品牌形象", "丝质衬衫、针织、复古裙", "哑光底妆、红唇、微卷发",
             "老房子、咖啡馆、窗帘边", "窗光、暖色调", "侧坐、倚窗、低头看书", "喜欢质感的人"),
    "胶片日常": ("社交头像、生活记录", "T 恤、牛仔、针织开衫", "伪素颜",
             "街道、便利店、公交站", "阴天散射光最好", "走路、回头、买咖啡、靠墙", "不想太正式的人"),
    "暗调质感": ("职业、艺术、品牌", "黑色高领、深色西装", "修容明显、眼妆深",
             "深灰或黑色背景", "单侧硬光，压暗背景", "正面、侧脸、手扶下巴", "想要高级感的人"),
}
STYLE_PROMPT = {
    "职业形象": "professional headshot, business attire, clean studio background, soft key light, sharp focus, 85mm lens",
    "证件照": "standard ID photo, plain white background, even lighting, neutral expression, front facing",
    "古风国风": "traditional Chinese hanfu portrait, ancient courtyard, side backlight, silk texture, cinematic",
    "婚纱": "wedding portrait, flowing veil, backlit rim light, soft bokeh, romantic",
    "亲子": "family portrait, warm natural window light, coordinated outfits, candid smile",
    "宠物": "pet portrait, natural light, eye level, shallow depth of field, no flash",
    "毕业": "graduation portrait, campus background, academic gown, golden hour",
    "法式复古": "french vintage portrait, silk blouse, window light, warm film tones, 50mm",
    "胶片日常": "candid street portrait, film grain, overcast daylight, kodak portra tones",
    "暗调质感": "dramatic low-key portrait, black background, single hard light, high contrast",
}


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:24] or "照片"


def out_file(o, default):
    return hk.new_path(Path(o).expanduser() if o else Path.cwd() / default)


def open_img(p):
    f = hk.need_file(p)
    try:
        from PIL import Image
        im = Image.open(str(f))
        im.load()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开：{e}（支持 jpg、png、heic、webp、tif）") from None
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    else:
        im = im.convert("RGB")
    return im


def hex_rgb(s):
    s = s.lstrip("#")
    return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))


# ---------- 人脸 ----------

def face_box(im):
    """返回 (x, y, w, h)；没装 opencv 或没认出来返回 None"""
    try:
        import cv2
        import numpy as np
    except ImportError:
        return None
    arr = np.array(im.convert("RGB"))
    gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
    xml = Path(cv2.data.haarcascades) / "haarcascade_frontalface_default.xml"
    if not xml.exists():
        return None
    cas = cv2.CascadeClassifier(str(xml))
    faces = cas.detectMultiScale(gray, scaleFactor=1.1, minNeighbors=5, minSize=(60, 60))
    if len(faces) == 0:
        return None
    return tuple(int(v) for v in max(faces, key=lambda f: f[2] * f[3]))


def sharpness(im, box=None):
    """拉普拉斯方差，越大越清楚"""
    try:
        import numpy as np
    except ImportError:
        return None
    g = im.convert("L")
    if box:
        g = g.crop(box)
    if max(g.size) > 900:
        g = g.copy()
        g.thumbnail((900, 900))
    a = np.asarray(g, dtype=float)
    if a.size < 9:
        return 0.0
    k = a[1:-1, 1:-1] * 4 - a[:-2, 1:-1] - a[2:, 1:-1] - a[1:-1, :-2] - a[1:-1, 2:]
    return float(k.var())


def pixels(im):
    """Pillow 14 去掉了 getdata，改用 get_flattened_data"""
    f = getattr(im, "get_flattened_data", None)
    return list(f()) if f else list(im.getdata())


def brightness(im):
    g = im.convert("L").resize((64, 64))
    px = pixels(g)
    return sum(px) / len(px)


def edge_uniform(im):
    """边缘一圈颜色的标准差，越小背景越干净，越容易换底色"""
    w, h = im.size
    m = max(2, min(w, h) // 40)
    crop = im.crop((0, 0, w, h)).resize((120, 120))
    px = pixels(crop)
    band = [px[i] for i in range(len(px)) if i // 120 < 6 or i // 120 > 113 or i % 120 < 6 or i % 120 > 113]
    rs = [p[0] for p in band]
    gs = [p[1] for p in band]
    bs = [p[2] for p in band]
    sd = lambda v: math.sqrt(sum((x - sum(v) / len(v)) ** 2 for x in v) / len(v))  # noqa: E731
    return sd(rs) + sd(gs) + sd(bs)


# ---------- 换底色 ----------

def replace_bg(im, target, tol=42):
    """从四边泛洪：和边缘颜色接近且连通的像素换成目标色。返回 (新图, 换掉的像素比例)"""
    from PIL import Image
    arr = im.load()
    w, h = im.size
    # 边缘主色
    seeds = []
    step = max(1, min(w, h) // 60)
    for x in range(0, w, step):
        seeds += [arr[x, 0], arr[x, h - 1]]
    for y in range(0, h, step):
        seeds += [arr[0, y], arr[w - 1, y]]
    ref = tuple(sum(s[i] for s in seeds) // len(seeds) for i in range(3))

    def close(p):
        return abs(p[0] - ref[0]) + abs(p[1] - ref[1]) + abs(p[2] - ref[2]) <= tol * 3

    seen = bytearray(w * h)
    stack = [(x, 0) for x in range(w)] + [(x, h - 1) for x in range(w)]
    stack += [(0, y) for y in range(h)] + [(w - 1, y) for y in range(h)]
    out = Image.new("RGB", (w, h), target)
    o = out.load()
    px = im.load()
    done = 0
    while stack:
        x, y = stack.pop()
        i = y * w + x
        if seen[i]:
            continue
        seen[i] = 1
        p = px[x, y]
        if not close(p):
            o[x, y] = p
            continue
        done += 1
        if x > 0 and not seen[i - 1]:
            stack.append((x - 1, y))
        if x + 1 < w and not seen[i + 1]:
            stack.append((x + 1, y))
        if y > 0 and not seen[i - w]:
            stack.append((x, y - 1))
        if y + 1 < h and not seen[i + w]:
            stack.append((x, y + 1))
    # 没走到的（被围住）原样保留
    for y in range(h):
        for x in range(w):
            if not seen[y * w + x]:
                o[x, y] = px[x, y]
    return out, done / (w * h)


# ---------- 裁切到规格 ----------

def spec_px(spec, dpi=DPI):
    w, h = SPECS[spec]
    return round(w / 25.4 * dpi), round(h / 25.4 * dpi)


def crop_spec(im, spec, face_ratio=0.62, head_margin=0.10):
    """按规格比例裁：有脸就按脸高占 62%、头顶留 10% 来定框；没脸就居中裁"""
    tw, th = spec_px(spec)
    aspect = tw / th
    w, h = im.size
    fb = face_box(im)
    if fb:
        fx, fy, fw, fh = fb
        ch = fh / face_ratio
        cw = ch * aspect
        top = fy - head_margin * ch
        left = fx + fw / 2 - cw / 2
        box = (left, top, left + cw, top + ch)
    else:
        ch = h
        cw = ch * aspect
        if cw > w:
            cw = w
            ch = cw / aspect
        left = (w - cw) / 2
        top = (h - ch) * 0.42
        box = (left, top, left + cw, top + ch)
    # 越界就平移，不够大就补白
    x0, y0, x1, y1 = box
    if x1 - x0 < 8 or y1 - y0 < 8:
        raise hk.UserError("这张图太小，裁不出证件照；换一张大一点的原图")
    if x0 < 0:
        x1 -= x0
        x0 = 0
    if y0 < 0:
        y1 -= y0
        y0 = 0
    if x1 > w:
        x0 -= x1 - w
        x1 = w
    if y1 > h:
        y0 -= y1 - h
        y1 = h
    x0, y0 = max(0, x0), max(0, y0)
    crop = im.crop((round(x0), round(y0), round(min(w, x1)), round(min(h, y1))))
    need_w, need_h = tw, th
    cw, ch = crop.size
    if abs(cw / ch - aspect) > 0.01:
        if cw / ch > aspect:
            new_w = round(ch * aspect)
            crop = crop.crop((round((cw - new_w) / 2), 0, round((cw + new_w) / 2), ch))
        else:
            new_h = round(cw / aspect)
            crop = crop.crop((0, round((ch - new_h) / 2), cw, round((ch + new_h) / 2)))
    return crop.resize((need_w, need_h), image_resample())


def image_resample():
    from PIL import Image
    return getattr(getattr(Image, "Resampling", Image), "LANCZOS")


# ---------- 命令 ----------

def cmd_spec(a):
    if a.name:
        k = next((k for k in SPECS if a.name in k or k in a.name), None)
        if not k:
            raise hk.UserError(f"没有「{a.name}」这个规格；有：{'、'.join(SPECS)}")
        w, h = SPECS[k]
        pw, ph = spec_px(k)
        print(f"【{k}】{w}×{h}mm，300 dpi 下 {pw}×{ph} 像素")
        print(f"  {SPEC_NOTE[k]}")
        print("  底色：白底最通用；蓝底多用于社保、部分毕业证；红底用于部分荣誉证书。报名前看官方要求。")
        return 0
    print(f"{'规格':<8}{'尺寸(mm)':<12}{'300dpi 像素':<14}说明")
    for k, (w, h) in SPECS.items():
        pw, ph = spec_px(k)
        print(f"{k:<8}{f'{w}×{h}':<12}{f'{pw}×{ph}':<14}{SPEC_NOTE[k]}")
    print("\n常用底色：" + "、".join(f"{k} {v}" for k, v in BGS.items()))
    print("尺寸各地各机构略有差别，报名前以官方要求为准；拿不准就用 crop --size 一寸 --dpi 300 出通用的。")
    return 0


def cmd_crop(a):
    im = open_img(a.photo)
    w, h = im.size
    spec = a.size or "一寸"
    if spec not in SPECS:
        k = next((k for k in SPECS if spec in k or k in spec), None)
        if not k:
            raise hk.UserError(f"没有「{spec}」这个规格；有：{'、'.join(SPECS)}")
        spec = k
    print(f"原图 {w}×{h}px，目标 {spec}（{SPECS[spec][0]}×{SPECS[spec][1]}mm）")
    bg_name = a.bg or ""
    bg = hex_rgb(BGS.get(bg_name, bg_name or "#FFFFFF"))
    fb = face_box(im)
    if fb:
        print(f"  认出人脸：脸宽 {fb[2]}px，脸高 {fb[3]}px")
    else:
        print("  · 没认到正脸（或没装 opencv），按居中裁；自己看一眼头顶留白够不够")

    tw, th = spec_px(spec)
    if min(w, h) < th * 0.8 or min(w, h) < 400:
        print(f"  ⚠ 原图短边只有 {min(w, h)}px，放成 {tw}×{th} 会发虚；换一张更大的原图更稳")
    cut = crop_spec(im, spec)
    pct = 0.0
    if a.bg:
        cut, pct = replace_bg(cut, bg, tol=a.tol)
        print(f"  换底色：{pct:.0%} 的像素换成了 {bg_name or bg}")
        if pct < 0.15:
            print("  ⚠ 换掉的面积很小，可能背景不是纯色，或者和衣服颜色太接近；看一下成图有没有缺口")
        elif pct > 0.92:
            print("  ⚠ 换掉太多，可能把人拍进去了；看一下头发边缘有没有被吃掉")
    out = out_file(a.out, f"证件照_{spec}_{safe(Path(a.photo).stem)}.jpg")
    cut.save(str(out), quality=95, dpi=(DPI, DPI))
    print(f"\n已存：{out}（{cut.size[0]}×{cut.size[1]}px，300 dpi）")
    print("按 100% 打印就是实际尺寸；要一次冲印多张：sheet。")
    return 0


def cmd_sheet(a):
    if a.photo:
        im = open_img(a.photo)
        spec = a.size or "一寸"
        if spec not in SPECS:
            spec = "一寸"
        pw, ph = spec_px(spec)
        if im.size != (pw, ph):
            im = im.resize((pw, ph), image_resample())
    else:
        raise hk.UserError("给一张已经裁好的证件照：--photo 证件照.jpg --size 一寸")
    # 6 寸相纸 152×102mm，留 4mm 边，间距 3mm，底部画裁切线
    from PIL import Image, ImageDraw
    paper_w, paper_h = round(152 / 25.4 * DPI), round(102 / 25.4 * DPI)
    margin, gap = round(4 / 25.4 * DPI), round(3 / 25.4 * DPI)
    pw, ph = im.size
    cols = max(1, (paper_w - 2 * margin + gap) // (pw + gap))
    rows = max(1, (paper_h - 2 * margin + gap) // (ph + gap))
    if cols * rows == 0:
        raise hk.UserError("这张照片比 6 寸相纸还大，先按规格裁小")
    sheet = Image.new("RGB", (paper_w, paper_h), "white")
    d = ImageDraw.Draw(sheet)
    total_w = cols * pw + (cols - 1) * gap
    total_h = rows * ph + (rows - 1) * gap
    x0 = (paper_w - total_w) // 2
    y0 = (paper_h - total_h) // 2
    for r in range(rows):
        for c in range(cols):
            x = x0 + c * (pw + gap)
            y = y0 + r * (ph + gap)
            sheet.paste(im, (x, y))
            d.rectangle((x, y, x + pw - 1, y + ph - 1), outline=(230, 230, 230))
            # 裁切线：四角短线
            for dx in (0, pw - 1):
                for dy in (0, ph - 1):
                    d.line((x + dx - 6 if dx == 0 else x + dx - 10, y + dy, x + dx + 10 if dx == 0 else x + dx, y + dy),
                           fill=(170, 170, 170))
    out = out_file(a.out, f"证件照排版_6寸_{cols * rows}张.jpg")
    sheet.save(str(out), quality=95, dpi=(DPI, DPI))
    print(f"6 寸相纸（152×102mm，{paper_w}×{paper_h}px @300dpi）排 {rows} 行 × {cols} 列 = {rows * cols} 张")
    print(f"已存：{out}")
    print("拿这个文件去照相馆冲印 6 寸，回来按灰线裁开即可。")
    return 0


def cmd_styles(a):
    for k, (use, cloth, makeup, scene, light, pose, who) in STYLES.items():
        print(f"【{k}】适合：{who}（{use}）")
        print(f"  服装：{cloth}\n  妆容：{makeup}\n  场景：{scene}\n  光线：{light}\n  姿势：{pose}\n")
    return 0


def brief_md(kind, who, usage, count, place):
    use, cloth, makeup, scene, light, pose, fit = STYLES[kind]
    p = STYLE_PROMPT[kind]
    lines = [f"# 写真拍摄方案：{kind}（{who}）", "",
             f"用途：{usage or use}　拍摄张数：{count} 张　场景：{place or scene}", "",
             "## 拍前准备", "",
             f"- 服装：{cloth}。多带一套同色系的备选，深色有领最不容易出错。",
             f"- 妆容：{makeup}。前一天少喝水，当天别用带珠光的隔离，会反光。",
             "- 头发：拍前一周别剪；当天洗头吹干，别上太多发蜡。",
             "- 带：身份证（进景区、影棚登记）、防晒、纸巾、小梳子、别针。", "",
             "## 现场怎么拍", "",
             f"- 光线：{light}",
             f"- 姿势：{pose}",
             "- 每个姿势至少拍 3 张：睁眼、半闭、微侧，选片时好挑。",
             "- 让摄影师把相机放低一点（和胸口齐平），比举高拍显脸小。",
             "- 每拍完一组，当场过一遍，发现头发乱了、衣服歪了马上重拍。", "",
             "## 选片标准", "",
             "- 先看眼睛：有没有睁开、眼神是否看镜头。",
             "- 再看表情：嘴角自然、下巴不僵；闭眼笑的通常比正面笑自然。",
             "- 最后看细节：头发压脸、衣服褶皱、背景有无路人。", "",
             "## AI 出图提示词（转 hopkit-imagegen，收费）", "",
             f"```\n{p}, {who}, {place or scene}, vertical 3:4, natural skin texture, high detail, no text\n```", "",
             "> 出图前先确认：真人照片要本人同意；AI 生成的图要给客户说明是 AI 图，别当实拍宣传。", ""]
    return "\n".join(lines)


def cmd_brief(a):
    k = next((k for k in STYLES if a.kind in k or k in a.kind), None)
    if not k:
        raise hk.UserError(f"风格写：{'、'.join(STYLES)}")
    md = brief_md(k, a.who or "本人", a.usage, a.count, a.place)
    out = out_file(a.out, f"拍摄方案_{safe(k)}_{safe(a.who or '')}.md")
    out.write_text(md, encoding="utf-8")
    print(md)
    print(f"\n已存：{out}")
    return 0


def cmd_check(a):
    im = open_img(a.photo)
    w, h = im.size
    print(f"【{Path(a.photo).name}】{w}×{h}px　{im.mode}")
    issues = []
    fb = face_box(im)
    if fb:
        fx, fy, fw, fh = fb
        print(f"  人脸：{fw}×{fh}px，占画面高度 {fh / h:.0%}，水平位置 {abs(fx + fw / 2 - w / 2) / w:.0%} 偏")
        if fh < 220:
            issues.append(("⚠", f"脸只有 {fh}px 高；出写真要 ≥300px，证件照要 ≥500px，换一张更大的原图"))
        elif fh < 500:
            issues.append(("·", f"脸 {fh}px 高，出写真够用；印证件照可能不够清楚"))
        if abs(fx + fw / 2 - w / 2) / w > 0.25:
            issues.append(("·", "脸偏在一侧；裁切时会把人往中间挪，原图最好正一点"))
    else:
        issues.append(("⚠", "没认到正脸（没装 opencv 也会这样）；写真要正脸或 3/4 侧脸，别大侧脸、别挡脸"))
    sh = sharpness(im, (fb[0], fb[1], fb[0] + fb[2], fb[1] + fb[3]) if fb else None)
    if sh is not None:
        print(f"  清晰度（拉普拉斯方差）：{sh:.0f}")
        if sh < 60:
            issues.append(("⚠", "偏糊；对焦到眼睛再拍，手机开「人像」别开美颜磨皮"))
        elif sh < 150:
            issues.append(("·", "清晰度一般；能出图，细节会软一点"))
    br = brightness(im)
    print(f"  平均亮度：{br:.0f}/255")
    if br < 70:
        issues.append(("⚠", "太暗；面朝窗户或开灯，别背光"))
    elif br > 215:
        issues.append(("⚠", "太亮，可能过曝；降一档曝光"))
    uni = edge_uniform(im)
    print(f"  背景杂色度：{uni:.0f}（越小越干净）")
    if uni > 90:
        issues.append(("·", "背景不干净；换底色会不干净，尽量找一面纯色的墙"))
    if min(w, h) < 800:
        issues.append(("⚠", f"短边只有 {min(w, h)}px；出写真要 ≥1200px"))
    for lv, msg in issues:
        print(f"{lv} {msg}")
    if not issues:
        print("✔ 这张可以拿去出图")
    print("\n出写真：brief 出方案和提示词，再转 hopkit-imagegen（收费，先报价）。")
    print("印证件照：crop 按规格裁、换底色，sheet 排到 6 寸相纸。")
    return 0


def cmd_sample(a):
    from PIL import Image, ImageDraw
    im = Image.new("RGB", (900, 1200), "#F2EFE9")
    d = ImageDraw.Draw(im)
    d.ellipse((330, 260, 570, 520), fill="#D9C3AE")       # 头
    d.rounded_rectangle((250, 540, 650, 1200), 60, fill="#5B6B7A")  # 身子
    d.text((40, 40), "sample", fill="#999999")
    out = out_file(a.out, "示例_人像.jpg")
    im.save(str(out), quality=92)
    print(f"已存：{out}（画的假人，只用来试命令；check、crop、sheet 都能跑）")
    return 0


def doctor():
    import platform
    try:
        from PIL import Image
        v = getattr(Image, "__version__", "?")
    except ImportError:
        v = "没装"
    print(f"Python {platform.python_version()}（{platform.system()}），Pillow {v}")
    try:
        import cv2  # noqa: F401
        print("opencv：有，能认脸按脸裁")
    except ImportError:
        print("opencv：没装，裁切按居中、check 认不到脸；装上 opencv-python-headless 更准")
    print("这个技能在本机处理，照片不上传、不用 Key。")
    print("真正生成写真要调模型：hopkit-imagegen（收费，先报价）。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="shoot.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("spec", help="证件照规格表")
    c.add_argument("name", nargs="?", help="规格名，比如 一寸、二寸、美签")
    c = s.add_parser("crop", help="按规格裁切、换底色")
    c.add_argument("photo")
    c.add_argument("--size", default="一寸", help="一寸、二寸、护照、美签…")
    c.add_argument("--bg", help="换底色：白、蓝、浅蓝、红、灰，或 #RRGGBB")
    c.add_argument("--tol", type=int, default=42, help="换底色的容差，背景不干净时调大")
    c.add_argument("--out")
    c = s.add_parser("sheet", help="排到 6 寸相纸")
    c.add_argument("--photo", help="已经裁好的证件照")
    c.add_argument("--size", default="一寸")
    c.add_argument("--out")
    c = s.add_parser("styles", help="写真风格清单")
    c = s.add_parser("brief", help="出拍摄方案和 AI 提示词")
    c.add_argument("kind", help="职业形象、证件照、古风国风、婚纱、亲子、宠物、毕业、法式复古、胶片日常、暗调质感")
    c.add_argument("--who", help="拍谁，比如 我自己、孩子、狗")
    c.add_argument("--usage", help="用途，比如 求职、纪念日")
    c.add_argument("--count", type=int, default=9, help="拍多少张，默认 9")
    c.add_argument("--place", help="场景，比如 公园、影棚")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查照片能不能拿去出图")
    c.add_argument("photo")
    c = s.add_parser("sample", help="造一张示例人像")
    c.add_argument("--out")
    return hk.run(p, {"spec": cmd_spec, "crop": cmd_crop, "sheet": cmd_sheet, "styles": cmd_styles,
                      "brief": cmd_brief, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
