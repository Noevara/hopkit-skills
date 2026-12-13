"""AI 模特·服装上身图：先定模特和拍摄方案——按类目挑模特（年龄、身材、气质、肤色），
出拍摄清单（正面／45 度／侧面／背面／坐姿／细节各拍几张、什么景别、什么姿势、什么场景、
什么光）；出中文和英文两版 AI 出图提示词；检查商品图能不能用（白底、清晰度、商品占比、
亮度、方不方）；列电商合规红线（AI 模特要标注、颜色尺码不能夸大、儿童和内衣类目）。
本机不生成图。真正出上身图转 hopkit-imagegen / hopkit-image-edit（收费）。"""
from __future__ import annotations

import argparse
import math
import re
import sys
from pathlib import Path

import hk_route as hk

# 类目：模特建议、必备角度、红线
CATS = {
    "女装": ("女，20～28 岁，身高 165～172cm，腰细腿长，气质干净", ["正面全身", "45 度全身", "侧面全身", "背面全身", "走动抓拍", "面料细节"],
           ["不能把化纤说成纯棉、真丝；成分要按吊牌写", "不能说「显瘦 10 斤」「一秒变瘦」", "不能用「最」「第一」「顶级」", "AI 模特图要标注，不能当实拍图宣传"]),
    "男装": ("男，22～32 岁，身高 178～185cm，肩宽，体型正常", ["正面全身", "45 度全身", "背面全身", "坐姿", "走动抓拍", "领口细节"],
           ["不能虚标面料和工艺", "不能承诺免烫、不掉色这类未验证的效果", "AI 模特图要标注"]),
    "童装": ("儿童，按尺码段选 90～160cm 对应年龄，站姿自然、不摆成人姿势", ["正面全身", "背面全身", "坐姿", "活动抓拍", "面料细节"],
           ["不得让儿童摆成人化、性感化姿势", "不得用儿童形象做减肥、美白宣传", "尺码和适合身高要写清楚", "儿童肖像要监护人同意；AI 儿童图更要标注"]),
    "内衣": ("女／男，按目标人群，站姿自然，避免暴露构图", ["正面半身", "侧面半身", "背面半身", "细节（肩带、走线）"],
           ["避免暴露、挑逗的构图和文案", "不得暗示丰胸、塑形、减肥效果", "各平台对内衣图有单独规范，先看平台规则"]),
    "鞋": ("不需要全模特，用脚部／小腿入镜即可", ["45 度产品图", "正面上脚", "侧面上脚", "鞋底", "细节（走线、鞋标）"],
           ["不能虚标材质（头层牛皮、真皮）", "不能承诺防滑、防水等未检测的效果", "鞋码对照表要准"]),
    "包": ("手部／肩部入镜，或平铺 + 手持", ["正面", "背面", "内里", "手持", "肩背", "细节（五金、走线）"],
           ["不能虚标皮料和产地", "尺寸要标清楚（长×宽×高）"]),
    "珠宝": ("不需要全脸，手部、颈部、耳部特写即可", ["正面特写", "佩戴（手／颈／耳）", "侧面", "细节（镶嵌、刻字）"],
           ["不能虚标材质（足金、18K、天然钻）", "不能承诺保值、升值", "证书要真实可查"]),
    "家居": ("不需要真人，用场景图 + 局部人手入镜", ["整体场景", "局部细节", "尺寸对比（和常见物品同框）", "材质特写"],
           ["不能虚标材质和环保等级", "尺寸要标清楚", "效果图要标注是效果图"]),
    "运动": ("女／男，运动体型，动态姿势", ["正面全身", "动态抓拍", "侧面", "背面", "面料细节", "功能演示"],
           ["不能承诺减脂、增肌、提升成绩等效果", "功能宣传（速干、防晒 UPF）要有检测依据"]),
    "母婴": ("孕妇或带娃场景，温馨自然", ["正面", "使用场景", "细节", "尺寸对比"],
           ["不得宣传替代母乳", "不得承诺医疗、保健功效", "儿童出镜要监护人同意"]),
}
ANGLES = ["正面全身", "45 度全身", "侧面全身", "背面全身", "坐姿", "走动抓拍", "细节特写"]
MODELS = {
    "亚洲女·清冷": "女，23～26 岁，168cm，偏瘦，鹅蛋脸，直发，冷白皮，表情淡",
    "亚洲女·温柔": "女，25～30 岁，165cm，匀称，圆脸，微卷长发，暖白皮，微笑",
    "亚洲女·元气": "女，18～22 岁，160cm，偏瘦，瓜子脸，齐刘海，自然肤色，活泼",
    "亚洲男·干净": "男，22～28 岁，180cm，偏瘦，短碎发，自然肤色，表情平静",
    "亚洲男·成熟": "男，30～38 岁，178cm，肩宽，短发，小麦肤色，沉稳",
    "欧美女": "女，25～32 岁，172cm，高挑，深轮廓，棕色长发，白皮",
    "欧美男": "男，28～35 岁，185cm，宽肩，短发，白皮",
    "混血": "女，20～26 岁，170cm，立体五官，浅棕卷发，小麦肤色",
    "大码模特": "女，25～32 岁，168cm，丰满，圆脸，长发，自然肤色，自信",
    "中老年": "女／男，45～60 岁，气质温和，短发或盘发，自然肤色，得体",
}
RED_LINES = ["AI 生成的模特图要按平台要求标注，不能当实拍图宣传",
             "服装颜色、面料、版型要和实物一致，不能靠出图美化",
             "不能虚标成分、产地、认证（纯棉、真丝、头层牛皮、环保等级）",
             "不能用「最」「第一」「顶级」「国家级」这类极限词",
             "不能承诺减肥、瘦身、丰胸、美白、治疗等效果",
             "不能冒用真人肖像；用真人模特要本人授权",
             "儿童出镜要监护人同意，不能成人化、性感化",
             "价格、尺码、库存、活动时间要真实，不能虚假紧迫"]
SCENE = {"女装": "纯色影棚背景 + 街景各一套", "男装": "纯色影棚背景 + 城市街景", "童装": "明亮室内 + 户外草坪",
         "内衣": "纯色影棚，柔光", "鞋": "纯色地面 + 街道路面", "包": "纯色台面 + 手持场景",
         "珠宝": "深色丝绒台面 + 自然光", "家居": "样板间场景", "运动": "健身房 + 户外跑道",
         "母婴": "明亮的家 + 公园"}
LIGHT = {"女装": "柔光箱主光 + 反光板补光，色温 5500K", "男装": "硬一点的主光，强调轮廓",
         "童装": "自然光为主，避免强闪", "内衣": "大面积柔光，减少阴影", "鞋": "顶部柔光 + 侧光勾边",
         "包": "侧逆光突出材质", "珠宝": "小柔光箱 + 黑卡挡光，突出切面", "家居": "窗光模拟自然光",
         "运动": "高对比侧光，强调肌肉线条", "母婴": "暖色自然光，柔和"}


PROMPT_MODEL = {
    "女装": "亚洲女性模特，20～28 岁，168cm，体型匀称，气质干净",
    "男装": "亚洲男性模特，22～32 岁，180cm，肩宽，体型正常",
    "童装": "儿童模特，站姿自然，表情放松",
    "内衣": "模特站姿自然，构图克制",
    "鞋": "模特脚部和小腿入镜",
    "包": "模特手部或肩部入镜",
    "珠宝": "模特手部、颈部、耳部特写",
    "家居": "场景图，局部有人手入镜",
    "运动": "运动体型模特，动态姿势",
    "母婴": "温馨家庭场景，母女或母子同框",
}


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:24] or "模特图"


def out_file(o, default):
    return hk.new_path(Path(o).expanduser() if o else Path.cwd() / default)


def get_cat(s):
    if not s:
        return "女装"
    if s in CATS:
        return s
    for k in CATS:
        if s in k or k in s:
            return k
    return None


def open_img(p):
    f = hk.need_file(p)
    try:
        from PIL import Image
        im = Image.open(str(f))
        im.load()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开：{e}") from None
    return im.convert("RGB")


def pixels(im):
    f = getattr(im, "get_flattened_data", None)
    return list(f()) if f else list(im.getdata())


def white_ratio(im):
    """边缘一圈像素里接近纯白的比例"""
    g = im.convert("RGB").resize((120, 120))
    px = pixels(g)
    band = [px[i] for i in range(len(px)) if i // 120 < 6 or i // 120 > 113 or i % 120 < 6 or i % 120 > 113]
    ok = sum(1 for r, gg, b in band if r > 238 and gg > 238 and b > 238)
    return ok / max(1, len(band))


def subject_box(im):
    """主体（非背景）的包围盒和占比：背景取四角主色"""
    w, h = im.size
    small = im.resize((160, 160))
    px = pixels(small)
    corners = [px[0], px[159], px[160 * 159], px[-1]]
    ref = tuple(sum(c[i] for c in corners) // 4 for i in range(3))
    xs, ys = [], []
    for i, p in enumerate(px):
        if abs(p[0] - ref[0]) + abs(p[1] - ref[1]) + abs(p[2] - ref[2]) > 60:
            xs.append(i % 160)
            ys.append(i // 160)
    if not xs:
        return None
    x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
    return ((x1 - x0) / 160, (y1 - y0) / 160, (x1 - x0 + 1) * (y1 - y0 + 1) / (160 * 160))


def sharpness(im):
    try:
        import numpy as np
    except ImportError:
        return None
    g = im.convert("L")
    if max(g.size) > 900:
        g = g.copy()
        g.thumbnail((900, 900))
    a = np.asarray(g, dtype=float)
    if a.size < 9:
        return 0.0
    k = a[1:-1, 1:-1] * 4 - a[:-2, 1:-1] - a[2:, 1:-1] - a[1:-1, :-2] - a[1:-1, 2:]
    return float(k.var())


def brightness(im):
    g = im.convert("L").resize((64, 64))
    px = pixels(g)
    return sum(px) / len(px)


# ---------- 命令 ----------

def cmd_cats(a):
    for k, (model, angles, red) in CATS.items():
        print(f"【{k}】模特：{model}")
        print("  必备角度：" + "、".join(angles))
        print("  场景：" + SCENE[k] + "；光线：" + LIGHT[k])
        print("  红线：" + "；".join(red[:2]) + "\n")
    return 0


def cmd_models(a):
    for k, v in MODELS.items():
        print(f"【{k}】{v}")
    print("\n挑模特的顺序：先看目标客群的年龄和体型，再看气质，最后看肤色和发型。")
    print("同一家店的一组图要用同一个模特设定，换图不换人，不然买家会以为是不同的货。")
    return 0


def cmd_rules(a):
    for i, r in enumerate(RED_LINES, 1):
        print(f"{i}. {r}")
    print("\n商品图本身：白底、主体占画面 60%～80%、四边留白均匀、不裁到主体、不加水印和牛皮癣。")
    return 0


def cmd_brief(a):
    cat = get_cat(a.cat)
    if not cat:
        raise hk.UserError(f"类目写：{'、'.join(CATS)}")
    model = a.model or CATS[cat][0]
    if a.model and a.model in MODELS:
        model = MODELS[a.model]
    angles = CATS[cat][1]
    n = a.count
    per = max(1, round(n / len(angles)))
    lines = [f"# AI 模特拍摄方案：{cat}", "",
             f"目标：{a.goal or '商品上身图，用于商品详情和主图'}　张数：{n} 张　平台：{a.platform or '不限'}", "",
             "## 模特设定（整组图固定）", "",
             f"- {model}",
             "- 同一组图只用一个模特、一套妆发、一套光线；商品换色也只换衣服，不换人。",
             "- AI 模特的皮肤要有纹理、有毛孔，太光滑会被认出来，也不真实。", "",
             "## 拍摄清单", "",
             "| # | 角度 | 景别 | 姿势 | 场景 | 光线 | 张数 |",
             "|---|---|---|---|---|---|---|"]
    for i, ang in enumerate(angles, 1):
        shot = {"正面全身": "全身", "45 度全身": "全身", "侧面全身": "全身", "背面全身": "全身",
                "坐姿": "七分身", "走动抓拍": "全身", "细节特写": "特写"}.get(ang, "全身")
        lines.append(f"| {i} | {ang} | {shot} | 见下方 | {SCENE[cat]} | {LIGHT[cat]} | {per} |")
    lines += ["", "## 姿势怎么说", "",
              "- 正面：肩放松、下巴微收、手臂离开身体一点（留出缝隙，衣服才不粘在身上）。",
              "- 45 度：脚尖朝 45 度，身体再转一点，重心放后腿，显腿长。",
              "- 侧面：站直，一手插兜或自然垂下；包和鞋要能看到从侧面看的版型。",
              "- 背面：头微侧，露出后领和肩线；背面是很多人下单前会看的。",
              "- 走动：走起来抓拍，裙摆、裤型、包的晃动感都能出来。",
              "- 坐姿：坐下时衣服会堆，重点拍腰线和裤型。", "",
              "## 出图要求", "",
              "- 分辨率至少 1500×2000；主图正方形 1:1，详情图 3:4。",
              "- 同一组图的背景、光线、色温保持一致，不要一张冷一张暖。",
              "- 出图后对着实物核对颜色：屏幕上好看不代表和实物一样，偏差大要重新出。", "",
              "## 合规", ""]
    for r in CATS[cat][2]:
        lines.append(f"- {r}")
    lines.append("")
    return "\n".join(lines)


def cmd_shoot(a):
    cat = get_cat(a.cat)
    if not cat:
        raise hk.UserError(f"类目写：{'、'.join(CATS)}")
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "拍摄清单"
    ws.append(["序号", "角度", "景别", "姿势", "场景", "光线", "张数", "已拍", "备注"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    thin = Side(style="thin", color="CCCCCC")
    angles = CATS[cat][1]
    per = max(1, round(a.count / len(angles)))
    for i, ang in enumerate(angles, 1):
        shot = {"正面全身": "全身", "45 度全身": "全身", "侧面全身": "全身", "背面全身": "全身",
                "坐姿": "七分身", "走动抓拍": "全身", "细节特写": "特写"}.get(ang, "全身")
        ws.append([i, ang, shot, "见方案", SCENE[cat], LIGHT[cat], per, "", ""])
    for col, w in zip("ABCDEFGHI", [6, 14, 10, 22, 26, 30, 8, 8, 24]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    out = out_file(a.out, f"模特拍摄清单_{cat}.xlsx")
    wb.save(str(out))
    total = sum(r[6] for r in ws.iter_rows(min_row=2, values_only=True))
    print(f"已存：{out}（{len(angles)} 个角度，共 {total} 张）")
    return 0


def cmd_prompt(a):
    cat = get_cat(a.cat)
    if not cat:
        raise hk.UserError(f"类目写：{'、'.join(CATS)}")
    model = MODELS.get(a.model or "", a.model or PROMPT_MODEL[cat])
    item = a.item or "【衣服】"
    shots = []
    for ang in CATS[cat][1]:
        zh = (f"{model}，{item}，{ang}，{SCENE[cat]}，{LIGHT[cat]}，"
              f"商品细节清楚，颜色准确，自然皮肤纹理，写实摄影，高清，不要文字和水印")
        en = (f"e-commerce fashion photo, {ang}, model wearing {item}, {SCENE[cat]}, professional studio lighting, "
              f"accurate color, visible fabric texture, realistic skin texture, full body, 85mm lens, high detail, no text")
        shots.append((ang, zh, en))
    print(f"【{cat}】{len(shots)} 个角度，两版提示词：\n")
    for ang, zh, en in shots:
        print(f"—— {ang} ——\n中文：{zh}\n英文：{en}\n")
    out = out_file(a.out, f"模特提示词_{cat}.md")
    body = [f"# AI 模特提示词：{cat}", "", f"商品：{item}", "", f"模特：{model}", "", "> 一组的图用同一个模特设定，只换角度和姿势。", ""]
    for ang, zh, en in shots:
        body += [f"## {ang}", "", "**中文**", "", zh, "", "**英文**", "", en, ""]
    body += ["> 拿去 hopkit-imagegen 出图（收费，先报价）。出图后对着实物核对颜色和面料。", ""]
    out.write_text("\n".join(body), encoding="utf-8")
    print(f"已存：{out}")
    return 0


def cmd_check(a):
    im = open_img(a.photo)
    w, h = im.size
    print(f"【{Path(a.photo).name}】{w}×{h}px　比例 {w / h:.2f}")
    issues = []
    if w < 800 or h < 800:
        issues.append(("⚠", f"{w}×{h} 太小；商品图至少 800×800，主图建议 1000×1000 以上"))
    ratio = w / h
    if abs(ratio - 1) > 0.05:
        issues.append(("·", f"不是正方形（{ratio:.2f}）；主图一般用 1:1，裁成正方形前别裁到商品"))
    wr = white_ratio(im)
    print(f"  边缘白色比例：{wr:.0%}")
    if wr < 0.55:
        issues.append(("⚠", "背景不是白底；电商主图要求白底（RGB 255），背景有颜色或阴影要重拍或抠图"))
    sb = subject_box(im)
    if sb:
        bw, bh, area = sb
        print(f"  主体占画面：宽 {bw:.0%}，高 {bh:.0%}，面积 {area:.0%}")
        if area < 0.2:
            issues.append(("⚠", f"商品只占 {area:.0%}；主图商品要占 60%～80%，现在太小，买家看不清"))
        elif area > 0.85:
            issues.append(("·", "商品快顶到边了；四周留一点白边，不然会被平台裁掉"))
    sh = sharpness(im)
    if sh is not None:
        print(f"  清晰度：{sh:.0f}")
        if sh < 50:
            issues.append(("⚠", "偏糊；重拍或者换原图，糊图过不了平台审核"))
    br = brightness(im)
    print(f"  平均亮度：{br:.0f}/255")
    if br < 90:
        issues.append(("⚠", "偏暗；商品细节看不清，补光重拍"))
    elif br > 235:
        issues.append(("·", "偏亮，可能有曝光过度的地方；看白衣服和高光位置有没有丢细节"))
    for lv, msg in issues:
        print(f"{lv} {msg}")
    if not issues:
        print("✔ 这张商品图可以用")
    print("\n出上身图：prompt 出提示词，转 hopkit-imagegen（收费，先报价）。")
    print("换背景、去杂物：hopkit-image-edit（部分免费）。")
    return 0


def cmd_sample(a):
    from PIL import Image, ImageDraw
    im = Image.new("RGB", (1000, 1000), "white")
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((300, 250, 700, 750), 40, fill="#C9D6E3")
    d.text((380, 480), "sample", fill="#7A8A99")
    out = out_file(a.out, "示例_商品图.jpg")
    im.save(str(out), quality=92)
    print(f"已存：{out}（画的假商品，只用来试 check）")
    return 0


def doctor():
    try:
        from PIL import Image
        v = getattr(Image, "__version__", "?")
    except ImportError:
        v = "没装"
    print(f"Python {sys.version.split()[0]}，Pillow {v}")
    print("这个技能在本机运行，不联网、不用 Key、不生成图。")
    print("真正出上身图要调模型：hopkit-imagegen（收费，先报价）。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="am.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("cats", help="各服装类目的模特建议、角度、红线")
    s.add_parser("models", help="模特设定卡")
    s.add_parser("rules", help="电商合规红线")
    c = s.add_parser("brief", help="出拍摄方案")
    c.add_argument("--cat", default="女装")
    c.add_argument("--model", help="模特设定，比如 亚洲女·清冷；也可以直接写一句话")
    c.add_argument("--goal", help="用途，比如 主图、详情页")
    c.add_argument("--platform", help="平台，比如 淘宝、抖音")
    c.add_argument("--count", type=int, default=12)
    c.add_argument("--out")
    c = s.add_parser("shoot", help="出拍摄清单 Excel")
    c.add_argument("--cat", default="女装")
    c.add_argument("--count", type=int, default=12)
    c.add_argument("--out")
    c = s.add_parser("prompt", help="出提示词")
    c.add_argument("--cat", default="女装")
    c.add_argument("--item", help="商品，比如 白色针织开衫、黑色西装外套")
    c.add_argument("--model", help="模特设定")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查商品图")
    c.add_argument("photo")
    c = s.add_parser("sample", help="造一张示例商品图")
    c.add_argument("--out")
    return hk.run(p, {"cats": cmd_cats, "models": cmd_models, "rules": cmd_rules,
                      "brief": cmd_brief, "shoot": cmd_shoot, "prompt": cmd_prompt,
                      "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
