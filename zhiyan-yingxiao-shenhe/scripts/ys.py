"""营销素材审核：发布前在本机把海报和文案过一遍。
图片：尺寸比例对不对平台、像素和 dpi 够不够、过暗过曝、清晰度（拉普拉斯方差）、
四边留白、主色；文案：极限词（最、第一、顶级、国家级、100%）、承诺（保证、包治、
无效退款）、诱导（转发、集赞、私信领）、医疗/金融/教育的资质缺失；出 Word 审核清单。
不联网、不调模型，图片只在本机读、不上传。改图、重新出图、视频素材转到别的技能（收费）。"""
from __future__ import annotations

import argparse
import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import hk_route as hk

try:  # numpy 可选：没装就用 Pillow 自己算，结果一样
    import numpy as np
except ImportError:  # pragma: no cover
    np = None

# ---------- 平台素材规则 ----------

PLATFORMS = {
    "小红书": {
        "alias": ("红书", "xhs", "xiaohongshu", "小红书笔记", "小红书封面", "薯"),
        "ratio": (3, 4), "px": (1080, 1440), "min_w": 900,
        "rules": [
            "图片比例 3:4（1080×1440），在信息流里占屏最大；1:1 上下留白，横图占屏最小。",
            "单图 ≤ 32MB，jpg/png 都收，一篇笔记最多 18 张。",
            "首图和前几张不要放二维码、微信号、手机号、别的平台名，容易被限流或判违规。",
            "图上文字别超过画面 1/3，「大字报」风格容易被判营销，笔记不给流量。",
            "文案里不能有「最」「第一」「100%」这类极限词（《广告法》第九条）。",
            "医疗、医美、金融、教育培训要有资质，功效和效果的承诺一律不能写。",
            "底部 10% 容易被标题和互动按钮压住，重要信息别放最下面。",
        ],
    },
    "朋友圈": {
        "alias": ("微信朋友圈", "pyq", "moments", "朋友圈广告"),
        "ratio": (1, 1), "px": (1080, 1080), "min_w": 800,
        "rules": [
            "配图 1:1（1080×1080）显示最完整；发 4 张以上会按宫格裁，全裁成方形。",
            "单张建议 ≤ 2MB，太大的图微信会压缩，字容易糊。",
            "文案里不要写「转发」「集赞」「加微信领」这类诱导，会被折叠或限制。",
            "品牌、商家的推广内容要标明「广告」，微商广告有被投诉的风险。",
            "图片别放二维码和电话，个人号发多了会被判营销号。",
        ],
    },
    "公众号首图": {
        "alias": ("公众号", "首图", "头图", "gzh"),
        "ratio": (235, 100), "px": (900, 383), "min_w": 900,
        "rules": [
            "首图 2.35:1（900×383）；分享到聊天和朋友圈会被裁成 1:1，主体和信息放正中间。",
            "次图 1:1（300×300），和首图同一套配色。",
            "正文配图宽度 1080，单图 ≤ 5MB 加载更稳。",
            "标题 64 字内，摘要 120 字内，超了会被截断。",
            "封面图上别放太多字，缩略图里看不清；极限词同样受《广告法》管。",
        ],
    },
    "公众号次图": {
        "alias": ("次图", "小图"),
        "ratio": (1, 1), "px": (300, 300), "min_w": 300,
        "rules": [
            "次图 1:1（300×300），和首图同一套视觉。",
            "次图显示很小，只放一个符号或一个字，别放长句。",
        ],
    },
    "抖音": {
        "alias": ("抖音封面", "快手", "短视频", "douyin"),
        "ratio": (9, 16), "px": (1080, 1920), "min_w": 720,
        "rules": [
            "竖版 9:16（1080×1920），横版素材会被上下加黑边。",
            "封面底部约 15% 会被文案、昵称、按钮压住，标题放上 1/3。",
            "封面大字 ≤ 12 个字，手机上看才清楚。",
            "口播和画面里不能出现「最」「第一」「包治」这类词，抽查会限流。",
            "医疗、金融、教育培训类要资质，效果对比图要谨慎。",
        ],
    },
    "淘宝主图": {
        "alias": ("淘宝", "天猫", "拼多多", "京东", "电商主图", "商品主图"),
        "ratio": (1, 1), "px": (800, 800), "min_w": 800,
        "rules": [
            "主图 1:1，建议 800×800 以上（1000×1000 更清晰）。",
            "第一张主图要白底，商品占画面 80% 左右，别加边框。",
            "主图不能有水印、拼接、牛皮癣式文字，会被降权。",
            "详情页里的「最」「第一」「国家级」同样不能用。",
            "价格、赠品、活动信息要和实际一致，虚假标价会被罚。",
        ],
    },
    "视频号": {
        "alias": ("微信视频号", "视频号封面"),
        "ratio": (9, 16), "px": (1080, 1920), "min_w": 720,
        "rules": [
            "竖版 9:16（1080×1920），和抖音一致，一套素材两边都能用。",
            "封面中间偏上放标题，底部会被昵称和按钮压住。",
            "诱导分享、集赞在微信生态里处罚最重，别写。",
        ],
    },
}

COLOR_NAMES = [
    ("白", (252, 252, 252)), ("米白", (243, 236, 224)), ("浅灰", (205, 205, 205)),
    ("灰", (140, 140, 140)), ("深灰", (80, 80, 80)), ("黑", (25, 25, 25)),
    ("红", (200, 50, 50)), ("橙", (230, 140, 50)), ("黄", (238, 208, 70)),
    ("绿", (70, 160, 90)), ("青", (60, 180, 190)), ("蓝", (60, 100, 200)),
    ("深蓝", (30, 50, 110)), ("紫", (130, 80, 170)), ("粉", (240, 160, 180)),
    ("棕", (120, 85, 55)), ("金", (200, 165, 90)),
]


def _pil():
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        raise hk.UserError("没装 Pillow：在技能目录里执行 pip install -r requirements.txt")
    return Image, ImageDraw, ImageFont


def get_platform(s):
    if not s:
        return None
    s = s.strip()
    if s in PLATFORMS:
        return dict(PLATFORMS[s], name=s)
    low = s.lower()
    for name, p in PLATFORMS.items():
        if low in name.lower() or name.lower() in low:
            return dict(p, name=name)
    for name, p in PLATFORMS.items():
        for al in p["alias"]:
            if al.lower() in low or low in al.lower():
                return dict(p, name=name)
    return None


def ratio_label(w, h):
    from math import gcd
    g = gcd(w, h) or 1
    a, b = w // g, h // g
    if a <= 30 and b <= 30:
        return f"{a}:{b}"
    return f"{w / h:.2f}:1"


# ---------- 图片检查 ----------

def _pixels(img):
    """Pillow 13 起 getdata 标记废弃，能用新的就用新的"""
    f = getattr(img, "get_flattened_data", None)
    if f is not None:
        try:
            return list(f())
        except (TypeError, ValueError):
            pass
    return list(img.getdata())


def _thumb(im, long_side=1200):
    Image, _, _ = _pil()
    w, h = im.size
    if max(w, h) <= long_side:
        return im.convert("RGB")
    s = long_side / max(w, h)
    return im.convert("RGB").resize((max(1, round(w * s)), max(1, round(h * s))), Image.LANCZOS)


def _sharpness(im_rgb):
    """拉普拉斯方差：越大越清楚"""
    Image, _, _ = _pil()
    g = im_rgb.convert("L")
    w, h = g.size
    if max(w, h) > 480:
        s = 480 / max(w, h)
        g = g.resize((max(8, round(w * s)), max(8, round(h * s))), Image.LANCZOS)
    w, h = g.size
    if w < 3 or h < 3:
        return 0.0
    if np is not None:
        a = np.asarray(g, dtype=np.float32)
        lap = -4 * a[1:-1, 1:-1] + a[:-2, 1:-1] + a[2:, 1:-1] + a[1:-1, :-2] + a[1:-1, 2:]
        return float(lap.var())
    px = _pixels(g)
    vals = []
    for y in range(1, h - 1):
        base = y * w
        for x in range(1, w - 1):
            i = base + x
            vals.append(px[i - w] + px[i + w] + px[i - 1] + px[i + 1] - 4 * px[i])
    if not vals:
        return 0.0
    m = sum(vals) / len(vals)
    return sum((v - m) ** 2 for v in vals) / len(vals)


def _edge_ratios(im_rgb):
    """四边各取 5% 的边条，看边条里有多少像素和边条的底色不一样（= 有内容贴边）"""
    w, h = im_rgb.size
    px = im_rgb.load()
    bx = min(w, max(2, round(w * 0.05)))
    by = min(h, max(2, round(h * 0.05)))

    def side(xs, ys):
        vals = [px[x, y] for x in xs for y in ys]
        rs = sorted(v[0] for v in vals)
        gs = sorted(v[1] for v in vals)
        bs = sorted(v[2] for v in vals)
        mid = len(vals) // 2
        br, bg_, bb = rs[mid], gs[mid], bs[mid]
        far = sum(1 for v in vals if max(abs(v[0] - br), abs(v[1] - bg_), abs(v[2] - bb)) > 40)
        return far / len(vals)

    nx, ny = 10, 200
    xs_l = [round(i * (bx - 1) / (nx - 1)) for i in range(nx)]
    ys = [round(i * (h - 1) / (ny - 1)) for i in range(ny)]
    ys_t = [round(i * (by - 1) / (nx - 1)) for i in range(nx)]
    xs = [round(i * (w - 1) / (ny - 1)) for i in range(ny)]
    return {
        "左": side(xs_l, ys),
        "右": side([w - 1 - x for x in xs_l], ys),
        "上": side(xs, ys_t),
        "下": side(xs, [h - 1 - y for y in ys_t]),
    }


def _main_color(im_rgb):
    Image, _, _ = _pil()
    w, h = im_rgb.size
    tw = 160
    small = im_rgb.resize((tw, max(1, round(h * tw / w))), Image.LANCZOS)
    data = _pixels(small)
    buckets = {}
    for r, g, b in data:
        k = (r >> 4, g >> 4, b >> 4)
        acc = buckets.get(k)
        if acc is None:
            buckets[k] = [1, r, g, b]
        else:
            acc[0] += 1
            acc[1] += r
            acc[2] += g
            acc[3] += b
    n, r, g, b = max(buckets.values(), key=lambda v: v[0])
    rgb = (r // n, g // n, b // n)
    name = min(COLOR_NAMES, key=lambda c: sum((rgb[i] - c[1][i]) ** 2 for i in range(3)))[0]
    return rgb, name, n / len(data)


def image_checks(p, plat=None):
    Image, _, _ = _pil()
    try:
        im = Image.open(p)
        im.load()
    except (OSError, ValueError) as e:
        raise hk.UserError(f"打不开这张图：{e}（支持 png、jpg、webp、bmp）")
    w, h = im.size
    items = []
    th = im if max(w, h) <= 1200 else _thumb(im)
    rgb = th.convert("RGB")

    # 1 尺寸与比例
    rl = ratio_label(w, h)
    det = f"{w}×{h} 像素，比例 {rl}"
    if plat:
        tw, t_h = plat["ratio"]
        target = tw / t_h
        tlabel = f"{tw}:{t_h}"
        diff = abs(w / h - target) / target
        if diff <= 0.02:
            items.append({"level": "✔", "name": "尺寸与比例", "detail": f"{det}，正好是 {tlabel}，符合{plat['name']}"})
        elif diff <= 0.08:
            up = "会被上下裁掉一点" if w / h > target else "会被左右裁掉一点"
            items.append({"level": "⚠", "name": "尺寸与比例",
                          "detail": f"{det}，接近但不是 {tlabel}（{plat['name']}），上传后{up}",
                          "advice": f"按 {plat['px'][0]}×{plat['px'][1]} 重新导出，或者把主体往中间收，裁掉边也不影响"})
        else:
            items.append({"level": "⚠", "name": "尺寸与比例",
                          "detail": f"{det}，不是 {tlabel}（{plat['name']}），大概率被裁成 {tlabel}，边上信息会丢",
                          "advice": f"按 {plat['px'][0]}×{plat['px'][1]} 重排一版；横竖放反了的话，先把方向改过来"})
    else:
        items.append({"level": "✔", "name": "尺寸与比例", "detail": f"{det}（没指定平台，只报数据）"})
    if min(w, h) < 64:
        items.append({"level": "⚠", "name": "尺寸",
                      "detail": f"图只有 {w}×{h}，缩略图级别，留白和清晰度都判断不准",
                      "advice": "用原始设计文件或原图，别用头像、表情包、聊天截图里的小图"})

    # 2 像素够不够
    if plat:
        need = plat["min_w"]
        if w < need:
            items.append({"level": "⚠", "name": "分辨率",
                          "detail": f"宽 {w}px，低于{plat['name']}建议的 {need}px，屏幕上会被放大，字和细节容易糊",
                          "advice": f"按 {plat['px'][0]}×{plat['px'][1]} 重新导出，别用截图和表情包里的小图"})
        else:
            items.append({"level": "✔", "name": "分辨率", "detail": f"宽 {w}px，达到{plat['name']}建议的 {need}px"})

    # 3 dpi
    dpi_raw = im.info.get("dpi")
    dpi_val = None
    try:
        if dpi_raw and float(dpi_raw[0]) > 1:
            dpi_val = round(float(dpi_raw[0]))
    except (TypeError, ValueError, IndexError):
        dpi_val = None
    if dpi_val is None:
        items.append({"level": "⚠", "name": "dpi",
                      "detail": "图里没写 dpi（屏幕显示按 72 算就行，真要打印不够）",
                      "advice": "只发手机和网页可以不管；要印刷、做展架，导出时设 300 dpi"})
    elif dpi_val < 72:
        items.append({"level": "⚠", "name": "dpi",
                      "detail": f"只有 {dpi_val} dpi，低于 72，打印会糊",
                      "advice": "重新导出，设 72 dpi 以上；印刷要 300 dpi"})
    else:
        items.append({"level": "✔", "name": "dpi",
                      "detail": f"{dpi_val} dpi" + ("（屏幕够用，印刷要 300）" if dpi_val < 300 else "")})

    # 4 平均亮度
    data = _pixels(rgb.convert("L"))
    n = len(data)
    mean = sum(data) / n
    std = (sum((v - mean) ** 2 for v in data) / n) ** 0.5
    hi = sum(1 for v in data if v >= 250) / n
    lo = sum(1 for v in data if v <= 5) / n
    if mean < 50:
        items.append({"level": "✘", "name": "亮度",
                      "detail": f"平均亮度只有 {mean:.0f}/255，整张发黑，手机上看不清"
                                + (f"，接近全黑的像素占 {lo:.0%}" if lo > 0.3 else ""),
                      "advice": "提亮背景和主体；如果原图就这么暗，重新拍或重新导出"})
    elif mean < 85:
        items.append({"level": "⚠", "name": "亮度",
                      "detail": f"平均亮度 {mean:.0f}/255，偏暗，缩略图里容易被划过去",
                      "advice": "整体提亮 15% 左右，或者换浅色背景"})
    elif mean > 240:
        items.append({"level": "✘", "name": "亮度",
                      "detail": f"平均亮度 {mean:.0f}/255，几乎整张发白，像是过曝或底图没做",
                      "advice": "缩减大面积纯白，加底色或色块；白底商品图要保证主体和背景分开"})
    elif mean > 225:
        items.append({"level": "⚠", "name": "亮度",
                      "detail": f"平均亮度 {mean:.0f}/255，偏亮" + (f"，纯白像素占 {hi:.0%}" if hi > 0.2 else ""),
                      "advice": "如果本来就是白底设计可以不管；文字用深色，别用浅灰字压在浅底上"})
    else:
        items.append({"level": "✔", "name": "亮度", "detail": f"平均亮度 {mean:.0f}/255，正常范围"})

    # 5 清晰度
    var = _sharpness(rgb)
    if std < 3:
        items.append({"level": "⚠", "name": "清晰度",
                      "detail": f"整张几乎一个颜色（亮度标准差 {std:.1f}），没有能看出边缘的内容",
                      "advice": "确认图有没有导出成功、文字和主体是不是漏了；空白图发出去等于没素材"})
    elif var < 25:
        items.append({"level": "✘", "name": "清晰度",
                      "detail": f"拉普拉斯方差 {var:.1f}，基本是糊的，放大看没有边缘",
                      "advice": "用原始设计文件重新导出，别用截图、转发过的图或压缩过的图"})
    elif var < 90:
        items.append({"level": "⚠", "name": "清晰度",
                      "detail": f"拉普拉斯方差 {var:.1f}，偏软，字和小细节不锐利",
                      "advice": "检查是不是被压缩过；导出选高质量 PNG 或 90 以上的 JPG"})
    else:
        items.append({"level": "✔", "name": "清晰度", "detail": f"拉普拉斯方差 {var:.1f}，边缘清楚"})

    # 6 四边留白
    er = _edge_ratios(rgb)
    touched = [k for k, v in er.items() if v > 0.06]
    ratio_txt = "　".join(f"{k}{v:.0%}" for k, v in er.items())
    if touched:
        where = "、".join(touched)
        extra = "，底部容易被标题和按钮压住" if "下" in touched else ""
        items.append({"level": "⚠", "name": "边缘留白",
                      "detail": f"{where}边 5% 内有内容（{ratio_txt}）{extra}",
                      "advice": "有文字、logo、价格的主体往里收 5% 以上；满版照片和背景色块贴边不算问题，但别把字放最下面"})
    else:
        items.append({"level": "✔", "name": "边缘留白", "detail": f"四边 5% 内基本干净（{ratio_txt}）"})

    # 7 主色
    rgb_c, cname, share = _main_color(rgb)
    hexc = "#{:02X}{:02X}{:02X}".format(*rgb_c)
    lum = 0.299 * rgb_c[0] + 0.587 * rgb_c[1] + 0.114 * rgb_c[2]
    tip = "主色浅，文字用深色（#333 左右）" if lum > 150 else "主色深，文字用白色或浅色"
    items.append({"level": "✔", "name": "主色",
                  "detail": f"{hexc}（{cname}色，占 {share:.0%}）；{tip}"})

    meta = {"w": w, "h": h, "ratio": rl, "dpi": dpi_val, "mean": mean,
            "sharp": var, "color": hexc, "color_name": cname,
            "kb": round(p.stat().st_size / 1024)}
    return {"items": items, "meta": meta}


# ---------- 文案检查 ----------

EXTREME = re.compile(
    r"(?:全网|全国|全球|行业|业内|史上|销量|口碑)\s*最"
    r"(?:好|佳|强|优|低|便宜|实惠|低价|高|大|新|快|专业|权威|有效|安全|健康|正宗|划算|好用|受欢迎|火爆|热销|超值|时尚|值得|顶级)?"
    r"|最(?:好|佳|强|优|高|低|便宜|实惠|低价|高级|先进|大|小|新|快|专业|权威|有效|安全|健康|正宗|"
    r"好吃|划算|好用|漂亮|受欢迎|火爆|热销|超值|时尚|值得|顶级)"
    r"|第一(?!步|章|条|次|批|天|季|期|课|眼|印象|时间|桶|排|集|部分)"
    r"|(?:全网|全国|全球|行业|业内|史上|销量|口碑)第一"
    r"|顶级|顶尖|极品|国家级|世界级|全球级|唯一|独家|首家|首个|首创|首屈一指|绝无仅有|"
    r"史无前例|空前绝后|绝版|一劳永逸|立竿见影"
    r"|万能|永久|终身|100\s*[%％]|百分之百"
    r"|绝对(?:放心|安全|有效|可靠|没问题|不会|不会错|好用)"
    r"|零风险|领导品牌|行业标杆|标杆品牌|完美无缺"
)
PROMISE = re.compile(
    r"保证|包治(?:百病)?|包好|无效退款|不满意退款|假一赔十|假一赔百|"
    r"根治|治愈|药到病除|(?:当天|三天|七天|一周|十天|一个月|立刻|马上|快速|一次)见效|"
    r"永不复发|不再复发|无副作用|零副作用|纯天然无刺激|永久有效|终身保修|"
    r"稳赚|保本|保收益|保本保息|必过|包过|保过|包就业|不过退款|退全款"
)
INDUCE = re.compile(
    r"转发(?:到|至)?(?:朋友圈|好友|微信群|群)|集赞|积赞|点赞(?:抽奖|送|领取|免费)|"
    r"私信(?:领取|领|送)|评论(?:领取|领|送)|关注(?:领取|抽奖|送|免费领)|"
    r"加微信(?:领|送|咨询|了解)|扫码(?:加|领|关注|进群)|邀请(?:好友|\d+个|\d+位)|"
    r"砍一刀|砍价|助力|免费领取|0\s*元领|求转发|帮忙转发"
)
QUALIFY = [
    ("医疗", re.compile(r"治疗|治愈|疗效|诊断|处方|手术|矫正|康复|消炎|杀菌|抗菌|抗癌|降(?:血压|血糖|血脂)|"
                        r"医用|械字号|药字号|医院同款|医生推荐"),
     "医疗类要《医疗广告审查证明》和广告审查批准文号，普通商品和普通账号不能写疾病治疗、诊断、矫正"),
    ("金融", re.compile(r"年化|收益率|保本|保息|稳赚|零风险|投资建议|荐股|配资|贷款秒批|下款|日息|月息|"
                        r"高回报|返利"),
     "金融类要牌照和风险提示，不能承诺收益；个人号不能荐股、放贷"),
    ("教育", re.compile(r"保过|包过|包就业|不过退款|押题|名师|提分|升学率|985|211|保录取"),
     "教育培训不能承诺效果和录取，要出示办学许可证；就业承诺要写进合同"),
]

FIX = {
    "极限词": "删掉，或换成拿得出证据的具体说法（「近 12 个月卖出 3.2 万件」「2024 年销量前三」）；没有数据就整句去掉",
    "承诺": "去掉结果承诺，改成「帮助」「辅助」「多数人反馈」；医疗、药品、保健食品的功效承诺一律不能写",
    "诱导": "改成「想了解详情可以在评论区留言」；不做强制转发、集赞、私信领取，微信和小红书都会限流",
}

RULES = [("极限词", "✘", EXTREME), ("承诺", "✘", PROMISE), ("诱导", "⚠", INDUCE)]


def text_findings(text):
    out = []
    for idx, line in enumerate(text.splitlines(), 1):
        if not line.strip():
            continue
        found = []
        for kind, lvl, pat in RULES:
            for m in pat.finditer(line):
                found.append((m.start(), m.end(), kind, lvl, m.group(0), FIX[kind]))
        for kind, pat, tip in QUALIFY:
            for m in pat.finditer(line):
                found.append((m.start(), m.end(), kind + "资质", "⚠", m.group(0), tip))
        # 重叠的只留一条：✘ 优先，其次长的
        found.sort(key=lambda f: (0 if f[3] == "✘" else 1, f[0], -(f[1] - f[0])))
        spans = []
        for start, end, kind, lvl, word, adv in found:
            if any(not (end <= s or start >= e) for s, e in spans):
                continue
            spans.append((start, end))
            out.append({"kind": kind, "level": lvl, "word": word, "line": idx,
                        "col": start + 1, "snippet": line.strip()[:44], "advice": adv})
    out.sort(key=lambda d: (d["line"], d["col"]))
    return out


def verdict(items):
    bad = sum(1 for i in items if i["level"] == "✘")
    warn = sum(1 for i in items if i["level"] == "⚠")
    if bad:
        return "别发", f"必须先改（✘ {bad} 条），改之前别发。", bad, warn
    if warn:
        return "改后发", f"没有硬伤，但有 {warn} 条建议改（⚠），改完更稳。", bad, warn
    return "能发", "没查出问题，可以发。", bad, warn


# ---------- 打印 ----------

def show_image(res, title):
    items, meta = res["items"], res["meta"]
    print(title)
    print(f"尺寸 {meta['w']}×{meta['h']}，比例 {meta['ratio']}，"
          f"{meta['dpi'] or '未标注'} dpi，{meta['kb']} KB；"
          f"平均亮度 {meta['mean']:.0f}/255，清晰度 {meta['sharp']:.1f}，主色 {meta['color']}")
    print("")
    for it in items:
        print(f"{it['level']} {it['name']}：{it['detail']}")
        if it["level"] != "✔" and it.get("advice"):
            print(f"   改法：{it['advice']}")
    v, why, bad, warn = verdict(items)
    print("")
    print(f"小结：✘ {bad} 项，⚠ {warn} 项。结论：{v}——{why}")


def show_text(findings, title):
    print(title)
    if not findings:
        print("✔ 没查到极限词、承诺、诱导和资质问题。")
        print("")
        print("小结：✘ 0 条，⚠ 0 条。结论：能发——文案这关过了，再看看图片。")
        return
    seen = {}
    for f in findings:
        rng = f"第 {f['line']} 行 第 {f['col']} 字"
        print(f"{f['level']} {rng}「{f['word']}」{f['kind']}")
        print(f"   原文：{f['snippet']}")
        if f["kind"] in seen:
            print(f"   改法：同上（{f['kind']}）")
        else:
            seen[f["kind"]] = True
            print(f"   改法：{f['advice']}")
    bad = sum(1 for f in findings if f["level"] == "✘")
    warn = len(findings) - bad
    v = "别发" if bad else ("改后发" if warn else "能发")
    print("")
    print(f"小结：✘ {bad} 条必改，⚠ {warn} 条建议改。结论：{v}")
    if bad:
        print("先把 ✘ 的改掉，改完再跑一次 text，通过了再发。")


# ---------- 命令 ----------

def cmd_image(a):
    p = hk.need_file(a.path, ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff")
    plat = get_platform(a.platform)
    if a.platform and not plat:
        raise hk.UserError(f"平台写：{'、'.join(PLATFORMS)}")
    res = image_checks(p, plat)
    head = f"【图片审核】{p.name}" + (f"（平台：{plat['name']}）" if plat else "（没指定平台，只做通用检查）")
    show_image(res, head)
    print("\n图只在本机读，没有上传。")
    return 0


def cmd_text(a):
    p = hk.need_file(a.path, ".txt", ".md", ".docx")
    text = hk.read_text(p)
    if not text.strip():
        raise hk.UserError("文件是空的")
    findings = text_findings(text)
    n = len([ln for ln in text.splitlines() if ln.strip()])
    show_text(findings, f"【文案审核】{p.name}（{n} 行，{len(text.strip())} 字）")
    print("\n规则按《广告法》第九条和微信、小红书、抖音的常见审核口径；平台会变，以 App 当前的提示为准。")
    return 0


def cmd_rules(a):
    if a.platform:
        plat = get_platform(a.platform)
        if not plat:
            raise hk.UserError(f"平台写：{'、'.join(PLATFORMS)}")
        tw, th = plat["ratio"]
        print(f"【{plat['name']}】素材规则（{tw}:{th}，推荐 {plat['px'][0]}×{plat['px'][1]}）")
        for i, r in enumerate(plat["rules"], 1):
            print(f"{i}. {r}")
        print("")
        print("图片用 `image 海报.jpg --platform " + plat["name"] + "` 对一遍；文案用 `text 文案.txt` 查极限词。")
        return 0
    print("各平台的素材比例和推荐像素：")
    for name, p in PLATFORMS.items():
        tw, th = p["ratio"]
        print(f"- {name:<6}{tw}:{th:<6} 推荐 {p['px'][0]}×{p['px'][1]}")
    print("\n看某个平台的完整规则：rules --platform 小红书")
    print("平台规则会改，最终以 App 里上传时给的提示为准。")
    return 0


# ---------- Word ----------

XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
CONTENT_TYPES = XML_HEAD + (
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '</Types>')
RELS = XML_HEAD + (
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    '</Relationships>')
DOC_RELS = XML_HEAD + (
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '</Relationships>')
STYLES = XML_HEAD + (
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="100"/></w:pPr></w:pPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:spacing w:after="240"/></w:pPr><w:rPr><w:b/><w:sz w:val="40"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr>'
    '<w:rPr><w:b/><w:sz w:val="30"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>'
    '<w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>'
    '</w:styles>')


def write_docx(path, blocks):
    """blocks: [(样式, 文字)]，样式是 Title / Heading1 / Heading2 / Normal"""
    paras = []
    for style, text in blocks:
        ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style and style != "Normal" else ""
        paras.append(f'<w:p>{ppr}<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>')
    doc = XML_HEAD + (
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
        + "".join(paras) +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1247" w:bottom="1440" w:left="1247"/></w:sectPr>'
        '</w:body></w:document>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", RELS)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS)
        z.writestr("word/document.xml", doc)
        z.writestr("word/styles.xml", STYLES)


def cmd_report(a):
    ip = hk.need_file(a.image, ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff")
    tp = hk.need_file(a.text, ".txt", ".md", ".docx")
    text = hk.read_text(tp)
    if not text.strip():
        raise hk.UserError("文案文件是空的")
    plat = get_platform(a.platform)
    if a.platform and not plat:
        raise hk.UserError(f"平台写：{'、'.join(PLATFORMS)}")
    res = image_checks(ip, plat)
    findings = text_findings(text)
    all_items = res["items"] + [{"level": f["level"], "name": f["kind"]} for f in findings]
    v, why, bad, warn = verdict(all_items)
    meta = res["meta"]

    blocks = [("Title", "营销素材审核清单"),
              ("Normal", f"图片：{ip.name}　{meta['w']}×{meta['h']}，{meta['ratio']}，"
                         f"{meta['dpi'] or '未标注'} dpi，{meta['kb']} KB"),
              ("Normal", f"文案：{tp.name}　{len([x for x in text.splitlines() if x.strip()])} 行，{len(text.strip())} 字"),
              ("Normal", f"平台：{plat['name'] if plat else '没指定，按通用检查'}"),
              ("Heading1", "一、图片项"),
              ("Normal", f"平均亮度 {meta['mean']:.0f}/255，清晰度 {meta['sharp']:.1f}，主色 {meta['color']}（{meta['color_name']}色）")]
    for it in res["items"]:
        blocks.append(("Normal", f"{it['level']} {it['name']}：{it['detail']}"))
        if it["level"] != "✔" and it.get("advice"):
            blocks.append(("Normal", f"　　改法：{it['advice']}"))

    blocks.append(("Heading1", "二、文案项"))
    if not findings:
        blocks.append(("Normal", "✔ 没查到极限词、承诺、诱导和资质问题。"))
    seen = {}
    for f in findings:
        blocks.append(("Normal", f"{f['level']} 第 {f['line']} 行 第 {f['col']} 字「{f['word']}」{f['kind']}"))
        blocks.append(("Normal", f"　　原文：{f['snippet']}"))
        if f["kind"] in seen:
            blocks.append(("Normal", f"　　改法：同上（{f['kind']}）"))
        else:
            seen[f["kind"]] = True
            blocks.append(("Normal", f"　　改法：{f['advice']}"))

    blocks += [("Heading1", "三、结论"),
               ("Normal", f"结论：{v}。{why}"),
               ("Normal", f"合计 ✘ {bad} 条、⚠ {warn} 条。")]
    fixes = [f"{f['kind']}「{f['word']}」（第 {f['line']} 行）" for f in findings if f["level"] == "✘"]
    fixes += [f"{it['name']}" for it in res["items"] if it["level"] == "✘"]
    if fixes:
        blocks.append(("Normal", "必须改的："))
        for i, x in enumerate(fixes, 1):
            blocks.append(("Normal", f"{i}. {x}"))
    blocks += [("Heading1", "四、改完怎么发"),
               ("Normal", "改完再跑一次 text 和 image，两项都过了再发。"),
               ("Normal", "极限词、功效承诺、诱导互动是平台抽查和同行举报的重点，别赌运气。"),
               ("Normal", "要重新改图转到 hopkit-image-edit；要重新出图转到 hopkit-imagegen；视频素材转到 hopkit-video-clip（都收费，先报价）。"),
               ("Normal", "本清单只按本机规则和常见口径检查，不替代平台的正式审核，也不构成法律意见。")]

    out = hk.new_path(Path(a.out) if a.out else Path.cwd() / "素材审核清单.docx")
    write_docx(out, blocks)
    print(f"【合并审核】{ip.name} + {tp.name}")
    print(f"图片：✘ {sum(1 for i in res['items'] if i['level'] == '✘')} 项，"
          f"⚠ {sum(1 for i in res['items'] if i['level'] == '⚠')} 项；"
          f"文案：✘ {sum(1 for f in findings if f['level'] == '✘')} 条，"
          f"⚠ {sum(1 for f in findings if f['level'] == '⚠')} 条")
    print(f"结论：{v}——{why}")
    print(f"已存：{out}")
    return 0


# ---------- 示例 ----------

def _font(size):
    """系统默认字体：只用英文字母和数字，不依赖具体字体文件"""
    Image, _, ImageFont = _pil()
    try:
        return ImageFont.load_default(size=size)
    except TypeError:  # 老版本 Pillow 没有 size 参数
        return ImageFont.load_default()


def sample_poster(out):
    Image, ImageDraw, _ = _pil()
    W, H = 1080, 1350  # 4:5，常见设计稿尺寸，故意留一条「比例接近但不是 3:4」
    im = Image.new("RGB", (W, H), (216, 210, 200))
    d = ImageDraw.Draw(im)
    m = int(W * 0.11)
    d.rounded_rectangle((m, m, W - m, H - m), radius=26, fill=(245, 242, 236), outline=(70, 80, 95), width=3)
    f1, f2, f3 = _font(104), _font(44), _font(28)

    def center(text, y, f, fill):
        tw = d.textlength(text, font=f)
        d.text(((W - min(tw, W - 2 * m - 40)) / 2, y), text, font=f, fill=fill)

    center("SPRING 2026", m + 90, f1, (28, 38, 58))
    center("NEW SEASON  ·  50% OFF", m + 230, f2, (140, 60, 50))
    colors = [(196, 120, 96), (120, 150, 140), (210, 180, 120)]
    for i, c in enumerate(colors):
        x = m + 45 + i * 235
        d.rectangle((x, m + 360, x + 200, m + 620), fill=c)
        d.text((x + 12, m + 630), f"ITEM 0{i + 1}", font=f3, fill=(60, 60, 60))
    center("SAVE UP TO 50%", m + 800, f2, (28, 38, 58))
    center("hopkit sample poster  ·  English text only, system font", H - m - 60, f3, (120, 120, 120))
    im.save(str(out), "PNG", dpi=(150, 150))
    return out


SAMPLE_TEXT = """春日焕新季｜全场新品 5 折起

全网最低价，史上最强优惠，100% 好评
买二送一，保证正品，无效退款
转发朋友圈并集赞 18 个，私信领取小样
儿童视力矫正，三天见效，包治近视
到店出示这篇推文，送一份小样
"""


def cmd_sample(a):
    out_img = hk.new_path(Path(a.out) if a.out else Path.cwd() / "示例海报.png")
    sample_poster(out_img)
    out_txt = hk.new_path(Path.cwd() / "示例文案.txt")
    out_txt.write_text(SAMPLE_TEXT, encoding="utf-8")
    print(f"已存图片：{out_img}（1080×1350，4:5，150 dpi，英文大字，系统默认字体）")
    print(f"已存文案：{out_txt}（{len([x for x in SAMPLE_TEXT.splitlines() if x.strip()])} 行）")
    print("接着试：")
    print(f"  ys.py image {out_img.name} --platform 小红书")
    print(f"  ys.py text {out_txt.name}")
    print(f"  ys.py report {out_img.name} {out_txt.name}")
    print("示例文案是故意写的反面例子：极限词、承诺、诱导、医疗资质都有，用来看检查结果长什么样。")
    return 0


def doctor():
    try:
        from PIL import Image
        pillow = getattr(Image, "__version__", "?")
    except ImportError:
        pillow = "没装"
    npv = getattr(np, "__version__", None) if np is not None else None
    print(f"Python {sys.version.split()[0]}，Pillow {pillow}，numpy {npv or '没装（清晰度用 Pillow 自己算，结果一样，只是慢一点）'}")
    print("这个技能在本机读图、算指标、查词，不联网、不上传图片、不调模型。")
    print("改图转 hopkit-image-edit、重新出图转 hopkit-imagegen、视频转 hopkit-video-clip（都收费，先报价）。")
    ok = pillow != "没装"
    print(f"结论：{'可以用。' if ok else '先装 Pillow：pip install -r requirements.txt'}")
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ys.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("image", help="检查一张海报：尺寸比例、dpi、亮度、清晰度、留白、主色")
    c.add_argument("path")
    c.add_argument("--platform", help="小红书、朋友圈、公众号首图、抖音、淘宝主图、视频号")

    c = s.add_parser("text", help="检查文案：极限词、承诺、诱导、资质")
    c.add_argument("path")

    c = s.add_parser("report", help="图片 + 文案合并成 Word 审核清单")
    c.add_argument("image")
    c.add_argument("text")
    c.add_argument("--platform")
    c.add_argument("--out")

    c = s.add_parser("rules", help="打印平台素材规则")
    c.add_argument("--platform")

    c = s.add_parser("sample", help="造一张示例海报和一段示例文案")
    c.add_argument("--out")

    return hk.run(p, {"image": cmd_image, "text": cmd_text, "report": cmd_report,
                      "rules": cmd_rules, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
