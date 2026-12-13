"""长图·知识卡片：风格、尺寸、字体表。"""
from __future__ import annotations

# 字体：(路径通配, 字体名里要含的字)；"\\" 开头的是 Windows 字体目录
_PF = "/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/"
FONTS = {
    ("sans", 0): [("\\Fonts\\msyh.ttc", "Microsoft YaHei"), ("\\Fonts\\simhei.ttf", ""),
                  (_PF + "PingFang.ttc", "SC Regular"), ("/System/Library/Fonts/Hiragino Sans GB.ttc", "W3"),
                  ("/System/Library/Fonts/STHeiti Light.ttc", "SC Light"),
                  ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "SC"),
                  ("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc", "SC"),
                  ("/usr/share/fonts/google-noto-cjk/NotoSansCJK-Regular.ttc", "SC"),
                  ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", ""), ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", "")],
    ("sans", 1): [("\\Fonts\\msyhbd.ttc", "Microsoft YaHei"), ("\\Fonts\\simhei.ttf", ""),
                  (_PF + "PingFang.ttc", "SC Semibold"), ("/System/Library/Fonts/Hiragino Sans GB.ttc", "W6"),
                  ("/System/Library/Fonts/STHeiti Medium.ttc", "SC Medium"),
                  ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", "SC"),
                  ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", "SC"),
                  ("/usr/share/fonts/google-noto-cjk/NotoSansCJK-Bold.ttc", "SC"),
                  ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", "")],
    ("serif", 0): [("\\Fonts\\simsun.ttc", "SimSun"), ("\\Fonts\\STSONG.TTF", ""),
                   ("/System/Library/Fonts/Songti.ttc", "SC Regular"), ("/System/Library/Fonts/Supplemental/Songti.ttc", "SC Regular"),
                   ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", "SC"),
                   ("/usr/share/fonts/noto-cjk/NotoSerifCJK-Regular.ttc", "SC")],
    ("serif", 1): [("\\Fonts\\STZHONGS.TTF", ""), ("\\Fonts\\simsun.ttc", "SimSun"),
                   ("/System/Library/Fonts/Songti.ttc", "SC Bold"), ("/System/Library/Fonts/Supplemental/Songti.ttc", "SC Bold"),
                   ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc", "SC"),
                   ("/usr/share/fonts/noto-cjk/NotoSerifCJK-Bold.ttc", "SC")],
    ("kai", 0): [("\\Fonts\\simkai.ttf", ""), ("\\Fonts\\STKAITI.TTF", ""),
                 (_PF + "Kaiti.ttc", "SC Regular"), ("/usr/share/fonts/truetype/arphic/ukai.ttc", "")],
    ("kai", 1): [("\\Fonts\\simkai.ttf", ""), ("\\Fonts\\STKAITI.TTF", ""),
                 (_PF + "Kaiti.ttc", "SC Bold"), ("/usr/share/fonts/truetype/arphic/ukai.ttc", "")],
}
FAMILY_CN = {"sans": "黑体", "serif": "宋体", "kai": "楷体"}
EMOJI_FONTS = [("/System/Library/Fonts/Apple Color Emoji.ttc", 160), ("\\Fonts\\seguiemj.ttf", 0),
               ("/usr/share/fonts/truetype/noto/NotoColorEmoji.ttf", 109),
               ("/usr/share/fonts/noto/NotoColorEmoji.ttf", 109)]

# 尺寸：卡片 (宽, 高)
SIZES = {
    "小红书": (1242, 1660, "3:4 竖图，小红书笔记最常用"),
    "方形": (1242, 1242, "1:1，小红书、朋友圈九宫格"),
    "公众号": (1080, 1440, "3:4，公众号图片消息（贴图）、视频号图文"),
    "竖屏": (1080, 1920, "9:16，抖音图文、手机壁纸式"),
}
SIZE_ALIAS = {"xhs": "小红书", "红书": "小红书", "3:4": "小红书", "1:1": "方形", "方": "方形", "朋友圈": "方形",
              "公众号贴图": "公众号", "贴图": "公众号", "图片消息": "公众号", "视频号": "公众号",
              "抖音": "竖屏", "9:16": "竖屏"}
LONG_WIDTH = 1080
FONT_SCALE = {"大": 1.14, "中": 1.0, "小": 0.88}


def _c(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def _s(desc, bg, text, sub, accent, hl, box, head, family="sans", bg2=None, panel=None, paper=None, deco="circle",
       on_accent="#FFFFFF", line=None):
    return {"desc": desc, "bg": _c(bg), "bg2": _c(bg2) if bg2 else None, "panel": _c(panel) if panel else None,
            "text": _c(text), "sub": _c(sub), "accent": _c(accent), "hl": _c(hl), "box": _c(box), "head": head,
            "family": family, "paper": paper, "deco": deco, "on_accent": _c(on_accent),
            "line": _c(line) if line else None}


STYLES = {
    "简约": _s("白底黑字蓝色点缀，干净耐看（默认）", "#FFFFFF", "#23262B", "#8A9099", "#2F6BFF", "#DCE6FF", "#F3F6FB", "bar",
             line="#E6E9EF"),
    "奶油": _s("奶油底、棕色字、橙色标题块，温柔", "#FBF5EC", "#4A3B2C", "#A28E78", "#E07B39", "#FADBBD", "#F3E7D6", "pill",
             line="#EADFCF"),
    "深色": _s("深灰底、金色强调，高级感", "#17181C", "#ECECEE", "#8C8D96", "#E9B949", "#5A4A1C", "#24262C", "under",
             on_accent="#17181C", line="#2E3037", deco="glow"),
    "清新": _s("薄荷绿底、白色卡片，清爽", "#E6F4EC", "#23362B", "#7C9486", "#2E9E6A", "#CBEEDB", "#F0F8F3", "num",
             panel="#FFFFFF", line="#E1EEE6"),
    "樱花": _s("浅粉底、白色卡片、玫红点缀，少女感", "#FFEFF2", "#4A2E35", "#B08A93", "#E8577A", "#FFD3DE", "#FFF4F6", "pill",
             panel="#FFFFFF", line="#F6E1E6"),
    "杂志": _s("米白底、宋体、红色细线，像杂志内页", "#FAF8F4", "#1D1D1D", "#7A7A7A", "#C8102E", "#F6D6DB", "#F1EEE7", "under",
             family="serif", deco="rule", line="#DDD8CE"),
    "笔记": _s("方格纸、楷体、黄色荧光笔，像手写笔记", "#FFFDF5", "#2F2F2F", "#8C8577", "#D9822B", "#FFE98A", "#FFF6D6", "bar",
             family="kai", paper="grid", deco="tape", line="#EDE6D2"),
    "科技": _s("深蓝渐变、青色发光，适合 AI、数码、职场干货", "#0B1E3F", "#E6EEF8", "#8FA6C4", "#3BD5FF", "#1D4A78", "#12305A", "bar",
             bg2="#163A6B", on_accent="#0B1E3F", line="#244872", deco="glow"),
}
STYLE_ALIAS = {"白": "简约", "简洁": "简约", "默认": "简约", "暖": "奶油", "米色": "奶油", "黑": "深色", "暗": "深色", "黑金": "深色",
               "绿": "清新", "薄荷": "清新", "粉": "樱花", "粉色": "樱花", "少女": "樱花", "宋体": "杂志", "文艺": "杂志",
               "手账": "笔记", "手写": "笔记", "方格": "笔记", "蓝": "科技", "数码": "科技", "AI": "科技"}

DEMO = """# 普通人也能用好的 5 个时间管理方法

> 不用 App、不用打卡，今天就能开始。

## 1. 每天只定 3 件要事

早上花 2 分钟写下**今天最重要的 3 件事**，先做完它们，再处理消息和杂事。做不完的事情，说明定得太多了。

## 2. 番茄钟：25 分钟 + 5 分钟

- 专心做 25 分钟，手机放远一点
- 休息 5 分钟，起来走走、喝水
- 每 4 轮休息 15～30 分钟

## 3. 两分钟原则

能在**两分钟内**做完的事，==马上做==，不要记下来、不要拖。

## 4. 同类事情放在一起做

| 时间段 | 适合做什么 |
| --- | --- |
| 上午 | 写方案、学习等需要动脑的事 |
| 下午 | 开会、沟通、回消息 |
| 晚上 | 复盘、计划明天 |

## 5. 每周复盘一次

1. 这周完成了什么
2. 哪些事拖了，为什么
3. 下周最重要的 3 件事

---

## 写在最后

> 💡 方法不在多，挑**一个**坚持 21 天，比收藏 100 个有用。

觉得有用就收藏，转给需要的朋友 ✨
"""
