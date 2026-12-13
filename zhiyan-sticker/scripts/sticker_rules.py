"""表情包的规格、字体、配色、动效。规格按微信表情开放平台常见要求整理，提交前以平台当时的说明为准。"""

# 上架微信表情开放平台要交的图
SPEC = {
    "主图": {"size": (240, 240), "fmt": ("gif", "png"), "kb": 500,
             "note": "动态用 GIF、静态用 PNG，一套 8、16 或 24 张，每张配一个含义词（建议 4 个字以内）"},
    "缩略图": {"size": (120, 120), "fmt": ("png",), "kb": 50,
               "note": "动态表情每张主图配一张静态缩略图，聊天面板里显示"},
    "封面": {"size": (240, 240), "fmt": ("png",), "kb": 500,
             "note": "选最有代表性的一个形象，背景透明，不要带文字"},
    "图标": {"size": (50, 50), "fmt": ("png",), "kb": 100,
             "note": "聊天页表情面板的小图标，只放头像，背景透明，看得清"},
    "横幅": {"size": (750, 400), "fmt": ("jpg", "png"), "kb": 500,
             "note": "详情页顶部的横幅，形象 + 情景，文字少，别和表情主图一模一样"},
}
COUNTS = (8, 16, 24)

# 自己聊天用：大小没有硬规定，下面是比较稳的范围
CHAT = {"px": (240, 480), "kb": 1000, "note": "自己聊天发：边长 240–480、1 MB 以内，加表情、发出去都比较顺"}

FONTS = {
    "hei": [("\\Fonts\\msyhbd.ttc", ""), ("\\Fonts\\simhei.ttf", ""),
            ("/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/PingFang.ttc", "SC Semibold"),
            ("/System/Library/Fonts/Hiragino Sans GB.ttc", "W6"),
            ("/System/Library/Fonts/STHeiti Medium.ttc", "SC Medium"),
            ("/usr/share/fonts/opentype/noto/NotoSansCJK-Black.ttc", "SC"),
            ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", "SC"),
            ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", "SC"),
            ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", "")],
    "yuan": [("\\Fonts\\STHUPO.TTF", ""), ("/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Yuanti.ttc", "SC Bold"),
             ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", "")],
    "wawa": [("\\Fonts\\FZSTK.TTF", ""), ("/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/WawaSC-Regular.otf", ""),
             ("/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Hannotate.ttc", "SC Bold")],
    "kai": [("\\Fonts\\simkai.ttf", ""), ("\\Fonts\\STKAITI.TTF", ""),
            ("/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Kaiti.ttc", "SC Black"),
            ("/usr/share/fonts/truetype/arphic/ukai.ttc", "")],
}
FONT_CN = {"hei": "粗黑体", "yuan": "圆体", "wawa": "手写体", "kai": "楷体"}
FONT_ALIAS = {"黑体": "hei", "粗黑": "hei", "粗黑体": "hei", "手写体": "wawa", "圆体": "yuan", "琥珀": "yuan", "手写": "wawa", "娃娃体": "wawa",
              "可爱": "wawa", "楷体": "kai"}

# 字色、边色
COLORS = {
    "白字黑边": ((255, 255, 255), (20, 20, 20)),
    "黑字白边": ((20, 20, 20), (255, 255, 255)),
    "黄字黑边": ((255, 221, 0), (20, 20, 20)),
    "红字白边": ((235, 40, 40), (255, 255, 255)),
    "粉字白边": ((255, 105, 160), (255, 255, 255)),
    "蓝字白边": ((30, 120, 255), (255, 255, 255)),
}

EFFECTS = {
    "抖动": "整张图小幅乱抖，适合生气、发抖、激动",
    "放大": "一缩一放像心跳，适合惊讶、喜欢",
    "跳": "上下弹跳，适合开心、催促",
    "晃": "左右摇摆，适合得意、哼唱",
    "转圈": "原地转一圈，适合晕了、开心转圈",
    "弹字": "图不动，字从小弹出来，适合「收到」「好的」",
    "闪字": "字一闪一闪、换颜色，适合强调",
    "打字": "字一个一个蹦出来，适合说一句话",
}

IMAGE = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif", ".tif", ".tiff")
VIDEO = (".mp4", ".mov", ".m4v", ".avi", ".mkv", ".webm", ".flv", ".3gp")
