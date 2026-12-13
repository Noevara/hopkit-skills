"""视频封面的规则：各平台尺寸、会被挡住或裁掉的区域、配色、字体。"""

# 区域写成画面的比例 (左, 上, 右, 下)；crop 是主页、搜索里只显示的那一块
PLATFORMS = {
    "B站": {"size": (1920, 1080), "ratio": "16:9",
            "zones": [("播放量、弹幕数、时长", (0.0, 0.84, 1.0, 1.0)), ("稍后再看按钮", (0.86, 0.02, 0.99, 0.2))],
            "note": "投稿要传 16:9 和 4:3 两张封面，4:3 用在首页推荐和动态"},
    "B站4比3": {"size": (1440, 1080), "ratio": "4:3",
               "zones": [("播放量、弹幕数、时长", (0.0, 0.85, 1.0, 1.0)), ("稍后再看按钮", (0.82, 0.02, 0.99, 0.2))],
               "note": "B站首页推荐、动态里显示这张"},
    "抖音": {"size": (1080, 1920), "ratio": "9:16", "crop": (0.0, 0.125, 1.0, 0.875),
             "zones": [("主页九宫格左下角点赞数", (0.0, 0.8, 0.45, 0.875)), ("置顶标签", (0.0, 0.125, 0.22, 0.17))],
             "note": "主页、搜索结果只显示中间 3:4 那一块，上下两条会裁掉"},
    "快手": {"size": (1080, 1920), "ratio": "9:16", "crop": (0.0, 0.125, 1.0, 0.875),
             "zones": [("主页左下角播放数", (0.0, 0.8, 0.45, 0.875)), ("置顶标签", (0.0, 0.125, 0.22, 0.17))],
             "note": "主页只显示中间 3:4 那一块"},
    "视频号": {"size": (1080, 1920), "ratio": "9:16", "crop": (0.0, 0.125, 1.0, 0.875),
              "zones": [("主页左下角点赞数", (0.0, 0.82, 0.4, 0.875))],
              "note": "发表时还要选一张 3:4 的主页封面，就是中间这一块；横屏视频用 16:9"},
    "小红书": {"size": (1080, 1440), "ratio": "3:4",
              "zones": [("视频笔记右上角播放图标", (0.86, 0.015, 0.99, 0.11))],
              "note": "首页双列只看封面和标题，字要大、一眼看清"},
    "YouTube": {"size": (1280, 720), "ratio": "16:9",
                "zones": [("时长", (0.8, 0.84, 0.985, 0.97)), ("播放进度条", (0.0, 0.97, 1.0, 1.0))],
                "note": "缩略图右下角显示时长"},
    "西瓜": {"size": (1920, 1080), "ratio": "16:9",
             "zones": [("时长", (0.82, 0.85, 0.985, 0.97))],
             "note": "头条、西瓜通用"},
}
ALIAS = {"b站": "B站", "bilibili": "B站", "哔哩哔哩": "B站", "b站16比9": "B站", "b站16:9": "B站",
         "b站4:3": "B站4比3", "b站43": "B站4比3", "b站4比3": "B站4比3", "抖音": "抖音", "douyin": "抖音",
         "快手": "快手", "kuaishou": "快手", "视频号": "视频号", "微信视频号": "视频号", "小红书": "小红书",
         "xhs": "小红书", "红书": "小红书", "youtube": "YouTube", "油管": "YouTube", "yt": "YouTube",
         "西瓜": "西瓜", "西瓜视频": "西瓜", "头条": "西瓜"}
GROUPS = {"全部": list(PLATFORMS), "竖屏": ["抖音", "快手", "视频号", "小红书"],
          "横屏": ["B站", "B站4比3", "YouTube", "西瓜"], "b站两张": ["B站", "B站4比3"]}

# 配色：字、描边（色块风格里是底色）、强调色
COLORS = {
    "黄黑": ((255, 222, 40), (18, 18, 18), (255, 70, 50)),
    "白黑": ((255, 255, 255), (18, 18, 18), (255, 222, 40)),
    "白红": ((255, 255, 255), (210, 30, 40), (255, 222, 40)),
    "白蓝": ((255, 255, 255), (25, 80, 200), (255, 222, 40)),
    "黑白": ((20, 20, 20), (255, 255, 255), (230, 40, 40)),
    "红白": ((225, 30, 40), (255, 255, 255), (20, 20, 20)),
}
STYLES = ["描边", "色块", "底条", "杂志"]
STYLE_NOTE = {"描边": "粗字加黑边，B站、YouTube 常见", "色块": "每行字底下一块颜色，小红书、知识类常见",
              "底条": "下面一条渐暗，字放在上面，Vlog、电影解说常见", "杂志": "大字靠左、配一条竖线，访谈、测评常见"}
# 没给背景图时的渐变底
GRADS = {"黄黑": ((40, 40, 60), (10, 10, 20)), "白黑": ((60, 70, 90), (15, 18, 28)),
         "白红": ((150, 20, 30), (50, 5, 10)), "白蓝": ((30, 80, 190), (10, 25, 70)),
         "黑白": ((250, 240, 220), (225, 215, 195)), "红白": ((255, 248, 235), (240, 228, 205))}

# 字体：(路径通配, 想要的字重)；Windows 路径前面补 %WINDIR%
FONTS = {
    "hei": [("\\Fonts\\msyhbd.ttc", ""), ("\\Fonts\\simhei.ttf", ""),
            ("/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/PingFang.ttc", "SC Semibold"),
            ("/System/Library/Fonts/Hiragino Sans GB.ttc", "W6"),
            ("/System/Library/Fonts/STHeiti Medium.ttc", "SC Medium"),
            ("/usr/share/fonts/opentype/noto/NotoSansCJK-Black.ttc", "SC"),
            ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", "SC"),
            ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", "SC"),
            ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", "")],
    "song": [("\\Fonts\\STZHONGS.TTF", ""), ("\\Fonts\\simsun.ttc", ""),
             ("/System/Library/Fonts/Supplemental/Songti.ttc", "SC Black"),
             ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Black.ttc", "SC"),
             ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc", "SC")],
    "kai": [("\\Fonts\\simkai.ttf", ""), ("\\Fonts\\STKAITI.TTF", ""),
            ("/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Kaiti.ttc", "SC Black"),
            ("/usr/share/fonts/truetype/arphic/ukai.ttc", "")],
    "yuan": [("\\Fonts\\STXIHEI.TTF", ""), ("/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Yuanti.ttc", "SC Bold"),
             ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", "")],
}
FONT_CN = {"hei": "粗黑体", "song": "粗宋体", "kai": "楷体", "yuan": "圆体"}

VIDEO = (".mp4", ".mov", ".mkv", ".avi", ".flv", ".webm", ".m4v", ".wmv", ".3gp", ".ts")
IMAGE = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".heic", ".tif", ".tiff")
