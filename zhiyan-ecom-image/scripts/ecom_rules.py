"""电商图的平台规格、字体、配色、违禁词。规格按各平台常见要求整理，上传前以商家后台当时的说明为准。"""
import re

# 平台：主图尺寸（第一个是 1:1）、白底图尺寸、最小边长、大小上限（KB）
PLATFORMS = {
    "淘宝": {"alias": ("淘宝", "天猫", "淘宝天猫", "tb", "taobao", "tmall"), "main": [(800, 800), (750, 1000)],
             "white": (800, 800), "min": 700, "kb": 3000,
             "note": "主图 1:1、700×700 以上才能放大看细节，3:4 主图选填；白底图纯白底、不带字和标志，用在搜索和推荐位"},
    "拼多多": {"alias": ("拼多多", "pdd", "多多"), "main": [(800, 800)], "white": (800, 800), "min": 480, "kb": 1000,
               "note": "轮播图 1:1、480×480 以上，1 MB 以内比较稳；第一张最影响点击"},
    "京东": {"alias": ("京东", "jd"), "main": [(800, 800)], "white": (800, 800), "min": 800, "kb": 1000,
             "note": "主图 800×800 以上，1 MB 以内比较稳；不少类目第一张要白底图"},
    "抖店": {"alias": ("抖店", "抖音", "抖音小店", "抖音电商", "dy"), "main": [(800, 800), (750, 1000)],
             "white": (800, 800), "min": 600, "kb": 3000,
             "note": "主图 1:1、600×600 以上，可以再传 3:4 主图；白底图用在商城和搜索"},
}
WHITE_RULE = "白底图：背景纯白（RGB 255,255,255）、商品居中占画面七八成、不带文字、标志、水印、边框、拼图"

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
}
FONT_CN = {"hei": "粗黑体", "yuan": "圆体"}
FONT_ALIAS = {"黑体": "hei", "粗黑": "hei", "粗黑体": "hei", "圆体": "yuan", "圆": "yuan", "可爱": "yuan"}

# 主图的强调色
ACCENTS = {"红": (226, 35, 26), "橙": (255, 102, 0), "黄": (255, 190, 0), "绿": (22, 160, 90), "蓝": (24, 110, 230),
           "紫": (128, 70, 200), "粉": (240, 80, 140), "黑": (30, 30, 30), "金": (190, 150, 70)}
STYLES = {"浅色": "浅色底，跟商品颜色搭（默认）", "白": "白底加卖点，干净", "渐变": "上深下浅的渐变底",
          "色块": "白底，下面一条强调色带放卖点和价格"}

# 广告法：绝对化用语
EXTREME = (r"(全网|全国|全球|行业|业内|史上|销量|全平台|同类)(第一|最)",
           r"最(好|佳|强|优|全|权威|专业|有效|便宜|低价|低|先进|划算|好用|好吃|好看|实惠|舒服|耐用|安全)(?![^，。！？\n]{0,4}(之一|的时候))",
           r"(唯一|顶级|极致|国家级|万能|绝无仅有|史无前例|顶配)",
           r"100\s*[%％]\s*(有效|成功|保证|纯|天然|无添加)",
           r"首个|首家|独家|王牌|领先|NO\.?\s?1\b|TOP\s?1\b|第一品牌|全网最低|史上最低|零风险|无副作用|假一赔万|驰名商标|质量免检|特供|专供")
MEDICAL = re.compile(r"治疗|治愈|根治|药到病除|疗效|抗癌|防癌|降血压|降血糖|降血脂|降三高|替代药物|处方|医用级|医美级|药妆|消炎|杀菌率|"
                     r"提高免疫力|增强免疫力|减肥|燃脂|排毒|丰胸|生发|防脱|祛斑|美白|祛痘|助眠|壮阳|补肾")
DIVERT = re.compile(r"微信|vx|VX|wx|WX|加我|私我|二维码|线下交易|私下交易|拍下改价")
FAKE = re.compile(r"(最后|仅剩|只剩)\s*\d+\s*(单|件|份|个)|错过(再)?等一年|亏本|跳楼价|今天(不买|错过)|过了今天|"
                  r"销量(破|超)\s*\d+\s*万|万人(好评|回购)|好评率\s*\d+")
COPY = re.compile(r"(明星|网红|大牌|专柜|奢侈品)(同款|平替|代工)|原单|尾单|高仿|复刻")

IMAGE = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff")
