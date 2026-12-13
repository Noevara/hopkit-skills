"""诗词规则：近体诗格律谱、中华新韵十四韵、旧读入声字、多音字、诗笺纸样、字体。"""

# 普通话读平声、旧时是入声的常用字（按平水韵算仄）
RU = set("一七八十出发白福国节竹学德敌直识石实食习席读族足毒独达答杂合盒集急级极及吉即积击激活舌折哲接杰洁结截觉决绝"
         "菊局橘屋烛逐叔熟淑俗薄博伯泊驳脱托说缺阔泼拔罚乏夹甲压鸭押插察滴笛锡惜息熄昔析夕吸悉膝媳袭峡狭侠匣辖协胁"
         "鹤阁格隔革割鸽则责泽择宅得额职织执值植殖侄汁失湿拾蚀黑忽喝哭秃突出督卓啄捉桌琢浊酌着勺杓福幅蝠服伏拂佛"
         "扑仆朴瀑叠蝶碟跌牒谍贴帖铁切别憋鳖撇灭杀刷擦搭塌塔拉八扒剥钵拨泼摸跋魄迫约曰月阅越悦粤乐药岳跃")
# 平仄两读的常见多音字
POLY = set("看过思听望教重长为行相应数中将胜更量兴乐好少种调降转传处当分和正盛差朝难便王骑令占担任禁论""思看醒听过教望忘任禁")

# 中华新韵十四韵（按普通话韵母）
GROUPS = {
    "a": "一麻", "ia": "一麻", "ua": "一麻",
    "o": "二波", "uo": "二波", "e": "二波",
    "ie": "三皆", "ve": "三皆",
    "ai": "四开", "uai": "四开",
    "ei": "五微", "uei": "五微",
    "ao": "六豪", "iao": "六豪",
    "ou": "七尤", "iou": "七尤",
    "an": "八寒", "ian": "八寒", "uan": "八寒", "van": "八寒",
    "en": "九文", "in": "九文", "uen": "九文", "vn": "九文",
    "ang": "十唐", "iang": "十唐", "uang": "十唐",
    "eng": "十一庚", "ing": "十一庚", "ong": "十一庚", "iong": "十一庚", "ueng": "十一庚",
    "i": "十二齐", "v": "十二齐", "er": "十二齐",
    "-i": "十三支",
    "u": "十四姑",
}
GROUP_FINALS = {}
for _f, _g in GROUPS.items():
    GROUP_FINALS.setdefault(_g, []).append(_f.replace("v", "ü"))
# 邻韵：宽一点可以通押
NEAR = [{"九文", "十一庚"}, {"十二齐", "十三支"}, {"二波", "三皆"}]

# 近体诗四种基本句式（五言）
A, B, C, D = "仄仄平平仄", "平平仄仄平", "平平平仄仄", "仄仄仄平平"
FORMS = {"五绝": (5, 4), "七绝": (7, 4), "五律": (5, 8), "七律": (7, 8)}

# 押韵、作诗时常用的字（rhyme 命令从这里挑同韵的平声字）
POOL = (
    "些街鞋谐阶皆嗟爷耶邪靴学节结洁蝶协绝别爹茄"
    "婆梭磨摩说多佗"
    "芽遐赊佳"
    "天年前边烟山间闲还关寒鞍安残船帆川泉田连仙眠圆园言缘颜妍蝉弦莲鲜怜千迁全传弯湾峦澜兰栏丹单欢宽看潺"
    "人春新身真尘心深音林今金琴襟吟阴寻沉云魂门村孙樽痕根恩昏温纷分芬君群勤巾邻亲辛宾频滨晨陈臣神"
    "风中东空红同通功宫鸿虹浓重容松峰钟踪逢龙浓穷丛葱笼胸雄融蓬翁童瞳朦工"
    "情明清晴声生城程星行轻平庭亭灯更庚耕名鸣惊兵京英莺萍屏琼经营迎赢倾盈晶凝铃零龄宁听青"
    "光长香乡阳霜江窗凉忙肠芳方黄堂扬航望苍茫狂王疆章常裳妆廊杨墙塘桑翔量"
    "花家霞涯华沙茶斜麻纱鸦芽夸瓜蛙"
    "多歌河何波过和荷罗萝坡蓑娥鹅窝戈"
    "来开台才哉怀栽苔埃徊排白腮哀"
    "飞归微晖衣依稀违辉扉肥非菲薇围回枝追随垂吹谁眉悲辉微"
    "高涛桃遥桥瑶潮朝招宵消萧箫飘摇娇骄劳毛袍刀豪"
    "秋流楼舟愁游头留由柔收休州悠鸥求丘幽修忧"
    "时诗知思丝枝迟期旗姿池词辞痴之兹奇宜仪离篱溪西低堤啼题蹄齐梯栖鸡衣稀"
    "湖图途壶孤无殊珠如初书居余渔鱼徐舒疏虚枯庐苏吴芦蒲呼姑朱"
    "雪月夜色里水雨晓柳鸟草影意景远岭路去处语树绿老好"
)

# 诗笺纸样：底色、字色、格线色、藏头字颜色
PAPERS = {
    "宣纸": {"bg": (243, 235, 214), "ink": (30, 28, 26), "line": None, "head": (168, 32, 26), "grain": 10},
    "朱丝栏": {"bg": (245, 238, 220), "ink": (30, 28, 26), "line": (190, 70, 55), "head": (168, 32, 26), "grain": 8},
    "乌丝栏": {"bg": (244, 239, 226), "ink": (25, 25, 25), "line": (60, 60, 60), "head": (168, 32, 26), "grain": 8},
    "薛涛笺": {"bg": (226, 176, 158), "ink": (40, 24, 20), "line": None, "head": (120, 10, 10), "grain": 9},
    "洒金红": {"bg": (176, 30, 32), "ink": (24, 14, 10), "line": None, "head": (250, 214, 120), "grain": 6, "gold": True},
    "素白": {"bg": (252, 252, 250), "ink": (20, 20, 20), "line": None, "head": (190, 30, 30), "grain": 0},
}
SIZES = {"竖": (1200, 1600), "方": (1500, 1500), "横": (1800, 1200), "手机": (1080, 1920)}

FONTS = {
    "kai": ["\\Fonts\\simkai.ttf", "\\Fonts\\STKAITI.TTF",
            "/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Kaiti.ttc",
            "/Library/Fonts/Kaiti.ttc", "/usr/share/fonts/truetype/arphic/ukai.ttc"],
    "xing": ["\\Fonts\\STXINGKA.TTF", "/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Xingkai.ttc"],
    "li": ["\\Fonts\\SIMLI.TTF", "\\Fonts\\STLITI.TTF",
           "/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Libian.ttc"],
    "wei": ["\\Fonts\\STXINWEI.TTF", "/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/WeibeiSC-Bold.otf"],
    "song": ["\\Fonts\\simsun.ttc", "\\Fonts\\STSONG.TTF", "/System/Library/Fonts/Supplemental/Songti.ttc",
             "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", "/usr/share/fonts/noto-cjk/NotoSerifCJK-Regular.ttc"],
    "hei": ["\\Fonts\\msyh.ttc", "\\Fonts\\simhei.ttf", "/System/Library/Fonts/STHeiti Light.ttc",
            "/System/Library/Fonts/PingFang.ttc", "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"],
}
FONT_CN = {"kai": "楷体", "xing": "行楷", "li": "隶书", "wei": "魏碑", "song": "宋体", "hei": "黑体"}
