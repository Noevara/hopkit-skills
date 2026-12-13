"""公司起名·店铺起名：拆名称（地区、字号、行业、组织形式），核对禁用词、需要审批的词、字号写法、谐音、生僻字、多音字、和大品牌撞名；按偏好出候选字号。"""
from __future__ import annotations

import random
import re

import hk_route as hk

PROVINCES = ("北京 天津 上海 重庆 河北 山西 辽宁 吉林 黑龙江 江苏 浙江 安徽 福建 江西 山东 河南 湖北 湖南 广东 海南 四川 贵州 云南 陕西 甘肃 青海 "
             "台湾 内蒙古 广西 西藏 宁夏 新疆 香港 澳门").split()
CITIES = ("石家庄 太原 沈阳 长春 哈尔滨 南京 杭州 合肥 福州 南昌 济南 郑州 武汉 长沙 广州 海口 成都 贵阳 昆明 西安 兰州 西宁 呼和浩特 南宁 拉萨 银川 "
          "乌鲁木齐 深圳 大连 青岛 宁波 厦门 苏州 无锡 常州 南通 徐州 扬州 温州 嘉兴 绍兴 金华 台州 湖州 义乌 东莞 佛山 珠海 中山 惠州 汕头 江门 "
          "泉州 漳州 烟台 潍坊 临沂 淄博 济宁 威海 洛阳 南阳 宜昌 襄阳 株洲 岳阳 常德 绵阳 宜宾 南充 遵义 曲靖 大理 丽江 柳州 桂林 三亚 "
          "保定 唐山 廊坊 邯郸 秦皇岛 大同 包头 鞍山 吉林 芜湖 蚌埠 赣州 九江 宝鸡 咸阳 天水 昆山 江阴 张家港 常熟 慈溪 余姚 晋江").split()
REGION = re.compile(r"^(?:" + "|".join(sorted(set(PROVINCES + CITIES), key=len, reverse=True)) + r")(?:省|市|自治区|特别行政区)?"
                    r"(?:[一-鿿]{1,4}?(?:市|区|县|新区|自治县))?")
REGION_ANY = re.compile(r"^[一-鿿]{2,4}?(?:省|市|区|县|自治区|自治州|自治县|新区)")
FORMS = ("集团有限公司", "股份有限公司", "有限责任公司", "有限公司", "合伙企业（有限合伙）", "合伙企业(有限合伙)", "合伙企业", "个人独资企业",
         "工作室", "经营部", "门市部", "服务部", "店", "馆", "坊", "部", "行", "厂", "中心", "社", "铺", "屋", "吧", "所")
INDUSTRY = sorted(set("""科技 信息技术 网络科技 电子商务 贸易 商贸 国际贸易 进出口 文化传媒 文化传播 文化发展 文化 传媒 影视 广告 设计 品牌管理 品牌策划
餐饮管理 餐饮 食品 酒业 茶业 茶叶 咖啡 烘焙 农业科技 农业 生态农业 咨询 管理咨询 企业管理 商务咨询 财务咨询 信息咨询 教育科技 教育咨询 文化艺术
生物科技 医疗器械 医药 健康管理 健康科技 美容 美容美发 化妆品 建筑工程 建筑装饰 装饰工程 装饰设计 工程 物流 供应链管理 供应链 运输 实业 发展
旅游 旅行社 酒店管理 房地产 物业管理 软件 软件开发 人工智能 智能科技 新能源 新能源科技 环保科技 环境科技 汽车服务 汽车销售 家政服务 人力资源
网络 服饰 服装 鞋业 珠宝 首饰 宠物 宠物用品 母婴用品 日用品 电子 电子科技 机械 机械设备 设备 五金 建材 家居 家具 印刷 包装 体育 体育文化
健身 音乐 摄影 婚庆 会展 展览 投资 投资管理 资产管理 数据科技 数字科技 互联网科技 游戏 动漫 知识产权 法律咨询 翻译 安防 照明 光电
半导体 材料 新材料 化工 能源 电力 通信 通讯 信息 商业管理 供应 零售 批发 便利 超市 花艺 鲜花 水果 生鲜 美甲 烧烤 火锅 面馆 奶茶
金融服务 技术服务 信息服务 科技服务 文化科技 广告传媒 网络技术 计算机 新媒体 直播 电子商务服务""".split()),
                  key=len, reverse=True)
# 名称里不能用或者要国务院批准的
BANNED = (("中国|中华|全国|国家|国际|全球|世界|环球|亚洲|亚太", "✘", "「中国、中华、全国、国家、国际」等字样要国务院批准，普通公司不能用；放在字号中间也不行"),
          ("党|政府|人大|政协|公安|法院|检察|部队|军队|解放军|武警|国务院|中央|纪委|海关|税务局|工商局|市场监管|共青团|妇联|工会|红十字", "✘",
           "不能用党政军机关、群团组织的名称"),
          ("联合国|欧盟|北约|世贸|WTO|美国|日本|英国|法国|德国|韩国|俄罗斯|意大利|澳大利亚|加拿大|新加坡|瑞士|泰国|越南|迪拜", "✘",
           "不能用外国国家（地区）名称、国际组织名称"),
          ("第一|最|顶级|顶尖|极品|首席|一流|王牌|冠军|No1|NO1|TOP", "✘", "绝对化、可能让人误解的用词不能用"),
          ("佛|道观|清真|伊斯兰|基督|天主|圣经|喇嘛|菩萨|观音|如来|真主", "提醒", "带宗教色彩的字词容易被驳回"),
          ("赌|博彩|色情|情色|毒品|鸦片|大麻|嫖|淫|黑社会|帮派|鬼|魔", "✘", "违背公序良俗的字词不能用"))
NEED_PERMIT = (("银行|证券|保险|基金|期货|信托|金融|理财|支付|小额贷款|小贷|典当|担保|融资租赁|保理|征信|财富管理|资产管理|投资管理|股权投资|私募|交易所", "金融类字样要金融监管部门批准，普通公司一般用不了"),
               ("医院|诊所|医疗|门诊|卫生院|药房|药店|医药", "医疗、药品类要先取得卫生健康、药监部门许可"),
               ("学校|学院|大学|中学|小学|幼儿园|培训|教育", "办学、校外培训要教育部门审批；只做教育软件、咨询的写「教育科技」「教育咨询」，经营范围别写培训"),
               ("集团", "用「集团」要有子公司、达到企业集团的条件"),
               ("律师|会计师|税务师|评估|审计", "律师、会计师事务所等有专门的设立规定"),
               ("人力资源|职业介绍|劳务派遣", "劳务派遣要许可证，人力资源服务要备案"),
               ("食品|餐饮|酒业|茶业", "经营时要办食品经营许可（起名本身不用审批）"))
FAMOUS = ("华为 阿里 阿里巴巴 腾讯 百度 京东 美团 小米 字节 抖音 快手 拼多多 淘宝 天猫 支付宝 微信 网易 新浪 搜狐 携程 滴滴 比亚迪 格力 美的 海尔 "
          "联想 中兴 大疆 蔚来 理想 小鹏 茅台 五粮液 伊利 蒙牛 农夫山泉 娃哈哈 康师傅 统一 海底捞 喜茶 奈雪 蜜雪冰城 瑞幸 星巴克 麦当劳 肯德基 "
          "必胜客 安踏 李宁 特步 波司登 苹果 三星 索尼 耐克 阿迪达斯 优衣库 宜家 迪士尼 可口可乐 百事 雀巢 链家 贝壳 万科 恒大 碧桂园 顺丰 "
          "中通 圆通 申通 韵达 新东方 好未来 学而思 猿辅导 作业帮 同仁堂 云南白药 片仔癀 老干妈 三只松鼠 良品铺子 百草味 周黑鸭 绝味 "
          "名创优品 泡泡玛特 完美日记 花西子 元气森林 钟薛高 茶颜悦色 霸王茶姬 古茗 沪上阿姨 益禾堂 书亦烧仙草 正新鸡排 华莱士 老乡鸡 "
          "西贝 外婆家 太二 九毛九 巴奴 呷哺呷哺 小龙坎 大龙燚 胖东来 永辉 盒马 叮咚 美的 方太 老板 九阳 苏泊尔").split()
BAD_PY = {"dao bi": "倒闭", "po chan": "破产", "kui ben": "亏本", "kui sun": "亏损", "pei qian": "赔钱", "shi bai": "失败", "si wang": "死亡",
          "bai chi": "白痴", "sha gua": "傻瓜", "ben dan": "笨蛋", "wang ba": "王八", "hu tu": "糊涂", "mei qian": "没钱", "pin qiong": "贫穷",
          "fei wu": "废物", "zhu tou": "猪头", "gou shi": "狗屎", "sha bi": "傻×", "dan teng": "蛋疼", "you du": "有毒", "pi gu": "屁股",
          "shi ti": "尸体", "bi ti": "鼻涕", "wu gui": "乌龟", "bao zha": "爆炸", "qian zhai": "欠债", "pao lu": "跑路", "huang le": "黄了",
          "guan men": "关门", "zou ren": "走人", "bao lei": "暴雷", "bei ju": "悲剧", "tong ku": "痛苦", "bing du": "病毒",
          "ku zi": "裤子", "si le": "死了", "wu neng": "无能", "zao gao": "糟糕", "pian zi": "骗子", "pian ju": "骗局", "shang dang": "上当",
          "ku qi": "哭泣", "shu le": "输了", "shu qian": "输钱", "die jia": "跌价", "ya huo": "压货", "dao mei": "倒霉",
          "gui": "鬼", "si": "死", "bi": "闭", "kui": "亏", "pei": "赔", "shu": "输", "dao": "倒"}
BAD_SINGLE = set("死亡亏赔输倒闭败穷欠衰霉丧病毒鬼骗跌")
# 字号里少用的读音：单字谐音不吉利（不和字形相同的另算）
POLY = set("乐行朝长重会和盛参传调还降便差冲曾单解召柏藏都觉奇省识数率相兴种弹载量那华区查盖朴莎蔓泊好少中为正骑将几禅员秘仇繁宿厦供折尽露薄晟乾荷舍缘曲")
POOL = {
    "通用": "创:开创 新:新意 智:智慧 达:通达 联:联结 拓:开拓 博:广博 远:长远 恒:长久 信:诚信 誉:声誉 泰:安泰 嘉:美好 源:源头 鼎:鼎立 卓:卓越 "
           "睿:睿智 启:开启 瑞:吉祥 宏:宏大 越:超越 朗:明朗 澜:波澜 禾:禾苗 森:森林 川:山川 青:青春 本:本真 初:初心 知:知识 方:方正 舟:舟船 "
           "屿:小岛 予:给予 优:优秀 云:云端 星:星辰 光:光明 明:光明 若:如若 汇:汇聚 立:自立 正:端正 合:合作 拾:拾起 观:观察 一:专一 "
           "简:简单 致:极致 尚:崇尚 原:本原 峰:高峰 帆:风帆 航:远航 途:旅途 程:前程 衡:平衡 和:和气 安:平安 宁:安宁",
    "科技": "智:智能 数:数据 云:云端 链:链接 芯:芯片 擎:引擎 极:极致 维:维度 码:代码 析:分析 算:计算 联:互联 讯:资讯 矩:矩阵 "
           "量:量子 光:光速 元:元素 象:象限 格:格物 微:微小 迅:迅速 锐:锐利 弈:博弈 衍:衍生 构:构建 引:引领 速:速度 峰:高峰 "
           "启:启动 深:深度 极:极客 跃:跃迁 维:维度 灵:灵活 思:思考",
    "餐饮": "味:滋味 香:香气 鲜:新鲜 厨:厨房 灶:灶台 食:美食 甜:甜蜜 满:满足 喜:欢喜 福:福气 记:老字号 家:家常 院:小院 "
           "坊:作坊 堂:厅堂 巷:巷子 炊:炊烟 饕:饕餮 禾:禾苗 麦:麦子 米:稻米 茶:茶 酿:酿造 烟:烟火 野:山野 塘:池塘 "
           "嗨:热闹 乐:快乐 饱:吃饱 暖:温暖 鲸:大 渔:渔家 椒:花椒 糖:糖",
    "文创": "墨:墨 境:意境 拾:拾得 隅:一隅 物:器物 白:留白 朴:质朴 素:素净 拙:拙朴 野:山野 屿:小岛 半:一半 间:之间 "
           "未:未来 见:遇见 觅:寻觅 栖:栖息 叙:叙事 绘:绘画 声:声音 影:光影 纸:纸 木:木 森:森林 苔:青苔 竹:竹 "
           "简:简单 闲:悠闲 漫:浪漫 遇:相遇 予:给予 喃:呢喃 岚:山岚 汐:潮汐",
    "美业": "颜:容颜 美:美丽 悦:愉悦 姿:姿态 妍:美好 雅:优雅 黛:黛眉 丽:美丽 兰:兰花 茉:茉莉 蔷:蔷薇 樱:樱花 柔:温柔 "
           "肌:肌肤 皙:白皙 润:滋润 芙:芙蓉 蕾:花蕾 凝:凝脂 瑶:美玉 婷:婷婷 薇:蔷薇 卉:花卉 芊:草木 绮:绮丽 澈:清澈 "
           "莹:晶莹 曼:曼妙 娇:娇美",
    "教育": "启:启蒙 学:学习 思:思考 育:培育 博:广博 知:知识 才:才能 智:智慧 优:优秀 慧:聪慧 书:书本 桃:桃李 李:桃李 "
           "明:明理 晓:知晓 蒙:启蒙 培:培养 杏:杏坛 墨:笔墨 卷:书卷 言:言语 行:践行 格:格物 致:致知 立:立人 达:通达 "
           "知:知行 新:日新 远:志远 航:远航 芽:萌芽 苗:禾苗 星:星光",
    "商贸": "通:流通 达:通达 恒:长久 信:诚信 汇:汇聚 联:联合 盛:兴盛 隆:兴隆 昌:昌盛 丰:丰收 泰:安泰 合:合作 富:富足 "
           "金:金 鑫:兴盛 源:源头 广:广阔 益:利益 祥:吉祥 顺:顺利 发:发展 荣:繁荣 茂:繁茂 嘉:美好 华:繁华 诚:诚信 "
           "运:运转 驰:奔驰 路:道路 港:港口 通:畅通 汇:汇通",
}
STYLE_OF = (("科技", r"科技|信息|网络|软件|数据|智能|数字|电子|互联网|人工智能|半导体|通信|光电"),
            ("餐饮", r"餐饮|食品|酒|茶|咖啡|烘焙|火锅|烧烤|面馆|奶茶|小吃|饭|厨|生鲜|水果"),
            ("文创", r"文化|传媒|设计|广告|影视|摄影|艺术|动漫|音乐|会展|花艺|鲜花|工作室|品牌"),
            ("美业", r"美容|美发|化妆|美甲|美业|皮肤|养生|健康|服饰|服装|珠宝|首饰"),
            ("教育", r"教育|学|培训|书|咨询|知识"),
            ("商贸", r"贸易|商贸|进出口|实业|物流|供应链|建材|五金|机械|设备|批发|零售|超市|投资|发展"))


def pinyin1(c):
    from pypinyin import Style, pinyin
    return pinyin(c, style=Style.TONE3, neutral_tone_with_five=True)[0][0]


def py(s):
    return [pinyin1(c) for c in s]


def bare(p):
    return re.sub(r"\d", "", p)


def tone(p):
    m = re.search(r"\d", p)
    return int(m[0]) if m else 5


def mark(p):
    from pypinyin.contrib.tone_convert import to_tone
    return to_tone(p)


def gb_level(c):
    try:
        c.encode("gb2312")
        return 0
    except UnicodeEncodeError:
        pass
    try:
        c.encode("gbk")
        return 1
    except UnicodeEncodeError:
        return 2


def split(name, industry=None, region=None):
    """拆成 (地区, 字号, 行业, 组织形式)"""
    s = re.sub(r"\s", "", name)
    form = next((f for f in FORMS if s.endswith(f)), "")
    s = s[: len(s) - len(form)] if form else s
    reg = ""
    m = re.search(r"[（(]([一-鿿]{2,8})[)）]", s)
    if m and (REGION.match(m[1]) or REGION_ANY.match(m[1])):
        reg = m[1]
        s = s[:m.start()] + s[m.end():]
    elif region and s.startswith(region):
        reg, s = region, s[len(region):]
    else:
        m = REGION.match(s) or REGION_ANY.match(s)
        if m and len(s) - m.end() >= 2:
            reg, s = m[0], s[m.end():]
    ind = ""
    if industry and industry in s:
        i = s.rfind(industry)
        ind, s = s[i:], s[:i]
    else:
        for w in INDUSTRY:
            i = s.find(w, 1)
            if i >= 1 and i + len(w) == len(s):
                ind, s = w, s[:i]
                break
        else:
            for w in INDUSTRY:
                i = s.find(w, 2)
                if i >= 2:
                    ind, s = s[i:], s[:i]
                    break
    return reg, s, ind, form


def homophones(word):
    p = [bare(x) for x in py(word)]
    out = []
    covered = set()
    for n in (3, 2):
        for i in range(len(p) - n + 1):
            k = " ".join(p[i:i + n])
            if k in BAD_PY and not covered & set(range(i, i + n)):
                if word[i:i + n] != BAD_PY[k]:
                    out.append((word[i:i + n], BAD_PY[k]))
                covered |= set(range(i, i + n))
    for i, (c, b) in enumerate(zip(word, p)):
        if i in covered or c in BAD_SINGLE:
            continue
        if b in ("si", "kui", "pei", "shu", "dao", "bi") and c not in "思斯司丝四寺嗣似食书舒树数叔殊淑道到导岛稻蹈必毕碧璧笔比彼币弊壁佩沛培配":
            out.append((c, BAD_PY[b]))
    return out


def check(name, industry=None, region=None, shop=False):
    """返回 (拆分, [(级别, 说明)])"""
    reg, word, ind, form = split(name, industry, region)
    out = []
    full = re.sub(r"\s", "", name)
    if re.search(r"[A-Za-z0-9０-９Ａ-Ｚａ-ｚ]", full):
        out.append(("✘" if not shop else "提醒", "名称里有字母或数字", "营业执照上的名称只能用规范汉字；英文名可以另做商标、品牌名"))
    if re.search(r"[^一-鿿（）()]", re.sub(r"[A-Za-z0-9]", "", full)):
        out.append(("提醒", "名称里有符号", "除了括号，名称里一般不能有符号、空格"))
    for c in word:
        lv = gb_level(c)
        if lv == 2:
            out.append(("✘", f"「{c}」是生僻字", "登记系统可能打不出来，别人也不会念"))
        elif lv == 1:
            out.append(("提醒", f"「{c}」不常用（可能是繁体）", "名称用简体规范汉字；别人不认识、不会打的字不利于传播"))
    for i, (pat, lv, tip) in enumerate(BANNED):
        m = re.search(pat, full)
        if m:
            if i == 0 and m[0] in ind and m[0] not in reg + word:
                out.append(("提醒", f"行业里有「{m[0]}」", "「国际贸易」这类做行业用语一般可以，但要和经营范围对得上，登记时以系统提示为准"))
            else:
                out.append((lv, f"有「{m[0]}」", tip))
    for pat, tip in NEED_PERMIT:
        m = re.search(pat, full)
        if m:
            out.append(("提醒", f"有「{m[0]}」", tip))
    if not shop:
        if not form:
            out.append(("提醒", "没写组织形式", "公司名称最后写「有限公司」「有限责任公司」或「股份有限公司」"))
        if not reg:
            out.append(("提醒", "没写地区", "一般写成「上海××科技有限公司」或「××（上海）科技有限公司」；不带地区的名称要满足特定条件"))
        if not ind:
            out.append(("提醒", "看不出行业", "字号后面写行业，比如「信息技术」「文化传媒」「餐饮管理」，要和主营业务对得上"))
    if not word:
        out.append(("✘", "没有字号", "地区和行业中间要有两个字以上的字号"))
    else:
        if len(word) < 2:
            out.append(("✘", f"字号「{word}」只有一个字", "字号要两个字以上"))
        elif len(word) > 6:
            out.append(("提醒", f"字号「{word}」有 {len(word)} 个字", "字号二到四个字最好记；可能把行业也算进来了，用 --industry 告诉我行业"))
        if REGION.fullmatch(word) or word in PROVINCES or word in CITIES:
            out.append(("✘", f"字号「{word}」是地名", "县级以上行政区划名称不能做字号"))
        if word in INDUSTRY:
            out.append(("✘", f"字号「{word}」是行业用语", "字号不能用行业词，换一个"))
        hit = [f for f in FAMOUS if f in word or (len(word) >= 2 and word in f and len(word) >= len(f) - 1)]
        if hit:
            out.append(("✘", f"字号和知名品牌「{'、'.join(hit[:3])}」撞了", "容易被认为傍名牌，名称不予登记，还可能侵犯商标权"))
        for w, bad in homophones(word):
            out.append(("提醒", f"「{w}」念起来像「{bad}」", "做生意图个吉利，换个字"))
        bad1 = [c for c in dict.fromkeys(word) if c in BAD_SINGLE]
        if bad1:
            out.append(("提醒", f"字号里有「{'、'.join(bad1)}」", "寓意不好，做生意图个吉利，换个字"))
        if len(word) >= 3 and len(set(word)) == 1:
            out.append(("提醒", "字号是同一个字重复", "「鑫鑫鑫」这类叠字很多人用过，容易重名，也不好做商标"))
        poly = [c for c in word if c in POLY]
        if poly:
            out.append(("提醒", f"有多音字：{'、'.join(poly)}", "别人可能念错，自己定一个念法，宣传时带上拼音"))
        p = py(word)
        if len(p) >= 2 and len({bare(x) for x in p}) == 1 and len(set(word)) > 1:
            out.append(("提醒", "几个字同音", "念起来分不清"))
        if len(p) >= 2 and all(tone(x) == 3 for x in p):
            out.append(("提醒", "几个字都是三声", "连读会变调，念起来别扭"))
        if len(p) == 2 and tone(p[0]) == tone(p[1]) and tone(p[0]) == 4:
            out.append(("提醒", "两个字都是四声", "念起来比较硬，最后一个字换成一声、二声更响亮"))
    return (reg, word, ind, form), out


def style_of(industry):
    for k, pat in STYLE_OF:
        if re.search(pat, industry or ""):
            return k
    return "通用"


def pool(style):
    d = {}
    for part in (POOL[style] + " " + POOL["通用"]).split():
        c, _, m = part.partition(":")
        d.setdefault(c, m)
    return d


def score(word, like):
    p = py(word)
    s = 0
    if tone(p[-1]) in (1, 2):
        s += 2
    if len({tone(x) for x in p}) > 1:
        s += 1
    if any(c in like for c in word):
        s += 3
    return s


def pick(industry="", like="", avoid="", style=None, n=20, seed=None, three=False, region=None, shop=False):
    style = style or style_of(industry)
    d = pool(style)
    chars = list(d)
    likes = [c for c in like if re.match(r"[一-鿿]", c)]
    for c in likes:
        d.setdefault(c, "你指定的字")
    rng = random.Random(seed)
    cand = {}
    base = likes + chars
    tries = 0
    while len(cand) < n * 8 and tries < 20000:
        tries += 1
        a = rng.choice(likes) if likes and rng.random() < 0.5 else rng.choice(chars)
        b = rng.choice(chars)
        w = a + b if rng.random() < 0.6 else b + a
        if three and rng.random() < 0.4:
            w += rng.choice(base)
        if len(set(w)) < len(w) or any(c in avoid for c in w):
            continue
        cand[w] = 1
    rows = []
    for w in cand:
        _, issues = check((region or "") + w + (industry or "科技") + ("" if shop else "有限公司"), industry or "科技", region, shop)
        if any(x[0] == "✘" for x in issues):
            continue
        issues = [x for x in issues if not x[1].startswith("没写地区") and
                  not (x[1].startswith("有「") and not any(c in w for c in re.findall(r"「(.+?)」", x[1])[0]))]
        rows.append((score(w, likes) - len(issues) * 2 + rng.random(), w, issues))
    rows.sort(key=lambda x: -x[0])
    out = []
    for _, w, issues in rows[:n]:
        out.append({"word": w, "py": " ".join(mark(x) for x in py(w)), "mean": "、".join(f"{c}（{d.get(c, '')}）" for c in w),
                    "issues": issues})
    return out, style


def full_names(word, region, industry, form):
    ind = industry or "科技"
    if not region:
        return [word + ind + form]
    return [region + word + ind + form, f"{word}（{region}）{ind}{form}"]
