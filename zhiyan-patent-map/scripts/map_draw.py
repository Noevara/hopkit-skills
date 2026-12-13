"""专利地图的表格和图：Excel（带图表）、md、PNG 总览、摘要。
创作台（studio/app/research/skills/map_draw.py）和技能共用这一份，两边要一模一样（有测试比对）。"""

from __future__ import annotations

import os
from datetime import date

SECTIONS = {"A": "生活必需（农业、食品、医疗、日用）", "B": "作业、运输", "C": "化学、冶金", "D": "纺织、造纸",
            "E": "建筑、采矿", "F": "机械、照明、加热、武器", "G": "物理（测量、计算、光学等）", "H": "电学"}

# IPC 小类的大致内容（概括说法，不是官方标题）
IPC = {
    "A01B": "整地、耕作农具", "A01C": "种植、播种、施肥", "A01D": "收获", "A01G": "园艺、林业、栽培",
    "A01K": "畜牧、养殖、渔业", "A01N": "农药、杀虫剂、植物生长调节", "A01P": "农药的生物活性",
    "A21D": "焙烤食品", "A23C": "乳制品", "A23F": "咖啡、茶", "A23G": "可可、糖果、冰淇淋", "A23K": "饲料",
    "A23L": "一般食品及其处理", "A24F": "吸烟用品（含电子烟）", "A41D": "服装", "A43B": "鞋", "A45C": "包、箱",
    "A45D": "美发、美甲用具", "A46B": "刷子", "A47B": "桌、柜等家具", "A47C": "椅、床", "A47G": "家庭用具",
    "A47J": "厨房用具、烹饪设备", "A47L": "家用清洁", "A61B": "诊断、手术、识别", "A61C": "牙科",
    "A61F": "植入物、敷料、假体、护理", "A61G": "病床、轮椅等护理设备", "A61H": "理疗、按摩",
    "A61J": "药品容器、服药器具", "A61K": "医用、牙科用、化妆用配制品", "A61L": "消毒、医用材料",
    "A61M": "输液、注射、给药器械", "A61N": "电疗、放射治疗、超声治疗", "A61P": "药物的治疗活性",
    "A61Q": "化妆品用途", "A62B": "救生、呼吸防护", "A62C": "消防、灭火", "A62D": "化学灭火剂、有害物质处理",
    "A63B": "体育器械、健身", "A63F": "游戏、电子游戏", "A63H": "玩具",
    "B01D": "分离（过滤、蒸馏、吸附等）", "B01F": "混合、搅拌", "B01J": "化学或物理工艺（催化剂等）",
    "B02C": "粉碎、研磨", "B03C": "磁选、静电分离", "B04B": "离心机", "B05B": "喷雾、喷嘴", "B05C": "涂布装置",
    "B05D": "涂布方法", "B07B": "筛分", "B08B": "清洁（一般）", "B09B": "固体废物处理", "B21D": "板材冲压、成形",
    "B22D": "铸造", "B22F": "金属粉末、金属增材制造", "B23K": "焊接、切割", "B23P": "金属加工（组合工艺）",
    "B23Q": "机床附件", "B24B": "磨削、抛光", "B25B": "夹持工具", "B25J": "机械手、机器人", "B26D": "切割",
    "B28B": "陶瓷、混凝土成型", "B29C": "塑料成型加工", "B32B": "层状制品（复合膜、层压材料）",
    "B33Y": "增材制造（3D 打印）", "B41J": "打印机", "B60H": "车辆空调、加热", "B60K": "车辆动力装置、仪表布置",
    "B60L": "电动车辆动力、充电", "B60R": "车辆电路、安全装置", "B60S": "车辆维护、清洗",
    "B60W": "车辆各部件的联合控制（含自动驾驶）", "B61L": "铁路信号、控制", "B62D": "汽车车身、转向",
    "B62J": "自行车附件", "B62K": "自行车、摩托车", "B63B": "船舶", "B64C": "飞机、直升机", "B64D": "航空器设备",
    "B64F": "机场、航空器地面设备", "B64G": "航天", "B64U": "无人机", "B65B": "包装", "B65D": "容器、包装件",
    "B65G": "输送、仓储", "B65H": "卷材、线材处理", "B66C": "起重机", "B66F": "升降", "B81B": "微机电结构",
    "B82Y": "纳米技术",
    "C01B": "非金属元素及其化合物（碳、硅、磷等）", "C01D": "碱金属化合物（锂、钠、钾等）",
    "C01F": "镁、铝、稀土等的化合物", "C01G": "含铁、钴、镍等金属的化合物", "C02F": "水处理、污水处理",
    "C03C": "玻璃成分", "C04B": "水泥、混凝土、陶瓷", "C05G": "肥料混合物", "C07C": "无环和碳环有机化合物",
    "C07D": "杂环化合物", "C07F": "含其他元素的有机化合物", "C07H": "糖类、核苷", "C07K": "肽、蛋白质",
    "C08F": "加聚高分子", "C08G": "缩聚高分子", "C08J": "高分子加工、成膜", "C08K": "高分子的添加剂",
    "C08L": "高分子组合物", "C09B": "染料", "C09C": "颜料、填料处理", "C09D": "涂料、油墨", "C09J": "胶黏剂",
    "C09K": "特殊用途材料（阻燃、发光、液晶等）", "C10G": "石油加工", "C10L": "燃料", "C10M": "润滑剂",
    "C12M": "发酵、微生物设备", "C12N": "微生物、酶、基因工程", "C12P": "发酵法制备化合物",
    "C12Q": "涉及酶或微生物的检测（含核酸检测）", "C21D": "钢铁热处理", "C22B": "金属冶炼、回收", "C22C": "合金",
    "C23C": "镀膜、表面处理", "C25B": "电解制备（含电解水制氢）", "C25D": "电镀", "C30B": "单晶生长",
    "D01F": "化学纤维", "D04H": "非织造布", "D06M": "纤维处理", "D21H": "纸浆组合物、造纸",
    "E01B": "铁轨", "E01C": "道路", "E01D": "桥梁", "E02D": "地基、基础", "E03C": "给排水设施", "E04B": "建筑结构",
    "E04F": "建筑装修", "E04G": "脚手架、施工", "E04H": "特殊用途建筑", "E05B": "锁", "E05F": "门窗开关装置",
    "E06B": "门窗", "E21B": "钻井、油气开采", "E21D": "隧道、矿井",
    "F01D": "涡轮等发动机", "F01K": "蒸汽动力装置", "F01N": "发动机排气处理", "F02B": "内燃机", "F02C": "燃气轮机",
    "F02M": "发动机燃料供给", "F03D": "风力发电机", "F04B": "容积式泵", "F04D": "非容积式泵、风机",
    "F15B": "液压、气动系统", "F16B": "紧固件", "F16C": "轴、轴承", "F16H": "传动装置", "F16K": "阀门",
    "F16L": "管道、管接头", "F16M": "支架", "F17C": "储气容器", "F21S": "照明灯具", "F21V": "照明装置零部件",
    "F23G": "焚烧", "F24C": "炉灶", "F24F": "空调、通风", "F24H": "热水器", "F24S": "太阳能集热", "F25B": "制冷机",
    "F25D": "冰箱、冷库", "F26B": "干燥", "F27D": "炉窑零部件", "F28D": "换热器", "F28F": "换热器零部件",
    "F41H": "装甲、防护",
    "G01B": "长度、角度、形状测量", "G01C": "测距、测绘、导航", "G01D": "一般测量（传感器读数等）",
    "G01F": "流量、液位测量", "G01J": "光的测量（光谱、色度、红外测温）", "G01K": "温度测量", "G01L": "力、压力测量",
    "G01M": "机器或结构的测试（振动、密封等）", "G01N": "材料分析检测", "G01P": "速度、加速度测量",
    "G01R": "电量、磁量测量（含电池检测）", "G01S": "雷达、声呐、定位", "G01V": "地球物理勘探、探测",
    "G01W": "气象", "G02B": "光学元件、光学系统", "G02F": "光调制（液晶等）", "G03B": "摄影、投影", "G03F": "光刻",
    "G05B": "控制系统、调节系统", "G05D": "非电变量控制（温度、位置等）", "G05F": "电压、电流调节",
    "G06F": "计算机、数据处理", "G06K": "数据识别、记录载体", "G06N": "人工智能、神经网络等计算模型",
    "G06Q": "商业、管理、金融的数据处理", "G06T": "图像处理、图形", "G06V": "图像、视频识别",
    "G07C": "出勤登记、车辆运行记录", "G07F": "自动售货、投币机", "G08B": "报警、信号装置", "G08G": "交通管制",
    "G09B": "教学用具", "G09F": "显示、标牌", "G09G": "显示控制电路", "G10K": "声学", "G10L": "语音处理",
    "G11B": "信息存储（磁盘、光盘）", "G11C": "存储器", "G16B": "生物信息学", "G16C": "计算化学",
    "G16H": "医疗信息化", "G21C": "核反应堆", "G21F": "防辐射",
    "H01B": "电缆、导体、绝缘材料", "H01C": "电阻器", "H01F": "磁体、电感、变压器", "H01G": "电容器（含超级电容）",
    "H01H": "开关、继电器、熔断器", "H01J": "电子管、放电灯", "H01L": "半导体器件", "H01M": "电池、燃料电池",
    "H01P": "波导", "H01Q": "天线", "H01R": "连接器、插头插座", "H01S": "激光器", "H02B": "配电柜、变电站",
    "H02G": "电缆安装", "H02H": "电路保护（过流、过压）", "H02J": "供配电、充电、储能系统", "H02K": "电机",
    "H02M": "电能变换（逆变、整流）", "H02N": "其他发电方式（静电、压电等）", "H02P": "电机控制",
    "H02S": "光伏发电", "H03K": "脉冲电路", "H03M": "编码、译码", "H04B": "信号传输", "H04L": "数字信息传输、网络通信",
    "H04N": "图像通信、电视、摄像", "H04R": "扬声器、麦克风", "H04W": "无线通信网络", "H05B": "加热、照明电路",
    "H05K": "印刷电路、电子设备结构", "H10B": "电子存储器件", "H10K": "有机电子器件（OLED 等）",
    "H10N": "热电、压电、超导器件",
}

COUNTRIES = {
    "CN": "中国", "US": "美国", "WO": "PCT 国际申请", "EP": "欧洲专利局", "JP": "日本", "KR": "韩国", "DE": "德国",
    "TW": "中国台湾", "HK": "中国香港", "MO": "中国澳门", "IN": "印度", "CA": "加拿大", "AU": "澳大利亚", "GB": "英国",
    "FR": "法国", "RU": "俄罗斯", "BR": "巴西", "MX": "墨西哥", "SG": "新加坡", "IL": "以色列", "AT": "奥地利",
    "ES": "西班牙", "IT": "意大利", "PL": "波兰", "ZA": "南非", "NL": "荷兰", "SE": "瑞典", "CH": "瑞士", "DK": "丹麦",
    "FI": "芬兰", "NO": "挪威", "BE": "比利时", "NZ": "新西兰", "TR": "土耳其", "MY": "马来西亚", "PH": "菲律宾",
    "TH": "泰国", "VN": "越南", "ID": "印度尼西亚", "AE": "阿联酋", "SA": "沙特阿拉伯", "PT": "葡萄牙", "HU": "匈牙利",
    "CZ": "捷克", "SK": "斯洛伐克", "SI": "斯洛文尼亚", "LU": "卢森堡", "IE": "爱尔兰", "GR": "希腊", "IR": "伊朗",
    "AR": "阿根廷", "CL": "智利", "CO": "哥伦比亚", "EA": "欧亚专利局", "AP": "非洲地区知识产权组织",
    "UA": "乌克兰", "RO": "罗马尼亚", "BG": "保加利亚", "HR": "克罗地亚", "RS": "塞尔维亚", "LT": "立陶宛",
    "EG": "埃及", "MA": "摩洛哥", "PE": "秘鲁", "CU": "古巴", "KZ": "哈萨克斯坦", "UZ": "乌兹别克斯坦",
}

LEGAL = {"1": "有效", "2": "审中", "0": "失效", "220": "PCT 指定期内", "221": "PCT 指定期满", "999": "未确定"}

NOTE = ("数字来自专利数据库：在标题、摘要、权利要求里检索关键词，按申请算（同一申请的公开文本和授权文本只算一次）。"
        "专利申请一般 18 个月后才公开，最近两年的数量还会往上涨，趋势末尾变少不代表技术变冷。"
        "申请人按当前专利权人统计，名称写法不同的（如母公司和子公司）分开算；一件申请有几个申请人、几个 IPC 小类的各算一次，"
        "所以这两项加起来会超过总数。中文关键词基本只查到中文专利（中国为主），想看国外的请同时写英文说法。"
        "这是检索统计，不是专利分析报告；用词不同查到的范围会不一样，重要决策请找专利代理机构做完整检索。")

TOP = 20        # md 和摘要里每项列几名
CHART_TOP = 15  # Excel 图表里画几名
PNG_TOP = 10    # PNG 总览里画几名


def ipc_name(code: str) -> str:
    code = str(code or "").upper()
    return IPC.get(code) or SECTIONS.get(code[:1], "")


def country_name(code: str) -> str:
    return COUNTRIES.get(str(code or "").upper(), str(code or ""))


def legal_name(code: str) -> str:
    return LEGAL.get(str(code), "其他")  # 总览图里并起来的小块也叫「其他」


def share(n: int, total: int) -> str:
    return f"{n / total * 100:.1f}%" if total else ""


def term_text(groups: list) -> str:
    """[["热失控", "thermal runaway"], ["锂电池"]] → 热失控（或 thermal runaway）+ 锂电池"""
    return " + ".join(g[0] + (f"（或 {'、'.join(g[1:])}）" if len(g) > 1 else "") for g in groups or [])


def short_term(groups: list, n: int = 30) -> str:
    s = " + ".join(g[0] for g in groups or [])
    return s if len(s) <= n else s[: n - 1] + "…"


def range_text(d: dict) -> str:
    a, b = d.get("from"), d.get("to")
    if a and b:
        return f"{a}～{b} 年申请的"
    if a:
        return f"{a} 年以后申请的"
    if b:
        return f"{b} 年以前申请的"
    return ""


def year_rows(d: dict, today: date | None = None) -> list[tuple[int, int, str]]:
    """按年份补齐中间没有申请的年份；最近两年标「还没公开完」。"""
    today = today or date.today()
    got = {int(b["name"]): b["count"] for b in d.get("years") or [] if str(b.get("name", "")).isdigit()}
    if not got:
        return []
    lo, hi = min(got), max(got)
    return [(y, got.get(y, 0), "还没公开完，数量会往上涨" if y >= today.year - 1 else "") for y in range(lo, hi + 1)]


def _top(items: list, n: int) -> list:
    return list(items or [])[:n]


def summary_text(d: dict, today: date | None = None) -> str:
    today = today or date.today()
    total = d.get("total") or 0
    out = [f"「{term_text(d.get('keywords'))}」{range_text(d)}专利申请共 {total:,} 件（按申请去重，{today.isoformat()} 查询）。"]
    yr = year_rows(d, today)
    if yr:
        peak = max(yr, key=lambda r: r[1])
        recent = [r for r in yr if r[0] > today.year - 5]
        n5 = sum(r[1] for r in recent)
        line = f"年份：最早 {yr[0][0]} 年，最多的是 {peak[0]} 年（{peak[1]:,} 件）"
        if recent:
            line += f"；近 5 年（{recent[0][0]}～{recent[-1][0]}）{n5:,} 件，占 {share(n5, total)}"
        out.append(line + "。最近两年还没公开完。")
    if d.get("applicants"):
        out.append("申请人前 5：" + "、".join(f"{b['name']} {b['count']:,}" for b in _top(d["applicants"], 5)) + "。")
    if d.get("countries"):
        out.append("国家地区：" + "、".join(f"{country_name(b['name'])} {b['count']:,}（{share(b['count'], total)}）"
                                       for b in _top(d["countries"], 5)) + "。")
    if d.get("ipc"):
        out.append("技术分类前 5：" + "；".join(f"{b['name']}（{ipc_name(b['name']) or '—'}）{b['count']:,}"
                                          for b in _top(d["ipc"], 5)) + "。")
    if d.get("legal"):
        out.append("法律状态：" + "、".join(f"{legal_name(b['name'])} {b['count']:,}（{share(b['count'], total)}）"
                                       for b in d["legal"]) + "。")
    out.append(NOTE)
    return "\n".join(out)


def _cell(s) -> str:
    return " ".join(str(s if s is not None else "").replace("|", "／").split())


def table_md(d: dict, today: date | None = None, png: str = "") -> str:
    today = today or date.today()
    total = d.get("total") or 0
    lines = ["# 专利地图：" + _cell(short_term(d.get("keywords"), 60)), "",
             f"关键词：{_cell(term_text(d.get('keywords')))}；{range_text(d) or '不限年份'}；在标题、摘要、权利要求里检索。", "",
             f"共 **{total:,}** 件专利申请（按申请去重），查询日期 {today.isoformat()}。", ""]
    if png:
        lines += [f"![专利地图总览]({f'<{png}>' if any(c in png for c in ' ()') else png})", ""]
    yr = year_rows(d, today)
    if yr:
        lines += ["## 年度申请趋势", "", "| 申请年份 | 申请量 | 备注 |", "|---|---|---|"]
        lines += [f"| {y} | {n:,} | {note} |" for y, n, note in yr]
        lines.append("")
    if d.get("applicants"):
        lines += [f"## 主要申请人（前 {min(TOP, len(d['applicants']))} 名）", "", "| 排名 | 申请人 | 申请量 | 占总数 |",
                  "|---|---|---|---|"]
        lines += [f"| {i} | {_cell(b['name'])} | {b['count']:,} | {share(b['count'], total)} |"
                  for i, b in enumerate(_top(d["applicants"], TOP), 1)]
        lines.append("")
    if d.get("countries"):
        lines += ["## 国家和地区", "", "| 国家 / 地区 | 代码 | 申请量 | 占总数 |", "|---|---|---|---|"]
        lines += [f"| {country_name(b['name'])} | {_cell(b['name'])} | {b['count']:,} | {share(b['count'], total)} |"
                  for b in _top(d["countries"], TOP)]
        lines.append("")
    if d.get("ipc"):
        lines += [f"## 技术分类（IPC 小类，前 {min(TOP, len(d['ipc']))} 个）", "", "| IPC 小类 | 大致内容 | 申请量 | 占总数 |",
                  "|---|---|---|---|"]
        lines += [f"| {_cell(b['name'])} | {ipc_name(b['name']) or '—'} | {b['count']:,} | {share(b['count'], total)} |"
                  for b in _top(d["ipc"], TOP)]
        lines.append("")
    if d.get("legal"):
        lines += ["## 法律状态", "", "| 状态 | 申请量 | 占总数 |", "|---|---|---|"]
        lines += [f"| {legal_name(b['name'])} | {b['count']:,} | {share(b['count'], total)} |" for b in d["legal"]]
        lines.append("")
    lines += ["---", "", NOTE, ""]
    return "\n".join(lines)


def write_xlsx(path, d: dict, today: date | None = None) -> None:
    import openpyxl
    from openpyxl.chart import BarChart, LineChart, PieChart, Reference
    from openpyxl.styles import Alignment, Font

    today = today or date.today()
    total = d.get("total") or 0
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "总览"
    for k, v in (("关键词", term_text(d.get("keywords"))), ("年份范围", range_text(d) or "不限"),
                 ("检索范围", "标题、摘要、权利要求"), ("专利申请总数（按申请去重）", total),
                 ("查询日期", today.isoformat()), ("检索式", d.get("query") or ""), ("说明", NOTE)):
        ws.append([k, v])
    for c in ws["A"]:
        c.font = Font(bold=True)
        c.alignment = Alignment(vertical="top")
    for c in ws["B"]:
        c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 90

    def sheet(title: str, head: tuple, rows: list, widths: tuple):
        s = wb.create_sheet(title)
        s.append(head)
        for c in s[1]:
            c.font = Font(bold=True)
        for r in rows:
            s.append(list(r))
        for col, w in zip("ABCDEFG", widths):
            s.column_dimensions[col].width = w
        s.freeze_panes = "A2"
        return s

    def bar(s, title: str, cat_col: int, val_col: int, n: int, horizontal: bool, anchor: str):
        if n < 1:
            return
        ch = BarChart()
        ch.type = "bar" if horizontal else "col"
        ch.title, ch.legend = title, None
        ch.add_data(Reference(s, min_col=val_col, min_row=1, max_row=n + 1), titles_from_data=True)
        ch.set_categories(Reference(s, min_col=cat_col, min_row=2, max_row=n + 1))
        if horizontal:
            ch.y_axis.majorGridlines = None
            ch.x_axis.scaling.orientation = "maxMin"  # 第一名在上面
        ch.height, ch.width = (max(7.5, 0.55 * n + 2), 18) if horizontal else (9, 24)
        s.add_chart(ch, anchor)

    yr = year_rows(d, today)
    s = sheet("年度趋势", ("申请年份", "申请量", "备注"), yr, (10, 10, 28))
    if yr:
        ch = LineChart()
        ch.title, ch.legend = "年度申请趋势", None
        ch.add_data(Reference(s, min_col=2, min_row=1, max_row=len(yr) + 1), titles_from_data=True)
        ch.set_categories(Reference(s, min_col=1, min_row=2, max_row=len(yr) + 1))
        ch.height, ch.width = 9, 24
        s.add_chart(ch, "E2")

    ap = d.get("applicants") or []
    s = sheet("申请人", ("排名", "申请人", "申请量", "占总数"),
              [(i, b["name"], b["count"], share(b["count"], total)) for i, b in enumerate(ap, 1)], (6, 40, 10, 10))
    bar(s, f"主要申请人（前 {min(CHART_TOP, len(ap))} 名）", 2, 3, min(CHART_TOP, len(ap)), True, "F2")

    co = d.get("countries") or []
    s = sheet("国家地区", ("国家 / 地区", "代码", "申请量", "占总数"),
              [(country_name(b["name"]), b["name"], b["count"], share(b["count"], total)) for b in co], (18, 8, 10, 10))
    bar(s, "国家和地区", 1, 3, min(CHART_TOP, len(co)), True, "F2")

    ipc = d.get("ipc") or []
    s = sheet("技术分类", ("IPC 小类", "大致内容", "申请量", "占总数"),
              [(b["name"], ipc_name(b["name"]), b["count"], share(b["count"], total)) for b in ipc], (10, 34, 10, 10))
    bar(s, f"技术分类（前 {min(CHART_TOP, len(ipc))} 个 IPC 小类）", 1, 3, min(CHART_TOP, len(ipc)), True, "F2")

    lg = d.get("legal") or []
    s = sheet("法律状态", ("状态", "申请量", "占总数"),
              [(legal_name(b["name"]), b["count"], share(b["count"], total)) for b in lg], (20, 10, 10))
    if lg:
        ch = PieChart()
        ch.title = "法律状态"
        ch.add_data(Reference(s, min_col=2, min_row=1, max_row=len(lg) + 1), titles_from_data=True)
        ch.set_categories(Reference(s, min_col=1, min_row=2, max_row=len(lg) + 1))
        ch.height, ch.width = 9, 14
        s.add_chart(ch, "E2")
    for s in wb.worksheets[1:]:
        for r in s.iter_rows(min_row=2):
            for c in r:
                if isinstance(c.value, int):
                    c.number_format = "#,##0"
    wb.save(path)


_WIN = os.environ.get("WINDIR", r"C:\Windows") + r"\Fonts"
FONTS = ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
         "/System/Library/Fonts/PingFang.ttc", "/System/Library/Fonts/Hiragino Sans GB.ttc",
         "/System/Library/Fonts/STHeiti Medium.ttc", "/Library/Fonts/Arial Unicode.ttf",
         _WIN + r"\msyh.ttc", _WIN + r"\simhei.ttf", "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
         "/usr/share/fonts/wenquanyi/wqy-microhei/wqy-microhei.ttc")


def cjk_font() -> str | None:
    """找一个能显示中文的字体，返回 matplotlib 里的字体名；没有返回 None（不出 PNG）。"""
    import logging

    from matplotlib import font_manager

    logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)  # 字体只有一种粗细时的提示
    for p in FONTS:
        if os.path.exists(p):
            try:
                font_manager.fontManager.addfont(p)
                return font_manager.FontProperties(fname=p).get_name()
            except Exception:
                continue
    for name in ("Noto Sans CJK SC", "Source Han Sans SC", "Microsoft YaHei", "SimHei", "PingFang SC", "Heiti SC"):
        try:
            font_manager.findfont(font_manager.FontProperties(family=name), fallback_to_default=False)
            return name
        except Exception:
            continue
    return None


def _clip(s: str, n: int) -> str:
    s = str(s or "")
    return s if len(s) <= n else s[: n - 1] + "…"


def draw_png(path, d: dict, today: date | None = None) -> bool:
    """一张总览图：年度趋势、主要申请人、技术分类、国家地区、法律状态。没有中文字体时不画，返回 False。"""
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    font = cjk_font()
    if not font:
        return False
    today = today or date.today()
    plt.rcdefaults()
    plt.rcParams.update({"font.family": [font, "DejaVu Sans"], "font.size": 10, "axes.spines.top": False,
                         "axes.spines.right": False, "axes.titlesize": 12, "axes.titleweight": "bold"})
    green, grey = "#2f7d5b", "#a7c4b5"
    fig = plt.figure(figsize=(13, 14), dpi=150)
    gs = fig.add_gridspec(3, 2, height_ratios=(1, 1.15, 1), hspace=0.42, wspace=0.55)
    total = d.get("total") or 0
    fig.suptitle(f"专利地图：{_clip(short_term(d.get('keywords'), 40), 40)}", fontsize=16, fontweight="bold", y=0.985)
    fig.text(0.5, 0.955, f"{range_text(d)}共 {total:,} 件专利申请（按申请去重），{today.isoformat()} 查询",
             ha="center", fontsize=10, color="#555")

    ax = fig.add_subplot(gs[0, :])
    yr = year_rows(d, today)[-30:]
    if yr:
        xs = [str(y) for y, _, _ in yr]
        ax.bar(xs, [n for _, n, _ in yr], color=[grey if note else green for _, _, note in yr])
        ax.set_title("年度申请趋势（浅色的两年还没公开完）")
        ax.tick_params(axis="x", rotation=60, labelsize=8)
        ax.set_ylabel("申请量")

    def barh(cell, items, title, label):
        ax = fig.add_subplot(cell)
        items = _top(items, PNG_TOP)
        if not items:
            ax.axis("off")
            return
        ax.barh([label(b) for b in items][::-1], [b["count"] for b in items][::-1], color=green)
        ax.set_title(title)
        ax.tick_params(axis="y", labelsize=9)
        for i, b in enumerate(items[::-1]):
            ax.text(b["count"], i, f" {b['count']:,}", va="center", fontsize=8)

    barh(gs[1, 0], d.get("applicants"), "主要申请人", lambda b: _clip(b["name"], 16))
    barh(gs[1, 1], d.get("ipc"), "技术分类（IPC 小类）", lambda b: f"{b['name']} {_clip(ipc_name(b['name']), 10)}")
    barh(gs[2, 0], d.get("countries"), "国家和地区", lambda b: country_name(b["name"]))
    ax = fig.add_subplot(gs[2, 1])
    lg = [b for b in d.get("legal") or [] if b["count"] >= total * 0.02]
    rest = sum(b["count"] for b in d.get("legal") or []) - sum(b["count"] for b in lg)
    if rest:
        lg.append({"name": "其他", "count": rest})  # 太小的几块并起来，免得标签挤在一起
    if lg:
        colors = {"1": green, "2": "#e0a44c", "0": "#b5b5b5", "220": "#6fa8dc", "221": "#9fc5e8"}
        wedges, _ = ax.pie([b["count"] for b in lg], colors=[colors.get(b["name"], "#ddd") for b in lg], startangle=90,
                           counterclock=False, wedgeprops={"linewidth": 1, "edgecolor": "white"})
        ax.legend(wedges, [f"{legal_name(b['name'])} {b['count']:,}（{share(b['count'], total)}）" for b in lg],
                  loc="center left", bbox_to_anchor=(0.95, 0.5), frameon=False, fontsize=9)
        ax.set_title("法律状态")
    else:
        ax.axis("off")
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)
    return True
