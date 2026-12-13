"""期刊预设与配色。数值来自各期刊作者指南（核对日期见 references/journal_presets.md）。"""

# widths: 栏宽（毫米）；size: 默认字号；min_size: 最小字号；dpi: 位图分辨率
PRESETS = {
    "nature": {
        "name": "Nature 及子刊", "lang": "en", "widths": {"single": 89, "onehalf": 120, "double": 183},
        "max_height": 247, "latin": "Arial", "cjk": "黑体", "size": 7, "min_size": 5, "dpi": 600,
        "formats": ["tiff", "pdf", "svg"], "label_style": "a", "label_bold": True, "label_size": 8,
        "line_width": 1.0, "axis_width": 0.6, "min_line": 0.25,
    },
    "science": {
        "name": "Science 系列", "lang": "en", "widths": {"single": 55, "onehalf": 120, "double": 184},
        "max_height": 230, "latin": "Arial", "cjk": "黑体", "size": 7, "min_size": 5, "dpi": 600,
        "formats": ["tiff", "pdf", "svg"], "label_style": "A", "label_bold": True, "label_size": 9,
        "line_width": 1.0, "axis_width": 0.6, "min_line": 0.5,
    },
    "cell": {
        "name": "Cell 及 Cell Press", "lang": "en", "widths": {"single": 85, "onehalf": 114, "double": 174},
        "max_height": 225, "latin": "Arial", "cjk": "黑体", "size": 7, "min_size": 6, "dpi": 1000,
        "formats": ["tiff", "pdf", "svg"], "label_style": "A", "label_bold": True, "label_size": 9,
        "line_width": 1.0, "axis_width": 0.6, "min_line": 0.5,
    },
    "acs": {
        "name": "ACS 期刊（JACS、ACS Nano、ACS Energy Lett. 等）", "lang": "en",
        "widths": {"single": 84.7, "double": 177.8}, "max_height": 232, "latin": "Arial", "cjk": "黑体",
        "size": 7, "min_size": 4.5, "dpi": 600, "formats": ["tiff", "pdf"], "label_style": "(a)",
        "label_bold": True, "label_size": 8, "line_width": 1.0, "axis_width": 0.6, "min_line": 0.5,
    },
    "elsevier": {
        "name": "Elsevier 期刊", "lang": "en", "widths": {"single": 90, "onehalf": 140, "double": 190},
        "max_height": 240, "latin": "Arial", "cjk": "黑体", "size": 7, "min_size": 6, "dpi": 1000,
        "formats": ["tiff", "pdf"], "label_style": "(a)", "label_bold": False, "label_size": 8,
        "line_width": 1.0, "axis_width": 0.6, "min_line": 0.25,
    },
    "wiley": {
        "name": "Wiley 期刊（Adv. Mater.、Angew. Chem. 等）", "lang": "en",
        "widths": {"single": 85, "double": 175}, "max_height": 230, "latin": "Arial", "cjk": "黑体",
        "size": 7, "min_size": 6, "dpi": 600, "formats": ["tiff", "pdf"], "label_style": "a",
        "label_bold": True, "label_size": 8, "line_width": 1.0, "axis_width": 0.6, "min_line": 0.25,
    },
    "rsc": {
        "name": "RSC 期刊（EES、J. Mater. Chem. A 等）", "lang": "en",
        "widths": {"single": 83, "double": 171}, "max_height": 233, "latin": "Arial", "cjk": "黑体",
        "size": 7, "min_size": 6, "dpi": 600, "formats": ["tiff", "pdf"], "label_style": "(a)",
        "label_bold": False, "label_size": 8, "line_width": 1.0, "axis_width": 0.6, "min_line": 0.25,
    },
    "ieee": {
        "name": "IEEE 期刊", "lang": "en", "widths": {"single": 88.9, "double": 182},
        "max_height": 220, "latin": "Times New Roman", "cjk": "宋体", "size": 9, "min_size": 8, "dpi": 600,
        "formats": ["tiff", "pdf"], "label_style": "(a)", "label_bold": False, "label_size": 8,
        "line_width": 1.0, "axis_width": 0.6, "min_line": 0.25,
    },
    "中文期刊": {
        "name": "中文核心期刊（通用，栏宽参照《化学学报》）", "lang": "zh", "widths": {"single": 84, "double": 176},
        "max_height": 240, "latin": "Times New Roman", "cjk": "宋体", "size": 7.5, "min_size": 6.5,
        "dpi": 600, "formats": ["tiff", "pdf"], "label_style": "(a)", "label_bold": False, "label_size": 7.5,
        "line_width": 0.8, "axis_width": 0.5, "min_line": 0.25,
    },
    "学位论文": {
        "name": "学位论文（Word 版心 15.5 厘米）", "lang": "zh", "widths": {"single": 75, "onehalf": 110, "double": 155},
        "max_height": 220, "latin": "Times New Roman", "cjk": "宋体", "size": 9, "min_size": 7.5, "dpi": 600,
        "formats": ["png", "svg", "pdf"], "label_style": "(a)", "label_bold": False, "label_size": 9,
        "line_width": 1.0, "axis_width": 0.6, "min_line": 0.25,
    },
    "汇报PPT": {
        "name": "组会 / 答辩 PPT（16:9 幻灯片）", "lang": "zh", "widths": {"single": 150, "double": 300},
        "max_height": 165, "latin": "Arial", "cjk": "微软雅黑", "size": 14, "min_size": 12, "dpi": 200,
        "formats": ["png", "svg"], "label_style": "a", "label_bold": True, "label_size": 16,
        "line_width": 2.0, "axis_width": 1.2, "min_line": 0.75,
    },
}

ALIASES = {
    "nature": ["nature", "nature communications", "nat commun", "nature energy", "nature 子刊", "自然"],
    "science": ["science", "science advances", "sci adv"],
    "cell": ["cell", "cell press", "joule", "chem", "matter", "cell reports"],
    "acs": ["acs", "jacs", "acs nano", "acs energy letters", "acs aml", "acs ami", "nano letters"],
    "elsevier": ["elsevier", "nano energy", "chemical engineering journal", "cej", "joule（elsevier）"],
    "wiley": ["wiley", "advanced materials", "adv mater", "afm", "advanced functional materials",
              "advanced energy materials", "aem", "angewandte", "angew", "small"],
    "rsc": ["rsc", "ees", "energy & environmental science", "energy environ sci", "jmca",
            "journal of materials chemistry a", "chem sci"],
    "ieee": ["ieee"],
    "中文期刊": ["中文期刊", "中文核心", "核心期刊", "中文", "学报"],
    "学位论文": ["学位论文", "毕业论文", "硕士论文", "博士论文", "论文", "thesis"],
    "汇报PPT": ["汇报ppt", "ppt", "组会", "答辩", "幻灯片", "汇报"],
}


def find_preset(name):
    key = str(name or "").strip()
    low = key.lower().replace(".", "").replace("  ", " ")
    if key in PRESETS:
        return key
    for k, names in ALIASES.items():
        if low == k.lower() or low in names:
            return k
    for k, names in ALIASES.items():
        if any(n in low for n in names if len(n) > 3):
            return k
    return None


# 色盲友好配色：分类数据用前几种；有顺序的系列（浓度梯度）用 viridis / cividis 取色
PALETTES = {
    "okabe-ito": ["#0072B2", "#D55E00", "#009E73", "#E69F00", "#56B4E9", "#CC79A7", "#F0E442", "#000000"],
    "tol-bright": ["#4477AA", "#EE6677", "#228833", "#CCBB44", "#66CCEE", "#AA3377", "#BBBBBB"],
    "tol-muted": ["#332288", "#88CCEE", "#44AA99", "#117733", "#999933", "#DDCC77", "#CC6677", "#882255",
                  "#AA4499"],
    "tol-vibrant": ["#0077BB", "#33BBEE", "#009988", "#EE7733", "#CC3311", "#EE3377", "#BBBBBB"],
    "gray": ["#000000", "#555555", "#999999", "#CCCCCC"],
}
PALETTE_NOTES = {
    "okabe-ito": "Okabe–Ito 8 色，分类数据首选，红绿色盲可分辨",
    "tol-bright": "Paul Tol bright 7 色",
    "tol-muted": "Paul Tol muted 9 色，柔和，组多时用",
    "tol-vibrant": "Paul Tol vibrant 7 色，颜色饱和",
    "gray": "灰度 4 级，黑白印刷用",
    "viridis": "按顺序取色（深紫→黄），适合浓度、温度等有顺序的系列",
    "cividis": "按顺序取色（深蓝→黄），对色盲最友好的顺序色",
}
SEQUENTIAL = ("viridis", "cividis", "magma", "plasma", "inferno", "Blues", "Greys", "Oranges", "Greens", "Purples")
BAD_CMAPS = ("jet", "rainbow", "hsv", "nipy_spectral", "gist_rainbow", "gist_ncar", "RdYlGn", "RdGn", "brg")


def palette_colors(name, n):
    """返回 n 种颜色；顺序色在 0.1–0.85 之间均匀取，避开太浅的一端。"""
    if isinstance(name, list):
        return name
    if name in PALETTES:
        return PALETTES[name]
    import matplotlib
    cm = matplotlib.colormaps[name]
    n = max(n, 2)
    return [matplotlib.colors.to_hex(cm(0.1 + 0.75 * i / (n - 1))) for i in range(n)]
