"""示意图的期刊预设与配色。

栏宽、字号、最小线宽这些数值和数据图技能（zhiyan-data-figure）保持一致，
这样同一篇文章里的数据图和示意图规格统一。核对日期见 references/presets.md。
"""

PRESETS = {
    "nature": {
        "name": "Nature 及子刊", "lang": "en", "widths": {"single": 89, "onehalf": 120, "double": 183},
        "max_height": 247, "latin": "Arial", "cjk": "黑体",
        "size": 7, "min_size": 5, "line_width": 1.0, "min_line": 0.5, "dpi": 600,
        "formats": ["png", "pdf", "svg"],
    },
    "science": {
        "name": "Science 系列", "lang": "en", "widths": {"single": 55, "onehalf": 120, "double": 184},
        "max_height": 230, "latin": "Arial", "cjk": "黑体",
        "size": 7, "min_size": 5, "line_width": 1.0, "min_line": 0.5, "dpi": 600,
        "formats": ["png", "pdf", "svg"],
    },
    "cell": {
        "name": "Cell 及 Cell Press", "lang": "en", "widths": {"single": 85, "onehalf": 114, "double": 174},
        "max_height": 225, "latin": "Arial", "cjk": "黑体",
        "size": 7, "min_size": 6, "line_width": 1.0, "min_line": 0.5, "dpi": 1000,
        "formats": ["png", "pdf", "svg"],
    },
    "acs": {
        "name": "ACS 期刊（JACS、ACS Nano 等）", "lang": "en", "widths": {"single": 84.7, "double": 177.8},
        "max_height": 232, "latin": "Arial", "cjk": "黑体",
        "size": 7, "min_size": 4.5, "line_width": 1.0, "min_line": 0.5, "dpi": 600,
        "formats": ["png", "pdf"],
    },
    "elsevier": {
        "name": "Elsevier 期刊", "lang": "en", "widths": {"single": 90, "onehalf": 140, "double": 190},
        "max_height": 240, "latin": "Arial", "cjk": "黑体",
        "size": 7, "min_size": 6, "line_width": 1.0, "min_line": 0.5, "dpi": 1000,
        "formats": ["png", "pdf"],
    },
    "wiley": {
        "name": "Wiley 期刊（Adv. Mater. 等）", "lang": "en", "widths": {"single": 85, "double": 175},
        "max_height": 230, "latin": "Arial", "cjk": "黑体",
        "size": 7, "min_size": 6, "line_width": 1.0, "min_line": 0.5, "dpi": 600,
        "formats": ["png", "pdf"],
    },
    "rsc": {
        "name": "RSC 期刊（EES、JMCA 等）", "lang": "en", "widths": {"single": 83, "double": 171},
        "max_height": 233, "latin": "Arial", "cjk": "黑体",
        "size": 7, "min_size": 6, "line_width": 1.0, "min_line": 0.5, "dpi": 600,
        "formats": ["png", "pdf"],
    },
    "ieee": {
        "name": "IEEE 期刊", "lang": "en", "widths": {"single": 88.9, "double": 182},
        "max_height": 220, "latin": "Times New Roman", "cjk": "宋体",
        "size": 9, "min_size": 8, "line_width": 1.0, "min_line": 0.5, "dpi": 600,
        "formats": ["png", "pdf"],
    },
    "中文期刊": {
        "name": "中文核心期刊（栏宽参照《化学学报》）", "lang": "zh", "widths": {"single": 84, "double": 176},
        "max_height": 240, "latin": "Times New Roman", "cjk": "宋体",
        "size": 7.5, "min_size": 6.5, "line_width": 0.8, "min_line": 0.4, "dpi": 600,
        "formats": ["png", "pdf"],
    },
    "学位论文": {
        "name": "学位论文（Word 版心 15.5 厘米）", "lang": "zh", "widths": {"single": 75, "onehalf": 110, "double": 155},
        "max_height": 220, "latin": "Times New Roman", "cjk": "宋体",
        "size": 9, "min_size": 7.5, "line_width": 1.0, "min_line": 0.4, "dpi": 600,
        "formats": ["png", "svg", "pdf"],
    },
    "汇报PPT": {
        "name": "组会 / 答辩 PPT（16:9）", "lang": "zh", "widths": {"single": 150, "double": 300},
        "max_height": 165, "latin": "Arial", "cjk": "微软雅黑",
        "size": 14, "min_size": 12, "line_width": 2.0, "min_line": 1.0, "dpi": 200,
        "formats": ["png", "svg"],
    },
    "自定义": {
        "name": "自定义尺寸（自己填 width_mm / height_mm）", "lang": "zh", "widths": {"single": 100, "double": 180},
        "max_height": 400, "latin": "Arial", "cjk": "黑体",
        "size": 9, "min_size": 5, "line_width": 1.2, "min_line": 0.25, "dpi": 600,
        "formats": ["png", "pdf", "svg"],
    },
}

# 配色：默认用色盲友好的 Okabe–Ito，再加几套常用风格。
PALETTES = {
    "okabe-ito": ["#0072B2", "#E69F00", "#009E73", "#D55E00", "#CC79A7", "#56B4E9", "#F0E442", "#000000"],
    "muted":     ["#4C72B0", "#DD8452", "#55A868", "#C44E52", "#8172B3", "#937860", "#DA8BC3", "#8C8C8C"],
    "warm":      ["#C0392B", "#E67E22", "#F1C40F", "#E8A33D", "#A04000", "#D35400"],
    "cool":      ["#1F4E79", "#2A6FA8", "#5B9BD5", "#9EC5E8", "#2E8B57", "#66C2A5"],
    "gray":      ["#000000", "#595959", "#8C8C8C", "#BFBFBF", "#F2F2F2"],
    "soft":      ["#E8F1FA", "#FDF2E0", "#E8F5EC", "#FBE9E7", "#F3E8F5", "#EDEDED"],
    "pastel":    ["#AEC7E8", "#FFBB78", "#98DF8A", "#FF9896", "#C5B0D5", "#C49C94", "#F7B6D2"],
}

# 语义色：按「这个方框是什么」直接选颜色，画机理图时比记色号省事。
ROLE_COLORS = {
    "材料": "#9EC5E8", "样品": "#9EC5E8", "试剂": "#9EC5E8", "前驱体": "#9EC5E8",
    "过程": "#FDF2E0", "工艺": "#FDF2E0", "处理": "#FDF2E0", "步骤": "#FDF2E0",
    "表征": "#E8F5EC", "测试": "#E8F5EC", "测量": "#E8F5EC",
    "结果": "#FBE9E7", "结论": "#FBE9E7", "失效": "#FBE9E7", "问题": "#FBE9E7",
    "机理": "#F3E8F5", "结构": "#F3E8F5", "模型": "#F3E8F5",
    "中性": "#EDEDED", "参照": "#EDEDED", "对照组": "#EDEDED",
}
ROLE_EDGE = {
    "材料": "#2A6FA8", "样品": "#2A6FA8", "试剂": "#2A6FA8", "前驱体": "#2A6FA8",
    "过程": "#C98A2B", "工艺": "#C98A2B", "处理": "#C98A2B", "步骤": "#C98A2B",
    "表征": "#2E8B57", "测试": "#2E8B57", "测量": "#2E8B57",
    "结果": "#C0392B", "结论": "#C0392B", "失效": "#C0392B", "问题": "#C0392B",
    "机理": "#7D5BA6", "结构": "#7D5BA6", "模型": "#7D5BA6",
    "中性": "#7F7F7F", "参照": "#7F7F7F", "对照组": "#7F7F7F",
}

ARROW_STYLES = {
    "实线箭头": "-|>", "粗箭头": "simple", "细箭头": "->", "开放箭头": "->",
    "双向箭头": "<|-|>", "虚线箭头": "-|>", "抑制箭头": "|-|", "无箭头": "-",
}
