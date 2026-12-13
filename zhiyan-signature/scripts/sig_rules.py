"""签名设计：认哪些字体、几种签法、墨色。"""
from __future__ import annotations

# 按文件名认字体（小写匹配）：(关键字, 显示名, 类别)。类别：书法 / 手写 / 楷书 / 英文
KNOWN = [
    ("xingkai", "行楷", "书法"), ("stxingka", "华文行楷", "书法"), ("fzstk", "方正舒体", "书法"),
    ("fzshuti", "方正舒体", "书法"), ("stxinwei", "华文新魏", "书法"), ("weibei", "魏碑", "书法"),
    ("libian", "隶变", "书法"), ("stliti", "华文隶书", "书法"), ("simli", "隶书", "书法"), ("baoli", "报隶", "书法"),
    ("hannotate", "手札体", "手写"), ("hanzipen", "翩翩体", "手写"), ("wawa", "娃娃体", "手写"),
    ("yuppy", "雅痞", "手写"), ("klee", "Klee", "手写"),
    ("kaiti", "楷体", "楷书"), ("simkai", "楷体", "楷书"), ("stkaiti", "华文楷体", "楷书"), ("biaukai", "標楷體", "楷书"),
    ("kai.ttf", "楷体", "楷书"), ("ukai", "AR 楷体", "楷书"),
    ("zapfino", "Zapfino", "英文"), ("snellroundhand", "Snell Roundhand", "英文"), ("savoye", "Savoye", "英文"),
    ("apple chancery", "Apple Chancery", "英文"), ("bradley hand", "Bradley Hand", "英文"),
    ("brush script", "Brush Script", "英文"), ("brushsci", "Brush Script", "英文"), ("signpainter", "SignPainter", "英文"),
    ("segoesc", "Segoe Script", "英文"), ("segoepr", "Segoe Print", "英文"), ("lhandw", "Lucida Handwriting", "英文"),
    ("inkfree", "Ink Free", "英文"), ("mistral", "Mistral", "英文"), ("frscript", "Freestyle Script", "英文"),
    ("vladimir", "Vladimir Script", "英文"), ("itcedscr", "Edwardian Script", "英文"), ("kunstler", "Kunstler Script", "英文"),
    ("gabriola", "Gabriola", "英文"), ("mtcorsva", "Monotype Corsiva", "英文"), ("noteworthy", "Noteworthy", "英文"),
]
# 同一个字体只留一份（Mac 上楷体在好几个地方都有）
ORDER = ["书法", "手写", "楷书", "自己装的", "英文"]

# 签法：s 每个字的大小（第一个是姓），gap 字距（负数是叠在一起，按字高的比例），
# rise 每个字比前一个高多少，shear 斜多少，swoosh 收笔飞线，vertical 竖着签
STYLES = [
    {"name": "端正", "s": [1.0], "gap": 0.02, "rise": 0, "shear": 0, "swoosh": None},
    {"name": "斜签", "s": [1.0, 0.95, 1.05], "gap": -0.12, "rise": 0.04, "shear": 0.28, "swoosh": None},
    {"name": "大姓", "s": [1.45, 0.82, 0.86], "gap": -0.22, "rise": -0.02, "shear": 0.18, "swoosh": None},
    {"name": "叠字", "s": [1.15, 0.92, 1.0], "gap": -0.34, "rise": 0.10, "shear": 0.22, "swoosh": None},
    {"name": "飞线", "s": [1.25, 0.9, 0.95], "gap": -0.18, "rise": 0.03, "shear": 0.25, "swoosh": "under"},
    {"name": "回勾", "s": [1.2, 0.9, 1.0], "gap": -0.15, "rise": -0.05, "shear": 0.2, "swoosh": "loop"},
    {"name": "竖签", "s": [1.1, 0.95, 0.95], "gap": -0.16, "rise": 0, "shear": 0, "swoosh": None, "vertical": True},
]
EN_STYLES = [
    {"name": "端正", "s": [1.0], "gap": 0.0, "rise": 0, "shear": 0, "swoosh": None},
    {"name": "飞线", "s": [1.0], "gap": -0.02, "rise": 0, "shear": 0.12, "swoosh": "under"},
    {"name": "首字母", "s": [1.0], "gap": 0.0, "rise": 0, "shear": 0.1, "swoosh": "loop", "initial": True},
]

INK = {"黑": (20, 20, 22), "蓝黑": (24, 36, 92), "深灰": (60, 60, 64)}

PRACTICE_ROWS = 8   # 练字帖一页几行
