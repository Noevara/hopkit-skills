"""开题报告 PPT：命令行入口。

用法：
  python proposal_ppt.py extract 开题材料/ [--out 输出目录]
  python proposal_ppt.py template 学校模板.pptx --out 输出目录
  python proposal_ppt.py stats 数据.csv --value 列名 [--group 组别] --out 输出目录
  python proposal_ppt.py build 输出目录/开题内容.json
  python proposal_ppt.py check 开题报告.pptx --materials 开题材料/
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import deck_build as db  # noqa: E402
import deck_cli  # noqa: E402

# 开题必须讲清楚的几块：(说法, 标题里出现任一关键词就算有)
REQUIRED = [
    ("研究背景与意义", ("背景", "意义", "缘起", "问题提出", "为什么")),
    ("国内外研究现状（文献综述）", ("现状", "综述", "文献", "进展", "述评", "研究回顾", "学术史")),
    ("研究内容 / 研究问题", ("研究内容", "研究问题", "研究目标", "主要内容", "研究对象", "研究假设", "内容", "目标")),
    ("研究方法与技术路线", ("方法", "路线", "方案", "思路", "设计", "框架", "实验", "资料", "数据")),
    ("进度安排", ("进度", "安排", "计划", "时间")),
]
OVERCLAIM = re.compile(r"首次|填补.{0,4}空白|国际领先|国内领先|国际先进|开创性|革命性|彻底解决|前所未有")
DONE = re.compile(r"已经?证明|结果表明|实验证明|研究发现")


def lint(slides: list[dict], spec: dict, warnings: list[str]):
    titles = " ".join(str(sp.get("title", "")) for sp in slides)
    miss = [name for name, keys in REQUIRED if not any(k in titles for k in keys)]
    if miss:
        warnings.append(f"开题一般要讲到：{'、'.join(miss)}。没有这几页的，确认是学校不要求，还是漏了")
    if not any(sp.get("type") == "references" for sp in slides):
        warnings.append("没有参考文献页。开题评审常翻参考文献，建议列 8～15 篇最关键的")
    for i, sp in enumerate(slides, 2):
        text = str(sp)
        if OVERCLAIM.search(text):
            warnings.append(f"第 {i} 页有「{OVERCLAIM.search(text).group()}」这类说法，开题时最容易被追问，"
                            "除非有文献检索结果支撑，建议改成「目前较少研究」「尝试」")
        if DONE.search(text) and not any(k in str(sp.get("title", "")) for k in ("前期", "预实验", "基础", "初步")):
            warnings.append(f"第 {i} 页写了「{DONE.search(text).group()}」，开题讲的是计划；"
                            "已有的前期结果请放在标题含「前期基础 / 预实验」的页面上，并注明来源")


SKILL = deck_cli.Skill(
    profile=db.Profile(
        kind="开题报告", label="开题报告", author_label="汇报人", advisor_label="指导教师",
        theme={"primary": "0E4D4A", "accent": "C9A227", "tint": "E8F3F1", "soft": "BFD9D5"},
        page_range=(12, 24), ending_title="恳请各位老师批评指正",
        default_titles={"toc": "汇报提纲", "references": "主要参考文献", "timeline": "研究进度安排", "flow": "技术路线"},
        slide_defaults={"timeline": {"future_only": True}},
    ),
    out_prefix="开题PPT", qa_file="开题问答预演.md", qa_title="开题评审问答预演", lint=lint,
)

if __name__ == "__main__":
    deck_cli.main(SKILL, "开题报告 PPT：读开题材料 → 套学校模板 → 生成可编辑 PPT、讲稿和问答预演 → 核对数字、引文、参考文献")
