"""毕业答辩 PPT（学位论文答辩 / 预答辩）：命令行入口。

用法：
  python defense_ppt.py extract 学位论文.docx [--out 输出目录]
  python defense_ppt.py figure 学位论文.pdf --page 45 --region 上 --name 图3-2 --out 输出目录
  python defense_ppt.py template 学校模板.pptx --out 输出目录
  python defense_ppt.py build 输出目录/答辩内容.json
  python defense_ppt.py check 毕业答辩.pptx --materials 学位论文.docx
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import deck_build as db  # noqa: E402
import deck_cli  # noqa: E402

REQUIRED = [
    ("研究背景与问题", ("背景", "意义", "问题", "绪论", "引言", "缘起")),
    ("研究内容与方法", ("内容", "方法", "思路", "框架", "路线", "设计", "模型", "实验", "资料")),
    ("主要结果 / 主要结论", ("结果", "结论", "发现", "分析", "实证", "验证", "讨论")),
    ("创新点", ("创新", "贡献", "特色")),
    ("不足与展望", ("不足", "展望", "局限", "未来")),
]
PLAN = re.compile(r"拟采用|拟开展|拟研究|计划(?:开展|采用|完成)|将要|预期(?:成果|目标)")
OVERCLAIM = re.compile(r"填补.{0,4}空白|国际领先|国内领先|国际先进|开创性|革命性|彻底解决|前所未有")


def lint(slides: list[dict], spec: dict, warnings: list[str]):
    titles = " ".join(str(sp.get("title", "")) for sp in slides)
    miss = [name for name, keys in REQUIRED if not any(k in titles for k in keys)]
    if miss:
        warnings.append(f"答辩一般要讲到：{'、'.join(miss)}。没有这几页的，确认是学校不要求，还是漏了")
    if not spec.get("minutes"):
        warnings.append("没写 minutes（规定汇报几分钟），页数和讲稿时长没法对照。硕士一般 15～20 分钟，博士 30～45 分钟，以学院通知为准")
    if not spec.get("qa"):
        warnings.append("没写 qa（评委可能问的问题），没有生成问答预演。建议至少准备 8 个问题")
    for i, sp in enumerate(slides, 2):
        text = str(sp)
        if sp.get("type") == "timeline":
            warnings.append(f"第 {i} 页是进度安排，毕业答辩讲的是已完成的工作，一般不放；预答辩要讲后续修改计划的可以保留")
        if PLAN.search(text) and not any(k in str(sp.get("title", "")) for k in ("展望", "不足", "未来", "后续", "修改")):
            warnings.append(f"第 {i} 页写了「{PLAN.search(text).group()}」，像是从开题报告抄来的；"
                            "答辩要写论文里实际做了什么、得到了什么")
        if OVERCLAIM.search(text):
            warnings.append(f"第 {i} 页有「{OVERCLAIM.search(text).group()}」，答辩时容易被追问；论文里没这么写的不要加")


SKILL = deck_cli.Skill(
    profile=db.Profile(
        kind="毕业答辩", label="学位论文答辩", author_label="答辩人", advisor_label="指导教师",
        theme={"primary": "1D3A6E", "accent": "B8862B", "tint": "ECF0F7", "soft": "C5D0E3"},
        page_range=(15, 32), ending_title="恳请各位老师批评指正",
        default_titles={"toc": "汇报提纲", "references": "主要参考文献", "flow": "研究思路", "cards": ""},
    ),
    out_prefix="答辩PPT", qa_file="答辩问答预演.md", qa_title="答辩评委问答预演", lint=lint,
)

if __name__ == "__main__":
    deck_cli.main(SKILL, "毕业答辩 PPT：读学位论文 → 套学校模板 → 生成可编辑 PPT、讲稿和评委问答预演 → 核对数字、引文、参考文献")
