"""生成结果：申请书初稿.docx（每段批注依据）、待补充清单.md、AI使用声明草稿.md、提交前自查清单.md。"""

from __future__ import annotations

import re
import shutil
import time
from pathlib import Path

from gd_check import HOLE, MID, YOUTH
from mr_search import DOI_RE, LREF, norm_doi, ref_full

DOCX = "申请书初稿.docx"
HOLES_MD = "待补充清单.md"
DECL_MD = "AI使用声明草稿.md"
SELF_MD = "提交前自查清单.md"
NOTICE = ("这是 AI 根据你提供的材料和检索文献起草的初稿，只是帮你理清思路、搭好结构的草稿，不能直接提交。"
          "基金委规定不得使用由生成式人工智能直接生成的申请书，不得使用未经核实的生成内容。"
          "请你逐段核实、用自己的话重写，补齐黄色标出的【待补充】，每篇参考文献读过原文再决定是否引用，"
          "并如实声明 AI 使用情况。")
HEAD = {"立项依据": "一、立项依据", "研究内容": "二、研究内容", "研究方案": "三、研究方案及可行性分析",
        "创新点": "四、特色与创新之处", "研究基础": "五、研究基础与工作条件"}


def ref_order(res) -> list[str]:
    return list(res.cited)


def cite_text(text: str, num: dict, wdoi: dict) -> str:
    """L5 → [n]；连着写的 L3、L5 → [1,2]。DOI 换成 [n]（检索结果里的）。"""
    def doi(m):
        d = norm_doi(m.group(0))
        w = wdoi.get(d)
        return f"L{w['编号'][1:]}" if w else m.group(0)
    text = DOI_RE.sub(doi, text)

    def group(m):
        ids = LREF.findall(m.group(0))
        ns = sorted({num[i] for i in ids if i in num})
        return "[" + ",".join(map(str, ns)) + "]" if ns else m.group(0)
    one = f"(?:{LREF.pattern})(?![A-Za-z])"
    text = re.sub(rf"[（(]?\s*{one}(?:\s*[,，、;；]?\s*{one})*\s*[）)]?", group, text)
    return re.sub(r"\s+(\[\d)", r"\1", text)


def basis_note(p: dict, ctx, num: dict) -> str:
    parts = []
    mids = [t for t in p["依据"] if MID.fullmatch(t)]
    lids = [t for t in p["依据"] if re.fullmatch(r"L\d+", t)]
    if mids:
        shown = []
        for t in mids:
            m = ctx.mats.get(t)
            if m:
                tx = m["文本"].replace("\n", " ")
                shown.append(f"{t}（{m['文件']}）「{tx[:40]}{'…' if len(tx) > 40 else ''}」")
        parts.append("材料：" + "；".join(shown))
    if lids:
        parts.append("文献：" + "、".join(f"[{num[t]}]" if t in num else t for t in lids))
    if p.get("建议"):
        parts.append("起草时的建议，不是你材料里的，请确认或改成你自己的设计")
    if HOLE.search(p["文字"]):
        parts.append("有【待补充】，要你补")
    if not parts:
        parts.append("没有标依据")
    return "依据 — " + "；".join(parts)


def _set_cjk(doc):
    from docx.oxml.ns import qn
    from docx.shared import Pt

    for name in ("Normal", "Heading 1", "Heading 2", "Title"):
        st = doc.styles[name]
        if name == "Normal":
            st.font.size = Pt(12)
            st.font.name = "Times New Roman"
            st.paragraph_format.line_spacing = 1.5
        rpr = st.element.get_or_add_rPr()
        fonts = rpr.find(qn("w:rFonts"))
        if fonts is None:
            fonts = rpr.makeelement(qn("w:rFonts"), {})
            rpr.append(fonts)
        fonts.set(qn("w:eastAsia"), "宋体" if name == "Normal" else "黑体")


def _runs(p, text: str):
    from docx.enum.text import WD_COLOR_INDEX

    runs, pos = [], 0
    for m in HOLE.finditer(text):
        if m.start() > pos:
            runs.append(p.add_run(text[pos:m.start()]))
        r = p.add_run(m.group(0))
        r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        r.bold = True
        runs.append(r)
        pos = m.end()
    if pos < len(text):
        runs.append(p.add_run(text[pos:]))
    return runs


def write_docx(out: Path, d: dict, res, ctx) -> Path:
    from docx import Document
    from docx.shared import Pt, RGBColor

    num = {t: i for i, t in enumerate(ref_order(res), 1)}
    doc = Document()
    _set_cjk(doc)
    doc.core_properties.title = d.get("题目", "").strip()
    doc.add_heading(d.get("题目", "").strip(), level=0)   # 题目放最前面，别的工具读题目不会读成提示语
    p = doc.add_paragraph()
    r = p.add_run("AI 起草，需本人重写")
    r.bold = True
    r.font.size = Pt(16)
    r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
    p = doc.add_paragraph()
    r = p.add_run(NOTICE)
    r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
    p = doc.add_paragraph()
    r = p.add_run("每段右侧的批注写了这段的依据（来自你的哪段材料、哪篇检索文献，还是起草时的建议）。"
                  "核实改写后，可以在 Word「审阅 → 删除 → 删除文档中的所有批注」一次删掉。"
                  f"正文约 {res.chars} 字；【待补充】{len(res.holes)} 处，见「{HOLES_MD}」。")
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
    doc.add_page_break()
    comment_ok = hasattr(doc, "add_comment")
    for sec in res.sections:
        doc.add_heading(sec["标题"] or HEAD.get(sec["部分"], sec["部分"]), level=1)
        for para in sec["段落"]:
            text = cite_text(para["文字"], num, ctx.wdoi)
            sub = re.match(r"^\s*#{1,3}\s*(.+)$", text)
            if sub:
                doc.add_heading(sub.group(1).strip(), level=2)
                continue
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(24)
            runs = _runs(p, text)
            note = basis_note(para, ctx, num)
            if comment_ok and runs:
                try:
                    doc.add_comment(runs, text=note, author="起草助手", initials="AI")
                    continue
                except Exception:
                    comment_ok = False
            r = p.add_run(f"〔{note}〕")
            r.font.size = Pt(9)
            r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    if num:
        doc.add_heading("参考文献", level=1)
        p = doc.add_paragraph()
        r = p.add_run("以下文献来自 OpenAlex / Semantic Scholar 检索，只根据题目和摘要引用。请逐篇读原文，确认支持正文的说法后再保留，"
                      "格式按你所在领域的习惯调整。")
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
        for t, n in num.items():
            doc.add_paragraph(f"[{n}] {ref_full(ctx.wid[t])}")
    path = out / DOCX
    if path.exists():
        bak = out / ".cache" / "旧版"
        bak.mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, bak / f"申请书初稿_{time.strftime('%Y%m%d_%H%M%S')}.docx")
    doc.save(str(path))
    return path


def _cell(s) -> str:
    return str(s or "").replace("|", "／").replace("\n", " ")


def write_holes(out: Path, res, outline_res=None) -> Path:
    L = ["# 待补充清单", "", "初稿里黄色标出的【待补充】都在这里。这些是你的材料里没有、AI 不能替你编的内容：真实数据、你自己的成果、"
         "和导师课题的区别、工作条件等。补完后在「状态」一栏打勾。", ""]
    rows = list(dict.fromkeys(res.holes))
    if rows:
        L += ["| 序号 | 位置 | 要补什么 | 状态 |", "|---|---|---|---|"]
        L += [f"| {i} | {_cell(w)} | {_cell(h)} | ☐ |" for i, (w, h) in enumerate(rows, 1)]
    else:
        L += ["初稿里没有【待补充】。仍请逐段核对依据。"]
    if res.suggest:
        L += ["", "## 起草时的建议值（请确认或改成你的设计）", "",
              "研究方案里这些数字不是你材料里的，是起草时按常规做法提的建议。样本量要按预实验效应量估算，剂量、时间点按你的实验条件定。", "",
              "| 位置 | 建议值 | 状态 |", "|---|---|---|"]
        L += [f"| {_cell(w)} | {_cell(v)} | ☐ |" for w, v in dict.fromkeys(res.suggest)]
    if outline_res and outline_res.holes:
        extra = [x for x in dict.fromkeys(outline_res.holes) if x not in rows and x[0] == "缺的材料"]
        if extra:
            L += ["", "## 起草前就缺的材料", ""] + [f"- {h}" for _, h in extra]
    L += ["", f"生成时间：{time.strftime('%Y-%m-%d %H:%M')}", ""]
    path = out / HOLES_MD
    path.write_text("\n".join(L), encoding="utf-8")
    return path


def write_declaration(out: Path, search: dict, settings: dict) -> Path:
    qs = "；".join(f"「{q}」" for q in search.get("queries", []))
    L = ["# 生成式人工智能使用声明（草稿）", "",
         "> 基金委要求：借助生成式人工智能的，必须人工核实生成信息和参考文献的真实性和准确性，申请人对使用的生成内容负责，"
         "全面如实声明使用情况，并按国家有关规定对相关内容进行标识；不得使用由生成式人工智能直接生成的申请书。",
         "> 下面是按这次实际用法写的草稿。**请按你最后实际怎么用的改写**，填写位置和格式以申请书系统、依托单位的要求为准。",
         "", "---", "",
         "本申请书撰写过程中使用了生成式人工智能工具（【待补充：工具名称和模型】），用途如下：", "",
         f"1. 文献检索：以关键词 {qs or '【待补充：检索词】'} 检索 OpenAlex、Semantic Scholar 数据库，"
         f"整理 {search.get('起始年份', '')} 年以来的相关文献。所列参考文献均由申请人阅读原文核实。",
         "2. 结构梳理和初稿：根据申请人提供的研究设想、前期结果和已发表论文，生成提纲和部分章节的初稿，供申请人参考。"
         "初稿中的研究基础、前期数据均来自申请人提供的材料。",
         "3. 申请人对上述内容逐段核实，并【待补充：重写 / 大幅修改 / 删除了哪些部分】。科学问题、研究假说、研究方案由申请人确定，"
         "申请书最终文本由申请人本人撰写并负责。", "",
         "【待补充：如还用 AI 做了语言润色、翻译、作图等，照实补上】", "",
         "---", "", "写声明时注意：", "",
         "- 如实写，不要写成「仅用于润色」而实际用于起草。",
         "- 初稿只是起点。直接把初稿交上去，等于使用由生成式人工智能直接生成的申请书。", ""]
    path = out / DECL_MD
    path.write_text("\n".join(L), encoding="utf-8")
    return path


def write_selfcheck(out: Path, res, settings: dict) -> Path:
    kind = settings.get("项目类型", "")
    items = [
        "每一段都用自己的话重写过，不是在初稿上改几个字",
        f"【待补充】{len(res.holes)} 处全部补完，真实数据来自自己的实验记录",
        "研究基础里的论文、项目、成果、角色（第一作者 / 参与 / 主持）和数量都和实际一致",
        "正文的每个数字都核对过原始数据或原文献",
        f"参考文献 {len(res.cited)} 篇都读过原文，确实支持引用它的那句话；另外补了自己读过的关键文献",
        "用 Web of Science、PubMed、知网再查一遍近两年的相近工作，创新点没有被别人做过",
        "没有「国际首次」「填补空白」「国际领先」这类说法",
        "科学问题是一个要回答的问题，不是「建立平台 / 构建模型」",
        "研究目标、研究内容、研究方案一一对应，研究内容没有贪多",
        "研究方案写了分组、样本量（及估算依据）、对照、统计方法和可能的问题与替代方案",
    ]
    if kind in YOUTH:
        items.append("写清和导师课题的区别，体现自己的独立性")
    if res.suggest:
        items.append(f"研究方案里 {len(res.suggest)} 处起草时的建议值都按自己的设计确认或改过")
    items += ["正文不超过 30 页（导出 PDF 后看），图表清晰",
              "按实际情况写了生成式人工智能使用声明",
              "改完后用「自然基金申请书模拟函评」技能评一遍，按意见再改"]
    L = ["# 提交前自查清单", "", f"项目类型：{kind or '（未填）'}", ""] + [f"- [ ] {x}" for x in items] + \
        ["", "模拟函评只是提前找问题，不代表真实评审结果。", ""]
    path = out / SELF_MD
    path.write_text("\n".join(L), encoding="utf-8")
    return path
