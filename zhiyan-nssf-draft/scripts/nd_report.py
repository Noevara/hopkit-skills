"""生成结果：课题论证活页初稿.docx（匿名，每段批注依据）、研究基础初稿.docx（申请书表三，实名）、
待补充清单.md、AI使用说明草稿.md、提交前自查清单.md。"""

from __future__ import annotations

import re
import shutil
import time
from pathlib import Path

from nd_check import HEAD, HOLE, MID, SHEET_PARTS, cite_order, project_text, render_text
from ns_import import work_full
from ns_sheet import LIMIT_INTRO, LIMIT_TOTAL

SHEET_DOCX = "课题论证活页初稿.docx"
BASIS_DOCX = "研究基础初稿.docx"
HOLES_MD = "待补充清单.md"
DECL_MD = "AI使用说明草稿.md"
SELF_MD = "提交前自查清单.md"
BANNER = "AI 起草的初稿，需本人逐段核实、重写，不能直接提交"
NOTICE = ("这是 AI 根据你提供的材料、导入的知网文献和同类项目起草的初稿，只是帮你理清思路、搭好结构的草稿。"
          "申报公告要求如实填写材料、保证真实准确，抄袭剽窃、弄虚作假的取消参评资格并 5 年内不得申报。"
          "请你逐段核实、用自己的话重写，补齐黄色标出的【待补充】，每篇参考文献读过原文再决定是否引用。")


def basis_note(p: dict, ctx, num: dict) -> str:
    parts = []
    ids = p.get("依据") or []
    mids = [t for t in ids if MID.fullmatch(t)]
    lids = [t for t in ids if re.fullmatch(r"L\d+", t)]
    pids = [t for t in ids if re.fullmatch(r"P\d+", t)]
    if mids:
        shown = []
        for t in mids:
            m = ctx.mats.get(t)
            if m:
                tx = m["文本"].replace("\n", " ")
                shown.append(f"{t}（{m['文件']}）「{tx[:40]}{'…' if len(tx) > 40 else ''}」")
        parts.append("材料：" + "；".join(shown))
    if lids:
        parts.append("文献：" + "、".join(f"[{num[t]}]" if t in num else work_full(ctx.wid[t])[:40] if t in ctx.wid else t
                                          for t in lids))
    if pids:
        parts.append("同类项目：" + "、".join(project_text(ctx.pid[t]) if t in ctx.pid else t for t in pids))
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


def _new_doc(title: str):
    """页眉放红字提醒（每页都有）；正文第一段就是课题名称，别的工具读活页不会把提醒算进字数。"""
    from docx import Document
    from docx.shared import Pt, RGBColor

    doc = Document()
    _set_cjk(doc)
    doc.core_properties.title = title
    hp = doc.sections[0].header.paragraphs[0]
    r = hp.add_run(BANNER)
    r.bold = True
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
    return doc


def _comment(doc, runs, note: str, state: dict, p):
    from docx.shared import Pt, RGBColor

    if state["ok"] and runs:
        try:
            doc.add_comment(runs, text=note, author="起草助手", initials="AI")
            return
        except Exception:
            state["ok"] = False
    r = p.add_run(f"〔{note}〕")
    r.font.size = Pt(9)
    r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)


def _backup(path: Path, out: Path):
    if path.exists():
        bak = out / ".cache" / "旧版"
        bak.mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, bak / f"{path.stem}_{time.strftime('%Y%m%d_%H%M%S')}{path.suffix}")


def _body(doc, paras, ctx, num, state, render=True):
    from docx.shared import Pt

    for para in paras:
        text = render_text(para["文字"], num, ctx) if render else para["文字"]
        sub = re.match(r"^\s*#{1,3}\s*(.+)$", text)
        if sub:
            doc.add_heading(sub.group(1).strip(), level=2)
            continue
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(24)
        _comment(doc, _runs(p, text), basis_note(para, ctx, num), state, p)


def write_sheet_docx(out: Path, d: dict, res, ctx) -> Path:
    """活页：课题名称 + 六部分（标题照官方提纲「1. [选题说明]」）+ 参考文献。正文段落和 nd_check.sheet_units 一致。"""
    title = res.title
    num = {t: i for i, t in enumerate(cite_order(res.sections, ctx.wid), 1)}
    doc = _new_doc(title)
    doc.add_heading(f"课题名称：{title}", level=0)
    state = {"ok": hasattr(doc, "add_comment")}
    first = None
    for part in SHEET_PARTS:
        h = doc.add_heading(HEAD[part], level=1)
        first = first or h
        for sec in res.sections:
            if sec["部分"] == part:
                _body(doc, sec["段落"], ctx, num, state)
    if state["ok"] and first is not None and first.runs:
        intro = res.sheet.parts.get("选题说明", {}).get("正文字数", 0) if res.sheet else 0
        try:
            doc.add_comment(first.runs, author="起草助手", initials="AI",
                            text=f"{NOTICE}每段的批注写了依据（来自哪段材料、哪篇文献、哪个同类项目，还是起草时的建议）。"
                                 f"核实改写后，在 Word「审阅 → 删除 → 删除文档中的所有批注」一次删掉。"
                                 f"程序估的论证字数约 {res.words}（上限 {LIMIT_TOTAL}），选题说明约 {intro}（上限 {LIMIT_INTRO}），"
                                 f"【待补充】{len(res.holes)} 处，见「{HOLES_MD}」。")
        except Exception:
            pass
    h = doc.add_heading(HEAD["参考文献"], level=1)
    if state["ok"] and h.runs:
        try:
            doc.add_comment(h.runs, author="起草助手", initials="AI",
                            text="以下文献来自知网导入或 OpenAlex / Semantic Scholar 检索，只根据题目和摘要引用。请逐篇读原文，"
                                 "确认支持正文的说法后再保留；另外补上你自己读过的关键文献，格式按学科习惯调整。")
        except Exception:
            pass
    for t, n in num.items():
        doc.add_paragraph(f"[{n}] {work_full(ctx.wid[t])}")
    path = out / SHEET_DOCX
    _backup(path, out)
    doc.save(str(path))
    return path


def write_basis_docx(out: Path, d: dict, res, ctx) -> Path | None:
    from docx.shared import Pt, RGBColor

    paras = [p for s in res.sections if s["部分"] == "研究基础" for p in s["段落"]]
    if not paras:
        return None
    doc = _new_doc(res.title)
    doc.add_heading(HEAD["研究基础"], level=0)
    p = doc.add_paragraph()
    r = p.add_run(f"课题名称：{res.title}。这部分填在申请书表三（实名），不放进活页。前期成果限报 5 项，注明作者、成果名称、形式、"
                  "发表刊物或出版社、时间；与本课题无关的不填，合作成果注明作者排序。以博士论文或博士后出站报告为基础申报的，"
                  "写清联系和区别，预期成果与原论文重复不超过 60%。以上以当年申报公告和申请书为准。")
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
    state = {"ok": hasattr(doc, "add_comment")}
    _body(doc, paras, ctx, {}, state, render=False)
    path = out / BASIS_DOCX
    _backup(path, out)
    doc.save(str(path))
    return path


def _cell(s) -> str:
    return str(s or "").replace("|", "／").replace("\n", " ")


def write_holes(out: Path, res, outline_res=None) -> Path:
    L = ["# 待补充清单", "", NOTICE, "",
         "初稿里黄色标出的【待补充】都在这里。这些是你的材料里没有、AI 不能替你编的内容：调研数据和资料来源、你自己的成果、"
         "同类项目对照、和博士论文的关系等。补完后在「状态」一栏打勾。", ""]
    rows = list(dict.fromkeys(res.holes))
    if rows:
        L += ["| 序号 | 位置 | 要补什么 | 状态 |", "|---|---|---|---|"]
        L += [f"| {i} | {_cell(w)} | {_cell(h)} | ☐ |" for i, (w, h) in enumerate(rows, 1)]
    else:
        L += ["初稿里没有【待补充】。仍请逐段核对依据。"]
    if res.suggest:
        L += ["", "## 起草时的建议（请确认或改成你的设计）", "",
              "研究内容、预期成果里这些数字和安排不是你材料里的，是起草时按常规做法提的建议。调研地点、样本量、访谈人数、"
              "进度安排要按你的实际条件定。", "",
              "| 位置 | 建议 | 状态 |", "|---|---|---|"]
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
    files = "；".join(f"「{x['文件']}」" for x in search.get("imports", []))
    L = ["# 生成式人工智能使用情况说明（草稿）", "",
         "> 2026 年国家社科基金申报公告没有单列 AI 条款，但要求如实填写材料、保证申请信息真实准确，抄袭剽窃、弄虚作假按纪律处理。"
         "所在单位、省社科管理部门或当年公告要求说明 AI 使用情况的，可以参考这份草稿；**请按你最后实际怎么用的改写**。"
         "没有要求的，这份留作自己的记录。",
         "", "---", "",
         "本课题申报材料撰写过程中使用了生成式人工智能工具（【待补充：工具名称和模型】），用途如下：", "",
         f"1. 文献整理：申请人从知网导出文献（{files or '【待补充：导出文件】'}），"
         + (f"并以关键词 {qs} 检索 OpenAlex、Semantic Scholar 数据库，" if qs else "")
         + "由工具整理成清单。所列参考文献均由申请人阅读原文核实。",
         "2. 结构梳理和初稿：根据申请人提供的研究设想和前期成果，生成课题论证提纲和部分段落的初稿，供申请人参考。"
         "研究基础均来自申请人提供的材料。",
         "3. 申请人对上述内容逐段核实，并【待补充：重写 / 大幅修改 / 删除了哪些部分】。选题、研究框架和研究计划由申请人确定，"
         "申报材料最终文本由申请人本人撰写并负责。", "",
         "【待补充：如还用 AI 做了语言润色、翻译、作图等，照实补上】", "",
         "---", "", "注意：", "",
         "- 如实写，不要写成「仅用于润色」而实际用于起草。",
         "- 初稿只是起点，直接把初稿交上去，不是申请人本人撰写的申报材料。", ""]
    path = out / DECL_MD
    path.write_text("\n".join(L), encoding="utf-8")
    return path


def write_selfcheck(out: Path, res, settings: dict) -> Path:
    kind = settings.get("项目类别", "")
    items = [
        "每一段都用自己的话重写过，不是在初稿上改几个字",
        f"【待补充】{len(res.holes)} 处全部补完，调研资料和数据来自自己的真实记录",
        "活页里没有任何能透露身份的信息：姓名、单位、「我校 / 我院 / 我省」、批准号、带刊名或年份的本人成果、导师",
        "课题名称和申请书一致，不超过 40 字（含标点），没有副标题，不是直接照搬《重点研究方向》",
        f"用 Word「审阅 → 字数统计」核过：论证不超过 {LIMIT_TOTAL} 字（含图表），选题说明不超过 {LIMIT_INTRO} 字",
        "选题依据对照了国家社科基金同类项目（项目数据库按关键词查近五年立项），写清了独到的学术价值和应用价值",
        f"参考文献 {len(res.cited)} 篇都读过原文，确实支持引用它的那句话；另外补了自己读过的关键文献",
        "没有「首次」「填补空白」「国内领先」这类说法，也没有承诺获得批示、被采纳",
        "主要目标、重点难点、框架提纲一一对应；难点写的是研究本身难在哪，不是「数据难获取」",
        "研究计划年限符合研究类型（基础研究一般 3—5 年，应用研究一般 2—3 年），预期成果形式和申请书勾选的一致",
        "研究基础（表三）的成果、角色（独著 / 合著排序 / 参与）、刊物、时间、项目结项情况都和实际一致，前期成果不超过 5 项",
    ]
    if kind == "西部":
        items.append("活页写清了课题怎样立足西部地区实际和优势")
    if res.suggest:
        items.append(f"研究内容、预期成果里 {len(res.suggest)} 处起草时的建议都按自己的设计确认或改过")
    items += ["按单位和当年公告的要求，如实说明了 AI 使用情况",
              "改完后用「社科基金申请书模拟评审」技能评一遍，按意见再改"]
    L = ["# 提交前自查清单", "", f"项目类别：{kind or '（未填）'}　研究类型：{settings.get('研究类型') or '（未填）'}", ""] + \
        [f"- [ ] {x}" for x in items] + ["", "模拟评审只是提前找问题，不代表真实评审结果。", ""]
    path = out / SELF_MD
    path.write_text("\n".join(L), encoding="utf-8")
    return path

