"""错题、练习的 Word：给孩子的不带答案，家长版带答案和讲解。题目先过 tch_spec 检查，排版照 tch_docx。"""
from __future__ import annotations

import re
from pathlib import Path


class UserError(Exception):
    pass


CAUSES = {
    "概念不清": "让孩子用自己的话说说这个概念，再举一个例子；说不清的回到课本那一页一起看",
    "计算失误": "让孩子把这题重算一遍，自己找出错的那一步；平时草稿写整齐，算完代回去验算",
    "审题不清": "读题时让孩子用笔圈出条件和问题，读完先说说题目要求什么",
    "没思路": "先问孩子「题目告诉了我们什么、要求什么」，画图或列表帮孩子找入手点，不急着讲方法",
    "方法不熟": "隔天找 3～5 道同类题练，练到不看提示也会做",
    "粗心": "和孩子一起找出具体是哪一步（抄错数、漏看条件、单位、符号），做完按这几条检查",
    "书写不规范": "让孩子照课本例题的格式，把步骤、单位、答句重写一遍",
    "时间不够": "在家限时做几道同类题，先做有把握的，难的先跳过",
    "待确认": "问问孩子当时是怎么想的，再改成上面具体的错因",
}
TYPE_MAP = {"应用": "计算", "应用题": "计算题", "解决问题": "计算", "口算": "计算", "解方程": "计算", "列式计算": "计算",
            "阅读": "简答", "阅读理解": "简答", "作文": "简答", "写话": "简答", "习作": "简答", "翻译": "简答", "改错": "简答",
            "连线": "简答", "默写": "填空", "单项选择": "选择", "完形填空": "选择"}
OPEN_TYPES = {"作文", "写话", "习作"}
QKEYS = {"题干": "stem", "选项": "options", "答案": "answer", "正确答案": "answer", "评分要点": "answer",
         "解析": "solution", "思路": "solution", "难度": "difficulty", "分值": "score", "check": "check", "复算": "check",
         "图": "figure", "图片": "figure"}


def is_open(d: dict) -> bool:
    return str(d.get("题型") or "").strip() in OPEN_TYPES


def to_ex(d: dict, qid: str) -> dict:
    t = str(d.get("题型") or "").strip()
    e = {"id": qid, "type": TYPE_MAP.get(t, t)}
    for k, v in d.items():
        if k in QKEYS and v not in (None, "", []):
            e.setdefault(QKEYS[k], v)
    return e


def _course(base: Path, title: str = "练习"):
    import tch_spec as ts
    return ts.Course(path=base / "练习.json", dir=base, course=title)


def make_ex(d: dict, qid: str, base: Path = Path(".")):
    import tch_spec as ts
    return ts._exercise(to_ex(d, qid), 1, _course(base))


_CN_KEYS = {"stem": "题干", "options": "选项", "answer": "答案", "solution": "解析", "type": "题型", "check.expr": "check",
            "difficulty": "难度", "score": "分值", "figure": "图"}


def cn_msg(s: str) -> str:
    s = str(s).replace("stem（题干）", "题干").replace("solution（解题过程）", "解析（解题过程）")
    s = s.replace("学生拿到答案才知道怎么做", "家长讲的时候才有依据").replace("问老师补上；生成的文件里黄色高亮", "补上").replace("问老师补上", "补上")
    s = s.replace("references/spec_format.md", "references/错题和练习题格式.md")
    s = s.replace("可用：选择、判断、填空、简答、计算、证明、分析、综合、论述、实验、编程",
                  "可用：选择、判断、填空、计算、应用、简答、阅读、作文、证明")
    s = re.sub(r"(?<![A-Za-z])(check\.expr|stem|options|answer|solution|type|difficulty|score|figure)(?![A-Za-z])",
               lambda m: _CN_KEYS[m[1]], s)
    return re.sub(r"(?<=[一-鿿]) (?=[一-鿿])", "", s)


def spec_check(items: list[tuple[str, dict]], base: Path, renderer, title="练习"):
    """返回（Course，[(级别, 问题, 位置, 说明, 怎么改)]）。"""
    import tch_spec as ts
    c = _course(base, title)
    finds = []
    for i, (qid, d) in enumerate(items, 1):
        try:
            if not isinstance(d, dict):
                raise ts.SpecError("要写成 {\"题型\": \"选择\", \"题干\": …}")
            c.exercises.append(ts._exercise(to_ex(d, qid), i, c))
        except ts.SpecError as e:
            msg = re.sub(r"^第 \d+ 道习题(?:（[^）]*）)?\s*", "", str(e))
            finds.append((ts.FAIL, "格式不对", qid, cn_msg(msg), "按 references/错题和练习题格式.md 改"))
    R = ts.check(c, renderer)
    for f in R.findings:
        finds.append((f.level, f.kind, f.where.replace("习题 ", ""), cn_msg(f.what), cn_msg(f.fix)))
    return c, finds


def answer_text(e) -> str:
    from tch_spec import choice_letters, judge_word
    if e.type == "判断题":
        return judge_word(e.answer)
    if e.type == "选择题":
        return choice_letters(e.answer)
    if e.type == "填空题" and len(e.blanks) > 1:
        return "；".join(f"（{k}）{b}" for k, b in enumerate(e.blanks, 1))
    return e.answer


def write_q(W, doc, e, num: int, with_answers: bool, base: Path, blanks: bool = True, open_: bool = False):
    import tch_docx as td
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt
    from tch_spec import BLANK
    indent = Pt(td.BODY_PT * 1.5)
    stem = e.stem
    if e.type == "判断题" and not BLANK.search(stem):
        stem = stem.rstrip() + "（　　）"
    elif e.type == "选择题" and not BLANK.search(stem) and not with_answers:
        stem = stem.rstrip() + "（　　）"
    lines = td._lines(stem) or [""]
    W.para(doc, f"{num}. {lines[0]}", first_indent=False, hanging=indent, keep=bool(e.options))
    for extra in lines[1:]:
        W.para(doc, extra, first_indent=False, left=indent)
    if e.figure:
        fp = Path(e.figure).expanduser()
        fp = fp if fp.is_absolute() else base / fp
        if fp.exists():
            q = doc.add_paragraph()
            td._fmt(q, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.0, before=3, after=3)
            q.add_run().add_picture(str(fp), height=Cm(4.0))
    td._options(W, doc, e, indent)
    if with_answers:
        labeled(W, doc, "评分要点" if open_ else "答案", answer_text(e) or "【待填写】")
        if e.solution:
            labeled(W, doc, "思路" if open_ else "解析", e.solution)
    elif blanks and e.type in ("计算题", "证明题", "综合题", "分析题", "简答题", "论述题"):
        for _ in range(10 if open_ else 4 if e.type == "简答题" else 6):
            doc.add_paragraph()


def labeled(W, doc, name: str, text: str):
    import tch_docx as td
    from docx.shared import Pt
    from tch_math import block_of
    indent = Pt(td.BODY_PT * 1.5)
    lines = td._lines(text)
    p = doc.add_paragraph()
    td._fmt(p, left=indent, line=1.5, keep=len(lines) > 1)
    W.runs(p, f"【{name}】", td.HEAD, td.BODY_PT, True)
    if lines and block_of(lines[0]) is None:
        W.runs(p, lines[0])
        lines = lines[1:]
    for s in lines:
        W.para(doc, s, first_indent=False, left=indent)


def grey(W, doc, text: str, center=False):
    import tch_docx as td
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    p = doc.add_paragraph()
    td._fmt(p, left=None if center else Pt(td.BODY_PT * 1.5), line=1.25, after=6,
            align=WD_ALIGN_PARAGRAPH.CENTER if center else None)
    W._r(p, text, td.BODY, td.SMALL, False, color="6B7280")


def kid_head(W, doc, title: str, note: str):
    W.title(doc, title, "日期：__________　用时：__________")
    grey(W, doc, note, center=True)


def ask_list(w: dict) -> list[str]:
    v = w.get("引导提问")
    if isinstance(v, str):
        v = re.split(r"[\n；;]+", v)
    return [str(x).strip() for x in v or [] if str(x).strip()]


def by_subject(ws: list[dict]) -> list[tuple[str, list[dict]]]:
    g: dict = {}
    for w in ws:
        g.setdefault(w.get("科目") or "未分科", []).append(w)
    return list(g.items())


def wrong_q(w: dict) -> dict:
    return {"题型": w.get("题型"), "题干": w.get("题干"), "选项": w.get("选项"),
            "答案": w.get("正确答案") or w.get("评分要点"), "思路": w.get("思路"), "check": w.get("check"), "图": w.get("图")}


def explain(W, doc, w: dict, child_answer=True):
    """家长看的讲解：孩子的答案、错因、思路、先问孩子、常见误区。"""
    if child_answer and w.get("孩子的答案"):
        labeled(W, doc, "孩子的答案", str(w["孩子的答案"]))
    if w.get("错因"):
        labeled(W, doc, "错因", "；".join(f"{c}（{CAUSES.get(c, '')}）" for c in w["错因"]))
    if w.get("思路"):
        labeled(W, doc, "思路", str(w["思路"]))
    asks = ask_list(w)
    if asks:
        labeled(W, doc, "先问孩子", "\n".join(f"{k}. {q}" for k, q in enumerate(asks, 1)))
    if w.get("常见误区"):
        labeled(W, doc, "常见误区", str(w["常见误区"]))


def sim_list(book: list[dict]) -> list[tuple[str, list[tuple[dict, int, dict]]]]:
    """重做中的错题配的同类题，按科目分组；同类练习.docx 和 家长讲解.docx 的题号都按这个顺序。"""
    act = [w for w in book if w.get("状态") != "已掌握" and w.get("同类题")]
    return [(s, [(w, j, q) for w in ws for j, q in enumerate(w["同类题"], 1)]) for s, ws in by_subject(act)]


def write_book_docx(W, path: Path, book: list[dict], today):
    import tch_docx as td
    doc = td.new_doc()
    act = sum(1 for w in book if w.get("状态") != "已掌握")
    W.title(doc, "错题本（家长版）", f"共 {len(book)} 道：重做中 {act} 道，已掌握 {len(book) - act} 道（{today}）")
    grey(W, doc, "带答案和讲解，家长看；给孩子做的在 同类练习.docx、今日重做.docx，不带答案。", center=True)
    num = 0
    for gi, (subj, ws) in enumerate(by_subject(book), 1):
        W.heading(doc, f"{td._cn(gi)}、{subj}")
        kp = None
        for w in sorted(ws, key=lambda w: w.get("知识点") or ""):
            if (w.get("知识点") or "") != kp:
                kp = w.get("知识点") or ""
                if kp:
                    W.heading(doc, kp, 2)
            num += 1
            e = make_ex(wrong_q(w), w["id"])
            write_q(W, doc, e, num, False, Path("."), blanks=False)
            labeled(W, doc, "评分要点" if is_open(w) else "正确答案", answer_text(e))
            explain(W, doc, w)
            state = "已掌握" if w.get("状态") == "已掌握" else f"下次重做 {w.get('下次重做')}"
            grey(W, doc, "｜".join(x for x in (w["id"], str(w.get("来源") or ""), f"错了 {w.get('错的次数', 1)} 次", state) if x))
    doc.save(str(path))


def write_sim_docx(W, path: Path, book: list[dict]) -> int:
    import tch_docx as td
    doc = td.new_doc()
    kid_head(W, doc, "同类练习", "先自己做，做完交给家长看。")
    num = 0
    for gi, (subj, qs) in enumerate(sim_list(book), 1):
        W.heading(doc, f"{td._cn(gi)}、{subj}")
        for w, j, q in qs:
            num += 1
            write_q(W, doc, make_ex(q, f"{w['id']}-{j}"), num, False, Path("."), open_=is_open(q))
    if not num:
        grey(W, doc, "现在没有要做的同类题。", center=True)
    doc.save(str(path))
    return num


def write_guide_docx(W, path: Path, book: list[dict], today):
    import tch_docx as td
    doc = td.new_doc()
    act = [w for w in book if w.get("状态") != "已掌握"]
    W.title(doc, "家长讲解", f"重做中的错题 {len(act)} 道（{today}）")
    grey(W, doc, "先看思路，用提问引导孩子自己想；答案集中在最后一节，讲完再对，不要直接给孩子抄。", center=True)
    for gi, (subj, ws) in enumerate(by_subject(act), 1):
        W.heading(doc, f"{td._cn(gi)}、{subj}")
        for k, w in enumerate(ws, 1):
            W.heading(doc, f"{w['id']}" + (f"｜{w['知识点']}" if w.get("知识点") else ""), 2)
            write_q(W, doc, make_ex(wrong_q(w), w["id"]), k, False, Path("."), blanks=False)
            explain(W, doc, w)
    W.heading(doc, "答案（讲完再对）")
    W.heading(doc, "错题", 2)
    for w in act:
        e = make_ex(wrong_q(w), w["id"])
        labeled(W, doc, w["id"] + ("评分要点" if is_open(w) else ""), answer_text(e))
    groups = sim_list(book)
    if groups:
        W.heading(doc, "同类练习（题号和 同类练习.docx 一样）", 2)
        num = 0
        for _, qs in groups:
            for w, j, q in qs:
                num += 1
                e = make_ex(q, f"{w['id']}-{j}")
                labeled(W, doc, f"第 {num} 题（对应 {w['id']}）" + ("评分要点" if is_open(q) else ""), answer_text(e))
                if e.solution:
                    labeled(W, doc, "解析", e.solution)
    doc.save(str(path))


def write_today(W, kid: Path, parent: Path, due: list[dict], day):
    import tch_docx as td
    for path, ans in ((kid, False), (parent, True)):
        doc = td.new_doc()
        if ans:
            W.title(doc, f"今日重做（家长版，{day}）")
            grey(W, doc, "先让孩子做 今日重做.docx，做完再对；错了先用「先问孩子」里的问题引导。", center=True)
        else:
            kid_head(W, doc, f"今日重做（{day}）", "以前做错的题，再自己做一遍。")
        num = 0
        for gi, (subj, ws) in enumerate(by_subject(due), 1):
            W.heading(doc, f"{td._cn(gi)}、{subj}")
            for w in ws:
                num += 1
                e = make_ex(wrong_q(w), w["id"])
                write_q(W, doc, e, num, False, Path("."), blanks=not ans, open_=is_open(w))
                if ans:
                    labeled(W, doc, "评分要点" if is_open(w) else "答案", answer_text(e))
                    explain(W, doc, w, child_answer=False)
                    grey(W, doc, f"{w['id']}｜错了 {w.get('错的次数', 1)} 次")
        doc.save(str(path))


def write_quiz(W, kid: Path, parent: Path, c, title: str, sub: str | None, opens: set):
    import tch_docx as td
    for path, ans in ((kid, False), (parent, True)):
        doc = td.new_doc()
        if ans:
            W.title(doc, title + "（家长版）", sub)
            grey(W, doc, "答案和解析，孩子做完再对。", center=True)
        else:
            W.title(doc, title, sub)
            grey(W, doc, "日期：__________　用时：__________", center=True)
        num = 0
        for gi, (typ, es) in enumerate(td.group_exercises(c), 1):
            W.heading(doc, f"{td._cn(gi)}、{typ}{td._score_text(es)}")
            for e in es:
                num += 1
                write_q(W, doc, e, num, ans, c.dir, open_=e.id in opens)
        doc.save(str(path))
