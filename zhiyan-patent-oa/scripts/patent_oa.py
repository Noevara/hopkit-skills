"""审查意见答复：读审查意见通知书，找出对比文件的公开号，发给 Hopkit 的专利服务取这些对比文件的著录项、摘要、权利要求，
和通知书、本申请文件一起整理成答复材料；由 AI 按材料写答复初稿，程序核对后出 Word。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  check               读通知书和申请文件、取对比文件（每次约 ¥5，约半分钟）；通知书里没有专利对比文件的不取、不扣费
  build               核对 AI 写好的答复初稿（对比文件编号、公开号、绝对化说法、必需的几节），通过后出 Word（不扣费）
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date
from pathlib import Path

import zhiyan_cost
import zy_patent as zp
from zy_patent import UserError, cell

zp.UA = "zhiyan-patent-oa/1.0"
MODEL = "patent-oa"
PRICE = 5.0
OA_CITED = 6            # 一次最多取几篇对比文件（和服务端一致）
MAX_NOTICE = 30000
MAX_APP = 40000
MAX_NOTES = 2000
MIN_NOTICE = 80
DOCS = (".pdf", ".docx", ".txt", ".md")
REQUIRED = ("审查意见要点", "对比文件要点", "区别特征分析", "修改建议", "意见陈述书草稿", "需要申请人确认的事项")
NOTE = ("本初稿是程序取对比文件加 AI 分析得出的参考：区别特征、修改方案和意见陈述都是初步意见，修改是否超出原申请记载的范围、"
        "技术效果有没有依据都要逐条核对；不是专利代理师出具的答复文件，也不保证能授权。正式提交前请找专利代理师审核，"
        "并留意通知书写明的答复期限。")
BANNED = [(re.compile(p), why) for p, why in (
    (r"(?:一定|肯定|必然|必定|保证|确保)(?:能|会|可以|能够)?(?:获得|得到|顺利)?(?:授权|通过审查|被授予专利权)", "说得太绝对"),
    (r"毫无疑问|百分之百|100\s*%\s*(?:授权|通过)|稳过|稳拿", "说得太绝对"),
)]
PUB_TEXT = re.compile(r"(?<![A-Za-z])(CN|US|EP|WO|JP|KR|DE|FR|GB|TW|AU|CA|RU|IN)[ \t]?"
                      r"(\d{4}/\d{4,7}|\d{1,3}(?:,\d{3}){2,3}|\d{4,13})[ \t]?([A-Z]\d?)?(?![A-Za-z0-9])", re.I)
PUB = re.compile(r"^([A-Z]{2})(\d{4,13})([A-Z]\d?)?$")
DREF = re.compile(r"(?<![A-Za-z0-9])D(\d{1,2})(?!\d)")
CREF = re.compile(r"对比文件\s*(\d{1,2})(?!\d)")
LABEL = re.compile(r"(?:对比文件|D)\s*(\d{1,2})(?!\d)[^\dA-Za-z]{0,12}$")
APPNO = re.compile(r"申请号[^\d\n]{0,6}(\d{12}\.?[\dX]|\d{8,9}\.?[\dX])")
NAME = re.compile(r"发明(?:创造)?名称[：:\s]*([^\n\r]{2,40})")


def _base_pn(s: str) -> str:
    s = re.sub(r"\s", "", s or "").upper()
    m = re.match(r"^([A-Z]{2}\d{4,13})", s)
    return m.group(1) if m else s


def pub_matches(text: str) -> list[tuple[str, int]]:
    """文字里的公开号和位置：容得下「CN 103035653 A」「US 9,000,000 B2」「WO 2015/123456 A1」；申请号、专利号不算。"""
    out = []
    for m in PUB_TEXT.finditer(str(text or "")):
        s = re.sub(r"[\s,，/\-]", "", m.group(1) + m.group(2) + (m.group(3) or "")).upper()
        if re.match(r"^CN\d{12}(\.[\dX])?$", s) or not PUB.match(s):
            continue
        out.append((s, m.start()))
    return out


def notice_refs(text: str, limit: int = 20) -> list[tuple[int, str]]:
    """通知书里的对比文件：[(编号, 公开号)]，按编号排。公开号前面写了「对比文件 2」「D2」的用这个编号，
    没写的接着往后编；一个都没标的按出现先后编 1、2……"""
    seen, rows = set(), []
    for pn, at in pub_matches(text):
        if pn in seen:
            continue
        seen.add(pn)
        m = LABEL.search(text[max(0, at - 25):at])
        rows.append([pn, int(m.group(1)) if m and 0 < int(m.group(1)) <= 50 else 0])
        if len(rows) >= limit:
            break
    used: set[int] = set()
    for r in rows:
        if r[1] in used:
            r[1] = 0
        used.add(r[1])
    nxt = max(used | {0}) + 1
    for r in rows:
        if not r[1]:
            r[1], nxt = nxt, nxt + 1
    return sorted((n, pn) for pn, n in rows)


def refs_md(refs: list[tuple[int, str]], docs: dict) -> str:
    lines = ["# 对比文件（编号和通知书里的对比文件编号一致）", ""]
    if not refs:
        lines += ["通知书里没有找到专利对比文件的公开号（可能只有清楚、支持等问题，或者对比文件是论文等非专利文献）。", ""]
    for i, (n, pn) in enumerate(refs):
        d = docs.get(pn)
        if not d:
            why = f"一次最多取 {OA_CITED} 篇，这篇没有取" if i >= OA_CITED else "没有查到全文"
            lines += [f"## D{n}（对比文件 {n}）：{pn}", "", f"{why}，只能按通知书里审查员的描述。", ""]
            continue
        who = "、".join(d.get("applicants") or [])
        lines += [f"## D{n}（对比文件 {n}）：{d.get('pn') or pn} {d.get('title') or ''}", "",
                  f"公开日 {d.get('pub_date') or '未知'}" + (f"；申请人 {who}" if who else ""), ""]
        if d.get("abstract"):
            lines += [f"摘要：{str(d['abstract']).strip()}", ""]
        if d.get("claims"):
            lines += ["权利要求（节选）：", "", str(d["claims"]).strip(), ""]
    return "\n".join(lines)


def material_md(notice: str, app: list[tuple[str, str]], refs: list[tuple[int, str]], docs: dict, notes: str = "") -> str:
    lines = ["# 审查意见通知书（原文）", "", notice.strip(), "", "# 本申请（用户提供）", ""]
    for name, text in app:
        lines += [f"## 申请文件「{name}」的文字", "", text.strip(), ""]
    lines += [refs_md(refs, docs)]
    if notes:
        lines += ["# 用户的想法（用户原话，只作线索）", "", notes, ""]
    return "\n".join(lines)


def check(draft: str, refs: list[tuple[int, str]], known_text: str) -> list[dict]:
    """返回问题：[{level: fail / warn, what, fix}]。known_text 是通知书、申请文件和对比文件材料，里面出现过的公开号都算有来源。"""
    probs = []
    for sec in REQUIRED:
        if not re.search(rf"^##\s*[一二三四五六七八九十]*[、.．]?\s*{sec}", draft, re.M):
            probs.append({"level": "fail", "what": f"缺少「{sec}」一节", "fix": f"按格式补上「## {sec}」"})
    ids = {n for n, _ in refs}
    bad = sorted({int(x) for x in DREF.findall(draft) + CREF.findall(draft)} - ids)
    if bad:
        have = "、".join(f"D{n}" for n in sorted(ids)) or "（没有）"
        probs.append({"level": "fail", "what": f"引用了材料里没有的对比文件 {'、'.join(f'D{n}' for n in bad)}",
                      "fix": f"对比文件只有 {have}，删掉或改正"})
    known = {_base_pn(pn) for pn, _ in pub_matches(known_text)}
    strange = sorted({pn for pn, _ in pub_matches(draft) if _base_pn(pn) not in known})
    if strange:
        probs.append({"level": "fail", "what": f"提到了材料里没有的专利 {'、'.join(strange[:6])}",
                      "fix": "只能用通知书里的对比文件，删掉这些专利"})
    for pat, why in BANNED:
        m = pat.search(draft)
        if m:
            probs.append({"level": "fail", "what": f"「{m.group(0)}」{why}",
                          "fix": "改成「申请人认为……」「有一定依据」「需进一步核实」这类说法"})
    m = re.search(r"^##\s*[一二三四五六七八九十]*[、.．]?\s*意见陈述书草稿\s*$(.*?)(?=^##\s|\Z)", draft, re.M | re.S)
    if m and len(m.group(1).strip()) < 200:
        probs.append({"level": "warn", "what": "意见陈述书草稿太短", "fix": "针对审查员的每条意见逐一回应，写出区别特征和技术效果"})
    if refs and not (DREF.search(draft) or CREF.search(draft)):
        probs.append({"level": "warn", "what": "全文没有引用任何对比文件编号", "fix": "区别特征分析和意见陈述里写明说的是哪篇对比文件"})
    return probs


def read_doc(file: str, what: str, limit: int) -> tuple[str, str]:
    """读通知书 / 申请文件：PDF（文字版）、Word（.docx）、txt、md。返回（文件名, 文字）。"""
    p = Path(file).expanduser().resolve()
    if not p.is_file():
        raise UserError(f"找不到{what}「{file}」。请告诉我文件的准确位置")
    ext = p.suffix.lower()
    if ext == ".doc":
        raise UserError(f"{what}「{p.name}」是旧版 .doc，请另存为 .docx 再给我")
    if ext not in DOCS:
        raise UserError(f"{what}「{p.name}」不支持，请给 PDF、.docx、.txt 或 .md")
    if ext == ".pdf":
        import zy_pdftext
        try:
            text = "\n".join(zy_pdftext.pdf_pages(p))
        except zy_pdftext.PdfError as e:
            raise UserError(f"{what}「{p.name}」：{e}") from None
        if len(re.sub(r"\s", "", text)) < 20:
            raise UserError(f"{what}「{p.name}」是扫描件，读不出文字。请把文字识别出来存成 txt（AI 可以直接看图识别），"
                            "再用 txt 运行")
    else:
        text, _ = zp.read_text(None, str(p))
    if not text.strip():
        raise UserError(f"{what}「{p.name}」里没有文字")
    return p.name, text.strip()[:limit]


def cmd_doctor(a) -> int:
    return zp.doctor({MODEL: ("审查意见答复（取对比文件）", PRICE)},
                     (("requests", "requests", "调用专利服务"), ("docx", "python-docx", "读写 Word"),
                      ("pypdfium2", "pypdfium2", "读 PDF")))


def cmd_check(a) -> int:
    notes = (a.notes or "").strip()
    if len(notes) > MAX_NOTES:
        raise UserError(f"补充说明有 {len(notes)} 字，最多 {MAX_NOTES} 字")
    cited = (a.cited or "").strip()
    if cited and not pub_matches(cited):
        raise UserError("--cited 里没有看懂的公开号，请写成 CN103035653A、US9000000B2 这样，多篇用逗号隔开")
    notice = "\n\n".join(read_doc(f, "通知书", MAX_NOTICE)[1] for f in a.notice)[:MAX_NOTICE]
    if len(notice.strip()) < MIN_NOTICE:
        raise UserError("通知书的文字太少，请给审查意见通知书全文（PDF、Word 或 txt）")
    if not a.app:
        raise UserError("请用 --app 给出本申请现在的权利要求书（最好再加说明书），修改建议要以它们为依据")
    app, left = [], MAX_APP
    for f in a.app:
        if left <= 0:
            break
        name, text = read_doc(f, "申请文件", left)
        app.append((name, text))
        left -= len(text)
    refs = notice_refs(cited) if cited else notice_refs(notice)
    out_dir = Path(a.out).expanduser().resolve() if a.out else Path.cwd()
    m = APPNO.search(notice)
    appno = m.group(1) if m else ""
    m = NAME.search(notice)
    title = cell(m.group(1)).split(" ")[0] if m else ""
    stem = zp.safe_name(f"{appno}{title[:30]}" or "审查意见答复", 50)

    docs: dict = {}
    missing: list[str] = []
    key = None
    if refs:
        print("通知书里的对比文件：" + "；".join(f"D{n} {pn}" for n, pn in refs))
        if len(refs) > OA_CITED:
            print(f"一次最多取 {OA_CITED} 篇，取前 {OA_CITED} 篇，其余只按通知书里的描述")
        print(f"会取这些对比文件的著录项、摘要、权利要求。费用：每次约 {zhiyan_cost.money(PRICE)}（按次计费，从 Hopkit 余额扣；"
              "服务报错、一篇都没查到不扣费）。之后由你在对话里让 AI 写初稿，按 AI 的用量另算")
        key, _ = zp.resolve_key()
        before = zhiyan_cost.account(zp.BASE_URL, key)
        if not zhiyan_cost.check(PRICE, a.confirm, before):
            return 0
        if before and before["balance"] < PRICE:
            raise UserError("余额不够取一次对比文件，请先到 Hopkit 控制台充值")
        asked = [pn for _, pn in refs[:OA_CITED]]
        print("开始取对比文件，约半分钟……", flush=True)
        try:
            res = zp.call(MODEL, {"cited": asked}, key, timeout=240)
        except UserError as e:
            if not str(e).startswith("没有查到这几篇对比文件"):
                raise
            print(f"{e}。接着按通知书里审查员的描述整理材料。")
            res = {"cited": [], "missing": asked}
        docs = {d.get("query") or d.get("pn"): d for d in res.get("cited") or [] if isinstance(d, dict)}
        missing = [str(x) for x in res.get("missing") or []]
    else:
        print("通知书里没有专利对比文件的公开号（可能只有清楚、支持等问题），不用取对比文件，不扣费。")

    material = material_md(notice, app, refs, docs, notes)
    out_dir.mkdir(parents=True, exist_ok=True)
    p = zp.unique(out_dir / f"{stem}-答复材料.md")
    p.write_text(material + "\n---\n\n" + NOTE + "\n", encoding="utf-8")
    q = zp.unique(out_dir / f"{stem}-取文结果.json")
    q.write_text(json.dumps({"appno": appno, "title": title, "refs": refs, "docs": docs, "missing": missing,
                             "known": material}, ensure_ascii=False, indent=1), encoding="utf-8")

    print(f"\n整理完成：{appno} {title}")
    if refs:
        head = f"对比文件 {len(refs)} 篇，取到全文 {len(docs)} 篇"
        print(head + (f"（没查到 {'、'.join(missing)}）" if missing else ""))
    print("生成的文件：")
    for f in (p, q):
        print(f"  {f}")
    if key:
        zp.report_cost(key, PRICE)
    print(f"\n下一步：读「{p.name}」，按 SKILL.md「写作要求」写答复初稿，存成 {stem}-审查意见答复初稿.md，"
          "再运行 build 核对并出 Word。")
    return 0


def _find_result(draft: Path, given: str | None) -> Path:
    if given:
        p = Path(given).expanduser().resolve()
        if not p.is_file():
            raise UserError(f"找不到「{given}」")
        return p
    stem = draft.name.split("-审查意见答复初稿")[0]
    cands = sorted(draft.parent.glob(f"{stem}-取文结果*.json")) or sorted(draft.parent.glob("*-取文结果*.json"))
    if not cands:
        raise UserError("初稿旁边没有找到「…-取文结果.json」。用 --result 指定 check 生成的取文结果文件")
    return cands[-1]


def cmd_build(a) -> int:
    draft_path = Path(a.draft).expanduser().resolve()
    if not draft_path.is_file():
        raise UserError(f"找不到初稿「{a.draft}」")
    res_path = _find_result(draft_path, a.result)
    try:
        res = json.loads(res_path.read_text(encoding="utf-8"))
        refs = [(int(n), str(pn)) for n, pn in res.get("refs") or []]
    except (OSError, ValueError, TypeError):
        raise UserError(f"「{res_path.name}」读不出来，请用 check 生成的取文结果文件") from None
    draft = draft_path.read_text(encoding="utf-8").strip() + "\n"
    probs = check(draft, refs, res.get("known") or "")
    fails = [x for x in probs if x["level"] == "fail"]
    for x in probs:
        print(f"  [{'必须改' if x['level'] == 'fail' else '建议改'}] {x['what']}。怎么改：{x['fix']}")
    if fails:
        print(f"✗ 初稿有 {len(fails)} 处必须改的问题，改好后再运行 build。没有生成 Word。")
        return 1
    docs = res.get("docs") or {}
    tail = ["## 说明", "", f"- 生成日期 {date.today().isoformat()}；对比文件 {len(refs)} 篇，程序取到全文的 {len(docs)} 篇，"
            "其余只按通知书里的描述。", f"- {NOTE}", ""]
    final = draft if "## 说明" in draft else draft.rstrip() + "\n\n" + "\n".join(tail)
    from zy_docx import md_to_docx
    out = zp.unique(draft_path.with_suffix(".docx"))
    md_to_docx(final, out, kind="resume")
    print(f"✓ 核对通过，已生成：{out}")
    print(NOTE)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="审查意见答复（取对比文件按次从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    c = sub.add_parser("check", help="读通知书和申请文件、取对比文件，约 ¥5 / 次")
    c.add_argument("--notice", action="append", required=True, help="审查意见通知书（PDF、.docx、.txt），可以给多次")
    c.add_argument("--app", action="append", help="本申请的权利要求书、说明书（PDF、.docx、.txt），可以给多次")
    c.add_argument("--cited", help="对比文件公开号（可选，不写就从通知书里找），如 \"CN103035653A, US9000000B2\"")
    c.add_argument("--notes", help="用户的想法（可选，2000 字以内）：想怎么改、能接受的保护范围、有没有实验数据")
    c.add_argument("--out", help="结果放哪个文件夹，默认当前文件夹")
    c.add_argument("--confirm", action="store_true", help="程序停下请用户确认费用时，用户同意后加上")
    b = sub.add_parser("build", help="核对答复初稿并出 Word（不扣费）")
    b.add_argument("draft", help="AI 写好的「…-审查意见答复初稿.md」")
    b.add_argument("--result", help="check 生成的「…-取文结果.json」，默认在初稿旁边找")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "check": cmd_check, "build": cmd_build}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 2
    except KeyboardInterrupt:
        print("已中断。已经提交的话可能已扣费，请到 Hopkit 控制台「使用日志」查看。")
        return 3


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
