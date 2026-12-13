"""专利无效分析：把一件专利的公开号发给 Hopkit 的专利服务，取权利要求、优先权日、审查时引用的文献，
再用一项独立权利要求检索优先权日之前公开的专利，整理成证据材料；由 AI 按材料写无效分析初稿，程序核对后出 Word。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  check               取专利、检索证据。每次约 ¥30，约 6～8 分钟；费用超过 ¥10，先停下等用户同意后加 --confirm
  build               核对 AI 写好的无效分析初稿（证据编号、公开号、绝对化说法、必需的几节），通过后出 Word（不扣费）
"""

from __future__ import annotations

import argparse
import base64
import json
import re
import sys
from datetime import date
from pathlib import Path

import zhiyan_cost
import zy_patent as zp
from zy_patent import UserError, cell

zp.UA = "zhiyan-patent-invalid/1.0"
MODEL = "patent-invalid"
PRICE = 30.0
MAX_NOTES = 2000
REQUIRED = ("目标专利概况", "技术特征拆分", "证据一览", "特征对比", "可能的无效理由", "还需要补充的工作")
NOTE = ("本初稿是专利检索加 AI 分析得出的参考，证据范围以专利数据库收录的为准，不保证穷尽；特征是否被公开、"
        "能否结合等判断是程序和 AI 给出的初步意见，不是专利代理师或律师出具的无效宣告请求书或法律意见。"
        "提无效宣告请求前，请找专业人士核对证据原文、公开日和理由。")
BANNED = [(re.compile(p), why) for p, why in (
    (r"应(?:当|该)?被?宣告(?:全部|部分)?无效", "下了法律结论"),
    (r"(?:必然|必定|肯定|一定|当然)(?:会被|能被|会|能)?(?:宣告)?(?:全部|部分)?无效", "下了法律结论"),
    (r"毫无疑问|稳赢|必胜|百分之百|100\s*%\s*(?:无效|成功)", "说得太绝对"),
    (r"(?:专利|权利要求\s*\d*)(?:已经|已)?(?:是|属于)无效的", "下了法律结论"),
)]
PN = re.compile(r"(?<![A-Za-z0-9])(?:CN|US|EP|WO|JP|KR|DE|FR|GB|TW|AU|CA|RU|IN)\s?\d{4,13}(?:[A-Z]\d?)?(?![A-Za-z0-9])")
DREF = re.compile(r"(?<![A-Za-z0-9])D(\d{1,2})(?!\d)")


def _norm_pn(s: str) -> str:
    return re.sub(r"\s", "", s or "").upper()


def _base_pn(s: str) -> str:
    m = re.match(r"^([A-Z]{2}\d{4,13})", _norm_pn(s))
    return m.group(1) if m else _norm_pn(s)


def patent_no(raw: str) -> str:
    s = re.sub(r"[\s,，\-]", "", raw or "").upper()
    if re.match(r"^ZL\d", s) or re.match(r"^CN\d{12}(\.[\dX])?$", s) or re.match(r"^\d{12}\.?[\dX]$", s):
        raise UserError(f"「{raw}」是申请号或专利号，请给公开号（如 CN108513681B，证书和公报上「公告号」那一栏）")
    if not re.match(r"^[A-Z]{2}\d{4,13}([A-Z]\d?)?$", s):
        raise UserError(f"「{raw}」不像公开号。请写成 CN108513681B、US10000000B2 这样")
    return s


def evidence(res: dict) -> list[dict]:
    """审查引用文献在前，检索到的在后；同一件去重，编号 D1、D2……"""
    out, seen = [], set()
    for c in res.get("cited") or []:
        if c.get("pn") and _base_pn(c["pn"]) not in seen:
            seen.add(_base_pn(c["pn"]))
            out.append({**c, "source": "审查引用"})
    for r in (res.get("search") or {}).get("references") or []:
        pn = r.get("pn") or r.get("patent_id") or ""
        if pn and _base_pn(pn) not in seen:
            seen.add(_base_pn(pn))
            out.append({**r, "pn": pn, "source": "检索"})
    for i, d in enumerate(out, 1):
        d["d"] = f"D{i}"
    return out


def material_md(res: dict, ev: list[dict], notes: str = "") -> str:
    t = res.get("target") or {}
    n = res.get("searched_claim")
    legal = "、".join((t.get("legal") or {}).get("status") or []) or "未知"
    lines = [f"# 目标专利：{t.get('pn', '')} {t.get('title', '')}", "",
             "| 项目 | 内容 |", "|---|---|",
             f"| 公开号 | {cell(t.get('pn'))} |", f"| 名称 | {cell(t.get('title'))} |",
             f"| 专利权人 | {cell('、'.join(t.get('assignees') or t.get('applicants') or [])) or '—'} |",
             f"| 申请号 | {cell(t.get('application_no')) or '—'} |", f"| 申请日 | {t.get('app_date') or '—'} |",
             f"| 优先权日（证据要早于这天公开） | {res.get('cutoff') or '—'} |",
             f"| 法律状态 | {cell(legal)} |", f"| 权利要求 | 共 {res.get('claim_count') or len(res.get('claims') or [])} 项，"
                                               f"被分析的是第 {n} 项（独立权利要求） |", ""]
    if t.get("abstract"):
        lines += ["## 摘要", "", str(t["abstract"]).strip(), ""]
    lines += ["## 权利要求", ""]
    for c in res.get("claims") or []:
        mark = "（独立，被分析）" if c.get("n") == n else ("（独立）" if c.get("independent") else "")
        lines.append(f"{c.get('n')}. {mark}{str(c.get('text') or '').strip()}")
    lines.append("")
    feats = (res.get("search") or {}).get("features") or []
    if feats:
        lines += [f"## 检索时从第 {n} 项拆出的技术特征（供参考）", ""]
        lines += [f"- {cell(f.get('text'))}" for f in feats]
        lines.append("")
    lines += ["# 证据（都在优先权日之前公开）", ""]
    if not ev:
        lines += ["没有找到优先权日之前公开的证据。", ""]
    for d in ev:
        who = "、".join(d.get("applicants") or [])
        lines += [f"## {d['d']}：{d.get('pn')} {d.get('title') or ''}", "",
                  f"来源：{'本专利审查时引用的文献' if d['source'] == '审查引用' else '用第 %s 项检索到' % n}；"
                  f"公开日 {d.get('pub_date') or '未知'}" + (f"；申请人 {who}" if who else ""), ""]
        if d.get("abstract"):
            lines += [f"摘要：{str(d['abstract']).strip()}", ""]
        if d.get("claims"):
            lines += ["权利要求（节选）：", "", str(d["claims"]).strip(), ""]
        fs = d.get("features") or []
        if fs:
            lines += ["检索服务对第 %s 项各特征的比对（程序判断，供参考）：" % n, ""]
            for f in fs:
                ok = "公开" if f.get("disclosed") else "未公开"
                ev_txt = f"；对应原文：{cell(f.get('evidence'))}" if f.get("evidence") else ""
                lines.append(f"- {cell(f.get('feature'))} → {ok}{ev_txt}")
            lines.append("")
    if notes:
        lines += ["# 用户补充（用户原话）", "", notes, ""]
    return "\n".join(lines)


def check(draft: str, ev: list[dict], target_pn: str, app_no: str = "") -> list[dict]:
    probs = []
    for sec in REQUIRED:
        if not re.search(rf"^##\s*[一二三四五六七八九十]*[、.．]?\s*{sec}", draft, re.M):
            probs.append({"level": "fail", "what": f"缺少「{sec}」一节", "fix": f"按格式补上「## {sec}」"})
    ids = {d["d"] for d in ev}
    bad_ids = sorted({f"D{m}" for m in DREF.findall(draft)} - ids, key=lambda x: int(x[1:]))
    if bad_ids:
        probs.append({"level": "fail", "what": f"引用了证据材料里没有的证据 {'、'.join(bad_ids)}",
                      "fix": f"证据只有 {'、'.join(sorted(ids, key=lambda x: int(x[1:]))) or '（没有）'}，删掉或改正"})
    known = {_base_pn(d["pn"]) for d in ev} | {_base_pn(target_pn), _base_pn(app_no)}
    strange = sorted({_norm_pn(p) for p in PN.findall(draft) if _base_pn(p) not in known})
    if strange:
        probs.append({"level": "fail", "what": f"提到了证据材料里没有的专利 {'、'.join(strange[:6])}",
                      "fix": "只能用证据材料里的 D1、D2……，删掉这些专利"})
    for pat, why in BANNED:
        m = pat.search(draft)
        if m:
            probs.append({"level": "fail", "what": f"「{m.group(0)}」{why}",
                          "fix": "改成「可以考虑主张」「有一定依据」「需进一步核实」这类说法"})
    if ev and not DREF.search(draft):
        probs.append({"level": "warn", "what": "全文没有引用任何证据编号", "fix": "特征对比和无效理由里写明用的是哪篇证据"})
    return probs


def cmd_doctor(a) -> int:
    return zp.doctor({MODEL: ("专利无效分析（检索部分）", PRICE)},
                     (("requests", "requests", "调用专利服务"), ("docx", "python-docx", "生成 Word")))


def cmd_check(a) -> int:
    pn = patent_no(a.patent)
    claim = 0
    if a.claim:
        m = re.fullmatch(r"\s*(?:第\s*)?(\d{1,3})(?:\s*项)?\s*", str(a.claim))
        if not m or not 0 < int(m.group(1)) <= 300:
            raise UserError(f"--claim「{a.claim}」看不懂，写独立权利要求的序号，如 1")
        claim = int(m.group(1))
    notes = (a.notes or "").strip()
    if len(notes) > MAX_NOTES:
        raise UserError(f"补充说明有 {len(notes)} 字，最多 {MAX_NOTES} 字")
    spec: dict = {"patent": pn, "lang": a.lang}
    if claim:
        spec["claim"] = claim
    out_dir = Path(a.out).expanduser().resolve() if a.out else Path.cwd()

    print(f"要分析的专利：{pn}，第 {claim or '1（不写就分析第 1 项）'} 项独立权利要求")
    print("会取这件专利的权利要求、优先权日、审查时引用的文献，再用这项权利要求检索优先权日之前公开的专利。")
    print(f"费用：每次约 {zhiyan_cost.money(PRICE)}（按次计费，从 Hopkit 余额扣；服务报错、没找到证据不扣费）。"
          "之后由你在对话里让 AI 写初稿，按 AI 的用量另算")
    key, _ = zp.resolve_key()
    before = zhiyan_cost.account(zp.BASE_URL, key)
    if not zhiyan_cost.check(PRICE, a.confirm, before):
        return 0
    if before and before["balance"] < PRICE:
        raise UserError("余额不够做一次检索，请先到 Hopkit 控制台充值")

    print("开始：取专利、补引用文献、检索优先权日之前的专利，约 6～8 分钟，请耐心等待，不要中断……", flush=True)
    res = zp.call(MODEL, spec, key, timeout=660)
    report = res.pop("report", None) or {}
    ev = evidence(res)
    t = res.get("target") or {}
    real = t.get("pn") or pn
    base = zp.safe_name(f"{real}{(t.get('title') or '')[:30]}")
    out_dir.mkdir(parents=True, exist_ok=True)
    files = []
    p = zp.unique(out_dir / f"{base}-证据材料.md")
    p.write_text(material_md(res, ev, notes) + "\n---\n\n" + NOTE + "\n", encoding="utf-8")
    files.append(p)
    if report.get("base64"):
        q = zp.unique(out_dir / f"{base}-现有技术检索报告.docx")
        q.write_bytes(base64.b64decode(report["base64"]))
        files.append(q)
    q = zp.unique(out_dir / f"{base}-检索结果.json")
    q.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    files.append(q)

    print(f"\n检索完成：{real} {t.get('title') or ''}；优先权日 {res.get('cutoff')}，分析第 {res.get('searched_claim')} 项。")
    print(f"证据 {len(ev)} 篇（审查引用 {sum(d['source'] == '审查引用' for d in ev)} 篇、"
          f"检索 {sum(d['source'] == '检索' for d in ev)} 篇），都是优先权日之前公开的：")
    for d in ev:
        print(f"  {d['d']} {d.get('pn')} {d.get('title') or ''}（{d.get('pub_date') or '公开日未知'}，{d['source']}）")
    print("生成的文件：")
    for f in files:
        print(f"  {f}")
    zp.report_cost(key, PRICE)
    print(f"\n下一步：读「{p.name}」，按 SKILL.md「写作要求」写无效分析初稿，存成 "
          f"{base}-无效分析初稿.md，再运行 build 核对并出 Word。")
    return 0


def _find_result(draft: Path, given: str | None) -> Path:
    if given:
        p = Path(given).expanduser().resolve()
        if not p.is_file():
            raise UserError(f"找不到「{given}」")
        return p
    stem = draft.name.split("-无效分析初稿")[0]
    cands = sorted(draft.parent.glob(f"{stem}-检索结果*.json")) or sorted(draft.parent.glob("*-检索结果*.json"))
    if not cands:
        raise UserError("初稿旁边没有找到「…-检索结果.json」。用 --result 指定 check 生成的检索结果文件")
    return cands[-1]


def cmd_build(a) -> int:
    draft_path = Path(a.draft).expanduser().resolve()
    if not draft_path.is_file():
        raise UserError(f"找不到初稿「{a.draft}」")
    res_path = _find_result(draft_path, a.result)
    try:
        res = json.loads(res_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        raise UserError(f"「{res_path.name}」读不出来，请用 check 生成的检索结果文件") from None
    draft = draft_path.read_text(encoding="utf-8").strip() + "\n"
    ev = evidence(res)
    t = res.get("target") or {}
    probs = check(draft, ev, t.get("pn") or "", t.get("application_no") or "")
    fails = [x for x in probs if x["level"] == "fail"]
    for x in probs:
        print(f"  [{'必须改' if x['level'] == 'fail' else '建议改'}] {x['what']}。怎么改：{x['fix']}")
    if fails:
        print(f"✗ 初稿有 {len(fails)} 处必须改的问题，改好后再运行 build。没有生成 Word。")
        return 1
    tail = ["## 说明", "", f"- 生成日期 {date.today().isoformat()}；证据都是优先权日（{res.get('cutoff')}）之前公开的专利。",
            f"- {NOTE}", ""]
    final = draft.rstrip() + "\n\n" + "\n".join(tail)
    if "## 说明" in draft:
        final = draft
    from zy_docx import md_to_docx
    out = zp.unique(draft_path.with_suffix(".docx"))
    md_to_docx(final, out, kind="resume")
    print(f"✓ 核对通过，已生成：{out}")
    print(NOTE)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="专利无效分析（检索部分按次从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    c = sub.add_parser("check", help="取专利、检索优先权日之前的证据，约 ¥30 / 次")
    c.add_argument("--patent", required=True, help="要分析的专利的公开号，如 CN108513681B（最好是授权公告号）")
    c.add_argument("--claim", help="分析第几项独立权利要求，默认第 1 项")
    c.add_argument("--notes", help="补充说明（可选，2000 字以内）：自己的产品、已知的现有技术、想重点看的特征")
    c.add_argument("--lang", choices=["cn", "en"], default="cn", help="检索报告语言，默认中文")
    c.add_argument("--out", help="结果放哪个文件夹，默认当前文件夹")
    c.add_argument("--confirm", action="store_true", help="程序停下请用户确认费用时，用户同意后加上")
    b = sub.add_parser("build", help="核对无效分析初稿并出 Word（不扣费）")
    b.add_argument("draft", help="AI 写好的「…-无效分析初稿.md」")
    b.add_argument("--result", help="check 生成的「…-检索结果.json」，默认在初稿旁边找")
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
