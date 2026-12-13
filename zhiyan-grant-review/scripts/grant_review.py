"""自然基金申请书模拟函评（国家自然科学基金面上、青年 A / B / C 类、地区）：先做申请资格自查，再读申请书、检索近几年相近工作，
三位不同背景的函评专家填写意见后程序核对，生成模拟函评意见和修改清单。只评不写：不替申请人写申请书的任何段落。

  eligible  申请资格自查：按 2026 年度指南判断能申请哪几类（年龄线、职称学位、博后、在读、限项）
  extract   读申请书，按段编号、分出立项依据 / 研究内容 / 研究基础，估篇幅，生成函评.json 框架
  search    用关键词检索 OpenAlex 和 Semantic Scholar 近几年的文献（只发送关键词）
  find      按关键词在申请书里找段落（也能证明「申请书里没有这个词」）
  check     核对：原文逐字存在、数字有出处、文献来自检索结果、必查清单都有结论、没有代写和资助预测
  build     生成模拟函评意见.docx、修改清单.xlsx、新意对比.md、函评意见.txt
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import gr_eligible as ge  # noqa: E402
import gr_report as report  # noqa: E402
import mr_search  # noqa: E402
import zy_privacy as zp  # noqa: E402
from gr_check import (ATTRS, CHECKLIST, CLASSIFIED, PARTS, SEVERITY, TYPES, Ctx, assign_parts, check_review,  # noqa: E402
                      load_json, missing_core)
from mr_read import MS_SUFFIX, UserError, check_suffix, md5_of, read_manuscript  # noqa: E402

SETTINGS = "设置.json"
REVIEW = "函评.json"
SEARCH_MD = "检索结果.md"
ELIG_MD = "申请资格自查.md"
PAGE_LIMIT = 30
CHARS_PER_PAGE = 900   # 申请书模板正文约每页 900 字（含少量图表），只作粗估
YEAR_CODE = re.compile(r"^[A-H]\d{2}(?:\d{2})?$")


def _cmd(*parts):
    sk = str(HERE.parent)
    tail = " ".join(f'"{p}"' for p in parts)
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/grant_review.py" {tail}'


class Workspace:
    def __init__(self, out: Path):
        self.out = out
        self.cache = out / ".cache"
        path = out / SETTINGS
        if path.exists():
            d, err = load_json(path)
            if d is None:
                raise UserError(f"{path} {err}")
            self.settings = d
        else:
            self.settings = {}

    @classmethod
    def open(cls, out: str) -> "Workspace":
        p = Path(out).expanduser().resolve()
        if not (p / SETTINGS).exists():
            raise UserError(f"{p} 不是模拟函评的结果目录（里面没有 {SETTINGS}）。请先运行 extract：\n  "
                            f"{_cmd('extract', '<申请书>', '--type', '<项目类型>')}")
        return cls(p)

    def save(self):
        self.settings["更新时间"] = time.strftime("%Y-%m-%d %H:%M:%S")
        (self.out / SETTINGS).write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")

    def manuscript(self) -> tuple[list[dict], str]:
        p = self.cache / "manuscript.json"
        if not p.exists():
            raise UserError("结果目录里缺 .cache/manuscript.json，请重新运行 extract")
        d = json.loads(p.read_text(encoding="utf-8"))
        return d["units"], d["title"]

    def search(self) -> dict:
        p = self.cache / "search.json"
        return json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}


# ---------- eligible ----------

def _yes(v: str | None, name: str) -> bool | None:
    if v is None:
        return None
    t = v.strip().lower()
    if t in ("是", "有", "yes", "y", "true", "1"):
        return True
    if t in ("否", "没有", "无", "不是", "no", "n", "false", "0"):
        return False
    raise UserError(f"{name} 写「是」或「否」")


ALIAS = {"C类": "青年基金C类", "B类": "青年基金B类", "A类": "青年基金A类", "青年": "青年基金C类", "青基": "青年基金C类", "青年基金": "青年基金C类",
         "青年科学基金C类": "青年基金C类", "青年科学基金B类": "青年基金B类", "青年科学基金A类": "青年基金A类",
         "优青": "青年基金B类", "杰青": "青年基金A类", "面上项目": "面上", "地区基金": "地区", "地区科学基金": "地区"}


def _kind(v: str) -> str:
    t = re.sub(r"[\s（）()项目]", "", v or "").replace("c类", "C类").replace("b类", "B类").replace("a类", "A类")
    return ALIAS.get(t, t if t in TYPES else v.strip())


def _set(v: str | None, allowed, name: str) -> set:
    items = {_kind(x) for x in re.split(r"[,，、\s]+", v or "") if x.strip()}
    bad = items - set(allowed)
    if bad:
        raise UserError(f"{name} 里的「{'、'.join(sorted(bad))}」看不懂，只能写 {' / '.join(allowed)}")
    return items


def cmd_eligible(a):
    if a.gender not in ("男", "女"):
        raise UserError("--gender 写「男」或「女」（年龄线男女不同）")
    if a.degree not in ge.DEGREES:
        raise UserError(f"--degree 只能是 {' / '.join(ge.DEGREES)}")
    if a.status not in ge.STATUS:
        raise UserError(f"--status 只能是 {' / '.join(ge.STATUS)}")
    try:
        birth = ge.parse_birth(a.birth) if a.birth else None
    except ge.EligError as e:
        raise UserError(str(e))
    p = {"year": a.year, "birth": birth, "gender": a.gender, "degree": a.degree, "senior": a.senior,
         "recommenders": a.recommenders, "status": a.status, "hkmo": a.hkmo, "region": _yes(a.region, "--region"),
         "c_before": a.c_before, "a_before": a.a_before, "b_before": a.b_before, "b_running": a.b_running,
         "last_year": _set(a.last_year, ("面上", "地区"), "--last-year"),
         "pi_count": a.pi_count, "part_count": a.part_count, "plan": _set(a.plan, ge.TYPES, "--plan")}
    if p["pi_count"] < 0 or p["part_count"] < 0:
        raise UserError("项目数不能是负数")
    text = ge.render(ge.judge(p), p)
    print(text)
    if a.out:
        out = Path(a.out).expanduser().resolve()
        out.mkdir(parents=True, exist_ok=True)
        (out / ELIG_MD).write_text(text + "\n", encoding="utf-8")
        print(f"\n已保存：{out / ELIG_MD}")
    if not birth:
        print("\n提醒：没给出生日期（--birth），青年科学基金的年龄线没法判断。")


# ---------- extract ----------

def cmd_extract(a):
    mpath = Path(a.proposal).expanduser().resolve()
    check_suffix(mpath, MS_SUFFIX, "申请书")
    if a.type:
        a.type = _kind(a.type)
    if a.type and a.type not in TYPES:
        raise UserError(f"--type 只能是 {' / '.join(TYPES)}")
    if a.attr and a.attr not in ATTRS:
        raise UserError(f"--attr 只能是 {' / '.join(ATTRS)}")
    if a.code and not YEAR_CODE.match(a.code.strip().upper()):
        raise UserError("--code 写申请代码，如 H1810 或 F0201（字母加 2 位或 4 位数字）")
    zp.require(a, [mpath], mode="marks")

    units, title, pdf_info = read_manuscript(mpath)
    body = [u["文本"] for u in units if u["类别"] != "标题"]
    n = sum(len(re.sub(r"\s", "", t)) for t in body)
    if n < 1500:
        raise UserError(f"申请书「{mpath.name}」只读到 {n} 个字的正文，太短了，没法模拟函评。"
                        "如果是扫描版 PDF，请改用 Word 或带文字层的 PDF")
    parts = assign_parts(units)

    out = Path(a.out).expanduser().resolve() if a.out else mpath.parent / f"模拟函评_{mpath.stem}"
    out.mkdir(parents=True, exist_ok=True)
    ws = Workspace(out)
    s = ws.settings
    if s.get("申请书") and Path(s["申请书"]) != mpath:
        raise UserError(f"这个结果目录对应的是另一份申请书：{s['申请书']}。请用 --out 换一个结果目录")
    changed = bool(s.get("申请书md5")) and s["申请书md5"] != md5_of(mpath)
    s.update({"申请书": str(mpath), "申请书md5": md5_of(mpath)})
    for k, v in (("项目类型", a.type), ("研究属性", a.attr), ("申请代码", a.code and a.code.strip().upper()),
                 ("申请人情况", a.applicant), ("担心", a.concern)):
        if v:
            s[k] = v
    s.setdefault("创建时间", time.strftime("%Y-%m-%d %H:%M:%S"))
    ws.cache.mkdir(parents=True, exist_ok=True)
    (ws.cache / "manuscript.json").write_text(json.dumps({"units": units, "title": title}, ensure_ascii=False),
                                              encoding="utf-8")
    ws.save()
    write_raw(ws, units, mpath)
    rp = out / REVIEW
    fresh = not rp.exists()
    if fresh:
        rp.write_text(json.dumps(blank_review(title, s), ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"结果目录：{out}")
    nh = sum(1 for u in units if u["标题"])
    print(f"申请书：{mpath.name}，{len(units)} 段，认出 {nh} 个标题，正文约 {n} 字" + (f"\n题目：{title[:120]}" if title else ""))
    shown = [f"{k} {v['段数']} 段 {v['字数']} 字" for k, v in parts.items() if k != "开头"]
    if shown:
        print("各部分：" + "；".join(shown))
    miss = missing_core(parts)
    if miss:
        print(f"注意：没认出「{'」「'.join(miss)}」部分的标题。函评专家首先看立项依据、研究内容、研究基础三部分；"
              f"如果申请书里有，只是标题写法不同，不影响审阅，意见里的「涉及部分」按实际内容写")
    print(page_note(pdf_info, n, parts))
    if n < 6000:
        print(f"注意：正文只有约 {n} 字，不像完整的申请书（通常一万字以上）。如果只给了部分章节，专家只评已有的部分，"
              f"没给的部分在必查清单「依据」里如实写「申请人没提供」，不要当成申请书缺内容")
    if not s.get("项目类型"):
        print(f"注意：没写项目类型（--type {' / '.join(TYPES)}）。专家关注点按类型定，请问用户后重新运行 extract 补上")
    elif s["项目类型"] in CLASSIFIED and not s.get("研究属性"):
        print(f"注意：{s['项目类型']}按研究属性分类评审，没写 --attr（{' / '.join(ATTRS)}）。看申请书里选的是哪一类，"
              f"或问用户，重新运行 extract 补上")
    if changed:
        print("注意：申请书内容变了，段号已重新编排。请运行 check，按提示改函评.json 里的段号")
    if not fresh:
        print(f"{REVIEW} 已经存在，保留原内容没有覆盖")
    print("\n提醒用户：")
    print("  1. 只评自己的申请书。替基金委评审别人的申请书时交给 AI 处理，违反评审保密要求。")
    print("  2. 基金委规定不得使用生成式人工智能直接生成的申请书。本技能只指出问题和修改方向，修改由申请人本人完成。")
    print("  3. 审阅时申请书内容会发送给 AI 助手使用的模型服务；新意检索只发送关键词。未公开的研究方案是否这样处理，请用户自己判断。")
    print(f"\n下一步：读「原文/申请书.md」的立项依据、研究内容和创新点，提 3～6 组英文关键词检索近 5 年的工作：\n  "
          f"{_cmd('search', out, '--q', '<关键词1>', '--q', '<关键词2>')}")


def page_note(pdf_info: dict, chars: int, parts: dict) -> str:
    tail = "（面上、C 类「瘦身提质」后正文原则上不超过 30 页，以当年指南为准）"
    if pdf_info.get("总页数"):
        pages = pdf_info["总页数"]
        if pages > PAGE_LIMIT:
            return f"篇幅：PDF 共 {pages} 页，超过 {PAGE_LIMIT} 页{tail}。如果其中有封面、简表、个人简历等非正文页，扣掉后再看"
        return f"篇幅：PDF 共 {pages} 页{tail}"
    body = sum(v["字数"] for k, v in parts.items() if k not in ("参考文献", "其他"))
    est = round(body / CHARS_PER_PAGE)
    msg = f"篇幅：正文约 {body} 字，粗估 {est} 页{tail}"
    if est > PAGE_LIMIT - 3:
        msg += "。估计已接近或超过上限，准确页数请导出 PDF 后看，或用「基金申请书检查与预算」技能统计"
    return msg


def blank_review(title: str, s: dict) -> dict:
    op = {"编号": "", "要点": "", "说明": "", "建议": "", "严重程度": "", "涉及部分": "", "原文": [{"段": "", "原文": ""}],
          "文献": []}
    roles = (("E1", "小同行"), ("E2", "方法专家"), ("E3", "大同行"))
    return {
        "申请书信息": {"题目": title, "项目类型": s.get("项目类型", ""), "研究属性": s.get("研究属性", ""),
                   "申请代码": s.get("申请代码", ""), "学科": ""},
        "专家": [{"编号": eid, "角色": role, "方向": "", "总体评价": "", "意见": [{**op, "编号": f"{eid}-1"}]}
               for eid, role in roles],
        "必查清单": [{"项目": name, "结论": "", "意见": [], "依据": ""} for name in CHECKLIST],
        "新意对比": {"相近工作": [], "总结": ""},
        "综合意见": {"正文": "", "优先修改": [], "共识问题": []},
    }


def write_raw(ws: Workspace, units, mpath: Path):
    d = ws.out / "原文"
    d.mkdir(exist_ok=True)
    lines = [f"# 申请书（{mpath.name}）", "",
             f"共 {len(units)} 段。【第 n 段｜部分｜章节｜第 p 页】是段号、程序判断的部分（立项依据 / 研究内容 / 研究方案 / "
             f"创新点 / 研究基础…）、所在章节和 PDF 页码。",
             "函评.json 里的「原文」从这里逐字复制（可以只取一段里连续的一部分），「段」写对应段号。", "", "---", ""]
    for u in units:
        tag = [u.get("部分") or "开头"]
        if u["类别"] == "标题":
            tag.append("标题")
        elif u.get("章节"):
            tag.append(u["章节"][:40])
        if u.get("页"):
            tag.append(f"第 {u['页']} 页")
        lines += [f"【第 {u['段']} 段｜{'｜'.join(tag)}】{u['文本']}", ""]
    (d / "申请书.md").write_text("\n".join(lines), encoding="utf-8")


# ---------- search ----------

def cmd_search(a):
    ws = Workspace.open(a.out)
    qs = [q.strip() for q in a.q if q.strip()]
    if not qs:
        raise UserError("请用 --q 写检索词，每组一个 --q，如 --q \"tumor-associated macrophage PD-1 resistance\"")
    _, title = ws.manuscript()
    old = ws.search()
    since = old.get("起始年份") or (time.localtime().tm_year - a.years)
    done = set(old.get("queries", []))
    todo = [q for q in qs if q not in done]
    if not todo:
        print(f"这些检索词都查过了，结果在「{SEARCH_MD}」")
        return
    store = {}
    for w in old.get("works", []):
        store[w["DOI"] or "t:" + mr_search.title_key(w["题目"])] = w
    sr = mr_search.Searcher(mr_search.Http())
    added, failed = 0, []
    for q in todo:
        before = len(store)
        n_notes = len(sr.notes)
        try:
            oa = sr.openalex(q, since, a.n)
            oa_failed = len(sr.notes) > n_notes   # OpenAlex 这组没查成（限流等），不算查过，下次可以重查
            recs = oa + sr.s2(q, since, a.n)
        except mr_search.NetworkDown:
            raise UserError("连不上 OpenAlex 和 Semantic Scholar，请检查网络后再运行 search。"
                            "没有检索结果就不能判断创新性，不要跳过这一步")
        if oa_failed and not recs:
            failed.append(q)
            print(f"「{q}」：没查成（数据库暂时限流或出错），不记为查过")
            continue
        for r in recs:
            mr_search.merge(store, r, q)
        added += len(store) - before
        print(f"「{q}」：{len(recs)} 条结果，新增 {len(store) - before} 篇")
    works = list(store.values())
    for w in works:
        if mr_search.is_self(w, title):
            w["本稿"] = True
    works = mr_search.number(works)
    data = {"works": works, "queries": old.get("queries", []) + [q for q in todo if q not in failed], "起始年份": since,
            "notes": old.get("notes", []) + sr.notes}
    (ws.cache / "search.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    (ws.out / SEARCH_MD).write_text(mr_search.render_md(data), encoding="utf-8")
    real = [w for w in works if not w.get("本稿")]
    print(f"\n共 {len(real)} 篇（{since} 年至今），写在「{SEARCH_MD}」")
    for n in sr.notes:
        print(f"注意：{n}")
    if failed:
        print(f"注意：{len(failed)} 组检索词没查成：{'；'.join(failed)}。过一两分钟用同样的 --q 再运行一次 search，"
              "已查到的文献会保留")
    if added == 0 and not failed:
        print("这次没检索到新文献，换更具体的说法（对象 + 机制或方法 + 数据类型）再查一组")
    print(f"\n下一步：读「{SEARCH_MD}」找相近工作；三位专家按 SKILL.md 填写 {REVIEW}，然后：\n  {_cmd('check', ws.out)}")


# ---------- find ----------

def _matcher(word: str):
    if re.search(r"[㐀-鿿]", word):
        return lambda t: word.lower() in t.lower()
    flags = 0 if any(c.isupper() for c in word) else re.I
    left = r"(?<![A-Za-z0-9])" if word[:1].isalnum() else ""
    right = r"(?![A-Za-z0-9])" if len(word) <= 3 and word[-1:].isalnum() else ""
    rx = re.compile(left + re.escape(word) + right, flags)
    return lambda t: bool(rx.search(t))


def cmd_find(a):
    ws = Workspace.open(a.out)
    if not a.words:
        raise UserError("请写关键词")
    tests = [_matcher(w) for w in a.words]
    units, _ = ws.manuscript()
    hits = 0
    for u in units:
        if all(t(u["文本"]) for t in tests):
            tag = "｜".join(x for x in (u.get("部分") or "", f"第 {u['页']} 页" if u.get("页") else "") if x)
            print(f"【第 {u['段']} 段" + (f"｜{tag}" if tag else "") + f"】{u['文本'][:600]}")
            hits += 1
            if hits >= 40:
                print("\n结果太多，请多加一个关键词缩小范围")
                return
    words = "」「".join(a.words)
    if not hits:
        print(f"申请书里没有同时包含「{words}」的段落（英文按整词查找，写了大写就区分大小写）。"
              f"如果要以此作为依据（比如「没有写样本量估算」），可以写进说明里")
    else:
        print(f"\n共 {hits} 段")


# ---------- check / build ----------

def run_check(ws: Workspace):
    units, title = ws.manuscript()
    search = ws.search()
    ctx = Ctx(units, search, ws.settings)
    rv, err = load_json(ws.out / REVIEW)
    return check_review(rv, err, ctx), search, title


def _stale(ws: Workspace) -> list[str]:
    p = Path(ws.settings.get("申请书", ""))
    if p.exists() and md5_of(p) != ws.settings.get("申请书md5"):
        return [f"申请书「{p.name}」在 extract 之后改过了。意见是按改之前的版本核对的；要按新版本评，重新运行 extract"
                f"（函评.json 会保留），再 check 按提示改段号"]
    return []


def cmd_check(a):
    ws = Workspace.open(a.out)
    for w in _stale(ws):
        print(f"提醒：{w}")
    res, _, _ = run_check(ws)
    if not res.filled:
        print(f"{REVIEW} 还没有填。请按 SKILL.md 先做新意检索（search），再由三位专家逐条填写意见，然后运行 check。")
        return
    for e in res.errors:
        print(f"要改：{e}")
    for w in res.warnings:
        print(f"提醒：{w}")
    ops = list(res.by_id.values())
    cnt = {s: sum(1 for o in ops if o["严重程度"] == s) for s in SEVERITY}
    parts = {p: sum(1 for o in ops if o["涉及部分"] == p) for p in PARTS}
    print(f"\n{len(res.experts)} 位专家共 {len(ops)} 条意见（" + "、".join(f"{k} {v}" for k, v in cnt.items()) + "）；"
          "涉及部分：" + "、".join(f"{k} {v}" for k, v in parts.items() if v) + f"；提到检索文献 {len(res.cited)} 篇")
    if res.ok:
        print(f"全部通过。先把综合意见、优先修改和各专家的必改项列给用户看，再生成结果：\n  {_cmd('build', ws.out)}")
    else:
        print(f"还有 {len(res.errors)} 处要改")


def cmd_build(a):
    ws = Workspace.open(a.out)
    res, search, title = run_check(ws)
    if not res.filled:
        raise UserError(f"{REVIEW} 还没有填")
    if not res.ok:
        raise UserError(f"还有 {len(res.errors)} 处要改，先运行 check 按提示改好：\n  {_cmd('check', ws.out)}")
    data = report.collect(res, ws.settings, title)
    paths = [report.write_docx(ws.out, data), report.write_excel(ws.out, data),
             report.write_novelty(ws.out, data, search), report.write_txt(ws.out, data)]
    for w in _stale(ws):
        print(f"提醒：{w}")
    ops = [o for r in data["experts"] for o in r["意见"]]
    by = {o["编号"]: o for o in ops}
    print(f"{len(ops)} 条意见，必改 {sum(1 for o in ops if o['严重程度'] == '必改')} 条。提交前优先修改：")
    for oid in res.summary["优先修改"]:
        print(f"  {oid}　{by[oid]['要点']}")
    print("已生成：\n" + "\n".join(f"  {p}" for p in paths))


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="grant_review.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    g = sub.add_parser("eligible", help="申请资格自查（不需要申请书）")
    g.add_argument("--birth", help="出生日期，如 1993-05-20")
    g.add_argument("--gender", required=True, help="男 / 女")
    g.add_argument("--degree", required=True, help=f"最高学位：{' / '.join(ge.DEGREES)}（截止日期前能拿到的算）")
    g.add_argument("--senior", action="store_true", help="有高级专业技术职务（副高及以上）")
    g.add_argument("--recommenders", action="store_true", help="没有博士学位和高级职称，但有 2 名同领域高级职称人员推荐")
    g.add_argument("--status", required=True, help=f"身份：{' / '.join(ge.STATUS)}")
    g.add_argument("--hkmo", action="store_true", help="通过港澳依托单位申请")
    g.add_argument("--region", help="是否地区科学基金资助区域内依托单位的全职人员：是 / 否（不写就提示需确认）")
    g.add_argument("--c-before", action="store_true", help="作为负责人承担过 C 类（原青年基金，含 1 年期小额探索、被终止撤销的）")
    g.add_argument("--a-before", action="store_true", help="获得过 A 类（原杰青）资助")
    g.add_argument("--b-before", action="store_true", help="获得过 B 类（原优青）资助")
    g.add_argument("--b-running", action="store_true", help="正在承担 B 类，且今年资助期未满")
    g.add_argument("--last-year", help="上年度作为负责人获批的：面上、地区（逗号分隔）")
    g.add_argument("--pi-count", type=int, default=0, help="正在作为负责人承担、计入限项的项目数（面上、C 类、地区、重点等）")
    g.add_argument("--part-count", type=int, default=0, help="有高级职称时：正在作为主要参与者承担、计入限项的项目数")
    g.add_argument("--plan", help="今年打算申请的类型（逗号分隔），用来判断 A、B 类不能同年都报")
    g.add_argument("--year", type=int, default=ge.RULE_YEAR, help=f"申请年度，默认 {ge.RULE_YEAR}")
    g.add_argument("--out", help="把结果另存为「申请资格自查.md」的文件夹")
    e = sub.add_parser("extract", help="读申请书，生成函评.json")
    e.add_argument("proposal", help="申请书正文（.docx / .pdf / .md / .txt）")
    e.add_argument("--type", help=f"项目类型：{' / '.join(TYPES)}")
    e.add_argument("--attr", help=f"研究属性：{' / '.join(ATTRS)}")
    e.add_argument("--code", help="申请代码，如 H1810")
    e.add_argument("--applicant", help="申请人情况（职称、博士毕业几年、是否博后），青年类项目专家会看独立性")
    e.add_argument("--concern", help="申请人最担心的地方，专家会重点看")
    e.add_argument("--out", help="结果目录，默认在申请书旁边新建「模拟函评_文件名」")
    zp.add_args(e, full=False)
    s = sub.add_parser("search", help="检索近几年相近工作")
    s.add_argument("out", help="结果目录")
    s.add_argument("--q", action="append", default=[], help="检索词，可写多个 --q")
    s.add_argument("--years", type=int, default=5, help="查最近几年，默认 5（以第一次检索时为准）")
    s.add_argument("--n", type=int, default=15, help="每个数据库每组检索词取几条，默认 15")
    f = sub.add_parser("find", help="按关键词在申请书里找段落")
    f.add_argument("out", help="结果目录")
    f.add_argument("words", nargs="*", help="关键词，多个词表示同时包含")
    c = sub.add_parser("check", help="核对函评.json")
    c.add_argument("out", help="结果目录")
    b = sub.add_parser("build", help="生成模拟函评意见、修改清单、新意对比")
    b.add_argument("out", help="结果目录")
    a = ap.parse_args(argv)
    try:
        {"eligible": cmd_eligible, "extract": cmd_extract, "search": cmd_search, "find": cmd_find, "check": cmd_check,
         "build": cmd_build}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法写入 {err.filename}。" + ("如果这个文件正在 Excel / WPS / Word 里打开，请先关掉再运行。"
                                                 if name.endswith((".xlsx", ".docx")) else ""), file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
