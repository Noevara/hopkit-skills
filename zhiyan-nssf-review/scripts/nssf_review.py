"""国家社科基金年度项目（重点、一般、青年、西部）申请书模拟评审：先做申报资格自查，再读申请人自己的《课题论证活页》，
程序查六部分、字数、课题名称和匿名，导入知网文献和已立项同类项目（也可用关键词检索外文文献），三位评审专家填写意见后程序核对，
生成模拟评审意见和修改清单。只评不写：不替申请人写活页的任何段落。

  eligible  申报资格自查：按 2026 年申报公告判断能报哪几类（职称学位、青年年龄线、西部单位、在读、限项）
  extract   读活页，按段编号、分出六部分，查字数、课题名称和匿名（活页格式检查.md），生成评审.json 框架
  import    导入知网导出的文献（Refworks / EndNote / NoteExpress / 自定义 / GB/T 7714）和国家社科基金同类项目清单
  search    用关键词检索 OpenAlex 和 Semantic Scholar 近几年的文献（只发送关键词）
  find      按关键词在活页里找段落（也能证明「活页里没有这个词」）
  check     核对：原文逐字存在、数字有出处、文献和项目来自导入或检索结果、必查清单都有结论、没有代写和立项预测
  build     生成模拟评审意见.docx、修改清单.xlsx、新意对比.md、评审意见.txt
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

import mr_search  # noqa: E402
import ns_eligible as ne  # noqa: E402
import ns_import as ni  # noqa: E402
import ns_report as report  # noqa: E402
import ns_sheet  # noqa: E402
import zy_privacy as zp  # noqa: E402
from mr_read import MS_SUFFIX, UserError, check_suffix, docx_images, md5_of, read_manuscript  # noqa: E402
from ns_check import (CHECKLIST, PARTS, ROLES, RTYPES, SEVERITY, TYPES, WEST_ITEM, Ctx, check_review,  # noqa: E402
                      load_json, sheet_of)

SETTINGS = "设置.json"
REVIEW = "评审.json"
SEARCH_MD = "检索结果.md"
FORMAT_MD = "活页格式检查.md"
RAW = "活页.md"
DIRECTIONS = HERE.parent / "references" / "directions_2026.txt"
MIN_CHARS = 800


def _cmd(*parts):
    sk = str(HERE.parent)
    tail = " ".join(f'"{p}"' for p in parts)
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/nssf_review.py" {tail}'


def directions() -> list[str]:
    return ns_sheet.load_directions(DIRECTIONS)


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
            raise UserError(f"{p} 不是模拟评审的结果目录（里面没有 {SETTINGS}）。请先运行 extract：\n  "
                            f"{_cmd('extract', '<课题论证活页>', '--type', '<项目类别>')}")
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

    def save_search(self, data: dict):
        self.cache.mkdir(parents=True, exist_ok=True)
        (self.cache / "search.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        (self.out / SEARCH_MD).write_text(report.render_search(data), encoding="utf-8")


# ---------- eligible ----------

def cmd_eligible(a):
    try:
        text = ne.run(a)
    except ne.EligError as e:
        raise UserError(str(e))
    print(text)
    if a.out:
        print(f"\n已保存：{Path(a.out).expanduser().resolve() / ne.ELIG_MD}")
    if not a.birth:
        print("\n提醒：没给出生日期（--birth），青年项目的年龄线没法判断。")


# ---------- extract ----------

_TYPE_ALIAS = {"A": "重点", "B": "一般", "C": "青年", "X": "西部"}
_RTYPE_ALIAS = {"A": "基础研究", "B": "应用研究", "C": "综合研究", "D": "其他研究"}


def _type(v: str | None) -> str:
    t = re.sub(r"[\s（）()]|项目$|国家社科基金|国家社会科学基金", "", v or "")
    t = re.sub(r"项目$", "", t)
    return _TYPE_ALIAS.get(t.upper(), t)


def _rtype(v: str | None) -> str:
    t = re.sub(r"[\s（）()]", "", v or "")
    if t.upper() in _RTYPE_ALIAS:
        return _RTYPE_ALIAS[t.upper()]
    if t and not t.endswith("研究"):
        t += "研究"
    return {"基础理论研究": "基础研究", "应用对策研究": "应用研究"}.get(t, t)


def _names(v: str | None) -> list[str]:
    return [x.strip() for x in re.split(r"[,，、;；]+", v or "") if x.strip()]


def fmt_md(sh, units, fmt: list[dict]) -> str:
    """ns_sheet.render 的报告，每条问题前加 F 编号（评审.json 的必查清单直接引用）。"""
    ids = iter(f["编号"] for f in fmt)
    lines = []
    for ln in ns_sheet.render(sh, units).split("\n"):
        if ln.startswith("- 【"):
            ln = f"- {next(ids, '')} " + ln[2:]
        lines.append(ln)
    lines.insert(1, "")
    lines.insert(2, "编号 F1、F2… 供评审.json 的必查清单和优先修改引用。")
    return "\n".join(lines) + "\n"


def cmd_extract(a):
    mpath = Path(a.sheet).expanduser().resolve()
    check_suffix(mpath, MS_SUFFIX, "课题论证活页")
    if a.type:
        a.type = _type(a.type)
        if a.type not in TYPES:
            raise UserError(f"--type 只能是 {' / '.join(TYPES)}（本技能只评年度项目这四类）")
    if a.rtype:
        a.rtype = _rtype(a.rtype)
        if a.rtype not in RTYPES:
            raise UserError(f"--rtype 只能是 {' / '.join(RTYPES)}（申请书数据表里的「研究类型」）")
    if a.title and ns_sheet.title_len(a.title) < 4:
        raise UserError("--title 写申请书上完整的课题名称")
    zp.require(a, [mpath], mode="marks")

    units, title, pdf_info = read_manuscript(mpath)
    n = sum(len(re.sub(r"\s", "", u["文本"])) for u in units)
    if n < MIN_CHARS:
        raise UserError(f"「{mpath.name}」只读到 {n} 个字，太短了，不像完整的课题论证活页。"
                        "如果是扫描版 PDF，请改用 Word 或带文字层的 PDF")

    out = Path(a.out).expanduser().resolve() if a.out else mpath.parent / f"模拟评审_{mpath.stem}"
    out.mkdir(parents=True, exist_ok=True)
    ws = Workspace(out)
    s = ws.settings
    if s.get("活页") and Path(s["活页"]) != mpath:
        raise UserError(f"这个结果目录对应的是另一份活页：{s['活页']}。请用 --out 换一个结果目录")
    changed = bool(s.get("活页md5")) and s["活页md5"] != md5_of(mpath)
    s.update({"活页": str(mpath), "活页md5": md5_of(mpath)})
    for k, v in (("项目类别", a.type), ("研究类型", a.rtype), ("学科", a.discipline), ("课题名称", a.title),
                 ("申请人", a.applicant), ("单位", a.unit), ("导师", a.advisor), ("担心", a.concern)):
        if v:
            s[k] = v.strip()
    if a.members:
        s["成员"] = _names(a.members)
    s.setdefault("创建时间", time.strftime("%Y-%m-%d %H:%M:%S"))
    ws.cache.mkdir(parents=True, exist_ok=True)
    if mpath.suffix.lower() == ".docx":
        try:
            s["图片数"] = len(docx_images(mpath, ws.cache / "图片"))
        except Exception:
            s["图片数"] = 0

    sh, fmt = sheet_of(units, s, directions())
    title = sh.title or title
    (ws.cache / "manuscript.json").write_text(json.dumps({"units": units, "title": title}, ensure_ascii=False),
                                              encoding="utf-8")
    ws.save()
    write_raw(ws, units, mpath)
    (out / FORMAT_MD).write_text(fmt_md(sh, units, fmt), encoding="utf-8")
    rp = out / REVIEW
    fresh = not rp.exists()
    if fresh:
        rp.write_text(json.dumps(blank_review(title, s), ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"结果目录：{out}")
    print(f"活页：{mpath.name}，{len(units)} 段，论证约 {sh.total} 字（上限 {ns_sheet.LIMIT_TOTAL}）"
          + (f"\n课题名称：{title}" if title else ""))
    shown = [f"{k} {v['字数']} 字" for k, v in sh.parts.items() if k in ns_sheet.PARTS]
    if shown:
        print("各部分：" + "；".join(shown))
    nerr = sum(1 for f in fmt if f["级别"] == "必须改")
    print(f"活页格式检查：必须改 {nerr} 条，请确认 {len(fmt) - nerr} 条，写在「{FORMAT_MD}」（编号 F1…）")
    for f in fmt:
        if f["级别"] == "必须改":
            print(f"  {f['编号']}【{f['类别']}】{f['说明'][:80]}")
    if not s.get("项目类别"):
        print(f"注意：没写项目类别（--type {' / '.join(TYPES)}）。专家关注点按类别定，请问用户后重新运行 extract 补上")
    if not s.get("研究类型"):
        print(f"注意：没写研究类型（--rtype {' / '.join(RTYPES)}，申请书数据表里选的）。基础研究和应用研究的评审侧重不同，"
              f"请问用户后补上")
    if not s.get("学科"):
        print("注意：没写学科（--discipline，如「社会学」），三位专家的方向要按它定，请问用户后补上")
    if not s.get("申请人"):
        print("注意：没给申请人姓名和单位（--applicant / --unit），匿名检查只查了常见写法。"
              "可以问用户要，只在本机比对，不写进任何结果文件")
    if s.get("图片数"):
        print(f"注意：活页里有 {s['图片数']} 张图片，图里的字没算进字数；图片已导出到 .cache/图片，审阅时请看图")
    if changed:
        print("注意：活页内容变了，段号已重新编排。请运行 check，按提示改评审.json 里的段号")
    if not fresh:
        print(f"{REVIEW} 已经存在，保留原内容没有覆盖")
    print("\n提醒用户：")
    print("  1. 只评自己的活页。替规划办评审别人的申请材料时交给 AI 处理，违反评审保密要求。")
    print("  2. 申报公告要求如实填写材料。本技能只指出问题和修改方向，活页和申请书由申请人本人修改。")
    print("  3. 审阅时活页内容会发送给 AI 助手使用的模型服务；文献检索只发送关键词，姓名单位只在本机比对。"
          "未公开的研究方案是否这样处理，请用户自己判断。")
    print(f"\n下一步：请用户在知网按课题关键词检索近 5 年文献，勾选相关的导出成 .txt（Refworks 或「自定义」并勾上基金），"
          f"再到国家社科基金项目数据库按关键词查近五年立项，把结果复制成 .txt 或 .xlsx，然后：\n  "
          f"{_cmd('import', out, '<知网导出.txt>', '--projects', '<同类项目.txt>')}\n"
          f"外文文献可以另用关键词检索：\n  {_cmd('search', out, '--q', '<英文关键词>')}")


def blank_review(title: str, s: dict) -> dict:
    op = {"编号": "", "要点": "", "说明": "", "建议": "", "严重程度": "", "涉及部分": "", "原文": [{"段": "", "原文": ""}],
          "文献": []}
    kind = s.get("项目类别", "")
    checklist = []
    for name in CHECKLIST:
        it = {"项目": name, "结论": "", "意见": [], "依据": ""}
        if name == WEST_ITEM and kind and kind != "西部":
            it.update({"结论": "不适用", "依据": f"申报的是{kind}项目，不是西部项目，这一项不适用"})
        checklist.append(it)
    return {
        "活页信息": {"课题名称": title, "项目类别": kind, "研究类型": s.get("研究类型", ""), "学科": s.get("学科", "")},
        "专家": [{"编号": f"E{i}", "角色": role, "方向": "", "总体评价": "", "意见": [{**op, "编号": f"E{i}-1"}]}
               for i, role in enumerate(ROLES, 1)],
        "必查清单": checklist,
        "新意对比": {"同类项目": [], "相近文献": [], "总结": ""},
        "综合意见": {"正文": "", "优先修改": [], "共识问题": []},
    }


def write_raw(ws: Workspace, units, mpath: Path):
    d = ws.out / "原文"
    d.mkdir(exist_ok=True)
    lines = [f"# 课题论证活页（{mpath.name}）", "",
             f"共 {len(units)} 段。【第 n 段｜部分】是段号和程序判断的部分（课题名称 / 选题说明 / 选题依据 / 研究内容 / "
             f"创新之处 / 预期成果 / 参考文献）。",
             f"{REVIEW} 里的「原文」从这里逐字复制（可以只取一段里连续的一部分），「段」写对应段号。", "", "---", ""]
    for u in units:
        tag = [u.get("部分") or "开头"]
        if u.get("小标题") or u["类别"] == "标题":
            tag.append("标题")
        if u.get("页"):
            tag.append(f"第 {u['页']} 页")
        lines += [f"【第 {u['段']} 段｜{'｜'.join(tag)}】{u['文本']}", ""]
    (d / RAW).write_text("\n".join(lines), encoding="utf-8")


# ---------- import ----------

def cmd_import(a):
    ws = Workspace.open(a.out)
    files = [Path(x).expanduser().resolve() for x in a.files]
    pfiles = [Path(x).expanduser().resolve() for x in a.projects]
    if not files and not pfiles:
        raise UserError("请给出知网导出的文献文件，或用 --projects 给出同类项目清单")
    for f in files + pfiles:
        if not f.exists():
            raise UserError(f"找不到文件：{f}")
    _, title = ws.manuscript()
    data = ws.search()
    store = {}
    for w in data.get("works", []):
        store[w["DOI"] or "t:" + mr_search.title_key(w["题目"])] = w
    imports = data.get("imports", [])
    projects = data.get("projects", [])
    done = {(x["类型"], x["文件"], x.get("md5")) for x in imports}

    for f in files:
        key = ("文献", f.name, md5_of(f))
        if key in done:
            print(f"「{f.name}」已经导入过，跳过")
            continue
        try:
            recs, fmt = ni.parse_works(f)
        except ni.ImportError_ as e:
            raise UserError(str(e))
        before = len(store)
        label = f"知网导入：{f.name}"
        for r in recs:
            mr_search.merge(store, r, label)
        found = ni.funds_to_projects(recs)
        projects, padd = ni.merge_projects(projects, found)
        imports.append({"类型": "文献", "文件": f.name, "md5": key[2], "格式": fmt, "条数": len(recs),
                        "时间": time.strftime("%Y-%m-%d %H:%M")})
        print(f"「{f.name}」（{fmt}）：{len(recs)} 条，新增 {len(store) - before} 篇"
              + (f"；从基金标注认出国家社科基金项目 {len(found)} 项，新增 {padd} 项" if found else ""))
    for f in pfiles:
        key = ("项目", f.name, md5_of(f))
        if key in done:
            print(f"「{f.name}」已经导入过，跳过")
            continue
        try:
            got = ni.parse_projects(f)
        except ni.ImportError_ as e:
            raise UserError(str(e))
        projects, padd = ni.merge_projects(projects, got)
        imports.append({"类型": "项目", "文件": f.name, "md5": key[2], "条数": len(got),
                        "时间": time.strftime("%Y-%m-%d %H:%M")})
        print(f"「{f.name}」：{len(got)} 个同类项目，新增 {padd} 个")

    works = list(store.values())
    for w in works:
        if mr_search.is_self(w, title):
            w["本稿"] = True
    data.update({"works": mr_search.number(works), "projects": projects, "imports": imports})
    data.setdefault("queries", [])
    ws.save_search(data)
    real = [w for w in data["works"] if not w.get("本稿")]
    print(f"\n现在共有文献 {len(real)} 篇、同类项目 {len(projects)} 个，写在「{SEARCH_MD}」")
    if not any(x["类型"] == "项目" for x in imports):
        print("注意：还没导入国家社科基金同类项目清单。选题依据要写「相对于国家社科基金同类项目」的价值，"
              "请用户到国家社科基金项目数据库按关键词查近五年立项，复制结果后用 --projects 导入")
    print(f"\n下一步：读「{SEARCH_MD}」找相近研究和同类项目；三位专家按 SKILL.md 填写 {REVIEW}，然后：\n  "
          f"{_cmd('check', ws.out)}")


# ---------- search ----------

def cmd_search(a):
    ws = Workspace.open(a.out)
    qs = [q.strip() for q in a.q if q.strip()]
    if not qs:
        raise UserError("请用 --q 写检索词，每组一个 --q，如 --q \"platform labor algorithmic management social insurance\"")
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
            oa_failed = len(sr.notes) > n_notes
            recs = oa + sr.s2(q, since, a.n)
        except mr_search.NetworkDown:
            raise UserError("连不上 OpenAlex 和 Semantic Scholar，请检查网络后再运行 search。"
                            "已导入的知网文献不受影响")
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
    data = {**old, "works": mr_search.number(works), "queries": old.get("queries", []) + [q for q in todo if q not in failed],
            "起始年份": since, "notes": old.get("notes", []) + sr.notes}
    ws.save_search(data)
    real = [w for w in data["works"] if not w.get("本稿")]
    print(f"\n共 {len(real)} 篇，写在「{SEARCH_MD}」")
    for n in sr.notes:
        print(f"注意：{n}")
    if failed:
        print(f"注意：{len(failed)} 组检索词没查成：{'；'.join(failed)}。过一两分钟用同样的 --q 再运行一次 search")
    if added == 0 and not failed:
        print("这次没检索到新文献。这两个库收的中文期刊很少，中文文献请从知网导出后用 import 导入")
    if not old.get("imports"):
        print("提醒：还没导入知网文献。社科选题的国内研究主要在知网，只靠这两个库，新意对比会漏掉大部分国内同行")
    print(f"\n下一步：读「{SEARCH_MD}」；三位专家按 SKILL.md 填写 {REVIEW}，然后：\n  {_cmd('check', ws.out)}")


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
            print(f"【第 {u['段']} 段｜{u.get('部分') or '开头'}】{u['文本'][:600]}")
            hits += 1
            if hits >= 40:
                print("\n结果太多，请多加一个关键词缩小范围")
                return
    words = "」「".join(a.words)
    if not hits:
        print(f"活页里没有同时包含「{words}」的段落（英文按整词查找，写了大写就区分大小写）。"
              f"如果要以此作为依据（比如「没有写抽样方案」），可以写进说明里")
    else:
        print(f"\n共 {hits} 段")


# ---------- check / build ----------

def run_check(ws: Workspace):
    units, title = ws.manuscript()
    search = ws.search()
    ctx = Ctx(units, search, ws.settings, directions())
    rv, err = load_json(ws.out / REVIEW)
    return check_review(rv, err, ctx), search, title, ctx


def _stale(ws: Workspace) -> list[str]:
    p = Path(ws.settings.get("活页", ""))
    if p.exists() and md5_of(p) != ws.settings.get("活页md5"):
        return [f"活页「{p.name}」在 extract 之后改过了。意见是按改之前的版本核对的；要按新版本评，重新运行 extract"
                f"（评审.json 会保留），再 check 按提示改段号"]
    return []


def cmd_check(a):
    ws = Workspace.open(a.out)
    for w in _stale(ws):
        print(f"提醒：{w}")
    res, _, _, _ = run_check(ws)
    if not res.filled:
        print(f"{REVIEW} 还没有填。请按 SKILL.md 先导入知网文献和同类项目（import），再由三位专家逐条填写意见，然后运行 check。")
        return
    for e in res.errors:
        print(f"要改：{e}")
    for w in res.warnings:
        print(f"提醒：{w}")
    ops = list(res.by_id.values())
    cnt = {s: sum(1 for o in ops if o["严重程度"] == s) for s in SEVERITY}
    parts = {p: sum(1 for o in ops if o["涉及部分"] == p) for p in PARTS}
    print(f"\n{len(res.experts)} 位专家共 {len(ops)} 条意见（" + "、".join(f"{k} {v}" for k, v in cnt.items()) + "）；"
          "涉及部分：" + "、".join(f"{k} {v}" for k, v in parts.items() if v)
          + f"；提到文献 {len(res.cited)} 篇、同类项目 {len(res.projects)} 个")
    if res.ok:
        print(f"全部通过。先把综合意见、优先修改和各专家的必改项列给用户看，再生成结果：\n  {_cmd('build', ws.out)}")
    else:
        print(f"还有 {len(res.errors)} 处要改")


def cmd_build(a):
    ws = Workspace.open(a.out)
    res, search, title, ctx = run_check(ws)
    if not res.filled:
        raise UserError(f"{REVIEW} 还没有填")
    if not res.ok:
        raise UserError(f"还有 {len(res.errors)} 处要改，先运行 check 按提示改好：\n  {_cmd('check', ws.out)}")
    data = report.collect(res, ws.settings, title, ctx)
    paths = [report.write_docx(ws.out, data), report.write_excel(ws.out, data),
             report.write_novelty(ws.out, data, search), report.write_txt(ws.out, data)]
    for w in _stale(ws):
        print(f"提醒：{w}")
    ops = [o for r in data["experts"] for o in r["意见"]]
    print(f"{len(ops)} 条意见，必改 {sum(1 for o in ops if o['严重程度'] == '必改')} 条。提交前优先修改：")
    for oid in res.summary["优先修改"]:
        print(f"  {oid}　{report.item_title(data, oid)}")
    print("已生成：\n" + "\n".join(f"  {p}" for p in paths))


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="nssf_review.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    g = sub.add_parser("eligible", help="申报资格自查（不需要活页）")
    ne.add_args(g)
    e = sub.add_parser("extract", help="读课题论证活页，查格式，生成评审.json")
    e.add_argument("sheet", help="课题论证活页（.docx / .pdf / .md / .txt）")
    e.add_argument("--type", help=f"项目类别：{' / '.join(TYPES)}")
    e.add_argument("--rtype", help=f"研究类型：{' / '.join(RTYPES)}（申请书数据表里选的）")
    e.add_argument("--discipline", help="学科和方向，如「社会学·劳动社会学」")
    e.add_argument("--title", help="申请书上的课题名称（核对活页和申请书是否一致）")
    e.add_argument("--applicant", help="申请人姓名（只用来在本机查活页里有没有泄露，不写进结果文件）")
    e.add_argument("--unit", help="申请人单位（同上）")
    e.add_argument("--members", help="课题组成员姓名，逗号分隔（同上）")
    e.add_argument("--advisor", help="导师姓名（同上）")
    e.add_argument("--concern", help="申请人最担心的地方，专家会重点看")
    e.add_argument("--out", help="结果目录，默认在活页旁边新建「模拟评审_文件名」")
    zp.add_args(e, full=False)
    im = sub.add_parser("import", help="导入知网文献和国家社科基金同类项目")
    im.add_argument("out", help="结果目录")
    im.add_argument("files", nargs="*", help="知网导出的文献文件（.txt），可写多个")
    im.add_argument("--projects", action="append", default=[], help="同类项目清单（.txt / .csv / .xlsx），可写多个")
    s = sub.add_parser("search", help="检索近几年外文文献")
    s.add_argument("out", help="结果目录")
    s.add_argument("--q", action="append", default=[], help="检索词，可写多个 --q")
    s.add_argument("--years", type=int, default=5, help="查最近几年，默认 5（以第一次检索时为准）")
    s.add_argument("--n", type=int, default=15, help="每个数据库每组检索词取几条，默认 15")
    f = sub.add_parser("find", help="按关键词在活页里找段落")
    f.add_argument("out", help="结果目录")
    f.add_argument("words", nargs="*", help="关键词，多个词表示同时包含")
    c = sub.add_parser("check", help="核对评审.json")
    c.add_argument("out", help="结果目录")
    b = sub.add_parser("build", help="生成模拟评审意见、修改清单、新意对比")
    b.add_argument("out", help="结果目录")
    a = ap.parse_args(argv)
    try:
        {"eligible": cmd_eligible, "extract": cmd_extract, "import": cmd_import, "search": cmd_search, "find": cmd_find,
         "check": cmd_check, "build": cmd_build}[a.cmd](a)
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
