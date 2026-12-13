"""基金申请书起草助手（国家自然科学基金面上、青年 A / B / C 类、地区）：根据申请人自己的材料和检索到的文献，
先定提纲（科学问题、研究目标、研究内容），申请人确认后再起草正文初稿（立项依据、研究内容、研究方案、创新点、研究基础）。
初稿每段标依据；材料里没有的写成【待补充：…】，不编数据、不编成果、不凭记忆引文献。初稿要申请人本人核实、重写后才能用。

  materials  读申请人的材料（研究设想、前期结果、已发表论文、预实验数据…），按段编号，列出缺什么
  search     用关键词检索 OpenAlex 和 Semantic Scholar 近几年的文献（只发送关键词）
  find       按关键词在材料里找段落
  outline    核对提纲.json；申请人确认后加 --confirm，生成初稿.json 框架
  check      核对初稿.json：依据、数字、年份、文献、研究基础逐句能在材料里找到、没有「国际首次」
  build      生成申请书初稿.docx、待补充清单.md、AI使用声明草稿.md、提交前自查清单.md
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import gd_report as report  # noqa: E402
import mr_search  # noqa: E402
import zy_privacy as zp  # noqa: E402
from gd_check import (ATTRS, CLASSIFIED, DPARTS, MAX_CONTENTS, TYPES, YOUTH, Ctx, check_draft, check_outline,  # noqa: E402
                      load_json)
from mr_read import MS_SUFFIX, UserError, check_suffix, md5_of, read_manuscript  # noqa: E402

SETTINGS = "设置.json"
OUTLINE = "提纲.json"
DRAFT = "初稿.json"
MAT_MD = "材料/材料.md"
SEARCH_MD = "检索结果.md"
MAT_SUFFIX = MS_SUFFIX
NEEDS = (
    ("研究设想（想回答什么问题、为什么值得做）", re.compile(r"设想|想法|假说|科学问题|拟|打算|计划|idea|hypothes", re.I)),
    ("前期结果或预实验数据", re.compile(r"预实验|前期|初步|结果显示|结果表明|发现|we found|preliminary|显著|P\s*[<＜]", re.I)),
    ("已发表论文或成果清单", re.compile(r"发表|论文|期刊|Journal|DOI|10\.\d{4,}|专利|et al", re.I)),
    ("工作条件（实验平台、仪器、样本来源）", re.compile(r"平台|仪器|设备|实验室|样本库|队列|数据库|测序仪|质谱")),
)
INDEP_NEED = ("与导师课题的区别（博士 / 博后期间导师课题是什么，本项目哪里不同）", re.compile(r"导师"))


def _cmd(*parts):
    sk = str(HERE.parent)
    tail = " ".join(f'"{p}"' for p in parts)
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/grant_draft.py" {tail}'


ALIAS = {"C类": "青年基金C类", "B类": "青年基金B类", "A类": "青年基金A类", "青年": "青年基金C类", "青基": "青年基金C类", "青年基金": "青年基金C类",
         "青年科学基金C类": "青年基金C类", "青年科学基金B类": "青年基金B类", "青年科学基金A类": "青年基金A类",
         "优青": "青年基金B类", "杰青": "青年基金A类", "面上项目": "面上", "地区基金": "地区", "地区科学基金": "地区"}


def _kind(v: str) -> str:
    t = re.sub(r"[\s（）()项目]", "", v or "").replace("c类", "C类").replace("b类", "B类").replace("a类", "A类")
    return ALIAS.get(t, t if t in TYPES else (v or "").strip())


def _md5_text(p: Path) -> str:
    return hashlib.md5(p.read_bytes()).hexdigest() if p.exists() else ""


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
            raise UserError(f"{p} 不是起草助手的结果目录（里面没有 {SETTINGS}）。请先运行 materials：\n  "
                            f"{_cmd('materials', '<材料文件>', '--type', '<项目类型>', '--out', '<结果目录>')}")
        return cls(p)

    def save(self):
        self.settings["更新时间"] = time.strftime("%Y-%m-%d %H:%M:%S")
        (self.out / SETTINGS).write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")

    def materials(self) -> list[dict]:
        p = self.cache / "materials.json"
        if not p.exists():
            raise UserError("结果目录里缺 .cache/materials.json，请重新运行 materials")
        return json.loads(p.read_text(encoding="utf-8"))

    def search(self) -> dict:
        p = self.cache / "search.json"
        return json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}

    def ctx(self) -> Ctx:
        return Ctx(self.materials(), self.search(), self.settings)


# ---------- materials ----------

def _split_idea(text: str) -> list[str]:
    return [x.strip() for x in re.split(r"\n\s*\n|\n", text) if x.strip()]


def cmd_materials(a):
    paths = [Path(x).expanduser().resolve() for x in a.files]
    if not paths and not a.idea:
        raise UserError("请给出申请人的材料文件（研究设想、前期结果、已发表论文、预实验数据等），或用 --idea 写研究设想")
    for p in paths:
        check_suffix(p, MAT_SUFFIX, "材料")
    if a.type:
        a.type = _kind(a.type)
        if a.type not in TYPES:
            raise UserError(f"--type 只能是 {' / '.join(TYPES)}（也可以写 C类、青基、优青、杰青、面上项目）")
    if a.attr and a.attr not in ATTRS:
        raise UserError(f"--attr 只能是 {' / '.join(ATTRS)}")
    zp.require(a, paths, mode="full")

    mats = []
    if a.idea:
        for j, t in enumerate(_split_idea(a.idea), 1):
            mats.append({"编号": f"M0-{j}", "文件": "申请人口述", "文本": t})
    names = []
    for i, p in enumerate(paths, 1):
        units, _title, _ = read_manuscript(p)
        body = [u for u in units if u["文本"].strip()]
        if not body:
            raise UserError(f"「{p.name}」没读到文字。扫描版 PDF 请改用 Word 或带文字层的 PDF")
        for j, u in enumerate(body, 1):
            mats.append({"编号": f"M{i}-{j}", "文件": p.name, "文本": u["文本"].strip(),
                         "标题": u["类别"] == "标题", "页": u.get("页")})
        names.append({"文件": str(p), "md5": md5_of(p), "编号": f"M{i}"})

    if a.out:
        out = Path(a.out).expanduser().resolve()
    elif paths:
        out = paths[0].parent / "基金申请书初稿"
    else:
        raise UserError("只给了 --idea 时要用 --out 指定结果目录")
    out.mkdir(parents=True, exist_ok=True)
    ws = Workspace(out)
    s = ws.settings
    old = s.get("材料") or []
    if old and [x["文件"] for x in old] != [x["文件"] for x in names] and (out / DRAFT).exists():
        print("注意：材料和上次不一样，段号重新编排了。提纲.json、初稿.json 里的依据段号要按新的「材料/材料.md」核对")
    s["材料"] = names
    s["口述"] = a.idea or s.get("口述", "")
    for k, v in (("项目类型", a.type), ("研究属性", a.attr), ("申请人情况", a.applicant), ("申请代码", a.code)):
        if v:
            s[k] = v.strip()
    s.setdefault("创建时间", time.strftime("%Y-%m-%d %H:%M:%S"))
    ws.cache.mkdir(parents=True, exist_ok=True)
    (ws.cache / "materials.json").write_text(json.dumps(mats, ensure_ascii=False), encoding="utf-8")
    ws.save()
    write_materials_md(out, mats)
    if not (out / OUTLINE).exists():
        (out / OUTLINE).write_text(json.dumps(blank_outline(s), ensure_ascii=False, indent=2), encoding="utf-8")

    n = sum(len(re.sub(r"\s", "", m["文本"])) for m in mats)
    print(f"结果目录：{out}")
    print(f"材料：{len(paths)} 个文件" + ("＋口述" if a.idea else "") + f"，共 {len(mats)} 段、约 {n} 字，编号写在「{MAT_MD}」")
    text = "\n".join(m["文本"] for m in mats)
    need = list(NEEDS) + ([INDEP_NEED] if s.get("项目类型") in YOUTH else [])
    miss = [name for name, rx in need if not rx.search(text)]
    if miss:
        print("材料里好像没有：\n" + "\n".join(f"  - {x}" for x in miss))
        print("先问用户有没有这些材料。没有的部分初稿里会写成【待补充：…】，不会替用户编")
    if not s.get("项目类型"):
        print(f"注意：没写项目类型（--type {' / '.join(TYPES)}）。研究内容多少、要不要写独立性都按类型定，请问用户后补上")
    elif s["项目类型"] in CLASSIFIED and not s.get("研究属性"):
        print(f"注意：{s['项目类型']}按研究属性分类评审，没写 --attr（{' / '.join(ATTRS)}），请问用户")
    print("\n提醒用户：")
    print("  1. 基金委规定不得使用由生成式人工智能直接生成的申请书。这里出的是初稿，帮你理清思路和结构，要你逐段核实、用自己的话重写。")
    print("  2. 材料内容会发送给 AI 助手使用的模型服务；文献检索只发送关键词。未公开的研究设想是否这样处理，请自己判断。")
    print("  3. 研究基础、前期数据只照你给的材料写；材料里没有的会标【待补充】，由你自己补。")
    print(f"\n下一步：读「{MAT_MD}」，提 3～6 组英文关键词检索近 5 年的相近工作：\n  "
          f"{_cmd('search', out, '--q', '<关键词1>', '--q', '<关键词2>')}")


def write_materials_md(out: Path, mats: list[dict]):
    d = out / "材料"
    d.mkdir(exist_ok=True)
    lines = ["# 申请人材料", "", "【M文件-段】是段号。提纲.json、初稿.json 的「依据」写这里的段号；研究基础、前期数据只能照这里写。", "",
             "---", ""]
    cur = None
    for m in mats:
        if m["文件"] != cur:
            cur = m["文件"]
            lines += [f"## {cur}", ""]
        tag = m["编号"] + ("｜标题" if m.get("标题") else "") + (f"｜第 {m['页']} 页" if m.get("页") else "")
        lines += [f"【{tag}】{m['文本']}", ""]
    (d / "材料.md").write_text("\n".join(lines), encoding="utf-8")


def blank_outline(s: dict) -> dict:
    return {"题目": "", "项目类型": s.get("项目类型", ""), "研究属性": s.get("研究属性", ""),
            "科学问题": {"文字": "", "依据": []}, "假说": {"文字": "", "依据": []}, "研究目标": [""],
            "研究内容": [{"标题": "", "要回答的问题": "", "主要做法": "", "对应目标": [1], "依据": []}],
            "与导师课题的区别": {"文字": "", "依据": []}, "缺的材料": []}


def blank_draft(outline: dict) -> dict:
    return {"题目": outline.get("题目", ""),
            "章节": [{"部分": p, "标题": report.HEAD[p], "段落": [{"文字": "", "依据": []}]} for p in DPARTS]}


# ---------- search / find ----------

def cmd_search(a):
    ws = Workspace.open(a.out)
    qs = [q.strip() for q in a.q if q.strip()]
    if not qs:
        raise UserError("请用 --q 写检索词，每组一个 --q，如 --q \"histone lactylation macrophage\"")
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
                            "没有检索结果就不能写立项依据里的研究现状和创新点，不要跳过这一步")
        if oa_failed and not recs:
            failed.append(q)
            print(f"「{q}」：没查成（数据库暂时限流或出错），不记为查过")
            continue
        for r in recs:
            mr_search.merge(store, r, q)
        added += len(store) - before
        print(f"「{q}」：{len(recs)} 条结果，新增 {len(store) - before} 篇")
    works = mr_search.number(list(store.values()))
    data = {"works": works, "queries": old.get("queries", []) + [q for q in todo if q not in failed], "起始年份": since,
            "notes": old.get("notes", []) + sr.notes}
    (ws.cache / "search.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    (ws.out / SEARCH_MD).write_text(mr_search.render_md(data), encoding="utf-8")
    print(f"\n共 {len(works)} 篇（{since} 年至今），写在「{SEARCH_MD}」")
    for n in sr.notes:
        print(f"注意：{n}")
    if failed:
        print(f"注意：{len(failed)} 组检索词没查成：{'；'.join(failed)}。过一两分钟用同样的 --q 再运行一次 search，"
              "已查到的文献会保留")
    if added == 0 and not failed:
        print("这次没检索到新文献，换更具体的说法（对象 + 机制或方法）再查一组")
    print(f"\n下一步：读「{SEARCH_MD}」找相近工作，按 SKILL.md 填写 {OUTLINE}，然后：\n  {_cmd('outline', ws.out)}")


def cmd_find(a):
    ws = Workspace.open(a.out)
    if not a.words:
        raise UserError("请写关键词")
    hits = 0
    for m in ws.materials():
        if all(w.lower() in m["文本"].lower() for w in a.words):
            print(f"【{m['编号']}｜{m['文件']}】{m['文本'][:600]}")
            hits += 1
            if hits >= 40:
                print("\n结果太多，请多加一个关键词缩小范围")
                return
    if not hits:
        print(f"材料里没有同时包含「{'」「'.join(a.words)}」的段落。要写这方面内容就写成【待补充：…】请用户补")
    else:
        print(f"\n共 {hits} 段")


# ---------- outline ----------

def cmd_outline(a):
    ws = Workspace.open(a.out)
    d, err = load_json(ws.out / OUTLINE)
    res = check_outline(d, err, ws.ctx())
    if not res.filled:
        print(f"{OUTLINE} 还没有填。按 SKILL.md 先检索，再写科学问题、研究目标、研究内容，然后运行 outline。")
        return
    for e in res.errors:
        print(f"要改：{e}")
    for w in res.warnings:
        print(f"提醒：{w}")
    if not res.ok:
        print(f"还有 {len(res.errors)} 处要改")
        return
    kind = (d.get("项目类型") or ws.settings.get("项目类型"))
    for k in ("项目类型", "研究属性"):
        if d.get(k):
            ws.settings[k] = d[k]
    contents = [c for c in d.get("研究内容") or [] if isinstance(c, dict)]
    md5 = _md5_text(ws.out / OUTLINE)
    if not a.confirm:
        print(f"\n提纲通过核对：{len(contents)} 项研究内容（{kind}一般不超过 {MAX_CONTENTS.get(kind, 5) - 1} 项）；"
              f"要用户补的 {len(res.holes)} 处。")
        print("先把题目、科学问题、研究目标、各项研究内容（及与导师课题的区别）列给用户看，问清楚是不是用户想做的。"
              f"用户确认后再运行：\n  {_cmd('outline', ws.out, '--confirm')}")
        ws.save()
        return
    ws.settings["提纲确认"] = {"时间": time.strftime("%Y-%m-%d %H:%M:%S"), "md5": md5}
    ws.save()
    dp = ws.out / DRAFT
    if not dp.exists():
        dp.write_text(json.dumps(blank_draft(d), ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"已记下用户确认的提纲，生成了 {DRAFT} 框架。")
    else:
        print(f"已记下用户确认的提纲（{DRAFT} 已存在，保留原内容）。")
    print(f"下一步：按 SKILL.md 和 references/初稿格式.md 逐部分起草 {DRAFT}，然后：\n  {_cmd('check', ws.out)}")


def _outline_state(ws: Workspace) -> tuple[dict | None, list[str]]:
    conf = ws.settings.get("提纲确认")
    if not conf:
        raise UserError(f"提纲还没经用户确认。先运行 outline，把提纲给用户看，确认后 outline --confirm：\n  {_cmd('outline', ws.out)}")
    notes = []
    if _md5_text(ws.out / OUTLINE) != conf.get("md5"):
        notes.append("提纲.json 在用户确认后改过。改动大的话（科学问题、研究内容变了）请再给用户看一遍并重新 outline --confirm")
    d, _ = load_json(ws.out / OUTLINE)
    for m in ws.settings.get("材料") or []:
        p = Path(m["文件"])
        if p.exists() and md5_of(p) != m["md5"]:
            notes.append(f"材料「{p.name}」在 materials 之后改过了，重新运行 materials 再核对")
    return d, notes


# ---------- check / build ----------

def run_check(ws: Workspace):
    outline, notes = _outline_state(ws)
    ctx = ws.ctx()
    d, err = load_json(ws.out / DRAFT)
    res = check_draft(d, err, ctx, outline)
    return d, res, ctx, outline, notes


def cmd_check(a):
    ws = Workspace.open(a.out)
    d, res, ctx, _, notes = run_check(ws)
    for n in notes:
        print(f"提醒：{n}")
    if not res.filled:
        print(f"{DRAFT} 还没有写。按 SKILL.md 逐部分起草，然后运行 check。")
        return
    for e in res.errors:
        print(f"要改：{e}")
    for w in res.warnings:
        print(f"提醒：{w}")
    print(f"\n正文约 {res.chars} 字（粗估 {res.chars / 900:.0f} 页）；引用检索文献 {len(res.cited)} 篇；"
          f"【待补充】{len(res.holes)} 处；研究方案里的建议值 {len(res.suggest)} 处")
    if res.ok:
        print(f"全部通过。生成结果：\n  {_cmd('build', ws.out)}")
    else:
        print(f"还有 {len(res.errors)} 处要改")


def cmd_build(a):
    ws = Workspace.open(a.out)
    d, res, ctx, outline, notes = run_check(ws)
    if not res.filled:
        raise UserError(f"{DRAFT} 还没有写")
    if not res.ok:
        raise UserError(f"还有 {len(res.errors)} 处要改，先运行 check 按提示改好：\n  {_cmd('check', ws.out)}")
    ores = check_outline(outline, "", ctx) if outline else None
    paths = [report.write_docx(ws.out, d, res, ctx), report.write_holes(ws.out, res, ores),
             report.write_declaration(ws.out, ws.search(), ws.settings), report.write_selfcheck(ws.out, res, ws.settings)]
    for n in notes:
        print(f"提醒：{n}")
    print(f"正文约 {res.chars} 字；【待补充】{len(res.holes)} 处；引用检索文献 {len(res.cited)} 篇；研究方案建议值 {len(res.suggest)} 处。")
    print("已生成：\n" + "\n".join(f"  {p}" for p in paths))
    print("\n告诉用户：初稿只是起点，要逐段核实、用自己的话重写，补齐【待补充】，读过原文再保留参考文献；"
          "改完后可以用「自然基金申请书模拟函评」技能评一遍。")


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="grant_draft.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    m = sub.add_parser("materials", help="读申请人的材料，按段编号")
    m.add_argument("files", nargs="*", help="材料文件（.docx / .pdf / .md / .txt / .tex），可写多个")
    m.add_argument("--idea", help="申请人口述的研究设想（用户原话，不要替用户扩写）")
    m.add_argument("--type", help=f"项目类型：{' / '.join(TYPES)}")
    m.add_argument("--attr", help=f"研究属性：{' / '.join(ATTRS)}")
    m.add_argument("--code", help="申请代码，如 H1810")
    m.add_argument("--applicant", help="申请人情况（职称、博士毕业几年、是否博后、导师方向）")
    m.add_argument("--out", help="结果目录，默认在第一个材料旁边新建「基金申请书初稿」")
    zp.add_args(m, full=True)
    s = sub.add_parser("search", help="检索近几年相近工作")
    s.add_argument("out", help="结果目录")
    s.add_argument("--q", action="append", default=[], help="检索词，可写多个 --q")
    s.add_argument("--years", type=int, default=5, help="查最近几年，默认 5（以第一次检索时为准）")
    s.add_argument("--n", type=int, default=15, help="每个数据库每组检索词取几条，默认 15")
    f = sub.add_parser("find", help="按关键词在材料里找段落")
    f.add_argument("out", help="结果目录")
    f.add_argument("words", nargs="*", help="关键词，多个词表示同时包含")
    o = sub.add_parser("outline", help="核对提纲.json；用户确认后加 --confirm")
    o.add_argument("out", help="结果目录")
    o.add_argument("--confirm", action="store_true", help="用户已经看过提纲并确认")
    c = sub.add_parser("check", help="核对初稿.json")
    c.add_argument("out", help="结果目录")
    b = sub.add_parser("build", help="生成申请书初稿.docx 等")
    b.add_argument("out", help="结果目录")
    a = ap.parse_args(argv)
    try:
        {"materials": cmd_materials, "search": cmd_search, "find": cmd_find, "outline": cmd_outline,
         "check": cmd_check, "build": cmd_build}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法写入 {err.filename}。" + ("如果这个文件正在 Word / WPS 里打开，请先关掉再运行。"
                                                 if name.endswith(".docx") else ""), file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
