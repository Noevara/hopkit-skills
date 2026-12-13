"""国家社科基金年度项目（重点、一般、青年、西部）申请书初稿：根据申请人自己的研究设想、前期成果，
和申请人从知网导出的文献、从国家社科基金项目数据库查到的已立项同类项目，先定提纲（课题名称、选题要点、主要目标、
重点难点、框架提纲、与同类项目的区别），申请人确认后再起草《课题论证活页》六部分初稿和申请书表三研究基础初稿。
每段标依据；材料里没有的写成【待补充：…】，不编数据、不编成果、不凭记忆引文献；活页匿名。初稿要申请人本人核实、重写后才能用。

  eligible   申报资格自查：按 2026 年申报公告判断能报哪几类（职称学位、青年年龄线、西部单位、在读、限项）
  materials  读申请人的材料（研究设想、前期成果、简历…），按段编号，列出缺什么
  import     导入知网导出的文献（Refworks / EndNote / NoteExpress / 自定义 / GB/T 7714）和国家社科基金同类项目清单
  search     用关键词检索 OpenAlex 和 Semantic Scholar 近几年的外文文献（只发送关键词）
  find       按关键词在材料里找段落
  outline    核对提纲.json；申请人确认后加 --confirm，生成初稿.json 框架
  check      核对初稿.json：依据、数字、年份、文献和同类项目、研究基础逐句能在材料里找到、匿名、7000 字和 300 字
  build      生成课题论证活页初稿.docx、研究基础初稿.docx、待补充清单.md、AI使用说明草稿.md、提交前自查清单.md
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

import mr_search  # noqa: E402
import nd_report as report  # noqa: E402
import ns_eligible as ne  # noqa: E402
import ns_import as ni  # noqa: E402
import ns_sheet  # noqa: E402
import zy_privacy as zp  # noqa: E402
from mr_read import MS_SUFFIX, UserError, check_suffix, md5_of, read_manuscript  # noqa: E402
from nd_check import DPARTS, RTYPES, TYPES, Ctx, check_draft, check_outline, load_json  # noqa: E402

SETTINGS = "设置.json"
OUTLINE = "提纲.json"
DRAFT = "初稿.json"
MAT_MD = "材料/材料.md"
SEARCH_MD = "检索结果.md"
DIRECTIONS = HERE.parent / "references" / "directions_2026.txt"
LEAD = ("提纲.json、初稿.json 里引用的文献和同类项目只能来自这里：文献写编号（L3），同类项目写编号（P2），"
        "生成时程序换成 [n] 和项目名称。这里没有合适的，写成【待补充：…】，不凭记忆引。")
NEEDS = (
    ("研究设想（想研究什么问题、从什么角度、为什么值得做）", re.compile(r"设想|想法|问题|拟|打算|计划|视角|角度|关注")),
    ("前期成果（自己发表的论文、著作、主持或参与的项目）", re.compile(r"发表|论文|期刊|专著|出版|主持|参与|项目|CSSCI|结项")),
    ("资料或调研基础（田野点、访谈、数据库、档案、问卷）", re.compile(r"调研|访谈|田野|问卷|数据库|档案|样本|资料|数据|个案|案例")),
)


def _cmd(*parts):
    sk = str(HERE.parent)
    tail = " ".join(f'"{p}"' for p in parts)
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/nssf_draft.py" {tail}'


def directions() -> list[str]:
    return ns_sheet.load_directions(DIRECTIONS)


_TYPE_ALIAS = {"A": "重点", "B": "一般", "C": "青年", "X": "西部"}
_RTYPE_ALIAS = {"A": "基础研究", "B": "应用研究", "C": "综合研究", "D": "其他研究"}


def _type(v: str | None) -> str:
    t = re.sub(r"[\s（）()]|国家社科基金|国家社会科学基金", "", v or "")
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
            raise UserError(f"{p} 不是社科初稿的结果目录（里面没有 {SETTINGS}）。请先运行 materials：\n  "
                            f"{_cmd('materials', '<材料文件>', '--type', '<项目类别>', '--out', '<结果目录>')}")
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

    def save_search(self, data: dict):
        self.cache.mkdir(parents=True, exist_ok=True)
        (self.cache / "search.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        (self.out / SEARCH_MD).write_text(ni.render_search(data, lead=LEAD), encoding="utf-8")

    def title(self) -> str:
        d, _ = load_json(self.out / OUTLINE)
        return str((d or {}).get("课题名称") or "").strip()

    def ctx(self) -> Ctx:
        return Ctx(self.materials(), self.search(), self.settings, directions())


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


# ---------- materials ----------

def _split_idea(text: str) -> list[str]:
    return [x.strip() for x in re.split(r"\n\s*\n|\n", text) if x.strip()]


def cmd_materials(a):
    paths = [Path(x).expanduser().resolve() for x in a.files]
    if not paths and not a.idea:
        raise UserError("请给出申请人的材料文件（研究设想、前期成果清单、简历、调研情况等），或用 --idea 写研究设想")
    for p in paths:
        check_suffix(p, MS_SUFFIX, "材料")
    if a.type:
        a.type = _type(a.type)
        if a.type not in TYPES:
            raise UserError(f"--type 只能是 {' / '.join(TYPES)}（本技能只写年度项目这四类）")
    if a.rtype:
        a.rtype = _rtype(a.rtype)
        if a.rtype not in RTYPES:
            raise UserError(f"--rtype 只能是 {' / '.join(RTYPES)}（申请书数据表里的「研究类型」）")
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
        out = paths[0].parent / "社科基金申请书初稿"
    else:
        raise UserError("只给了 --idea 时要用 --out 指定结果目录")
    out.mkdir(parents=True, exist_ok=True)
    ws = Workspace(out)
    s = ws.settings
    old = s.get("材料") or []
    if old and [x["文件"] for x in old] != [x["文件"] for x in names] and (out / OUTLINE).exists():
        print("注意：材料和上次不一样，段号重新编排了。提纲.json、初稿.json 里的依据段号要按新的「材料/材料.md」核对")
    s["材料"] = names
    s["口述"] = a.idea or s.get("口述", "")
    for k, v in (("项目类别", a.type), ("研究类型", a.rtype), ("学科", a.discipline), ("申请人", a.applicant),
                 ("单位", a.unit), ("导师", a.advisor)):
        if v:
            s[k] = v.strip()
    if a.members:
        s["成员"] = _names(a.members)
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
    miss = [name for name, rx in NEEDS if not rx.search(text)]
    if miss:
        print("材料里好像没有：\n" + "\n".join(f"  - {x}" for x in miss))
        print("先问用户有没有这些材料。没有的部分初稿里会写成【待补充：…】，不会替用户编")
    if re.search(r"博士(?:学位)?论文|博士后出站报告", text):
        print("注意：材料里提到博士论文或博士后出站报告。问用户是不是以它为基础申报：是的话研究基础要写清联系和区别，"
              "预期成果与原论文重复不超过 60%")
    if not s.get("项目类别"):
        print(f"注意：没写项目类别（--type {' / '.join(TYPES)}）。请问用户后重新运行 materials 补上")
    if not s.get("研究类型"):
        print(f"注意：没写研究类型（--rtype {' / '.join(RTYPES)}）。研究计划年限按它定，请问用户")
    if not s.get("学科"):
        print("注意：没写学科（--discipline，如「社会学·劳动社会学」），请问用户")
    if not s.get("申请人"):
        print("注意：没给申请人姓名和单位（--applicant / --unit），活页匿名检查只查常见写法。"
              "可以问用户要，只在本机比对，不写进任何结果文件")
    print("\n提醒用户：")
    print("  1. 申报公告要求如实填写材料。这里出的是初稿，帮你理清思路和结构，要你逐段核实、用自己的话重写。")
    print("  2. 材料内容会发送给 AI 助手使用的模型服务；外文检索只发送关键词；姓名单位只在本机比对。"
          "未公开的研究设想是否这样处理，请自己判断。")
    print("  3. 研究基础、调研资料只照你给的材料写；材料里没有的会标【待补充】，由你自己补。")
    print(f"\n下一步：请用户在知网按课题关键词检索近 5 年文献，勾选相关的导出成 .txt（Refworks 或「自定义」并勾上摘要和基金），"
          f"再到国家社科基金项目数据库按关键词查近五年立项，把结果复制成 .txt 或 .xlsx，然后：\n  "
          f"{_cmd('import', out, '<知网导出.txt>', '--projects', '<同类项目.txt>')}")


def write_materials_md(out: Path, mats: list[dict]):
    d = out / "材料"
    d.mkdir(exist_ok=True)
    lines = ["# 申请人材料", "", "【M文件-段】是段号。提纲.json、初稿.json 的「依据」写这里的段号；研究基础、调研资料只能照这里写。", "",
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
    item = {"文字": "", "依据": []}
    d = {"课题名称": "", "项目类别": s.get("项目类别", ""), "研究类型": s.get("研究类型", ""),
         "选题要点": {"具体问题": dict(item), "研究视角": dict(item), "核心概念": dict(item)},
         "主要目标": [""], "重点": dict(item), "难点": dict(item),
         "框架提纲": [{"标题": "", "要点": "", "对应目标": [1], "依据": []}],
         "与同类项目的区别": [{"项目": "", "区别": "", "依据": []}],
         "预期成果": {"形式": [], "说明": "", "依据": []},
         "研究计划": {"年限": "", "文字": "", "依据": []}, "缺的材料": []}
    if s.get("项目类别") == "西部":
        d["立足西部"] = dict(item)
    return d


def blank_draft(outline: dict) -> dict:
    return {"课题名称": outline.get("课题名称", ""),
            "章节": [{"部分": p, "段落": [{"文字": "", "依据": []}]} for p in DPARTS]}


# ---------- import / search / find ----------

def cmd_import(a):
    ws = Workspace.open(a.out)
    files = [Path(x).expanduser().resolve() for x in a.files]
    pfiles = [Path(x).expanduser().resolve() for x in a.projects]
    if not files and not pfiles:
        raise UserError("请给出知网导出的文献文件，或用 --projects 给出同类项目清单")
    for f in files + pfiles:
        if not f.exists():
            raise UserError(f"找不到文件：{f}")
    title = ws.title()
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
        for r in recs:
            mr_search.merge(store, r, f"知网导入：{f.name}")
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
    if title:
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
    print(f"\n下一步：读「{SEARCH_MD}」找相近研究和同类项目；按 SKILL.md 填写 {OUTLINE}，然后：\n  {_cmd('outline', ws.out)}")


def cmd_search(a):
    ws = Workspace.open(a.out)
    qs = [q.strip() for q in a.q if q.strip()]
    if not qs:
        raise UserError("请用 --q 写检索词，每组一个 --q，如 --q \"platform algorithmic management delivery riders\"")
    title = ws.title()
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
            raise UserError("连不上 OpenAlex 和 Semantic Scholar，请检查网络后再运行 search。已导入的知网文献不受影响")
        if oa_failed and not recs:
            failed.append(q)
            print(f"「{q}」：没查成（数据库暂时限流或出错），不记为查过")
            continue
        for r in recs:
            mr_search.merge(store, r, q)
        added += len(store) - before
        print(f"「{q}」：{len(recs)} 条结果，新增 {len(store) - before} 篇")
    works = list(store.values())
    if title:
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
        print("提醒：还没导入知网文献。社科选题的国内研究主要在知网，只靠这两个库，学术史和同类项目对照会漏掉大部分国内同行")
    print(f"\n下一步：读「{SEARCH_MD}」；按 SKILL.md 填写 {OUTLINE}，然后：\n  {_cmd('outline', ws.out)}")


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
    hits = 0
    for m in ws.materials():
        if all(t(m["文本"]) for t in tests):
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
        print(f"{OUTLINE} 还没有填。按 SKILL.md 先导入知网文献和同类项目，再写课题名称、选题要点、目标和框架，然后运行 outline。")
        return
    for e in res.errors:
        print(f"要改：{e}")
    for w in res.warnings:
        print(f"提醒：{w}")
    if not res.ok:
        print(f"还有 {len(res.errors)} 处要改")
        return
    for k in ("项目类别", "研究类型"):
        if d.get(k):
            ws.settings[k] = d[k]
    if d.get("课题名称"):
        ws.settings["课题名称"] = d["课题名称"]
    frame = [c for c in d.get("框架提纲") or [] if isinstance(c, dict)]
    md5 = _md5_text(ws.out / OUTLINE)
    if not a.confirm:
        print(f"\n提纲通过核对：课题名称 {ns_sheet.title_len(res.title)} 字；框架 {len(frame)} 条；要用户补的 {len(res.holes)} 处。")
        print("先把课题名称、具体问题和研究视角、主要目标、重点难点、框架提纲、与同类项目的区别、预期成果和研究计划列给用户看，"
              f"问清楚是不是用户想做的。用户确认后再运行：\n  {_cmd('outline', ws.out, '--confirm')}")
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
        notes.append("提纲.json 在用户确认后改过。改动大的话（课题名称、框架变了）请再给用户看一遍并重新 outline --confirm")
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


def _summary(res) -> str:
    intro = res.sheet.parts.get("选题说明", {}).get("正文字数", 0) if res.sheet else 0
    return (f"活页论证约 {res.words} 字（上限 {ns_sheet.LIMIT_TOTAL}），选题说明约 {intro} 字（上限 {ns_sheet.LIMIT_INTRO}）；"
            f"引用文献 {len(res.cited)} 篇、同类项目 {len(res.pcited)} 个；【待补充】{len(res.holes)} 处；起草时的建议 {len(res.suggest)} 处")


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
    print("\n" + _summary(res))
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
    paths = [report.write_sheet_docx(ws.out, d, res, ctx), report.write_basis_docx(ws.out, d, res, ctx),
             report.write_holes(ws.out, res, ores), report.write_declaration(ws.out, ws.search(), ws.settings),
             report.write_selfcheck(ws.out, res, ws.settings)]
    for n in notes:
        print(f"提醒：{n}")
    print(_summary(res) + "。")
    print("已生成：\n" + "\n".join(f"  {p}" for p in paths if p))
    print("\n告诉用户：初稿只是起点，要逐段核实、用自己的话重写，补齐【待补充】，读过原文再保留参考文献；"
          "活页不能有任何透露身份的信息；改完后可以用「社科基金申请书模拟评审」技能评一遍。")


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="nssf_draft.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    g = sub.add_parser("eligible", help="申报资格自查（不需要材料）")
    ne.add_args(g)
    m = sub.add_parser("materials", help="读申请人的材料，按段编号")
    m.add_argument("files", nargs="*", help="材料文件（.docx / .pdf / .md / .txt），可写多个")
    m.add_argument("--idea", help="申请人口述的研究设想（用户原话，不要替用户扩写）")
    m.add_argument("--type", help=f"项目类别：{' / '.join(TYPES)}")
    m.add_argument("--rtype", help=f"研究类型：{' / '.join(RTYPES)}（申请书数据表里选的）")
    m.add_argument("--discipline", help="学科和方向，如「社会学·劳动社会学」")
    m.add_argument("--applicant", help="申请人姓名（只用来在本机查活页里有没有泄露，不写进结果文件）")
    m.add_argument("--unit", help="申请人单位（同上）")
    m.add_argument("--members", help="课题组成员姓名，逗号分隔（同上）")
    m.add_argument("--advisor", help="导师姓名（同上）")
    m.add_argument("--out", help="结果目录，默认在第一个材料旁边新建「社科基金申请书初稿」")
    zp.add_args(m, full=True)
    im = sub.add_parser("import", help="导入知网文献和国家社科基金同类项目")
    im.add_argument("out", help="结果目录")
    im.add_argument("files", nargs="*", help="知网导出的文献文件（.txt），可写多个")
    im.add_argument("--projects", action="append", default=[], help="同类项目清单（.txt / .csv / .xlsx），可写多个")
    s = sub.add_parser("search", help="检索近几年外文文献")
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
    b = sub.add_parser("build", help="生成活页初稿.docx 等")
    b.add_argument("out", help="结果目录")
    a = ap.parse_args(argv)
    try:
        {"eligible": cmd_eligible, "materials": cmd_materials, "import": cmd_import, "search": cmd_search,
         "find": cmd_find, "outline": cmd_outline, "check": cmd_check, "build": cmd_build}[a.cmd](a)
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
