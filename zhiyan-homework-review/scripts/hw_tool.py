"""错题与试卷分析：家长整理孩子的错题、出同类练习；老师做试卷分析。给家长、老师用，不给孩子直接用。

  new 名称 [--grade 四年级] [--dir .]          建 错题分析/名称/ 和 孩子.md（只写昵称、年级，不写真名、学校）
  new 名称 --class [--dir .]                   建 试卷分析/名称/ 和 成绩表.xlsx 模板（老师用）
  read 文件或文件夹 ... --out 错题分析/名称 [--names "王小明"] [--confirm] [--no-ocr]
        读错题（Word、PDF、md、txt、照片），打码后写 错题素材.md
  add 错题分析/名称/错题.json
        记进错题本、排重做日期；写 错题本.docx、同类练习.docx（给孩子，不带答案）、家长讲解.docx、薄弱点.md
  review [错题分析/名称] [--date 2026-11-20]   今天该重做的：今日重做.docx（给孩子）、今日重做_家长版.docx
  mark --id W001,W002 --result 对|错 [错题分析/名称]
  practice 错题分析/名称/练习.json              按薄弱知识点出的练习卷：练习卷.docx、练习卷_家长版.docx、练习说明.md
  class 成绩表.xlsx [--pass 60] [--good 85]     老师用：试卷分析.xlsx（本机看，真名）、试卷分析.md（代号，AI 读）
  doctor                                        查依赖和密钥（不扣费）
退出码 0 完成，2 有要改的或要用户决定的，3 有识别失败的（原命令再跑一次），4 识别费用要先确认（没扣费），1 出错。
数字（错了几次、得分率、难度、区分度）都是脚本算的；AI 只读 .md，写完的文字用 zy_life.py check --domain edu 核对。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import hashlib
import json
import os
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import hw_word as hw  # noqa: E402

CHILD_MD, BOOK, BOOK_DOCX, SIM_DOCX, GUIDE_DOCX, WEAK_MD = "孩子.md", "错题本.json", "错题本.docx", "同类练习.docx", "家长讲解.docx", "薄弱点.md"
TODAY_DOCX, TODAY_ANS = "今日重做.docx", "今日重做_家长版.docx"
QUIZ_DOCX, QUIZ_ANS, QUIZ_MD = "练习卷.docx", "练习卷_家长版.docx", "练习说明.md"
CHECK_MD, WRONG_MD = "核对清单.md", "错题素材.md"
OWN = {CHILD_MD, BOOK, BOOK_DOCX, SIM_DOCX, GUIDE_DOCX, WEAK_MD, TODAY_DOCX, TODAY_ANS, QUIZ_DOCX, QUIZ_ANS, QUIZ_MD,
       CHECK_MD, WRONG_MD, "错题.json", "练习.json"}
INTERVALS = (1, 3, 7, 15, 30)
MASTER_STREAK = 3
CAUSES = hw.CAUSES
FAN = re.compile(r"范文|参考作文|例文|下水文|优秀作文")


UserError = hw.UserError


def disclaimer() -> str:
    import zy_life
    return zy_life.disclaimer("edu")


_DATE = re.compile(r"(20\d\d)\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})")


def pdate(v, what: str) -> _dt.date:
    m = _DATE.search(str(v or ""))
    if not m:
        raise UserError(f"{what}「{v}」看不懂，写成 2026-11-20 这样")
    try:
        return _dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise UserError(f"{what}「{v}」不是有效日期") from None


def today_of(a) -> _dt.date:
    t = getattr(a, "today", None)
    if t and os.environ.get("ZY_HW_TEST") != "1":
        raise UserError("不用写 --today：日期按这台电脑的今天算，去掉 --today 再跑")
    return pdate(t, "--today") if t else _dt.date.today()


def read_json(path, what: str):
    p = Path(path).expanduser()
    if not p.is_file():
        raise UserError(f"找不到{what}：{p}")
    try:
        return json.loads(p.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise UserError(f"{p.name} 不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列附近：{e.msg}）") from None


def _table(head, rows) -> list[str]:
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    out += ["| " + " | ".join(str(x).replace("|", "／").replace("\n", " ") for x in r) + " |" for r in rows]
    return out


def write_check(path: Path, title: str, finds: list, note: str):
    import tch_spec as ts
    out = [f"# {title}：要先改的", "", f"本文件由 hw_tool.py 生成。{note}", ""]
    for lvl in (ts.FAIL, ts.WARN, ts.ASK):
        fs = [f for f in finds if f[0] == lvl]
        if fs:
            out += [f"## {lvl}（{len(fs)} 处）", ""] + _table(["位置", "问题", "说明", "怎么改"], [[f[2], f[1], f[3], f[4]] for f in fs]) + [""]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(out), encoding="utf-8")


def renderer_ctx():
    import zy_tmp
    return zy_tmp.work_tmp("hw-")

# ---------------------------------------------------------------- new、read


CHILD_TEMPLATE = """# 孩子

只写下面这几项。**不要写真名、学校、班级、学号**：错题照片上有的话，读的时候会自动换成代号。

- 昵称：{nick}
- 年级：{grade}
- 教材版本：（例如 人教版、北师大版、苏教版；不知道就空着）
- 要整理的科目：（例如 数学、语文）
- 家长想先解决的：（例如 计算总出错、应用题读不懂）
"""


def cmd_new(a) -> int:
    name = a.name.strip()
    if not name or len(name) > 30 or re.search(r'[\\/:*?"<>|]', name) or name in (".", ".."):
        raise UserError("名称要是 1～30 个字，不能有 \\ / : * ? \" < > |")
    if a.cls:
        import hw_class
        folder = Path(a.dir).expanduser() / "试卷分析" / name
        folder.mkdir(parents=True, exist_ok=True)
        p = folder / hw_class.TEMPLATE
        if p.exists():
            print(f"已经有 {p}，没有改动")
        else:
            hw_class.write_template(p)
            print(f"建好了：{p}")
        print("下一步：老师把阅卷系统导出的小题分贴进「小题得分」，在「题目」表填每题的分值和知识点，然后运行 class。")
        return 0
    folder = Path(a.dir).expanduser() / "错题分析" / name
    folder.mkdir(parents=True, exist_ok=True)
    p = folder / CHILD_MD
    if p.exists():
        print(f"已经有 {p}，没有改动")
    else:
        p.write_text(CHILD_TEMPLATE.format(nick=name, grade=a.grade or "（例如 四年级）"), encoding="utf-8")
        print(f"建好了：{p}")
    print(f"下一步：把错题照片、试卷或打字的题放进 {folder}，运行 read。拍照前把姓名、学校、班级遮住或裁掉。")
    return 0


def cmd_read(a) -> int:
    import zy_qread as qr
    names = [x.strip() for x in re.split(r"[,，、\s]+", a.names or "") if x.strip()]
    try:
        return qr.read(a.paths, Path(a.out).expanduser(), names=names, confirm=a.confirm, no_ocr=a.no_ocr, own=OWN,
                       md_name=WRONG_MD, tool="hw_tool.py",
                       next_step="下一步：按 references/错题和练习题格式.md 写 错题.json（错因从 8 个里选，讲解写成先问孩子再提示），再运行 add。")
    except qr.ReadError as e:
        raise UserError(str(e)) from None

# ---------------------------------------------------------------- 错题本


def stem_key(s) -> str:
    t = re.sub(r"[\s　，。、；：？！,.;:?!（）()\[\]【】“”\"'‘’_＿]", "", str(s or ""))
    return hashlib.md5(t.encode("utf-8")).hexdigest()[:12]


def load_book(p: Path) -> dict:
    if not p.exists():
        return {"版本": 1, "错题": []}
    d = read_json(p, "错题本")
    if not isinstance(d, dict) or not isinstance(d.get("错题"), list):
        raise UserError(f"{p.name} 不像错题本（要有「错题」列表）")
    return d


def save_book(p: Path, d: dict):
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, p)


def book_of(arg) -> Path:
    p = Path(arg or ".").expanduser()
    return p if p.suffix.lower() == ".json" else p / BOOK


def _causes(v) -> list[str]:
    xs = re.split(r"[、,，;；\s]+", v) if isinstance(v, str) else list(v or [])
    return [str(x).strip() for x in xs if str(x).strip()]


def _abs_fig(d: dict, base: Path):
    fig = d.get("图") or d.get("图片")
    if not fig:
        return None
    fp = Path(str(fig)).expanduser()
    return str(fp if fp.is_absolute() else (base / fp).resolve())


def _sim(d: dict, base: Path) -> dict:
    e = {k: d[k] for k in ("题型", "题干", "选项", "难度", "check", "评分要点") if d.get(k) not in (None, "", [])}
    for k in ("答案", "正确答案"):
        if d.get(k) not in (None, ""):
            e.setdefault("答案", d[k])
    for k in ("解析", "思路", "讲解"):
        if d.get(k):
            e.setdefault("解析", d[k])
    if _abs_fig(d, base):
        e["图"] = _abs_fig(d, base)
    return e


def lint_wrong(i: int, w, finds: list, notes: list):
    """错题本身的检查（题目格式另由 tch_spec 查）。"""
    import tch_spec as ts
    tag = f"第{i}道错题"
    if not isinstance(w, dict):
        finds.append((ts.FAIL, "格式不对", tag, "要写成 {\"科目\": …, \"题干\": …}", "按 references/错题和练习题格式.md 改"))
        return tag, []
    if not str(w.get("科目") or "").strip():
        finds.append((ts.FAIL, "缺科目", tag, "没写「科目」", "补上，例如 数学、语文"))
    cs = _causes(w.get("错因"))
    if not cs:
        finds.append((ts.FAIL, "缺错因", tag, "没写「错因」", "从这几个里选 1～2 个：" + "、".join(CAUSES)))
    for c in cs:
        if c not in CAUSES:
            finds.append((ts.FAIL, "错因不认识", tag, f"「{c}」", "只能从这几个里选：" + "、".join(CAUSES)))
    if not str(w.get("知识点") or "").strip():
        notes.append((ts.WARN, "缺知识点", tag, "没写「知识点」，薄弱点里归到「没写知识点」", "补上，例如「两位数乘两位数」"))
    if not str(w.get("思路") or w.get("讲解") or "").strip():
        notes.append((ts.WARN, "缺思路", tag, "没写给家长的「思路」", "写这道题怎么想，家长照着引导"))
    asks = hw.ask_list(w)
    if len(asks) < 2:
        notes.append((ts.WARN, "引导提问太少", tag, f"「引导提问」有 {len(asks)} 个", "写 2～3 个家长可以问孩子的问题"))
    elif len(asks) > 3:
        notes.append((ts.WARN, "引导提问太多", tag, f"「引导提问」有 {len(asks)} 个", "留 2～3 个最关键的"))
    texts = [w.get(k) for k in ("思路", "讲解", "评分要点", "正确答案", "常见误区")]
    texts += [s.get(k) for s in (w.get("同类题") or []) if isinstance(s, dict) for k in ("答案", "解析", "思路", "评分要点")]
    if hw.is_open(w) or any(hw.is_open(s) for s in (w.get("同类题") or []) if isinstance(s, dict)):
        if any(FAN.search(str(t or "")) or len(str(t or "")) > 300 for t in texts):
            finds.append((ts.FAIL, "写了范文", tag, "作文、写话类的题只写思路和评分要点（每项 300 字以内），不写范文",
                          "删掉范文，改成「可以从哪几方面写、怎样算写得好」"))
    mine, right = str(w.get("孩子的答案") or "").strip(), str(w.get("正确答案") or "").strip()
    if mine and right and mine.upper() == right.upper():
        notes.append((ts.WARN, "答案一样", tag, "孩子的答案和正确答案写的一样", "确认是不是抄错了"))
    return tag, cs


def weak_md(book: list[dict], today: _dt.date, added=0, again=0, notes=()) -> str:
    act = [w for w in book if w.get("状态") != "已掌握"]
    due = [w for w in act if (w.get("下次重做") or "9999") <= today.isoformat()]
    nxt = Counter(w.get("下次重做") for w in act)
    week = [(today + _dt.timedelta(i)).isoformat() for i in range(1, 8)]
    out = ["# 薄弱点", "", "本文件由 hw_tool.py 生成，道数、次数和日期都是脚本数的。", "",
           f"- 共 {len(book)} 道错题：重做中 {len(act)} 道，已掌握 {len(book) - len(act)} 道"
           + (f"；这次新加 {added} 道、又错 {again} 道" if added or again else ""),
           f"- 今天（{today}）该重做 {len(due)} 道",
           "- 接下来 7 天：" + ("、".join(f"{d[5:]} {nxt[d]} 道" for d in week if nxt[d]) or "没有")]
    g: dict = defaultdict(lambda: [0, 0, 0, 0, Counter()])
    for w in book:
        x = g[(w.get("科目") or "未分科", w.get("知识点") or "没写知识点")]
        x[0] += 1
        x[1 if w.get("状态") != "已掌握" else 2] += 1
        x[3] += int(w.get("错的次数") or 1)
        x[4].update(w.get("错因") or [])
    rows = sorted(g.items(), key=lambda kv: (-kv[1][3], -kv[1][1], kv[0]))
    top = [f"{s}·{k}（错了 {v[3]} 次）" for (s, k), v in rows if v[1]][:3]
    if top:
        out.append("- 错得最多的知识点：" + "、".join(top))
    out += ["", "## 按知识点", ""]
    out += _table(["科目", "知识点", "错题", "重做中", "已掌握", "累计错的次数", "主要错因"],
                  [[s, k, v[0], v[1], v[2], v[3], "、".join(c for c, _ in v[4].most_common(2))] for (s, k), v in rows])
    cc = Counter(c for w in book for c in w.get("错因") or [])
    out += ["", "## 按错因", ""]
    out += _table(["错因", "道数", "家长可以怎么做"], [[c, n, CAUSES.get(c, "")] for c, n in cc.most_common()])
    if notes:
        out += ["", "## 要看一下的", ""] + _table(["位置", "问题", "说明"], [[n[2], n[1], n[3]] for n in notes])
    nsim = sum(len(w.get("同类题") or []) for w in act)
    out += ["", "## 文件", "",
            f"- {SIM_DOCX}：给孩子做的同类练习，共 {nsim} 道，不带答案",
            f"- {GUIDE_DOCX}：给家长的讲解，先问孩子什么、怎么提示、常见误区；对照用的放在最后一节",
            f"- {BOOK_DOCX}：全部错题（家长版），按科目、知识点排",
            f"- {BOOK}：错题本数据，add、review、mark 会更新它", "", "## 怎么用", "",
            "- 先看 家长讲解.docx，用里面的问题引导孩子自己想，不要直接告诉孩子怎么做。",
            "- 每天跑 review，看今天要重做哪几道；做完用 mark 记对错。",
            f"- 对了往后排（隔 {'、'.join(str(x) for x in INTERVALS[1:MASTER_STREAK])} 天再做），连对 {MASTER_STREAK} 次算掌握；错了明天再做。",
            "- 错题统计只说明这些题哪里没掌握，不说明孩子聪不聪明；家长对孩子的注意力、读写有担心的话，建议去医院儿保科或发育行为科问医生。",
            "", disclaimer(), ""]
    return "\n".join(out)


def regen(bp: Path, d: dict, today: _dt.date, added=0, again=0, notes=()):
    import tch_docx as td
    from tch_math import Renderer
    with renderer_ctx() as tmp:
        W = td.Writer(Renderer(tmp / "公式"))
        hw.write_book_docx(W, bp.parent / BOOK_DOCX, d["错题"], today)
        hw.write_sim_docx(W, bp.parent / SIM_DOCX, d["错题"])
        hw.write_guide_docx(W, bp.parent / GUIDE_DOCX, d["错题"], today)
    (bp.parent / WEAK_MD).write_text(weak_md(d["错题"], today, added, again, notes), encoding="utf-8")


KEEP = ("科目", "年级", "知识点", "来源", "题型", "题干", "选项", "孩子的答案", "正确答案", "评分要点", "思路", "引导提问", "常见误区", "check")


def cmd_add(a) -> int:
    import tch_spec as ts
    from tch_math import Renderer
    today = today_of(a)
    src = Path(a.json).expanduser()
    raw = read_json(src, "错题文件")
    items = raw if isinstance(raw, list) else raw.get("错题") if isinstance(raw, dict) else None
    if not isinstance(items, list) or not items:
        raise UserError(f"{src.name} 里没有错题：写成 [{{…}}, {{…}}] 或 {{\"错题\": [...]}}")
    bp = book_of(a.book) if a.book else src.parent / BOOK
    finds, notes, qitems, wrongs = [], [], [], []
    for i, w in enumerate(items, 1):
        tag, cs = lint_wrong(i, w, finds, notes)
        if not isinstance(w, dict):
            continue
        w = {**w, "思路": w.get("思路") or w.get("讲解")}
        qitems.append((tag, {**w, "答案": w.get("正确答案") or w.get("评分要点") or w.get("答案")}))
        wrongs.append((tag, w, cs))
        sims = w.get("同类题") or []
        if not isinstance(sims, list):
            finds.append((ts.FAIL, "格式不对", tag, "「同类题」要是列表", "写成 [{\"题型\": …, \"题干\": …, \"答案\": …}]"))
            sims = []
        for j, s in enumerate(sims, 1):
            qitems.append((f"{tag}的同类题{j}", {**s, "答案": s.get("答案") or s.get("评分要点")} if isinstance(s, dict) else s))
        if not sims:
            notes.append((ts.WARN, "没有同类题", tag, "这道错题没配同类题", "配 1～3 道"))
        elif len(sims) > 3:
            notes.append((ts.WARN, "同类题太多", tag, f"配了 {len(sims)} 道", "1～3 道就够"))
    with renderer_ctx() as tmp:
        _, more = hw.spec_check(qitems, src.parent, Renderer(tmp / "公式"), "错题")
    finds += more
    fails = [f for f in finds if f[0] == ts.FAIL]
    notes += [f for f in more if f[0] != ts.FAIL]
    if fails:
        write_check(bp.parent / CHECK_MD, "错题", finds + [n for n in notes if n not in finds],
                    "有「✗ 必须改」的，错题本没动、同类练习也没生成；改好 错题.json 后原命令再跑一次。")
        print(f"✗ 有 {len(fails)} 处必须改（错题本没动），见 {bp.parent / CHECK_MD}")
        return 2
    d = load_book(bp)
    idx = {w.get("key"): w for w in d["错题"]}
    n = max([int(m[1]) for w in d["错题"] if (m := re.fullmatch(r"W(\d+)", str(w.get("id", ""))))] or [0])
    added = again = 0
    first = (today + _dt.timedelta(INTERVALS[0])).isoformat()
    for _tag, w, cs in wrongs:
        key = stem_key(w.get("题干"))
        sims = [_sim(s, src.parent) for s in w.get("同类题") or []]
        if key in idx:
            e = idx[key]
            e["错的次数"] = int(e.get("错的次数") or 1) + 1
            e.update({"档": 0, "连对": 0, "状态": "重做中", "下次重做": first})
            e["错因"] = list(dict.fromkeys((e.get("错因") or []) + cs))
            have = {stem_key(s.get("题干")) for s in e.get("同类题") or []}
            e["同类题"] = (e.get("同类题") or []) + [s for s in sims if stem_key(s.get("题干")) not in have]
            e.setdefault("历史", []).append({"日期": today.isoformat(), "结果": "又错了"})
            again += 1
            continue
        n += 1
        e = {"id": f"W{n:03d}", "key": key, **{k: w.get(k) for k in KEEP if w.get(k) not in (None, "", [])},
             "图": _abs_fig(w, src.parent), "错因": cs, "同类题": sims, "错的次数": 1, "加入日期": today.isoformat(),
             "档": 0, "连对": 0, "状态": "重做中", "下次重做": first, "历史": []}
        d["错题"].append(e)
        idx[key] = e
        added += 1
    save_book(bp, d)
    note_rows = [(x[0], x[1], x[2], x[3]) for x in notes]
    regen(bp, d, today, added, again, note_rows)
    (bp.parent / CHECK_MD).unlink(missing_ok=True)
    print(f"错题本：新加 {added} 道，又错 {again} 道，共 {len(d['错题'])} 道；同类题 {sum(len(x[1].get('同类题') or []) for x in wrongs)} 道过了检查。")
    if notes:
        print(f"有 {len(notes)} 处要看一下（不影响生成），见 {WEAK_MD}")
    print(f"写到 {bp.parent}/：{SIM_DOCX}（给孩子，不带答案）、{GUIDE_DOCX}、{BOOK_DOCX}、{WEAK_MD}（AI 只读 {WEAK_MD}）")
    return 0


def cmd_review(a) -> int:
    import tch_docx as td
    from tch_math import Renderer
    day = pdate(a.date, "--date") if a.date else today_of(a)
    bp = book_of(a.folder)
    if not bp.exists():
        raise UserError(f"还没有错题本（{bp}），先用 add 记错题")
    d = load_book(bp)
    act = [w for w in d["错题"] if w.get("状态") != "已掌握"]
    due = [w for w in act if (w.get("下次重做") or "9999") <= day.isoformat()]
    if not due:
        later = sorted(w["下次重做"] for w in act if w.get("下次重做"))
        print(f"{day} 没有要重做的错题。" + (f"下一次是 {later[0]}，{later.count(later[0])} 道。" if later else "全部都掌握了。"))
        return 0
    with renderer_ctx() as tmp:
        hw.write_today(td.Writer(Renderer(tmp / "公式")), bp.parent / TODAY_DOCX, bp.parent / TODAY_ANS, due, day)
    print(f"{day} 该重做 {len(due)} 道：")
    for w in due:
        late = (day - pdate(w["下次重做"], "下次重做")).days
        print(f"  {w['id']} {w.get('科目', '')}·{w.get('知识点') or '—'}" + (f"（过期 {late} 天）" if late > 0 else ""))
    print(f"给孩子做的是 {bp.parent / TODAY_DOCX}（不带答案）；家长对照用 {TODAY_ANS}。")
    print(f"做完后：mark --id {','.join(w['id'] for w in due)} --result 对（只写做对的）；做错的另跑一次 --result 错")
    return 0


def cmd_mark(a) -> int:
    day = pdate(a.date, "--date") if a.date else today_of(a)
    r = a.result.strip()
    if r in ("对", "√", "✓", "✔", "right", "ok", "1"):
        good = True
    elif r in ("错", "×", "✗", "x", "X", "wrong", "0"):
        good = False
    else:
        raise UserError("--result 写「对」或「错」")
    ids = [x.strip().upper() for x in re.split(r"[,，、\s]+", a.id) if x.strip()]
    bp = book_of(a.folder)
    if not bp.exists():
        raise UserError(f"还没有错题本（{bp}）")
    d = load_book(bp)
    by = {w["id"]: w for w in d["错题"]}
    miss = [i for i in ids if i not in by]
    if miss:
        raise UserError(f"错题本里没有 {'、'.join(miss)}（编号见 review 的输出）")
    for i in ids:
        w = by[i]
        w.setdefault("历史", []).append({"日期": day.isoformat(), "结果": "对" if good else "错"})
        if good:
            w["连对"] = int(w.get("连对") or 0) + 1
            w["档"] = min(int(w.get("档") or 0) + 1, len(INTERVALS) - 1)
            if w["连对"] >= MASTER_STREAK:
                w["状态"], w["下次重做"] = "已掌握", ""
                print(f"  {i} 连对 {w['连对']} 次，算掌握了")
                continue
            w["下次重做"] = (day + _dt.timedelta(INTERVALS[w["档"]])).isoformat()
        else:
            w.update({"连对": 0, "档": 0, "状态": "重做中", "错的次数": int(w.get("错的次数") or 1) + 1,
                      "下次重做": (day + _dt.timedelta(INTERVALS[0])).isoformat()})
        print(f"  {i} 记为{'对' if good else '错'}，下次重做 {w['下次重做']}")
    save_book(bp, d)
    regen(bp, d, day)
    print(f"已更新 {bp.parent}/{WEAK_MD}")
    return 0

# ---------------------------------------------------------------- 练习卷


def cmd_practice(a) -> int:
    import tch_docx as td
    import tch_spec as ts
    from tch_math import Renderer
    src = Path(a.json).expanduser()
    d = read_json(src, "练习文件")
    if not isinstance(d, dict) or not isinstance(d.get("题目"), list) or not d["题目"]:
        raise UserError(f"{src.name} 要写成 {{\"标题\": …, \"科目\": …, \"题目\": [...]}}，题目不能是空的")
    qs = d["题目"]
    title = str(d.get("标题") or f"{d.get('科目') or ''}练习").strip()
    out = Path(a.out).expanduser() if a.out else src.parent
    items = [(f"第{i}题", {**q, "答案": q.get("答案") or q.get("评分要点")} if isinstance(q, dict) else q) for i, q in enumerate(qs, 1)]
    opens = {qid for qid, q in items if isinstance(q, dict) and hw.is_open(q)}
    extra = []
    for qid, q in items:
        if qid in opens and any(FAN.search(str(q.get(k) or "")) or len(str(q.get(k) or "")) > 300 for k in ("答案", "解析", "思路", "评分要点")):
            extra.append((ts.FAIL, "写了范文", qid, "作文、写话类的题只写思路和评分要点（每项 300 字以内），不写范文", "删掉范文"))
    with renderer_ctx() as tmp:
        R = Renderer(tmp / "公式")
        c, finds = hw.spec_check(items, src.parent, R, title)
        finds = extra + finds
        fails = [f for f in finds if f[0] == ts.FAIL]
        if fails:
            write_check(out / CHECK_MD, title, finds, "有「✗ 必须改」的，练习卷没生成；改好 练习.json 后原命令再跑一次。")
            print(f"✗ 有 {len(fails)} 处必须改（练习卷没生成），见 {out / CHECK_MD}")
            return 2
        scores = [e.score for e in c.exercises]
        total = sum(scores) if scores and all(s is not None for s in scores) else None
        sub = "　".join(x for x in [str(d.get("年级") or ""), str(d.get("科目") or ""),
                                   f"限时 {d['时长']} 分钟" if d.get("时长") else "", f"满分 {total:g} 分" if total else ""] if x)
        out.mkdir(parents=True, exist_ok=True)
        hw.write_quiz(td.Writer(R), out / QUIZ_DOCX, out / QUIZ_ANS, c, title, sub or None, opens)
    (out / CHECK_MD).unlink(missing_ok=True)
    kinds = Counter(e.type for e in c.exercises)
    kp = Counter(str(q.get("知识点") or "没写知识点") for q in qs if isinstance(q, dict))
    notes = [f for f in finds if f[0] != ts.FAIL]
    md = [f"# {title}：练习说明", "",
          "本文件由 hw_tool.py 生成，题数、分值是脚本数的；题目过了检查：选择题选项、判断题、填空的空数、计算题复算、公式写法。", "",
          f"- 共 {len(c.exercises)} 题：" + "、".join(f"{t} {kinds[t]}" for t in ts.TYPE_ORDER if kinds[t])
          + (f"；满分 {total:g} 分" if total else ""),
          "- 按知识点：" + "、".join(f"{k} {v} 题" for k, v in kp.most_common())]
    bp = src.parent / BOOK
    if bp.exists():
        weak = Counter()
        for w in load_book(bp)["错题"]:
            if w.get("状态") != "已掌握":
                weak[w.get("知识点") or "没写知识点"] += int(w.get("错的次数") or 1)
        miss = [k for k, _ in weak.most_common() if k not in kp and k != "没写知识点"]
        if miss:
            md.append("- 错题本里重做中、这份练习没覆盖的知识点：" + "、".join(miss[:5]))
    if notes:
        md += ["", "## 要看一下的", ""] + _table(["位置", "级别", "问题", "说明", "怎么改"], [[f[2], f[0], f[1], f[3], f[4]] for f in notes])
    md += ["", "## 文件", "", f"- {QUIZ_DOCX}：给孩子做的，不带答案，计算、简答题留了空行",
           f"- {QUIZ_ANS}：家长对照用，带解析；孩子做完再对", "", disclaimer(), ""]
    (out / QUIZ_MD).write_text("\n".join(md), encoding="utf-8")
    print(f"练习卷：{len(c.exercises)} 题" + (f"，满分 {total:g} 分" if total else "") + (f"；{len(notes)} 处要看一下" if notes else "")
          + f"。写到 {out}/：{QUIZ_DOCX}（给孩子）、{QUIZ_ANS}、{QUIZ_MD}（AI 只读 {QUIZ_MD}）")
    return 0

# ---------------------------------------------------------------- doctor、入口


def cmd_doctor(_a) -> int:
    import platform
    import urllib.error
    import urllib.request
    import zy_qread as qr
    import zy_spend
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, why in (("openpyxl", "成绩表"), ("docx", "错题本、练习 Word"), ("matplotlib", "公式转图片"),
                     ("pypdfium2", "读 PDF 里的文字"), ("PIL", "照片转正、压缩")):
        try:
            m = __import__(mod)
            print(f"  ✓ {mod} {getattr(m, '__version__', '')}（{why}）")
        except ImportError:
            ok = False
            print(f"  ✗ 缺 {mod}（{why}）：重新运行一次 <运行> 会自动安装 requirements.txt 里的包")
    key = zy_spend.resolve_key()
    if not key:
        print("  ⚠ 没找到模型服务的密钥：错题本、练习卷、试卷分析照常用，照片和扫描件识别不了（设置环境变量 ZHIYAN_API_KEY）")
    else:
        print(f"  ✓ 找到密钥（来自 {zy_spend.KEY_FROM}）")
        req = urllib.request.Request(zy_spend.BASE_URL + "/models",
                                     headers={"Authorization": f"Bearer {key}", "User-Agent": zy_spend.UA})
        try:
            with urllib.request.urlopen(req, timeout=20) as resp:
                ids = {m.get("id") for m in (json.loads(resp.read().decode("utf-8")).get("data") or [])}
            print(f"  ✓ 可以用识别模型 {qr.MODEL}" if qr.MODEL in ids else f"  ✗ 这个密钥用不了识别模型 {qr.MODEL}，照片和扫描件识别不了")
        except urllib.error.HTTPError as e:
            print("  ✗ 密钥无效（401）" if e.code == 401 else f"  ⚠ 查模型时服务返回 HTTP {e.code}，识别时再看")
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠ 连不上模型服务（{type(e).__name__}），请检查网络")
        print("  检查密钥只查询可用模型，不扣费。")
    print("全部就绪" if ok else "有缺的，见上面的 ✗")
    return 0 if ok else 1


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="错题与试卷分析", formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("new", help="建文件夹")
    p.add_argument("name")
    p.add_argument("--grade")
    p.add_argument("--class", dest="cls", action="store_true", help="老师用：建成绩表模板")
    p.add_argument("--dir", default=".")
    p = sub.add_parser("read", help="读错题文件，打码后写 错题素材.md")
    p.add_argument("paths", nargs="+")
    p.add_argument("--out", default="错题分析")
    p.add_argument("--names", help="要换成代号的名字，逗号分隔（孩子的名字）")
    p.add_argument("--confirm", action="store_true", help="识别费用超过 ¥10 或余额不够时，用户同意后加这个")
    p.add_argument("--no-ocr", action="store_true", help="照片和扫描页不识别")
    p = sub.add_parser("add", help="记进错题本，出同类练习")
    p.add_argument("json")
    p.add_argument("--book", help="错题本（默认和 错题.json 在同一个文件夹）")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("review", help="今天该重做的错题")
    p.add_argument("folder", nargs="?", default=".")
    p.add_argument("--date")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("mark", help="记下重做结果")
    p.add_argument("folder", nargs="?", default=".")
    p.add_argument("--id", required=True)
    p.add_argument("--result", required=True, help="对 或 错")
    p.add_argument("--date")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("practice", help="练习.json → 练习卷和家长版")
    p.add_argument("json")
    p.add_argument("--out")
    p = sub.add_parser("class", help="老师用：成绩表 → 试卷分析")
    p.add_argument("xlsx")
    p.add_argument("--out")
    p.add_argument("--pass", dest="pass_", type=float, default=60, help="及格线，占满分的百分比（默认 60）")
    p.add_argument("--good", type=float, default=85, help="优秀线，占满分的百分比（默认 85）")
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    try:
        if a.cmd == "class":
            import hw_class
            return hw_class.run(a)
        return {"new": cmd_new, "read": cmd_read, "add": cmd_add, "review": cmd_review, "mark": cmd_mark,
                "practice": cmd_practice, "doctor": cmd_doctor}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
