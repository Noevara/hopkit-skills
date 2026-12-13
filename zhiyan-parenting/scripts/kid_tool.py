"""育儿记录与活动（0～6 岁）：成长记录、身高体重对照国家标准、疫苗和儿保体检日期、亲子活动和绘本、入园入学年份、成长手册。

  new 小名 --birth 2024-03-15 --sex 女 [--weeks 34+3] [--dir .]   建 育儿记录/小名/孩子.json（只存小名、生日、性别、出生孕周）
  log 育儿记录/小名 [--date 2026-11-01] [--height 75.2] [--weight 9.6] [--head 45] [--first 会走了] [--note …]
        记一条；同一天的合并。也可以 --from 记录.json 一次记多条，--remove 2026-11-01 删一天
  growth 育儿记录/小名        成长曲线.xlsx、成长曲线.png、成长说明.md（对照 WS/T 423—2022）
  schedule 育儿记录/小名 [--je 减毒|灭活] [--hepa 减毒|灭活] [--done HepB-1,BCG-1] [--done-until 2025-03-01 [--only 疫苗|体检]] [--undo 代号]
        接种和体检.xlsx、接种和体检.ics（手机日历，提前一天提醒）、接种和体检.md
  plan 育儿记录/小名 [--days 7] [--minutes 20] [--likes 恐龙,车] [--start 日期] [--seed N] [--book 书名,书名]
        活动安排.docx、绘本清单.xlsx、活动说明.md
  books 3岁 [--likes 恐龙] [--n 8] [--seed N] [--out 文件夹]   只要书单、不用建文件夹：绘本清单.md、绘本清单.xlsx
  school 育儿记录/小名 [--cutoff 08-31]   入园入学.md、入园入学.ics
  album 育儿记录/小名 照片文件夹 [照片…] [--per-month 4] [--file-time]
        成长手册.docx（照片去掉 EXIF 和位置）、成长手册.md、手册文字.json（家长的话）
  doctor                    查依赖（不扣费）
退出码 0 完成，2 有要用户决定或改的，1 出错。数字和日期都是脚本算的；AI 只读 .md，写完的文字用 zy_life.py check --domain kids 核对。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import os
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import kid_core as kc  # noqa: E402

UserError = kc.UserError
ROOT = "育儿记录"
KID_JSON, REC_JSON = "孩子.json", "成长记录.json"
GROWTH_MD, GROWTH_XLSX, GROWTH_PNG = "成长说明.md", "成长曲线.xlsx", "成长曲线.png"
SCHED_MD, SCHED_XLSX, SCHED_ICS = "接种和体检.md", "接种和体检.xlsx", "接种和体检.ics"
PLAN_MD, PLAN_DOCX, BOOKS_XLSX, BOOKS_MD = "活动说明.md", "活动安排.docx", "绘本清单.xlsx", "绘本清单.md"
SCHOOL_MD, SCHOOL_ICS = "入园入学.md", "入园入学.ics"
ALBUM_DOCX, ALBUM_MD, ALBUM_TEXT = "成长手册.docx", "成长手册.md", "手册文字.json"


def disclaimer() -> str:
    import zy_life
    return zy_life.disclaimer("kids")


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
    if t and os.environ.get("ZY_KID_TEST") != "1":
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


def write_json(p: Path, data) -> None:
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")


def _table(head, rows) -> list[str]:
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    out += ["| " + " | ".join(str(x).replace("|", "／").replace("\n", " ") for x in r) + " |" for r in rows]
    return out


def wd(d: _dt.date) -> str:
    return f"周{kc.WEEK[d.weekday()]}"


def kid_dir(s: str) -> Path:
    p = Path(s).expanduser()
    if p.is_file() and p.name == KID_JSON:
        p = p.parent
    if not (p / KID_JSON).is_file():
        if (p / ROOT).is_dir():
            kids = [d.name for d in (p / ROOT).iterdir() if (d / KID_JSON).is_file()]
            if kids:
                raise UserError(f"{p} 下面没有 {KID_JSON}；要写到孩子的文件夹，例如 {ROOT}/{kids[0]}")
        raise UserError(f"找不到 {p / KID_JSON}：先用 new 建孩子的文件夹")
    return p


def load_kid(folder: Path) -> tuple[kc.Kid, dict]:
    d = read_json(folder / KID_JSON, KID_JSON)
    try:
        birth = _dt.date.fromisoformat(d["birth"])
        sex = d["sex"]
    except (KeyError, ValueError):
        raise UserError(f"{KID_JSON} 里的生日、性别不对，用 new 重新建") from None
    if sex not in ("男", "女"):
        raise UserError(f"{KID_JSON} 里的性别要写「男」或「女」")
    return kc.Kid(d.get("name") or folder.name, birth, sex, kc.parse_weeks(d.get("weeks"))), d


def load_records(folder: Path) -> list[dict]:
    p = folder / REC_JSON
    if not p.exists():
        return []
    d = read_json(p, REC_JSON)
    recs = d.get("records") if isinstance(d, dict) else d
    return sorted(recs or [], key=lambda r: r["date"])


def save_records(folder: Path, recs: list[dict]) -> None:
    write_json(folder / REC_JSON, {"note": "成长记录：身长（2 岁前躺着量）或身高（2 岁起站着量）单位厘米，体重千克，头围厘米。用 kid_tool.py log 记。",
                                   "records": sorted(recs, key=lambda r: r["date"])})

# ---------------------------------------------------------------- new、log


def _sex(s: str) -> str:
    s = (s or "").strip().lower()
    if s in ("男", "男孩", "男宝", "儿子", "boy", "m", "male"):
        return "男"
    if s in ("女", "女孩", "女宝", "女儿", "girl", "f", "female"):
        return "女"
    raise UserError(f"--sex「{s}」看不懂，写「男」或「女」（生长标准分男女）")


def cmd_new(a) -> int:
    name = a.name.strip()
    if not name or re.search(r"[\\/:*?\"<>|]", name) or len(name) > 12:
        raise UserError("小名要短，不能有 \\ / : * ? \" < > | 这些字符")
    today = today_of(a)
    birth = pdate(a.birth, "--birth")
    if birth > today:
        raise UserError(f"生日 {birth} 在今天以后：还没出生的先不建，出生后再来")
    m, _ = kc.age_ymd(birth, today)
    if m >= 84:
        raise UserError(f"孩子已经 {kc.age_text(birth, today)}：这里只管 0～6 岁（到上小学）。上学以后的学习可以用「错题与试卷分析」")
    kc.parse_weeks(a.weeks)
    folder = Path(a.dir).expanduser() / ROOT / name
    p = folder / KID_JSON
    data = read_json(p, KID_JSON) if p.exists() else {}
    old = dict(data)
    data.update({"name": name, "birth": birth.isoformat(), "sex": _sex(a.sex)})
    if a.weeks:
        data["weeks"] = str(a.weeks).strip()
    data.setdefault("note", "只存小名、生日、性别和出生孕周，不写真名、身份证号、医院。")
    write_json(p, data)
    if old:
        ch = [f"{k}：{old.get(k)} → {data.get(k)}" for k in ("birth", "sex", "weeks") if old.get(k) != data.get(k)]
        print(f"已更新 {p}" + ("（" + "；".join(ch) + "）" if ch else "（没有变化）"))
    else:
        print(f"建好了 {p}")
    kid = kc.Kid(name, birth, data["sex"], kc.parse_weeks(data.get("weeks")))
    extra = ""
    if kid.preterm:
        extra = f"；出生孕周 {data['weeks']}，2 岁前身高体重按矫正月龄对照"
    print(f"{name}：{birth} 出生，{data['sex']}孩，今天 {kc.age_text(birth, today)}{extra}")
    return 0


_UNIT = {"weight": {"kg": 1, "公斤": 1, "千克": 1, "斤": 0.5, "g": 0.001, "克": 0.001},
         "height": {"cm": 1, "厘米": 1, "公分": 1, "m": 100, "米": 100, "mm": 0.1, "毫米": 0.1},
         "head": {"cm": 1, "厘米": 1, "公分": 1, "mm": 0.1, "毫米": 0.1}}
_RANGE = {"weight": (0.5, 50, "体重", "千克"), "height": (30, 150, "身长/身高", "厘米"), "head": (20, 60, "头围", "厘米")}


def parse_measure(v, key: str) -> float | None:
    if v in (None, ""):
        return None
    m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*([a-zA-Z一-鿿]*)\s*", str(v))
    lo, hi, name, unit = _RANGE[key]
    if not m:
        raise UserError(f"{name}「{v}」看不懂，写数字，单位{unit}")
    x = float(m[1])
    u = m[2].lower()
    if u:
        if u not in _UNIT[key]:
            raise UserError(f"{name}的单位「{m[2]}」不认识，写{unit}")
        x *= _UNIT[key][u]
    if not lo <= x <= hi:
        hint = "（是不是写成了克？）" if key == "weight" and x > hi else "（是不是写成了米？）" if key != "weight" and x < lo else ""
        raise UserError(f"{name} {x:g} {unit}不在 {lo}～{hi} 之间{hint}，请核对数字和单位")
    return round(x, 2)


def _merge(recs: list[dict], new: dict) -> tuple[dict, bool]:
    for r in recs:
        if r["date"] == new["date"]:
            for k in ("height", "weight", "head", "note"):
                if new.get(k) not in (None, ""):
                    r[k] = new[k]
            for f in new.get("firsts") or []:
                r.setdefault("firsts", [])
                if f not in r["firsts"]:
                    r["firsts"].append(f)
            return r, True
    rec = {k: v for k, v in new.items() if v not in (None, "", [])}
    recs.append(rec)
    return rec, False


def _check_sane(kid: kc.Kid, rec: dict) -> list[str]:
    out = []
    d = _dt.date.fromisoformat(rec["date"])
    m, _ = kid.growth_age(d)
    if m is None:
        return out
    for key, name in (("weight", "体重"), ("height", "身长/身高"), ("head", "头围")):
        if not rec.get(key) or (key == "head" and m > 36) or m > 81:
            continue
        ls = kc.ref_at(key, kid.sex, m)
        if ls and (rec[key] < ls[0] * 0.7 or rec[key] > ls[-1] * 1.4):
            out.append(f"⚠ {d} 的{name} {rec[key]:g} 和这个月龄的标准线差得很远：请核对数字和单位（体重是千克不是斤，身长是厘米）")
    return out


def cmd_log(a) -> int:
    folder = kid_dir(a.folder)
    kid, _ = load_kid(folder)
    today = today_of(a)
    recs = load_records(folder)
    if a.remove:
        d = pdate(a.remove, "--remove").isoformat()
        n = len(recs)
        recs = [r for r in recs if r["date"] != d]
        if len(recs) == n:
            raise UserError(f"没有 {d} 这一天的记录")
        save_records(folder, recs)
        print(f"删掉了 {d} 的记录，还有 {len(recs)} 条")
        return 0
    items = []
    if a.from_:
        src = read_json(a.from_, "记录文件")
        src = src.get("records") if isinstance(src, dict) else src
        if not isinstance(src, list):
            raise UserError("记录文件要是一个列表：[{\"date\": \"2025-03-15\", \"height\": 75.2, \"weight\": 9.6}, …]")
        items = src
    else:
        items = [{"date": a.date or today.isoformat(), "height": a.height, "weight": a.weight, "head": a.head,
                  "firsts": a.first or [], "note": a.note}]
    warns, done = [], []
    for i, it in enumerate(items, 1):
        where = f"第 {i} 条" if a.from_ else ""
        if not isinstance(it, dict):
            raise UserError(f"{where}不是 {{…}} 格式")
        d = pdate(it.get("date"), f"{where}日期")
        if d < kid.birth:
            raise UserError(f"{where}日期 {d} 在出生（{kid.birth}）以前")
        if d > today:
            raise UserError(f"{where}日期 {d} 在今天以后")
        firsts = it.get("firsts") or it.get("first") or []
        if isinstance(firsts, str):
            firsts = [x for x in re.split(r"[、,，;；]", firsts) if x.strip()]
        new = {"date": d.isoformat(), "height": parse_measure(it.get("height", it.get("length")), "height"),
               "weight": parse_measure(it.get("weight"), "weight"), "head": parse_measure(it.get("head"), "head"),
               "firsts": [f.strip() for f in firsts if f.strip()], "note": (it.get("note") or "").strip()}
        if not any(new[k] for k in ("height", "weight", "head", "firsts", "note")):
            raise UserError(f"{where}什么都没记：至少写身长/身高、体重、头围、第一次、备注里的一项")
        rec, merged = _merge(recs, new)
        warns += _check_sane(kid, rec)
        m, _ = kc.age_ymd(kid.birth, d)
        parts = [f"{'身长' if m < 24 else '身高'} {rec['height']:g} cm" if rec.get("height") else "",
                 f"体重 {rec['weight']:g} kg" if rec.get("weight") else "", f"头围 {rec['head']:g} cm" if rec.get("head") else "",
                 ("第一次：" + "、".join(rec["firsts"])) if rec.get("firsts") else ""]
        done.append(f"{d}（{kc.age_text(kid.birth, d)}）{'合并到已有的这一天' if merged else '新记一条'}：" + "，".join(x for x in parts if x))
    save_records(folder, recs)
    for x in done[-20:]:
        print(x)
    if len(done) > 20:
        print(f"…… 共 {len(done)} 条")
    for w in warns:
        print(w)
    print(f"成长记录.json 里现在有 {len(recs)} 天的记录。")
    return 2 if warns else 0

# ---------------------------------------------------------------- growth


def _age_cell(kid: kc.Kid, p: kc.Point) -> str:
    s = kc.age_text(kid.birth, p.date)
    if p.corrected and p.months is not None:
        s += f"（矫正 {p.months:.1f} 月）"
    return s


def cmd_growth(a) -> int:
    folder = kid_dir(a.folder)
    kid, _ = load_kid(folder)
    recs = load_records(folder)
    if not any(r.get(k) for r in recs for k in ("height", "weight", "head")):
        raise UserError("还没有身长/身高、体重或头围的记录：先用 log 记（可以把母子健康手册上的历次测量都记上）")
    ev = kc.evaluate(kid, recs)
    std = kc.asset("growth_std.json")
    L = [f"# {kid.name}的身高体重对照", ""]
    L.append(f"- 出生：{kid.birth}，{kid.sex}孩；最近一次测量 {recs[-1]['date']}。")
    if kid.preterm:
        L.append(f"- 出生孕周 {_weeks_text(kid.ga_days)}：2 岁以前按矫正月龄（实际月龄减去早出生的那几周）对照，2 岁起按实际月龄。")
    L.append(f"- 对照的标准：{std['source']}，用的是百分位数值表（P3、P10、P25、P50、P75、P90、P97 七条线）。")
    L.append("- 怎么看：百分位线是标准里同性别、同月龄的参考线。单看一次落在哪里说明不了什么，主要看孩子自己的曲线是不是大致顺着线走。")
    L.append("")
    flags = [(k, p) for k, _, _ in kc.METRICS for p in ev[k] if p.flags]
    L += ["## 需要留意的", ""]
    if flags:
        for k, p in sorted(flags, key=lambda kp: kp[1].date):
            unit = dict((k_, u) for k_, _, u in kc.METRICS)[k]
            what = f"{kc.height_name(p.months)}别体重（{kc.height_name(p.months)} {p.x:g} cm 时体重 {p.value:g} kg）" if k == "wfh" else f"{_mname(k, p)} {p.value:g} {unit}"
            L.append(f"- {p.date}（{_age_cell(kid, p)}）{what}：{'；'.join(p.flags)}。")
        L += ["", f"**{kc.ASK_DOCTOR}**（{GROWTH_PNG} 或 {GROWTH_XLSX}），请医生结合孩子的情况看。家里量的和医院量的可能有出入，下次儿保时也请医生再量一次。"]
    else:
        L.append("这几次测量没有落在 P3 线以下、P97 线以上，相邻两次之间也没有跨过两条及以上的百分位线。")
    L.append("")
    for key, name, unit in kc.METRICS:
        pts = ev[key]
        if not pts:
            continue
        title = {"wfh": "身长/身高别体重（按身长或身高看体重）", "bmi": "BMI（体重 ÷ 身高²）"}.get(key, name)
        L += [f"## {title}", ""]
        rows, last = [], None
        for p in pts:
            if p.band is None:
                fall, cmp_ = p.note, "—"
            else:
                fall = kc.BANDS[p.band]
                if last is None:
                    cmp_ = "—"
                else:
                    c = kc.crossed(last.band, p.band)
                    cmp_ = "还在同一区间" if not c else f"跨过 {'、'.join(c)}" + ("（⚠）" if len(c) >= 2 else "")
                    if key == "wfh" and (last.months < 24) != (p.months < 24):
                        cmp_ = "2 岁前后用的表不同，不比"
                last = p
            extra = f"{p.x:g} cm 时" if key == "wfh" and p.x else ""
            rows.append([p.date, _age_cell(kid, p), (extra + " " if extra else "") + f"{p.value:g}", fall + (" ⚠" if p.flags else ""), cmp_])
        col = dict.fromkeys(_mname(key, p) for p in pts)
        L += _table(["日期", "年龄", f"{'/'.join(col)}（{unit}）", "落在", "和上次比"], rows) + [""]
    L += ["## 说明", "",
          "- 2 岁以前量的是躺着的身长，2 岁起站着量身高。站着量会比躺着少一点，标准表也是分开的，所以曲线在 24 月龄处断开。",
          "- 身长、身高、体重最好在同一个地方、用同样的方法量：家里量的和医院量的差 1 厘米、几百克都常见。",
          f"- 图：{GROWTH_PNG}（打开就能看），{GROWTH_XLSX}（Excel 里每个指标一页，有表和图）。图上绿线是 P50，红线是 P3 和 P97，蓝点是孩子，橙色圈是上面「需要留意的」。",
          "", disclaimer()]
    (folder / GROWTH_MD).write_text("\n".join(L) + "\n", encoding="utf-8")
    import kid_media as km
    drawn = km.growth_png(kid, ev, folder / GROWTH_PNG)
    _growth_xlsx(kid, recs, ev, folder / GROWTH_XLSX, std)
    n = sum(1 for k, _, _ in kc.METRICS for p in ev[k] if p.band is not None)
    print(f"对照了 {len(recs)} 天的记录（{n} 个数）：" + (f"{len(flags)} 处要留意（{kc.ASK_DOCTOR}）" if flags else "没有要留意的"))
    print(f"写到 {folder}/：{GROWTH_MD}（AI 只读这个）、{GROWTH_PNG}（{'、'.join(drawn) or '没有可画的'}）、{GROWTH_XLSX}")
    return 0


def _weeks_text(ga: int) -> str:
    w, d = divmod(ga, 7)
    return f"{w} 周" + (f" {d} 天" if d else "")


def _mname(key: str, p: kc.Point) -> str:
    if key == "height":
        return kc.height_name(p.months if p.months is not None else 0)
    if key == "wfh":
        return "体重"
    return dict((k, n) for k, n, _ in kc.METRICS)[key]


def _growth_xlsx(kid, recs, ev, out: Path, std) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    import kid_media as km
    wb = Workbook()
    ws = wb.active
    ws.title = "测量记录"
    head = ["日期", "年龄", "对照月龄", "身长/身高（cm）", "落在", "体重（kg）", "落在", "头围（cm）", "落在", "身长/身高别体重", "BMI", "落在", "第一次", "备注"]
    ws.append(head)
    idx = {k: {p.date.isoformat(): p for p in ev[k]} for k, _, _ in kc.METRICS}

    def b(k, d):
        p = idx[k].get(d)
        if not p:
            return ""
        return (kc.BANDS[p.band] + (" ⚠" if p.flags else "")) if p.band is not None else p.note
    for r in recs:
        d = r["date"]
        m, corr = kid.growth_age(_dt.date.fromisoformat(d))
        bmi = idx["bmi"].get(d)
        ws.append([d, kc.age_text(kid.birth, _dt.date.fromisoformat(d)), "" if m is None else round(m, 1) if not corr else f"{m:.1f}（矫正）",
                   r.get("height"), b("height", d), r.get("weight"), b("weight", d), r.get("head"), b("head", d), b("wfh", d),
                   bmi.value if bmi else None, b("bmi", d), "、".join(r.get("firsts") or []), r.get("note") or ""])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True)
    for col, w in zip("ABCDEFGHIJKLMN", (12, 14, 12, 10, 14, 10, 14, 10, 14, 14, 8, 14, 20, 20)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B2"
    km.growth_xlsx_charts(wb, kid, ev)
    s = wb.create_sheet("出处")
    for row in (["标准", std["source"]], ["原文", std["url"]], ["核对日期", std["checked"]],
                ["说明", "百分位线是标准里同性别、同月龄的参考线；在 P3 线以下、P97 线以上，或者相邻两次跨过两条线的，下次儿保时带上这张表问医生。"],
                ["", disclaimer()]):
        s.append(row)
    s.column_dimensions["A"].width = 10
    s.column_dimensions["B"].width = 100
    wb.save(out)

# ---------------------------------------------------------------- schedule


def _sched_state(data: dict) -> dict:
    st = data.setdefault("接种体检", {})
    st.setdefault("done", [])
    return st


def _opt(s: str | None, what: str) -> str | None:
    if not s:
        return None
    if s in ("减毒", "减毒活疫苗", "活疫苗"):
        return "减毒"
    if s in ("灭活", "灭活疫苗"):
        return "灭活"
    raise UserError(f"{what}「{s}」看不懂，写「减毒」或「灭活」")


def _codes(s: str) -> list[str]:
    allc = kc.all_codes()
    low = {c.lower(): c for c in allc}
    out = []
    for c in re.split(r"[,，、\s]+", s or ""):
        if not c:
            continue
        if c.lower() not in low:
            raise UserError(f"代号「{c}」不认识。代号在 {SCHED_MD} 表格的最后一列，例如 HepB-1、DTaP-2、3月、12月")
        out.append(low[c.lower()])
    return out


def cmd_schedule(a) -> int:
    folder = kid_dir(a.folder)
    kid, data = load_kid(folder)
    today = today_of(a)
    st = _sched_state(data)
    for key, v in (("je", a.je), ("hepa", a.hepa)):
        o = _opt(v, "--" + key)
        if o:
            st[key] = o
    opts = {k: st.get(k) for k in ("je", "hepa")}
    done = set(st["done"])
    changed = []
    if a.done:
        for c in _codes(a.done):
            if c not in done:
                done.add(c)
                changed.append(c)
    if a.only and not a.done_until:
        raise UserError("--only 要和 --done-until 一起用")
    if a.done_until:
        until = pdate(a.done_until, "--done-until")
        upto = [it for it in kc.schedule(kid, opts, {}, today) if it.date <= until and (not a.only or it.kind == a.only)]
        for it in upto:
            if it.code not in done and not it.option:
                done.add(it.code)
                changed.append(it.code)
        skipped = [it for it in upto if it.option and it.code not in done]
        if skipped:
            print("⚠ 乙脑、甲肝有减毒和灭活两种，打的是哪种要先说清楚：加 --je 减毒（或灭活）、--hepa 减毒（或灭活）再记；这几剂先没记："
                  + "、".join(sorted({i.code for i in skipped})))
    if a.undo:
        for c in _codes(a.undo):
            if c in done:
                done.discard(c)
                changed.append("取消 " + c)
    st["done"] = sorted(done)
    for key, o in kc.infer_opts(opts, done).items():
        if o and not st.get(key):
            st[key] = o
            print(f"{kc.OPT_LABEL[key]}记的是{o}疫苗，以后只列{o}的。")
    opts = {k: st.get(k) for k in ("je", "hepa")}
    write_json(folder / KID_JSON, data)
    items = kc.schedule(kid, opts, done, today)
    vac = [i for i in items if i.kind == "疫苗"]
    chk = [i for i in items if i.kind == "体检"]
    late = [i for i in items if i.status.startswith("已过时间")]
    nxt = [i for i in items if i.date >= today and i.code not in done][:6]
    v, c = kc.asset("vaccines.json"), kc.asset("checkups.json")

    def row(i):
        return [i.date, wd(i.date), kc.age_text(kid.birth, i.date), i.name, i.detail + (f"（{i.option}）" if i.option else ""), i.status, i.code]
    L = [f"# {kid.name}的疫苗和儿保体检日期", "",
         f"- 出生 {kid.birth}，今天 {today}（{kc.age_text(kid.birth, today)}）。",
         "- 日期是到这个月龄的那天：疫苗是最早可以打这一剂的日子，体检是到这个月龄的日子。具体哪天去，以接种门诊、社区卫生服务中心的通知为准。",
         "- 日期按实际出生日期算" + ("；早产的孩子什么时候打，以接种门诊的通知为准" if kid.preterm else "") + "。那个月没有生日这一天的（例如 1 月 31 日出生），顺延到下个月 1 日。",
         f"- 疫苗出处：{v['source']}（核对日期 {v['checked']}）。",
         f"- 体检出处：{c['source']}（核对日期 {c['checked']}）。", ""]
    L += ["## 接下来的", ""]
    L += [f"- {i.date}（{wd(i.date)}，{kc.age_text(kid.birth, i.date)}）{i.kind}：{i.name}，{i.detail}" + (f"。{i.option}" if i.option else "") for i in nxt] or ["- 表上的都过了。"]
    L.append("")
    if late:
        L += ["## 过了时间还没记的", "",
              "下面这些日期已经过了，但还没记成已打、已查。已经打过、查过的，告诉我，我记上；还没打的，**请问接种门诊怎么补**（体检问社区卫生服务中心）。", ""]
        seen = set()
        for i in late:
            k = kc.opt_key(i.code) if i.option else None
            if k is None:
                L.append(f"- {i.date} {i.name}（{i.detail}，代号 {i.code}）")
            elif k not in seen:
                seen.add(k)
                L.append(f"- {i.date} 起的{kc.OPT_LABEL[k]}疫苗：有减毒和灭活两种，还不知道打的是哪种。打过的看预防接种证上是哪种，告诉我再记；没打的请问接种门诊怎么补。")
        L.append("")
    L += ["## 疫苗（国家免疫规划，免费）", ""] + _table(["日期", "星期", "年龄", "疫苗", "剂次", "状态", "代号"], [row(i) for i in vac]) + [""]
    L += ["## 儿保体检", ""] + _table(["日期", "星期", "年龄", "名称", "查什么", "状态", "代号"], [row(i) for i in chk]) + [""]
    L += ["## 说明", "",
          "- 只列国家免疫规划内的免费疫苗。自费疫苗打不打、什么时候打，问接种门诊。",
          f"- 手机日历：{SCHED_ICS} 里是今天以后还没打、没查的，每项提前一天上午 9 点提醒。",
          "- 打过、查过的告诉我，用代号记上（表格最后一列）。",
          "", disclaimer()]
    (folder / SCHED_MD).write_text("\n".join(L) + "\n", encoding="utf-8")
    _sched_xlsx(folder / SCHED_XLSX, kid, vac, chk, v, c)
    n_ev = _sched_ics(folder / SCHED_ICS, kid, [i for i in items if i.date >= today and i.code not in done], today)
    if changed:
        print("记上了：" + "、".join(changed))
    print(f"疫苗 {len(vac)} 剂、体检 {len(chk)} 次；已记 {len(done)} 项，" + (f"{len(late)} 项过了时间还没记（请问接种门诊怎么补）；" if late else "")
          + (f"下一项：{nxt[0].date} {nxt[0].name}" if nxt else "表上的都过了"))
    print(f"写到 {folder}/：{SCHED_MD}（AI 只读这个）、{SCHED_XLSX}、{SCHED_ICS}（{n_ev} 个提醒）")
    return 0


def _sched_xlsx(out: Path, kid, vac, chk, v, c) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    for title, items, head in (("疫苗", vac, ["日期", "星期", "年龄", "疫苗", "剂次和预防的病", "什么时候打", "状态", "代号"]),
                               ("儿保体检", chk, ["日期", "星期", "年龄", "名称", "查什么", "什么时候", "状态", "代号"])):
        ws = wb.active if title == "疫苗" else wb.create_sheet(title)
        ws.title = title
        ws.append(head)
        for cell in ws[1]:
            cell.font = Font(bold=True)
        for i in items:
            ws.append([i.date, wd(i.date), kc.age_text(kid.birth, i.date), i.name, i.detail + (f"（{i.option}）" if i.option else ""), i.when, i.status, i.code])
            ws.cell(row=ws.max_row, column=1).number_format = "yyyy-mm-dd"
            if i.status.startswith("已过时间"):
                for cell in ws[ws.max_row]:
                    cell.fill = PatternFill("solid", fgColor="FFF2CC")
        for col, w in zip("ABCDEFGH", (12, 6, 12, 22, 44, 28, 34, 10)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
    s = wb.create_sheet("出处")
    for row in (["疫苗", v["source"]], ["", v["url"]], ["", v["note"]], ["体检", c["source"]], ["", c["url"]], ["", c["note"]],
                ["核对日期", v["checked"]], ["", "只列国家免疫规划内的免费疫苗。自费疫苗打不打、什么时候打，问接种门诊。"], ["", disclaimer()]):
        s.append(row)
    s.column_dimensions["A"].width = 10
    s.column_dimensions["B"].width = 110
    wb.save(out)


def _esc(s: str) -> str:
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def _fold(line: str) -> str:
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, limit = [], b"", 75
    for ch in line:
        e = ch.encode("utf-8")
        if len(cur) + len(e) > limit:
            out.append(cur.decode("utf-8"))
            cur, limit = b"", 74
        cur += e
    out.append(cur.decode("utf-8"))
    return "\r\n ".join(out)


def write_ics(path: Path, cal: str, events: list[tuple[_dt.date, str, str]], today: _dt.date) -> int:
    """全天事件，提前一天上午 9 点提醒。events: [(日期, 标题, 说明)]"""
    import hashlib
    L = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//kid-tool//CN", "CALSCALE:GREGORIAN", "METHOD:PUBLISH", f"X-WR-CALNAME:{_esc(cal)}"]
    stamp = today.strftime("%Y%m%dT000000Z")
    for d, title, desc in events:
        uid = hashlib.md5(f"{cal}|{d}|{title}".encode()).hexdigest()[:16]
        L += ["BEGIN:VEVENT", f"UID:{uid}@kid-tool", f"DTSTAMP:{stamp}", f"DTSTART;VALUE=DATE:{d:%Y%m%d}",
              f"DTEND;VALUE=DATE:{d + _dt.timedelta(1):%Y%m%d}", f"SUMMARY:{_esc(title)}", f"DESCRIPTION:{_esc(desc)}",
              "BEGIN:VALARM", "ACTION:DISPLAY", f"DESCRIPTION:{_esc('明天：' + title)}", "TRIGGER:-PT15H", "END:VALARM", "END:VEVENT"]
    L.append("END:VCALENDAR")
    path.write_bytes(("\r\n".join(_fold(x) for x in L) + "\r\n").encode("utf-8"))
    return len(events)


def _sched_ics(path: Path, kid, items, today) -> int:
    ev = []
    by_day: dict[_dt.date, list] = {}
    for i in items:
        if i.kind == "疫苗":
            by_day.setdefault(i.date, []).append(i)
        else:
            ev.append((i.date, f"{kid.name}儿保：{i.name}", f"{i.when}。查：{i.detail}。具体哪天去以社区卫生服务中心的预约为准。"))
    for d, its in by_day.items():
        names = "、".join(f"{i.name}（{i.detail.split('，')[0]}）" for i in its)
        opt = next((i.option for i in its if i.option), "")
        ev.append((d, f"{kid.name}可以打疫苗了：{names}", f"到这个月龄的日子。{opt + '。' if opt else ''}带上预防接种证，具体哪天去以接种门诊的通知为准。"))
    ev.sort()
    return write_ics(path, f"{kid.name}疫苗和体检", ev, today)

# ---------------------------------------------------------------- plan


def cmd_plan(a) -> int:
    folder = kid_dir(a.folder)
    kid, _ = load_kid(folder)
    today = today_of(a)
    start = pdate(a.start, "--start") if a.start else today
    if not 1 <= a.days <= 31:
        raise UserError("--days 写 1～31 天")
    if not 5 <= a.minutes <= 120:
        raise UserError("--minutes 写每天 5～120 分钟")
    real, _ = kc.age_ymd(kid.birth, start)
    if real >= 84:
        raise UserError(f"孩子已经 {kc.age_text(kid.birth, start)}，活动库只到 7 岁")
    months = kid.activity_months(start)
    likes = [x.strip() for x in re.split(r"[,，、;；\s]+", a.likes or "") if x.strip()]
    seed = a.seed if a.seed is not None else kc.seed_of(kid.name, start)
    days = kc.plan_days(months, real, start, a.days, a.minutes, likes, seed)
    n_books = max(1, min(a.days, 10))
    books = kc.pick_books(months, likes, n_books, seed)
    own = [x.strip().strip("《》") for x in re.split(r"[,，、;；]+", a.book or "") if x.strip()]
    lib_titles = {b["title"]: b for b in kc.asset("books.json")["books"]}
    for t in own:
        if t in lib_titles:
            if lib_titles[t] not in books:
                books.insert(0, lib_titles[t])
        else:
            books.insert(0, {"id": "", "title": t, "author": "", "min_y": None, "max_y": None, "themes": ["家长点名"]})
    for i, d in enumerate(days):
        d.book = books[i % len(books)] if books else None
    unknown = kc.unknown_likes(likes, months, real)
    corr = kid.preterm and months != real
    L = [f"# {kid.name}的亲子活动（{start} 起 {a.days} 天）", "",
         f"{start.month}月{start.day}日{kid.name} {kc.age_text(kid.birth, start)}" + (f"，按矫正月龄 {months} 个月排" if corr else "")
         + f"。每天大约 {a.minutes} 分钟，几种能力轮着练" + (f"；照顾到喜欢的：{'、'.join(likes)}" if likes else "") + "。",
         "", "- 所有活动都要大人在旁边陪着。孩子不想玩了就停，不用每项都做完。"]
    if real < 36:
        L.append("- 家里有 3 岁以下的孩子：纽扣、豆子、珠子、硬币、纽扣电池、磁力珠、气球这类小东西都要收好，这里排的活动都不用它们。")
    if unknown:
        L.append(f"- 活动库和绘本库里没有和「{'」「'.join(unknown)}」有关的，按年龄排的。")
    L.append("")
    count: dict[str, int] = {}
    for i, d in enumerate(days, 1):
        L += [f"## 第 {i} 天：{d.date.month}月{d.date.day}日（{wd(d.date)}），约 {d.minutes} 分钟", ""]
        for x in d.acts:
            count[x["skill"]] = count.get(x["skill"], 0) + 1
            L += [f"### {x['name']}（{x['minutes']} 分钟，练{x['skill']}）", "",
                  f"- 准备：{x['materials']}", f"- 怎么玩：{x['steps']}"]
            if x["tips"]:
                L.append(f"- 安全：{x['tips']}")
            L.append("")
        if d.book:
            au = d.book["author"] or "家长点名的书"
            L += [f"今天一起读：《{d.book['title']}》（{au}）", ""]
    L += ["## 这几天练到的", "", "、".join(f"{k} {v} 次" for k, v in sorted(count.items(), key=lambda kv: -kv[1])) + "。", ""]
    L += ["## 绘本清单", "", f"详见 {BOOKS_XLSX}。" + ("除了家长点名的，" if own else "") + "书名和作者都来自绘本库；年龄是大致参考，按孩子的兴趣调整。", ""]
    L += [f"- 《{b['title']}》" + ("（家长点名）" if not b["id"] else f"，{b['author']}，{b['min_y']}～{b['max_y']} 岁，{'、'.join(b['themes'])}") for b in books]
    L += ["", f"（同样的设置加 --seed {seed} 会排出一样的安排；想换一批活动，换个 --seed。）", "", disclaimer()]
    md = "\n".join(L) + "\n"
    (folder / PLAN_MD).write_text(md, encoding="utf-8")
    import zy_docx
    docx_md = md.replace(f"（同样的设置加 --seed {seed} 会排出一样的安排；想换一批活动，换个 --seed。）\n", "")
    zy_docx.md_to_docx(docx_md, folder / PLAN_DOCX, kind="resume")
    _books_xlsx(folder / BOOKS_XLSX, books, likes, months)
    print(f"排了 {a.days} 天、{sum(len(d.acts) for d in days)} 个活动（{kc.age_text(kid.birth, start)}" + (f"，矫正 {months} 个月" if corr else "")
          + f"），{len(books)} 本绘本" + (f"；库里没有和「{'」「'.join(unknown)}」有关的" if unknown else ""))
    print(f"写到 {folder}/：{PLAN_MD}（AI 只读这个）、{PLAN_DOCX}、{BOOKS_XLSX}")
    return 0


def _books_xlsx(out: Path, books, likes, months) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook()
    ws = wb.active
    ws.title = "绘本清单"
    ws.append(["书名", "作者", "适合年龄（大致）", "主题", "为什么选", "读过了打勾"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for b in books:
        if not b["id"]:
            ws.append([b["title"], "", "", "", "家长点名", ""])
            continue
        m = kc.match_like(likes, b["themes"], b["title"])
        ws.append([b["title"], b["author"], f"{b['min_y']}～{b['max_y']} 岁", "、".join(b["themes"]),
                   ("和喜欢的「" + "、".join(m) + "」有关") if m else "年龄合适", ""])
    for col, w in zip("ABCDEF", (30, 44, 16, 20, 22, 12)):
        ws.column_dimensions[col].width = w
    ws.append([])
    ws.append(["除了家长点名的，书名和作者都来自绘本库，年龄是大致参考，按孩子的兴趣调整。"])
    wb.save(out)


def parse_age(s: str) -> int:
    """「3」「3岁」「2岁半」「2岁6个月」「30个月」→ 月数。"""
    t = re.sub(r"\s+", "", s or "").replace("周岁", "岁")
    if m := re.fullmatch(r"(\d{1,2})(?:岁(半)?)?", t):
        months = int(m[1]) * 12 + (6 if m[2] else 0)
    elif m := re.fullmatch(r"(\d{1,2})岁(\d{1,2})个?月", t):
        months = int(m[1]) * 12 + int(m[2])
    elif m := re.fullmatch(r"(\d{1,2})个?月", t):
        months = int(m[1])
    else:
        raise UserError(f"年龄「{s}」看不懂，写成 3岁、2岁半、2岁6个月 或 30个月")
    if months >= 84:
        raise UserError(f"年龄「{s}」不在 0～6 岁之间，绘本库只到 6 岁")
    return months


def cmd_books(a) -> int:
    months = parse_age(a.age)
    if not 1 <= a.n <= 30:
        raise UserError("--n 写 1～30 本")
    likes = [x.strip() for x in re.split(r"[,，、;；\s]+", a.likes or "") if x.strip()]
    seed = a.seed if a.seed is not None else months
    books = kc.pick_books(months, likes, a.n, seed)
    unknown = [lk for lk in likes if not any(kc.match_like([lk], b["themes"], b["title"]) for b in books)]
    out = Path(a.out or ".")
    out.mkdir(parents=True, exist_ok=True)
    age = f"{months // 12} 岁" + (f" {months % 12} 个月" if months % 12 else "") if months >= 12 else f"{months} 个月"
    L = [f"# 绘本清单（{age}）", "",
         f"按 {age}" + (f"、喜欢的「{'、'.join(likes)}」" if likes else "") + f"从绘本库里挑了 {len(books)} 本。书名和作者都来自绘本库；年龄是大致参考，按孩子的兴趣调整。", ""]
    if unknown:
        L += [f"- 绘本库里这个年龄没有和「{'」「'.join(unknown)}」有关的，按年龄挑的。", ""]
    for b in books:
        m = kc.match_like(likes, b["themes"], b["title"])
        L.append(f"- 《{b['title']}》，{b['author']}，{b['min_y']}～{b['max_y']} 岁，{'、'.join(b['themes'])}" + (f"（和「{'、'.join(m)}」有关）" if m else ""))
    L += ["", f"（同样的设置加 --seed {seed} 会挑出一样的书；想换一批，换个 --seed。）", "", disclaimer()]
    (out / BOOKS_MD).write_text("\n".join(L) + "\n", encoding="utf-8")
    _books_xlsx(out / BOOKS_XLSX, books, likes, months)
    print(f"挑了 {len(books)} 本（{age}）" + (f"；库里没有和「{'」「'.join(unknown)}」有关的" if unknown else ""))
    print(f"写到 {out}/：{BOOKS_MD}（AI 只读这个）、{BOOKS_XLSX}")
    return 0

# ---------------------------------------------------------------- school


LAW_K = ("《中华人民共和国学前教育法》第二条：「本法所称学前教育，是指由幼儿园等学前教育机构对三周岁到入小学前的儿童（以下称学前儿童）实施的保育和教育。」")
LAW_P = ("《中华人民共和国义务教育法》第十一条：「凡年满六周岁的儿童，其父母或者其他法定监护人应当送其入学接受并完成义务教育；条件不具备的地区的儿童，可以推迟到七周岁。」")
MAT_K = ["户口簿（孩子和父母）", "出生医学证明", "预防接种证（入园时查验，缺的疫苗要先补）", "儿童入园健康检查表（到指定的医院或妇幼保健院体检）",
         "居住证明：房产证或租房合同；不是本地户口的，常要居住证", "父母的身份证", "孩子的近照（各园要求不同）"]
MAT_P = ["户口簿（孩子和父母）", "出生医学证明", "预防接种证（入学时查验，缺的疫苗要先补）", "房产证或租房合同（不少地方按住址划片）",
         "不是本地户口的：居住证，有的地方还要父母的社保或工作证明", "父母的身份证", "幼儿园的体检记录（有的地方要）"]


def cmd_school(a) -> int:
    folder = kid_dir(a.folder)
    kid, _ = load_kid(folder)
    today = today_of(a)
    cut = kc.parse_cutoff(a.cutoff)
    ky, py = kc.enter_year(kid.birth, 3, cut), kc.enter_year(kid.birth, 6, cut)
    k3, p6 = kc.add_months(kid.birth, 36), kc.add_months(kid.birth, 72)
    cs = f"{cut[0]} 月 {cut[1]} 日"
    L = [f"# {kid.name}入园和上小学的时间", "",
         f"- 出生 {kid.birth}，按「{cs}前（含当天）满岁」算。各地的截止日不完全一样，以当地教育部门通知为准；不是{cs}的，告诉我改。",
         f"- 满 3 周岁：{k3}；满 6 周岁：{p6}。", ""]
    L += [f"## 幼儿园：{ky} 年秋季入园", "",
          f"{ky} 年 {cs}前满 3 周岁" + ("" if k3.year == ky else f"（{k3.year} 年 {cs}前还没满）") + f"，所以是 {ky} 年 9 月入园。"
          + ("这个时间已经过了。" if _dt.date(ky, 9, 1) < today else ""), ""]
    L += [f"## 小学：{py} 年秋季上一年级", "",
          f"{py} 年 {cs}前满 6 周岁" + ("" if p6.year == py else f"（{p6.year} 年 {cs}前还没满）") + f"，所以是 {py} 年 9 月上一年级。"
          + ("这个时间已经过了。" if _dt.date(py, 9, 1) < today else ""), ""]
    tl = [[f"{ky} 年 3 月起", "留意幼儿园报名通知", "公办园报名一般在春季到初夏，具体时间以当地教育部门通知为准"],
          [f"{ky} 年报名后", "入园体检", "到指定的医院或妇幼保健院做，一般要带预防接种证，以幼儿园通知为准"],
          [f"{ky} 年 9 月", "入园", "一般在 9 月初，以幼儿园通知为准"],
          [f"{py} 年 3 月起", "留意小学入学登记通知", "一般在春季到初夏网上登记、审核材料，以当地教育部门通知为准"],
          [f"{py} 年登记时", "查验预防接种证", "缺的疫苗要先补，以接种门诊的通知为准"],
          [f"{py} 年 9 月", "上一年级", "一般在 9 月 1 日前后，以学校通知为准"]]
    L += ["## 时间线", ""] + _table(["时间", "事项", "说明"], tl) + [""]
    L += ["## 要准备的材料（通用清单，以当地教育部门通知为准）", "", "### 入园", ""] + [f"- {x}" for x in MAT_K]
    L += ["", "### 上小学", ""] + [f"- {x}" for x in MAT_P]
    L += ["", "各地要求不同：上面是常见的，具体要哪些、要原件还是复印件，以当地教育部门和学校的通知为准。", ""]
    L += ["## 法律依据", "", f"- {LAW_K}", f"- {LAW_P}", "",
          "来源：全国人大网刊载的法律全文；查询日期：2026-11-09。各地按这两部法律定具体的入园入学办法。", "", disclaimer()]
    (folder / SCHOOL_MD).write_text("\n".join(L) + "\n", encoding="utf-8")
    ev = [(_dt.date(ky, 3, 1), f"{kid.name}：留意幼儿园报名通知", "公办园报名一般在春季到初夏，以当地教育部门通知为准。"),
          (_dt.date(ky, 9, 1), f"{kid.name}：幼儿园开学", "一般在 9 月初，以幼儿园通知为准。"),
          (_dt.date(py, 3, 1), f"{kid.name}：留意小学入学登记通知", "一般在春季到初夏，以当地教育部门通知为准。"),
          (_dt.date(py, 9, 1), f"{kid.name}：上一年级", "一般在 9 月 1 日前后，以学校通知为准。")]
    ev = [e for e in ev if e[0] >= today]
    n = write_ics(folder / SCHOOL_ICS, f"{kid.name}入园入学", ev, today)
    print(f"入园：{ky} 年 9 月（满 3 周岁 {k3}）；上小学：{py} 年 9 月（满 6 周岁 {p6}）；按 {cs}前满岁算")
    print(f"写到 {folder}/：{SCHOOL_MD}（AI 只读这个）、{SCHOOL_ICS}（{n} 个提醒）")
    return 0

# ---------------------------------------------------------------- album


def cmd_album(a) -> int:
    folder = kid_dir(a.folder)
    kid, _ = load_kid(folder)
    today = today_of(a)
    import kid_media as km
    import zy_tmp
    km.heif_ok()
    files = km.list_photos(a.photos)
    if not files:
        raise UserError("没找到照片（支持 jpg、png、heic、webp）")
    if not 1 <= a.per_month <= 12:
        raise UserError("--per-month 写 1～12 张")
    dated, unsure, bad, before = [], [], [], []
    for f in files:
        t, src = km.photo_time(f)
        if t is None:
            bad.append((f, src))
        elif src == "文件时间" and not a.file_time:
            unsure.append((f, t))
        elif t.date() < kid.birth:
            before.append(f)
        else:
            dated.append((f, t))
    recs = load_records(folder)
    tp = folder / ALBUM_TEXT
    text = read_json(tp, ALBUM_TEXT) if tp.exists() else {}
    if not isinstance(text, dict):
        raise UserError(f"{ALBUM_TEXT} 要是 {{\"标题\": …, \"开头\": …, \"每月\": {{\"3\": …}}, \"结尾\": …}} 的格式")
    monthly = {str(k): v for k, v in (text.get("每月") or {}).items()}
    groups: dict[int, list] = {}
    for f, t in sorted(dated, key=lambda x: x[1]):
        groups.setdefault(kc.age_ymd(kid.birth, t.date())[0], []).append((f, t))
    rec_by: dict[int, list] = {}
    for r in recs:
        rec_by.setdefault(kc.age_ymd(kid.birth, _dt.date.fromisoformat(r["date"]))[0], []).append(r)
    ks = sorted(set(groups) | set(rec_by) | {int(k) for k in monthly if k.isdigit() and monthly[k]})
    sections, picked_total = [], 0
    for k in ks:
        s0, s1 = kc.add_months(kid.birth, k), kc.add_months(kid.birth, k + 1) - _dt.timedelta(1)
        rs = rec_by.get(k, [])
        firsts = [(r["date"], f) for r in rs for f in r.get("firsts") or []]
        meas = []
        for r in rs:
            m, _ = kc.age_ymd(kid.birth, _dt.date.fromisoformat(r["date"]))
            parts = [f"{'身长' if m < 24 else '身高'} {r['height']:g} cm" if r.get("height") else "", f"体重 {r['weight']:g} kg" if r.get("weight") else "",
                     f"头围 {r['head']:g} cm" if r.get("head") else ""]
            if any(parts):
                meas.append("，".join(x for x in parts if x) + f"（{r['date']} 量）")
        photos = km.spread(groups.get(k, []), a.per_month)
        picked_total += len(photos)
        sections.append({"k": k, "label": km.month_label(k), "range": f"{s0} ～ {min(s1, today)}", "text": (monthly.get(str(k)) or "").strip(),
                         "firsts": firsts, "measures": meas, "photos": photos, "all": len(groups.get(k, []))})
    shown_unsure = unsure[: a.per_month * 3]
    title = (text.get("标题") or f"{kid.name}的成长手册").strip()
    with zy_tmp.work_tmp("kid-") as tmp:
        km.album_docx(folder / ALBUM_DOCX, title, (text.get("开头") or "").strip(), (text.get("结尾") or "").strip(), sections, shown_unsure, tmp)
    if not tp.exists():
        write_json(tp, {"说明": "家长想写在手册里的话。「每月」下面的数字是满几个月（0 是出生到满月）；空着的不显示。改完重新跑 album。",
                        "标题": title, "开头": "", "每月": {str(s["k"]): "" for s in sections}, "结尾": ""})
    elif isinstance(text.get("每月"), dict) and any(str(s["k"]) not in text["每月"] for s in sections):
        months_txt = {**{str(s["k"]): "" for s in sections}, **text["每月"]}
        text["每月"] = dict(sorted(months_txt.items(), key=lambda kv: int(kv[0]) if kv[0].isdigit() else 999))
        write_json(tp, text)
    L = [f"# {title}（文字版）", "", f"- 照片 {len(files)} 张：{len(dated)} 张有拍摄日期，按日期放进各月，每月最多 {a.per_month} 张，一共放了 {picked_total} 张。手册一共 {len(sections)} 个月（有照片或有记录的月份）。",
         "- 手册里的照片都重新压缩过，去掉了拍摄地点（GPS）和手机型号等信息。", ""]
    if unsure:
        L.append(f"- {len(unsure)} 张没有拍摄日期（微信保存、截图、转发过的照片常这样），没放进月份" + (f"，手册最后放了 {len(shown_unsure)} 张" if shown_unsure else "")
                 + "。确定文件时间就是拍摄时间的，加 --file-time 重跑：")
        L += [f"  - {f.name}（文件时间 {t:%Y-%m-%d}）" for f, t in unsure[:30]]
    if before:
        L.append(f"- {len(before)} 张的拍摄日期在出生以前，没放：" + "、".join(f.name for f in before[:20]))
    if bad:
        L.append(f"- {len(bad)} 张打不开，没放：")
        L += [f"  - {f.name}：{why}" for f, why in bad[:30]]
    L.append("")
    for s in sections:
        L += [f"## {s['label']}（{s['range']}）", "", (f"照片：放了 {len(s['photos'])} 张" + (f"（这个月一共 {s['all']} 张）" if s["all"] > len(s["photos"]) else "") if s["photos"] else "这个月没有照片")]
        if s["text"]:
            L += ["", s["text"]]
        if s["firsts"]:
            L += [""] + [f"- 第一次：{f}（{d}）" for d, f in s["firsts"]]
        if s["measures"]:
            L += [""] + [f"- {m}" for m in s["measures"]]
        L.append("")
    L += [f"家长想写的话填在 {ALBUM_TEXT} 里，改完重新跑 album。", "", disclaimer()]
    (folder / ALBUM_MD).write_text("\n".join(L) + "\n", encoding="utf-8")
    print(f"照片 {len(files)} 张：{len(dated)} 张有拍摄日期，放了 {picked_total} 张；手册一共 {len(sections)} 个月"
          + (f"；{len(unsure)} 张没有拍摄日期" if unsure else "") + (f"；{len(before)} 张在出生以前" if before else "") + (f"；{len(bad)} 张打不开" if bad else ""))
    print(f"写到 {folder}/：{ALBUM_DOCX}、{ALBUM_MD}（AI 只读这个）、{ALBUM_TEXT}（家长的话）")
    return 2 if bad else 0

# ---------------------------------------------------------------- doctor、入口


def cmd_doctor(_a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, why in (("openpyxl", "Excel 表和曲线图"), ("docx", "Word"), ("PIL", "曲线图、照片")):
        try:
            m = __import__(mod)
            print(f"  ✓ {mod} {getattr(m, '__version__', '')}（{why}）")
        except ImportError:
            ok = False
            print(f"  ✗ 缺 {mod}（{why}）：重新运行一次 <运行> 会自动安装 requirements.txt 里的包")
    try:
        import pillow_heif  # noqa: F401
        print("  ✓ pillow_heif（苹果手机的 HEIC 照片）")
    except ImportError:
        print("  ⚠ 缺 pillow_heif：HEIC 照片打不开，请先转成 JPG；其他功能照常")
    import kid_media as km
    print("  ✓ 曲线图有中文字体" if km._cjk_font(20) else "  ⚠ 没找到中文字体：曲线图上的标题改用英文，其他照常")
    for name in ("growth_std.json", "vaccines.json", "checkups.json", "activities.json", "books.json"):
        try:
            kc.asset(name)
            print(f"  ✓ {name}")
        except Exception as e:  # noqa: BLE001
            ok = False
            print(f"  ✗ {name} 读不了（{type(e).__name__}）")
    print("本工具不调用模型服务，不扣费。")
    print("全部就绪" if ok else "有缺的，见上面的 ✗")
    return 0 if ok else 1


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="育儿记录与活动", formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("new", help="建孩子的文件夹")
    p.add_argument("name")
    p.add_argument("--birth", required=True)
    p.add_argument("--sex", required=True)
    p.add_argument("--weeks", help="出生孕周，早产的写，例如 34 或 34+3")
    p.add_argument("--dir", default=".")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("log", help="记一条成长记录")
    p.add_argument("folder")
    p.add_argument("--date")
    p.add_argument("--height", "--length", dest="height", help="身长（2 岁前）或身高，厘米")
    p.add_argument("--weight", help="体重，千克（写 19斤 也行）")
    p.add_argument("--head", help="头围，厘米")
    p.add_argument("--first", action="append", help="第一次……（可以写多次）")
    p.add_argument("--note")
    p.add_argument("--from", dest="from_", help="一次记多条：JSON 列表")
    p.add_argument("--remove", help="删掉这一天的记录")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("growth", help="成长曲线和百分位")
    p.add_argument("folder")
    p = sub.add_parser("schedule", help="疫苗和儿保体检日期")
    p.add_argument("folder")
    p.add_argument("--je", help="乙脑疫苗用哪种：减毒 或 灭活")
    p.add_argument("--hepa", help="甲肝疫苗用哪种：减毒 或 灭活")
    p.add_argument("--done", help="打过、查过的代号，逗号分隔")
    p.add_argument("--done-until", help="这一天以前的都打过、查过了")
    p.add_argument("--only", choices=["疫苗", "体检"], help="--done-until 只记疫苗或只记体检")
    p.add_argument("--undo", help="记错了，取消这些代号")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("plan", help="排亲子活动和绘本")
    p.add_argument("folder")
    p.add_argument("--days", type=int, default=7)
    p.add_argument("--minutes", type=int, default=20)
    p.add_argument("--likes")
    p.add_argument("--start")
    p.add_argument("--seed", type=int)
    p.add_argument("--book", help="家长点名要加的书，逗号分隔")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("books", help="只要书单：按年龄从绘本库挑书，不用建文件夹")
    p.add_argument("age", help="3岁、2岁半、2岁6个月、30个月")
    p.add_argument("--likes")
    p.add_argument("--n", type=int, default=8)
    p.add_argument("--seed", type=int)
    p.add_argument("--out", help="写到哪个文件夹，默认当前文件夹")
    p = sub.add_parser("school", help="入园、上小学的年份")
    p.add_argument("folder")
    p.add_argument("--cutoff", default="08-31")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("album", help="成长手册")
    p.add_argument("folder")
    p.add_argument("photos", nargs="+")
    p.add_argument("--per-month", type=int, default=4)
    p.add_argument("--file-time", action="store_true", help="没有拍摄日期的按文件时间算")
    p.add_argument("--today", help=argparse.SUPPRESS)
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    try:
        return {"new": cmd_new, "log": cmd_log, "growth": cmd_growth, "schedule": cmd_schedule, "plan": cmd_plan,
                "books": cmd_books, "school": cmd_school, "album": cmd_album, "doctor": cmd_doctor}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
