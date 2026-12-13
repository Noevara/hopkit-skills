"""小说评分：读章节表（章节号、标题、字数、对话字数、场景数、出场人物、钩子标记），
算总字数、章节数、平均/最长/最短字数、对话占比、场景密度、人物出场分布、钩子占比，
查缺章跳号、章节号重复、标题重复、字数为 0 或负、相邻章节字数骤降骤升、人物只出现一次、
钩子标记不在枚举，按可配权重打 0–100 分并分五档。
出评分表、章节明细、问题清单三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DEFAULTS = {"length": 0.25, "dialog": 0.2, "scene": 0.2, "people": 0.15, "hook": 0.2}
DIM_NAME = {"length": "字数稳定", "dialog": "对话比例", "scene": "场景密度",
            "people": "人物均衡", "hook": "钩子占比"}
GRADES = ((85, "优秀"), (75, "良好"), (65, "合格"), (50, "待改"), (0, "问题多"))

# ---------- 表头 ----------

CH_ALIASES = {
    "no": ("章节号", "章", "章号", "章节", "章节编号", "回", "章节序号", "第几章", "序号"),
    "title": ("标题", "章节标题", "章名", "题目", "章节名"),
    "words": ("字数", "本章字数", "总字数", "正文字数", "字数（字）"),
    "dialog": ("对话字数", "对白字数", "对话", "对白", "对话量"),
    "scenes": ("场景数", "场景", "场次", "场景数量"),
    "people": ("出场人物", "人物", "角色", "出场角色", "人物列表"),
    "hook": ("钩子标记", "钩子", "章末钩子", "悬念", "是否钩子", "钩子（是/否）"),
}
CH_ORDER = ["no", "title", "words", "dialog", "scenes", "people", "hook"]
CH_NAME = {"no": "章节号", "title": "标题", "words": "字数", "dialog": "对话字数",
           "scenes": "场景数", "people": "出场人物", "hook": "钩子标记"}

HOOK_YES = ("是", "有", "y", "yes", "true", "1", "√", "对", "钩子", "有钩子", "留钩")
HOOK_NO = ("否", "无", "n", "no", "false", "0", "×", "没有", "无钩子", "没钩子")
SPLIT_RE = re.compile(r"[、,，/／;；|｜\s]+")
CH_RE = re.compile(r"第\s*(\d+)\s*[章回节]|^(\d+)$")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in aliases[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, CH_ALIASES, CH_ORDER)
        if "no" not in cols or "words" not in cols:
            continue
        sc = len(cols) * 10 + (3 if "title" in cols else 0) + (3 if "people" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        out = []
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 单元格 ----------

def parse_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip().replace(",", "").replace("，", "")
    if re.fullmatch(r"[+-]?\d+", s):
        return int(s)
    if re.fullmatch(r"[+-]?\d+\.0+", s):
        return int(float(s))
    return None


def parse_chapter(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip()
    m = CH_RE.search(s)
    if m:
        return int(m.group(1) or m.group(2))
    return parse_int(s)


def split_people(v):
    if v is None:
        return []
    s = str(v).strip()
    if not s:
        return []
    out = []
    for p in SPLIT_RE.split(s):
        p = p.strip().strip("()（）[]【】")
        if p and p not in out:
            out.append(p)
    return out


def parse_hook(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(v) if v in (0, 1) else None
    t = norm(v)
    if not t:
        return None
    if t in HOOK_NO or "无钩" in t or "没钩" in t:
        return False
    if t in HOOK_YES:
        return True
    return None


def parse_records(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        title = str(g("title") or "").strip()
        if title.startswith(("合计", "小计", "总计")):
            continue
        out.append({
            "row": i + 1,
            "no_raw": str(g("no") if g("no") is not None else "").strip(),
            "no": parse_chapter(g("no")),
            "title": title,
            "words_raw": str(g("words") if g("words") is not None else "").strip(),
            "words": parse_int(g("words")),
            "dialog_raw": str(g("dialog") if g("dialog") is not None else "").strip(),
            "dialog": parse_int(g("dialog")),
            "scenes_raw": str(g("scenes") if g("scenes") is not None else "").strip(),
            "scenes": parse_int(g("scenes")),
            "people": split_people(g("people")),
            "hook_raw": str(g("hook") if g("hook") is not None else "").strip(),
            "hook": parse_hook(g("hook")),
        })
    return out


# ---------- 评分 ----------

def clamp(x, lo=0.0, hi=100.0):
    return max(lo, min(hi, x))


def score_length(cv):
    if cv <= 0.15:
        return 100.0
    if cv >= 0.60:
        return 0.0
    return 100.0 * (0.60 - cv) / 0.45


def score_dialog(r):
    if 0.30 <= r <= 0.50:
        return 100.0
    if r < 0.30:
        return clamp(100.0 * (r - 0.10) / 0.20)
    return clamp(100.0 * (0.70 - r) / 0.20)


def score_scene(d):
    if 0.80 <= d <= 2.00:
        return 100.0
    if d < 0.80:
        return clamp(100.0 * (d - 0.20) / 0.60)
    return clamp(100.0 * (4.00 - d) / 2.00)


def score_hook(r):
    return clamp(100.0 * (r - 0.30) / 0.40)


def grade_of(total):
    for cut, name in GRADES:
        if total >= cut:
            return name
    return "问题多"


def check_weights(weights):
    ws = {k: float(v) for k, v in weights.items()}
    for k, v in ws.items():
        if v < 0:
            raise hk.UserError(f"--w-{k} 不能是负数：{v}")
    s = sum(ws.values())
    if s <= 0:
        raise hk.UserError("五个权重加起来要是正数")
    return ws, s


def analyze(recs, weights, jump):
    problems = []

    def add(lv, row, chap, what, fix):
        problems.append({"lv": lv, "row": row, "chap": chap or "", "what": what, "fix": fix})

    ws, wsum = check_weights(weights)
    if abs(wsum - 1.0) > 0.001:
        add("⚠", None, "权重",
            f"权重和是 {wsum:.2f}，不是 1",
            "五个权重加起来要正好 1（比如 0.25/0.2/0.2/0.15/0.2）；"
            "现在按比例归一后再打分，分数仍可参考")

    # 单行校验
    for r in recs:
        chap = f"第 {r['no']} 章" if r["no"] is not None else (r["no_raw"] or "（没编号）")
        if r["no"] is None:
            add("✘", r["row"], chap, f"章节号认不出：{r['no_raw'] or '（空）'}",
                "填 1、2、3……或「第 12 章」；章节号用来排顺序、查缺章和重号")
        if r["words"] is None:
            add("✘", r["row"], chap, f"字数认不出：{r['words_raw'] or '（空）'}",
                "填正整数（本章正文的字数），别写「3000字」「约 3.2k」")
        elif r["words"] <= 0:
            add("✘", r["row"], chap, f"字数是 {r['words']}，为 0 或负",
                "字数要大于 0；这一章没写就把行删掉，别留 0 占位")
        if r["dialog"] is None and r["dialog_raw"]:
            add("✘", r["row"], chap, f"对话字数认不出：{r['dialog_raw']}",
                "填整数；没有对话就写 0")
        elif r["dialog"] is not None:
            if r["dialog"] < 0:
                add("✘", r["row"], chap, f"对话字数是负数：{r['dialog']}",
                    "改成 0 或正数")
            elif r["words"] is not None and r["words"] > 0 and r["dialog"] > r["words"]:
                add("✘", r["row"], chap,
                    f"对话字数 {r['dialog']} 比本章字数 {r['words']} 还多",
                    "对话字数不能大于总字数，核对一下是不是填反了")
        if r["scenes"] is None and r["scenes_raw"]:
            add("✘", r["row"], chap, f"场景数认不出：{r['scenes_raw']}", "填整数（一场算 1）")
        elif r["scenes"] is not None and r["scenes"] < 0:
            add("✘", r["row"], chap, f"场景数是负数：{r['scenes']}", "改成 0 或正数")
        if r["hook_raw"] and r["hook"] is None:
            add("⚠", r["row"], chap, f"钩子标记不认识：{r['hook_raw']}",
                "只填「是」或「否」；章末有没有留钩子，评分要用")

    # 重号
    seen = {}
    for r in recs:
        if r["no"] is None:
            continue
        if r["no"] in seen:
            add("✘", r["row"], f"第 {r['no']} 章",
                f"章节号重复：第 {seen[r['no']]} 行也是第 {r['no']} 章",
                "一个章节号只能有一行；合并或把后一行改成正确的章节号")
        else:
            seen[r["no"]] = r["row"]

    # 缺章跳号
    if seen:
        mx = max(seen)
        missing = [n for n in range(1, mx + 1) if n not in seen]
        if missing:
            head = "、".join(str(n) for n in missing[:12])
            more = f" 等 {len(missing)} 章" if len(missing) > 12 else ""
            add("⚠", None, "", f"缺章跳号：第 {head}{more} 章没有，现有 1–{mx} 里缺 {len(missing)} 章",
                "确认是漏录入还是本来就没写；连载中缺的章补进表里再评")

    # 标题重复
    titles = {}
    for r in recs:
        t = r["title"]
        if t:
            titles.setdefault(t, []).append(r)
    for t, rs in titles.items():
        if len(rs) > 1:
            chaps = "、".join(f"第 {x['no']} 章" if x["no"] is not None else f"第 {x['row']} 行"
                              for x in rs)
            add("⚠", rs[1]["row"], "", f"标题重复：「{t}」出现在 {chaps}",
                "标题撞名读者容易混，改一个；确实想用同名的，加序号或副标题区分")

    # 标题空
    for r in recs:
        if not r["title"]:
            add("·", r["row"], f"第 {r['no']} 章" if r["no"] is not None else "（没编号）",
                "缺标题", "补上章节标题，目录和读者导览都要用")

    # 排序后的骤变
    ordered = sorted([r for r in recs if r["no"] is not None and r["words"] is not None],
                     key=lambda x: (x["no"], x["row"]))
    prev = None
    for r in ordered:
        r["delta"] = None
        r["rate"] = None
        if prev is not None and prev["words"] and prev["words"] > 0 and r["words"] > 0:
            delta = r["words"] - prev["words"]
            rate = delta / prev["words"]
            r["delta"] = delta
            r["rate"] = rate
            if abs(rate) > jump:
                lv = "⚠"
                kind = "骤降" if rate < 0 else "骤升"
                add(lv, r["row"], f"第 {r['no']} 章",
                    f"字数{kind}：{prev['words']:,} → {r['words']:,}（{rate * 100:+.1f}%，"
                    f"阈值 {jump * 100:.0f}%）",
                    "字数忽高忽低要么是漏写一段，要么是章节切得不匀；按同样的节奏切章，"
                    "读者不容易掉")
        prev = r

    # 统计
    valid = [r for r in recs if r["no"] is not None and r["words"] is not None and r["words"] > 0]
    if not valid:
        raise hk.UserError("没有能用的章节：每一行都要有章节号和大于 0 的字数")
    words_total = sum(r["words"] for r in valid)
    avg = words_total / len(valid)
    longest = max(valid, key=lambda r: r["words"])
    shortest = min(valid, key=lambda r: r["words"])
    var = sum((r["words"] - avg) ** 2 for r in valid) / len(valid)
    std = math.sqrt(var)
    cv = std / avg if avg else 0.0

    dl_rows = [r for r in valid if r["dialog"] is not None and 0 <= r["dialog"] <= r["words"]]
    dialog_total = sum(r["dialog"] for r in dl_rows)
    dialog_ratio = dialog_total / words_total if words_total else 0.0

    sc_rows = [r for r in valid if r["scenes"] is not None and r["scenes"] >= 0]
    scene_total = sum(r["scenes"] for r in sc_rows)
    scene_density = scene_total / (words_total / 1000.0) if words_total else 0.0

    counts = {}
    first_chap = {}
    for r in valid:
        for p in r["people"]:
            counts[p] = counts.get(p, 0) + 1
            first_chap.setdefault(p, r["no"])
    appearances = sum(counts.values())
    recurring = {p: c for p, c in counts.items() if c >= 2}
    once = sorted([p for p, c in counts.items() if c == 1])
    if once:
        where = "、".join(f"{p}（第 {first_chap[p]} 章）" for p in once[:8])
        more = f" 等 {len(once)} 人" if len(once) > 8 else ""
        add("·", None, "", f"人物只出现一次：{where}{more}",
            "一次性人物多是龙套，别在开头花太多笔墨；要是重要角色，让他后面再露几次")
    if counts:
        rec_total = sum(recurring.values())
        shares = [c / rec_total for c in recurring.values()] if rec_total else []
        if len(shares) >= 2:
            ent = -sum(s * math.log(s) for s in shares)
            evenness = ent / math.log(len(shares))
        else:
            evenness = 1.0
        recurring_rate = len(recurring) / len(counts)
        people_score = 100.0 * (0.5 * recurring_rate + 0.5 * evenness)
    else:
        evenness = 0.0
        recurring_rate = 0.0
        people_score = 0.0
        add("⚠", None, "", "没认出出场人物，人物均衡这一项不得分",
            "每章填出场人物，多个用顿号隔开；不填就算不出人物分布")

    hooked = sum(1 for r in valid if r["hook"] is True)
    hook_rate = hooked / len(valid)

    subs = {
        "length": round(score_length(cv), 1),
        "dialog": round(score_dialog(dialog_ratio), 1),
        "scene": round(score_scene(scene_density), 1),
        "people": round(people_score, 1),
        "hook": round(score_hook(hook_rate), 1),
    }
    norm_w = {k: ws[k] / wsum for k in ws}
    contrib = {k: round(subs[k] * norm_w[k], 4) for k in subs}
    total = round(sum(contrib.values()), 1)

    metrics = {
        "length": f"字数变异系数 {cv:.3f}",
        "dialog": f"对话占比 {dialog_ratio * 100:.1f}%",
        "scene": f"场景密度 {scene_density:.2f} 场/千字",
        "people": f"常驻 {len(recurring)}/{len(counts)} 人，均匀度 {evenness:.2f}",
        "hook": f"钩子占比 {hook_rate * 100:.1f}%（{hooked}/{len(valid)} 章）",
    }
    ideals = {
        "length": "变异系数 ≤ 0.15 满分，≥ 0.60 归零",
        "dialog": "30%–50% 满分，10% 以下或 70% 以上归零",
        "scene": "0.8–2.0 场/千字 满分，0.2 以下或 4.0 以上归零",
        "people": "常驻人物占比与出场均匀度各占一半",
        "hook": "70% 以上满分，30% 以下归零",
    }

    return {
        "rows": recs, "valid": valid, "n_rows": len(recs), "n_valid": len(valid),
        "words_total": words_total, "avg": avg, "std": std, "cv": cv,
        "longest": longest, "shortest": shortest,
        "dialog_total": dialog_total, "dialog_ratio": dialog_ratio,
        "scene_total": scene_total, "scene_density": scene_density,
        "counts": counts, "recurring": recurring, "once": once,
        "appearances": appearances, "evenness": evenness, "recurring_rate": recurring_rate,
        "hooked": hooked, "hook_rate": hook_rate,
        "subs": subs, "weights": norm_w, "wsum": wsum, "contrib": contrib,
        "total": total, "grade": grade_of(total),
        "metrics": metrics, "ideals": ideals, "problems": problems,
    }


# ---------- 控制台 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


def money(x):
    return f"{x:,.0f}"


def build_summary(res):
    v = res
    print(f"共 {v['n_rows']} 行，有效章节 {v['n_valid']} 章，总字数 {money(v['words_total'])}")
    print(f"平均 {money(round(v['avg']))} 字／章，最长 {money(v['longest']['words'])}"
          f"（第 {v['longest']['no']} 章），最短 {money(v['shortest']['words'])}"
          f"（第 {v['shortest']['no']} 章），标准差 {money(round(v['std']))}")
    print(f"对话占比 {v['dialog_ratio'] * 100:.1f}%　场景密度 {v['scene_density']:.2f} 场/千字　"
          f"钩子 {v['hooked']}/{v['n_valid']} 章（{v['hook_rate'] * 100:.1f}%）")
    print(f"人物 {len(v['counts'])} 个，常驻（出现 ≥2 章）{len(v['recurring'])} 个，"
          f"只出现一次 {len(v['once'])} 个")

    print("\n一、评分")
    rows = []
    for k in ("length", "dialog", "scene", "people", "hook"):
        rows.append([DIM_NAME[k], f"{v['weights'][k]:.2f}", f"{v['subs'][k]:.1f}",
                     f"{v['contrib'][k]:.1f}", v["metrics"][k]])
    print_table(["维度", "权重", "得分", "加权", "指标"], rows)
    print(f"  总分 {v['total']:.1f}，等级：{v['grade']}")

    print("\n二、人物出场（前 8）")
    rows = []
    for p, c in sorted(v["counts"].items(), key=lambda kv: (-kv[1], kv[0]))[:8]:
        rows.append([p, c, f"{c / v['appearances'] * 100:.1f}%"])
    if rows:
        print_table(["人物", "出场章数", "占比"], rows)

    bad = [p for p in v["problems"] if p["lv"] == "✘"]
    warn = [p for p in v["problems"] if p["lv"] == "⚠"]
    info = [p for p in v["problems"] if p["lv"] == "·"]
    print(f"\n三、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in v["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(v["problems"]) > 8:
        print(f"  （还有 {len(v['problems']) - 8} 条，见「问题清单」）")
    if not v["problems"]:
        print("  没发现问题。")


# ---------- Excel ----------

def _sheet_head(ws, row, head, fill, box, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = box


def build_score_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "评分"
    ws["A1"] = "小说评分表（按章节表算，分数只用于自查节奏）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = (f"总分 {res['total']:.1f}，等级：{res['grade']}；"
                f"有效章节 {res['n_valid']} 章，总字数 {res['words_total']:,}；"
                f"数据来源：{meta['file']}（工作表「{meta['sheet']}」）")
    ws["A2"].font = Font(bold=True, size=11)
    ws.merge_cells("A2:H2")

    head = ["维度", "权重", "得分（0–100）", "加权得分", "指标值", "理想区间", "怎么算的", "这一项差在哪"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box

    how = {
        "length": "各章字数的变异系数（标准差 ÷ 平均），越接近 0 越稳",
        "dialog": "对话字数合计 ÷ 字数合计；30%–50% 最好看",
        "scene": "场景数合计 ÷（字数合计 ÷ 1000）",
        "people": "常驻人物占比 × 0.5 + 出场均匀度（香农熵） × 0.5",
        "hook": "钩子标记=是 的章数 ÷ 有效章节数",
    }
    tips = {}
    for k in ("length", "dialog", "scene", "people", "hook"):
        s = res["subs"][k]
        if s >= 90:
            tips[k] = "没问题"
        elif k == "length":
            tips[k] = "长短章差得多，按 2500–3500 字一刀切更匀"
        elif k == "dialog":
            tips[k] = ("对话太少，多用对话推进" if res["dialog_ratio"] < 0.30
                       else "对话太多，补一点叙述和场景")
        elif k == "scene":
            tips[k] = ("场景太少，一章至少 3 个场景" if res["scene_density"] < 0.8
                       else "场景切得太碎，合并同类场景")
        elif k == "people":
            tips[k] = "配角出现一次就没了，主线人物多给戏份"
        else:
            tips[k] = "章末钩子太少，结尾留个悬念"

    r = 5
    for k in ("length", "dialog", "scene", "people", "hook"):
        vals = [DIM_NAME[k], res["weights"][k], res["subs"][k], round(res["contrib"][k], 2),
                res["metrics"][k], res["ideals"][k], how[k], tips[k]]
        for j, val in enumerate(vals, 1):
            c = ws.cell(r, j, val)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if j == 2:
                c.number_format = "0.00"
            if j in (3, 4):
                c.number_format = "0.0"
                c.alignment = center
            if j == 3:
                c.fill = green if res["subs"][k] >= 80 else PatternFill("solid", fgColor="FFEB9C")
        r += 1

    tot = r
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, round(sum(res["weights"].values()), 2)).font = Font(bold=True)
    ws.cell(tot, 3, "").border = box
    c = ws.cell(tot, 4, res["total"])
    c.font = Font(bold=True)
    c.number_format = "0.0"
    ws.cell(tot, 5, f"等级：{res['grade']}").font = Font(bold=True)
    for j in range(1, 9):
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box

    ws.cell(tot + 2, 1, "分档：优秀 ≥ 85　良好 75–85　合格 65–75　待改 50–65　问题多 < 50").font = Font(bold=True)
    ws.cell(tot + 3, 1, "分数只反映这几项可量的指标，题材、文笔、爽点不在这张表里，别拿分数当唯一标准。")

    for j, w in enumerate([12, 7, 12, 11, 30, 32, 40, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份评分怎么算的"
    ws2["A1"].font = Font(bold=True, size=12)
    notes = [
        ("统计范围", f"表里 {res['n_rows']} 行，有效章节 {res['n_valid']} 章；章节号认不出、字数为 0 或负的行不计入统计和评分"),
        ("总字数", f"有效章节字数合计 {res['words_total']:,}"),
        ("平均字数", f"总字数 ÷ 有效章节数 = {res['avg']:.0f}"),
        ("最长／最短", f"第 {res['longest']['no']} 章 {res['longest']['words']:,} 字／第 {res['shortest']['no']} 章 {res['shortest']['words']:,} 字"),
        ("字数稳定", f"变异系数 = 标准差 ÷ 平均 = {res['std']:.0f} ÷ {res['avg']:.0f} = {res['cv']:.3f}；≤ 0.15 满分"),
        ("对话占比", f"{res['dialog_total']:,} ÷ {res['words_total']:,} = {res['dialog_ratio'] * 100:.1f}%；30%–50% 满分"),
        ("场景密度", f"{res['scene_total']} 场 ÷ {res['words_total'] / 1000:.1f} 千字 = {res['scene_density']:.2f} 场/千字；0.8–2.0 满分"),
        ("人物均衡", f"常驻 {len(res['recurring'])} 个 ÷ 人物 {len(res['counts'])} 个 = {res['recurring_rate']:.2f}；"
                     f"常驻人物出场均匀度 {res['evenness']:.2f}；各占一半"),
        ("钩子占比", f"{res['hooked']} 章有钩子 ÷ {res['n_valid']} 章 = {res['hook_rate'] * 100:.1f}%；70% 以上满分"),
        ("总分", f"各维度得分 × 权重相加 = {res['total']:.1f}；权重和 {res['wsum']:.2f}"
                 + ("（不是 1，已按比例归一）" if abs(res["wsum"] - 1) > 0.001 else "")),
        ("口径", "只按章节表里的数算，不读正文；分数是节奏自查参考，不代表作品好坏"),
    ]
    for i, (k, val) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, val)
        ws2.cell(i, 1).border = box
        ws2.cell(i, 2).border = box
        ws2.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 92

    wb.save(str(out))


def build_detail_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "章节明细"
    ws["A1"] = f"章节明细（{res['n_rows']} 行 / 有效 {res['n_valid']} 章；数据来源：{meta['file']}）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "字数骤变按章节号排序后相邻两章比较；标红是算不了数的行，标黄是字数骤降骤升。"
    ws["A2"].font = Font(size=10)

    head = ["行号", "章节号", "标题", "字数", "对话字数", "对话占比", "场景数", "场景密度",
            "出场人物", "人物数", "钩子", "与上章字数差", "变化率", "状态"]
    _sheet_head(ws, 4, head, head_fill, box, center)

    ordered = sorted(res["rows"], key=lambda x: (x["no"] is None, x["no"] or 0, x["row"]))
    r = 5
    for e in ordered:
        words = e["words"]
        status = []
        if e["no"] is None or words is None or words <= 0:
            status.append("字数或章节号有问题")
        if e["hook_raw"] and e["hook"] is None:
            status.append("钩子标记不认识")
        rate = e.get("rate")
        if rate is not None and abs(rate) > meta["jump"]:
            status.append("字数骤降" if rate < 0 else "字数骤升")
        ratio = (e["dialog"] / words) if (words and e["dialog"] is not None
                                          and 0 <= e["dialog"] <= words) else None
        dens = (e["scenes"] / (words / 1000.0)) if (words and words > 0
                                                     and e["scenes"] is not None
                                                     and e["scenes"] >= 0) else None
        vals = [e["row"], e["no"] if e["no"] is not None else e["no_raw"],
                e["title"], words, e["dialog"],
                None if ratio is None else round(ratio, 4), e["scenes"],
                None if dens is None else round(dens, 4),
                "、".join(e["people"]), len(e["people"]),
                "" if e["hook"] is None else ("是" if e["hook"] else "否"),
                e.get("delta"), rate, "、".join(status)]
        for j, val in enumerate(vals, 1):
            c = ws.cell(r, j, val)
            c.border = box
            if j == 6 and ratio is not None:
                c.number_format = "0.0%"
            if j == 8 and dens is not None:
                c.number_format = "0.00"
            if j == 13 and rate is not None:
                c.number_format = "+0.0%;-0.0%;0.0%"
            if j in (1, 2, 4, 5, 7, 10):
                c.alignment = center
        if e["no"] is None or words is None or words <= 0:
            fill = red
        elif rate is not None and abs(rate) > meta["jump"]:
            fill = yellow
        else:
            fill = None
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = fill
        r += 1

    tot = r
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, f"{res['n_valid']} 章").font = Font(bold=True)
    ws.cell(tot, 4, res["words_total"]).font = Font(bold=True)
    ws.cell(tot, 5, res["dialog_total"]).font = Font(bold=True)
    c = ws.cell(tot, 6, res["dialog_ratio"])
    c.number_format = "0.0%"
    c.font = Font(bold=True)
    ws.cell(tot, 7, res["scene_total"]).font = Font(bold=True)
    c = ws.cell(tot, 8, res["scene_density"])
    c.number_format = "0.00"
    c.font = Font(bold=True)
    ws.cell(tot, 10, res["appearances"]).font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box

    for j, w in enumerate([6, 8, 20, 9, 10, 10, 8, 10, 24, 8, 7, 13, 9, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C5"

    ws2 = wb.create_sheet("人物出场")
    ws2["A1"] = "人物出场分布（按出场章数从多到少）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["人物", "出场章数", "占比", "首次出现", "备注"]
    _sheet_head(ws2, 3, head2, head_fill, box, center)
    first = {}
    for e in res["valid"]:
        for p in e["people"]:
            first.setdefault(p, e["no"])
    r = 4
    for p, c0 in sorted(res["counts"].items(), key=lambda kv: (-kv[1], kv[0])):
        vals = [p, c0, c0 / res["appearances"], first.get(p), "只出现一次" if c0 == 1 else ""]
        for j, val in enumerate(vals, 1):
            cc = ws2.cell(r, j, val)
            cc.border = box
            if j == 3:
                cc.number_format = "0.0%"
        if c0 == 1:
            for j in range(1, 6):
                ws2.cell(r, j).fill = yellow
        r += 1
    for j, w in enumerate([16, 10, 9, 10, 18], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_issues_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "问题清单"
    head = ["级别", "行号", "章节", "问题", "怎么改"]
    _sheet_head(ws, 1, head, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["row"] or "", p["chap"] or "汇总", p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    if not res["problems"]:
        ws.cell(2, 1, "·")
        ws.cell(2, 3, "汇总")
        ws.cell(2, 4, "没发现问题")
        ws.cell(2, 5, "表里的章节号、字数、人物、钩子都能对上")
    for j, w in enumerate([6, 7, 14, 56, 56], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("统计")
    ws2.append(["级别", "条数", "说明"])
    _sheet_head(ws2, 1, ["级别", "条数", "说明"], head_fill, box, center)
    lv_desc = {"✘": "必须改：这一行算不进统计或算错了",
               "⚠": "留意：不影响总数，但会拉低分数或让读者出戏",
               "·": "看一眼：知道就行"}
    for i, lv in enumerate(("✘", "⚠", "·"), 2):
        n = sum(1 for p in res["problems"] if p["lv"] == lv)
        ws2.cell(i, 1, lv).border = box
        ws2.cell(i, 2, n).border = box
        ws2.cell(i, 3, lv_desc[lv]).border = box
    ws2.cell(5, 1, "合计").font = Font(bold=True)
    ws2.cell(5, 2, len(res["problems"])).font = Font(bold=True)
    ws2.cell(5, 3, "行号是原表里的行号，从 1 数").font = Font(bold=True)
    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 50

    wb.save(str(out))


# ---------- 命令 ----------

def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rs in sheets:
            h, _ = find_header(rs)
            sc = 100 if h is not None else -1
            if sc > best[0]:
                best = (sc, (nm, rs))
        if best[0] < 0:
            raise hk.UserError("没找到章节表：表头里要有「章节号」「字数」两列")
        name, rows = best[1]
    hrow, cols = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到章节表头：需要「章节号」「字数」，"
                           "表头放在前几行，别合并单元格")
    recs = parse_records(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{name}」里只有表头，没有章节；先跑 sample 看看表该怎么填")
    return f, name, recs, cols


def get_weights(a):
    return {"length": a.w_length, "dialog": a.w_dialog, "scene": a.w_scene,
            "people": a.w_people, "hook": a.w_hook}


def parse_jump(a):
    try:
        j = float(a.jump)
    except (TypeError, ValueError):
        raise hk.UserError(f"--jump 要写数字（比如 0.5 表示 50%）：{a.jump}")
    if j <= 0:
        raise hk.UserError("--jump 要大于 0（0.5 = 相邻章节字数差超过 50% 才报）")
    return j


def cmd_score(a):
    jump = parse_jump(a)
    f, sheet, recs, cols = load_book(a)
    res = analyze(recs, get_weights(a), jump)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "评分表.xlsx")
    xls2 = hk.new_path(out_dir / "章节明细.xlsx")
    xls3 = hk.new_path(out_dir / "问题清单.xlsx")
    meta = {"file": f.name, "sheet": sheet, "jump": jump}
    build_score_xlsx(xls1, res, meta)
    build_detail_xlsx(xls2, res, meta)
    build_issues_xlsx(xls3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(CH_NAME[r] for r in CH_ORDER if r in cols))
    build_summary(res)
    print("\n已生成：")
    print(f"  {xls1}")
    print("    总分、分项、指标值、口径说明")
    print(f"  {xls2}")
    print("    逐章字数、对话占比、场景密度、人物、骤变标记 + 人物出场")
    print(f"  {xls3}")
    print("    问题清单 + 统计（✘ 必须改、⚠ 留意、· 看一眼）")
    print("\n改过章节表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def check_file(a):
    jump = parse_jump(a)
    f, sheet, recs, cols = load_book(a)
    res = analyze(recs, get_weights(a), jump)
    p = res["problems"]
    bad = [x for x in p if x["lv"] == "✘"]
    warn = [x for x in p if x["lv"] == "⚠"]
    info = [x for x in p if x["lv"] == "·"]
    print(f"检查：{f.name}（工作表「{sheet}」）{res['n_rows']} 行，有效章节 {res['n_valid']} 章")
    print(f"✘ {len(bad)} 条　⚠ {len(warn)} 条　· {len(info)} 条，共 {len(p)} 条\n")
    for x in p:
        where = f"第 {x['row']} 行" if x["row"] else "汇总"
        label = f"　{x['chap']}" if x["chap"] else ""
        print(f"  {x['lv']} {where}{label}：{x['what']}")
        print(f"      → {x['fix']}")
    if not p:
        print("  没发现问题。")
    print(f"\n汇总：{res['n_valid']} 章 {res['words_total']:,} 字　平均 {res['avg']:.0f} 字　"
          f"对话 {res['dialog_ratio'] * 100:.1f}%　场景 {res['scene_density']:.2f} 场/千字　"
          f"钩子 {res['hook_rate'] * 100:.1f}%　总分 {res['total']:.1f}（{res['grade']}）")
    return 0


def cmd_check(a):
    if getattr(a, "file", None):
        return check_file(a)
    print("内置例子自检（小说评分）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(row, no, title, words, dialog, scenes, people, hook=None):
        return {"row": row, "no_raw": str(no), "no": no, "title": title,
                "words_raw": str(words), "words": words,
                "dialog_raw": str(dialog), "dialog": dialog,
                "scenes_raw": str(scenes), "scenes": scenes,
                "people": [p for p in people.split("、") if p],
                "hook_raw": "" if hook is None else ("是" if hook else "否"), "hook": hook}

    print("\n例子 1：4 章都 2000 字，对话 35%，3 个场景，钩子全有")
    base = [
        R(2, 1, "雨夜", 2000, 700, 3, "林川、沈微", True),
        R(3, 2, "旧照片", 2000, 700, 3, "林川、沈微、老周", True),
        R(4, 3, "仓库", 2000, 700, 3, "林川、老周", True),
        R(5, 4, "谈判", 2000, 700, 3, "林川、沈微", True),
    ]
    r = analyze(base, DEFAULTS, 0.5)
    ok(r["words_total"] == 8000 and r["n_valid"] == 4, f"总字数 8000、有效 4 章（实际 {r['words_total']}、{r['n_valid']}）")
    ok(abs(r["avg"] - 2000) < 1e-9, f"平均 2000 字（实际 {r['avg']:.0f}）")
    ok(abs(r["dialog_ratio"] - 0.35) < 1e-9, f"对话占比 = 2800 ÷ 8000 = {r['dialog_ratio'] * 100:.1f}%（应 35.0%）")
    ok(abs(r["scene_density"] - 1.5) < 1e-9, f"场景密度 = 12 ÷ 8 = {r['scene_density']:.2f} 场/千字（应 1.50）")
    ok(r["hook_rate"] == 1.0 and r["hooked"] == 4, "钩子 4/4 = 100%")
    ok(r["counts"] == {"林川": 4, "沈微": 3, "老周": 2},
       f"人物出场：林川 4、沈微 3、老周 2（实际 {r['counts']}）")
    ok(abs(r["subs"]["length"] - 100) < 1e-9, "字数变异系数 0 → 字数稳定 100")
    ok(abs(r["subs"]["dialog"] - 100) < 1e-9, "对话 35% 在 30%–50% → 100")
    ok(abs(r["subs"]["scene"] - 100) < 1e-9, "场景密度 1.5 在 0.8–2.0 → 100")
    ok(abs(r["subs"]["people"] - 98.3) < 0.05,
       f"人物均衡 = 100 ×(0.5×1 + 0.5×均匀度 0.966) = {r['subs']['people']:.1f}（应 98.3）")
    ok(abs(r["total"] - 99.7) < 0.06 and r["grade"] == "优秀",
       f"总分 = 25+20+20+14.74+20 = {r['total']:.1f}，优秀（应 99.7）")
    ok(not r["problems"], "这份没有数据问题")

    print("\n例子 2：一章 1000 字、其余四章 3000 字，对话 10%，钩子全无")
    r2 = analyze([
        R(2, 1, "一", 1000, 100, 0, "林川", False),
        R(3, 2, "二", 3000, 300, 3, "林川", False),
        R(4, 3, "三", 3000, 300, 3, "林川", False),
        R(5, 4, "四", 3000, 300, 3, "林川", False),
        R(6, 5, "五", 3000, 300, 3, "林川", False),
    ], DEFAULTS, 0.5)
    ok(abs(r2["dialog_ratio"] - 0.1) < 1e-9, f"对话占比 = 1300 ÷ 13000 = {r2['dialog_ratio'] * 100:.1f}%（应 10.0%）")
    ok(abs(r2["subs"]["dialog"] - 0) < 1e-9, "对话 10% → 0 分")
    ok(abs(r2["cv"] - 0.3077) < 1e-3,
       f"1000 + 3000×4 → 平均 2600、标准差 800、变异系数 {r2['cv']:.3f}（应 0.308）")
    ok(abs(r2["subs"]["length"] - 65.0) < 0.05,
       f"变异系数 0.308 → 字数稳定 100 ×(0.6−0.308)/0.45 = {r2['subs']['length']:.1f}（应 65.0）")
    ok(abs(r2["scene_density"] - 12 / 13) < 1e-9 and abs(r2["subs"]["scene"] - 100) < 1e-9,
       f"场景密度 = 12 ÷ 13 = {r2['scene_density']:.2f}，在 0.8–2.0 → {r2['subs']['scene']:.1f} 分")
    ok(r2["subs"]["hook"] == 0, "钩子 0% → 0 分")
    ok(abs(r2["total"] - 51.2) < 0.06 and r2["grade"] == "待改",
       f"总分 = 16.25+0+20+15+0 = {r2['total']:.1f} → {r2['grade']}（应 51.2、待改）")

    print("\n例子 3：缺章、重号、标题重复")
    r3 = analyze([
        R(2, 1, "开端", 2000, 700, 3, "林川", True),
        R(3, 3, "承接", 2000, 700, 3, "林川", True),
        R(4, 3, "承接", 2000, 700, 3, "林川", True),
    ], DEFAULTS, 0.5)
    ok(any(p["lv"] == "⚠" and "缺章" in p["what"] and "第 2" in p["what"] for p in r3["problems"]),
       "1、3、3 → 报缺第 2 章")
    ok(any(p["lv"] == "✘" and "章节号重复" in p["what"] for p in r3["problems"]),
       "两个第 3 章 → 报 ✘ 重号")
    ok(any("标题重复" in p["what"] for p in r3["problems"]), "两行都叫「承接」→ 报标题重复")

    print("\n例子 4：字数 0、负数、对话比字数多、钩子标记不认识")
    r4 = analyze([
        R(2, 1, "空章", 0, 0, 0, "林川", True),
        R(3, 2, "负字", -50, 0, 0, "林川", True),
        R(4, 3, "反了", 1000, 1200, 2, "林川", None),
    ], DEFAULTS, 0.5)
    ok(any(p["lv"] == "✘" and "为 0 或负" in p["what"] for p in r4["problems"]), "字数 0 → ✘")
    ok(any(p["lv"] == "✘" and "比本章字数" in p["what"] for p in r4["problems"]),
       "对话字数 1200 > 字数 1000 → ✘")
    ok(r4["n_valid"] == 1 and r4["words_total"] == 1000,
       f"0 和负数的行不计入统计（有效 {r4['n_valid']} 章、{r4['words_total']} 字）")

    print("\n例子 5：相邻章节字数骤变（阈值 50%）")
    r5 = analyze([
        R(2, 1, "长", 3000, 900, 3, "林川", True),
        R(3, 2, "短", 1200, 400, 1, "林川", True),
        R(4, 3, "又长", 3300, 1000, 4, "林川", True),
    ], DEFAULTS, 0.5)
    ok(any("骤降" in p["what"] and "-60.0%" in p["what"] for p in r5["problems"]), "3000 → 1200 报骤降 −60%")
    ok(any("骤升" in p["what"] and "+175.0%" in p["what"] for p in r5["problems"]), "1200 → 3300 报骤升 +175%")
    r5b = analyze([
        R(2, 1, "长", 3000, 900, 3, "林川", True),
        R(3, 2, "短", 2000, 600, 3, "林川", True),
    ], DEFAULTS, 0.5)
    ok(not any("骤" in p["what"] for p in r5b["problems"]), "差 33% 不报（没超过 50%）")

    print("\n例子 6：人物只出现一次")
    r6 = analyze([
        R(2, 1, "一", 2000, 700, 3, "林川、陈九", True),
        R(3, 2, "二", 2000, 700, 3, "林川、沈微", True),
        R(4, 3, "三", 2000, 700, 3, "林川、沈微", True),
    ], DEFAULTS, 0.5)
    ok(any(p["lv"] == "·" and "只出现一次" in p["what"] and "陈九" in p["what"] for p in r6["problems"]),
       "陈九只在一章 → 报 · 人物只出现一次")

    print("\n例子 7：权重和不是 1 要报出来，分数按比例归一")
    w = {"length": 0.3, "dialog": 0.3, "scene": 0.3, "people": 0.3, "hook": 0.3}
    r7 = analyze(base, w, 0.5)
    ok(any("权重和" in p["what"] for p in r7["problems"]), "五个 0.3（和 1.5）→ 报权重和不为 1")
    ok(abs(sum(r7["weights"].values()) - 1) < 1e-9, "归一后权重和 = 1")
    ok(r7["total"] > 0 and r7["total"] <= 100, f"分数仍在 0–100（{r7['total']:.1f}）")
    ok(abs(r7["total"] - 99.7) < 0.06, f"五项权重都 0.3（归一成 0.2）→ 总分 {r7['total']:.1f}（应 99.7）")
    try:
        analyze(base, {"length": -0.1, "dialog": 0.5, "scene": 0.3, "people": 0.15, "hook": 0.15}, 0.5)
        ok(False, "负权重要报错")
    except hk.UserError:
        ok(True, "负权重 → 报错退出 2")

    print("\n例子 8：分档")
    for s, g in ((86, "优秀"), (80, "良好"), (70, "合格"), (55, "待改"), (40, "问题多")):
        ok(grade_of(s) == g, f"{s} 分 → {g}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：字数与均值、对话占比、场景密度、人物分布、钩子、骤变、缺章、重号、"
          "标题重复、0 和负数、权重归一、分档都对。")
    return 0


SAMPLE_ROWS = [
    # (章节号, 标题, 字数, 对话字数, 场景数, 出场人物, 钩子, 备注)
    (1, "雨夜来客", 3120, 1180, 4, "林川、沈微、老周", "是", ""),
    (2, "旧照片", 2980, 1050, 3, "林川、沈微", "是", ""),
    (3, "城南仓库", 3250, 1120, 4, "林川、老周、陈九", "是", ""),
    (4, "谈判", 3060, 1520, 3, "林川、沈微、顾北", "否", ""),
    (5, "暗流", 2880, 980, 3, "林川、沈微", "是", ""),
    (6, "失约", 3180, 1100, 4, "林川、老周", "是", ""),
    (7, "账本", 2940, 960, 3, "林川、沈微、顾北", "是", ""),
    (9, "夜访", 3020, 1080, 4, "林川、沈微", "是", "故意留问题：跳过了第 8 章"),
    (10, "断线", 3100, 1140, 3, "林川、沈微", "是", ""),
    (11, "低谷", 1180, 320, 1, "林川", "否", "故意留问题：比上一章少 62%，对话只占 27%"),
    (12, "转机", 3300, 1200, 4, "林川、沈微、老周", "是", ""),
    (12, "转机（补写）", 3250, 1150, 3, "林川、沈微", "是", "故意留问题：章节号和第 12 章重了"),
    (13, "暗流", 3050, 1000, 4, "林川、顾北", "否", "故意留问题：标题和第 5 章重复"),
    (14, "摊牌", 3400, 1350, 4, "林川、沈微、顾北、苏姐", "是", ""),
    (15, "旧账", 2960, 900, 3, "林川、老周", "是", ""),
    (16, "归途", 3080, 1010, 3, "林川、沈微", "是", ""),
    (17, "空章", 0, 0, 0, "林川", "待定", "故意留问题：字数 0、钩子标记写了「待定」"),
    (18, "重启", 3150, 1120, 4, "林川、沈微、老周", "是", ""),
    (19, "交割", 3020, 980, 3, "林川、沈微、顾北", "是", ""),
    (20, "尾声", 2860, 940, 2, "林川、沈微、老周", "是", ""),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "章节表.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "章节表.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "章节表"
    ws["A1"] = "章节表（示例，篇名、人物都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["章节号", "标题", "字数", "对话字数", "场景数", "出场人物", "钩子标记", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([9, 16, 9, 11, 9, 26, 10, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "20 行、19 个不同章节号，一个 3 万字左右的短篇骨架；人名、情节都是编的。",
        "缺章 1 处：第 8 章跳过去了（表里从 7 直接到 9）。",
        "重号 1 处：第 12 章出现两次（一行是「转机」，一行是「转机（补写）」）。",
        "标题重复 1 处：第 5 章和第 13 章都叫「暗流」。",
        "字数异常 1 行：第 17 章字数 0，钩子标记写了「待定」（不在 是/否 里）。",
        "字数骤变 2 处：第 11 章 3100→1180（-62%），第 12 章 1180→3300（+180%）。",
        "人物只出现一次：陈九（第 3 章）、苏姐（第 14 章）。",
        "跑 score 章节表.xlsx 看评分表和问题清单；跑 check 章节表.xlsx 只看问题。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 84

    wb.save(str(out))
    print(f"已存：{out}（章节表 20 行 + 说明）")
    print("故意留的：缺第 8 章、第 12 章重号、第 5/13 章同名、第 17 章字数 0 且钩子标记不认识、"
          "第 11 章骤降第 12 章骤升、陈九和苏姐只出现一次。")
    print("\n接着跑：score 章节表.xlsx")
    print("　　　　check 章节表.xlsx　（只看问题）")
    print("　　　　check　（内置例子自检）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    try:
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pf.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def wargs(c):
        c.add_argument("--w-length", type=float, default=DEFAULTS["length"],
                       help="字数稳定的权重，默认 0.25")
        c.add_argument("--w-dialog", type=float, default=DEFAULTS["dialog"],
                       help="对话比例的权重，默认 0.2")
        c.add_argument("--w-scene", type=float, default=DEFAULTS["scene"],
                       help="场景密度的权重，默认 0.2")
        c.add_argument("--w-people", type=float, default=DEFAULTS["people"],
                       help="人物均衡的权重，默认 0.15")
        c.add_argument("--w-hook", type=float, default=DEFAULTS["hook"],
                       help="钩子占比的权重，默认 0.2")

    c = s.add_parser("score", help="算分项、打总分、出评分表、章节明细、问题清单")
    c.add_argument("file", help="章节表（xlsx/csv）")
    c.add_argument("--sheet", help="章节表在 Excel 的第几张表")
    c.add_argument("--jump", default="0.5", help="相邻章节字数差超过多少算骤变，默认 0.5（50%%）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    wargs(c)

    c = s.add_parser("check", help="不带文件时自检算法；带文件时检查章节表")
    c.add_argument("file", nargs="?", help="要检查的章节表（可省）")
    c.add_argument("--sheet", help="章节表在 Excel 的第几张表")
    c.add_argument("--jump", default="0.5", help="相邻章节字数差超过多少算骤变，默认 0.5")
    wargs(c)

    c = s.add_parser("sample", help="造示例章节表：20 行，含缺章、重号、同名、0 字、骤变")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"score": cmd_score, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
