"""商标起名·近似自查：按卖的东西、做的服务找出要注册的尼斯分类（45 类），列出核心类和建议一起注册的类、官费和流程；本机检查候选商标名——禁用词、地名、商品通用名称和描述性用语、和知名品牌字形读音近似、热门字、谐音、生僻字，出自查表 Excel。不联网，不能代替商标局的近似查询，只作参考。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import cn_rules as R
import hk_route as hk
import tm_data as D

FEE, FEE_ITEM, ITEMS = 270, 27, 10  # 网上申请：每类 270 元含 10 个商品或服务，超过的每个 27 元
FAMOUS = sorted({x for x in R.FAMOUS + D.FAMOUS_EXTRA if not re.fullmatch(r"[A-Za-z0-9&\-]+", x)}, key=len, reverse=True)
FAMOUS_EN = sorted({re.sub(r"[^a-z0-9]", "", x.lower()) for x in D.FAMOUS_EN + [x for x in R.FAMOUS + D.FAMOUS_EXTRA if re.fullmatch(r"[A-Za-z0-9&\-]+", x)]})
GENERIC = sorted(set(D.GENERIC_EXTRA + [w for k in D.KW for w in k[0].split("|") if len(w) >= 2]), key=len, reverse=True)
PLACES = sorted(set(R.PROVINCES + R.CITIES), key=len, reverse=True)
COUNTRY = "美国|日本|英国|法国|德国|韩国|俄罗斯|意大利|澳大利亚|加拿大|新加坡|瑞士|泰国|越南|印度|西班牙|荷兰|瑞典|丹麦|挪威|芬兰|希腊|埃及|巴西|墨西哥|联合国|欧盟|北约"


# ---------- 类别 ----------

def match_goods(text):
    """卖什么 → [(关键词, 核心[(类, 说明)], 建议[(类, 说明)])]"""
    out = []
    for kw, core, extra in D.KW:
        m = re.search(kw, text, re.I)
        if m:
            out.append((m[0], core, extra))
    return out


def plan_classes(goods, classes=None):
    """合并成 {类: (级别, 说明)}，级别 核心 / 建议"""
    res = {}
    hits = match_goods(goods) if goods else []
    for _, core, extra in hits:
        for c, why in core:
            if c not in res or res[c][0] != "核心":
                res[c] = ("核心", why)
            elif why not in res[c][1]:
                res[c] = ("核心", res[c][1] + "；" + why)
        for c, why in extra:
            if c not in res:
                res[c] = ("建议", why)
    if goods and hits and 35 not in res:
        res[35] = ("建议", "广告、网店、加盟招商；做品牌一般都会加这一类")
    for c in classes or []:
        res[c] = ("核心", res.get(c, ("", D.CLS[c][1]))[1])
    return dict(sorted(res.items(), key=lambda kv: (kv[1][0] != "核心", kv[0]))), hits


def parse_classes(s):
    if not s:
        return []
    out = []
    for p in re.split(r"[,，、\s]+", s.strip()):
        p = p.replace("类", "").replace("第", "")
        if not p:
            continue
        if not p.isdigit() or not 1 <= int(p) <= 45:
            raise hk.UserError(f"类别写 1～45 的数字，比如 --class 30,43，「{p}」不对")
        out.append(int(p))
    return out


def cmd_classes(a):
    if not a.words:
        print("尼斯分类 45 类（1～34 类是商品，35～45 类是服务）：")
        for n, t, d in D.CLASSES:
            print(f"  第 {n:>2} 类 {t}：{d}")
        print("\n按卖的东西找类别：classes 奶茶 / classes 宠物用品 网店")
        return 0
    text = " ".join(a.words)
    res, hits = plan_classes(text)
    if not hits:
        rough = [(n, t, d) for n, t, d in D.CLASSES if any(w in d or w in t for w in a.words)]
        if not rough:
            raise hk.UserError(f"没认出「{text}」属于哪一类：换个说法（比如 奶茶店、女装网店、少儿编程培训），或者跑 classes 看 45 类自己挑")
        print(f"「{text}」可能在这几类（按商品说明里的字找的，最好再核对）：")
        for n, t, d in rough:
            print(f"  第 {n} 类 {t}：{d}")
        return 0
    print(f"「{text}」认出：{'、'.join(h[0] for h in hits)}")
    show_plan(res)
    return 0


def show_plan(res):
    core = [(c, w) for c, (lv, w) in res.items() if lv == "核心"]
    extra = [(c, w) for c, (lv, w) in res.items() if lv == "建议"]
    print("\n必须注册（核心类）：")
    for c, w in core:
        print(f"  第 {c} 类 {D.CLS[c][0]}：{w}")
    if extra:
        print("\n建议一起注册（看预算，防止别人在相关类抢注）：")
        for c, w in extra:
            print(f"  第 {c} 类 {D.CLS[c][0]}：{w}")
    print("\n每一类里具体选哪些商品或服务，以《类似商品和服务区分表》为准；同一类里要把实际在卖的都选上。")


def cmd_plan(a):
    a.goods = " ".join(a.goods) if a.goods else None
    cls = parse_classes(a.classes)
    if not a.goods and not cls:
        raise hk.UserError("写上卖什么（--goods 奶茶 门店 网店）或者直接给类别（--class 30,43,35）")
    res, hits = plan_classes(a.goods or "", cls)
    if a.goods and not hits and not cls:
        raise hk.UserError(f"没认出「{a.goods}」属于哪一类：换个说法，或者先跑 classes 看 45 类，用 --class 指定")
    pick = [c for c, (lv, _) in res.items() if lv == "核心" or a.all]
    print(f"商标「{a.name}」" if a.name else "注册方案", end="")
    print(f"（{a.goods}）" if a.goods else "")
    show_plan(res)
    n_item = max(1, a.items)
    per = FEE + max(0, n_item - ITEMS) * FEE_ITEM
    print(f"\n官费（自己在网上申请）：每类 {FEE} 元，含 {ITEMS} 个商品或服务，超过的每个加 {FEE_ITEM} 元。")
    print(f"  按每类 {n_item} 个算：核心 {len(pick)} 类约 {per * len(pick)} 元" +
          (f"；核心加建议共 {len(res)} 类约 {per * len(res)} 元" if len(res) > len(pick) else ""))
    print("  找代理机构的另收代理费，各家不一样；官费以国家知识产权局公布的为准。")
    print("\n大致流程：提交申请 → 形式审查（约 1 个月发受理通知）→ 实质审查 → 初审公告 3 个月（没人异议）→ 注册公告、发证；"
          "顺利的话一般 7～12 个月左右。被驳回可以在收到通知 15 日内申请复审。")
    print("要准备：个人申请要有个体工商户营业执照（或者农村承包经营合同），公司用营业执照；商标图样（纯文字也行）；身份证明。")
    print("\n注册前先做两件事：")
    print("  1. 名字本机先查一遍：check 名字1 名字2 --goods " + (a.goods or "卖的东西"))
    print("  2. 到国家知识产权局「中国商标网」的商标近似查询，按上面的类别逐类查有没有相同、近似的在先商标")
    if a.xlsx is not None:
        p = save_plan(res, a)
        print(f"\n注册清单：{p}")
    return 0


# ---------- 检查名字 ----------

def py_bare(s):
    return " ".join(R.bare(x) for x in R.py(s))


def edit1(a, b):
    """同长度只差一个"""
    return len(a) == len(b) and sum(x != y for x, y in zip(a, b)) == 1


def lev(a, b):
    m, n = len(a), len(b)
    d = list(range(n + 1))
    for i in range(1, m + 1):
        prev, d[0] = d[0], i
        for j in range(1, n + 1):
            cur = d[j]
            d[j] = min(d[j] + 1, d[j - 1] + 1, prev + (a[i - 1] != b[j - 1]))
            prev = cur
    return d[n]


def famous_hits(name):
    """返回 [(级别, 问题, 说明)]"""
    out = []
    cn = re.sub(r"[^一-鿿]", "", name)
    en = re.sub(r"[^a-z0-9]", "", name.lower())
    seen = set()
    if cn:
        pn = py_bare(cn)
        for f in FAMOUS:
            if f in seen:
                continue
            why = None
            pure = bool(re.fullmatch(r"[一-鿿]+", f))
            if cn == f:
                why = ("✘", f"和知名品牌「{f}」相同")
            elif f in cn and len(f) >= 3:
                why = ("✘", f"包含知名品牌「{f}」")
            elif f in cn:
                why = ("⚠", f"包含知名品牌「{f}」")
            elif cn in f and len(cn) >= 2 and len(cn) >= len(f) - 1:
                why = ("✘", f"是知名品牌「{f}」的一部分")
            elif pure and len(cn) >= 2 and py_bare(f) == pn:
                why = ("✘", f"和知名品牌「{f}」读音相同")
            elif pure and len(f) >= 3 and edit1(cn, f):
                why = ("✘", f"和知名品牌「{f}」只差一个字")
            elif pure and len(f) >= 3 and len(cn) == len(f) and sum(x != y for x, y in zip(pn.split(), py_bare(f).split())) == 1:
                why = ("⚠", f"和知名品牌「{f}」读音很像")
            elif pure and len(f) >= 3 and sorted(cn) == sorted(f):
                why = ("✘", f"是知名品牌「{f}」换了字的顺序")
            if why:
                seen.add(f)
                out.append((why[0], why[1], "知名商标跨类保护，近似的容易被驳回、被异议，用了还可能侵权；这种名字别用" if why[0] == "✘" else
                            "名字里带着知名品牌，审查时容易被认为近似、借别人的名气；就算这两个字在你的名字里是别的意思，也要在官方查询里重点核对"))
            if len(out) >= 3:
                break
    if len(en) >= 3:
        for f in FAMOUS_EN:
            if en == f or (len(f) >= 4 and f in en) or (len(f) >= 4 and len(en) >= 4 and lev(en, f) <= 1):
                out.append(("✘", f"英文和知名品牌「{f}」相同或近似", "知名商标跨类保护，近似的容易被驳回、被异议"))
                break
    return out


def check_name(name, goods=""):
    """返回 [(级别, 问题, 说明)]，级别 ✘ / ⚠"""
    out = []
    s = re.sub(r"\s+", "", name)
    cn = re.sub(r"[^一-鿿]", "", s)
    for pat, lv, tip in D.TM_BAD + D.CERT:
        m = re.search(pat, s)
        if m:
            out.append((lv, f"有「{m[0]}」", tip))
    m = re.search(COUNTRY, s)
    if m:
        out.append(("✘", f"有外国国名或国际组织名「{m[0]}」", "和外国国家名称、国际组织名称相同或近似的不能注册（商标法第十条）"))
    place = next((p for p in PLACES if p in cn), None)
    if place:
        if re.fullmatch(place + r"(?:省|市|自治区)?", cn):
            out.append(("✘", f"就是地名「{place}」", "县级以上行政区划的地名不能做商标（商标法第十条第二款）"))
        else:
            out.append(("⚠", f"含地名「{place}」", "地名放在商标里容易被认为表示产地、让人误认，经常被驳回；能换就换"))
    fp = next((p for p in D.FOREIGN_PLACES if p in cn), None)
    if fp:
        out.append(("✘" if cn == fp else "⚠", f"含外国地名「{fp}」", "公众知晓的外国地名不能做商标；用在商品上还可能被认为产地误导"))
    rest = cn
    gen = [w for w in GENERIC if w in rest]
    for w in gen:
        rest = rest.replace(w, "")
    desc = [w for w in D.DESC if w in rest]
    for w in desc:
        rest = rest.replace(w, "")
    if cn and (gen or desc) and len(rest) == 0:
        out.append(("✘", "整个名字只是商品名称或者描述用语（" + "、".join(gen + desc) + "）", "直接表示商品名称、质量、原料、功能的，缺乏显著性，不能注册（商标法第十一条）"))
    elif desc:
        out.append(("⚠", f"有描述性用语「{'、'.join(desc)}」", "这部分不受保护，审查时只看剩下的部分；剩下的字要足够特别"))
    elif gen and len(rest) < 2 and cn:
        out.append(("⚠", f"有商品通用名称「{'、'.join(gen)}」", "通用名称不受保护，剩下的部分只有一个字，太弱，容易和别人近似"))
    out += famous_hits(s)
    if cn and len(cn) <= 3 and all(c in D.HOT for c in cn):
        out.append(("⚠", f"「{cn}」都是起名常用字", "这种组合大概率早有人注册，查的时候要特别仔细，最好换个少见的字"))
    if len(cn) == 1 and not re.search(r"[A-Za-z]", s):
        out.append(("⚠", "只有一个字", "单字商标在各类里几乎都被注册了，很难通过"))
    if len(cn) > 8:
        out.append(("⚠", f"有 {len(cn)} 个字", "太长不好记，二到四个字最好"))
    if re.fullmatch(r"[A-Za-z]{1,2}|\d+", s):
        out.append(("✘", "只有一两个字母或者纯数字", "缺乏显著性，一般不能注册"))
    if cn and len(set(cn)) == 1 and len(cn) >= 2:
        out.append(("⚠", "同一个字重复", "叠字很多人用过，容易近似"))
    for c in cn:
        if R.gb_level(c) == 2:
            out.append(("⚠", f"「{c}」是生僻字", "别人不会念、搜不到，不利于传播"))
    for w, bad in R.homophones(cn) if cn else []:
        out.append(("⚠", f"「{w}」念起来像「{bad}」", "寓意不好，换个字"))
    return out


def verdict(issues):
    if any(x[0] == "✘" for x in issues):
        return "✘ 不建议"
    if issues:
        return "⚠ 有风险"
    return "✔ 可以去查"


def names_from(items):
    out = []
    for x in items:
        p = Path(x).expanduser()
        if len(items) == 1 and p.suffix.lower() in (".txt", ".md") and p.exists():
            out += [re.sub(r"^\s*(?:[-*•]|\d+[.、)）])\s*", "", l).strip() for l in hk.read_text(p).splitlines()]
        else:
            out += [y for y in re.split(r"[,，、]", x)]
    out = [x.strip() for x in out if x.strip()]
    if not out:
        raise hk.UserError("给几个候选名字：check 名字1 名字2，或者一行一个名字的 txt")
    return list(dict.fromkeys(out))


def cmd_check(a):
    a.goods = " ".join(a.goods) if a.goods else None
    names = names_from(a.names)
    res, hits = plan_classes(a.goods or "", parse_classes(a.classes))
    rows = []
    for n in names:
        iss = check_name(n, a.goods or "")
        rows.append((n, iss, verdict(iss)))
    order = {"✔": 0, "⚠": 1, "✘": 2}
    rows.sort(key=lambda r: (order[r[2][0]], len([x for x in r[1] if x[0] == "⚠"])))
    for n, iss, v in rows:
        cn = re.sub(r"[^一-鿿]", "", n)
        pyn = " ".join(R.mark(x) for x in R.py(cn)) if cn else ""
        print(f"{v}  {n}" + (f"（{pyn}）" if pyn else ""))
        for lv, prob, tip in iss:
            print(f"    {lv} {prob}：{tip}")
    ok = [r[0] for r in rows if r[2][0] == "✔"]
    warn = [r[0] for r in rows if r[2][0] == "⚠"]
    print(f"\n{len(rows)} 个名字：✔ {len(ok)} 个、⚠ {len(warn)} 个、✘ {len(rows) - len(ok) - len(warn)} 个")
    if res:
        core = [c for c, (lv, _) in res.items() if lv == "核心"]
        print("要查的类别：" + "、".join(f"第 {c} 类" for c in core) + "（plan 看完整的注册方案）")
    print("本机只能查写法和明显的问题，查不到别人已经注册的商标。✔ 和 ⚠ 的名字要到国家知识产权局「中国商标网」"
          "的商标近似查询里，按类别逐个查文字、拼音、近似字，没有相同近似的再申请。")
    if a.xlsx is not None:
        p = save_check(rows, res, a)
        print(f"自查表：{p}（查完在「官方查询结果」那一列记下来）")
    return 1 if ok == [] and warn == [] else 0


# ---------- Excel ----------

def _wb():
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    return wb, Font, PatternFill, Alignment


def _head(ws, cols, widths, Font, PatternFill, Alignment):
    ws.append(cols)
    for i, w in enumerate(widths, 1):
        c = ws.cell(1, i)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2F5D8C")
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    ws.freeze_panes = "A2"


def save_check(rows, res, a):
    wb, Font, PatternFill, Alignment = _wb()
    ws = wb.active
    ws.title = "名字自查"
    _head(ws, ["候选名字", "拼音", "本机结论", "问题", "要查的类别", "官方查询结果", "备注"], [16, 18, 12, 60, 18, 24, 20], Font, PatternFill, Alignment)
    core = "、".join(str(c) for c, (lv, _) in res.items() if lv == "核心")
    fill = {"✔": "E2F0D9", "⚠": "FFF2CC", "✘": "F8CBAD"}
    for n, iss, v in rows:
        cn = re.sub(r"[^一-鿿]", "", n)
        ws.append([n, " ".join(R.mark(x) for x in R.py(cn)) if cn else "", v,
                   "\n".join(f"{lv} {p}：{t}" for lv, p, t in iss) or "本机没发现问题", core, "", ""])
        r = ws.max_row
        ws.cell(r, 3).fill = PatternFill("solid", fgColor=fill[v[0]])
        for c in range(1, 8):
            ws.cell(r, c).alignment = Alignment(vertical="top", wrap_text=True)
    if res:
        add_plan_sheet(wb, res, Font, PatternFill, Alignment)
    note = wb.create_sheet("说明")
    for line in ["本表是本机按写法做的初步自查，查不到别人已经注册的商标，只作参考。",
                 "✔、⚠ 的名字到国家知识产权局「中国商标网」的商标近似查询，按「要查的类别」逐类查文字、拼音和近似字。",
                 "查到相同或近似的在先商标（尤其同一类似群里的），就换名字。",
                 "知名品牌跨类保护：和大品牌相同、近似的，不论哪一类都别用。"]:
        note.append([line])
    note.column_dimensions["A"].width = 100
    p = hk.new_path(Path(a.xlsx).expanduser() if a.xlsx else Path.cwd() / "商标名自查.xlsx")
    wb.save(p)
    return p


def add_plan_sheet(wb, res, Font, PatternFill, Alignment):
    ws = wb.create_sheet("注册类别")
    _head(ws, ["类别", "类别名称", "核心 / 建议", "这个品牌在这一类要管的", "这一类常见商品或服务", "选了哪些商品（自己填）", "是否注册"],
          [8, 12, 12, 40, 44, 40, 10], Font, PatternFill, Alignment)
    for c, (lv, why) in res.items():
        ws.append([f"第 {c} 类", D.CLS[c][0], lv, why, D.CLS[c][1], "", "是" if lv == "核心" else ""])
        for k in range(1, 8):
            ws.cell(ws.max_row, k).alignment = Alignment(vertical="top", wrap_text=True)


def save_plan(res, a):
    wb, Font, PatternFill, Alignment = _wb()
    wb.remove(wb.active)
    add_plan_sheet(wb, res, Font, PatternFill, Alignment)
    ws = wb["注册类别"]
    n = ws.max_row
    ws.append([])
    ws.append(["", "", "每类商品数", max(1, a.items)])
    ws.append(["", "", "官费合计（元）", f'=COUNTIF(G2:G{n},"是")*({FEE}+MAX(0,D{n + 2}-{ITEMS})*{FEE_ITEM})'])
    for r in (n + 2, n + 3):
        ws.cell(r, 3).font = Font(bold=True)
    stem = f"商标注册清单_{a.name}" if a.name else "商标注册清单"
    p = hk.new_path(Path(a.xlsx).expanduser() if a.xlsx else Path.cwd() / f"{re.sub(r'[^0-9A-Za-z一-鿿_]', '', stem)}.xlsx")
    wb.save(p)
    return p


def doctor():
    import openpyxl
    import pypinyin
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}，pypinyin {pypinyin.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="tm.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("classes", help="看 45 个类别；写上卖的东西就找出对应类别")
    c.add_argument("words", nargs="*")
    c = s.add_parser("plan", help="注册方案：要注册的类别、官费、流程、材料")
    c.add_argument("--goods", nargs="+", help="卖什么、做什么服务，比如 奶茶 门店 网店")
    c.add_argument("--class", dest="classes", help="直接指定类别，比如 30,43,35")
    c.add_argument("--name", help="商标名字")
    c.add_argument("--items", type=int, default=10, help="每类选几个商品或服务，默认 10")
    c.add_argument("--all", action="store_true", help="官费按核心加建议的类别算")
    c.add_argument("--xlsx", nargs="?", const="", help="出注册清单 Excel")
    c = s.add_parser("check", help="检查候选商标名")
    c.add_argument("names", nargs="+")
    c.add_argument("--goods", nargs="+", help="卖什么，用来判断是不是商品通用名称、列要查的类别")
    c.add_argument("--class", dest="classes")
    c.add_argument("--xlsx", nargs="?", const="", help="出自查表 Excel")
    return hk.run(p, {"classes": cmd_classes, "plan": cmd_plan, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
