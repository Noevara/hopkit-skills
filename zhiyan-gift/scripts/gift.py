"""礼物推荐：按送给谁、什么场合、预算、对方喜欢什么，从内置礼物库挑礼物；核对送礼禁忌（谐音、场合、纪律、儿童安全）；
礼单（过年、员工福利、婚礼回礼）算合计、对预算、逐个查禁忌，出带公式的 Excel；各场合的讲究。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import csv
import re
import sys
from pathlib import Path

import hk_route as hk
import gift_rules as R

SAMPLE_ROWS = [
    ["姓名", "关系", "礼物", "单价", "数量", "备注"],
    ["张阿姨", "丈母娘", "真丝丝巾", 380, 1, ""],
    ["李叔叔", "岳父", "白酒礼盒", 600, 1, ""],
    ["王奶奶", "外婆", "保暖内衣", 300, 1, ""],
    ["小宇", "侄子", "小颗粒拼搭积木", 299, 1, "2岁"],
    ["陈老师", "班主任", "购物卡", 500, 1, ""],
    ["刘总", "客户", "茶叶礼盒", 800, 2, ""],
    ["周姐", "同事", "复古闹钟", 120, 1, ""],
    ["孙浩", "兄弟", "威士忌", 400, 1, ""],
    ["小雨", "闺蜜", "", "", 1, "还没想好"],
]


def show(issues, indent="  "):
    for lv, msg, tip in issues:
        print(f"{indent}{lv} {msg}" + (f"：{tip}" if tip else ""))


def price_text(it):
    return f"¥{it['lo']}–{it['hi']}" if it["lo"] else (f"¥0–{it['hi']}" if it["hi"] else "不花钱")


def age_from(s):
    m = re.search(r"(\d{1,2})\s*(?:岁|周岁)", s or "")
    if m:
        return int(m[1])
    m = re.search(r"(\d{1,2})\s*个月", s or "")
    return 0 if m else None


# ---------------------------------------------------------------- 推荐

def pick(who, occ, budget, likes, avoid, age, note, n):
    rows = []
    for idx, it in enumerate(R.LIB):
        if who and not R.who_match(it, who):
            continue
        if who in ("童", "婴") and age is not None and it["age"] and not (it["age"][0] <= age <= it["age"][1]):
            continue
        if any(a and a in it["name"] for a in avoid):
            continue
        if occ in R.STRICT_OCC and not (occ in it["occ"].split(",") or (it["occ"] == "*" and it["kind"] == "心意")):
            continue
        if any(x[0] == "✘" for x in R.taboo(it["name"], who, occ, age, note)):
            continue
        sc = 0.0
        if occ:
            if it["occ"] != "*" and occ in it["occ"].split(","):
                sc += 4
            elif it["occ"] != "*":
                sc -= 4
        for lk in likes:
            if lk and (lk in it["likes"] or lk in it["name"]):
                sc += 5
        if budget:
            lo, hi = it["lo"], it["hi"]
            if lo <= budget <= hi:
                sc += 4
            elif hi < budget:
                r = hi / budget
                sc += 3 if r >= .6 else 1 if r >= .35 else -4
            elif lo <= budget * 1.2:
                sc += 1
            else:
                continue
        rows.append((sc, idx, it))
    rows.sort(key=lambda x: (-x[0], x[1]))
    heart = [it for sc, _, it in rows if it["kind"] == "心意"][:2]
    pool = [(sc, it) for sc, _, it in rows if not (it["kind"] == "心意" and (not budget or budget >= 150))]
    main = []
    if pool:
        top = pool[0][0]
        good = [(sc, it) for sc, it in pool if sc >= top - 3]
        while good and len(main) < n:
            seen = set()
            for sc, it in list(good):
                if it["kind"] in seen:
                    continue
                seen.add(it["kind"])
                main.append(it)
                good.remove((sc, it))
                if len(main) >= n:
                    break
        for sc, it in pool:
            if len(main) >= n:
                break
            if sc >= min(top - 6, 1) and it not in main:
                main.append(it)
    return main, [h for h in heart if h not in main]


def cmd_ideas(a):
    who = R.who_code(a.to, a.gender) if a.to else None
    occ = R.occ_code(a.occasion) if a.occasion else None
    age = a.age if a.age is not None else age_from(a.note)
    likes = [x for x in re.split(r"[,，、\s]+", a.likes or "") if x]
    avoid = [x for x in re.split(r"[,，、\s]+", a.avoid or "") if x]
    head = []
    if who:
        head.append(f"送给{a.to}" + (f"（{a.age} 岁）" if a.age is not None else ""))
    if occ:
        head.append(occ)
    if a.budget:
        head.append(f"预算约 ¥{a.budget:g}")
    if likes:
        head.append("喜欢" + "、".join(likes))
    print("·".join(head) or "没写对象和场合，按通用的挑", end="\n\n")
    if occ == "白事":
        print("白事一般不送礼物：")
        for t in R.ETIQ["白事"]:
            print(f"  · {t}")
        return 0
    if who == "友":
        print("  提醒 写的是「朋友」：加 --gender 男 / 女 挑得更准\n")
    if who == "童" and age is None:
        print("  提醒 没写孩子几岁：加 --age，玩具按年龄挑，3 岁以下不能有小零件\n")
    main, heart = pick(who, occ, a.budget, likes, avoid, age, a.note or "", a.n)
    if not main and not heart:
        raise hk.UserError("没挑到合适的：预算放宽一点，或者去掉 --avoid、--likes 再试")
    for i, it in enumerate(main, 1):
        print(f"{i:>2}. {it['name']}　{price_text(it)}　{it['kind']}" + (f"\n    {it['why']}" if it["why"] else ""))
        show(R.taboo(it["name"], who, occ, age, a.note or ""), "    ")
    if heart:
        print("\n再配一份心意（花钱少，最打动人）：")
        for it in heart:
            print(f"  · {it['name']}　{price_text(it)}" + (f" — {it['why']}" if it["why"] else ""))
    notes = R.who_notes(who, a.budget)
    if notes:
        print("")
        show(notes)
    if occ in R.ETIQ:
        print(f"\n{occ}的讲究：")
        for t in R.ETIQ[occ]:
            print(f"  · {t}")
    print("\n价格是大概的市场价，以实际买的为准；挑中了可以用 check 再查一遍禁忌。")
    if a.xlsx:
        out = hk.new_path(Path(a.xlsx).expanduser().with_suffix(".xlsx"))
        write_ideas(out, head, main + heart, who, occ, age, a.note or "")
        print(f"Excel：{out}")
    return 0


def write_ideas(out, head, items, who, occ, age, note):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "礼物推荐"
    ws.append(["·".join(head)])
    ws["A1"].font = Font(bold=True, size=13)
    cols = ["序号", "礼物", "参考价", "类别", "为什么", "注意", "选这个", "实际价格", "在哪买"]
    ws.append(cols)
    for c in ws[2]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
    for i, it in enumerate(items, 1):
        warn = "；".join(m + (f"（{t}）" if t else "") for _, m, t in R.taboo(it["name"], who, occ, age, note))
        ws.append([i, it["name"], price_text(it), it["kind"], it["why"], warn, "", "", ""])
    for col, w in zip("ABCDEFGHI", (6, 30, 14, 8, 44, 36, 8, 10, 14)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=3):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


# ---------------------------------------------------------------- 核对

def cmd_check(a):
    who = R.who_code(a.to, a.gender) if a.to else None
    occ = R.occ_code(a.occasion) if a.occasion else None
    age = a.age if a.age is not None else age_from(a.note)
    bad = 0
    for g in a.gifts:
        iss = R.taboo(g, who, occ, age, a.note or "")
        print(f"【{g}】" + ("没发现忌讳" if not iss else ""))
        show(iss)
        bad += sum(1 for x in iss if x[0] == "✘")
    notes = R.who_notes(who, a.budget)
    if notes:
        print("")
        show(notes)
    if occ in R.ETIQ:
        print(f"\n{occ}的讲究：")
        for t in R.ETIQ[occ]:
            print(f"  · {t}")
    print(f"\n{bad} 个最好换掉。各地讲究不一样，「提醒」的看对方在不在意。")
    return 1 if bad else 0


def cmd_occasions(a):
    keys = [R.occ_code(a.occasion)] if a.occasion else list(R.ETIQ)
    for k in keys:
        if k not in R.ETIQ:
            print(f"{k}：没有特别的讲究，用 ideas --occasion {k} 看推荐。")
            continue
        print(f"【{k}】")
        for t in R.ETIQ[k]:
            print(f"  · {t}")
        print("")
    return 0


# ---------------------------------------------------------------- 礼单

H_NAME = ("姓名", "名字", "收礼人", "称呼", "送给")
H_REL = ("关系", "身份", "对象")
H_GIFT = ("礼物", "礼品", "送什么", "物品")
H_PRICE = ("单价", "价格", "金额", "预算", "价钱")
H_QTY = ("数量", "件数", "份数", "个数")
H_OCC = ("场合", "节日")
H_NOTE = ("备注", "说明")


def read_rows(f):
    suf = f.suffix.lower()
    if suf in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(f, read_only=True, data_only=True)
        rows = [["" if c is None else str(c).strip() for c in r] for r in wb.worksheets[0].iter_rows(values_only=True)]
        wb.close()
    elif suf == ".csv":
        rows = [[c.strip() for c in r] for r in csv.reader(hk.read_text(f).splitlines())]
    elif suf in (".txt", ".md", ".docx"):
        text = hk.read_text(f)
        rows = [[c.strip() for c in ln.strip().strip("|").split("|")] for ln in text.splitlines()
                if ln.strip().startswith("|") and not re.fullmatch(r"[\s|:\-]+", ln)]
        if not rows:
            rows = [re.split(r"\t|\s{2,}|[,，]", ln.strip()) for ln in text.splitlines() if ln.strip()]
    elif suf == ".xls":
        raise hk.UserError("老的 .xls 读不了，在 Excel 里另存为 .xlsx 再给")
    else:
        raise hk.UserError(f"{f.name} 不是 Excel、csv 或 txt")
    rows = [r for r in rows if any(c for c in r)]
    if len(rows) < 2:
        raise hk.UserError("礼单里没有内容：第一行写表头（姓名、关系、礼物、单价、数量、备注），下面一行一个人")
    return rows


def col(head, keys):
    for i, h in enumerate(head):
        if any(k in h for k in keys):
            return i
    return None


def num(s):
    m = re.search(r"\d+(?:\.\d+)?", str(s or "").replace(",", ""))
    return float(m[0]) if m else None


def cmd_plan(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".txt", ".md", ".docx", ".xls")
    rows = read_rows(f)
    head = [re.sub(r"\s", "", h) for h in rows[0]]
    ci = {k: col(head, v) for k, v in (("name", H_NAME), ("rel", H_REL), ("gift", H_GIFT), ("price", H_PRICE), ("qty", H_QTY),
                                       ("occ", H_OCC), ("note", H_NOTE))}
    if ci["gift"] is None:
        raise hk.UserError("表头里没有「礼物」这一列（姓名、关系、礼物、单价、数量、备注）")
    if ci["name"] is not None and ci["rel"] == ci["name"]:
        ci["rel"] = None
    gocc = R.occ_code(a.occasion) if a.occasion else None
    items, issues, seen, whos = [], [], {}, set()
    for rn, r in enumerate(rows[1:], 2):
        r = list(r) + [""] * (len(head) - len(r))
        g = lambda k: (r[ci[k]].strip() if ci[k] is not None else "")  # noqa: E731
        name, rel, gift, note = g("name") or f"第{rn}行", g("rel"), g("gift"), g("note")
        price, qty = num(g("price")), num(g("qty")) or 1
        occ = gocc
        if g("occ"):
            try:
                occ = R.occ_code(g("occ"))
            except hk.UserError:
                pass
        try:
            who = R.who_code(rel, None) if rel else None
        except hk.UserError:
            who = None
            if rel:
                issues.append(("提醒", f"{name}：关系「{rel}」没认出来", "禁忌只按礼物查"))
        if who == "友":
            who = "同"
        age = age_from(note)
        items.append({"name": name, "rel": rel, "gift": gift, "price": price, "qty": qty, "note": note, "who": who, "warn": []})
        if name in seen and not name.startswith("第"):
            issues.append(("提醒", f"{name} 写了两次（第 {seen[name]} 行和第 {rn} 行）", "是不是重复了"))
        seen.setdefault(name, rn)
        if not gift:
            items[-1]["warn"].append(("提醒", "还没定礼物", "用 ideas 命令挑"))
            issues.append(("提醒", f"{name}（{rel or '关系没写'}）还没定礼物", f"ideas --to {rel or '关系'}" + (f" --occasion {occ}" if occ else "") + " 挑一下"))
            continue
        if price is None:
            items[-1]["warn"].append(("提醒", "没写单价", ""))
            issues.append(("提醒", f"{name}：{gift} 没写单价", "合计里没算它"))
        for x in R.taboo(gift, who, occ, age, note):
            items[-1]["warn"].append(x)
            issues.append((x[0], f"{name}（{rel}）：{x[1]}", x[2]))
        if who in ("师", "医", "领", "客") and who not in whos:
            whos.add(who)
            for x in R.who_notes(who, price):
                issues.append((x[0], f"{name}：{x[1]}", x[2]))
    total = sum((it["price"] or 0) * it["qty"] for it in items)
    print(f"【{f.name}】{len(items)} 个人，合计 ¥{total:,.0f}" + (f"，预算 ¥{a.budget:,.0f}" if a.budget else ""))
    by = {}
    for it in items:
        k = it["rel"] or "没写关系"
        by.setdefault(k, [0, 0])
        by[k][0] += 1
        by[k][1] += (it["price"] or 0) * it["qty"]
    for k, (c, s) in sorted(by.items(), key=lambda x: -x[1][1]):
        print(f"  {k}：{c} 人，¥{s:,.0f}")
    if a.budget:
        if total > a.budget:
            issues.insert(0, ("✘", f"超预算 ¥{total - a.budget:,.0f}（合计 ¥{total:,.0f}，预算 ¥{a.budget:,.0f}）", "把最贵的几样换便宜一点的，或者几个人合送"))
        else:
            print(f"  还剩 ¥{a.budget - total:,.0f}")
    print("")
    if not issues:
        print("  没发现问题。")
    show(issues)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".xlsx") if a.out else f.with_name(f.stem + "-礼单.xlsx"))
    write_plan(out, items, a.budget, gocc)
    nbad = sum(1 for x in issues if x[0] == "✘")
    print(f"\nExcel：{out}（小计、合计、剩余是公式，改单价数量会自动重算；「买了」「送了」两列自己打勾）")
    print(f"{nbad} 个要改，{len(issues) - nbad} 个提醒。")
    return 1 if nbad else 0


def write_plan(out, items, budget, occ):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "礼单"
    cols = ["序号", "姓名", "关系", "礼物", "单价", "数量", "小计", "买了", "送了", "备注", "提醒"]
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
    red = PatternFill("solid", fgColor="F8CBAD")
    for i, it in enumerate(items, 1):
        r = i + 1
        warn = "；".join(m + (f"（{t}）" if t else "") for _, m, t in it["warn"])
        ws.append([i, it["name"], it["rel"], it["gift"], it["price"], it["qty"], f"=IFERROR(E{r}*F{r},0)", "", "", it["note"], warn])
        if any(x[0] == "✘" for x in it["warn"]):
            for c in ws[r]:
                c.fill = red
    last = len(items) + 1
    t = last + 1
    ws.cell(t, 4, "合计").font = Font(bold=True)
    ws.cell(t, 6, f"=SUM(F2:F{last})")
    ws.cell(t, 7, f"=SUM(G2:G{last})").font = Font(bold=True)
    if budget:
        ws.cell(t + 1, 4, "预算")
        ws.cell(t + 1, 7, budget)
        ws.cell(t + 2, 4, "剩余")
        ws.cell(t + 2, 7, f"=G{t + 1}-G{t}").font = Font(bold=True)
    for col_, w in zip("ABCDEFGHIJK", (6, 10, 10, 22, 9, 7, 10, 6, 6, 14, 48)):
        ws.column_dimensions[col_].width = w
    for row in ws.iter_rows(min_row=2):
        row[10].alignment = Alignment(wrap_text=True, vertical="top")
    for r in range(2, t + 3):
        ws.cell(r, 5).number_format = ws.cell(r, 7).number_format = "#,##0"
    if occ:
        ws.title = f"{occ}礼单"
    sh = "'" + ws.title + "'!"
    s2 = wb.create_sheet("按关系汇总")
    s2.append(["关系", "人数", "金额"])
    for c in s2[1]:
        c.font = Font(bold=True)
    rels = list(dict.fromkeys(it["rel"] for it in items if it["rel"]))
    for i, k in enumerate(rels, 2):
        s2.append([k, f"=COUNTIF({sh}C2:C{last},A{i})", f"=SUMIF({sh}C2:C{last},A{i},{sh}G2:G{last})"])
    s2.column_dimensions["A"].width = 12
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


def cmd_sample(a):
    from openpyxl import Workbook
    out = hk.new_path(Path(a.out).expanduser() / "礼单示例.xlsx" if a.out else Path("礼单示例.xlsx"))
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "礼单"
    for r in SAMPLE_ROWS:
        ws.append(r)
    wb.save(out)
    print(f"示例：{out}")
    print("一行一个人：姓名、关系（妈妈、岳父、同事、客户、老师……）、礼物、单价、数量、备注（孩子写几岁）。")
    print("试试：plan 礼单示例.xlsx --occasion 春节 --budget 4000")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print(f"礼物库 {len(R.LIB)} 样，禁忌规则 {len(R.TABOO)} 条，场合讲究 {len(R.ETIQ)} 个")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="gift.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ideas", help="挑礼物")
    c.add_argument("--to", help="送给谁：妈妈、女朋友、同事、客户、孩子……")
    c.add_argument("--occasion", help="场合：生日、纪念日、春节、探病、结婚……")
    c.add_argument("--budget", type=float, help="预算（元）")
    c.add_argument("--gender", help="写「朋友」时加：男 / 女")
    c.add_argument("--age", type=int, help="孩子几岁（新生儿写 0）")
    c.add_argument("--likes", help="对方喜欢什么：喝茶、数码、户外、美妆、读书……")
    c.add_argument("--avoid", help="不要的：已经有了的、对方不喜欢的")
    c.add_argument("--note", default="", help="其他情况：怀孕、糖尿病、过敏……")
    c.add_argument("--n", type=int, default=8, help="推荐几样")
    c.add_argument("--xlsx", help="另存成 Excel")
    c = s.add_parser("check", help="查一样或几样礼物有没有忌讳")
    c.add_argument("gifts", nargs="+")
    c.add_argument("--to")
    c.add_argument("--occasion")
    c.add_argument("--gender")
    c.add_argument("--age", type=int)
    c.add_argument("--budget", type=float)
    c.add_argument("--note", default="")
    c = s.add_parser("plan", help="礼单：合计、对预算、查禁忌，出 Excel")
    c.add_argument("file")
    c.add_argument("--occasion")
    c.add_argument("--budget", type=float)
    c.add_argument("--out")
    c = s.add_parser("occasions", help="各场合送礼的讲究")
    c.add_argument("occasion", nargs="?")
    c = s.add_parser("sample", help="礼单示例")
    c.add_argument("--out")
    return hk.run(p, {"ideas": cmd_ideas, "check": cmd_check, "plan": cmd_plan, "occasions": cmd_occasions, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
