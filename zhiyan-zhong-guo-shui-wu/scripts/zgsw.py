"""中国税务业务办理清单：读办理需求（事项、企业类型 个体/小规模/一般纳税人、所在地区、是否首次），
按内置事项库出办理部门、材料清单（分首次/非首次）、时限、线上/线下和前置事项；按前置依赖排
办理顺序（注销先清税、一般纳税人登记先新办登记）；查事项不在库、地区为空、企业类型不认识、
首次标记为空、前置缺失；出办理清单、材料清单、时间表三份 Excel。
只做办理清单和材料提示，不代办、不联网、不调模型，不是办事承诺。"""
from __future__ import annotations

import argparse
import csv
import difflib
import io
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("办理清单只按内置事项库和表里的需求整理：材料、时限、线上/线下入口各地有差异，"
            "以主管税务机关最新办事指南为准；这是清单参考，不是办事承诺，也不能代替实际办理。")

# 内置事项库。pre 是库内前置事项的 key；pre_note 写库外前置（比如清税）。
ITEMS = [
    {
        "key": "newreg", "name": "新办纳税人登记",
        "aliases": ("新办纳税人登记", "新办登记", "税务登记", "设立登记", "开业登记",
                    "新办企业登记", "新户报到", "报到"),
        "dept": "主管税务机关（办税服务厅或电子税务局）",
        "first": ["营业执照（副本）原件或加盖公章的复印件", "法定代表人（负责人）身份证件",
                  "经办人身份证件及授权委托书（委托办理时）", "公章",
                  "银行开户许可证或基本存款账户信息"],
        "again": ["营业执照（副本）", "经办人身份证件"],
        "limit": "领取营业执照后 30 日内；首次办税前办完",
        "channel": "线上：电子税务局「新办纳税人套餐」；线下：办税服务厅",
        "pre": [], "pre_note": "",
        "types_warn": {},
        "note": "新办套餐通常一并完成登记信息确认、财务会计制度备案和票种核定。",
    },
    {
        "key": "invoice", "name": "发票票种核定与申领",
        "aliases": ("发票票种核定与申领", "发票票种核定", "票种核定", "发票申领", "申领发票",
                    "发票领用", "领票", "领购发票", "票种"),
        "dept": "主管税务机关（办税服务厅或电子税务局）",
        "first": ["发票票种核定申请表", "营业执照（副本）", "经办人身份证件",
                  "发票专用章印模", "购票员身份信息"],
        "again": ["发票领用申请表", "经办人身份证件", "税控设备或数电票开票信息"],
        "limit": "票种核定即时办结；领用当场或邮寄，一般 1–3 个工作日",
        "channel": "线上：电子税务局申请核定和领用；线下：办税服务厅领票",
        "pre": ["newreg"], "pre_note": "",
        "types_warn": {},
        "note": "数电票推广地区不用税控设备，开票额度在电子税务局调整。",
    },
    {
        "key": "general", "name": "一般纳税人登记",
        "aliases": ("一般纳税人登记", "一般纳税人认定", "转一般纳税人", "小规模转一般纳税人",
                    "增值税一般纳税人登记"),
        "dept": "主管税务机关（办税服务厅或电子税务局）",
        "first": ["增值税一般纳税人登记表", "营业执照（副本）", "经办人身份证件"],
        "again": ["增值税一般纳税人登记表", "经办人身份证件及变更说明"],
        "limit": "年应税销售额超过 500 万元后 15 日内；未超标的可自愿申请，即时办结",
        "channel": "线上：电子税务局；线下：办税服务厅",
        "pre": ["newreg"], "pre_note": "",
        "types_warn": {},
        "note": "登记后按一般计税方法申报、可抵扣进项；除特殊情形外不能再转回小规模。",
    },
    {
        "key": "export", "name": "出口退税备案",
        "aliases": ("出口退税备案", "出口退免税备案", "出口退（免）税备案", "出口退税",
                    "退税备案", "免抵退备案"),
        "dept": "主管税务机关（出口退税管理部门）",
        "first": ["出口退（免）税备案表", "对外贸易经营者备案登记表或海关报关单位注册登记证书",
                  "银行开户信息", "营业执照（副本）"],
        "again": ["出口退（免）税备案变更表", "变更事项的证明材料"],
        "limit": "首次申报出口退（免）税前完成备案；备案变更后 30 日内",
        "channel": "线上：电子税务局或国际贸易单一窗口；线下：办税服务厅",
        "pre": ["newreg", "general"], "pre_note": "",
        "types_warn": {"个体": "个体工商户出口退税按当地口径办理，多数地区要求一般纳税人并取得进出口经营权",
                       "小规模": "出口退税备案通常要求一般纳税人并取得进出口经营权，先核对资格"},
        "note": "出口退（免）税申报单证按主管机关要求留存备查。",
    },
    {
        "key": "vat", "name": "增值税申报",
        "aliases": ("增值税申报", "增值税纳税申报", "申报增值税", "增值税及附加税费申报",
                    "报税", "零申报", "月度申报", "季度申报"),
        "dept": "主管税务机关（电子税务局）",
        "first": ["增值税及附加税费申报表", "附列资料（销项、进项明细）", "财务报表",
                  "发票数据（税控设备或数电票平台归集）"],
        "again": ["增值税及附加税费申报表", "附列资料", "财务报表"],
        "limit": "按月或按季申报，期满后 15 日内（节假日顺延）",
        "channel": "线上：电子税务局；线下：办税服务厅（特殊情况）",
        "pre": ["newreg"], "pre_note": "",
        "types_warn": {},
        "note": "小规模纳税人多为按季申报；没有收入也要零申报。",
    },
    {
        "key": "cit", "name": "企业所得税汇算",
        "aliases": ("企业所得税汇算", "企业所得税汇算清缴", "汇算清缴", "所得税汇算",
                    "企业所得税年度申报", "年度汇算", "汇算"),
        "dept": "主管税务机关（电子税务局）",
        "first": ["企业所得税年度纳税申报表（A 类或 B 类）", "年度财务报表",
                  "纳税调整项目明细表", "以前年度亏损弥补表（有亏损时）"],
        "again": ["企业所得税年度纳税申报表", "年度财务报表", "纳税调整项目明细表"],
        "limit": "次年 5 月 31 日前",
        "channel": "线上：电子税务局；线下：办税服务厅",
        "pre": ["newreg"], "pre_note": "",
        "types_warn": {"个体": "个体工商户缴个人所得税（经营所得），不做企业所得税汇算，请核对事项"},
        "note": "个体工商户、个人独资、合伙企业缴经营所得个税，不是企业所得税。",
    },
    {
        "key": "cancel", "name": "注销税务登记",
        "aliases": ("注销税务登记", "税务注销", "清税注销", "注销", "简易注销", "清税"),
        "dept": "主管税务机关（办税服务厅）",
        "first": ["清税申报表", "发票缴销资料（未用完的发票、税控设备）",
                  "最近一期申报表和财务报表", "税务登记证件（未换发多证合一的）"],
        "again": ["清税申报表", "发票缴销记录"],
        "limit": "一般 20 个工作日内办结；符合简易注销条件的即时办结",
        "channel": "线上：电子税务局「清税注销」；线下：办税服务厅",
        "pre": ["vat"],
        "pre_note": "先清税：结清税款、滞纳金、罚款，缴销发票和税控设备；有出口退税资格的还要先结清退税款。",
        "types_warn": {},
        "note": "注销后税号和登记信息不能恢复；有未申报、欠税的要先补齐。",
    },
    {
        "key": "correct", "name": "更正申报",
        "aliases": ("更正申报", "申报更正", "更正纳税申报", "改申报", "错报更正",
                    "申报错误更正"),
        "dept": "主管税务机关（电子税务局）",
        "first": ["更正申报表", "原申报表复印件", "更正说明（写明错在哪、怎么改）"],
        "again": ["更正申报表", "更正说明"],
        "limit": "发现错误后尽快办理；涉及补税的及时补缴，避免滞纳金",
        "channel": "线上：电子税务局「申报错误更正」；线下：办税服务厅",
        "pre": [], "pre_note": "原申报要先完成；没申报的不能更正，先补申报。",
        "types_warn": {},
        "note": "更正后可能补税或退税；跨年度更正可能影响汇算数据。",
    },
    {
        "key": "prefer", "name": "税收优惠备案",
        "aliases": ("税收优惠备案", "优惠备案", "减免税备案", "税收优惠", "备案优惠",
                    "税收减免备案"),
        "dept": "主管税务机关（电子税务局）",
        "first": ["税收优惠事项备案表或自行判别资料",
                  "相关资质或证明（高新证书、残疾人证、安置人数证明等）", "营业执照（副本）"],
        "again": ["优惠事项备案表或留存备查资料更新", "相关证明更新"],
        "limit": "首次享受前或申报时；多数优惠已改为自行判别、申报享受、资料留存备查",
        "channel": "线上：电子税务局；线下：办税服务厅",
        "pre": ["newreg"], "pre_note": "",
        "types_warn": {},
        "note": "优惠资格和口径以最新政策为准；留存备查资料一般保存 10 年。",
    },
    {
        "key": "cross", "name": "跨区域涉税事项报告",
        "aliases": ("跨区域涉税事项报告", "跨区域涉税", "跨区域经营", "外管证",
                    "外出经营证明", "异地施工报验", "报验登记"),
        "dept": "机构所在地和经营地主管税务机关",
        "first": ["跨区域涉税事项报告表", "跨区域经营合同（协议）复印件", "营业执照（副本）",
                  "经办人身份证件"],
        "again": ["跨区域涉税事项报告表", "新的经营合同（协议）复印件"],
        "limit": "跨区域经营前办理；报告有效期按合同期，项目结束要反馈",
        "channel": "线上：电子税务局「跨区域涉税事项报告」；线下：办税服务厅",
        "pre": ["newreg"], "pre_note": "",
        "types_warn": {},
        "note": "建筑安装、房地产等项目在经营地预缴税款，回机构所在地申报。",
    },
]

LIB = {it["key"]: it for it in ITEMS}
ALIAS_INDEX = sorted(((a, it["key"]) for it in ITEMS for a in it["aliases"]),
                     key=lambda x: -len(x[0]))

ETYPES = {
    "个体": ("个体", "个体工商户", "个体户", "个体经营"),
    "小规模": ("小规模", "小规模纳税人"),
    "一般纳税人": ("一般纳税人", "一般纳税", "一般纳税人企业"),
}

ALIASES = {
    "item": ("事项", "办理事项", "业务事项", "事项名称", "办税事项", "需求事项", "业务"),
    "etype": ("企业类型", "纳税人类型", "类型", "主体类型", "纳税人身份", "企业性质", "身份"),
    "region": ("所在地区", "地区", "所在地", "区域", "城市", "办理地区", "经营地", "注册地"),
    "first": ("是否首次", "首次", "是否首次办理", "首次办理", "新办", "是否首次办"),
}
ORDER = ["item", "etype", "region", "first"]
COL_NAME = {"item": "事项", "etype": "企业类型", "region": "所在地区", "first": "是否首次"}

FLAG_YES = ("是", "y", "yes", "true", "1", "√", "对", "首次", "第一次", "首办")
FLAG_NO = ("否", "n", "no", "false", "0", "×", "非首次", "不是", "再次", "已办", "办过")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s　]+", "", s)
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


def score_cols(cols):
    if "item" not in cols:
        return -1
    return len(cols) + (2 if "region" in cols else 0) + (2 if "etype" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ALIASES, ORDER)
        sc = score_cols(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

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


# ---------- 解析 ----------

def match_item(text):
    t = norm(text)
    if not t:
        return None
    for a, k in ALIAS_INDEX:
        if t == a:
            return k
    for a, k in ALIAS_INDEX:
        if a in t:
            return k
    return None


def suggest_item(text):
    t = str(text or "").strip()
    if not t:
        return []
    names = [it["name"] for it in ITEMS]
    return difflib.get_close_matches(t, names, n=2, cutoff=0.3)


def parse_etype(v):
    t = norm(v)
    if not t:
        return None
    for k, words in ETYPES.items():
        if t == k:
            return k
    for k, words in ETYPES.items():
        for w in words:
            if w in t:
                return k
    return None


def parse_first(v):
    t = norm(v)
    if not t:
        return None
    if t in FLAG_NO or "非首次" in t or "不是首次" in t:
        return False
    if t in FLAG_YES or "首次" in t:
        return True
    return None


def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        item = str(g("item") or "").strip()
        if item.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({
            "row": i + 1,
            "item": item,
            "etype_raw": str(g("etype") or "").strip(),
            "etype": parse_etype(g("etype")),
            "region": str(g("region") or "").strip(),
            "first_raw": str(g("first") or "").strip(),
            "first": parse_first(g("first")),
        })
    return out


# ---------- 办理逻辑 ----------

def depth_of(key, memo=None, stack=()):
    memo = {} if memo is None else memo
    if key in memo:
        return memo[key]
    if key in stack:
        return 0
    pres = LIB[key]["pre"]
    d = 0 if not pres else 1 + max(depth_of(p, memo, stack + (key,)) for p in pres)
    memo[key] = d
    return d


def guide(recs):
    problems, entries = [], []

    def add(lv, rec, item, field, what, fix):
        problems.append({"lv": lv, "row": rec["row"], "item": item or "",
                         "field": field, "what": what, "fix": fix})

    for rec in recs:
        key = match_item(rec["item"])
        item = LIB.get(key)
        name = item["name"] if item else rec["item"]
        e = {
            "row": rec["row"], "item_raw": rec["item"], "key": key,
            "name": name, "in_lib": item is not None,
            "etype_raw": rec["etype_raw"], "etype": rec["etype"],
            "region": rec["region"], "first_raw": rec["first_raw"], "first": rec["first"],
            "dept": item["dept"] if item else "待确认",
            "channel": item["channel"] if item else "待确认",
            "limit": item["limit"] if item else "待确认",
            "pre_text": "、".join(LIB[p]["name"] for p in item["pre"]) if item else "",
            "pre_note": item["pre_note"] if item else "",
            "note": item["note"] if item else "事项库没有这一项，材料和要求要问主管税务机关",
            "problems": [],
        }
        if not rec["item"]:
            add("✘", rec, "", "事项", "事项为空", "填要办的事项，比如 新办纳税人登记、增值税申报、注销税务登记")
        elif item is None:
            sug = suggest_item(rec["item"])
            hint = f"（相近的：{'、'.join(sug)}）" if sug else ""
            add("✘", rec, rec["item"], "事项", f"事项不在库：{rec['item']}{hint}",
                "换成事项库里的写法，或者按主管税务机关的办事指南人工确认")
        if not rec["region"]:
            add("⚠", rec, name, "地区", "所在地区为空", "填到区/县，比如 杭州市西湖区；线上入口和办理要求按地区有差别")
        if not rec["etype_raw"]:
            add("⚠", rec, name, "企业类型", "企业类型为空", "填 个体 / 小规模 / 一般纳税人")
        elif rec["etype"] is None:
            add("⚠", rec, name, "企业类型", f"企业类型不认识：{rec['etype_raw']}",
                "只能写 个体 / 小规模 / 一般纳税人；拿不准问会计")
        if not rec["first_raw"]:
            add("⚠", rec, name, "首次", "首次标记为空", "填 是（第一次办这个事项）或 否（办过）；材料清单按它选")
        elif rec["first"] is None:
            add("⚠", rec, name, "首次", f"首次标记不认识：{rec['first_raw']}", "填 是 / 否")

        if item and rec["etype"] in item["types_warn"]:
            add("⚠", rec, name, "企业类型", item["types_warn"][rec["etype"]],
                "核对事项是否适用；不适用的换成对应事项，比如个体改办个人所得税经营所得汇算")
        entries.append(e)

    # 前置：按「所在地区 + 企业类型」当成同一户的办理需求来比对
    groups = {}
    for e in entries:
        if e["key"] and e["region"] and e["etype"]:
            groups.setdefault((e["region"], e["etype"]), set()).add(e["key"])
    reported = set()
    for e in entries:
        if not e["key"] or not e["region"] or not e["etype"]:
            continue
        have = groups.get((e["region"], e["etype"]), set())
        for pk in LIB[e["key"]]["pre"]:
            if pk in have:
                continue
            mk = (e["region"], e["etype"], pk)
            if mk in reported:
                continue
            reported.add(mk)
            add("⚠", {"row": e["row"]}, e["name"], "前置事项",
                f"前置缺失：办理「{e['name']}」前要先办「{LIB[pk]['name']}」，本次需求没列，已排进时间表",
                f"按时间表先办{LIB[pk]['name']}；已经办过的忽略这一条")

    # 同一户同一事项的多行提示
    cnt = {}
    for e in entries:
        if e["key"]:
            cnt.setdefault((e["key"], e["region"], e["etype"]), []).append(e)
    for k, es in cnt.items():
        if len(es) > 1:
            add("·", {"row": es[1]["row"]}, es[0]["name"], "事项",
                f"同一事项登记了 {len(es)} 次", "合并成一条就行，机关不会因为写两遍办两次")

    # 办理任务：本次需求 + 前置补入，按前置深度排序
    tasks, order = {}, []

    def ensure(key, source, entry=None):
        if key not in tasks:
            it = LIB[key]
            tasks[key] = {"key": key, "name": it["name"], "source": source,
                          "rows": [], "regions": set(), "etypes": set(), "firsts": set(),
                          "dept": it["dept"], "channel": it["channel"], "limit": it["limit"],
                          "pre_text": "、".join(LIB[p]["name"] for p in it["pre"]),
                          "pre_note": it["pre_note"], "note": it["note"]}
            order.append(key)
        else:
            if source == "本次需求" and tasks[key]["source"] != "本次需求":
                tasks[key]["source"] = "本次需求"
        t = tasks[key]
        if entry is not None:
            t["rows"].append(entry["row"])
            if entry["region"]:
                t["regions"].add(entry["region"])
            if entry["etype"]:
                t["etypes"].add(entry["etype"])
            if entry["first"] is not None:
                t["firsts"].add(entry["first"])
        for pk in LIB[key]["pre"]:
            ensure(pk, "前置补入")

    for e in entries:
        if e["key"]:
            ensure(e["key"], "本次需求", e)

    task_list = []
    for k in order:
        t = dict(tasks[k])
        t["regions"] = "、".join(sorted(t["regions"])) or "—"
        t["etypes"] = "、".join(sorted(t["etypes"])) or "—"
        t["first"] = next(iter(t["firsts"])) if len(t["firsts"]) == 1 else None
        t["depth"] = depth_of(k)
        t["pre_count"] = len(LIB[k]["pre"])
        t["materials"] = material_rows(t)
        task_list.append(t)
    task_list.sort(key=lambda t: (t["depth"], order.index(t["key"])))

    # 事项库没有的，也放进时间表末尾，标「待确认」
    for e in entries:
        if e["key"]:
            continue
        task_list.append({
            "key": "", "name": e["name"] or "（事项为空）", "source": "本次需求（待确认）",
            "rows": [e["row"]], "regions": e["region"] or "—", "etypes": e["etype_raw"] or "—",
            "first": e["first"], "dept": "待确认", "channel": "待确认", "limit": "待确认",
            "pre_text": "—", "pre_note": "", "note": "事项库没有，按主管税务机关办事指南确认",
            "depth": 99, "pre_count": 0, "materials": [],
        })

    materials = []
    seq = 0
    for t in task_list:
        for m, how in t["materials"]:
            seq += 1
            materials.append({"seq": seq, "key": t["key"], "name": t["name"],
                              "item": m, "how": how, "source": t["source"]})

    mat_count = {t["key"]: len(t["materials"]) for t in task_list}
    pre_cnt = {t["key"]: t["pre_count"] for t in task_list}

    # 办理清单里每行对应的提示
    for e in entries:
        e["hints"] = "；".join(p["what"] for p in problems
                              if p["row"] == e["row"] and not (p["field"] == "前置事项"))
        pre_miss = [p["what"] for p in problems
                    if p["row"] == e["row"] and p["field"] == "前置事项"]
        if pre_miss:
            e["hints"] = "；".join(dict.fromkeys(([e["hints"]] if e["hints"] else []) + pre_miss))
        e["materials"] = mat_count.get(e["key"], 0)
        e["pre_count"] = pre_cnt.get(e["key"], 0)

    order_lv = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (p["row"] or 0, order_lv[p["lv"]]))
    counts = {lv: sum(1 for p in problems if p["lv"] == lv) for lv in ("✘", "⚠", "·")}
    return {"entries": entries, "tasks": task_list, "materials": materials,
            "problems": problems, "counts": counts}


def material_rows(task):
    """首次办 / 再次办选不同的材料；首次没填的两份都列出来，标待确认。"""
    key = task["key"]
    it = LIB[key]
    if task["first"] is True:
        return [(m, "首次办理") for m in it["first"]]
    if task["first"] is False:
        return [(m, "再次办理") for m in it["again"]]
    return ([(m, "首次办理") for m in it["first"]] +
            [(m, "再次办理（首次没填，两份都列出来）") for m in it["again"]])


# ---------- 排版 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F", "A") else 1 for ch in str(s))


def pad(s, n, right=False):
    k = max(n - dw(s), 0)
    return " " * k + str(s) if right else str(s) + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = border


def build_checklist(out, res, meta):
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

    head = ["序号", "行号", "事项", "企业类型", "所在地区", "首次办理", "办理部门", "办理方式",
            "时限", "前置事项", "材料数", "备注", "提示"]
    wb = Workbook()
    ws = wb.active
    ws.title = "办理清单"
    ws.append([f"税务业务办理清单（{len(res['entries'])} 条需求、{len(res['tasks'])} 个办理任务；"
               f"以主管机关最新办事指南为准）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center)

    for i, e in enumerate(res["entries"], 1):
        ws.append([i, e["row"], e["name"], e["etype_raw"], e["region"],
                   "" if e["first"] is None else ("是" if e["first"] else "否"),
                   e["dept"], e["channel"], e["limit"], e["pre_text"], e["materials"],
                   e["note"], e["hints"]])
        row = i + 3
        for j in range(1, len(head) + 1):
            ws.cell(row, j).border = box
            ws.cell(row, j).alignment = Alignment(vertical="top", wrap_text=(j in (7, 8, 9, 12, 13)))
        lvs = {p["lv"] for p in res["problems"] if p["row"] == e["row"]}
        fill = red if "✘" in lvs else (yellow if "⚠" in lvs else green)
        for j in range(1, len(head) + 1):
            ws.cell(row, j).fill = fill
    for j, w in enumerate([6, 6, 20, 12, 16, 9, 30, 38, 30, 22, 8, 40, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    ws2 = wb.create_sheet("按事项统计")
    head2 = ["事项", "需求条数", "涉及地区", "涉及企业类型", "前置数", "材料数"]
    ws2.append(head2)
    _head(ws2, 1, head2, head_fill, box, center)
    agg = {}
    for e in res["entries"]:
        k = e["name"]
        a = agg.setdefault(k, {"n": 0, "regions": set(), "etypes": set(), "mats": e["materials"]})
        a["n"] += 1
        if e["region"]:
            a["regions"].add(e["region"])
        if e["etype"]:
            a["etypes"].add(e["etype"])
    for i, (k, a) in enumerate(sorted(agg.items(), key=lambda kv: (-kv[1]["n"], kv[0])), 2):
        pre = get_pre_count(res, k)
        ws2.append([k, a["n"], "、".join(sorted(a["regions"])) or "—",
                    "、".join(sorted(a["etypes"])) or "—", pre, a["mats"]])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
    for j, w in enumerate([22, 10, 22, 18, 8, 8], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("说明")
    ws3["A1"] = "这份清单怎么来的"
    ws3["A1"].font = Font(bold=True, size=12)
    notes = [
        ("事项库", f"内置 {len(ITEMS)} 个常见事项：新办登记、票种核定、一般纳税人登记、出口退税备案、"
                   "增值税申报、企业所得税汇算、注销、更正申报、优惠备案、跨区域报告"),
        ("材料", "按「是否首次」选：首次办给全套材料，再次办只给变更或常用材料；首次没填的两份都列"),
        ("前置", "按「所在地区 + 企业类型」当成同一户的办理需求来比对；缺的前置会补进时间表"),
        ("顺序", "按前置依赖排：新办登记 → 票种核定 / 一般纳税人登记 / 增值税申报 → 出口退税备案 / 注销"),
        ("口径", "各地电子税务局入口、材料和时限有差异，以主管税务机关最新办事指南为准"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws3.cell(i, 1, k).font = Font(bold=True)
        ws3.cell(i, 2, v)
        ws3.cell(i, 1).border = box
        ws3.cell(i, 2).border = box
        ws3.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws3.column_dimensions["A"].width = 12
    ws3.column_dimensions["B"].width = 84

    wb.save(str(out))


def get_pre_count(res, name):
    return next((t["pre_count"] for t in res["tasks"] if t["name"] == name), 0)


def build_materials(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "材料清单"
    head = ["序号", "事项", "材料", "适用情形", "本次是否需要", "来源"]
    ws.append([f"办理材料清单（共 {len(res['materials'])} 项；原件/复印件要求以主管机关为准）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center)
    start = 4
    for i, m in enumerate(res["materials"]):
        need = "是" if "首次没填" not in m["how"] else "待确认（首次还是再次）"
        ws.append([m["seq"], m["name"], m["item"], m["how"], need, m["source"]])
        row = start + i
        for j in range(1, len(head) + 1):
            ws.cell(row, j).border = box
            ws.cell(row, j).alignment = Alignment(vertical="top", wrap_text=(j == 3))
    for j, w in enumerate([6, 22, 62, 30, 18, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("按事项汇总")
    head2 = ["事项", "来源", "首次办理材料数", "再次办理材料数"]
    ws2.append(head2)
    _head(ws2, 1, head2, head_fill, box, center)
    seen = {}
    for m in res["materials"]:
        if m["key"] not in seen:
            seen[m["key"]] = {"name": m["name"], "source": m["source"], "first": 0, "again": 0}
        if "首次办理" in m["how"]:
            seen[m["key"]]["first"] += 1
        else:
            seen[m["key"]]["again"] += 1
    for i, (k, v) in enumerate(seen.items(), 2):
        ws2.append([v["name"], v["source"], v["first"], v["again"]])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
    for j, w in enumerate([22, 14, 16, 16], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("说明")
    ws3["A1"] = "材料怎么选"
    ws3["A1"].font = Font(bold=True, size=12)
    notes = [
        "首次办理：第一次办这个事项，按全套材料准备。",
        "再次办理：之前办过，通常只要变更或常用材料；机关另有要求的按办事指南补。",
        "给了「带公章」「原件」字样的，带原件或加盖公章的复印件；电子税务局办理多为拍照上传。",
        "前置补入的事项，材料按首次办理列；已经办过的不用再准备。",
        "材料清单是参考，具体以主管税务机关最新办事指南为准。",
    ]
    for i, t in enumerate(notes, 3):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 86

    wb.save(str(out))


def build_schedule(out, res, meta):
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
    ws.title = "办理顺序"
    head = ["顺序", "事项", "来源", "前置事项", "时限", "办理方式", "办理部门", "适用地区",
            "企业类型", "材料数"]
    ws.append([f"办理时间表（按前置顺序排，共 {len(res['tasks'])} 个任务；"
               f"先办前置，再办本事项）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center)
    for i, t in enumerate(res["tasks"], 1):
        ws.append([i, t["name"], t["source"], t["pre_text"] or "—", t["limit"],
                   t["channel"], t["dept"], t["regions"], t["etypes"], len(t["materials"])])
        row = i + 3
        for j in range(1, len(head) + 1):
            ws.cell(row, j).border = box
            ws.cell(row, j).alignment = Alignment(vertical="top", wrap_text=(j in (5, 6, 7)))
        if t["source"] == "前置补入":
            for j in range(1, len(head) + 1):
                ws.cell(row, j).fill = green
    for j, w in enumerate([6, 22, 14, 24, 34, 40, 32, 18, 18, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("前置说明")
    head2 = ["事项", "前置事项", "前置说明"]
    ws2.append(head2)
    _head(ws2, 1, head2, head_fill, box, center)
    i = 2
    for t in res["tasks"]:
        if (t["pre_text"] and t["pre_text"] != "—") or t["pre_note"]:
            ws2.append([t["name"], t["pre_text"] or "—", t["pre_note"] or "按顺序先办前置事项"])
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).border = box
                ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            i += 1
    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 24
    ws2.column_dimensions["C"].width = 70

    ws3 = wb.create_sheet("说明")
    ws3["A1"] = "顺序怎么排的"
    ws3["A1"].font = Font(bold=True, size=12)
    notes = [
        "按前置依赖从浅到深排：没有前置的先办，依赖它的后办。",
        "新办纳税人登记 → 票种核定 / 一般纳税人登记 / 增值税申报 → 出口退税备案 / 注销税务登记。",
        "注销前要先清税：结清税款、滞纳金、罚款，缴销发票和税控设备。",
        "一般纳税人登记前要先做新办纳税人登记；出口退税备案通常还要求已登记一般纳税人。",
        "标绿的「前置补入」是本次需求没列、但按依赖必须先办的事项。",
        "时限是常见要求，节假日顺延；具体以主管税务机关最新口径为准。",
    ]
    for i, t in enumerate(notes, 3):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 86

    wb.save(str(out))


# ---------- 控制台 ----------

def build_overview(res, meta):
    c = res["counts"]
    print(f"需求 {len(res['entries'])} 条，办理任务 {len(res['tasks'])} 个"
          f"（其中前置补入 {sum(1 for t in res['tasks'] if t['source'] == '前置补入')} 个），"
          f"材料 {len(res['materials'])} 项；问题 ✘ {c['✘']}、⚠ {c['⚠']}、· {c['·']}")

    print("\n一、办理顺序")
    rows = []
    for i, t in enumerate(res["tasks"][:15], 1):
        rows.append([i, t["name"], t["source"], t["pre_text"] or "—",
                     t["limit"][:28] + ("…" if len(t["limit"]) > 28 else ""),
                     len(t["materials"])])
    if rows:
        print_table(["序", "事项", "来源", "前置", "时限", "材料数"], rows)
    if len(res["tasks"]) > 15:
        print(f"  （还有 {len(res['tasks']) - 15} 个，见时间表.xlsx）")

    print("\n二、按事项")
    agg = {}
    for e in res["entries"]:
        a = agg.setdefault(e["name"], {"n": 0, "mats": e["materials"], "regions": set()})
        a["n"] += 1
        if e["region"]:
            a["regions"].add(e["region"])
    rows = [[k, v["n"], "、".join(sorted(v["regions"])) or "—", v["mats"]]
            for k, v in sorted(agg.items(), key=lambda kv: (-kv[1]["n"], kv[0]))]
    if rows:
        print_table(["事项", "条数", "地区", "材料数"], rows)

    print(f"\n三、检查：✘ {c['✘']} 条，⚠ {c['⚠']} 条，· {c['·']} 条")
    for p in res["problems"][:12]:
        print(f"  {p['lv']} 第 {p['row']} 行 {p['item'] or '—'}　{p['what']}")
    if len(res["problems"]) > 12:
        print(f"  （还有 {len(res['problems']) - 12} 条，见办理清单「提示」列）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到办理需求表：表头里至少要有「事项」一列")
        name, rows = best[1]
    hrow, cols, sc = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到表头：至少要有「事项」，建议再有"
                           "「企业类型」「所在地区」「是否首次」；表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def cmd_guide(a):
    f, sheet, rows, hrow, cols = load_book(a)
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有办理需求；先跑 sample 看看表该怎么填")
    res = guide(recs)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "办理清单.xlsx")
    x2 = hk.new_path(out_dir / "材料清单.xlsx")
    x3 = hk.new_path(out_dir / "时间表.xlsx")
    meta = {"note": (f"数据来源：{f.name}（工作表「{sheet}」）；事项库 {len(ITEMS)} 项；"
                     "材料、时限、线上入口以主管税务机关最新办事指南为准。")}
    build_checklist(x1, res, meta)
    build_materials(x2, res, meta)
    build_schedule(x3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(COL_NAME[r] for r in ORDER if r in cols))
    build_overview(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    按事项的办理部门、方式、时限、前置、材料数和提示")
    print(f"  {x2}")
    print("    逐项材料清单，分首次/再次，标明是否需要")
    print(f"  {x3}")
    print("    按前置依赖排好的办理顺序 + 前置说明")
    print("\n材料按「是否首次」选；注销先清税、一般纳税人登记先新办登记。"
          "改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if not a.file:
        return self_check()
    f, sheet, rows, hrow, cols = load_book(a)
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有办理需求")
    res = guide(recs)
    c = res["counts"]
    print(f"体检：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(COL_NAME[r] for r in ORDER if r in cols))
    print(f"需求 {len(res['entries'])} 条；问题 ✘ {c['✘']}、⚠ {c['⚠']}、· {c['·']}")
    if not res["problems"]:
        print("\n没查出问题。")
        return 0
    print()
    for p in res["problems"]:
        print(f"{p['lv']} 第 {p['row']} 行 {p['item'] or '—'}　[{p['field']}] {p['what']}")
        print(f"    怎么改：{p['fix']}")
    need = [p for p in res["problems"] if p["lv"] == "✘"]
    if need:
        print(f"\n先改 {len(need)} 条 ✘ 的（事项不在库、事项为空），改完重跑 guide 出表。")
    else:
        print("\n没有 ✘ 的硬伤；⚠ 的地区、类型、首次和前置按实际再核一遍。")
    return 0


def self_check():
    """内置小例子自检：事项识别、前置顺序、材料分首次、缺项、类型提醒对不对"""
    print("内置例子自检（中国税务业务办理清单）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(row, item, etype, region, first):
        return {"row": row, "item": item, "etype_raw": etype, "etype": parse_etype(etype),
                "region": region, "first_raw": first, "first": parse_first(first)}

    print("\n例子 1：事项库完整")
    ok(len(ITEMS) == 10, f"事项库 10 项（实际 {len(ITEMS)}）")
    ok(len({it['key'] for it in ITEMS}) == len(ITEMS), "事项 key 不重复")
    bad = [it["name"] for it in ITEMS
           if not (it["dept"] and it["first"] and it["again"] and it["limit"] and it["channel"])]
    ok(not bad, f"每项都有办理部门、首次/再次材料、时限、办理方式{'；缺：' + '、'.join(bad) if bad else ''}")
    badpre = [(it["name"], p) for it in ITEMS for p in it["pre"] if p not in LIB]
    ok(not badpre, "前置事项都指向库内事项" + (f"；错：{badpre}" if badpre else ""))
    ok(all(len(it["first"]) >= len(it["again"]) for it in ITEMS), "首次材料不少于再次材料")

    print("\n例子 2：事项识别")
    cases = {"注销税务登记": "cancel", "税务登记": "newreg", "增值税申报": "vat",
             "更正申报": "correct", "外管证": "cross", "企业所得税汇算": "cit",
             "出口退税备案": "export", "发票票种核定与申领": "invoice",
             "一般纳税人登记": "general", "跨区域涉税事项报告": "cross",
             "税收优惠备案": "prefer", "新办纳税人登记": "newreg"}
    for text, want in cases.items():
        got = match_item(text)
        ok(got == want, f"「{text}」→ {got}（应 {want}）")

    print("\n例子 3：注销要先清税，前置自动补进时间表")
    r = guide([R(4, "注销税务登记", "一般纳税人", "杭州市西湖区", "否")])
    order = [t["key"] for t in r["tasks"]]
    ok("newreg" in order and "vat" in order and "cancel" in order,
       f"注销的任务链补了登记和申报：{' → '.join(order)}")
    ok(order.index("newreg") < order.index("vat") < order.index("cancel"),
       "顺序：新办登记 → 增值税申报 → 注销")
    ok(any("前置缺失" in p["what"] for p in r["problems"]), "本次需求没列前置 → 报前置缺失")
    ok(sum(1 for t in r["tasks"] if t["source"] == "前置补入") >= 2, "补入至少 2 个前置任务")

    print("\n例子 4：材料按首次 / 再次选")
    r = guide([R(4, "新办纳税人登记", "个体", "杭州市西湖区", "是")])
    mats = [m for m in r["materials"] if m["key"] == "newreg"]
    ok(len(mats) == 5, f"首次办理材料 5 项（实际 {len(mats)}）")
    r = guide([R(4, "新办纳税人登记", "个体", "杭州市西湖区", "否")])
    mats = [m for m in r["materials"] if m["key"] == "newreg"]
    ok(len(mats) == 2, f"再次办理材料 2 项（实际 {len(mats)}）")
    r = guide([R(4, "新办纳税人登记", "个体", "杭州市西湖区", "")])
    mats = [m for m in r["materials"] if m["key"] == "newreg"]
    ok(len(mats) == 7, f"首次没填 → 两份都列 7 项（实际 {len(mats)}）")
    ok(any("首次标记为空" in p["what"] for p in r["problems"]), "首次空 → 报首次标记为空")

    print("\n例子 5：事项不在库、地区空、类型不认识")
    r = guide([R(4, "房产税申报", "一般纳税人", "杭州市西湖区", "否")])
    ok(any("事项不在库" in p["what"] for p in r["problems"]), "「房产税申报」→ 事项不在库")
    r = guide([R(4, "增值税申报", "一般纳税人", "", "否")])
    ok(any("所在地区为空" in p["what"] for p in r["problems"]), "地区空 → 报地区为空")
    r = guide([R(4, "增值税申报", "合伙企业", "杭州市西湖区", "否")])
    ok(any("企业类型不认识" in p["what"] for p in r["problems"]), "「合伙企业」→ 类型不认识")
    r = guide([R(4, "", "", "", "")])
    ok(sum(1 for p in r["problems"] if p["lv"] == "✘") == 1, "事项空 → 报 1 条 ✘")

    print("\n例子 6：个体不做企业所得税汇算")
    r = guide([R(4, "企业所得税汇算", "个体", "杭州市西湖区", "否")])
    ok(any("个人所得税" in p["what"] for p in r["problems"]), "个体 + 企业所得税汇算 → 提示经营所得个税")

    print("\n例子 7：出口退税备案要一般纳税人资格")
    r = guide([R(4, "出口退税备案", "小规模", "杭州市西湖区", "是")])
    ok(any("一般纳税人" in p["what"] for p in r["problems"]), "小规模 + 出口退税 → 提示要一般纳税人")
    keys = [t["key"] for t in r["tasks"]]
    ok({"newreg", "general", "export"} <= set(keys), "时间表补了新办登记和一般纳税人登记")

    print("\n例子 8：同一户的前置齐全就不报缺失")
    r = guide([R(4, "新办纳税人登记", "一般纳税人", "杭州市西湖区", "是"),
               R(5, "一般纳税人登记", "一般纳税人", "杭州市西湖区", "是"),
               R(6, "增值税申报", "一般纳税人", "杭州市西湖区", "否")])
    ok(not any("前置缺失" in p["what"] for p in r["problems"]), "前置都列了 → 不报前置缺失")
    ok([t["key"] for t in r["tasks"]].index("newreg") < [t["key"] for t in r["tasks"]].index("general"),
       "新办登记排在一般纳税人登记前面")

    print("\n例子 9：已知事项的办理方式都在")
    r = guide([R(4, "增值税申报", "一般纳税人", "杭州市西湖区", "否"),
               R(5, "注销税务登记", "一般纳税人", "杭州市西湖区", "否")])
    ok(all("线上" in t["channel"] or "线下" in t["channel"] or "办税服务厅" in t["channel"]
           for t in r["tasks"]), "每个任务的办理方式都写了线上/线下")
    ok(all(t["limit"] for t in r["tasks"]), "每个任务都有时限")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：事项识别、前置顺序、注销先清税、材料分首次、事项不在库、地区空、"
          "类型不认识、首次空、个体所得税、出口退税资格都对。")
    return 0


SAMPLE_ROWS = [
    # (事项, 企业类型, 所在地区, 是否首次)
    ("新办纳税人登记", "个体", "杭州市西湖区", "是"),
    ("发票票种核定与申领", "个体", "杭州市西湖区", "是"),
    ("增值税申报", "个体", "杭州市西湖区", "否"),
    ("注销税务登记", "个体", "杭州市西湖区", "否"),
    ("一般纳税人登记", "小规模", "杭州市西湖区", "是"),
    ("出口退税备案", "一般纳税人", "杭州市西湖区", "是"),
    ("企业所得税汇算", "一般纳税人", "杭州市西湖区", "否"),
    ("跨区域涉税事项报告", "一般纳税人", "杭州市西湖区", "是"),
    ("税收优惠备案", "小规模", "杭州市滨江区", "否"),
    ("更正申报", "一般纳税人", "杭州市滨江区", "否"),
    ("房产税申报", "一般纳税人", "杭州市滨江区", "否"),
    ("增值税申报", "", "杭州市滨江区", ""),
    ("企业所得税汇算", "个体", "杭州市滨江区", "否"),
    ("一般纳税人登记", "小规模", "", "是"),
    ("增值税申报", "合伙企业", "杭州市余杭区", "否"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "办理需求.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "办理需求.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "办理需求"
    ws["A1"] = "税务业务办理需求（示例，地区和人名都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["事项", "企业类型", "所在地区", "是否首次"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([24, 14, 18, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "15 条需求，覆盖 10 个事项里的 9 个。",
        "第 1–4 行是同一户（西湖区个体）：新办登记、票种核定、增值税申报、注销，前置齐全。",
        "第 5 行一般纳税人登记：这一户没列新办登记，会报前置缺失。",
        "第 6–8 行出口退税备案、企业所得税汇算、跨区域报告：前置新办登记没列，补进时间表。",
        "第 9 行税收优惠备案：滨江区小规模，前置新办登记没列。",
        "第 11 行房产税申报：事项库没有，报事项不在库。",
        "第 12 行企业类型空、是否首次空；第 13 行个体做企业所得税汇算，提示经营所得个税；",
        "第 14 行所在地区空；第 15 行企业类型写「合伙企业」，报类型不认识。",
        "跑 guide 办理需求.xlsx 看时间表顺序；跑 check 办理需求.xlsx 只体检不出表。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 86

    wb.save(str(out))
    print(f"已存：{out}（办理需求 15 条 + 说明）")
    print("故意留的：事项不在库、地区空、企业类型空和不认识、首次标记空、前置缺失、个体做所得税汇算。")
    print("\n接着跑：guide 办理需求.xlsx")
    print("　　　　check 办理需求.xlsx　（只体检，不出表）")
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
    p = argparse.ArgumentParser(prog="zgsw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("guide", help="按办理需求出办理清单、材料清单、时间表三份 Excel")
    c.add_argument("file", help="办理需求表（xlsx/csv）")
    c.add_argument("--sheet", help="办理需求在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=给办理需求做体检")
    c.add_argument("file", nargs="?", help="办理需求表（xlsx/csv）；不写就自检")
    c.add_argument("--sheet", help="办理需求在 Excel 的第几张表")

    c = s.add_parser("sample", help="造示例：14 条办理需求，含缺地区、缺类型、前置缺失")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"guide": cmd_guide, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
