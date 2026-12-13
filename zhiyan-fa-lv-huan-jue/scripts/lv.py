"""法律引用校验：读 docx / txt / 引用清单 Excel，抽出《法规名》和「第 X 条 / 款 / 项」，
用内置的常见法规名录核对：名称是全称还是简称、是否已废止（并给出替代法规）、同一文件里写法
是否一致、书名号是不是漏了、条号写法是否规范、条号是否明显超出。出引用清单、问题清单、
修订建议三张 Excel。

不是法律意见：法规的废止、修订和替代关系以官方公布为准。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("本工具只做格式和名称层面的核对，不是法律意见；法规是否现行有效、"
            "废止与替代关系、条文内容，以官方公布为准，重要文书请律师复核。")

PREFIX = "中华人民共和国"

# ---- 法规名录 -------------------------------------------------------------
# full 全称；short 常见简称（含去掉「中华人民共和国」的写法）；status 现行/已废止/已更名；
# sub 替代法规或并入的编；note 说明；count 已知条文数（不确定就不写，避免误判越界）
LAWS = [
    {"full": "中华人民共和国民法典", "short": ["民法典"], "status": "现行",
     "sub": "", "count": 1260,
     "note": "2021-01-01 施行，同时取代合同法、物权法、担保法、侵权责任法、婚姻法、继承法、民法通则、民法总则"},
    {"full": "中华人民共和国民法总则", "short": ["民法总则"], "status": "已废止",
     "sub": "民法典总则编", "note": "2021-01-01 起由民法典取代"},
    {"full": "中华人民共和国民法通则", "short": ["民法通则"], "status": "已废止",
     "sub": "民法典总则编", "note": "2021-01-01 起由民法典取代"},
    {"full": "中华人民共和国合同法", "short": ["合同法"], "status": "已废止",
     "sub": "民法典合同编", "note": "2021-01-01 起废止，内容并入民法典合同编（第 463–988 条），条号要重新核对"},
    {"full": "中华人民共和国物权法", "short": ["物权法"], "status": "已废止",
     "sub": "民法典物权编", "note": "2021-01-01 起废止，内容并入民法典物权编，条号要重新核对"},
    {"full": "中华人民共和国担保法", "short": ["担保法"], "status": "已废止",
     "sub": "民法典物权编担保物权部分、民法典合同编保证合同",
     "note": "2021-01-01 起废止；担保制度的具体适用另见最高法担保制度司法解释"},
    {"full": "中华人民共和国侵权责任法", "short": ["侵权责任法"], "status": "已废止",
     "sub": "民法典侵权责任编", "note": "2021-01-01 起废止，条号要重新核对"},
    {"full": "中华人民共和国婚姻法", "short": ["婚姻法"], "status": "已废止",
     "sub": "民法典婚姻家庭编", "note": "2021-01-01 起废止"},
    {"full": "中华人民共和国继承法", "short": ["继承法"], "status": "已废止",
     "sub": "民法典继承编", "note": "2021-01-01 起废止"},
    {"full": "中华人民共和国劳动法", "short": ["劳动法"], "status": "现行",
     "sub": "", "count": 107, "note": "1995-01-01 施行，2018 年修正"},
    {"full": "中华人民共和国劳动合同法", "short": ["劳动合同法"], "status": "现行",
     "sub": "", "count": 98, "note": "2008-01-01 施行，2012 年修正"},
    {"full": "中华人民共和国劳动争议调解仲裁法", "short": ["劳动争议调解仲裁法"], "status": "现行",
     "sub": "", "note": "2008-05-01 施行"},
    {"full": "中华人民共和国公司法", "short": ["公司法"], "status": "现行",
     "sub": "", "note": "2023 年修订，2024-07-01 施行，条号有调整"},
    {"full": "中华人民共和国合伙企业法", "short": ["合伙企业法"], "status": "现行",
     "sub": "", "note": "2006 年修订，2007-06-01 施行"},
    {"full": "中华人民共和国个人独资企业法", "short": ["个人独资企业法"], "status": "现行",
     "sub": "", "note": "2000-01-01 施行"},
    {"full": "中华人民共和国民事诉讼法", "short": ["民事诉讼法"], "status": "现行",
     "sub": "", "note": "2023 年修正"},
    {"full": "中华人民共和国刑事诉讼法", "short": ["刑事诉讼法"], "status": "现行",
     "sub": "", "note": "2018 年修正"},
    {"full": "中华人民共和国行政诉讼法", "short": ["行政诉讼法"], "status": "现行",
     "sub": "", "note": "2017 年修正"},
    {"full": "中华人民共和国行政处罚法", "short": ["行政处罚法"], "status": "现行",
     "sub": "", "note": "2021 年修订"},
    {"full": "中华人民共和国行政许可法", "short": ["行政许可法"], "status": "现行",
     "sub": "", "note": "2019 年修正"},
    {"full": "中华人民共和国行政复议法", "short": ["行政复议法"], "status": "现行",
     "sub": "", "note": "2023 年修订，2024-01-01 施行"},
    {"full": "中华人民共和国治安管理处罚法", "short": ["治安管理处罚法"], "status": "现行",
     "sub": "", "note": "2025 年修订"},
    {"full": "中华人民共和国治安管理处罚条例", "short": ["治安管理处罚条例"], "status": "已更名",
     "sub": "治安管理处罚法", "note": "2006-03-01 起由治安管理处罚法取代"},
    {"full": "中华人民共和国消费者权益保护法", "short": ["消费者权益保护法", "消法"], "status": "现行",
     "sub": "", "note": "2013 年修正"},
    {"full": "中华人民共和国产品质量法", "short": ["产品质量法"], "status": "现行",
     "sub": "", "note": "2018 年修正"},
    {"full": "中华人民共和国食品安全法", "short": ["食品安全法"], "status": "现行",
     "sub": "", "note": "2021 年修正"},
    {"full": "中华人民共和国药品管理法", "short": ["药品管理法"], "status": "现行",
     "sub": "", "note": "2019 年修订"},
    {"full": "中华人民共和国安全生产法", "short": ["安全生产法"], "status": "现行",
     "sub": "", "note": "2021 年修正"},
    {"full": "中华人民共和国消防法", "short": ["消防法"], "status": "现行",
     "sub": "", "note": "2021 年修正"},
    {"full": "中华人民共和国环境保护法", "short": ["环境保护法", "环保法"], "status": "现行",
     "sub": "", "note": "2014 年修订，2015-01-01 施行"},
    {"full": "中华人民共和国大气污染防治法", "short": ["大气污染防治法"], "status": "现行",
     "sub": "", "note": "2018 年修正"},
    {"full": "中华人民共和国水污染防治法", "short": ["水污染防治法"], "status": "现行",
     "sub": "", "note": "2017 年修正"},
    {"full": "中华人民共和国固体废物污染环境防治法", "short": ["固体废物污染环境防治法", "固废法"],
     "status": "现行", "sub": "", "note": "2020 年修订"},
    {"full": "中华人民共和国社会保险法", "short": ["社会保险法", "社保法"], "status": "现行",
     "sub": "", "note": "2018 年修正"},
    {"full": "工伤保险条例", "short": ["工伤保险条例"], "status": "现行",
     "sub": "", "note": "国务院行政法规，2010 年修订"},
    {"full": "住房公积金管理条例", "short": ["住房公积金管理条例"], "status": "现行",
     "sub": "", "note": "国务院行政法规，2019 年修订"},
    {"full": "中华人民共和国增值税暂行条例", "short": ["增值税暂行条例"], "status": "需人工核对",
     "sub": "中华人民共和国增值税法",
     "note": "增值税法自 2026-01-01 起施行；条例何时、以何种方式废止，本工具没有可靠依据，以国务院公告为准"},
    {"full": "中华人民共和国企业所得税法", "short": ["企业所得税法"], "status": "现行",
     "sub": "", "note": "2018 年修正"},
    {"full": "中华人民共和国个人所得税法", "short": ["个人所得税法", "个税法"], "status": "现行",
     "sub": "", "note": "2018 年修正"},
    {"full": "中华人民共和国税收征收管理法", "short": ["税收征收管理法", "征管法"], "status": "现行",
     "sub": "", "note": "2015 年修正"},
    {"full": "中华人民共和国发票管理办法", "short": ["发票管理办法"], "status": "现行",
     "sub": "", "note": "2023 年修订"},
    {"full": "中华人民共和国专利法", "short": ["专利法"], "status": "现行",
     "sub": "", "note": "2020 年修正"},
    {"full": "中华人民共和国商标法", "short": ["商标法"], "status": "现行",
     "sub": "", "note": "2019 年修正"},
    {"full": "中华人民共和国著作权法", "short": ["著作权法"], "status": "现行",
     "sub": "", "note": "2020 年修正"},
    {"full": "中华人民共和国反不正当竞争法", "short": ["反不正当竞争法"], "status": "现行",
     "sub": "", "note": "2019 年修正，2025 年修订后条号有调整"},
    {"full": "中华人民共和国招标投标法", "short": ["招标投标法", "招投标法"], "status": "现行",
     "sub": "", "note": "2017 年修正"},
    {"full": "中华人民共和国政府采购法", "short": ["政府采购法"], "status": "现行",
     "sub": "", "note": "2014 年修正"},
    {"full": "中华人民共和国建筑法", "short": ["建筑法"], "status": "现行",
     "sub": "", "note": "2019 年修正"},
    {"full": "中华人民共和国城市房地产管理法", "short": ["城市房地产管理法"], "status": "现行",
     "sub": "", "note": "2019 年修正"},
    {"full": "中华人民共和国土地管理法", "short": ["土地管理法"], "status": "现行",
     "sub": "", "note": "2019 年修正"},
    {"full": "中华人民共和国农村土地承包法", "short": ["农村土地承包法"], "status": "现行",
     "sub": "", "note": "2018 年修正"},
    {"full": "中华人民共和国证券法", "short": ["证券法"], "status": "现行",
     "sub": "", "note": "2019 年修订"},
    {"full": "中华人民共和国保险法", "short": ["保险法"], "status": "现行",
     "sub": "", "note": "2015 年修正"},
    {"full": "中华人民共和国票据法", "short": ["票据法"], "status": "现行",
     "sub": "", "note": "2004 年修正"},
    {"full": "中华人民共和国会计法", "short": ["会计法"], "status": "现行",
     "sub": "", "note": "2024 年修正"},
    {"full": "中华人民共和国审计法", "short": ["审计法"], "status": "现行",
     "sub": "", "note": "2021 年修正"},
    {"full": "中华人民共和国统计法", "short": ["统计法"], "status": "现行",
     "sub": "", "note": "2009 年修订"},
    {"full": "中华人民共和国档案法", "short": ["档案法"], "status": "现行",
     "sub": "", "note": "2020 年修订"},
    {"full": "中华人民共和国保守国家秘密法", "short": ["保守国家秘密法", "保密法"], "status": "现行",
     "sub": "", "note": "2024 年修订"},
    {"full": "中华人民共和国个人信息保护法", "short": ["个人信息保护法", "个保法"], "status": "现行",
     "sub": "", "note": "2021-11-01 施行"},
]

# 名录索引：规范化名字 → 条目
def norm_name(s):
    s = str(s or "").strip()
    s = s.replace("《", "").replace("》", "").replace("〈", "").replace("〉", "")
    s = s.replace("　", "").replace(" ", "").replace("（", "(").replace("）", ")")
    s = re.sub(r"[（(]\s*(19|20)\d{2}\s*年?\s*(修正|修订|版)?\s*[）)]$", "", s)
    return s


def strip_prefix(s):
    return s[len(PREFIX):] if s.startswith(PREFIX) else s


INDEX = {}
ALIASES = []
for law in LAWS:
    keys = {law["full"], strip_prefix(law["full"])}
    keys.update(law["short"])
    for k in keys:
        n = norm_name(k)
        if n and n not in INDEX:
            INDEX[n] = law
    for k in keys:
        ALIASES.append((norm_name(k), law, k == law["full"]))
ALIASES = [a for a in ALIASES if a[0]]
ALIASES.sort(key=lambda x: (-len(x[0]), x[0]))


def lookup(name):
    """返回 (条目 or None, 是否写的全称)"""
    n = norm_name(name)
    if not n:
        return None, False
    law = INDEX.get(n)
    if law:
        return law, n == norm_name(law["full"])
    n2 = strip_prefix(n)
    law = INDEX.get(n2)
    if law:
        return law, False
    return None, False


# ---- 抽取 ----------------------------------------------------------------

CN_NUM = "零〇一二三四五六七八九十百两"
NUM_RE = f"[{CN_NUM}\\d]{{1,8}}"

BOOK_RE = re.compile(r"《([^《》]{1,60})》")
ART_RE = re.compile(rf"第\s*({NUM_RE})\s*条\s*([之\-]?\s*[{CN_NUM}\d]{{1,3}})?\s*(款\s*(第\s*)?({NUM_RE})?\s*)?(项)?")


def cn_to_int(s):
    s = str(s or "").strip()
    if not s:
        return None
    if s.isdigit():
        return int(s)
    digits = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
              "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
    total, num = 0, 0
    for ch in s:
        if ch in digits:
            num = digits[ch]
        elif ch == "十":
            total += (num or 1) * 10
            num = 0
        elif ch == "百":
            total += (num or 1) * 100
            num = 0
        else:
            return None
    return total + num


def read_docx_paras(f):
    try:
        from docx import Document
        d = Document(str(f))
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Word 读不出来（{type(e).__name__}）：确认没加密、不是 .doc 改了后缀")
    out = []
    for i, p in enumerate(d.paragraphs, 1):
        t = (p.text or "").strip()
        if t:
            out.append((f"第 {i} 段", t))
    for ti, tb in enumerate(d.tables, 1):
        for ri, row in enumerate(tb.rows, 1):
            t = "　".join((c.text or "").strip() for c in row.cells).strip()
            if t:
                out.append((f"表 {ti} 第 {ri} 行", t))
    return out


def read_txt(f):
    text = hk.read_text(f)
    return [(f"第 {i} 行", ln.strip()) for i, ln in enumerate(text.splitlines(), 1) if ln.strip()]


def parse_window(win):
    """从法规名后面的一段文字里取条、款、项"""
    # 「第 X 条款」是把条和款写在一起，先认出来
    m2 = re.search(rf"第\s*({NUM_RE})\s*条\s*款", win)
    if m2:
        return {"art": m2.group(1), "kuan": "", "xiang": "", "odd": "条款"}
    m3 = re.search(rf"第\s*({NUM_RE})\s*条\s*之\s*([{CN_NUM}\d]{{1,3}})", win)
    if m3:
        return {"art": m3.group(1), "kuan": "", "xiang": "", "odd": f"之{m3.group(2)}"}
    m = re.search(rf"第\s*({NUM_RE})\s*条\s*(?:第\s*({NUM_RE})\s*款)?\s*(?:第\s*({NUM_RE})\s*项)?",
                  win)
    if not m:
        return None
    art, kuan, xiang = m.group(1), m.group(2), m.group(3)
    return {"art": art, "kuan": kuan or "", "xiang": xiang or "", "odd": ""}


def extract(paras):
    """从段落里抽引用：返回 (引用列表, 缺书名号的清单)"""
    cites, missing = [], []
    for label, text in paras:
        spans = []
        for m in BOOK_RE.finditer(text):
            spans.append((m.start(), m.end(), m.group(1)))
        for st, en, name in spans:
            win = text[en:en + 60]
            nxt = win.find("《")
            if nxt >= 0:
                win = win[:nxt]
            win = re.split(r"[。；;\n]", win)[0]
            got = parse_window(win)
            cites.append({
                "pos": label, "name_raw": name, "name": norm_name(name),
                "art": got["art"] if got else "", "kuan": got["kuan"] if got else "",
                "xiang": got["xiang"] if got else "", "odd": got["odd"] if got else "",
                "snippet": (text[st:en] + (got and win[:30] or ""))[:60],
                "bracket_ok": True,
            })
        # 缺书名号：正文里出现名录里的法规名，却没被《》包住
        masked = list(text)
        for st, en, _ in spans:
            for i in range(st, en):
                masked[i] = "　"
        masked = "".join(masked)
        taken = []
        for alias, law, is_full in ALIASES:
            start = 0
            while True:
                k = masked.find(alias, start)
                if k < 0:
                    break
                start = k + len(alias)
                if any(a <= k < b for a, b in taken):
                    continue
                # 简称太短容易误伤：别名长度 ≥3 或等于全称才报
                if len(alias) < 3 and not is_full:
                    continue
                taken.append((k, k + len(alias)))
                win = masked[k + len(alias):k + len(alias) + 40]
                got = parse_window(win)
                missing.append({
                    "pos": label, "name_raw": alias, "name": norm_name(law["full"]),
                    "art": got["art"] if got else "", "kuan": got["kuan"] if got else "",
                    "xiang": got["xiang"] if got else "", "odd": got["odd"] if got else "",
                    "snippet": text[max(0, k - 12):k + len(alias) + 20],
                    "bracket_ok": False, "law": law,
                })
        for m in missing:
            pass
    return cites, missing


# ---- 检查 ----------------------------------------------------------------

def check_cite(cites, missing):
    problems, rows = [], []

    def add(lv, no, pos, what, fix):
        problems.append({"lv": lv, "no": no, "pos": pos, "what": what, "fix": fix})

    seq = 0
    state = {}   # 规范化全称 → 是否已写过全称、第一次用的简称
    for c in cites:
        seq += 1
        law, is_full = lookup(c["name_raw"])
        c["seq"] = seq
        c["law"] = law
        c["is_full"] = is_full
        c["issues"] = 0
        status = law["status"] if law else "未收录"
        c["status"] = status

        if not c["name_raw"]:
            add("✘", seq, c["pos"], "法规名称是空的，只写了条号",
                "补上法规全称；只有条号、不写是哪部法，引用无效")
            c["issues"] += 1
            c["status"] = "法规名空"
            rows.append({"seq": seq, "pos": c["pos"], "name": "（空）", "full": "—",
                         "art": c["art"] or "—", "kuan": c["kuan"], "xiang": c["xiang"],
                         "status": "法规名空", "issues": 1, "note": "补上法规名称"})
            continue
        if law is None:
            add("⚠", seq, c["pos"],
                f"《{c['name_raw']}》没收录在名录里，无法判断名称是否准确、是否现行有效",
                "核对法规全称和现行版本；确认后手工比对，重要文书别直接照抄")
            c["issues"] += 1
        else:
            if status == "已废止":
                add("✘", seq, c["pos"],
                    f"《{c['name_raw']}》已废止" + (f"，由{law['sub']}取代" if law["sub"] else ""),
                    f"改引{law['sub'] or '现行法规'}；条号要按新法重新核对，不能直接沿用旧条号")
                c["issues"] += 1
            elif status == "需人工核对":
                add("⚠", seq, c["pos"],
                    f"《{c['name_raw']}》的效力状态需人工核对：{law['note']}",
                    f"核对官方公布的效力状态；如已停止执行，改引{law['sub']}")
                c["issues"] += 1
            elif status == "已更名":
                add("✘", seq, c["pos"],
                    f"《{c['name_raw']}》已更名/被取代" + (f"，现为{law['sub']}" if law["sub"] else ""),
                    f"用现行名称{law['sub'] or law['full']}")
                c["issues"] += 1
            st0 = state.get(norm_name(law["full"]), {"full": False, "short": None})
            if not is_full and status == "现行" and not st0["full"] and not st0["short"]:
                add("⚠", seq, c["pos"],
                    f"首次引用就用了简称「{c['name_raw']}」，前面没写过全称「{law['full']}」",
                    "正式文书首次出现写全称（如《中华人民共和国民法典》），后面再用简称；前后要统一")
                c["issues"] += 1
            if law.get("count"):
                n = cn_to_int(c["art"]) if c["art"] else None
                if n and n > law["count"]:
                    add("⚠", seq, c["pos"],
                        f"第 {c['art']} 条超出该法条文数（{law['full']}共 {law['count']} 条）",
                        "核对条号是不是抄错，或者是不是引的旧版本条号")
                    c["issues"] += 1
            elif c["art"] and (cn_to_int(c["art"]) or 0) > 500:
                add("⚠", seq, c["pos"],
                    f"第 {c['art']} 条条号偏大，本工具没内置该法全文条数",
                    "手工核对条号，确认没有抄错或引到旧版本")
                c["issues"] += 1

        if c["odd"] == "条款":
            add("✘", seq, c["pos"], "「第X条款」把条和款写在一起了，分不清是第几条还是第几款",
                "拆开写：第X条、第X款、第X项；或按「第X条第一款」的写法")
            c["issues"] += 1
        elif c["odd"].startswith("之"):
            add("⚠", seq, c["pos"], f"「第X条{('之' + c['odd'][1:])}」是旧法常用写法，现在的法律很少这么写",
                "核对是不是「第X条之一」的旧法条号；民法典、劳动合同法都没有「之X」条")
            c["issues"] += 1

        # 写法一致：同一部法规「首次全称、后面一种简称」算规范；简称换了样、用过简称又写回全称，算不一致
        if law:
            st = state.setdefault(norm_name(law["full"]), {"full": False, "short": None})
            if is_full:
                if st["short"]:
                    add("⚠", seq, c["pos"],
                        f"同一文件里前面已经用了简称「{st['short']}」，这里又写回全称「{c['name_raw']}」，写法不一致",
                        "全文统一：首次出现写全称，后面一律用同一个简称")
                    c["issues"] += 1
                st["full"] = True
            else:
                if st["short"] and st["short"] != c["name_raw"]:
                    add("⚠", seq, c["pos"],
                        f"同一文件里简称「{c['name_raw']}」和前面的「{st['short']}」写法不一致",
                        "全文只用一个简称")
                    c["issues"] += 1
                st["short"] = st["short"] or c["name_raw"]

        rows.append({
            "seq": seq, "pos": c["pos"], "name": c["name_raw"],
            "full": law["full"] if law else "未收录", "art": c["art"] or "—",
            "kuan": c["kuan"] or "", "xiang": c["xiang"] or "",
            "status": status, "issues": c["issues"],
            "note": (law["note"] if law else "需人工核对"),
        })

    for i, m in enumerate(missing, 1):
        law = m["law"]
        add("⚠", len(cites) + i, m["pos"],
            f"「{m['name_raw']}」没加书名号（法规名要用《》）",
            f"改成《{law['full'] if law else m['name_raw']}》")
        rows.append({
            "seq": len(cites) + i, "pos": m["pos"], "name": m["name_raw"],
            "full": law["full"] if law else "未收录", "art": m["art"] or "—",
            "kuan": m["kuan"] or "", "xiang": m["xiang"] or "",
            "status": "书名号缺失", "issues": 1,
            "note": "正文里提到了法规名，但没加书名号",
        })
    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["no"]))
    return rows, problems


def sub_text(law):
    """替代法规写成可直接用的引法：民法典某编写成《中华人民共和国民法典》某编"""
    sub = law["sub"] or law["full"]
    if sub.startswith("民法典"):
        return f"《中华人民共和国民法典》{sub[3:]}相应条文"
    hit, _ = lookup(sub)
    return f"《{hit['full'] if hit else sub}》相应条文"


def suggestions(cites, missing):
    out = []
    done_full = set()
    for c in cites:
        law = c.get("law")
        if not c["issues"]:
            continue
        if not law:
            if c["status"] == "法规名空":
                out.append({"pos": c["pos"], "old": f"第{c['art']}条" if c["art"] else "（空）",
                            "new": "《法规全称》第X条", "why": "引用要写明是哪部法规"})
            else:
                out.append({"pos": c["pos"], "old": f"《{c['name_raw']}》",
                            "new": "（核对全称和效力后再定）",
                            "why": "未收录在内置名录里，需人工核对名称和是否现行有效"})
            continue
        if c["status"] in ("已废止", "已更名", "需人工核对"):
            out.append({
                "pos": c["pos"], "old": f"《{c['name_raw']}》" + (f"第{c['art']}条" if c["art"] else ""),
                "new": sub_text(law),
                "why": f"{law['note']}；旧条号不能直接沿用，要按新法重新找条文",
            })
        if law and not c["is_full"] and c["status"] == "现行" and law["full"] not in done_full:
            done_full.add(law["full"])
            out.append({
                "pos": c["pos"], "old": f"《{c['name_raw']}》",
                "new": f"《{law['full']}》（首次出现用全称，后文可用简称）",
                "why": "正式文书首次引用写全称，避免简称指代不清",
            })
        if c["odd"] == "条款":
            out.append({
                "pos": c["pos"], "old": f"第{c['art']}条款",
                "new": f"第{c['art']}条 + 第几款（分开写）",
                "why": "条、款、项是三个层级，混写会导致指代不明",
            })
    for m in missing:
        out.append({
            "pos": m["pos"], "old": m["name_raw"],
            "new": f"《{m['law']['full'] if m['law'] else m['name_raw']}》",
            "why": "法规名称要用书名号，否则和普通名词分不开",
        })
    return out


# ---- Excel --------------------------------------------------------------

def build_list_xlsx(out, rows):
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
    ws.title = "引用清单"
    ws["A1"] = "法律引用清单"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = DISCLAIM
    ws["A2"].font = Font(italic=True, color="808080")
    head = ["序号", "位置", "引用原文（法规名）", "规范化全称", "条", "款", "项", "状态", "问题数", "说明"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, r in enumerate(rows, 5):
        vals = [r["seq"], r["pos"], r["name"], r["full"], r["art"], r["kuan"], r["xiang"],
                r["status"], r["issues"], r["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if r["status"] in ("已废止", "已更名"):
                c.fill = red
            elif r["status"] == "书名号缺失" or r["issues"]:
                c.fill = yellow
    for j, w in enumerate([6, 12, 26, 30, 8, 6, 6, 10, 7, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"
    wb.save(str(out))


def build_problem_xlsx(out, problems):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "问题清单"
    ws["A1"] = "引用问题清单（✘ 必须改　⚠ 建议核对）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = DISCLAIM
    ws["A2"].font = Font(italic=True, color="808080")
    head = ["级别", "引用序号", "位置", "问题", "怎么改"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
        c.border = box
    for i, p in enumerate(problems, 5):
        for j, v in enumerate([p["lv"], p["no"], p["pos"], p["what"], p["fix"]], 1):
            c = ws.cell(i, j, v)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if p["lv"] == "✘":
                c.fill = red
            elif p["lv"] == "⚠":
                c.fill = yellow
    for j, w in enumerate([6, 10, 12, 52, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def build_fix_xlsx(out, sugg):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "修订建议"
    ws["A1"] = "修订建议（照着改；改完重新跑一遍）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = ("条号的具体对应关系要按新法条文找，本工具不内置法规全文，不代改条文内容；"
                "改完的法律文书请律师复核。")
    ws["A2"].font = Font(italic=True, color="808080")
    head = ["序号", "位置", "原文", "建议改成", "为什么"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
        c.border = box
    for i, (k, s) in enumerate(enumerate(sugg, 1), 5):
        for j, v in enumerate([k, s["pos"], s["old"], s["new"], s["why"]], 1):
            c = ws.cell(i, j, v)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if j == 4:
                c.fill = green
    for j, w in enumerate([6, 12, 34, 40, 48], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---- 输入 ----------------------------------------------------------------

ALIASES_XLSX = {
    "seq": ("序号", "编号", "条号编号"),
    "name": ("法规名称", "法规", "法律名称", "法律", "名称"),
    "art": ("条号", "条", "条款", "条文"),
    "kuan": ("款", "款/项", "款项", "款数"),
    "xiang": ("项", "项号"),
    "quote": ("原文引用", "引用原文", "原文", "引文", "内容"),
}


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def read_cite_xlsx(f, sheet=None):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = list(wb.sheetnames)
        if sheet:
            if sheet not in names:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(names)}")
            names = [sheet]
        best = (-1, None, None, None)
        for n in names:
            rows = [list(r) for r in wb[n].iter_rows(values_only=True)][:3000]
            for i, r in enumerate(rows[:10]):
                hs = [norm(h) for h in r]
                cols = {}
                for role, al in ALIASES_XLSX.items():
                    for j, h in enumerate(hs):
                        if h and h in al and j not in cols.values():
                            cols[role] = j
                            break
                sc = len(cols) + (3 if "name" in cols else 0)
                if sc > best[0]:
                    best = (sc, n, rows, (i, cols))
        if best[0] < 3 or not best[3][1].get("name"):
            raise hk.UserError("没找到引用清单表：表头里要有「法规名称」，最好还有「条号」「款/项」「原文引用」")
        _, name, rows, (hrow, cols) = best
        cites = []
        for i in range(hrow + 1, len(rows)):
            row = rows[i] or []
            if not any(str(v if v is not None else "").strip() for v in row):
                continue

            def g(role):
                j = cols.get(role)
                return str(row[j]).strip() if j is not None and j < len(row) and row[j] is not None else ""

            raw = g("name")
            if raw.startswith(("合计", "小计")):
                continue
            if not raw and not (g("art") or g("quote")):
                continue
            art_txt = g("art")
            got = parse_window("第" + art_txt if art_txt and not art_txt.startswith("第") else art_txt) or {}
            cites.append({
                "pos": f"第 {i + 1} 行", "name_raw": norm_name(raw), "name": norm_name(raw),
                "art": got.get("art", "") or re.sub(r"[^0-9一二三四五六七八九十百]", "", art_txt),
                "kuan": g("kuan") or got.get("kuan", ""), "xiang": g("xiang") or got.get("xiang", ""),
                "odd": got.get("odd", ""), "snippet": g("quote")[:60],
                "bracket_ok": False,
            })
        if not cites:
            raise hk.UserError(f"「{name}」里只有表头，没有引用行")
        return name, cites, []
    finally:
        wb.close()


# ---- 命令 ----------------------------------------------------------------

def cmd_check_cite(a):
    f = hk.need_file(a.file)
    suffix = f.suffix.lower()
    missing = []
    if suffix == ".xlsx" or suffix == ".xlsm":
        sheet, cites, missing = read_cite_xlsx(f, a.sheet)
        src = f"引用清单：{f.name}（工作表「{sheet}」）"
    elif suffix == ".docx":
        paras = read_docx_paras(f)
        cites, missing = extract(paras)
        src = f"文档：{f.name}（{len(paras)} 段有字）"
    elif suffix in (".txt", ".md"):
        paras = read_txt(f)
        cites, missing = extract(paras)
        src = f"文本：{f.name}（{len(paras)} 行有字）"
    elif suffix == ".doc":
        raise hk.UserError("老的 .doc 打不开：用 Word 另存为 .docx 再跑")
    elif suffix == ".pdf":
        raise hk.UserError("PDF 读不了：《》和条号要从文字里抽，先把 PDF 转成 docx 或 txt")
    else:
        raise hk.UserError(f"不认识的文件类型：{f.suffix}（认 .docx / .txt / .xlsx）")

    if not cites and not missing:
        raise hk.UserError("没找到任何《法规名》引用：确认正文里用了书名号，或者改用引用清单 Excel 逐条列")
    rows, problems = check_cite(cites, missing)
    sugg = suggestions(cites, missing)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    p1 = hk.new_path(out_dir / "引用清单.xlsx")
    p2 = hk.new_path(out_dir / "问题清单.xlsx")
    p3 = hk.new_path(out_dir / "修订建议.xlsx")
    build_list_xlsx(p1, rows)
    build_problem_xlsx(p2, problems)
    build_fix_xlsx(p3, sugg)

    dead = sum(1 for c in cites if c.get("status") in ("已废止", "已更名"))
    unknown = sum(1 for c in cites if c.get("status") == "未收录")
    bad = sum(1 for p in problems if p["lv"] == "✘")
    warn = sum(1 for p in problems if p["lv"] == "⚠")
    print(src)
    if suffix in (".xlsx", ".xlsm"):
        print(f"引用 {len(cites)} 条（按清单逐行核对，不查书名号）")
    else:
        print(f"引用 {len(cites)} 处《》，另有 {len(missing)} 处法规名没加书名号，合计 {len(cites) + len(missing)} 处")
    print(f"  已废止/已更名 {dead} 处　未收录 {unknown} 处　"
          f"书名号缺失 {len(missing)} 处　问题合计 ✘ {bad} 条、⚠ {warn} 条")
    if problems:
        print("\n问题（前 10 条）：")
        for p in problems[:10]:
            where = f"第 {p['no']} 处"
            print(f"  {p['lv']} {where}（{p['pos']}）{p['what']}")
        if len(problems) > 10:
            print(f"  （还有 {len(problems) - 10} 条，见「问题清单」）")
    print("\n已生成：")
    print(f"  {p1}　引用清单（位置、法规、条号、状态、问题数）")
    print(f"  {p2}　问题清单（✘ 必须改 / ⚠ 建议核对）")
    print(f"  {p3}　修订建议（原文 → 建议改成 + 为什么）")
    print("\n" + DISCLAIM)
    return 0


SAMPLE_PARAS = [
    "民事起诉状（示例，用于试引用校验，案情和数字都是编的）",
    "一、被告未按约定支付工资。依据《中华人民共和国劳动合同法》第三十九条，用人单位可以解除劳动合同。",
    "二、关于解除后的补偿。《劳动合同法》第四十七条规定了经济补偿的计算方式。",
    "三、双方签订的服务合同合法有效。根据《中华人民共和国合同法》第一百零七条，被告应当承担违约责任。",
    "四、被告拖欠工资，根据劳动合同法第八十二条，应当支付二倍工资。",
    "五、原告对涉案房屋享有所有权。《物权法》第二百四十三条对所有权归属作了规定。",
    "六、关于婚姻关系存续期间的财产，《中华人民共和国婚姻法》第三十二条有相应规定。",
    "七、合同中约定的违约金过高时，可依据《民法典》第五百八十五条请求调整。",
    "八、被告的行为构成违法解除。《中华人民共和国劳动合同法》第三十九条款对解除情形作了列举。",
    "九、本案应由被告住所地法院管辖，依据《中华人民共和国民事诉讼法》第一百二十二条。",
    "十、公司股东未履行出资义务的，依据《中华人民共和国公司法》第一百八十二条承担责任。",
    "十一、关于损失赔偿，依据民法典第五百七十七条，被告应赔偿原告的实际损失。",
    "十二、涉及个人信息处理，《网络数据安全管理条例》第十二条对此有专门规定。",
]


def cmd_sample(a):
    from docx import Document
    from docx.shared import Pt
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd()
    if out.suffix.lower() == ".docx":
        docx_path = out
        out = out.parent
    else:
        docx_path = out / "法律文书示例.docx"
    docx_path = hk.new_path(docx_path)

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "宋体"
    style.font.size = Pt(11)
    doc.add_heading("法律文书示例（含 12 处引用）", level=1)
    doc.add_paragraph("这份示例故意留了 5 类问题：已废止法规、书名号缺失、同一法规写法不一致、"
                      "条号写法不规范、法规名未收录。跑 check-cite 看能不能抓出来。")
    for t in SAMPLE_PARAS[1:]:
        doc.add_paragraph(t)
    doc.add_paragraph("（示例文档，不构成任何法律意见。）")
    doc.save(str(docx_path))

    # 顺带造一张引用清单，好试 Excel 输入
    wb = Workbook()
    ws = wb.active
    ws.title = "引用清单"
    ws["A1"] = "引用清单（示例：一行一处引用）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["序号", "法规名称", "条号", "款/项", "原文引用"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    rows = [
        (1, "中华人民共和国劳动合同法", "第三十九条", "第二款", "劳动者严重违反规章制度"),
        (2, "合同法", "第一百零七条", "", "违约责任"),
        (3, "中华人民共和国民法典", "第五百八十五条", "第二款", "违约金调整"),
        (4, "物权法", "第二百四十三条", "", "所有权归属"),
        (5, "中华人民共和国劳动合同法", "第九十八条", "", "本法施行日期"),
        (6, "中华人民共和国劳动法", "第一百零八条", "", "条号超出该法条文数，试越界提示"),
        (7, "", "第十条", "", "法规名漏填"),
    ]
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([8, 32, 14, 12, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    xlsx_path = hk.new_path(out / "引用清单示例.xlsx")
    wb.save(str(xlsx_path))

    n_book = sum(t.count("《") for t in SAMPLE_PARAS)
    print(f"已存：{docx_path}（{len(SAMPLE_PARAS)} 段，{n_book} 处带书名号 + 2 处故意没加，合计 12 处引用）")
    print("　　　" + f"{xlsx_path}（7 行引用清单，试 Excel 输入，含 1 行法规名空）")
    print("示例里故意留的问题：")
    print("  · 3 处已废止：《合同法》107 条、《物权法》243 条、《婚姻法》32 条")
    print("  · 2 处缺书名号：劳动合同法第八十二条、民法典第五百七十七条")
    print("  · 写法不一致：劳动合同法先写全称、再用简称，后面又写回全称")
    print("  · 1 处条号写法：第三十九条款（条和款混写）")
    print("  · 1 处未收录：《网络数据安全管理条例》")
    print("\n接着跑：check-cite 法律文书示例.docx")
    print("　　　　check-cite 引用清单示例.xlsx")
    print("　　　　check（内置例子自检）")
    return 0


REQUIRED = [
    "民法典", "劳动合同法", "劳动法", "公司法", "合伙企业法", "个人独资企业法", "合同法",
    "物权法", "担保法", "侵权责任法", "婚姻法", "继承法", "民事诉讼法", "刑事诉讼法",
    "行政诉讼法", "行政处罚法", "行政许可法", "行政复议法", "消费者权益保护法", "产品质量法",
    "食品安全法", "药品管理法", "安全生产法", "消防法", "环境保护法", "大气污染防治法",
    "水污染防治法", "固体废物污染环境防治法", "社会保险法", "工伤保险条例",
    "住房公积金管理条例", "增值税暂行条例", "企业所得税法", "个人所得税法",
    "税收征收管理法", "发票管理办法", "专利法", "商标法", "著作权法", "反不正当竞争法",
    "招标投标法", "政府采购法", "建筑法", "城市房地产管理法", "土地管理法",
    "农村土地承包法", "证券法", "保险法", "票据法", "会计法", "审计法", "统计法",
    "档案法", "保守国家秘密法",
]


def cmd_check(a):
    print("内置例子自检（法律引用校验）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    print("\n一、名录")
    ok(40 <= len(LAWS) <= 60, f"收录 {len(LAWS)} 部法规（40–60 部）")
    miss = [r for r in REQUIRED if not any(r in l["short"] or r in l["full"] for l in LAWS)]
    ok(not miss, f"必收录的 {len(REQUIRED)} 部都在名录里" + ("" if not miss else f"，缺：{'、'.join(miss)}"))
    ok(all(l["status"] in ("现行", "已废止", "已更名", "需人工核对") for l in LAWS),
       "状态只有 现行/已废止/已更名/需人工核对 四种（拿不准的不硬判）")
    ok(all(l["sub"] for l in LAWS if l["status"] != "现行"), "已废止/已更名的都写了替代法规")

    print("\n二、名称识别")
    for name, want in [("《中华人民共和国劳动合同法》", "现行"), ("劳动合同法", "现行"),
                       ("合同法", "已废止"), ("《民法典》", "现行"), ("《中华人民共和国合同法》", "已废止")]:
        law, _ = lookup(name)
        ok(law is not None and law["status"] == want, f"{name} → {want}")
    law, full = lookup("《中华人民共和国劳动合同法》")
    ok(full, "写全称时认得出是全称")
    law, full = lookup("劳动合同法")
    ok(not full, "写简称时不算全称")
    law, _ = lookup("网络数据安全管理条例")
    ok(law is None, "没收录的法规返回 None（标「未收录，需人工核对」，不瞎判）")

    print("\n三、文段抽取与检查（12 处引用）")
    paras = [(f"第 {i} 段", t) for i, t in enumerate(SAMPLE_PARAS, 1)]
    cites, missing = extract(paras)
    ok(len(cites) + len(missing) == 12, f"共认出 {len(cites) + len(missing)} 处引用（10 处带书名号 + 2 处缺书名号，应 12）")
    ok(len(missing) == 2, f"认出缺书名号 {len(missing)} 处（应 2：劳动合同法第八十二条、民法典第五百七十七条）")
    rows, problems = check_cite(cites, missing)
    dead = [c for c in cites if c.get("status") in ("已废止", "已更名")]
    ok(len(dead) == 3, f"已废止 {len(dead)} 处（应 3：合同法、物权法、婚姻法）")
    ok(any("合同法" in c["name_raw"] and c["status"] == "已废止" for c in cites), "合同法判为已废止")
    ok(any("民法典合同编" in p["fix"] for p in problems if p["lv"] == "✘"), "废止提示里给了替代（民法典合同编）")
    ok(any("未收录" in c.get("status", "") for c in cites), "《网络数据安全管理条例》标「未收录」")
    ok(any("条款" in p["what"] for p in problems), "「第三十九条款」被抓出来")
    ok(any("写法不一致" in p["what"] for p in problems), "同一法规两种写法被判不一致")
    ok(any("没加书名号" in p["what"] for p in problems), "书名号缺失进问题清单")
    ok(sum(1 for c in cites if c["art"] == "四十七") == 1, "条号「第四十七条」解析正确")

    print("\n四、条号与数字")
    ok(cn_to_int("三十九") == 39, "三十九 → 39")
    ok(cn_to_int("一百零七") == 107, "一百零七 → 107")
    ok(cn_to_int("十二") == 12, "十二 → 12")
    ok(cn_to_int("585") == 585, "585 → 585")
    ok(cn_to_int("零") == 0, "零 → 0")
    got = parse_window("第三十九条第二款第（三）项")
    ok(got and got["art"] == "三十九", "「第三十九条第二款第（三）项」取到条号")
    got = parse_window("第三十九条款")
    ok(got and got["odd"] == "条款", "「第三十九条款」标成条款混写")

    print("\n五、越界只提示不硬判")
    paras2 = [("第 1 段", "依据《中华人民共和国劳动法》第一百零八条，……")]
    c2, m2 = extract(paras2)
    r2, p2 = check_cite(c2, m2)
    ok(any("超出该法条文数" in p["what"] and p["lv"] == "⚠" for p in p2),
       "劳动法 108 条超出 107 条 → ⚠ 提示（不直接判错）")
    ok(any("本工具没内置该法全文条数" in p["what"] for p in p2) is False, "已知条数时用的是准确提示")

    print("\n六、输入校验")
    r3, p3 = check_cite([{"pos": "第 9 行", "name_raw": "", "name": "", "art": "十", "kuan": "",
                          "xiang": "", "odd": "", "snippet": "", "bracket_ok": False}], [])
    ok(any(p["lv"] == "✘" and "法规名称是空的" in p["what"] for p in p3), "法规名空 → ✘")
    try:
        read_cite_xlsx(Path("/nonexistent.xlsx"))
        ok(False, "不存在的文件应该报错")
    except hk.UserError as e:
        ok("找不到" in str(e) or "打不开" in str(e), f"文件不存在报中文错：{e}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。")
        return 1
    print("自检全部通过：名录、名称识别、抽取、已废止、书名号、写法一致性、条号写法、条数提示都对。")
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
        import docx
        print(f"python-docx：能读写 .docx（{docx.__version__ if hasattr(docx, '__version__') else 'ok'}）")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt（读 docx 要用）")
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
    print(f"内置法规名录 {len(LAWS)} 部：现行 {sum(1 for l in LAWS if l['status'] == '现行')} 部、"
          f"已废止 {sum(1 for l in LAWS if l['status'] == '已废止')} 部、"
          f"已更名 {sum(1 for l in LAWS if l['status'] == '已更名')} 部")
    print("只用 openpyxl、python-docx 和标准库；不联网，也不调用模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="lv.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check-cite", help="校验文件里的法律引用，出引用清单、问题清单、修订建议")
    c.add_argument("file", help="docx / txt，或引用清单 xlsx（序号、法规名称、条号、款/项、原文引用）")
    c.add_argument("--sheet", help="Excel 里有多张表时指定哪一张")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    s.add_parser("check", help="内置例子自检：名录、识别、抽取、废止、书名号、条号写法")
    c = s.add_parser("sample", help="造示例：含 12 处引用的 docx + 引用清单 xlsx")
    c.add_argument("--out", help="存到哪个目录（或直接给 .docx 路径）")
    return hk.run(p, {"check-cite": cmd_check_cite, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
