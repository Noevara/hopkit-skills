"""参考文献格式：GB/T 7714、APA、MLA 互相转换，查缺年份、页码、作者写法不统一、重复、编号乱，出 Word 和 txt。全部在本机做。"""
from __future__ import annotations

import argparse
import datetime
import re
import sys
from pathlib import Path

import hk_route as hk
import cite_parse as P
import cite_rules as R

DOI_PREFIX = "https:" + "//doi.org/"
THIS_YEAR = datetime.date.today().year


# ---------- 小工具 ----------
def is_cn(r):
    if P.has_cjk(r["title"]):
        return True
    return bool(r["authors"]) and r["authors"][0].cn


def initial(g, dots=True):
    parts = [x for x in g.split("-") if x]
    if not parts:
        return ""
    return "-".join(x[0].upper() + ("." if dots else "") for x in parts)


def ordinal(n):
    return f"{n}{'th' if 10 <= n % 100 <= 20 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')}"


def ed_num(e):
    m = re.search(r"\d+", e or "")
    if m:
        return int(m.group(0))
    for k, v in {"二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}.items():
        if k in (e or ""):
            return v
    return None


def parse_date(s):
    s = (s or "").strip()
    if not s:
        return None
    m = re.search(r"(\d{4})\s*[-/.年]\s*(\d{1,2})(?:\s*[-/.月]\s*(\d{1,2}))?", s)
    if m:
        return int(m[1]), int(m[2]), int(m[3]) if m[3] else None
    mon = {n[:3].lower(): i + 1 for i, n in enumerate(R.MONTHS)}
    m = re.search(r"([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})", s)            # March 5, 2020
    if m and m[1][:3].lower() in mon:
        return int(m[3]), mon[m[1][:3].lower()], int(m[2])
    m = re.search(r"(\d{1,2})\s+([A-Za-z]{3,9})\.?\s+(\d{4})", s)               # 5 Mar. 2020
    if m and m[2][:3].lower() in mon:
        return int(m[3]), mon[m[2][:3].lower()], int(m[1])
    m = re.search(r"(\d{4}),?\s+([A-Za-z]{3,9})\.?(?:\s+(\d{1,2}))?", s)       # 2020, March 5
    if m and m[2][:3].lower() in mon:
        return int(m[1]), mon[m[2][:3].lower()], int(m[3]) if m[3] else None
    m = re.search(r"([A-Za-z]{3,9})\.?\s+(\d{4})", s)                           # March 2020
    if m and m[1][:3].lower() in mon:
        return int(m[2]), mon[m[1][:3].lower()], None
    return None


def fmt_date(s, style, cn=False):
    d = parse_date(s)
    if not d:
        return s
    y, mo, dd = d
    if style == "gb":
        return f"{y}-{mo:02d}-{dd:02d}" if dd else f"{y}-{mo:02d}"
    if cn:
        return f"{y}年{mo}月" + (f"{dd}日" if dd else "")
    if style == "apa":
        return f"{y}, {R.MONTHS[mo - 1]}" + (f" {dd}" if dd else "")
    return (f"{dd} " if dd else "") + f"{R.MONTHS_MLA[mo - 1]} {y}"


def dash(p):
    return (p or "").replace("-", "–")


def no_scheme(u):
    return re.sub(r"^https?://", "", u or "")


class Out:
    """拼一条参考文献：记下哪几段要斜体、哪些项缺了"""

    def __init__(self, mark):
        self.parts, self.miss, self.mark = [], [], mark

    def t(self, s, it=False):
        if s:
            self.parts.append([s, it, False])
        return self

    def need(self, val, label, it=False):
        if val:
            return self.t(val, it)
        self.miss.append(label)
        if self.mark:
            self.parts.append([f"【缺{label}】", False, True])
        return self

    def last(self):
        for s, _, miss in reversed(self.parts):
            if s:
                return s[-1]
        return ""

    def dot(self, sep=". "):
        """加句点（前面已经是 . ? ! 就不加）"""
        if not self.parts:
            return self
        if self.last() in ".?!。？！":
            self.t(sep[1:])
        else:
            self.t(sep)
        return self

    def text(self):
        s = "".join(p[0] for p in self.parts)
        return re.sub(r"\s+", " ", s).strip()

    def tidy(self):
        for p in self.parts:
            p[0] = re.sub(r"\s{2,}", " ", p[0])
        while self.parts and not self.parts[-1][0].strip():
            self.parts.pop()
        if self.parts:
            self.parts[-1][0] = self.parts[-1][0].rstrip()
        return self


# ---------- GB/T 7714-2015 ----------
def gb_name(p):
    if p.cn or p.org:
        return p.family
    g = " ".join(initial(x, dots=False) for x in p.given)
    return (p.family.upper() + (" " + g if g else "")).strip()


def gb_people(people, et_al, cn):
    if not people:
        return ""
    s = ", ".join(gb_name(p) for p in people[:3])
    if len(people) > 3 or et_al:
        s += ", 等" if cn else ", et al"
    return s


def fmt_gb(r, mark=True, doi=True):
    o = Out(mark)
    cn = is_cn(r)
    tp = r["type"] or "Z"
    au = gb_people(r["authors"], r["et_al"], cn)
    if au:
        o.t(au).dot()
    elif tp not in ("EB", "N", "S", "Z"):
        o.need("", "作者")
        o.t(". ")
    title = r["title"]
    o.need(title, "题名")
    if tp in ("S", "P"):
        o.t(": ").need(r["number"], "标准号" if tp == "S" else "专利号")
    code = {"A": "M", "EB": "EB/OL"}.get(tp, tp)
    if r.get("online") and "/" not in code:
        code += "/OL"
    o.t(f"[{code}]")
    ed = ed_num(r["edition"])
    if tp == "J":
        o.t(". ").need(r["container"], "刊名").t(", ").need(r["year"], "年份")
        if r["volume"] or r["issue"]:
            o.t(f", {r['volume']}" if r["volume"] else "").t(f"({r['issue']})" if r["issue"] else "")
        elif o.mark:
            o.t(", ").need("", "卷期")
        else:
            o.miss.append("卷期")
        o.t(": ").need(r["pages"], "页码")
    elif tp in ("A", "C") and r["container"]:
        o.t("//")
        eds = gb_people(r["editors"], False, cn)
        if eds:
            o.t(eds).dot()
        o.t(r["container"]).dot()
        if tp == "A" or r["publisher"]:
            o.need(r["place"], "出版地").t(": ").need(r["publisher"], "出版者").t(", ")
        o.need(r["year"], "年份").t(": ").need(r["pages"], "页码")
    elif tp == "N":
        o.t(". ").need(r["container"], "报纸名").t(", ").need(fmt_date(r["date"], "gb") or r["year"], "出版日期")
        o.t(f"({r['pages']})" if r["pages"] else "")
    elif tp == "EB":
        o.t(". ")
        if r["publisher"] and (not r["authors"] or r["publisher"] != r["authors"][0].family):
            o.t(r["publisher"])
            o.t(f", {r['year']}" if r["year"] and not r["date"] else "")
        if r["date"]:
            o.t(f"({fmt_date(r['date'], 'gb')})")
        elif r["year"] and not r["publisher"]:
            o.t(f"({r['year']})")
        o.t("[").need(fmt_date(r["accessed"], "gb"), "引用日期").t("]")
        o.t(". ").need(r["url"], "网址")
    elif tp == "P":
        o.t(". ").need(fmt_date(r["date"], "gb") or r["year"], "公告日期")
        if r["url"]:
            o.t(". " + r["url"])
    elif tp == "D":
        o.t(". ").need(r["place"], "学校所在城市").t(": ").need(r["publisher"], "学校").t(", ").need(r["year"], "年份")
    else:      # M R S C Z
        if ed and ed > 1:
            o.t(f". {ed}版" if cn else f". {ordinal(ed)} ed")
        if tp in ("M", "R", "C", "A") or r["publisher"]:
            o.t(". ")
            if tp in ("M", "C", "A") or r["place"]:
                o.need(r["place"], "出版地").t(": ")
            o.need(r["publisher"], "出版者" if tp != "R" else "发布机构").t(", ").need(r["year"], "年份")
        else:
            o.t(". ").need(r["year"], "年份")
        if r["pages"]:
            o.t(": " + r["pages"])
    if r["url"] and tp not in ("EB", "P") and r.get("online"):
        o.dot().t(r["url"])
    if doi and r["doi"]:
        o.dot().t("DOI:" + r["doi"])
    o.dot(".")
    return o.tidy()


# ---------- APA 第 7 版 ----------
def apa_name(p):
    if p.cn or p.org:
        return p.family
    g = " ".join(initial(x) for x in p.given)
    return f"{p.family}, {g}" if g else p.family


def apa_people(people, cn):
    names = [apa_name(p) for p in people]
    if not names:
        return ""
    if cn and all(p.cn or p.org for p in people):
        return ", ".join(names[:20]) + (", …, " + names[-1] if len(names) > 20 else "")
    if len(names) == 1:
        return names[0]
    if len(names) > 20:
        return ", ".join(names[:19]) + ", . . . " + names[-1]
    return ", ".join(names[:-1]) + ", & " + names[-1]


def apa_editors(people, cn):
    names = []
    for p in people:
        if p.cn or p.org:
            names.append(p.family)
        else:
            g = " ".join(initial(x) for x in p.given)
            names.append(f"{g} {p.family}".strip())
    if not names:
        return ""
    if cn:
        return "、".join(names) + "（编）"
    lab = " (Eds.)" if len(names) > 1 else " (Ed.)"
    if len(names) == 1:
        return names[0] + lab
    if len(names) == 2:
        return f"{names[0]} & {names[1]}{lab}"
    return ", ".join(names[:-1]) + ", & " + names[-1] + lab


def fmt_apa(r, mark=True):
    o = Out(mark)
    cn = is_cn(r)
    it = not cn          # 中文刊名、书名不用斜体
    tp = r["type"] or "Z"
    au = apa_people(r["authors"], cn)
    if r["et_al"] and au:
        o.miss.append("其余作者（APA 要写全部作者）")
    year = r["year"] or ("n.d." if not cn else "")
    if r.get("ysuf"):
        year += r["ysuf"]
    if tp in ("N", "EB") and r["date"] and parse_date(r["date"]):
        year = fmt_date(r["date"], "apa", cn) + (r.get("ysuf") or "")
    title_first = not au
    if au:
        o.t(au).dot()
        o.t("(").need(year, "年份").t(")").dot()
    ital_title = tp in ("M", "R", "D", "EB", "S", "P", "Z") or (tp == "C" and not r["container"])
    o.need(r["title"], "题名", it and ital_title)
    ed = ed_num(r["edition"])
    if ed and ed > 1:
        o.t(f"（第{ed}版）" if cn else f" ({ordinal(ed)} ed.)")
    if tp == "D":
        deg = r["degree"] or ""
        if cn:
            o.t(" [").need(f"{deg}学位论文" if deg else "", "学位（博士/硕士）").t(", ").need(r["publisher"], "学校").t("]")
        else:
            lab = "Doctoral dissertation" if deg == "博士" else "Master's thesis" if deg == "硕士" else ""
            o.t(" [").need(lab, "学位（博士/硕士）").t(", ").need(r["publisher"], "学校").t("]")
    if tp == "S" and r["number"]:
        o.t(f" ({r['number']})")
    if tp == "P" and r["number"]:
        o.t(f" ({'专利号' if cn else 'Patent No.'} {r['number']})")
    if title_first:
        o.dot().t("(").need(year, "年份").t(")")
    o.dot()
    if tp == "J":
        o.need(r["container"], "刊名", it)
        if r["volume"]:
            o.t(", ").t(r["volume"], it)
            o.t(f"({r['issue']})" if r["issue"] else "")
        elif r["issue"]:
            o.t(f", ({r['issue']})")
        elif o.mark:
            o.t(", ").need("", "卷期")
        else:
            o.miss.append("卷期")
        if r["pages"]:
            o.t(", " + dash(r["pages"]))
        elif o.mark:
            o.t(", ").need("", "页码")
        else:
            o.miss.append("页码")
        o.dot()
    elif tp in ("A", "C") and r["container"]:
        eds = apa_editors(r["editors"], cn)
        if cn:
            o.t("见 " + eds + ", " if eds else "见 ")
        else:
            o.t("In " + eds + ", " if eds else "In ")
        o.t(r["container"], it)
        o.t(f" ({'页' if cn else 'pp.'} " if r["pages"] else "").t(dash(r["pages"]) + ")" if r["pages"] else "")
        o.dot()
        if r["publisher"]:
            o.t(r["publisher"]).dot()
        elif tp == "A":
            o.need("", "出版者").dot()
    elif tp == "N":
        o.need(r["container"], "报纸名", it)
        if r["pages"]:
            o.t(", " + dash(r["pages"]))
        o.dot()
    elif tp == "EB":
        site = r["publisher"]
        if site and not (r["authors"] and site == r["authors"][0].family):
            o.t(site).dot()
    elif tp == "D":
        pass
    else:
        if r["container"] and tp == "C":
            o.t(r["container"], it).dot()
        o.need(r["publisher"], "出版者" if tp != "R" else "发布机构").dot()
    link = DOI_PREFIX + r["doi"] if r["doi"] else r["url"]
    if tp == "EB":
        o.need(link, "网址")
    elif link:
        o.t(link)
    return o.tidy()


# ---------- MLA 第 9 版 ----------
def mla_given(p):
    return " ".join(x if len(x) > 1 and "." not in x else initial(x) for x in p.given)


def mla_people(people, et_al, cn):
    if not people:
        return ""
    if cn and all(p.cn or p.org for p in people):
        if len(people) >= 3 or et_al:
            return people[0].family + "等"
        return ", ".join(p.family for p in people)
    def first(p):
        if p.cn or p.org:
            return p.family
        g = mla_given(p)
        return f"{p.family}, {g}" if g else p.family
    def other(p):
        if p.cn or p.org:
            return p.family
        return f"{mla_given(p)} {p.family}".strip()
    if len(people) >= 3 or (et_al and len(people) >= 1):
        return first(people[0]) + ", et al"
    if len(people) == 2:
        return f"{first(people[0])}, and {other(people[1])}"
    return first(people[0])


def mla_pages(p, cn):
    if not p:
        return ""
    if cn:
        return f"{p}页" if "-" not in p else f"{dash(p)}页"
    return ("pp. " if "-" in p or "," in p else "p. ") + dash(p)


def fmt_mla(r, mark=True):
    o = Out(mark)
    cn = is_cn(r)
    it = not cn
    tp = r["type"] or "Z"
    au = mla_people(r["authors"], r["et_al"], cn)
    if au:
        o.t(au).dot()
    part = tp in ("J", "A", "C", "N", "EB") and (r["container"] or tp in ("J", "N"))
    if part or (tp == "EB" and r["publisher"]):
        o.t("“").need(r["title"], "题名")
        if o.last() not in ".?!":
            o.t(".")
        o.t("” ")
    else:
        o.need(r["title"], "题名", it)
        o.dot()
    bits = []          # 容器里的各项，用逗号连起来

    def add(s, ital=False):
        if s:
            bits.append((s, ital))
    ed = ed_num(r["edition"])
    if tp == "J":
        add(r["container"] or ("【缺刊名】" if o.mark else ""), it)
        if not r["container"]:
            o.miss.append("刊名")
        add(f"vol. {r['volume']}" if r["volume"] else "")
        add(f"no. {r['issue']}" if r["issue"] else "")
        add(r["year"])
        add(mla_pages(r["pages"], False) if r["pages"] else "")
        if not r["year"]:
            o.miss.append("年份")
        if not r["pages"]:
            o.miss.append("页码")
    elif tp in ("A", "C") and r["container"]:
        add(r["container"], it)
        if r["editors"]:
            add("edited by " + " and ".join(f"{mla_given(p)} {p.family}".strip() if not (p.cn or p.org) else p.family
                                           for p in r["editors"]))
        add(f"{ordinal(ed)} ed." if ed and ed > 1 else "")
        add(r["publisher"])
        add(r["year"])
        add(mla_pages(r["pages"], False))
        if not r["year"]:
            o.miss.append("年份")
    elif tp == "N":
        add(r["container"], it)
        add(fmt_date(r["date"], "mla", cn) if r["date"] else r["year"])
        add(mla_pages(r["pages"], False))
    elif tp == "EB":
        if r["publisher"] and not (r["authors"] and r["publisher"] == r["authors"][0].family):
            add(r["publisher"], it)
        add(fmt_date(r["date"], "mla", cn) if r["date"] else r["year"])
        add(no_scheme(DOI_PREFIX + r["doi"]) if r["doi"] else no_scheme(r["url"]))
        if not r["url"] and not r["doi"]:
            o.miss.append("网址")
    elif tp == "D":
        add(r["year"])
        if r["degree"]:
            lab = f"{r['degree']}学位论文" if cn else ("PhD dissertation" if r["degree"] == "博士" else "MA thesis")
        else:
            lab = "【缺学位（博士/硕士）】" if o.mark else ""
            o.miss.append("学位（博士/硕士）")
        add(f"{r['publisher']}, {lab}" if r["publisher"] and lab else (r["publisher"] or lab))
        if not r["publisher"]:
            o.miss.append("学校")
    else:
        add(f"{ordinal(ed)} ed." if ed and ed > 1 else "")
        add(r["publisher"])
        add(r["year"])
        if tp in ("M", "R") and not r["publisher"]:
            o.miss.append("出版者")
        if not r["year"]:
            o.miss.append("年份")
    for i, (s, ital) in enumerate(bits):
        if i:
            o.t(", ")
        o.t(s, ital)
    if bits:
        o.dot(".")
    if tp != "EB":
        link = no_scheme(DOI_PREFIX + r["doi"]) if r["doi"] else ""
        if link:
            o.t(" " + link + ".")
    if tp == "EB" and r["accessed"]:
        o.t(f" Accessed {fmt_date(r['accessed'], 'mla', False)}.")
    return o.tidy()


FMT = {"gb": fmt_gb, "apa": fmt_apa, "mla": fmt_mla}


# ---------- 读入 ----------
def pick_lines(text):
    lines = [x.strip() for x in text.replace("　", " ").splitlines()]
    start = next((i for i, x in enumerate(lines) if re.match(R.REF_HEAD, x, re.I)), None)
    if start is not None:
        sel = []
        for x in lines[start + 1:]:
            if re.match(R.END_HEAD, x, re.I) and not P.strip_number(x)[1]:
                break
            sel.append(x)
        lines = sel
    lines = [x for x in lines if x and not x.startswith("|") and not re.match(r"^#+\s", x)]
    nums = [P.strip_number(x)[1] for x in lines]
    if sum(n is not None for n in nums) >= max(1, len(lines) // 2):      # 有编号：没编号的行接到上一条后面
        out = []
        for x, n in zip(lines, nums):
            if n is None and out:
                out[-1] += ("" if P.has_cjk(out[-1][-1:]) else " ") + x
            else:
                out.append(x)
        lines = out
    return [x for x in lines if len(x) >= 6]


def load(a):
    if a.text:
        text, stem = a.text, "粘贴"
        ext = ""
    else:
        f = hk.need_file(a.input)
        ext, stem = f.suffix.lower(), f.stem
        if ext in (".enl", ".enlx", ".enw", ".nbib", ".xml"):
            raise hk.UserError(f"{f.name} 这种格式读不了。EndNote、Zotero 里选中文献 → 导出成 RIS 或 BibTeX 再来")
        if ext in (".doc", ".wps", ".pdf"):
            raise hk.UserError(f"{f.name} 读不了，另存成 .docx 或把参考文献复制到 txt 里再来")
        text = hk.read_text(f)
    if ext == ".bib" or re.search(r"@\w+\s*\{[^,\n]*,\s*\n?\s*\w+\s*=", text):
        refs = P.parse_bib(text)
    elif ext == ".ris" or re.search(r"(?m)^TY  - ", text):
        refs = P.parse_ris(text)
    else:
        refs = []
        for line in pick_lines(text):
            body, n = P.strip_number(line)
            r = P.parse_line(line)
            r["num"] = n
            refs.append(r)
    if not refs:
        raise hk.UserError("没找到参考文献条目。一行一条贴进来，或者给 txt、docx、bib、ris 文件")
    for i, r in enumerate(refs, 1):
        r["idx"] = i
        r.setdefault("num", None)
    return refs, stem


# ---------- 排序、同作者同年加 a b ----------
def sort_key(r):
    if r["authors"]:
        who = r["authors"][0].family
    else:
        who = r["title"]
    if P.has_cjk(who):
        try:
            from pypinyin import lazy_pinyin
            who = " ".join(lazy_pinyin(who))
        except ImportError:
            pass
    return (who.lower(), r["year"] or "9999", r["title"].lower())


def order_refs(refs, style, order):
    if style == "gb":
        return list(refs)
    out = sorted(refs, key=sort_key)
    if order == "中文在前":
        out = [r for r in out if is_cn(r)] + [r for r in out if not is_cn(r)]
    elif order == "英文在前":
        out = [r for r in out if not is_cn(r)] + [r for r in out if is_cn(r)]
    return out


def add_suffix(refs):
    groups = {}
    for r in refs:
        r["ysuf"] = ""
        if r["year"]:
            k = (tuple(p.family for p in r["authors"]), r["year"])
            if k[0]:
                groups.setdefault(k, []).append(r)
    for g in groups.values():
        if len(g) > 1:
            for i, r in enumerate(sorted(g, key=lambda x: x["title"].lower())):
                r["ysuf"] = "abcdefghijklmnopqrstuvwxyz"[i % 26]


def in_text(r, style):
    cn = is_cn(r)
    au = r["authors"]
    if style == "gb":
        return ""
    if not au:
        who = "“" + r["title"][:12] + ("…" if len(r["title"]) > 12 else "") + "”"
    elif len(au) == 1 and not r["et_al"]:
        who = au[0].family
    elif len(au) == 2 and not r["et_al"]:
        who = f"{au[0].family}, {au[1].family}" if cn else \
              (f"{au[0].family} & {au[1].family}" if style == "apa" else f"{au[0].family} and {au[1].family}")
    else:
        who = f"{au[0].family} 等" if cn else f"{au[0].family} et al."
    if style == "apa":
        return f"({who}, {(r['year'] or 'n.d.') + r.get('ysuf', '')})"
    return f"({who} 页码)" if cn else f"({who} page)"


# ---------- 检查 ----------
def norm_title(t):
    return re.sub(r"[\W_]+", "", (t or "").lower())


def check_ref(r, style, miss):
    """一条的问题：(级别, 话)。✘ 要补；⚠ 已自动改或要核对"""
    out = [("✘", "缺" + m) for m in dict.fromkeys(miss)]
    for f in dict.fromkeys(r["flags"]):
        out.append(("⚠", f))
    if r["year"] and not (1500 <= int(r["year"]) <= THIS_YEAR + 1):
        out.append(("✘", f"年份 {r['year']} 不对劲"))
    pg = re.fullmatch(r"(\d+)-(\d+)", r["pages"] or "")
    if pg and int(pg[2]) < int(pg[1]) and len(pg[2]) >= len(pg[1]):
        out.append(("✘", f"页码 {r['pages']} 起止反了"))
    if r["doi"] and not re.fullmatch(r"10\.\d{3,9}/\S+", r["doi"]):
        out.append(("✘", f"DOI「{r['doi']}」格式不对，应该以 10. 开头"))
    if style == "gb" and r["et_al"] and len(r["authors"]) < 3:
        out.append(("⚠", "国标要先写满 3 个作者再加「等」，原条目只写了 " + str(len(r["authors"])) + " 个，去原文补上"))
    if style == "apa" and r["et_al"]:
        out.append(("✘", "原条目作者没写全（用了「等」或 et al），APA 要列出全部作者（最多 20 个），去原文补上"))
    for p in r["authors"]:
        if not (p.cn or p.org) and not p.given:
            out.append(("⚠", f"外国作者「{p.family}」只有姓、没有名的首字母，核对一下"))
            break
    if r["type"] == "J" and r["url"] and not r["doi"] and "doi" in r["url"].lower():
        out.append(("⚠", "网址里像是 DOI，最好写成 DOI"))
    return out


def check_all(refs, style):
    """整份的问题"""
    out = []
    seen = {}
    for r in refs:
        k = norm_title(r["title"])
        if len(k) >= 6:
            if k in seen:
                out.append(f"第 {seen[k]} 条和第 {r['idx']} 条像是同一篇（题名一样），删掉一条")
            else:
                seen[k] = r["idx"]
    nums = [r["num"] for r in refs if r.get("num") is not None]
    if nums:
        dup = sorted({n for n in nums if nums.count(n) > 1})
        gap = sorted(set(range(1, max(nums) + 1)) - set(nums))
        if dup:
            out.append("编号重复：" + "、".join(f"[{n}]" for n in dup))
        if gap:
            out.append("编号跳了：没有 " + "、".join(f"[{n}]" for n in gap[:10]) + ("…" if len(gap) > 10 else "")
                       + "（转换后的编号已重新排好，正文里的引用号要跟着改）")
    srcs = {}
    for r in refs:
        srcs[r["src"]] = srcs.get(r["src"], 0) + 1
    if len([s for s in srcs if s not in ("BibTeX", "RIS")]) > 1:
        out.append("原来混用了几种格式：" + "、".join(f"{k} {v} 条" for k, v in srcs.items()) + "（转换后已统一）")
    cn_n = sum(is_cn(r) for r in refs)
    if style == "gb":
        styles = {"大写": 0, "不大写": 0}
        for r in refs:
            for p in r["authors"]:
                if not (p.cn or p.org):
                    styles["大写" if p.family.isupper() else "不大写"] += 1
    return out, cn_n


# ---------- 写文件 ----------
def heading(style, refs):
    cn_n = sum(is_cn(r) for r in refs)
    if style == "gb" or cn_n * 2 >= len(refs):
        return "参考文献"
    return "References" if style == "apa" else "Works Cited"


def write_docx(path, style, items, title):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(10.5 if style == "gb" else 12)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = h.add_run(title)
    run.bold = True
    run.font.size = Pt(14)
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
    for num, o in items:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        hang = Cm(0.9 if style == "gb" else 1.27)
        pf.left_indent, pf.first_line_indent = hang, -hang
        pf.line_spacing = 1.25 if style == "gb" else 2.0
        pf.space_after = Pt(0 if style != "gb" else 2)
        if num:
            p.add_run(f"[{num}]\t" if style == "gb" else "")
            pf.tab_stops.add_tab_stop(hang)
        for s, it, miss in o.parts:
            rr = p.add_run(s)
            rr.italic = bool(it)
            rr._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
            if miss:
                rr.font.highlight_color = WD_COLOR_INDEX.YELLOW
    doc.save(str(path))


def out_dir(a, stem):
    d = Path(a.out).expanduser() if a.out else Path.cwd() / f"参考文献-{stem[:30]}"
    d.mkdir(parents=True, exist_ok=True)
    return d


def styles_of(a):
    s = R.ALIAS.get((a.to or "gb").lower().replace(" ", "").replace("-", "").replace("/", "/"))
    if not s:
        raise hk.UserError(f"--to 写 gb（国标 GB/T 7714）、apa、mla 或 all，不认识「{a.to}」")
    return ["gb", "apa", "mla"] if s == "all" else [s]


def build(refs, style, a):
    rs = order_refs(refs, style, a.order)
    if style == "apa":
        add_suffix(rs)
    else:
        for r in rs:
            r["ysuf"] = ""
    items = []
    for i, r in enumerate(rs, 1):
        o = fmt_gb(r, a.mark != "no", a.doi != "no") if style == "gb" else FMT[style](r, a.mark != "no")
        items.append((i if style == "gb" else None, o, r))
    return items


def report(items, style, whole, cn_n, total, fh=None, limit=None):
    lines = []
    bad = [(n, o, r, check_ref(r, style, o.miss)) for n, o, r in items]
    nbad = sum(1 for *_, c in bad if any(x[0] == "✘" for x in c))
    nwarn = sum(1 for *_, c in bad if c and not any(x[0] == "✘" for x in c))
    lines.append(f"按 {R.STYLES[style]} 查：共 {total} 条（中文 {cn_n}、外文 {total - cn_n}），"
                 f"{nbad} 条缺东西要补，{nwarn} 条已自动改好或要核对")
    for w in whole:
        lines.append("● " + w)
    shown = 0
    for k, (n, o, r, c) in enumerate(bad, 1):
        if not c:
            continue
        shown += 1
        if limit and shown > limit:
            lines.append(f"……还有 {sum(1 for *_, cc in bad[k - 1:] if cc)} 条，见检查清单")
            break
        where = f"第 {k} 条" + (f"（原第 {r['idx']} 条）" if style != "gb" and r['idx'] != k else "")
        lines.append(f"\n{where} [{P.TYPE_NAMES.get(r['type'], '其他')}] {r['title'][:40] or r['raw'][:40]}")
        for lv, m in c:
            lines.append(f"  {lv} {m}")
    return lines, nbad


def cmd_convert(a):
    refs, stem = load(a)
    d = out_dir(a, stem)
    for style in styles_of(a):
        items = build(refs, style, a)
        whole, cn_n = check_all(refs, style)
        tag = R.TAG[style]
        name = hk.new_path(d / f"参考文献-{tag}.docx")
        write_docx(name, style, [(n, o) for n, o, _ in items], heading(style, refs))
        txt = hk.new_path(d / f"参考文献-{tag}.txt")
        body = [(f"[{n}] " if n else "") + o.text() for n, o, _ in items]
        txt.write_text("\n".join(body) + "\n", encoding="utf-8")
        lines, nbad = report(items, style, whole, cn_n, len(refs))
        if style != "gb":
            lines.append("\n文中引用这样写：")
            for n, o, r in items:
                lines.append(f"  {in_text(r, style)}  ← {o.text()[:50]}")
        chk = hk.new_path(d / f"检查清单-{tag}.txt")
        chk.write_text("\n".join(lines) + "\n", encoding="utf-8")
        print(f"✔ {R.STYLES[style]}：{len(items)} 条" + ("（按原顺序编号）" if style == "gb" else
              f"（按作者{'拼音、' if cn_n else ''}字母排，{a.order if cn_n and cn_n < len(items) else '不编号'}）"))
        for n, o, _ in items[:3]:
            print("  " + (f"[{n}] " if n else "") + o.text())
        if len(items) > 3:
            print(f"  ……共 {len(items)} 条")
        print(f"  Word：{name}\n  txt：{txt}\n  检查清单：{chk}")
        short, _ = report(items, style, whole, cn_n, len(refs), limit=6)
        print("\n" + "\n".join(short) + "\n")
    if a.mark != "no":
        print("缺的项在 Word 里写成【缺××】并标黄，补好后删掉标记。")
    print("条目是不是真有、DOI 对不对、正文引用和列表对不对得上 → hopkit-ref-check；论文整体排版 → hopkit-thesis-format。")
    return 0


def cmd_check(a):
    refs, _ = load(a)
    for style in styles_of(a):
        items = build(refs, style, a)
        whole, cn_n = check_all(refs, style)
        lines, nbad = report(items, style, whole, cn_n, len(refs))
        print("\n".join(lines))
        print()
    print("要直接出改好的版本：convert（同样的参数）。")
    return 0


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path.cwd()
    d.mkdir(parents=True, exist_ok=True)
    f = hk.new_path(d / "示例参考文献.txt")
    f.write_text("参考文献\n" + "\n".join(R.SAMPLE) + "\n", encoding="utf-8")
    b = hk.new_path(d / "示例.bib")
    b.write_text(R.SAMPLE_BIB, encoding="utf-8")
    print(f"✔ 示例：{f}（国标、APA、MLA、没格式的混在一起，有全角标点、缺项、重复、编号跳号）")
    print(f"✔ 示例：{b}（BibTeX，3 条）")
    print(f"试一下：check --in \"{f}\"   然后   convert --in \"{f}\" --to all")
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for m, lab in (("docx", "出 Word"), ("pypinyin", "中文作者按拼音排序")):
        try:
            __import__(m)
            print(f"  能{lab}")
        except ImportError:
            ok = ok and m != "docx"
            print(f"  ✘ 缺 {m}，{lab}用不了")
    print("本技能不联网、不用 Key。")
    print("结论：可以用。" if ok else "结论：运行环境有问题，重新跑一次让它自动装。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cite.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, hp in (("convert", "转换格式，出 Word、txt 和检查清单"), ("check", "只检查，不出文件")):
        c = s.add_parser(name, help=hp)
        g = c.add_mutually_exclusive_group(required=True)
        g.add_argument("--in", dest="input", help="txt、docx、bib、ris 文件")
        g.add_argument("--text", help="直接贴进来的参考文献，一行一条")
        c.add_argument("--to", default="gb", help="gb（国标 GB/T 7714，默认）、apa、mla、all")
        c.add_argument("--order", choices=R.ORDERS, default="中文在前", help="APA、MLA 里中外文怎么排")
        c.add_argument("--mark", choices=["yes", "no"], default="yes", help="缺的项写成【缺××】")
        c.add_argument("--doi", choices=["yes", "no"], default="yes", help="国标末尾带不带 DOI")
        c.add_argument("--out")
    c = s.add_parser("sample", help="出一份乱七八糟的示例参考文献来试")
    c.add_argument("--out")
    return hk.run(p, {"convert": cmd_convert, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
