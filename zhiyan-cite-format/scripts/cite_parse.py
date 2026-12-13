"""参考文献解析：GB/T 7714、APA、MLA 的文字条目，BibTeX、RIS 文件 → 统一的字段。"""
from __future__ import annotations

import re

CJK_RE = re.compile(r"[㐀-鿿]")
TYPE_NAMES = {"J": "期刊论文", "M": "图书", "D": "学位论文", "C": "会议论文", "A": "书中章节", "N": "报纸",
              "EB": "网页", "R": "报告", "S": "标准", "P": "专利", "Z": "其他"}
GB_CODES = {"J": "J", "M": "M", "D": "D", "C": "C", "N": "N", "R": "R", "S": "S", "P": "P", "G": "M", "A": "A",
            "Z": "Z", "EB/OL": "EB", "J/OL": "J", "M/OL": "M", "C/OL": "C", "N/OL": "N", "D/OL": "D",
            "R/OL": "R", "DB/OL": "EB", "CP/OL": "EB", "DS": "EB", "DB": "EB", "CP": "EB", "OL": "EB"}
ORG_WORDS = re.compile(r"(大学|学院|学会|协会|委员会|研究院|研究所|研究中心|中心|部|局|署|办公室|公司|集团|组织|政府|"
                       r"Organization|Organisation|Association|Institute|Committee|Council|University|Ministry|"
                       r"Department|Agency|Society|Foundation|Bureau|Group|Corporation|Inc\b|Ltd\b|WHO\b|UNESCO|OECD)")
PARTICLES = {"van", "von", "de", "der", "den", "da", "di", "du", "le", "la", "del", "dos", "ter", "bin"}


def has_cjk(s):
    return bool(CJK_RE.search(s or ""))


class Person:
    def __init__(self, family="", given=None, cn=False, org=False):
        self.family = family.strip()
        self.given = [g for g in (given or []) if g]
        self.cn = cn
        self.org = org

    def full_initials(self):
        return all(len(g.replace("-", "")) <= 1 for g in self.given)

    def __repr__(self):
        return f"Person({self.family!r}, {self.given!r}{', cn' if self.cn else ''}{', org' if self.org else ''})"


def fix_family_case(f):
    """GB 写法的全大写姓 → Smith、McDonald、O'Brien"""
    if not f or not f.isupper() or len(f) <= 1:
        return f
    def one(w):
        if not w:
            return w
        low = w.lower()
        if low in PARTICLES:
            return low
        out = w[0] + w[1:].lower()
        if out.startswith("Mc") and len(out) > 3:
            out = "Mc" + out[2].upper() + out[3:]
        return out
    parts = re.split(r"([\s'\-])", f)
    res = "".join(one(p) if p not in (" ", "-", "'") else p for p in parts)
    return res[0].upper() + res[1:]


def split_given(g):
    g = g.strip().strip(",")
    if not g:
        return []
    if re.fullmatch(r"[A-Z]{1,3}", g):           # 温哥华写法 JA
        return list(g)
    parts = []
    for t in re.split(r"\s+|(?<=\.)(?=[A-Z])", g):
        t = t.strip().rstrip(".")
        if t:
            parts.append(t)
    return parts


def parse_person(s, hint=""):
    s = re.sub(r"\s+", " ", (s or "").strip().strip(",;，；"))
    s = re.sub(r"^(and|&)\s+", "", s)
    if not s:
        return None
    if has_cjk(s):
        s = s.replace(" ", "")
        return Person(s, cn=True, org=bool(ORG_WORDS.search(s)) or len(s) > 5)
    if ORG_WORDS.search(s) and "," not in s:
        return Person(s, org=True)
    if "," in s:
        fam, giv = s.split(",", 1)
        return Person(fix_family_case(fam.strip()), split_given(giv))
    toks = s.replace(".", ". ").split()
    toks = [t for t in toks if t]
    # GB：SMITH J A / VAN DER BERG J；温哥华：Smith JA
    caps = [t for t in toks if re.fullmatch(r"[A-Z][A-Z'\-]+", t)]
    if hint == "gb" or (caps and toks[0] in caps and all(re.fullmatch(r"[A-Z]\.?|[A-Z][A-Z'\-]+", t) for t in toks)):
        fam, giv = [], []
        for t in toks:
            if not giv and (len(t.rstrip(".")) > 1 or t.lower() in PARTICLES) and not t.endswith("."):
                fam.append(t)
            else:
                giv.append(t.rstrip("."))
        if fam:
            return Person(fix_family_case(" ".join(fam)), [g for g in giv if g])
    if len(toks) >= 2 and re.fullmatch(r"[A-Z]{1,3}", toks[-1]) and not toks[-1].endswith("."):
        return Person(" ".join(toks[:-1]), list(toks[-1]))
    if len(toks) == 1:
        return Person(fix_family_case(toks[0]))
    i = len(toks) - 1
    while i > 0 and toks[i - 1].lower() in PARTICLES:
        i -= 1
    return Person(" ".join(toks[i:]), [t.rstrip(".") for t in toks[:i]])


def new_ref(raw=""):
    return {"raw": raw, "type": "", "authors": [], "et_al": False, "title": "", "container": "", "editors": [],
            "year": "", "date": "", "volume": "", "issue": "", "pages": "", "publisher": "", "place": "",
            "edition": "", "doi": "", "url": "", "accessed": "", "number": "", "degree": "", "src": "", "flags": []}


def norm_punct(s):
    t = s.replace("．", ". ").replace("。", ". ").replace("，", ", ").replace("：", ": ").replace("；", "; ")
    t = t.replace("（", "(").replace("）", ")").replace("［", "[").replace("］", "]").replace("／", "/")
    t = t.replace("“", '"').replace("”", '"').replace("‘", "'").replace("’", "'")
    t = re.sub(r"\s+", " ", t)
    t = re.sub(r"\s+([.,:;])", r"\1", t)
    return t.strip()


def norm_pages(p):
    p = (p or "").strip().strip(".")
    p = re.sub(r"^(pp?\.|第)\s*", "", p).replace("页", "")
    p = re.sub(r"\s*[–—~～－‐-]+\s*", "-", p)
    return p.strip()


def take_doi_url(ref, rest):
    m = re.search(r"(?:https?://(?:dx\.)?doi\.org/|\bdoi\s*[:：]?\s*)(10\.\d{3,9}/[^\s,;]+)", rest, re.I)
    if m:
        ref["doi"] = m.group(1).rstrip(".")
        rest = rest[:m.start()] + rest[m.end():]
    m = re.search(r"https?://\S+", rest)
    if m:
        ref["url"] = m.group(0).rstrip(".,;")
        rest = rest[:m.start()] + rest[m.end():]
    m = re.search(r"\bAccessed\s+([^.]+\d{4})\.?", rest)
    if m:
        ref["accessed"] = m.group(1).strip()
        rest = rest[:m.start()] + rest[m.end():]
    m = re.search(r"\b[Rr]etrieved\s+(.+?),?\s+from\s*$", rest)
    if m:
        ref["accessed"] = m.group(1).strip()
        rest = rest[:m.start()]
    return re.sub(r"\s+", " ", rest).strip(" .,")


def detect(line):
    t = norm_punct(line)
    if re.search(r"\[(?:[A-Z]{1,2}(?:/OL)?|EB/OL|DB/OL|CP/OL|DS)\]", t):
        return "gb"
    if re.search(r"\((?:\d{4}[a-z]?(?:,\s*[A-Za-z]+\.?(?:\s+\d{1,2})?)?|n\.d\.)\)\.", t):
        return "apa"
    if re.search(r'"[^"]{4,}"', t) or re.search(r"\bvol\.\s*\d|\bpp\.\s*\d", t):
        return "mla"
    if re.match(r"^[A-Z][A-Za-z'\-]+, [A-Z][A-Za-z\-]+(?: [A-Z][A-Za-z\-]*\.?)?(?:, and [^.]+|, et al)?\.\s", t):
        return "mla"
    return "free"


def strip_number(line):
    m = re.match(r"^\s*(?:\[(\d+)\]|［(\d+)］|(\d+)\s*[.、)）]\s|(\d+)\s*[、])\s*", line)
    if m:
        n = next(g for g in m.groups() if g)
        return line[m.end():], int(n)
    return line, None


# ---------- GB/T 7714 ----------
def split_authors_gb(au, ref):
    au = au.strip().rstrip(".")
    if not au:
        return
    toks = [x.strip() for x in re.split(r",\s*|;\s*", au) if x.strip()]
    for t in toks:
        if re.fullmatch(r"(等|等人|et\.? ?al\.?)", t, re.I):
            ref["et_al"] = True
            continue
        t2 = re.sub(r"\s*(等|et\.? ?al\.?)$", "", t)
        if t2 != t:
            ref["et_al"] = True
        p = parse_person(t2, "gb")
        if p:
            if not p.cn and not p.org and any("." in g or len(g) > 1 for g in split_given(" ".join(p.given))):
                ref["flags"].append("外国作者的名写成了全拼或带点（国标要「姓全大写 + 名首字母」，已改）")
            ref["authors"].append(p)
    if not ref["et_al"] and len(ref["authors"]) > 3:
        ref["flags"].append(f"作者列了 {len(ref['authors'])} 个（国标只写前 3 个，后面加「等」或 et al，已改）")


def pub_info(s, ref):
    """出版地: 出版者, 年: 页码"""
    s = s.strip(" .")
    m = re.match(r"^(?:(?P<pl>[^:,]+?)\s*:\s*)?(?P<pub>[^,]+?)\s*,\s*(?P<y>\d{4})[a-z]?(?:\s*:\s*(?P<p>[\w\-–—~, ]+))?$", s)
    if m:
        ref["place"] = (m["pl"] or "").strip()
        ref["publisher"] = m["pub"].strip()
        ref["year"] = m["y"]
        ref["pages"] = norm_pages(m["p"] or "")
        return True
    m = re.search(r"(\d{4})", s)
    if m:
        ref["year"] = m.group(1)
        pg = re.match(r"[a-z]?\s*:\s*([\w\-–—~]+)", s[m.end():])
        if pg:
            ref["pages"] = norm_pages(pg.group(1))
        head = s[:m.start()].strip(" ,:")
        if ":" in head:
            ref["place"], ref["publisher"] = [x.strip() for x in head.split(":", 1)]
        else:
            ref["publisher"] = head
    return False


AUTHOR_TOK = re.compile(r"(?:[㐀-鿿·•]{1,8}|等|等人|et\.? ?al\.?|[A-Za-z][A-Za-z'\-]*(?:\s+[A-Za-z][A-Za-z'\-]*){0,4}"
                        r"(?:\s+[A-Z]\.?(?:\s*-?[A-Z]\.?){0,3})?)", re.I)


def split_author_title(head):
    """「作者. 题名」：从左往右找第一个前面像作者名单的句点"""
    for m in re.finditer(r"\.\s", head):
        k = m.start()
        left = head[:k]
        if re.match(r"\s*[A-Z]\.?[,\s]", head[k + 2:k + 6]):      # SMITH J. A, … 名的首字母后面带点
            continue
        toks = [x.strip() for x in re.split(r",\s*|;\s*|、", left) if x.strip()]
        if toks and all(AUTHOR_TOK.fullmatch(x) or ORG_WORDS.search(x) for x in toks):
            return left, head[k + 2:]
    k = head.rfind(". ")
    return (head[:k], head[k + 2:]) if k >= 0 else ("", head)


def parse_gb(line):
    ref = new_ref(line)
    ref["src"] = "GB/T 7714"
    if re.search(r"[，．：（）]", line):
        ref["flags"].append("用了中文全角标点（国标条目里的点、逗号、冒号、括号要用英文半角，已改）")
    t = norm_punct(line)
    m = re.search(r"\[(?P<code>[A-Z]{1,2}(?:/OL)?|EB/OL|DB/OL|CP/OL|DS)\]", t)
    code = m["code"]
    ref["type"] = GB_CODES.get(code, "Z")
    if code.endswith("/OL") and code != "EB/OL":
        ref["online"] = True
    head, rest = t[:m.start()].strip(), t[m.end():].strip()
    au, ti = split_author_title(head)
    split_authors_gb(au, ref)
    ref["title"] = ti.strip()
    if ref["type"] in ("P", "S"):
        mm = re.match(r"^(.*?)\s*:\s*([A-Z]{1,4}[/ ]?[A-Z]?\s?[\d.—\-]+[A-Z]?)$", ref["title"])
        if mm:
            ref["title"], ref["number"] = mm.group(1).strip(), mm.group(2).strip()
    if rest.startswith("//"):
        rest = rest[2:].strip()
        rest = take_doi_url(ref, rest)
        segs = [x.strip() for x in re.split(r"\.\s+", rest) if x.strip()]
        pub = None
        for i in range(len(segs) - 1, -1, -1):
            if re.search(r"\d{4}", segs[i]) and (":" in segs[i] or "," in segs[i]):
                pub = i
                break
        before = segs[:pub] if pub is not None else segs
        if len(before) >= 2:
            ref["editors"] = [p for p in (parse_person(x, "gb") for x in re.split(r",\s*", re.sub(r"\s*(主编|编|eds?\.?)$", "", before[0]))) if p]
            ref["container"] = ". ".join(before[1:])
        elif before:
            ref["container"] = before[0]
        if pub is not None:
            pub_info(segs[pub], ref)
        if ref["type"] == "M":
            ref["type"] = "A"
        return ref
    rest = take_doi_url(ref, rest.lstrip(". "))
    tp = ref["type"]
    if tp == "J":
        mm = re.match(r"^(?P<j>.+?),\s*(?P<y>\d{4})(?:,\s*(?P<v>[\w.\-]+))?(?:\s*\((?P<i>[^)]+)\))?(?:\s*:\s*(?P<p>[\w\-–—~,+ ]+))?", rest)
        if mm:
            ref["container"], ref["year"] = mm["j"].strip(), mm["y"]
            ref["volume"], ref["issue"] = (mm["v"] or "").strip(), (mm["i"] or "").strip()
            ref["pages"] = norm_pages(mm["p"] or "")
        else:
            ref["container"] = rest.split(",")[0].strip()
            y = re.search(r"\b(1[5-9]\d\d|20\d\d)\b", rest)
            ref["year"] = y.group(1) if y else ""
    elif tp == "N":
        mm = re.match(r"^(?P<j>.+?),\s*(?P<d>\d{4}[-\d]*)(?:\s*\((?P<p>[^)]+)\))?", rest)
        if mm:
            ref["container"], ref["date"] = mm["j"].strip(), mm["d"]
            ref["year"] = mm["d"][:4]
            ref["pages"] = (mm["p"] or "").strip()
        else:
            ref["container"] = rest
    elif tp == "EB":
        dts = re.findall(r"[(\[]\s*(\d{4}[-\d]*)\s*[)\]]", rest)
        mm = re.search(r"\((\d{4}[-\d]*)\)", rest)
        if mm:
            ref["date"] = mm.group(1)
            ref["year"] = mm.group(1)[:4]
        mm = re.search(r"\[(\d{4}[-\d]*)\]", rest)
        if mm:
            ref["accessed"] = mm.group(1)
        if not ref["year"] and dts:
            ref["year"] = dts[0][:4]
        site = re.sub(r"[(\[]\s*\d{4}[-\d]*\s*[)\]]", "", rest).strip(" .,")
        if site:
            mm = re.match(r"^(?:([^:]+):\s*)?(.+?)(?:,\s*(\d{4}))?$", site)
            ref["publisher"] = (mm.group(2) if mm else site).strip()
            if mm and mm.group(3):
                ref["year"] = ref["year"] or mm.group(3)
    elif tp == "P":
        mm = re.search(r"(\d{4}[-\d]*)", rest)
        if mm:
            ref["date"], ref["year"] = mm.group(1), mm.group(1)[:4]
    else:   # M D R S C Z
        segs = [x.strip() for x in re.split(r"\.\s+", rest) if x.strip()]
        if segs and re.fullmatch(r"(\d+\s*版|第?\d+\s*版|\d+(?:st|nd|rd|th)\s*ed|[Rr]ev\.? ed)", segs[0]):
            ref["edition"] = segs.pop(0)
        if segs:
            pub_info(". ".join(segs), ref)
        if tp == "D" and ref["publisher"] and not ref["place"]:
            pass
    return ref


# ---------- APA ----------
def split_authors_apa(au, ref):
    au = au.strip().rstrip(",")
    au = re.sub(r"\s*\((?:Eds?|主?编)\.?\)\s*$", "", au)
    if au.endswith("..."):
        au = au[:-3]
    toks = [x for x in re.split(r",\s*(?:&\s*)?|\s+&\s+|\s*\.\.\.\s*|、", au) if x.strip()]
    people = []
    for t in toks:
        t = t.strip()
        if re.fullmatch(r"(?:[A-Z][a-z]?\.\s*-?\s*)+", t) and people and not people[-1].given and not people[-1].cn:
            people[-1].given = split_given(t)
            continue
        if re.fullmatch(r"(等|et al\.?)", t):
            ref["et_al"] = True
            continue
        p = parse_person(t)
        if p:
            people.append(p)
    ref["authors"] = people


def parse_title_rest(s):
    """APA 里题名到第一个句号（问号）为止"""
    m = re.match(r"^(.+?[.?!])\s+(?=[A-Z㐀-鿿\[(“\"]|In\s)", s)
    if m:
        return m.group(1).rstrip("."), s[m.end():]
    return s.rstrip("."), ""


def parse_apa(line):
    ref = new_ref(line)
    ref["src"] = "APA"
    t = norm_punct(line)
    m = re.match(r"^(?P<au>.*?)\s*\((?P<y>\d{4})(?P<suf>[a-z])?(?:,\s*(?P<md>[^)]+))?\)\.\s*(?P<rest>.*)$", t) or \
        re.match(r"^(?P<au>.*?)\s*\((?P<y>n\.d\.)\)\.\s*(?P<rest>.*)$", t)
    if not m:
        return parse_free(line)
    if "Ed" in (m["au"] or "")[-6:]:
        ref["flags"].append("作者位置是编者")
    split_authors_apa(m["au"], ref)
    ref["year"] = "" if m["y"] == "n.d." else m["y"]
    md = m.groupdict().get("md")
    if md:
        ref["date"] = f"{m['y']}, {md}" if m["y"] != "n.d." else md
    rest = take_doi_url(ref, m["rest"])
    br = re.search(r"\[((?:Doctoral dissertation|Master'?s thesis|博士学位论文|硕士学位论文)[^\]]*)\]", rest)
    if br:
        ref["type"] = "D"
        inner = br.group(1)
        ref["degree"] = "博士" if ("Doctoral" in inner or "博士" in inner) else "硕士"
        parts = [x.strip() for x in inner.split(",", 1)]
        if len(parts) > 1:
            ref["publisher"] = parts[1]
        ref["title"] = rest[:br.start()].strip(" .")
        after = rest[br.end():].strip(" .")
        if after and not ref["publisher"]:
            ref["publisher"] = after
        return ref
    title, after = parse_title_rest(rest)
    ed = re.search(r"\s*\((\d+(?:st|nd|rd|th) ed\.|第\d+版|Rev\. ed\.)\)\s*$", title)
    if ed:
        ref["edition"] = ed.group(1)
        title = title[:ed.start()]
    ref["title"] = title.strip()
    mm = re.match(r"^In\s+(?P<eds>.+?)\s*\((?:Eds?\.|主?编)\),\s*(?P<book>.+?)(?:\s*\(pp?\.\s*(?P<p>[^)]+)\))?\.\s*(?P<pub>.*)$", after)
    if mm:
        ref["type"] = "A"
        ref["editors"] = [p for p in (parse_person(x) for x in re.split(r",\s*(?:&\s*)?|\s+&\s+", mm["eds"])) if p]
        ref["container"] = mm["book"].strip()
        ref["pages"] = norm_pages(mm["p"] or "")
        ref["publisher"] = mm["pub"].strip(" .")
        if re.search(r"Proceedings|Conference|Symposium|Workshop|会议|论文集", ref["container"]):
            ref["type"] = "C"
        return ref
    mm = re.match(r"^(?P<j>[^,]+?),\s*(?P<v>\d+)(?:\s*\((?P<i>[^)]+)\))?(?:,\s*(?:Article\s+)?(?P<p>[\w\-–—]+))?\.?\s*$", after)
    if mm:
        ref["type"] = "J"
        ref["container"], ref["volume"], ref["issue"] = mm["j"].strip(), mm["v"], (mm["i"] or "").strip()
        ref["pages"] = norm_pages(mm["p"] or "")
        return ref
    mm = re.match(r"^(?P<j>[^,]+?),\s*(?P<p>[A-Z]?\d+[\w\-–]*)\.?$", after)
    if mm and ref["date"]:
        ref["type"] = "N"
        ref["container"], ref["pages"] = mm["j"], mm["p"]
        return ref
    if ref["url"] and (not after or len(after) < 60) and not ed:
        ref["type"] = "EB"
        ref["publisher"] = after.strip(" .")
        return ref
    rep = re.search(r"\((?:Report|Technical Report|Rep\.)[^)]*\)", ref["title"])
    ref["type"] = "R" if rep else "M"
    ref["publisher"] = after.strip(" .")
    return ref


# ---------- MLA ----------
def split_authors_mla(au, ref):
    au = au.strip().rstrip(".")
    if not au:
        return
    if re.search(r",?\s*et al\.?$", au):
        ref["et_al"] = True
        au = re.sub(r",?\s*et al\.?$", "", au)
    parts = re.split(r",?\s+and\s+", au)
    first = parts[0]
    people = []
    if "," in first and not has_cjk(first):
        bits = [x.strip() for x in first.split(",")]
        people.append(Person(fix_family_case(bits[0]), split_given(bits[1]) if len(bits) > 1 else []))
        for x in bits[2:]:
            p = parse_person(x)
            if p:
                people.append(p)
    else:
        for x in re.split(r",\s*|、", first):
            p = parse_person(x)
            if p:
                people.append(p)
    for x in parts[1:]:
        p = parse_person(x)
        if p:
            people.append(p)
    ref["authors"] = people


def mla_container(s, ref):
    s = s.strip(" .")
    bits = [x.strip() for x in s.split(",")]
    if bits:
        ref["container"] = bits[0]
    for b in bits[1:]:
        if m := re.match(r"vol\.\s*(\S+)", b):
            ref["volume"] = m.group(1)
        elif m := re.match(r"no\.\s*(\S+)", b):
            ref["issue"] = m.group(1)
        elif m := re.match(r"pp?\.\s*(.+)", b):
            ref["pages"] = norm_pages(m.group(1))
        elif m := re.match(r"edited by\s+(.+)", b):
            ref["editors"] = [p for p in (parse_person(x) for x in re.split(r"\s+and\s+", m.group(1))) if p]
        elif m := re.search(r"\b(1[5-9]\d\d|20\d\d)\b", b):
            ref["year"] = ref["year"] or m.group(1)
            if not re.fullmatch(r"\d{4}", b):
                ref["date"] = b
        elif b and not ref["publisher"]:
            ref["publisher"] = b


def parse_mla(line):
    ref = new_ref(line)
    ref["src"] = "MLA"
    t = take_doi_url(ref, norm_punct(line))
    m = re.match(r'^(?P<au>.*?)\.?\s*"(?P<ti>[^"]+?)[.,]?"\s*(?P<rest>.*)$', t)
    if m:
        split_authors_mla(m["au"], ref)
        ref["title"] = m["ti"].strip().rstrip(".")
        rest = m["rest"].strip(" .")
        mla_container(rest, ref)
        if ref["volume"] or ref["issue"]:
            ref["type"] = "J"
        elif ref["editors"]:
            ref["type"] = "C" if re.search(r"Proceedings|Conference|会议", ref["container"]) else "A"
        elif ref["url"]:
            ref["type"] = "EB"
        elif ref["pages"] and ref["date"]:
            ref["type"] = "N"
        else:
            ref["type"] = "J"
        return ref
    segs = [x.strip() for x in re.split(r"\.\s+", t) if x.strip()]
    if len(segs) >= 3:
        split_authors_mla(segs[0], ref)
        ref["title"] = segs[1]
        tail = ". ".join(segs[2:])
        if m := re.match(r"^(\d+(?:st|nd|rd|th) ed)\.?,?\s*", tail):
            ref["edition"] = m.group(1) + "."
            tail = tail[m.end():]
        d = re.search(r"(PhD|Doctoral|MA|Master'?s)\s+(dissertation|thesis)", tail, re.I)
        if d:
            ref["type"] = "D"
            ref["degree"] = "博士" if d.group(1).lower() in ("phd", "doctoral") else "硕士"
            tail = tail.replace(d.group(0), "")
        else:
            ref["type"] = "M"
        tail = tail.strip(" .")
        yr = re.match(r"^(.*?),\s*(\d{4})$", tail)
        if yr:
            ref["publisher"], ref["year"] = yr.group(1).strip(), yr.group(2)
        else:
            mla_container("x, " + tail, ref)
        return ref
    return parse_free(line)


# ---------- 没有格式标记的（多半是从网上、知网复制来的） ----------
def parse_free(line):
    ref = new_ref(line)
    ref["src"] = "未知格式"
    t = take_doi_url(ref, norm_punct(line))
    segs = [x.strip() for x in re.split(r"\.\s+", t) if x.strip()]
    if len(segs) >= 3:
        split_authors_gb(segs[0], ref)
        ref["title"] = segs[1]
        rest = ". ".join(segs[2:])
    elif len(segs) == 2:
        ref["title"], rest = segs
    else:
        ref["title"], rest = t, ""
    mm = re.match(r"^(?P<j>.+?),\s*(?P<y>\d{4})(?:,\s*(?P<v>[\w.]+))?(?:\s*\((?P<i>[^)]+)\))?(?:\s*:\s*(?P<p>[\w\-–—~]+))?", rest)
    if mm and (mm["v"] or mm["i"] or mm["p"]):
        ref.update(type="J", container=mm["j"].strip(), year=mm["y"], volume=mm["v"] or "", issue=mm["i"] or "",
                   pages=norm_pages(mm["p"] or ""))
    elif re.search(r"大学|学院|University", rest) and re.search(r"学位|论文|dissertation|thesis", t, re.I):
        ref["type"] = "D"
        pub_info(rest, ref)
    elif rest:
        ref["type"] = "M"
        pub_info(rest, ref)
    elif ref["url"]:
        ref["type"] = "EB"
    else:
        ref["type"] = "Z"
    ref["flags"].append("没认出是哪种格式（没有 [J]、(2020). 这类标记），按「作者. 题名. 出处」猜的，类型和字段要核对")
    return ref


def parse_line(line):
    body, _ = strip_number(line)
    style = detect(body)
    if style == "gb":
        return parse_gb(body)
    if style == "apa":
        return parse_apa(body)
    if style == "mla":
        return parse_mla(body)
    return parse_free(body)


# ---------- BibTeX ----------
BIB_TYPES = {"article": "J", "book": "M", "phdthesis": "D", "mastersthesis": "D", "thesis": "D",
             "inproceedings": "C", "conference": "C", "proceedings": "M", "incollection": "A", "inbook": "A",
             "techreport": "R", "report": "R", "misc": "Z", "online": "EB", "electronic": "EB", "webpage": "EB",
             "patent": "P", "standard": "S", "newspaper": "N", "unpublished": "Z", "manual": "M", "booklet": "M"}


def bib_value(s, i):
    """从 i 开始读一个 {…} 或 "…" 或数字，返回 (值, 结束位置)"""
    while i < len(s) and s[i] in " \t\r\n":
        i += 1
    if i >= len(s):
        return "", i
    if s[i] == "{":
        depth, j = 0, i
        while j < len(s):
            if s[j] == "{":
                depth += 1
            elif s[j] == "}":
                depth -= 1
                if depth == 0:
                    return s[i + 1:j], j + 1
            j += 1
        return s[i + 1:], len(s)
    if s[i] == '"':
        j = i + 1
        depth = 0
        while j < len(s):
            if s[j] == "{":
                depth += 1
            elif s[j] == "}":
                depth -= 1
            elif s[j] == '"' and depth == 0:
                return s[i + 1:j], j + 1
            j += 1
        return s[i + 1:], len(s)
    m = re.match(r"[^,}\s]+", s[i:])
    return (m.group(0), i + m.end()) if m else ("", i)


def clean_tex(v):
    v = re.sub(r"\\(?:textit|textbf|emph|mkbibquote)\{([^}]*)\}", r"\1", v)
    v = re.sub(r"\\['`^\"~=.uvHc]\{?([A-Za-z])\}?", r"\1", v)
    v = v.replace("\\&", "&").replace("--", "-").replace("~", " ").replace("{", "").replace("}", "")
    return re.sub(r"\s+", " ", v).strip()


def parse_bib(text):
    out = []
    for m in re.finditer(r"@(\w+)\s*\{\s*([^,\s]*)\s*,", text):
        kind = m.group(1).lower()
        if kind in ("comment", "string", "preamble"):
            continue
        i = m.end()
        fields = {}
        while i < len(text):
            mm = re.match(r"\s*,?\s*([A-Za-z_\-]+)\s*=\s*", text[i:])
            if not mm:
                break
            key = mm.group(1).lower()
            val, i = bib_value(text, i + mm.end())
            fields[key] = val
            nx = re.match(r"\s*,?\s*\}", text[i:])
            if nx:
                i += nx.end()
                break
        raw = text[m.start():i].strip()
        ref = new_ref(raw)
        ref["src"] = "BibTeX"
        ref["type"] = BIB_TYPES.get(kind, "Z")
        if ref["type"] == "Z" and fields.get("url"):
            ref["type"] = "EB"
        for a in re.split(r"\s+and\s+", clean_tex(fields.get("author", ""))):
            if a.strip().lower() == "others":
                ref["et_al"] = True
            elif a.strip():
                p = parse_person(a)
                if p:
                    ref["authors"].append(p)
        ref["editors"] = [p for p in (parse_person(a) for a in re.split(r"\s+and\s+", clean_tex(fields.get("editor", "")))) if p]
        ref["title"] = clean_tex(fields.get("title", ""))
        ref["container"] = clean_tex(fields.get("journal") or fields.get("journaltitle") or fields.get("booktitle") or "")
        ref["year"] = re.sub(r"\D", "", clean_tex(fields.get("year") or fields.get("date", "")))[:4]
        ref["volume"] = clean_tex(fields.get("volume", ""))
        ref["issue"] = clean_tex(fields.get("number") or fields.get("issue") or "")
        ref["pages"] = norm_pages(clean_tex(fields.get("pages", "")))
        ref["publisher"] = clean_tex(fields.get("publisher") or fields.get("school") or fields.get("institution")
                                     or fields.get("organization") or "")
        ref["place"] = clean_tex(fields.get("address") or fields.get("location") or "")
        ref["edition"] = clean_tex(fields.get("edition", ""))
        ref["doi"] = re.sub(r"^.*?(10\.)", r"\1", clean_tex(fields.get("doi", ""))) if fields.get("doi") else ""
        ref["url"] = clean_tex(fields.get("url", ""))
        ref["accessed"] = clean_tex(fields.get("urldate", ""))
        if kind == "phdthesis":
            ref["degree"] = "博士"
        elif kind == "mastersthesis":
            ref["degree"] = "硕士"
        if ref["type"] in ("J",) and ref["issue"] and not ref["volume"]:
            pass
        out.append(ref)
    return out


# ---------- RIS ----------
RIS_TYPES = {"JOUR": "J", "JFULL": "J", "MGZN": "J", "EJOUR": "J", "BOOK": "M", "EBOOK": "M", "THES": "D",
             "CONF": "C", "CPAPER": "C", "CHAP": "A", "ECHAP": "A", "RPRT": "R", "ELEC": "EB", "WEB": "EB",
             "BLOG": "EB", "NEWS": "N", "PAT": "P", "STAND": "S", "GEN": "Z"}


def parse_ris(text):
    out, cur = [], None
    for line in text.splitlines():
        m = re.match(r"^([A-Z][A-Z0-9])\s{1,2}-\s?(.*)$", line.rstrip())
        if not m:
            continue
        tag, val = m.group(1), m.group(2).strip()
        if tag == "TY":
            cur = new_ref("")
            cur["src"] = "RIS"
            cur["type"] = RIS_TYPES.get(val.upper(), "Z")
            cur["_sp"] = cur["_ep"] = ""
            cur["raw"] = line
            continue
        if cur is None:
            continue
        cur["raw"] += "\n" + line
        if tag in ("AU", "A1"):
            if re.fullmatch(r"(et al\.?|等)", val):
                cur["et_al"] = True
            else:
                p = parse_person(val)
                if p:
                    cur["authors"].append(p)
        elif tag in ("ED", "A2", "A3") and cur["type"] in ("A", "C"):
            p = parse_person(val)
            if p:
                cur["editors"].append(p)
        elif tag in ("TI", "T1"):
            cur["title"] = val
        elif tag in ("T2", "JO", "JF", "JA", "BT", "J2") and not cur["container"]:
            cur["container"] = val
        elif tag in ("PY", "Y1", "DA") and not cur["year"]:
            y = re.search(r"\d{4}", val)
            cur["year"] = y.group(0) if y else ""
        elif tag == "VL":
            cur["volume"] = val
        elif tag in ("IS", "CP"):
            cur["issue"] = val
        elif tag == "SP":
            cur["_sp"] = val
        elif tag == "EP":
            cur["_ep"] = val
        elif tag == "PB":
            cur["publisher"] = val
        elif tag == "CY":
            cur["place"] = val
        elif tag == "DO":
            cur["doi"] = re.sub(r"^.*?(10\.)", r"\1", val)
        elif tag == "UR" and not cur["url"]:
            cur["url"] = val
        elif tag == "ET":
            cur["edition"] = val
        elif tag == "Y2":
            cur["accessed"] = val
        elif tag == "M3" and cur["type"] == "D":
            cur["degree"] = "博士" if re.search(r"博士|Doctor|PhD", val, re.I) else "硕士"
        elif tag == "ER":
            sp, ep = cur.pop("_sp"), cur.pop("_ep")
            cur["pages"] = norm_pages(f"{sp}-{ep}" if sp and ep else sp)
            out.append(cur)
            cur = None
    return out
