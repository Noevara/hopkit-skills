"""Word、PPT 按段拆出要翻的文字（格式写成 {1}…{/1}，图片、页码、脚注写成 {#1}），再按原来的格式把译文填回去。"""
from __future__ import annotations

import copy
import hashlib
import re
import zipfile
from pathlib import Path

from lxml import etree
from xml.dom import XML_NAMESPACE

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
XML_NS = XML_NAMESPACE  # xml:space 所在的命名空间


def w(t):
    return f"{{{W}}}{t}"


def a(t):
    return f"{{{A}}}{t}"


TOKEN = re.compile(r"\{(\d+)\}|\{/(\d+)\}|\{#(\d+)\}|\{br\}|\{tab\}")
LETTER = re.compile(r"[A-Za-zÀ-ɏͰ-ϿЀ-ӿ\u0600-\u06ff\u0e00-\u0e7f぀-ヿ㐀-鿿가-힯]")
CJK = re.compile(r"[぀-ヿ㐀-鿿가-힯]")

PARTS = {
    "docx": [(r"word/document\.xml", "正文"), (r"word/header\d*\.xml", "页眉页脚"), (r"word/footer\d*\.xml", "页眉页脚"),
             (r"word/footnotes\.xml", "脚注尾注"), (r"word/endnotes\.xml", "脚注尾注"), (r"word/diagrams/data\d*\.xml", "SmartArt"),
             (r"word/diagrams/drawing\d*\.xml", "SmartArt"), (r"word/charts/chart\d*\.xml", "图表")],
    "pptx": [(r"ppt/slides/slide\d+\.xml", "幻灯片"), (r"ppt/notesSlides/notesSlide\d+\.xml", "备注"),
             (r"ppt/diagrams/data\d*\.xml", "SmartArt"), (r"ppt/diagrams/drawing\d*\.xml", "SmartArt"), (r"ppt/charts/chart\d*\.xml", "图表")],
}

TEXT_W = {w("rPr"), w("t"), w("tab"), w("br"), w("cr"), w("lastRenderedPageBreak"), w("softHyphen"), w("noBreakHyphen")}
FLAT_W = {w("ins"), w("smartTag"), w("customXml"), w("moveTo"), w("dir"), w("bdo")}
DROP_W = {w("del"), w("moveFrom"), w("proofErr"), w("moveFromRangeStart"), w("moveFromRangeEnd"), w("moveToRangeStart"), w("moveToRangeEnd")}
START = {w("bookmarkStart"), w("commentRangeStart"), w("permStart")}
END = {w("bookmarkEnd"), w("commentRangeEnd"), w("permEnd")}
NOISE_W = {w("lang"), w("noProof"), w("szCs"), w("bCs"), w("iCs"), w("rtl")}
NOISE_ATTR = {"lang", "altLang", "dirty", "err", "smtClean", "smtId", "noProof", "bmk"}
# w:rPr 里子元素的顺序（Word 按这个顺序校验）
RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss",
             "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs",
             "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
             "specVanish", "oMath"]
PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr",
             "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
             "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
             "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle",
             "rPr", "sectPr", "pPrChange"]
ARPR_ORDER = ["ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag", "highlight",
              "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"]


def put(parent, el, order, ns):
    """按 schema 顺序把 el 放进 parent（同名的先删掉）"""
    name = el.tag.split("}")[1]
    for old in parent.findall(f"{{{ns}}}{name}"):
        parent.remove(old)
    after = set(order[order.index(name) + 1:])
    for i, c in enumerate(parent):
        if isinstance(c.tag, str) and c.tag.split("}")[-1] in after:
            parent.insert(i, el)
            return
    parent.append(el)


def sig(rpr, kind):
    if rpr is None:
        return ""
    c = copy.deepcopy(rpr)
    if kind == "w":
        for x in list(c):
            if x.tag in NOISE_W:
                c.remove(x)
        for x in c.iter(w("rFonts")):
            x.attrib.pop(w("hint"), None)
    else:
        for k in list(c.attrib):
            if k in NOISE_ATTR:
                del c.attrib[k]
    return etree.tostring(c, method="c14n").decode()


class Para:
    def __init__(self, el, part, area):
        self.el, self.part, self.area = el, part, area
        self.kind = "w" if el.tag == w("p") else "a"
        self.ppr = self.endpr = None
        self.items = []  # ("text", key, s) / ("fix", el) / ("start"|"end", el)
        self.rpr, self.link = {}, {}
        self.src = None
        self.groups, self.ph = {}, {}
        self.lead, self.trail, self.starts, self.ends = [], [], [], []
        self.dom = None
        self.fields = 0
        self.pre = self.post = ""

    # ------------------------------------------------ 拆
    def scan(self, state):
        for ch in self.el:
            self._walk(ch, None, state)
        self._build()

    def _text_item(self, run, link, s):
        rpr = run.find(w("rPr") if self.kind == "w" else a("rPr"))
        key = (id(link) if link is not None else 0, sig(rpr, self.kind))
        self.rpr.setdefault(key, rpr)
        if link is not None:
            self.link.setdefault(key, link)
        self.items.append(("text", key, s))

    def _walk(self, ch, link, state):
        tag = ch.tag
        if not isinstance(tag, str):
            return
        if self.kind == "a":
            if tag == a("pPr"):
                self.ppr = ch
            elif tag == a("endParaRPr"):
                self.endpr = ch
            elif tag == a("r"):
                t = ch.find(a("t"))
                self._text_item(ch, None, ((t.text or "") if t is not None else "").replace("\t", "{tab}"))
            elif tag == a("br"):
                self._text_item(ch, None, "{br}")
            else:
                self.items.append(("fix", ch))
            return
        if tag == w("pPr"):
            self.ppr = ch
        elif tag in DROP_W:
            state["changes"] += tag in (w("del"), w("moveFrom"))
        elif tag in FLAT_W:
            state["changes"] += tag in (w("ins"), w("moveTo"))
            for c in ch:
                self._walk(c, link, state)
        elif tag in START:
            self.items.append(("start", ch))
        elif tag in END:
            self.items.append(("end", ch))
        elif tag == w("hyperlink") and link is None and all(self._is_text_run(r, state, peek=True) for r in ch.iter(w("r"))):
            for c in ch:
                self._walk(c, ch, state)
        elif tag == w("r"):
            if self._is_text_run(ch, state):
                s = ""
                for c in ch:
                    if c.tag == w("t"):
                        s += c.text or ""
                    elif c.tag == w("tab"):
                        s += "{tab}"
                    elif c.tag in (w("br"), w("cr")):
                        s += "{br}"
                    elif c.tag == w("noBreakHyphen"):
                        s += "‑"
                self._text_item(ch, link, s)
            else:
                self.items.append(("fix", ch))
        else:
            if tag == w("fldSimple"):
                self.fields += 1
            self.items.append(("fix", ch))

    def _is_text_run(self, r, state, peek=False):
        fc = r.find(w("fldChar"))
        if fc is not None:
            if not peek:
                t = fc.get(w("fldCharType"))
                if t == "begin":
                    state["depth"] += 1
                    self.fields += 1
                elif t == "end":
                    state["depth"] = max(0, state["depth"] - 1)
            return False
        if state["depth"] > 0:
            return False
        for c in r:
            if c.tag not in TEXT_W:
                return False
            if c.tag == w("br") and c.get(w("type")) not in (None, "textWrapping"):
                return False
        return True

    def _build(self):
        idx = [i for i, it in enumerate(self.items) if it[0] == "text"]
        if not idx:
            self.lead = [it[1] for it in self.items if it[0] == "fix"]
            return
        txt = "".join(self.items[i][2] for i in idx)
        lo, hi = idx[0], idx[-1]
        for i, it in enumerate(self.items):
            if it[0] == "start":
                self.starts.append(it[1])
            elif it[0] == "end":
                self.ends.append(it[1])
            elif it[0] == "fix" and i < lo:
                self.lead.append(it[1])
            elif it[0] == "fix" and i > hi:
                self.trail.append(it[1])
        if not LETTER.search(TOKEN.sub("", txt)):
            return
        cnt = {}
        for i in idx:
            _, k, s = self.items[i]
            cnt[k] = cnt.get(k, 0) + len(s.strip())
        self.dom = max(cnt, key=lambda k: (cnt[k], -idx.index(next(i for i in idx if self.items[i][1] == k))))
        num = {}
        out, cur, last_ph = [], None, None
        for it in self.items[lo:hi + 1]:
            if it[0] == "fix":
                if cur is not None:
                    out.append(f"{{/{num[cur]}}}")
                    cur = None
                if last_ph is None:
                    last_ph = len(self.ph) + 1
                    self.ph[last_ph] = []
                    out.append(f"{{#{last_ph}}}")
                self.ph[last_ph].append(it[1])
                continue
            if it[0] != "text":
                continue
            _, k, s = it
            last_ph = None
            if not s.strip() and "{" not in s:
                k = cur if cur is not None else self.dom
            if k == self.dom:
                if cur is not None:
                    out.append(f"{{/{num[cur]}}}")
                    cur = None
            elif cur != k:
                if cur is not None:
                    out.append(f"{{/{num[cur]}}}")
                if k not in num:
                    num[k] = len(num) + 1
                    self.groups[num[k]] = k
                out.append(f"{{{num[k]}}}")
                cur = k
            out.append(s)
        if cur is not None:
            out.append(f"{{/{num[cur]}}}")
        raw = "".join(out)
        self.src = raw.strip()
        self.pre = raw[:len(raw) - len(raw.lstrip())]  # 段首段尾的空格（代码缩进、全角空格缩进）填回去时补上
        self.post = raw[len(raw.rstrip()):]

    # ------------------------------------------------ 填
    def _rpr(self, key, font=None, gray=False):
        tpl = self.rpr.get(key)
        if self.kind == "w":
            r = copy.deepcopy(tpl) if tpl is not None else etree.Element(w("rPr"))
            if font:
                f = r.find(w("rFonts"))
                f = copy.deepcopy(f) if f is not None else etree.Element(w("rFonts"))
                f.attrib.pop(w("hint"), None)
                if CJK.search(font):
                    f.set(w("eastAsia"), font)
                else:
                    f.set(w("ascii"), font)
                    f.set(w("hAnsi"), font)
                put(r, f, RPR_ORDER, W)
            if gray:
                c = etree.Element(w("color"))
                c.set(w("val"), "808080")
                put(r, c, RPR_ORDER, W)
            return r if len(r) or r.attrib else None
        r = copy.deepcopy(tpl) if tpl is not None else None
        if font:
            r = r if r is not None else etree.Element(a("rPr"))
            for name in (("ea",) if CJK.search(font) else ("latin",)):
                f = etree.Element(a(name))
                f.set("typeface", font)
                put(r, f, ARPR_ORDER, A)
        return r

    def fill(self, tr, font=None, gray=False, drop_fixed=False):
        """tr：译文（带 {1} {#1} 标记）；返回漏掉的占位数"""
        el = self.el
        tr = (tr or "").strip()
        if tr:
            tr = self.pre + tr + self.post
        kids = []
        content = []
        link_box = {}
        cur = self.dom

        def holder(key):
            lk = self.link.get(key)
            if lk is None:
                return content
            box = link_box.get("last")
            if box is None or box[0] != key or content[-1] is not box[1]:
                h = lk.makeelement(lk.tag, dict(lk.attrib))
                content.append(h)
                box = (key, h)
                link_box["last"] = box
            return box[1]

        def emit(text, key, special=None):
            if not text and not special:
                return
            rp = self._rpr(key, font, gray)
            if self.kind == "w":
                r = etree.Element(w("r"))
                if rp is not None:
                    r.append(rp)
                if special == "br":
                    etree.SubElement(r, w("br"))
                elif special == "tab":
                    etree.SubElement(r, w("tab"))
                else:
                    t = etree.SubElement(r, w("t"))
                    t.text = text
                    t.set(f"{{{XML_NS}}}space", "preserve")
                holder(key).append(r)
                return
            if special == "br":
                b = etree.Element(a("br"))
                if rp is not None:
                    b.append(rp)
                content.append(b)
                return
            r = etree.Element(a("r"))
            if rp is not None:
                r.append(rp)
            t = etree.SubElement(r, a("t"))
            t.text = text.replace("{tab}", "\t") if special is None else "\t"
            content.append(r)

        used = set()
        pos = 0
        for m in TOKEN.finditer(tr):
            emit(tr[pos:m.start()], cur)
            pos = m.end()
            g = m.group(0)
            if m.group(1):
                cur = self.groups.get(int(m.group(1)), cur)
            elif m.group(2):
                cur = self.dom
            elif m.group(3):
                n = int(m.group(3))
                if n in self.ph and n not in used:
                    used.add(n)
                    if not drop_fixed:
                        content.extend(self.ph[n])
            elif g == "{br}":
                emit("", cur, "br")
            elif g == "{tab}":
                emit("", cur, "tab")
        emit(tr[pos:], cur)
        missing = [n for n in self.ph if n not in used]
        if not drop_fixed:
            for n in missing:
                content.extend(self.ph[n])
        for c in list(el):
            el.remove(c)
        if self.ppr is not None:
            kids.append(self.ppr)
        if not drop_fixed:
            kids += self.starts + self.lead
        kids += content
        if not drop_fixed:
            kids += self.trail + self.ends
        if self.endpr is not None:
            kids.append(self.endpr)
        for k in kids:
            el.append(k)
        return len(missing)


def kind_of(path):
    s = Path(path).suffix.lower()
    if s in (".docx", ".docm", ".dotx"):
        return "docx"
    if s in (".pptx", ".pptm", ".potx"):
        return "pptx"
    return None


def _nat(name):
    return [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", name)]


class Doc:
    def __init__(self, path, notes=True):
        self.path = Path(path)
        self.kind = kind_of(path)
        data = self.path.read_bytes()
        self.finger = hashlib.sha1(data).hexdigest()[:10]
        self.zip = zipfile.ZipFile(self.path)
        names = self.zip.namelist()
        self.roots, self.paras, self.area = {}, [], {}
        self.changes = self.fields = self.pics = self.txbx = 0
        self.has_toc = False
        parser = etree.XMLParser(huge_tree=True, remove_blank_text=False)
        order = []
        for pat, area in PARTS[self.kind]:
            if area == "备注" and not notes:
                continue
            order += sorted(((n, area) for n in names if re.fullmatch(pat, n)), key=lambda x: _nat(x[0]))
        for name, area in order:
            root = etree.fromstring(self.zip.read(name), parser)
            self.roots[name] = root
            state = {"depth": 0, "changes": 0}
            for p in list(root.iter(w("p"), a("p"))):
                ar = area
                if self.kind == "docx" and any(x.tag == w("txbxContent") for x in p.iterancestors()):
                    ar = "文本框"
                pa = Para(p, name, ar)
                pa.scan(state)
                self.fields += pa.fields
                self.paras.append(pa)
            self.changes += state["changes"]
            self.pics += sum(1 for _ in root.iter("{http://schemas.openxmlformats.org/drawingml/2006/picture}pic"))
            if self.kind == "docx":
                self.has_toc |= any("TOC" in (x.text or "") for x in root.iter(w("instrText"))) or any(
                    "TOC" in (x.get(w("instr")) or "") for x in root.iter(w("fldSimple")))
        self.segs = {}  # src -> id
        self.order = []  # [(id, src, area, part)]
        for pa in self.paras:
            if pa.src is None:
                continue
            if pa.src not in self.segs:
                sid = f"P{len(self.segs) + 1:04d}"
                self.segs[pa.src] = sid
                self.order.append((sid, pa.src, pa.area, pa.part))
        self.zip.close()

    def area_count(self):
        out = {}
        for pa in self.paras:
            if pa.src is not None:
                out[pa.area] = out.get(pa.area, 0) + 1
        return out

    def fill(self, trans, out, font=None, bilingual=False):
        """trans：id -> 译文；返回 (填了几段, 漏了几段, 占位放到段尾几处, 每页 [(part, 原宽, 译宽)])"""
        done = miss = moved = 0
        width = {}
        for pa in self.paras:
            if pa.src is None:
                continue
            sid = self.segs[pa.src]
            tr = trans.get(sid)
            if tr is None:
                miss += 1
                continue
            if bilingual and pa.kind == "w" and pa.part == "word/document.xml" and pa.area == "正文":
                twin = copy.deepcopy(pa.el)
                tp = Para(twin, pa.part, pa.area)
                tp.scan({"depth": 0, "changes": 0})
                if tp.src is not None:
                    if tp.ppr is not None:
                        for x in tp.ppr.findall(w("sectPr")):
                            tp.ppr.remove(x)
                        npr = etree.Element(w("numPr"))  # numId 0：不编号（样式自带编号时也关掉）
                        etree.SubElement(npr, w("ilvl")).set(w("val"), "0")
                        etree.SubElement(npr, w("numId")).set(w("val"), "0")
                        put(tp.ppr, npr, PPR_ORDER, W)
                        if tp.ppr.find(w("pStyle")) is not None:
                            o = etree.Element(w("outlineLvl"))
                            o.set(w("val"), "9")
                            put(tp.ppr, o, PPR_ORDER, W)
                    tp.fill(tp.src, gray=True, drop_fixed=True)
                    pa.el.addprevious(twin)
            moved += pa.fill(tr, font)
            done += 1
            k = width.setdefault(pa.part, [0, 0])
            k[0] += vis_width(pa.src)
            k[1] += vis_width(tr)
        zin = zipfile.ZipFile(self.path)
        out.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename in self.roots:
                    data = etree.tostring(self.roots[info.filename], xml_declaration=True, encoding="UTF-8", standalone=True)
                else:
                    data = zin.read(info.filename)
                zout.writestr(info, data)
        zin.close()
        return done, miss, moved, [(p, a_, b) for p, (a_, b) in width.items()]


def plain(s):
    return TOKEN.sub(" ", s or "")


def vis_width(s):
    t = plain(s)
    return sum(2 if CJK.match(c) else 1 for c in t)
