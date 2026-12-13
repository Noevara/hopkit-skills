"""页面 SEO 审计：读页面清单（页面、标题、描述、H1、H2数、正文字数、主关键词、关键词出现次数、
图片数、图片 alt 数、内链数、外链数、canonical、状态码）或本地 HTML 文件，核对标题长度、
描述长度、H1 唯一、H2 数量、标题与描述重复、关键词密度、关键词是否出现在标题/描述/H1、
图片缺 alt、内链过少、canonical 缺失、状态码非 200，按页面打 0–100 分并排序，
出审计表、问题明细、修改清单三张表。全部在本机算，不联网、不抓取网页、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from html.parser import HTMLParser
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("页面审计只看本地给的表和文件：字数、链接数、alt 数都按清单里填的算，不抓取线上页面；"
            "分数是改稿优先级参考，不是搜索引擎的实际排名。")

# ---------- 默认口径 ----------

CFG = {
    "title_min": 30, "title_max": 60,
    "desc_min": 70, "desc_max": 160,
    "density_min": 0.5, "density_max": 2.5,
    "h2_min": 2, "min_ilinks": 3,
}

# 每项固定扣分（满分 100，扣到 0 为止）
DEDUCT = {
    "标题缺失": 30, "标题过短": 10, "标题过长": 10, "关键词不在标题": 8,
    "描述缺失": 15, "描述过短": 4, "描述过长": 6, "标题描述重复": 8, "关键词不在描述": 5,
    "H1 缺失": 20, "H1 重复": 15, "关键词不在H1": 6,
    "H2 过少": 8,
    "正文字数为空": 8, "密度过低": 5, "密度过高": 10,
    "图片缺 alt": 12,          # 按缺图比例扣，最多 12 分
    "内链不足": 8,
    "canonical 缺失": 6,
    "状态码异常": 25,
}

# ---------- 表头 ----------

ALIASES = {
    "page": ("页面", "页面地址", "页面名称", "网址", "链接", "url", "文件名", "地址", "页面url", "页面路径"),
    "title": ("标题", "页面标题", "title", "tdk标题", "网页标题", "seo标题", "标题(title)"),
    "desc": ("描述", "页面描述", "meta描述", "description", "摘要", "描述(description)", "页面描述(meta)"),
    "h1": ("h1", "一级标题", "h1标题", "h1(一级标题)"),
    "h2": ("h2数", "h2数量", "二级标题数", "h2个数", "二级标题数量", "h2(数量)"),
    "words": ("正文字数", "字数", "正文长度", "内容字数", "正文词数", "字数(正文)"),
    "kw": ("主关键词", "主要关键词", "目标关键词", "关键词", "keyword", "主词", "核心词"),
    "kwcnt": ("关键词出现次数", "出现次数", "关键词次数", "词频", "出现次数(关键词)"),
    "imgs": ("图片数", "图片数量", "图片个数", "img数", "图数"),
    "alts": ("图片alt数", "alt数", "有alt的图片数", "图片alt数量", "alt数量", "带alt图片数"),
    "ilinks": ("内链数", "内链数量", "内部链接数", "站内链接数", "内链"),
    "elinks": ("外链数", "外链数量", "外部链接数", "站外链接数", "外链"),
    "canon": ("canonical", "规范链接", "规范网址", "canonical地址", "规范url"),
    "status": ("状态码", "http状态码", "状态代码", "返回码", "status", "状态"),
    "note": ("备注", "说明", "备注说明"),
}
ORDER = ["page", "title", "desc", "h1", "h2", "words", "kw", "kwcnt", "imgs", "alts",
         "ilinks", "elinks", "canon", "status", "note"]
CN = {"page": "页面", "title": "标题", "desc": "描述", "h1": "H1", "h2": "H2数",
      "words": "正文字数", "kw": "主关键词", "kwcnt": "关键词出现次数", "imgs": "图片数",
      "alts": "图片 alt 数", "ilinks": "内链数", "elinks": "外链数", "canon": "canonical",
      "status": "状态码", "note": "备注"}

H1_SPLIT = re.compile(r"[、,，;；/|]+")
SKIP_PAGE = ("合计", "小计", "总计", "汇总")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in ALIASES[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_cols(cols):
    if "page" not in cols or "title" not in cols:
        return -1
    return len(cols) + (2 if "h1" in cols else 0) + (2 if "words" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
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


# ---------- 基础解析 ----------

def parse_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s:
        return None
    m = re.fullmatch(r"([+-]?\d+)(?:\.0+)?", s)
    return int(m.group(1)) if m else None


def parse_num(v):
    """正文里的字数、图片数：认 1,200 和 1200，认不出给 None"""
    return parse_int(v)


def split_h1(v):
    """H1 列写文字；多个 H1 用 、 , ； / | 分开。整格写纯数字时当「H1 个数」看。"""
    s = str(v if v is not None else "").replace("　", " ").strip()
    if not s:
        return [], None
    m = re.fullmatch(r"\d{1,2}", s)
    if m:
        return [""] * int(s), int(s)
    parts = [x.strip() for x in H1_SPLIT.split(s) if x.strip()]
    return parts, len(parts)


def clean(s):
    return re.sub(r"\s+", " ", str(s if s is not None else "")).strip()


def wlen(s):
    """标题、描述的字数：不计空白"""
    return len(re.sub(r"\s+", "", str(s or "")))


# ---------- 本地 HTML ----------

EXTERNAL_PREFIX = ("http:", "https:", "//")
SKIP_LINK = ("javascript:", "mailto:", "tel:", "data:", "#")


class _PageParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.title, self.desc, self.canon = [], "", ""
        self.h1, self.h2, self.body = [], [], []
        self._buf, self._lvl = None, 0
        self._in_title = False
        self._in_head = 0
        self._skip = 0
        self.imgs = self.alts = 0
        self.hrefs = []

    def handle_starttag(self, tag, attrs):
        a = {str(k).lower(): (v or "") for k, v in attrs}
        t = tag.lower()
        if t == "head":
            self._in_head += 1
        elif t == "title":
            self._in_title = True
        elif t in ("script", "style", "noscript"):
            self._skip += 1
        elif t in ("h1", "h2"):
            self._lvl, self._buf = int(t[1]), []
        elif t == "img":
            self.imgs += 1
            if clean(a.get("alt", "")):
                self.alts += 1
        elif t == "a":
            href = str(a.get("href", "")).strip()
            if href:
                self.hrefs.append(href)
        elif t == "meta":
            n = (a.get("name") or a.get("property") or "").lower()
            if n in ("description", "og:description") and not self.desc:
                self.desc = clean(a.get("content", ""))
        elif t == "link":
            if "canonical" in (a.get("rel") or "").lower():
                self.canon = str(a.get("href", "")).strip()

    def handle_endtag(self, tag):
        t = tag.lower()
        if t == "head":
            self._in_head = max(0, self._in_head - 1)
        elif t == "title":
            self._in_title = False
        elif t in ("script", "style", "noscript"):
            self._skip = max(0, self._skip - 1)
        elif t in ("h1", "h2") and self._buf is not None:
            s = clean("".join(self._buf))
            if s:
                (self.h1 if self._lvl == 1 else self.h2).append(s)
            self._buf, self._lvl = None, 0

    def handle_data(self, data):
        if self._in_title:
            self.title.append(data)
            return
        if self._skip or self._in_head:
            return
        if self._buf is not None:
            self._buf.append(data)
        self.body.append(data)


def count_links(hrefs):
    inner = outer = 0
    for h in hrefs:
        low = h.strip().lower()
        if not low or low.startswith(SKIP_LINK):
            continue
        if low.startswith(EXTERNAL_PREFIX):
            outer += 1
        else:
            inner += 1
    return inner, outer


def read_html(f, kw=None):
    text = hk.read_text(f)
    p = _PageParser()
    try:
        p.feed(text)
        p.close()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 HTML 解析不了（{type(e).__name__}）：确认是完整的网页文件")
    body = clean("".join(p.body))
    words = len(re.sub(r"\s+", "", body))
    inner, outer = count_links(p.hrefs)
    return {
        "row": 1,
        "page": f.name,
        "title": clean("".join(p.title)),
        "desc": p.desc,
        "h1": p.h1,
        "h1n": len(p.h1),
        "h2n": len(p.h2),
        "words": words,
        "kw": clean(kw) if kw else "",
        "kwcnt": body.count(clean(kw)) if kw else None,
        "imgs": p.imgs,
        "alts": p.alts,
        "ilinks": inner,
        "elinks": outer,
        "canon": p.canon,
        "status": 200,
        "note": "本地 HTML 文件，状态码按 200 算",
    }


# ---------- 表 → 页面 ----------

def parse_pages(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(clean(v) for v in row):
            continue
        page = clean(g("page"))
        if not page:
            continue
        if page.startswith(SKIP_PAGE):
            continue
        h1s, h1n = split_h1(g("h1"))
        raw_status = g("status")
        status = parse_int(raw_status)
        out.append({
            "row": i + 1,
            "page": page,
            "title": clean(g("title")),
            "desc": clean(g("desc")),
            "h1": [x for x in h1s if x],
            "h1n": h1n,
            "h2n": parse_num(g("h2")),
            "words": parse_num(g("words")),
            "kw": clean(g("kw")),
            "kwcnt": parse_int(g("kwcnt")),
            "imgs": parse_num(g("imgs")),
            "alts": parse_num(g("alts")),
            "ilinks": parse_num(g("ilinks")),
            "elinks": parse_num(g("elinks")),
            "canon": clean(g("canon")),
            "status": status,
            "raw_status": clean(raw_status),
            "note": clean(g("note")),
        })
    return out


# ---------- 审计 ----------

def grade(s):
    return "良好" if s >= 90 else "待优化" if s >= 70 else "需改进" if s >= 50 else "问题多"


def analyze(pages, cfg):
    probs = []
    dicts = []

    def add(e, lv, item, what, fix, deduct=None):
        d = DEDUCT[item] if deduct is None else deduct
        e["items"].append(item)
        e["deduct"] += d
        probs.append({"lv": lv, "page": e["page"], "row": e["row"], "item": item,
                      "what": what, "fix": fix, "deduct": d})

    for e in pages:
        e = dict(e)
        e["items"], e["deduct"] = [], 0
        t, dsc, kw = e["title"], e["desc"], e["kw"]
        tl, dl = wlen(t), wlen(dsc)
        e["title_len"], e["desc_len"] = tl, dl

        # 标题
        if not t:
            add(e, "✘", "标题缺失", "标题空着", "写标题：主关键词 + 卖点 + 品牌，30–60 字，放搜索结果的第一行")
        else:
            if tl < cfg["title_min"]:
                add(e, "⚠", "标题过短", f"标题 {tl} 字，短于 {cfg['title_min']} 字",
                    f"补到 {cfg['title_min']}–{cfg['title_max']} 字：加上品类、人群、卖点、品牌；短标题容易被搜索引擎改写")
            elif tl > cfg["title_max"]:
                add(e, "⚠", "标题过长", f"标题 {tl} 字，超过 {cfg['title_max']} 字",
                    f"压到 {cfg['title_max']} 字以内：搜索结果只显示前 30 字左右，核心词和差异点往前放")

        # 描述
        if not dsc:
            add(e, "⚠", "描述缺失", "描述空着",
                f"写 70–160 字的描述：一句痛点 + 一句卖点 + 一句行动语，把主关键词自然写进去")
        else:
            if dl < cfg["desc_min"]:
                add(e, "·", "描述过短", f"描述 {dl} 字，短于 {cfg['desc_min']} 字",
                    f"补到 {cfg['desc_min']}–{cfg['desc_max']} 字：写清解决什么问题、和别家有什么不一样")
            elif dl > cfg["desc_max"]:
                add(e, "⚠", "描述过长", f"描述 {dl} 字，超过 {cfg['desc_max']} 字",
                    f"砍到 {cfg['desc_max']} 字以内：超出部分搜索结果里显示不出来")
            if t and wlen(re.sub(r"[\s，,。.！!？?：:；;、\-—_]+", "", dsc)) == \
                    wlen(re.sub(r"[\s，,。.！!？?：:；;、\-—_]+", "", t)):
                add(e, "⚠", "标题描述重复", "描述和标题内容一样", "描述重写：标题说是什么，描述说要解决什么、凭什么选你")

        # H1 / H2
        h1s = [x for x in e["h1"] if x]
        n1 = e["h1n"] if e["h1n"] is not None else len(h1s)
        if n1 == 0 or (not h1s and n1 == 0):
            add(e, "✘", "H1 缺失", "没有 H1", "每页写一个 H1，和标题同义不同字，含主关键词")
        elif n1 > 1:
            add(e, "✘", "H1 重复", f"这一页有 {n1} 个 H1",
                "一页只留一个 H1：其余的改成 H2，或者拆成独立页面")
        h2n = e["h2n"] if e["h2n"] is not None else 0
        e["h2n"] = h2n
        if h2n < cfg["h2_min"]:
            add(e, "⚠", "H2 过少", f"H2 只有 {h2n} 个（少于 {cfg['h2_min']}）",
                "正文按问题/场景分小节，每节一个 H2；没有小标题的长文搜索引擎读不出结构")

        # 关键词
        if not kw:
            e["density"] = None
        else:
            words = e["words"] or 0
            cnt = e["kwcnt"]
            if words < 0:
                add(e, "⚠", "正文字数为空", f"正文字数是 {words}，不能为负",
                    "填正文的实际字数（不含标点空白）")
                e["density"] = None
            elif not words:
                add(e, "⚠", "正文字数为空", "正文字数没填或为 0，算不出关键词密度",
                    "填上正文的实际字数（不含标点空白）；已经写完的页面直接数正文")
                e["density"] = None
            elif cnt is None:
                add(e, "·", "密度过低", f"关键词出现次数没填，按 0 次算",
                    "填上主关键词在正文里出现的次数，密度才准")
                e["density"] = 0.0
            else:
                dens = cnt * len(re.sub(r"\s+", "", kw)) / words * 100
                e["density"] = dens
                if dens > cfg["density_max"]:
                    add(e, "⚠", "密度过高", f"关键词密度 {dens:.2f}%，超过 {cfg['density_max']}%",
                        "删掉堆砌的同词，换成同义词、长尾词、人称代词；密度高不等于排名高")
                elif dens < cfg["density_min"]:
                    add(e, "·", "密度过低", f"关键词密度 {dens:.2f}%，低于 {cfg['density_min']}%",
                        "在首段、小标题、结尾各自然出现一次；别硬塞")
            low_t, low_d = t.lower(), dsc.lower()
            low_h1 = " ".join(h1s).lower()
            if t and kw.lower() not in low_t:
                add(e, "⚠", "关键词不在标题", f"标题里没有「{kw}」", "把主关键词写进标题前 15 字，别只写在最后")
            if dsc and kw.lower() not in low_d:
                add(e, "·", "关键词不在描述", f"描述里没有「{kw}」", "描述第一句带上主关键词，加粗的那部分要能对上搜索词")
            if h1s and kw.lower() not in low_h1:
                add(e, "·", "关键词不在H1", f"H1 里没有「{kw}」", "H1 是页面主题，主关键词必须出现一次")

        # 图片 alt
        imgs = e["imgs"] or 0
        alts = e["alts"] or 0
        if imgs < 0:
            add(e, "✘", "图片缺 alt", f"图片数是 {imgs}，不能为负", "填实际图片张数")
            imgs = 0
        if alts < 0:
            add(e, "✘", "图片缺 alt", f"带 alt 的图片数是 {alts}，不能为负", "填实际写了 alt 的图片张数")
            alts = 0
        if alts > imgs and imgs >= 0:
            add(e, "⚠", "图片缺 alt", f"带 alt 的图片 {alts} 张，比图片总数 {imgs} 张还多", "两个数对一下，alt 数不能超过图片数")
        if imgs > 0 and alts < imgs:
            missing = imgs - alts
            d = max(1, int(round(DEDUCT["图片缺 alt"] * missing / imgs)))
            lv = "✘" if alts == 0 else "⚠"
            add(e, lv, "图片缺 alt", f"{imgs} 张图里 {missing} 张没有 alt（有 alt {alts} 张）",
                "产品图写「品类+属性+场景」，装饰图写 alt=\"\"；alt 是图片搜索的唯一入口", d)

        # 内链
        il = e["ilinks"] or 0
        if il < 0:
            add(e, "✘", "内链不足", f"内链数是 {il}，不能为负", "填实际内链条数")
        elif il < cfg["min_ilinks"]:
            add(e, "⚠", "内链不足", f"内链只有 {il} 条（少于 {cfg['min_ilinks']}）",
                "正文里链到 3 个以上相关页：上一篇下一篇不算，要在正文中带锚文本")

        # canonical
        if not e["canon"]:
            add(e, "⚠", "canonical 缺失", "没有 canonical",
                "加一条 canonical 指向本页正式地址；列表页、带参数的页最容易重复收录")

        # 状态码
        st = e["status"]
        if st is None:
            e["status"] = 200
            if e.get("raw_status"):
                add(e, "⚠", "状态码异常", f"状态码认不出：{e['raw_status']}", "填 200、301、404、500 这种三位数字")
            else:
                add(e, "·", "状态码异常", "状态码空着，按 200 算", "填上实际返回码；没上线的页面照实写")
        elif st != 200:
            add(e, "✘", "状态码异常", f"状态码 {st}，不是 200",
                "301 改成直接链正式地址；404 要么补内容要么做 301；5xx 先查服务")

        e["score"] = max(0, 100 - e["deduct"])
        e["grade"] = grade(e["score"])
        e["issue_n"] = len(e["items"])
        dicts.append(e)

    dicts.sort(key=lambda x: (x["score"], x["page"]))
    order = {"✘": 0, "⚠": 1, "·": 2}
    probs.sort(key=lambda p: (order[p["lv"]], p["row"]))
    n = len(dicts) or 1
    res = {
        "pages": dicts, "problems": probs,
        "n": len(dicts),
        "avg": sum(x["score"] for x in dicts) / n,
        "good": sum(1 for x in dicts if x["score"] >= 90),
        "fair": sum(1 for x in dicts if 70 <= x["score"] < 90),
        "poor": sum(1 for x in dicts if 50 <= x["score"] < 70),
        "bad": sum(1 for x in dicts if x["score"] < 50),
        "must": sum(1 for p in probs if p["lv"] == "✘"),
        "warn": sum(1 for p in probs if p["lv"] == "⚠"),
        "info": sum(1 for p in probs if p["lv"] == "·"),
    }
    return res


def page_items(res, page, lv):
    return [p["item"] for p in res["problems"] if p["page"] == page and p["lv"] == lv]


def page_gain(res, page):
    """先改（✘）和建议改（⚠）改完能提多少分；顺手项不算进预计分"""
    return sum(p["deduct"] for p in res["problems"]
               if p["page"] == page and p["lv"] in ("✘", "⚠"))


def by_item(res):
    g = {}
    for p in res["problems"]:
        g.setdefault(p["item"], []).append(p)
    return dict(sorted(g.items(), key=lambda kv: (-len(kv[1]), kv[0])))


# ---------- 打印 ----------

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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def _setup():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["Font"](bold=True)
        c.fill = st["head_fill"]
        c.alignment = st["center"]
        c.border = st["box"]


def build_report(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _setup()
    box, wrap = st["box"], st["wrap"]
    Font = st["Font"]

    wb = Workbook()
    ws = wb.active
    ws.title = "审计表"
    head = ["序号", "页面", "分数", "等级", "问题数", "问题标记", "标题字数", "描述字数",
            "关键词密度", "H2数", "内链", "图片/带alt", "canonical", "状态码"]
    ws.append([f"页面 SEO 审计（{res['n']} 个页面，平均 {res['avg']:.1f} 分；按分数从低到高排）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, st)
    r0 = 4
    for i, e in enumerate(res["pages"], 1):
        ws.append([i, e["page"], e["score"], e["grade"], e["issue_n"],
                   "、".join(e["items"]) or "没问题",
                   e["title_len"], e["desc_len"],
                   None if e["density"] is None else round(e["density"], 2),
                   e["h2n"], e["ilinks"] or 0,
                   f"{e['imgs'] or 0}/{e['alts'] or 0}",
                   "有" if e["canon"] else "缺", e["status"]])
        r = r0 + i - 1
        fill = st["red"] if e["score"] < 50 else (st["yellow"] if e["score"] < 70 else
                                                 (st["green"] if e["score"] >= 90 else None))
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            if j == 9 and e["density"] is not None:
                ws.cell(r, j).number_format = "0.00"
            if fill:
                ws.cell(r, j).fill = fill
    for j, w in enumerate([6, 30, 7, 8, 7, 46, 9, 9, 11, 7, 7, 12, 10, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("问题明细")
    head2 = ["级别", "行号", "页面", "检查项", "问题", "怎么改", "扣分"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    for i, p in enumerate(res["problems"], 2):
        ws2.append([p["lv"], p["row"] or "", p["page"], p["item"], p["what"], p["fix"], p["deduct"]])
        fill = st["red"] if p["lv"] == "✘" else (st["yellow"] if p["lv"] == "⚠" else None)
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = wrap
            if fill:
                ws2.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 26, 14, 42, 54, 6], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("修改清单")
    head3 = ["序号", "页面", "当前分数", "先改（✘）", "建议改（⚠）", "顺手（·）",
             "改这两档能提分", "改后预计"]
    ws3.append(head3)
    _head(ws3, 1, head3, st)
    for i, e in enumerate(res["pages"], 2):
        must = page_items(res, e["page"], "✘")
        warn = page_items(res, e["page"], "⚠")
        info = page_items(res, e["page"], "·")
        gain = page_gain(res, e["page"])
        ws3.append([i - 1, e["page"], e["score"],
                    "、".join(must) or "—", "、".join(warn) or "—", "、".join(info) or "—",
                    gain, min(100, e["score"] + gain)])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = box
            ws3.cell(i, j).alignment = wrap
    for j, w in enumerate([6, 30, 9, 34, 40, 26, 9, 9], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "A2"

    ws4 = wb.create_sheet("口径说明")
    ws4["A1"] = "这份审计怎么算的"
    ws4["A1"].font = Font(bold=True, size=12)
    notes = [
        ("字数", "标题、描述按去掉空白后的字符数算，一个汉字、一个字母、一个数字都算 1 个字"),
        ("标题", f"默认 {meta['cfg']['title_min']}–{meta['cfg']['title_max']} 字，--title-min/--title-max 可改"),
        ("描述", f"默认 {meta['cfg']['desc_min']}–{meta['cfg']['desc_max']} 字，--desc-min/--desc-max 可改"),
        ("关键词密度", "关键词出现次数 × 主关键词字数 ÷ 正文字数，"
                       f"默认 {meta['cfg']['density_min']}%–{meta['cfg']['density_max']}%"),
        ("H1", "清单里 H1 列写文字；一页多个 H1 用 、,；/| 分开；整格写数字时当 H1 个数看"),
        ("H2", f"至少 {meta['cfg']['h2_min']} 个，--h2-min 可改"),
        ("缺 alt", "图片 alt 数少于图片数就报；按缺图比例扣分，最多扣 "
                   f"{DEDUCT['图片缺 alt']} 分"),
        ("内链", f"少于 {meta['cfg']['min_ilinks']} 条报「内链不足」，--min-ilinks 可改"),
        ("分数", "满分 100，按检查项固定扣分（见问题明细的扣分列），扣到 0 为止"),
        ("等级", "≥90 良好；70–89 待优化；50–69 需改进；<50 问题多"),
        ("HTML", "本地 HTML 只看文件里写的：title、meta description、H1/H2、正文文字、图片 alt、链接；"
                 "外链是带协议或 // 的链接，其余算内链；不抓取线上页面"),
        ("口径", DISCLAIM),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws4.cell(i, 1, k).font = Font(bold=True)
        ws4.cell(i, 2, v)
        ws4.cell(i, 1).border = box
        ws4.cell(i, 2).border = box
        ws4.cell(i, 2).alignment = wrap
    ws4.column_dimensions["A"].width = 14
    ws4.column_dimensions["B"].width = 82
    wb.save(str(out))


# ---------- 命令 ----------

def cfg_from(a):
    cfg = dict(CFG)
    pairs = [("title_min", a.title_min), ("title_max", a.title_max),
             ("desc_min", a.desc_min), ("desc_max", a.desc_max),
             ("density_min", a.density_min), ("density_max", a.density_max),
             ("h2_min", a.h2_min), ("min_ilinks", a.min_ilinks)]
    for k, v in pairs:
        if v is None:
            continue
        try:
            f = float(v) if k.startswith("density") else int(v)
        except (TypeError, ValueError):
            raise hk.UserError(f"--{k.replace('_', '-')} 要写数字：{v}")
        if k.startswith("density"):
            if f < 0:
                raise hk.UserError("密度阈值不能是负数")
            cfg[k] = f
        else:
            if f < 0:
                raise hk.UserError(f"--{k.replace('_', '-')} 不能是负数")
            cfg[k] = int(f)
    if cfg["title_min"] > cfg["title_max"]:
        raise hk.UserError("--title-min 不能大于 --title-max")
    if cfg["desc_min"] > cfg["desc_max"]:
        raise hk.UserError("--desc-min 不能大于 --desc-max")
    if cfg["density_min"] > cfg["density_max"]:
        raise hk.UserError("--density-min 不能大于 --density-max")
    return cfg


def load_pages(a):
    if a.html:
        f = hk.need_file(a.html, ".html", ".htm")
        pages = [read_html(f, a.kw)]
        return f, f.name, pages, {}, "html"
    if not a.file:
        raise hk.UserError("给一个页面清单 Excel，或者用 --html 指定本地网页文件")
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
            raise hk.UserError("没找到页面清单：表头里要有「页面」和「标题」两列")
        name, rows = best[1]
    hrow, cols, _ = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到页面表头：需要「页面」「标题」，表头放在前几行，别合并单元格")
    pages = parse_pages(rows, hrow, cols)
    if not pages:
        raise hk.UserError(f"「{name}」里只有表头，没有页面记录；先跑 sample 看看表该怎么填")
    return f, name, pages, cols, "table"


def summary(res):
    print(f"共 {res['n']} 个页面，平均 {res['avg']:.1f} 分；"
          f"良好 {res['good']}、待优化 {res['fair']}、需改进 {res['poor']}、问题多 {res['bad']}")
    print(f"问题 {len(res['problems'])} 条：✘ {res['must']}、⚠ {res['warn']}、· {res['info']}")

    print("\n一、按分数排（先修最差的）")
    rows = [[e["page"], e["score"], e["grade"], e["issue_n"],
             "、".join(e["items"][:4]) + ("…" if len(e["items"]) > 4 else "") or "没问题"]
            for e in res["pages"][:12]]
    if rows:
        print_table(["页面", "分数", "等级", "问题", "问题标记"], rows)
    if res["n"] > 12:
        print(f"（只列前 12 个，完整清单见「审计表」）")

    print("\n二、问题分类（按检查项）")
    g = by_item(res)
    rows = [[k, len(v), "、".join(sorted({p["page"] for p in v})[:3])
             + ("…" if len({p["page"] for p in v}) > 3 else "")] for k, v in g.items()]
    if rows:
        print_table(["检查项", "条数", "涉及的页面"], rows)

    print("\n三、修改清单（最差的 5 个页面）")
    for e in res["pages"][:5]:
        gain = page_gain(res, e["page"])
        print(f"  【{e['page']}】{e['score']} 分 → 先改 ✘ 和 ⚠ 能提 {gain} 分，"
              f"到 {min(100, e['score'] + gain)} 分")
        got = [p for p in res["problems"] if p["page"] == e["page"]]
        for p in got[:6]:
            print(f"    {p['lv']} {p['item']}：{p['fix']}")
        if len(got) > 6:
            print(f"    （还有 {len(got) - 6} 条，见「问题明细」）")
        if not got:
            print("    没问题。")


def cmd_audit(a):
    cfg = cfg_from(a)
    f, sheet, pages, cols, kind = load_pages(a)
    res = analyze(pages, cfg)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "页面审计报告.xlsx")
    meta = {
        "cfg": cfg,
        "note": (f"数据来源：{f.name}" + (f"（工作表「{sheet}」）" if kind == "table" else
                                         "（本地 HTML，状态码按 200 算）") +
                 f"；{res['n']} 个页面；" + DISCLAIM),
    }
    build_report(out, res, meta)

    print(f"读表：{f.name}" + (f"（工作表「{sheet}」）" if kind == "table" else "（本地 HTML）"))
    if cols:
        print("认出 " + str(len(cols)) + " 列：" + "、".join(CN[r] for r in ORDER if r in cols))
    summary(res)
    print("\n已生成：")
    print(f"  {out}")
    print("    审计表（分数、问题标记）+ 问题明细（一条一个问题 + 怎么改 + 扣分）"
          "+ 修改清单（每个页面先改什么、能提多少分）+ 口径说明")
    print("\n改过清单之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def _fmt_item_list(items, n=4):
    items = list(items)
    return "、".join(items[:n]) + ("…" if len(items) > n else "") if items else "—"


def cmd_check(a):
    if not a.file and not a.html:
        return self_test()
    cfg = cfg_from(a)
    f, sheet, pages, cols, kind = load_pages(a)
    res = analyze(pages, cfg)
    print(f"体检：{f.name}" + (f"（工作表「{sheet}」）" if kind == "table" else "（本地 HTML）") +
          f"，共 {res['n']} 个页面")
    worst, best = res["pages"][0], res["pages"][-1]
    print(f"平均 {res['avg']:.1f} 分；最低 {worst['page']} {worst['score']} 分，"
          f"最高 {best['page']} {best['score']} 分")

    want = ["标题过短", "标题过长", "描述过长", "H1 缺失", "H1 重复",
            "密度过高", "图片缺 alt", "内链不足", "状态码异常"]
    g = by_item(res)
    print("\n按检查项（体检必看的几项）：")
    rows = []
    for item in want:
        hit = g.get(item, [])
        pages_hit = sorted({p["page"] for p in hit})
        rows.append([item, len(hit), _fmt_item_list(pages_hit, 4) if pages_hit else "没有"])
    print_table(["检查项", "条数", "页面"], rows)

    other = {k: v for k, v in g.items() if k not in want}
    if other:
        print("\n另外：")
        for k, v in other.items():
            print(f"  {k} {len(v)} 条：" + _fmt_item_list(sorted({p['page'] for p in v}), 4))
    print(f"\n合计 {len(res['problems'])} 条问题：✘ {res['must']}、⚠ {res['warn']}、· {res['info']}")
    print("要出审计表、问题明细、修改清单，跑 audit 同一个文件。")
    return 0


def self_test():
    print("内置例子自检（页面 SEO 审计）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def P(row, page, title, desc, h1, h2n, words, kw, kwcnt, imgs, alts, ilinks,
          canon="c", status=200, note=""):
        h1s = [] if not h1 else (["", ""] if isinstance(h1, int) else [h1])
        return {"row": row, "page": page, "title": title, "desc": desc, "h1": h1s,
                "h1n": (h1 if isinstance(h1, int) else len(h1s)), "h2n": h2n, "words": words,
                "kw": kw, "kwcnt": kwcnt, "imgs": imgs, "alts": alts, "ilinks": ilinks,
                "elinks": 0, "canon": canon, "status": status, "raw_status": status,
                "note": note}

    GOOD_T = "儿童书包怎么选？小学生减负护脊双肩包选购指南（2026 年新版）"
    GOOD_D = ("从护脊设计、容量分区、面料重量三方面讲清儿童书包怎么选，附小学生书包重量建议和尺寸对照表，"
              "帮家长挑到孩子背得动的减负双肩包，挑到合适的再下单。")
    kw = "儿童书包"

    print("\n例子 1：各项都合格的页面 = 100 分")
    r = analyze([P(4, "/good", GOOD_T, GOOD_D + "护脊背板贴合背部，走一公里也不喊累。", "儿童书包怎么选", 3, 1000, kw, 5, 3, 3, 6)], CFG)
    e = r["pages"][0]
    ok(e["score"] == 100, f"满分 100（实际 {e['score']}，问题 {e['items']}）")
    ok(e["density"] is not None and abs(e["density"] - 2.0) < 1e-9,
       f"密度 = 5 次 × 4 字 ÷ 1000 字 = 2.00%（实际 {e['density']:.2f}%）")
    ok(e["issue_n"] == 0, f"没有问题（实际 {e['issue_n']} 条）")

    print("\n例子 2：标题过短、描述过长")
    r = analyze([P(5, "/short", "书包", GOOD_D, "书包推荐", 3, 1000, kw, 5, 3, 3, 6)], CFG)
    items = r["pages"][0]["items"]
    ok("标题过短" in items and "描述过长" not in items, f"标题 2 字 → 标题过短（{items}）")
    r = analyze([P(5, "/long", GOOD_T, "儿童书包" + "描述" * 83, "儿童书包怎么选", 3, 1000, kw, 5, 3, 3, 6)], CFG)
    e = r["pages"][0]
    ok(e["desc_len"] == 170 and "描述过长" in e["items"],
       f"描述 170 字 → 描述过长，扣 6（{e['desc_len']} 字，{e['items']}）")
    ok(e["score"] == 94, f"只有描述过长一项：100 − 6 = {e['score']}（应 94）")

    print("\n例子 3：H1 缺失、H1 重复")
    r = analyze([P(6, "/noh1", GOOD_T, GOOD_D, "", 3, 1000, kw, 5, 3, 3, 6)], CFG)
    e = r["pages"][0]
    ok("H1 缺失" in e["items"] and e["deduct"] >= 20, f"没 H1 → H1 缺失，扣 20（{e['items']}）")
    r = analyze([P(6, "/twoh1", GOOD_T, GOOD_D, 2, 3, 1000, kw, 5, 3, 3, 6)], CFG)
    e = r["pages"][0]
    ok("H1 重复" in e["items"], f"H1 列写 2 → H1 重复（{e['items']}）")
    ok(e["score"] == 85, f"100 − 15 = {e['score']}（应 85）")

    print("\n例子 4：密度过高、密度过低")
    r = analyze([P(7, "/dense", GOOD_T, GOOD_D, "儿童书包怎么选", 3, 1000, kw, 10, 3, 3, 6)], CFG)
    e = r["pages"][0]
    ok(abs(e["density"] - 4.0) < 1e-9 and "密度过高" in e["items"],
       f"10 次 × 4 字 ÷ 1000 = 4.00%，超过 2.5% → 密度过高（{e['density']:.2f}%）")
    r = analyze([P(7, "/thin", GOOD_T, GOOD_D, "儿童书包怎么选", 3, 1000, kw, 1, 3, 3, 6)], CFG)
    e = r["pages"][0]
    ok(abs(e["density"] - 0.4) < 1e-9 and "密度过低" in e["items"],
       f"1 次 → 0.40%，低于 0.5% → 密度过低（{e['density']:.2f}%）")

    print("\n例子 5：图片缺 alt（按缺图比例扣分）")
    r = analyze([P(8, "/img", GOOD_T, GOOD_D, "儿童书包怎么选", 3, 1000, kw, 5, 4, 1, 6)], CFG)
    e = r["pages"][0]
    ok("图片缺 alt" in e["items"] and e["deduct"] == 9,
       f"4 张图 1 张有 alt → 缺 3 张，12 × 3 ÷ 4 = 9 分（实际扣 {e['deduct']}）")
    r = analyze([P(8, "/noalt", GOOD_T, GOOD_D, "儿童书包怎么选", 3, 1000, kw, 5, 2, 0, 6)], CFG)
    e = r["pages"][0]
    ok(e["deduct"] == 12, f"2 张图全没 alt → 扣满 12（实际 {e['deduct']}）")
    r = analyze([P(8, "/noimg", GOOD_T, GOOD_D, "儿童书包怎么选", 3, 1000, kw, 5, 0, 0, 6)], CFG)
    ok("图片缺 alt" not in r["pages"][0]["items"], "没有图片 → 不报缺 alt")

    print("\n例子 6：内链不足、canonical 缺失、状态码异常")
    r = analyze([P(9, "/lead", GOOD_T, GOOD_D, "儿童书包怎么选", 3, 1000, kw, 5, 3, 3, 2,
                   canon="", status=404)], CFG)
    e = r["pages"][0]
    ok("内链不足" in e["items"], f"内链 2 条 → 内链不足（{e['items']}）")
    ok("canonical 缺失" in e["items"], "canonical 空 → canonical 缺失")
    ok("状态码异常" in e["items"] and e["deduct"] == 8 + 6 + 25,
       f"内链 8 + canonical 6 + 状态码 25 = 39，分数 {e['score']}（应 61）")
    ok(e["score"] == 61, f"100 − 39 = {e['score']}（应 61）")

    print("\n例子 7：标题和描述重复（空格、全角也认）")
    r = analyze([P(10, "/dup", "儿童书包 推荐", "儿童书包推荐", "儿童书包推荐", 3, 1000, kw, 5,
                   3, 3, 6)], CFG)
    ok("标题描述重复" in r["pages"][0]["items"], "标题「儿童书包 推荐」= 描述「儿童书包推荐」→ 报重复")

    print("\n例子 8：关键词不在标题/描述/H1、H2 过少")
    r = analyze([P(11, "/miss", "小学生减负护脊双肩包选购指南与尺寸对照表（2026 年新版）",
                   GOOD_D, "选购指南", 1, 1000, kw, 5, 3, 3, 6)], CFG)
    e = r["pages"][0]
    ok("关键词不在标题" in e["items"], "标题里没有主关键词 → 报")
    ok("关键词不在H1" in e["items"], "H1 里没有主关键词 → 报")
    ok("H2 过少" in e["items"], "H2 只有 1 个 → H2 过少")

    print("\n例子 9：分数扣到 0 为止；等级分档")
    bad = P(12, "/bad", "", "", "", 0, 0, kw, 0, 5, 0, 0, canon="", status=500)
    r = analyze([bad], CFG)
    ok(r["pages"][0]["score"] == 0, f"一堆问题 → 扣到 0（实际 {r['pages'][0]['score']}）")
    ok(grade(90) == "良好" and grade(89) == "待优化" and grade(70) == "待优化"
       and grade(69) == "需改进" and grade(50) == "需改进" and grade(49) == "问题多",
       "等级分档：≥90 良好、70–89 待优化、50–69 需改进、<50 问题多")

    print("\n例子 10：排序（分数低的在前）")
    r = analyze([P(13, "/a", GOOD_T, GOOD_D, "儿童书包怎么选", 3, 1000, kw, 5, 3, 3, 6),
                 P(14, "/b", "书包", GOOD_D, "书包", 3, 1000, kw, 5, 3, 3, 6)], CFG)
    ok([x["page"] for x in r["pages"]] == ["/b", "/a"], "分数低的排前面")

    print("\n例子 11：HTML 解析（title、description、H1/H2、alt、链接）")
    html = """<html><head><title>儿童书包怎么选</title>
    <meta name="description" content="三个维度讲清怎么选">
    <link rel="canonical" href="/bag"></head><body>
    <h1>儿童书包怎么选</h1><h2>护脊</h2><h2>容量</h2>
    <p>正文一段话，讲护脊和容量怎么权衡。</p>
    <img src="a.jpg" alt="儿童书包正面"><img src="b.jpg">
    <a href="/list">列表</a><a href="/size">尺寸</a><a href="/faq">问答</a>
    <a href="//example.com/x">外站</a>
    <script>var a = 1;</script></body></html>"""
    import tempfile
    with tempfile.TemporaryDirectory() as td:
        p = Path(td) / "page.html"
        p.write_text(html, encoding="utf-8")
        g = read_html(p, kw)
    ok(g["title"] == "儿童书包怎么选", f"title 读出来：{g['title']}")
    ok(g["desc"] == "三个维度讲清怎么选", f"meta description 读出来：{g['desc']}")
    ok(g["h1"] == ["儿童书包怎么选"] and g["h2n"] == 2, f"H1/H2：{g['h1']}，H2 {g['h2n']} 个")
    ok(g["imgs"] == 2 and g["alts"] == 1, f"图片 2 张、有 alt 1 张（{g['imgs']}/{g['alts']}）")
    ok(g["ilinks"] == 3 and g["elinks"] == 1, f"内链 3、外链 1（{g['ilinks']}/{g['elinks']}）")
    ok(g["canon"] == "/bag", f"canonical 读出来：{g['canon']}")
    ok(g["kwcnt"] == 1, f"脚本内容不算正文；关键词出现 {g['kwcnt']} 次（H1 里 1 次）")
    ok(g["status"] == 200, "本地 HTML 状态码按 200 算")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：标题和描述字数、H1 唯一、H2 数量、密度、alt 比例、内链、canonical、"
          "状态码、重复检测、扣分和排序都对；HTML 解析也对。")
    return 0


SAMPLE = [
    # (页面, 标题, 描述, H1, H2数, 正文字数, 主关键词, 出现次数, 图片, alt, 内链, 外链, canonical, 状态码, 备注)
    ("/", "儿童书包_小学生书包_减负护脊双肩包_儿童书包品牌官网旗舰店",
     "儿童书包、小学生书包、减负护脊双肩包一站式选购：按身高体重选容量，护脊背板减轻肩部压力，"
     "面料防水耐脏，一到六年级尺寸齐全，全国包邮，30 天无忧退换。",
     "儿童书包怎么选", 4, 1200, "儿童书包", 5, 8, 8, 12, 3, "/", 200, "首页，各项齐全"),
    ("/products/", "小学生书包_儿童书包_减负护脊双肩包_一到六年级_品牌直营店",
     "小学生书包、儿童书包、减负护脊双肩包，按一到六年级分尺寸，护脊背板加宽肩带，面料防水耐脏好打理，"
     "开学季现货当天发货，支持七天无理由退换，全国大部分地区包邮，偏远地区补运费，开学前下单还能赶上第一周，"
     "家长可放心选购，详情页有完整参数和实拍图可以参考，客服在线时间是每天九点到十八点，节假日不休，"
     "需要推荐尺码直接发身高体重就行。",
     "小学生书包全系列", 5, 980, "小学生书包", 3, 12, 11, 9, 2, "/products/", 200,
     "列表页，描述过长，缺 1 张图 alt"),
    ("/products/children-bag.html", "儿童书包_减负护脊双肩包_小学生大容量_厂家直供_官方现货店",
     "这款儿童书包用轻量面料，护脊背板贴合背部，七层分区装得下课本水杯雨伞，一到六年级都有对应尺寸，"
     "肩带加宽不勒肩，家长评价背起来不压肩，开学前下单隔天就能到，售后三年质保。",
     "减负护脊儿童书包", 4, 860, "儿童书包", 4, 6, 6, 8, 2, "/products/children-bag.html", 200,
     "详情页，正常"),
    ("/blog/how-to-choose.html", "儿童书包怎么选_护脊_容量_重量全说清",
     "从护脊设计、容量分区、面料重量三个方面讲清儿童书包怎么选，附小学生书包重量建议和尺寸对照表，"
     "还有不同身高的试背反馈，家长照着挑不会错，先看结论也行。",
     "儿童书包怎么选", 3, 1500, "儿童书包怎么选", 4, 4, 4, 7, 5,
     "/blog/how-to-choose.html", 200, "指南文，标题偏短"),
    ("/blog/wash.html", "书包", "教你清洗儿童书包，污渍、异味、发霉都能处理，洗完整形不变。",
     "书包清洗方法", 1, 700, "儿童书包清洗", 8, 3, 0, 2, 1, "", 200,
     "标题 2 字、H2 只有 1 个、图片全没 alt、内链 2 条、没 canonical"),
    ("/about.html", "关于我们_十年专注儿童书包研发生产_自有工厂直营品牌故事介绍",
     "我们做了十年儿童书包，自有工厂直营，从护脊结构到面料检测都自己盯着，每批货都做拉力测试，"
     "想让每个孩子都背得动、背得舒服，也让家长买得放心，质量看得见。",
     "儿童书包品牌故事", 3, 900, "儿童书包", 1, 4, 4, 5, 1, "/about.html", 200, "品牌页，密度偏低"),
    ("/news/2026.html", "2026 开学季儿童书包上新_护脊系列全线升级_小学生减负双肩包选购指南_按身高体重选尺寸_"
     "一到六年级容量对照_家长必看收藏",
     "2026 开学季儿童书包上新：护脊系列全线升级，肩带更宽、背板更贴，一到六年级尺寸齐全，"
     "家长可按身高体重对号入座，开学前一周下单不误期，老款同步清仓。",
     "开学季上新", 2, 800, "儿童书包", 4, 5, 5, 4, 3, "/news/2026.html", 200,
     "新闻页，标题过长"),
    ("/faq.html", "儿童书包常见问题_尺寸_清洗_护脊_售后一次说清_家长必看_2026",
     "儿童书包常见问题汇总：怎么选尺寸、多久洗一次、护脊背板是不是越硬越好、开线断带怎么售后，"
     "一条条答清楚，家长少走弯路，看完再下单也不迟，一次看明白。",
     "常见问题、儿童书包常见问题", 6, 1100, "儿童书包", 6, 2, 2, 6, 2, "/faq.html", 200,
     "问答页，H1 写了两个"),
    ("/contact.html", "联系我们", "联系我们，工作日 9 点到 18 点在线，电话、微信、邮箱都可以，售后问题优先处理。",
     "", 0, 300, "儿童书包", 1, 0, 0, 1, 0, "", 301, "最差的一页：没 H1、没 H2、内链 1 条"),
    ("/blog/size.html", "儿童书包尺寸对照表_一到六年级身高体重怎么选_家长收藏_建议收藏",
     "按身高体重对照儿童书包尺寸，一到六年级各买多大、背板多高、肩带多宽，一张表看懂，"
     "附书包重量不超过体重 10% 的建议，以及开学前多久下单最稳妥。",
     "儿童书包尺寸对照", 3, 950, "儿童书包尺寸", 3, 3, 3, 4, 2, "/blog/size.html", 200,
     "对照表页，正常"),
    ("/products/school-bag.html", "小学生双肩包_儿童书包_大容量分层_开学季现货",
     "小学生双肩包，儿童书包同款：大容量分层，课本水杯雨伞各归各位，护脊背板加宽肩带，"
     "开学季现货当天发，一到六年级都有对应尺寸，颜色有四个可选，尺码表在详情页。",
     "小学生双肩包", 3, 720, "小学生书包", 3, 5, 4, 0, 2,
     "/products/school-bag.html", 200, "正文里一条内链都没有"),
    ("/products/old-page.html", "儿童书包旧款清仓_断码低价处理_售完即止_不再补货",
     "旧款儿童书包清仓，断码低价处理，售完即止不再补货，能给孩子的最后一波优惠。",
     "旧款清仓", 2, 400, "儿童书包", 2, 2, 2, 3, 1, "/products/old-page.html", 404,
     "已下线页面，状态码 404"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "页面清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "页面清单.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "页面清单"
    ws["A1"] = "页面清单（示例，标题和描述都是编的，数字按本机审计口径填）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["页面", "标题", "描述", "H1", "H2数", "正文字数", "主关键词", "关键词出现次数",
            "图片数", "图片alt数", "内链数", "外链数", "canonical", "状态码", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([26, 46, 52, 20, 7, 9, 14, 12, 7, 10, 7, 7, 28, 7, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "12 个页面：首页、列表、详情、指南、问答、关于、新闻、联系我们、对照表、清仓页。",
        "标题过短：/blog/wash.html「书包」2 字、/blog/how-to-choose.html 偏短。",
        "标题过长：/news/2026.html 超过 60 字。",
        "描述过长：/products/ 等页面描述超过 160 字。",
        "H1 缺失：/contact.html；H1 重复：/faq.html 的 H1 列写成两个，用 、 分开。",
        "密度过高：改 --density-max 或删词即可看到变化；图片缺 alt：/blog/wash.html 3 张全缺。",
        "内链不足：/blog/wash.html 2 条、/contact.html 1 条、/products/school-bag.html 0 条。",
        "状态码异常：/products/old-page.html 400 以外最典型的是 404，/contact.html 是 301。",
        "跑 audit 页面清单.xlsx 看审计表、问题明细、修改清单；check 页面清单.xlsx 只看体检项。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 88

    wb.save(str(out))
    print(f"已存：{out}（页面清单 12 条 + 说明）")
    print("故意留的：标题过短/过长、描述过长、H1 缺失、图片全缺 alt、内链不足、canonical 缺失、"
          "状态码 301/404。")
    print("\n接着跑：audit 页面清单.xlsx　（出审计表、问题明细、修改清单）")
    print("　　　　check 页面清单.xlsx　（只看体检项）")
    print("　　　　audit 页面清单.xlsx --title-min 20 --title-max 50　（换标题口径）")
    print("　　　　audit --html 某个页面.html --kw 儿童书包　（审本地网页文件）")
    print("　　　　check（内置例子自检）")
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
    from html.parser import HTMLParser as _H
    if not _H:
        ok = False
        print("标准库 html.parser 用不了")
    else:
        print("HTML 解析用标准库 html.parser，不用 lxml、不用 requests。")
    print("这个技能在本机运行：不联网、不抓取网页、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="seo.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def thresholds(c, html=True):
        c.add_argument("--title-min", help="标题最少多少字（默认 30）")
        c.add_argument("--title-max", help="标题最多多少字（默认 60）")
        c.add_argument("--desc-min", help="描述最少多少字（默认 70）")
        c.add_argument("--desc-max", help="描述最多多少字（默认 160）")
        c.add_argument("--density-min", help="关键词密度下限，百分数（默认 0.5）")
        c.add_argument("--density-max", help="关键词密度上限，百分数（默认 2.5）")
        c.add_argument("--h2-min", help="H2 至少几个（默认 2）")
        c.add_argument("--min-ilinks", help="内链至少几条（默认 3）")
        if html:
            c.add_argument("--html", help="直接审一个本地 HTML 文件")
            c.add_argument("--kw", help="--html 时的主关键词，给了才算密度和关键词检查")

    c = s.add_parser("audit", help="出审计表、问题明细、修改清单三张表")
    c.add_argument("file", nargs="?", help="页面清单（xlsx/csv）")
    c.add_argument("--sheet", help="清单在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    thresholds(c)

    c = s.add_parser("check", help="不带文件=内置自检；带文件=只看体检项")
    c.add_argument("file", nargs="?", help="页面清单（xlsx/csv），不带就自检")
    c.add_argument("--sheet", help="清单在 Excel 的第几张表")
    thresholds(c)

    c = s.add_parser("sample", help="造示例：12 个页面，含标题过短、H1 缺失、缺 alt、404")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
