"""排版参数：读取通用版或学校版参数，合并排版方案里的改动，换算成 Word 内部单位。"""
from __future__ import annotations

import copy
import json
import re
from pathlib import Path

from docxlib import UserError

HERE = Path(__file__).resolve().parent
PROFILES = HERE.parent / "assets" / "profiles"
BUILTIN = {"通用版": "general.json", "general": "general.json"}

ZIHAO = {"初号": 42, "小初": 36, "一号": 26, "小一": 24, "二号": 22, "小二": 18, "三号": 16, "小三": 15, "四号": 14,
         "小四": 12, "五号": 10.5, "小五": 9, "六号": 7.5, "小六": 6.5, "七号": 5.5, "八号": 5}
ALIGN = {"左对齐": "left", "居左": "left", "左": "left", "left": "left", "居中": "center", "中": "center", "center": "center",
         "右对齐": "right", "居右": "right", "右": "right", "right": "right", "两端对齐": "both", "两端": "both",
         "justify": "both", "both": "both"}
SEP = {"保持": "keep", "keep": "keep", ".": ".", "．": ".", "点": ".", "点号": ".", "-": "-", "－": "-", "—": "-",
       "短横线": "-", "连字符": "-", "横线": "-"}
BRACKETS = {"半角": "half", "全角": "full", "保持": "keep", "half": "half", "full": "full", "keep": "keep"}
PAGE_FMT = {"小写罗马": "lowerRoman", "大写罗马": "upperRoman", "阿拉伯数字": "decimal", "罗马数字": "lowerRoman",
            "lowerRoman": "lowerRoman", "upperRoman": "upperRoman", "decimal": "decimal"}
SECT_START = {"另起一页": "nextPage", "下一页": "nextPage", "奇数页": "oddPage", "从奇数页开始": "oddPage",
              "不分页": "continuous", "nextPage": "nextPage", "oddPage": "oddPage", "continuous": "continuous"}
NUMBERING = {"自动": "auto", "auto": "auto", "保持": "keep", "keep": "keep", "保持原文": "keep"}
ODD = {"同上": "same", "相同": "same", "same": "same", "章标题": "chapter", "chapter": "chapter"}
START = {"前置部分": "front", "摘要": "front", "front": "front", "正文": "body", "body": "body"}
PAPER = {"A4": (21.0, 29.7), "A3": (29.7, 42.0), "B5": (17.6, 25.0), "16开": (18.4, 26.0), "大16开": (21.0, 28.5)}

PARA_KEYS = {"font_cn", "font_en", "size", "bold", "italic", "align", "line_spacing", "space_before", "space_after",
             "first_indent", "hanging_indent"}
PARA_SECTIONS = {"body", "abstract", "abstract_en", "heading1", "heading2", "heading3", "heading4", "title",
                 "title_abstract", "title_en", "keywords", "figure", "caption", "table", "table_note", "equation",
                 "references", "toc", "toc1", "toc2", "toc3", "toc4", "header", "footer", "footnote"}
ALL_SECTIONS = PARA_SECTIONS | {"page", "structure"}
# 学校参数文件里的说明性字段，不是格式项
META_KEYS = {"名称", "说明", "name", "note", "简称", "层次", "版本", "可获取性", "来源", "学院差异", "规范未写明", "提醒"}
SECTION_CN = {"page": "页面", "body": "正文", "abstract": "摘要正文", "abstract_en": "英文摘要正文",
              "heading1": "一级标题（章）", "heading2": "二级标题（节）",
              "heading3": "三级标题（条）", "heading4": "四级标题", "title": "摘要/目录/参考文献/致谢等标题",
              "title_abstract": "摘要标题", "title_en": "英文摘要标题", "keywords": "关键词", "figure": "图片",
              "caption": "图题和表题", "table": "表格",
              "table_note": "表注", "equation": "公式", "references": "参考文献条目", "toc": "目录",
              "toc1": "目录一级条目", "toc2": "目录二级条目", "toc3": "目录三级条目", "toc4": "目录四级条目",
              "header": "页眉", "footer": "页脚页码", "footnote": "脚注", "structure": "整体结构"}


def _load_json(path: Path, what: str):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        raise UserError(f"{what}「{path.name}」不是合法的 JSON：第 {e.lineno} 行第 {e.colno} 列附近有错误"
                        f"（常见原因：少了逗号、多了逗号、引号不是英文引号）。")
    except FileNotFoundError:
        raise UserError(f"找不到{what}「{path}」。")


def deep_merge(base, over):
    out = copy.deepcopy(base)
    for k, v in (over or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = v
    return out


SCHOOLS = PROFILES / "schools"


def schools() -> dict:
    """格式库里的学校：{校名: 参数}。"""
    out = {}
    for f in sorted(SCHOOLS.glob("*.json")):
        d = _load_json(f, "学校参数文件")
        out[d.get("名称") or f.stem] = d
    return out


def find_school(name: str):
    """按校名或简称找格式库里的学校，返回 (校名, 参数)；找不到返回 (None, None)。"""
    key = re.sub(r"[\s　（）()]", "", str(name or ""))
    if not key:
        return None, None
    lib = schools()
    for n, d in lib.items():
        if key == n or key in (d.get("简称") or []):
            return n, d
    return None, None


def load_raw(profile, base_dir: Path):
    if not profile or profile in BUILTIN:
        return _load_json(PROFILES / BUILTIN.get(profile or "通用版"), "参数文件")
    n, d = find_school(profile)
    if d is not None:
        return deep_merge(_load_json(PROFILES / "general.json", "参数文件"), d)
    p = Path(profile)
    if not p.is_absolute():
        p = (base_dir / p).resolve()
    if not p.exists() and (PROFILES / f"{profile}.json").exists():
        p = PROFILES / f"{profile}.json"
    if not p.exists() and p.suffix.lower() != ".json":
        raise UserError(f"格式库里没有「{profile}」。已收录的学校：{'、'.join(schools())}。"
                        "其他学校请提供学校的格式要求（文字）或 Word 模板，profile 写「通用版」。")
    raw = _load_json(p, "学校参数文件")
    base = _load_json(PROFILES / "general.json", "参数文件")
    return deep_merge(base, raw)


# ----------------------------------------------------------------------
# 单位换算
# ----------------------------------------------------------------------

def _num(v, where):
    if isinstance(v, bool):
        raise UserError(f"{where} 应该是数字，现在是 {v}。")
    if isinstance(v, (int, float)):
        return float(v)
    m = re.fullmatch(r"\s*(-?\d+(?:\.\d+)?)\s*", str(v))
    if not m:
        raise UserError(f"{where} 应该是数字，现在是「{v}」。")
    return float(m.group(1))


def size_hp(v, where):
    """字号 → 半磅。"""
    if isinstance(v, str):
        s = v.strip().replace(" ", "")
        if s in ZIHAO:
            return int(round(ZIHAO[s] * 2))
        m = re.fullmatch(r"(\d+(?:\.\d+)?)(磅|pt|号)?", s)
        if m and m.group(2) != "号":
            return int(round(float(m.group(1)) * 2))
        raise UserError(f"{where} 的字号「{v}」不认识。可以写中文字号（如「小四」「五号」）或磅值（如 12）。")
    return int(round(_num(v, where) * 2))


def line_spacing(v, where):
    """→ (lineRule, line)。倍数用 auto（240 = 单倍），磅值用 exact / atLeast（单位 1/20 磅）。"""
    if isinstance(v, str):
        s = v.strip().replace(" ", "")
        named = {"单倍": 1.0, "单倍行距": 1.0, "1.5倍": 1.5, "1.5倍行距": 1.5, "双倍": 2.0, "双倍行距": 2.0}
        if s in named:
            return "auto", int(named[s] * 240)
        m = re.fullmatch(r"(最小值|最小|至少)?(固定值|固定)?(\d+(?:\.\d+)?)(磅|pt|倍)?(行距)?", s)
        if not m:
            raise UserError(f"{where} 的行距「{v}」不认识。倍数写 1.5，固定值写「20磅」，最小值写「最小20磅」。")
        n = float(m.group(3))
        if m.group(4) == "倍" or (m.group(4) is None and n <= 4):
            return "auto", int(round(n * 240))
        return ("atLeast" if m.group(1) else "exact"), int(round(n * 20))
    n = _num(v, where)
    if n <= 4:
        return "auto", int(round(n * 240))
    return "exact", int(round(n * 20))


def spacing(v, where):
    """段前段后 → ("pt", 1/20 磅) 或 ("lines", 1/100 行)。"""
    if isinstance(v, str):
        s = v.strip().replace(" ", "")
        m = re.fullmatch(r"(\d+(?:\.\d+)?)(磅|pt|行)?", s)
        if not m:
            raise UserError(f"{where}「{v}」不认识。写磅值（如 12）或行数（如「0.5行」）。")
        n = float(m.group(1))
        if m.group(2) == "行":
            return "lines", int(round(n * 100))
        return "pt", int(round(n * 20))
    return "pt", int(round(_num(v, where) * 20))


def indent(v, where):
    """缩进 → ("chars", 1/100 字符) 或 ("tw", 1/20 磅)。"""
    if isinstance(v, str):
        s = v.strip().replace(" ", "")
        m = re.fullmatch(r"(\d+(?:\.\d+)?)(字符|字|个字符|厘米|cm|磅|pt)?", s)
        if not m:
            raise UserError(f"{where}「{v}」不认识。写字符数（如 2）或厘米（如「0.74厘米」）。")
        n, u = float(m.group(1)), m.group(2)
        if u in ("厘米", "cm"):
            return "tw", int(round(n * 567))
        if u in ("磅", "pt"):
            return "tw", int(round(n * 20))
        return "chars", int(round(n * 100))
    return "chars", int(round(_num(v, where) * 100))


def cm_tw(v, where):
    if isinstance(v, str):
        s = v.strip().replace(" ", "")
        m = re.fullmatch(r"(\d+(?:\.\d+)?)(厘米|cm|毫米|mm)?", s)
        if not m:
            raise UserError(f"{where}「{v}」不认识，请写厘米数，如 2.5。")
        n = float(m.group(1)) / (10 if m.group(2) in ("毫米", "mm") else 1)
        return int(round(n * 567))
    return int(round(_num(v, where) * 567))


def pick(table, v, where, allowed_desc):
    if isinstance(v, str) and v.strip() in table:
        return table[v.strip()]
    raise UserError(f"{where} 的值「{v}」不认识，可以写：{allowed_desc}。")


def boolean(v, where):
    if isinstance(v, bool):
        return v
    if v in ("是", "开", "要", "true", "True", 1):
        return True
    if v in ("否", "关", "不要", "false", "False", 0):
        return False
    raise UserError(f"{where} 应写 true 或 false。")


# ----------------------------------------------------------------------
# 解析
# ----------------------------------------------------------------------

def resolve(raw: dict) -> dict:
    """检查并换算。返回 {段名: {键: 换算后的值}}，另附 raw 原值。"""
    known = _load_json(PROFILES / "general.json", "参数文件")
    for sec, val in raw.items():
        if sec in META_KEYS or sec.startswith("_"):
            continue
        if sec not in ALL_SECTIONS:
            raise UserError(f"排版参数里的「{sec}」不认识。可用的部分：" +
                            "、".join(f"{k}（{SECTION_CN[k]}）" for k in SECTION_CN))
        if not isinstance(val, dict):
            raise UserError(f"排版参数「{sec}」应该是一组 {{ }} 括起来的设置。")
        allowed = set(known.get(sec, {})) | (PARA_KEYS if sec in PARA_SECTIONS else set())
        if sec == "header":
            allowed |= {"even_text", "text_right"}
        for k in val:
            if k.startswith("_"):
                continue
            if k not in allowed:
                raise UserError(f"「{sec}」（{SECTION_CN[sec]}）里没有「{k}」这一项。可用的项：{'、'.join(sorted(allowed))}")
    R = {"raw": raw}
    for sec in PARA_SECTIONS:
        R[sec] = _para(raw.get(sec, {}), sec)
    pg = raw["page"]
    size = pg.get("size", "A4")
    if isinstance(size, str) and size.strip() in PAPER:
        w, h = PAPER[size.strip()]
    else:
        m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*[x×*]\s*(\d+(?:\.\d+)?)\s*(厘米|cm)?\s*", str(size))
        if not m:
            raise UserError(f"page.size「{size}」不认识，可以写 A4、B5、16开，或「21x29.7」（厘米）。")
        w, h = float(m.group(1)), float(m.group(2))
    R["page"] = {"w": int(round(w * 567)), "h": int(round(h * 567))}
    if (w, h) == (21.0, 29.7):
        R["page"] = {"w": 11906, "h": 16838}
    for k in ("margin_top", "margin_bottom", "margin_left", "margin_right", "header_distance", "footer_distance", "gutter"):
        R["page"][k] = cm_tw(pg.get(k, 0), f"page.{k}")
    c = raw["caption"]
    R["caption"]["separator"] = pick(SEP, c.get("separator", "保持"), "caption.separator", "保持、.、-")
    R["caption"]["gap_spaces"] = int(_num(c.get("gap_spaces", 1), "caption.gap_spaces"))
    R["caption"]["use_fields"] = boolean(c.get("use_fields", True), "caption.use_fields")
    R["caption"]["space_after_word"] = boolean(c.get("space_after_word", False), "caption.space_after_word")
    for k in ("table_space_before", "table_space_after"):
        if k in c:
            R["caption"][k] = spacing(c[k], f"caption.{k}")
    e = raw["equation"]
    R["equation"]["separator"] = pick(SEP, e.get("separator", "保持"), "equation.separator", "保持、.、-")
    R["equation"]["brackets"] = pick(BRACKETS, e.get("brackets", "半角"), "equation.brackets", "半角、全角、保持")
    t = raw["table"]
    R["table"]["three_line"] = boolean(t.get("three_line", True), "table.three_line")
    R["table"]["repeat_header"] = boolean(t.get("repeat_header", True), "table.repeat_header")
    R["table"]["outer"] = int(round(_num(t.get("outer_line_width", 1.5), "table.outer_line_width") * 8))
    R["table"]["inner"] = int(round(_num(t.get("header_line_width", 0.75), "table.header_line_width") * 8))
    k = raw["keywords"]
    R["keywords"]["label_bold"] = boolean(k.get("label_bold", True), "keywords.label_bold")
    R["keywords"]["label_font_cn"] = k.get("label_font_cn")
    toc = raw["toc"]
    R["toc"]["enabled"] = boolean(toc.get("enabled", True), "toc.enabled")
    R["toc"]["levels"] = max(1, min(4, int(_num(toc.get("levels", 3), "toc.levels"))))
    R["toc"]["heading1_bold"] = boolean(toc.get("heading1_bold", False), "toc.heading1_bold")
    R["toc"]["indent_step"] = indent(toc.get("indent_step", 2), "toc.indent_step")
    h = raw["header"]
    R["header"]["enabled"] = boolean(h.get("enabled", True), "header.enabled")
    R["header"]["text"] = h.get("text", "保持原文")
    R["header"]["even_text"] = h.get("even_text")
    R["header"]["text_right"] = h.get("text_right") or None
    R["header"]["odd_pages"] = pick(ODD, h.get("odd_pages", "同上"), "header.odd_pages", "同上、章标题")
    R["header"]["start_from"] = pick(START, h.get("start_from", "前置部分"), "header.start_from", "前置部分、正文")
    R["header"]["line_below"] = boolean(h.get("line_below", True), "header.line_below")
    f = raw["footer"]
    fmt = f.get("format", "{page}")
    if "{page}" not in str(fmt):
        raise UserError("footer.format 里必须包含 {page}，例如「{page}」「第{page}页」「- {page} -」。")
    R["footer"]["format"] = str(fmt)
    R["footer"]["front_style"] = pick(PAGE_FMT, f.get("front_style", "小写罗马"), "footer.front_style",
                                      "小写罗马、大写罗马、阿拉伯数字")
    s = raw["structure"]
    R["structure"] = {
        "chapter_start": pick(SECT_START, s.get("chapter_start", "另起一页"), "structure.chapter_start", "另起一页、奇数页、不分页"),
        "front_title_start": pick(SECT_START, s.get("front_title_start", "另起一页"), "structure.front_title_start",
                                  "另起一页、奇数页、不分页"),
        "heading_numbering": pick(NUMBERING, s.get("heading_numbering", "自动"), "structure.heading_numbering", "自动、保持"),
    }
    for kk in ("cross_references", "remove_empty_paragraphs", "shrink_wide_images", "update_fields_on_open"):
        R["structure"][kk] = boolean(s.get(kk, True), f"structure.{kk}")
    t2 = raw["title"]
    R["title"]["letter_spacing_two_chars"] = boolean(t2.get("letter_spacing_two_chars", False),
                                                     "title.letter_spacing_two_chars")
    return R


def _para(d: dict, sec: str) -> dict:
    out = {}
    w = lambda k: f"{sec}.{k}"
    if "font_cn" in d:
        out["font_cn"] = str(d["font_cn"])
    if "font_en" in d:
        out["font_en"] = str(d["font_en"])
    if "size" in d:
        out["sz"] = size_hp(d["size"], w("size"))
    for k in ("bold", "italic"):
        if k in d:
            out[k] = boolean(d[k], w(k))
    if "align" in d:
        out["jc"] = pick(ALIGN, d["align"], w("align"), "左对齐、居中、右对齐、两端对齐")
    if "line_spacing" in d:
        out["line"] = line_spacing(d["line_spacing"], w("line_spacing"))
    if "space_before" in d:
        out["before"] = spacing(d["space_before"], w("space_before"))
    if "space_after" in d:
        out["after"] = spacing(d["space_after"], w("space_after"))
    if "first_indent" in d:
        out["first"] = indent(d["first_indent"], w("first_indent"))
    if "hanging_indent" in d:
        out["hanging"] = indent(d["hanging_indent"], w("hanging_indent"))
    return out


def size_name(hp: int) -> str:
    pt = hp / 2
    for k, v in ZIHAO.items():
        if abs(v - pt) < 0.01:
            return k
    return f"{pt:g}磅"
