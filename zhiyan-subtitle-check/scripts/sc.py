"""字幕校对：读 SRT / VTT / ASS（UTF-8、UTF-8 BOM、GBK 都认），查序号乱、时间轴格式错、条目重叠、
显示时长过短过长、每行超字数、超过两行、读速过快、空字幕、中英文标点混用、常见错别字、首尾空格，
出问题清单 Excel；fix 自动修时间轴、拆合行、重排序号、统一标点，出修订字幕和修改对照；
shift 整体平移，convert 在 SRT / VTT 之间互转。只用标准库，全部在本机做，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import hk_route as hk

# ---------- 默认口径（命令行都能改） ----------
CN_MAX = 16        # 中文每行最多几个字（英文字母算半个）
EN_MAX = 42        # 英文每行最多几个字符
MAX_LINES = 2
MIN_DUR = 0.7      # 秒
MAX_DUR = 7.0
CPS_CN = 9.0       # 中文每秒最多几个字
CPS_EN = 20.0      # 英文每秒最多几个字符
MERGE_GAP = 300    # 两条之间空档不超过多少毫秒才考虑合并

SUFFIX = (".srt", ".vtt", ".ass", ".ssa")

# 只收「一定是错」的写法；后面括号里是「后面跟这些字时不算」，避免误伤「在次日」「以经济」
TYPOS = [
    ("在次", "再次", "", "日年月周轮级要序页品数第"),
    ("以经", "已经", "所可足难得予加用据借赖", "济验营典纬费常过由历手"),
    ("即然", "既然", "", ""),
    ("必竟", "毕竟", "", ""),
    ("再所难免", "在所难免", "", ""),
    ("再所不惜", "在所不惜", "", ""),
    ("再接再励", "再接再厉", "", ""),
    ("迫不急待", "迫不及待", "", ""),
    ("一股作气", "一鼓作气", "", ""),
    ("按步就班", "按部就班", "", ""),
    ("甘败下风", "甘拜下风", "", ""),
    ("默守成规", "墨守成规", "", ""),
    ("谈笑风声", "谈笑风生", "", ""),
    ("走头无路", "走投无路", "", ""),
    ("穿流不息", "川流不息", "", ""),
    ("记忆尤新", "记忆犹新", "", ""),
    ("美仑美奂", "美轮美奂", "", ""),
    ("出奇不意", "出其不意", "", ""),
    ("声名雀起", "声名鹊起", "", ""),
    ("原形必露", "原形毕露", "", ""),
    ("一愁莫展", "一筹莫展", "", ""),
    ("蛛丝蚂迹", "蛛丝马迹", "", ""),
    ("莫明其妙", "莫名其妙", "", ""),
    ("变本加历", "变本加厉", "", ""),
    ("不径而走", "不胫而走", "", ""),
    ("心心相映", "心心相印", "", ""),
    ("一如继往", "一如既往", "", ""),
    ("既往不究", "既往不咎", "", ""),
    ("世外桃园", "世外桃源", "", ""),
    ("食不裹腹", "食不果腹", "", ""),
    ("好高鹜远", "好高骛远", "", ""),
    ("关怀倍至", "关怀备至", "", ""),
    ("挖墙角", "挖墙脚", "", ""),
    ("名信片", "明信片", "", ""),
    ("气慨", "气概", "", ""),
    ("松驰", "松弛", "", ""),
    ("震憾", "震撼", "", ""),
    ("寒喧", "寒暄", "", ""),
    ("针贬", "针砭", "", ""),
    ("渡假", "度假", "", ""),
    ("坐阵", "坐镇", "", ""),
    ("精萃", "精粹", "", ""),
    ("九宵", "九霄", "", ""),
    ("防碍", "妨碍", "", ""),
]
TYPO_RE = [(re.compile((f"(?<![{b}])" if b else "") + re.escape(w) + (f"(?![{a}])" if a else "")), w, r)
           for w, r, b, a in TYPOS]

TYPES = ["时间认不出", "时间轴格式错", "时间顺序乱", "条目重叠", "时长过短", "时长过长", "空字幕",
         "超过行数", "每行超字数", "读速过快", "错别字", "标点混用", "首尾空格", "序号乱", "条目中间有空行"]
AUTO = {"时间轴格式错": "fix 按标准格式重写", "时间顺序乱": "fix 按开始时间重排",
        "条目重叠": "fix 把前一条截到后一条开始前", "时长过短": "fix 往后补到最短时长（不压下一条）",
        "时长过长": "fix 按标点拆成几条；整句拆不开的留给人看", "空字幕": "fix 删掉",
        "超过行数": "fix 重新断行，放不下就拆条", "每行超字数": "fix 按标点重新断行，放不下就拆条",
        "读速过快": "fix 往后延长显示（不压下一条）；还快就要删字", "错别字": "fix 按词表改",
        "标点混用": "fix 中文里统一用全角、英文里统一用半角", "首尾空格": "fix 去掉",
        "序号乱": "fix 从 1 重排", "条目中间有空行": "fix 并回上一条",
        "时间认不出": "fix 按前后条猜一个时间，要人工核对"}

CN_PUNCT = "，。！？；：、…—“”‘’（）《》【】「」"
H2F = {",": "，", "?": "？", "!": "！", ";": "；", ":": "："}
F2H = {"，": ",", "。": ".", "？": "?", "！": "!", "；": ";", "：": ":", "“": '"', "”": '"', "‘": "'", "’": "'"}
TAG = re.compile(r"\{[^}]*\}|<[^>]+>")
NS = "http:" + "//schemas.openxmlformats.org/"


# ---------- 基础 ----------

class Cue:
    def __init__(self, start, end, lines, ln=0, ident="", settings="", fields=None, ok=True, raw_time=""):
        self.start, self.end, self.lines = start, end, lines
        self.ln, self.ident, self.settings, self.fields = ln, ident, settings, fields
        self.ok, self.raw_time = ok, raw_time
        self.orphan = False
        self.log = []
        self.orig = " / ".join(lines)
        self.src = str(ln)

    def text(self):
        return " / ".join(plain(x) for x in self.lines)

    def track(self, kind):
        if kind != "ass" or not self.fields:
            return "all"
        if re.search(r"\\(pos|move)\(", "".join(self.lines)):
            return None          # 定位字幕（片名、注释）不算重叠
        return (self.fields.get("Style", ""), self.fields.get("Layer", "0"))

    def clone(self, **kw):
        c = Cue(self.start, self.end, list(self.lines), self.ln, self.ident, self.settings,
                dict(self.fields) if self.fields else None, self.ok, self.raw_time)
        c.orig, c.src, c.log = self.orig, self.src, list(self.log)
        for k, v in kw.items():
            setattr(c, k, v)
        return c


class Sub:
    def __init__(self, kind, cues, enc, path, head=None, tail=None, fmt=None, crlf=False, extra=None):
        self.kind, self.cues, self.enc, self.path = kind, cues, enc, path
        self.head, self.tail, self.fmt, self.crlf = head or [], tail or [], fmt, crlf
        self.extra = extra or []


def plain(s):
    return TAG.sub("", s).replace("\\h", " ").replace("\\N", " ").replace("\\n", " ")


def is_cjk(ch):
    return ("\u4e00" <= ch <= "\u9fff" or "\u3400" <= ch <= "\u4dbf" or "\u3040" <= ch <= "\u30ff"
            or "\uac00" <= ch <= "\ud7af" or "\uf900" <= ch <= "\ufaff")


def has_cjk(s):
    return any(is_cjk(c) for c in s)


def width(s, cjk):
    """中文行：汉字和全角标点算 1、字母数字半角算 0.5；英文行：一个字符算 1"""
    s = s.strip()
    if not cjk:
        return len(s)
    w = 0.0
    for ch in s:
        w += 1 if unicodedata.east_asian_width(ch) in "WF" else 0.5
    return w


def count_chars(s, cjk):
    """读速用：中文数字和字（字母数字算半个），不数空格和标点；英文数全部字符"""
    s = s.strip()
    if not cjk:
        return len(re.sub(r"\s+", " ", s))
    n = 0.0
    for ch in s:
        if ch.isspace() or unicodedata.category(ch).startswith("P") or ch in CN_PUNCT:
            continue
        n += 1 if unicodedata.east_asian_width(ch) in "WF" else 0.5
    return n


def nice(x):
    return f"{x:g}" if x == int(x) else f"{x:.1f}"


def fmt_t(ms, kind="srt"):
    ms = max(0, int(round(ms)))
    if kind == "ass":
        cs = int(round(ms / 10))
        h, cs = divmod(cs, 360000)
        m, cs = divmod(cs, 6000)
        s, cs = divmod(cs, 100)
        return f"{h}:{m:02d}:{s:02d}.{cs:02d}"
    h, ms = divmod(ms, 3600000)
    m, ms = divmod(ms, 60000)
    s, ms = divmod(ms, 1000)
    return f"{h:02d}:{m:02d}:{s:02d}{',' if kind == 'srt' else '.'}{ms:03d}"


def tspan(c, kind="srt"):
    if c.start is None:
        return c.raw_time or "（认不出）"
    return f"{fmt_t(c.start, kind)} → {fmt_t(c.end, kind)}"


LOOSE = re.compile(r"^(?:(\d{1,3})\s*[:：]\s*)?(\d{1,2})\s*[:：]\s*(\d{1,2})(?:\s*[,.，。:：]\s*(\d{1,3}))?$")
STRICT = {"srt": re.compile(r"^\d{2}:\d{2}:\d{2},\d{3}$"),
          "vtt": re.compile(r"^(?:\d{2,}:)?\d{2}:\d{2}\.\d{3}$"),
          "ass": re.compile(r"^\d{1,2}:\d{2}:\d{2}\.\d{2}$")}
ARROW = re.compile(r"\s*(?:-{1,2}|—|－{1,2})\s*>\s*")


def parse_t(s):
    m = LOOSE.match(s.strip())
    if not m:
        return None
    h, mi, se, fr = m.groups()
    if int(mi) > 59 or int(se) > 59:
        return None
    return ((int(h or 0) * 60 + int(mi)) * 60 + int(se)) * 1000 + int((fr or "0").ljust(3, "0")[:3])


def is_timing(line):
    return "-->" in line or bool(re.search(r"\d\s*(?:-{1,2}|—|－{1,2})\s*>\s*\d", line))


# ---------- 读 ----------

def detect_enc(f):
    raw = f.read_bytes()
    if raw.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig", None
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16", raw.decode("utf-16")
    try:
        raw.decode("utf-8")
        return "utf-8", None
    except UnicodeDecodeError:
        pass
    try:
        raw.decode("gb18030")
        return "gbk", None
    except UnicodeDecodeError:
        return "utf-8", None


ENC_NAME = {"utf-8": "UTF-8", "utf-8-sig": "UTF-8（带 BOM）", "gbk": "GBK", "utf-16": "UTF-16"}


def load(path):
    f = hk.need_file(path, *SUFFIX)
    enc, text = detect_enc(f)
    if text is None:
        text = hk.read_text(f)
    text = text.lstrip("\ufeff")
    crlf = "\r\n" in text[:5000]
    kind = f.suffix.lower().lstrip(".")
    head = text.lstrip()[:200]
    if head.startswith("WEBVTT"):
        kind = "vtt"
    elif "[Script Info]" in head or "[Events]" in text[:20000] and kind == "ssa":
        kind = "ass"
    if kind == "ssa":
        kind = "ass"
    if kind == "ass":
        sub = parse_ass(text, f)
    elif kind == "vtt":
        sub = parse_srt_vtt(text, f, "vtt")
    else:
        sub = parse_srt_vtt(text, f, "srt")
    sub.enc, sub.crlf = enc, crlf
    if not sub.cues:
        raise hk.UserError(f"{f.name} 里一条字幕也没读到：确认是 SRT / VTT / ASS，时间行写成 "
                           "00:00:01,000 --> 00:00:03,000 这样")
    return sub


def blocks(lines):
    cur = []
    for k, line in enumerate(lines, 1):
        if line.strip():
            cur.append((k, line.rstrip("\r\n")))
        elif cur:
            yield cur
            cur = []
    if cur:
        yield cur


def parse_timing(line, kind):
    a, b = ARROW.split(line.strip(), 1)
    b = b.strip()
    settings = ""
    if kind == "vtt" and " " in b:
        b, settings = b.split(None, 1)
    elif " " in b and not LOOSE.match(b):
        b, settings = b.split(None, 1)
    s, e = parse_t(a), parse_t(b)
    ok = bool(STRICT[kind].match(a.strip()) and STRICT[kind].match(b.strip()))
    return s, e, ok, settings


def parse_srt_vtt(text, f, kind):
    lines = text.splitlines()
    cues, head, extra = [], [], []
    bl = list(blocks(lines))
    if kind == "vtt":
        if bl and bl[0][0][1].startswith("WEBVTT"):
            head = [x[1] for x in bl.pop(0)]
        else:
            head = ["WEBVTT"]
    for b in bl:
        if kind == "vtt" and re.match(r"^(NOTE|STYLE|REGION)\b", b[0][1].strip()):
            extra.append([x[1] for x in b])
            continue
        tix = [j for j, (_, line) in enumerate(b) if is_timing(line)]
        if not tix:
            if cues:                       # 条目中间多了空行：并回上一条
                cues[-1].lines += [x[1] for x in b]
                cues[-1].orphan = True
                cues[-1].orig = " / ".join(cues[-1].lines)
            continue
        for x, j in enumerate(tix):
            nxt = tix[x + 1] if x + 1 < len(tix) else len(b)
            stop = nxt
            if x + 1 < len(tix) and nxt - 1 > j and b[nxt - 1][1].strip().isdigit():
                stop = nxt - 1              # 下一条的序号（漏了空行）
            if x == 0:
                ident = b[j - 1][1].strip() if j >= 1 else ""
            else:
                ident = b[j - 1][1].strip() if j - 1 > tix[x - 1] and b[j - 1][1].strip().isdigit() else ""
            ln, tl = b[j]
            s, e, ok, settings = parse_timing(tl, kind)
            body = [y[1] for y in b[j + 1:stop]]
            cues.append(Cue(s, e, body, ln=ln, ident=ident, settings=settings, ok=ok and s is not None and e is not None,
                            raw_time=tl.strip()))
    return Sub(kind, cues, "", f, head=head, extra=extra)


def parse_ass(text, f):
    lines = text.splitlines()
    sect, fmt, head, tail, cues, seen = "", None, [], [], [], False
    for k, line in enumerate(lines, 1):
        s = line.strip()
        if s.startswith("[") and s.endswith("]"):
            sect = s.lower()
        if sect == "[events]" and s.lower().startswith("format:"):
            fmt = [x.strip() for x in s.split(":", 1)[1].split(",")]
        if sect == "[events]" and fmt and s.startswith("Dialogue:"):
            parts = [x for x in s.split(":", 1)[1].lstrip().split(",", len(fmt) - 1)]
            parts += [""] * (len(fmt) - len(parts))
            fields = dict(zip(fmt, parts))
            a, b = fields.get("Start", ""), fields.get("End", "")
            st, en = parse_t(a), parse_t(b)
            ok = bool(STRICT["ass"].match(a.strip()) and STRICT["ass"].match(b.strip())) and st is not None and en is not None
            body = re.split(r"\\N|\\n", fields.get("Text", ""))
            cues.append(Cue(st, en, body, ln=k, fields=fields, ok=ok, raw_time=f"{a} → {b}"))
            seen = True
            continue
        (tail if seen else head).append(line)
    if fmt is None:
        raise hk.UserError(f"{f.name} 里没找到 [Events] 下面的 Format: 行，不像 ASS 字幕")
    return Sub("ass", cues, "", f, head=head, tail=tail, fmt=fmt)


# ---------- 写 ----------

def render(sub, cues=None, renumber=False):
    cues = sub.cues if cues is None else cues
    out = []
    if sub.kind == "ass":
        out += sub.head
        for c in cues:
            fl = dict(c.fields or {})
            fl["Start"], fl["End"] = fmt_t(c.start or 0, "ass"), fmt_t(c.end or 0, "ass")
            fl["Text"] = "\\N".join(c.lines)
            out.append("Dialogue: " + ",".join(fl.get(k, "") for k in sub.fmt))
        out += sub.tail
        return "\n".join(out) + "\n"
    if sub.kind == "vtt":
        out += sub.head + [""]
        for b in sub.extra:
            out += b + [""]
    for i, c in enumerate(cues, 1):
        if sub.kind == "srt":
            out.append(str(i) if renumber or not c.ident.isdigit() else c.ident)
        elif c.ident:
            out.append(c.ident)
        if c.start is None:
            out.append(c.raw_time)
        else:
            t = f"{fmt_t(c.start, sub.kind)} --> {fmt_t(c.end, sub.kind)}"
            out.append(t + (" " + c.settings if c.settings else ""))
        out += [x for x in c.lines if x.strip()] or ([""] if sub.kind == "srt" else [])
        out.append("")
    return "\n".join(out).rstrip("\n") + "\n"


def save(sub, text, out, enc_opt="same"):
    enc = sub.enc if enc_opt == "same" else enc_opt
    enc = {"utf-16": "utf-8", "utf-8-bom": "utf-8-sig"}.get(enc, enc)
    if sub.crlf:
        text = text.replace("\n", "\r\n")
    note = ""
    try:
        data = text.encode("gb18030" if enc == "gbk" else enc)
    except UnicodeEncodeError:
        data, note = text.encode("utf-8"), "（有字 GBK 存不下，改存 UTF-8）"
        enc = "utf-8"
    out = hk.new_path(out)
    out.write_bytes(data)
    return out, ENC_NAME.get(enc, enc) + note


# ---------- 检查 ----------

def opts_of(a):
    return {"cn": a.cn_max, "en": a.en_max, "lines": a.max_lines, "min": int(a.min_dur * 1000),
            "max": int(a.max_dur * 1000), "cps_cn": a.cps_cn, "cps_en": a.cps_en, "gap": a.gap}


def norm_punct(s):
    """中文行：挨着汉字的半角 , ? ! ; : . ... 改全角；英文行：全角标点改半角"""
    if not s:
        return s
    if has_cjk(s):
        s = re.sub(r"(?<=[\u4e00-\u9fff])\s*(?:\.{3,}|。{3,}|…(?!…))|(?:\.{3,}|。{3,})(?=\s*[\u4e00-\u9fff])", "……", s)
        out, skip_sp = [], False
        n = len(s)
        for i, ch in enumerate(s):
            if skip_sp and ch == " ":
                continue
            skip_sp = False
            if ch in H2F or ch == ".":
                p = next((s[k] for k in range(i - 1, -1, -1) if s[k] != " "), "")
                q = next((s[k] for k in range(i + 1, n) if s[k] != " "), "")
                if ch == ":" and p.isdigit() and q.isdigit():
                    pass
                elif ch == ".":
                    if p and is_cjk(p) and not (q and q.isalnum()):
                        while out and out[-1] == " ":
                            out.pop()
                        ch, skip_sp = "。", True
                elif (p and is_cjk(p)) or (q and is_cjk(q)):
                    while out and out[-1] == " ":
                        out.pop()
                    ch, skip_sp = H2F[ch], True
            out.append(ch)
        return "".join(out)
    if not any(ch in F2H for ch in s):
        return s
    out = []
    for i, ch in enumerate(s):
        if ch in F2H:
            r = F2H[ch]
            out.append(r)
            nx = s[i + 1] if i + 1 < len(s) else ""
            if r in ",.?!;:" and nx and nx.isalnum():
                out.append(" ")
        else:
            out.append(ch)
    return "".join(out)


def on_text(s, fn):
    """只改标签外面的文字"""
    parts = re.split(r"(\{[^}]*\}|<[^>]+>)", s)
    return "".join(p if TAG.fullmatch(p or "x") else fn(p) for p in parts)


def fix_typos(s):
    hits = []
    for rx, w, r in TYPO_RE:
        if rx.search(s):
            hits.append((w, r))
            s = rx.sub(r, s)
    return s, hits


def analyze(sub, o):
    iss = []
    kind = sub.kind

    def add(c, pos, typ, txt, sug):
        iss.append({"ln": c.ln, "no": pos, "time": tspan(c, kind), "type": typ, "text": txt, "fix": sug})

    prev_no, prev_start, last = None, None, {}
    for pos, c in enumerate(sub.cues, 1):
        whole = c.text()
        if kind == "srt":
            exp = 1 if prev_no is None else prev_no + 1
            if not c.ident.isdigit():
                add(c, pos, "序号乱", f"序号「{c.ident or '缺'}」", f"应为 {exp}；{AUTO['序号乱']}")
                prev_no = exp
            else:
                if int(c.ident) != exp:
                    add(c, pos, "序号乱", f"序号 {c.ident}（上一条是 {prev_no or '无'}）", f"应为 {exp}；{AUTO['序号乱']}")
                prev_no = int(c.ident)
        if c.orphan:
            add(c, pos, "条目中间有空行", whole, "字幕正文里不能有空行，播放器会把后半截当成坏条目；" + AUTO["条目中间有空行"])
        if c.start is None or c.end is None:
            add(c, pos, "时间认不出", c.raw_time, "时间写成 00:01:02,500 --> 00:01:04,000；" + AUTO["时间认不出"])
            continue
        if not c.ok:
            std = {"srt": "00:00:01,000", "vtt": "00:00:01.000", "ass": "0:00:01.00"}[kind]
            add(c, pos, "时间轴格式错", c.raw_time, f"标准写法 {std}（{'SRT 毫秒前用逗号' if kind == 'srt' else '小数点'}）；"
                + AUTO["时间轴格式错"])
        d = c.end - c.start
        if d <= 0:
            add(c, pos, "时间轴格式错", c.raw_time, "结束时间不晚于开始时间；fix 按读速补一个结束时间")
        if kind != "ass" and prev_start is not None and c.start < prev_start:
            add(c, pos, "时间顺序乱", f"开始 {fmt_t(c.start, kind)} 早于上一条 {fmt_t(prev_start, kind)}", AUTO["时间顺序乱"])
        prev_start = c.start if prev_start is None else max(prev_start, c.start)
        tr = c.track(kind)
        if tr is not None:
            p = last.get(tr)
            if p is not None and p.end is not None and c.start < p.end and c.start >= p.start:
                add(c, pos, "条目重叠", f"和上一条（{tspan(p, kind)}）重叠 {(p.end - c.start) / 1000:.2f} 秒",
                    f"上一条结束改到 {fmt_t(c.start - o['gap'], kind)}；{AUTO['条目重叠']}")
            if p is None or c.end is None or c.end >= (p.end or 0) or c.start >= p.start:
                last[tr] = c
        if not whole.replace("/", "").strip():
            add(c, pos, "空字幕", "（没有文字）", AUTO["空字幕"])
            continue
        if 0 < d < o["min"]:
            add(c, pos, "时长过短", f"只显示 {d / 1000:.2f} 秒：{whole}", f"至少 {o['min'] / 1000:g} 秒；{AUTO['时长过短']}")
        if d > o["max"]:
            add(c, pos, "时长过长", f"显示 {d / 1000:.2f} 秒：{whole}", f"不超过 {o['max'] / 1000:g} 秒；{AUTO['时长过长']}")
        shown = [plain(x) for x in c.lines if plain(x).strip()]
        if len(shown) > o["lines"]:
            add(c, pos, "超过行数", f"{len(shown)} 行：{whole}", f"最多 {o['lines']} 行；{AUTO['超过行数']}")
        for j, line in enumerate(shown, 1):
            cj = has_cjk(line)
            w, lim = width(line, cj), (o["cn"] if cj else o["en"])
            if w > lim:
                add(c, pos, "每行超字数", f"第 {j} 行 {nice(w)} {'字' if cj else '个字符'}（上限 {lim}）：{line.strip()}",
                    AUTO["每行超字数"])
        cj = has_cjk(whole)
        n = count_chars(" ".join(shown), cj)
        lim = o["cps_cn"] if cj else o["cps_en"]
        if d > 0 and n / (d / 1000) > lim:
            need = n / lim
            add(c, pos, "读速过快", f"{nice(n)} {'字' if cj else '个字符'} / {d / 1000:.2f} 秒 = 每秒 {n / (d / 1000):.1f}"
                f"（上限 {lim:g}）：{whole}",
                f"至少显示 {need:.1f} 秒，或删到 {int(lim * d / 1000)} {'字' if cj else '个字符'}以内；{AUTO['读速过快']}")
        for line in c.lines:
            t = on_text(line, lambda x: fix_typos(x)[0])
            for w, r in fix_typos(plain(line))[1]:
                add(c, pos, "错别字", f"「{w}」：{plain(line).strip()}", f"改成「{r}」")
            if on_text(t, norm_punct) != t:
                add(c, pos, "标点混用", plain(line).strip(), "改成：" + plain(on_text(t, norm_punct)).strip())
            pl = plain(line)
            if pl and pl != pl.strip(" \u3000\t"):
                add(c, pos, "首尾空格", repr(pl), AUTO["首尾空格"])
    return iss


# ---------- 自动修 ----------

UNIT_CN = re.compile(r"[^，。！？；、,.!?;…]+[，。！？；、,.!?;…」”’）)]*\s*|[，。！？；、,.!?;…]+\s*")
UNIT_EN = re.compile(r"[^,.!?;]+[,.!?;]*[\"')]*\s*|[,.!?;]+\s*")
BREAK_AFTER = set("，。！？；、：,.!?;:… ")
NO_LINE_START = set("，。！？；、：,.!?;:…”’）」》")


def wrap(text, lim, cj):
    """断成尽量少、尽量等长的几行；中文优先断在标点后，英文只断在空格"""
    text = re.sub(r"\s+", " ", text).strip()
    if not text:
        return []
    total = width(text, cj)
    if total <= lim:
        return [text]
    n = math.ceil(total / lim)
    for _ in range(4):
        lines = _wrap_n(text, lim, cj, n)
        if lines:
            return lines
        n += 1
    out, cur = [], ""                      # 实在断不开（超长英文单词）：硬切
    for ch in text:
        if width(cur + ch, cj) > lim and cur:
            out.append(cur.strip())
            cur = ""
        cur += ch
    return out + ([cur.strip()] if cur.strip() else [])


def _wrap_n(text, lim, cj, n):
    lines, rest = [], text
    for i in range(n - 1, 0, -1):
        tw = width(rest, cj)
        target = tw / (i + 1)
        best, bscore = None, None
        for k in range(1, len(rest)):
            a, b = rest[:k].rstrip(), rest[k:].lstrip()
            if not a or not b:
                continue
            if not cj and rest[k - 1] != " " and rest[k] != " ":
                continue
            if b[0] in NO_LINE_START:
                continue
            wa = width(a, cj)
            if wa > lim:
                break
            if width(b, cj) > lim * i:
                continue
            sc = abs(wa - target)
            if cj and a[-1] in BREAK_AFTER:
                sc -= lim * 0.5
            if bscore is None or sc < bscore:
                best, bscore = k, sc
        if best is None:
            return None
        lines.append(rest[:best].strip())
        rest = rest[best:].strip()
    if width(rest, cj) > lim:
        return None
    return lines + [rest]


def balance(text, lim, cj, nlines):
    return wrap(text, lim, cj)


def join_lines(lines, cj):
    out = ""
    for x in lines:
        x = x.strip()
        if not x:
            continue
        if out and (not cj or (out[-1] not in BREAK_AFTER)):
            out += " "
        out += x
    return out


def split_cue(c, o, cj):
    """按标点把一条拆成几条，时间按字数分"""
    text = join_lines(c.lines, cj)
    units = [u for u in (UNIT_CN if cj else UNIT_EN).findall(text) if u.strip()]
    lim = o["cn"] if cj else o["en"]
    d = c.end - c.start
    need_lines = len(wrap(text, lim, cj))
    k = max(math.ceil(need_lines / o["lines"]), math.ceil(d / o["max"]) if d > o["max"] else 1)
    if len(units) < 2 or k < 2:
        return None
    k = min(k, len(units))
    ws = [width(u.strip(), cj) for u in units]
    groups = None
    for kk in range(k, len(units) + 1):
        groups = best_groups(units, ws, kk, lim * o["lines"])
        if groups:
            break
    if not groups:
        return None
    out = []
    for g in groups:
        t = "".join(g).strip()
        if cj:
            t = t.rstrip("，、；,;")
        ls = balance(t, lim, cj, o["lines"])
        if len(ls) > o["lines"]:
            return None
        out.append((ls, max(count_chars(t, cj), 0.5)))
    if len(out) < 2:
        return None
    pieces, t0 = [], c.start
    wsum = sum(w for _, w in out)
    for i, (ls, w) in enumerate(out):
        t1 = c.end if i == len(out) - 1 else t0 + int(d * w / wsum)
        n = c.clone(start=t0, end=t1, lines=ls)
        n.log = c.log + [f"拆成 {len(out)} 条之第 {i + 1} 条"]
        pieces.append(n)
        t0 = t1
    return pieces


def best_groups(units, ws, k, cap):
    """把 units 连续切成 k 组，让最长的一组尽量短（每组宽度不超过 cap）"""
    n = len(units)
    pre = [0.0]
    for w in ws:
        pre.append(pre[-1] + w)
    INF = float("inf")
    dp = [[INF] * (n + 1) for _ in range(k + 1)]
    cut = [[0] * (n + 1) for _ in range(k + 1)]
    dp[0][0] = 0
    for g in range(1, k + 1):
        for j in range(g, n + 1):
            for i in range(g - 1, j):
                w = pre[j] - pre[i]
                if w > cap * 1.05:
                    continue
                v = max(dp[g - 1][i], w)
                if v < dp[g][j]:
                    dp[g][j], cut[g][j] = v, i
    if dp[k][n] == INF:
        return None
    out, j = [], n
    for g in range(k, 0, -1):
        i = cut[g][j]
        out.append(units[i:j])
        j = i
    return out[::-1]


def need_ms(c, o):
    cj = has_cjk(c.text())
    n = count_chars(" ".join(plain(x) for x in c.lines), cj)
    lim = o["cps_cn"] if cj else o["cps_en"]
    return max(o["min"], int(math.ceil(n / lim * 1000)))


def do_fix(sub, o):
    kind = sub.kind
    cues = [c.clone() for c in sub.cues]
    glog = []
    # 0. 时间认不出：按前后条猜
    for i, c in enumerate(cues):
        if c.start is None or c.end is None:
            prev = next((x for x in reversed(cues[:i]) if x.end is not None), None)
            nxt = next((x for x in cues[i + 1:] if x.start is not None), None)
            s = c.start if c.start is not None else (prev.end if prev else 0)
            e = c.end if c.end is not None else (nxt.start if nxt else s + 2000)
            if e <= s:
                e = s + 1000
            c.start, c.end = s, e
            c.log.append("⚠ 时间认不出，按前后条猜的，要对照视频核对")
        elif not c.ok:
            c.log.append("时间改成标准格式")
    # 1. 空字幕
    kept = []
    for c in cues:
        if not c.text().replace("/", "").strip():
            glog.append(f"删掉空字幕：原第 {c.src} 行 {tspan(c, kind)}")
        else:
            kept.append(c)
    cues = kept
    # 2. 文字：首尾空格、错别字、标点
    for c in cues:
        new = []
        for line in c.lines:
            x = line.strip(" \u3000\t") if not TAG.search(line[:1] + line[-1:]) else line
            if x != line:
                c.log.append("去掉首尾空格")
            y, hits = x, []
            y = on_text(y, lambda s: fix_typos(s)[0])
            for w, r in fix_typos(plain(x))[1]:
                c.log.append(f"错别字「{w}」→「{r}」")
            z = on_text(y, norm_punct)
            if z != y:
                c.log.append("统一标点")
            new.append(z)
        c.lines = [x for x in new if plain(x).strip()] or new[:1]
    # 3. 排序 + 结束不晚于开始
    order = sorted(range(len(cues)), key=lambda i: (cues[i].start, i))
    if kind != "ass" and order != list(range(len(cues))):
        glog.append("有条目时间顺序乱，按开始时间重排了")
        cues = [cues[i] for i in order]
    for c in cues:
        if c.end <= c.start:
            c.end = c.start + need_ms(c, o)
            c.log.append("结束时间早于开始，按读速补了结束时间")

    def tagged(c):
        return bool(TAG.search("".join(c.lines)))

    # 4. 合并过碎条目
    merged = []
    for c in cues:
        p = merged[-1] if merged else None
        if (p is not None and kind != "ass" and not tagged(p) and not tagged(c)
                and c.start - p.end <= MERGE_GAP
                and (p.end - p.start < o["min"] or c.end - c.start < o["min"])):
            cj = has_cjk(p.text() + c.text())
            lim = o["cn"] if cj else o["en"]
            text = join_lines(p.lines + c.lines, cj)
            ls = balance(text, lim, cj, o["lines"])
            if len(ls) <= o["lines"] and max(p.end, c.end) - p.start <= o["max"]:
                n = p.clone(end=max(p.end, c.end), lines=ls)
                n.orig = p.orig + " ｜ " + c.orig
                n.src = f"{p.src}+{c.src}"
                n.log = p.log + c.log + ["和下一条合并（太碎）"]
                merged[-1] = n
                continue
        merged.append(c)
    cues = merged
    # 5. 超长行 / 超行数 / 时长过长：重新断行或拆条
    out = []
    for c in cues:
        if tagged(c):
            out.append(c)
            continue
        cj = has_cjk(c.text())
        lim = o["cn"] if cj else o["en"]
        shown = [x for x in c.lines if x.strip()]
        too_wide = any(width(x, has_cjk(x)) > (o["cn"] if has_cjk(x) else o["en"]) for x in shown)
        too_many = len(shown) > o["lines"]
        too_long = c.end - c.start > o["max"]
        if not (too_wide or too_many or too_long):
            out.append(c)
            continue
        if not too_long:
            ls = balance(join_lines(shown, cj), lim, cj, o["lines"])
            if len(ls) <= o["lines"]:
                c.lines = ls
                c.log.append("重新断行")
                out.append(c)
                continue
        pieces = split_cue(c, o, cj)
        if pieces:
            out += pieces
        else:
            if too_wide or too_many:
                ls = wrap(join_lines(shown, cj), lim, cj)
                if len(ls) <= o["lines"]:
                    c.lines = ls
                    c.log.append("重新断行")
            out.append(c)
    cues = out
    # 6. 重叠：前一条截到后一条开始前
    tracks = {}
    for i, c in enumerate(cues):
        tracks.setdefault(c.track(kind), []).append(i)
    nxt_of = {}
    for tr, idx in tracks.items():
        if tr is None:
            continue
        idx = sorted(idx, key=lambda i: cues[i].start)
        for a, b in zip(idx, idx[1:]):
            nxt_of[a] = b
            p, c = cues[a], cues[b]
            if c.start < p.end:
                new_end = c.start - o["gap"]
                if new_end > p.start:
                    p.log.append(f"和下一条重叠，结束从 {fmt_t(p.end, kind)} 截到 {fmt_t(new_end, kind)}")
                    p.end = new_end
    # 7. 补最短时长 / 读速：只往后延，不压下一条
    for i, c in enumerate(cues):
        want = need_ms(c, o)
        if c.end - c.start >= want:
            continue
        limit = cues[nxt_of[i]].start - o["gap"] if i in nxt_of else c.start + want
        new_end = min(c.start + want, max(limit, c.end), c.start + o["max"])
        if new_end > c.end:
            c.log.append(f"显示时间从 {(c.end - c.start) / 1000:.2f} 秒延到 {(new_end - c.start) / 1000:.2f} 秒")
            c.end = new_end
    if kind == "srt":
        bad = sum(1 for i, c in enumerate(sub.cues, 1) if c.ident != str(i))
        if bad or len(cues) != len(sub.cues):
            glog.append(f"序号从 1 重排（原来对不上的 {bad} 处）")
    return cues, glog


# ---------- Excel（标准库手写 xlsx） ----------

def col_name(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def xml_text(v):
    v = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(v))
    return escape(v)


def write_xlsx(out, sheets):
    """sheets: [(表名, 表头, 行, 列宽)]"""
    main = NS + "spreadsheetml/2006/main"
    rel = NS + "officeDocument/2006/relationships"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
              f'<Types xmlns="{NS}package/2006/content-types">',
              '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
              '<Default Extension="xml" ContentType="application/xml"/>',
              '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
              '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
        ct += [f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
               for i in range(1, len(sheets) + 1)]
        z.writestr("[Content_Types].xml", "".join(ct) + "</Types>")
        z.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   f'<Relationships xmlns="{NS}package/2006/relationships">'
                   f'<Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        wb = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{main}" xmlns:r="{rel}"><sheets>']
        wb += [f'<sheet name="{xml_text(s[0])}" sheetId="{i}" r:id="rId{i}"/>' for i, s in enumerate(sheets, 1)]
        z.writestr("xl/workbook.xml", "".join(wb) + "</sheets></workbook>")
        rels = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{NS}package/2006/relationships">']
        rels += [f'<Relationship Id="rId{i}" Type="{rel}/worksheet" Target="worksheets/sheet{i}.xml"/>'
                 for i in range(1, len(sheets) + 1)]
        rels.append(f'<Relationship Id="rId{len(sheets) + 1}" Type="{rel}/styles" Target="styles.xml"/>')
        z.writestr("xl/_rels/workbook.xml.rels", "".join(rels) + "</Relationships>")
        z.writestr("xl/styles.xml", f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="{main}">'
                   '<fonts count="2"><font><sz val="11"/><name val="等线"/></font><font><b/><sz val="11"/><name val="等线"/></font></fonts>'
                   '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
                   '<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill></fills>'
                   '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
                   '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                   '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
                   '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
                   '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf>'
                   '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
                   '</styleSheet>')
        for i, (name, head, rows, widths) in enumerate(sheets, 1):
            x = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{main}" xmlns:r="{rel}">'
                 '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                 '</sheetView></sheetViews><cols>']
            x += [f'<col min="{j}" max="{j}" width="{w}" customWidth="1"/>' for j, w in enumerate(widths, 1)]
            x.append("</cols><sheetData>")
            for r, row in enumerate([head] + rows, 1):
                x.append(f'<row r="{r}">')
                for j, v in enumerate(row):
                    ref = f"{col_name(j)}{r}"
                    st = 1 if r == 1 else 2
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        x.append(f'<c r="{ref}" s="{st}"><v>{v}</v></c>')
                    else:
                        x.append(f'<c r="{ref}" s="{st}" t="inlineStr"><is><t xml:space="preserve">'
                                 f'{xml_text("" if v is None else v)}</t></is></c>')
                x.append("</row>")
            x.append("</sheetData></worksheet>")
            z.writestr(f"xl/worksheets/sheet{i}.xml", "".join(x))


# ---------- 命令 ----------

def summary_line(sub):
    return (f"读到：{sub.path.name}（{sub.kind.upper()}，{ENC_NAME.get(sub.enc, sub.enc)}，{len(sub.cues)} 条"
            + (f"，{fmt_t(min(c.start for c in sub.cues if c.start is not None))} 至 "
               f"{fmt_t(max(c.end for c in sub.cues if c.end is not None))}" if any(c.start is not None for c in sub.cues) else "")
            + "）")


def counts(iss):
    cnt = {}
    for x in iss:
        cnt[x["type"]] = cnt.get(x["type"], 0) + 1
    return cnt


def cmd_check(a):
    o = opts_of(a)
    sub = load(a.file)
    print(summary_line(sub))
    print(f"口径：中文每行 ≤{o['cn']} 字、英文 ≤{o['en']} 字符、≤{o['lines']} 行，显示 {o['min'] / 1000:g}–{o['max'] / 1000:g} 秒，"
          f"读速中文 ≤{o['cps_cn']:g} 字/秒、英文 ≤{o['cps_en']:g} 字符/秒")
    iss = analyze(sub, o)
    cnt = counts(iss)
    if not iss:
        print("\n没发现问题。")
    else:
        print(f"\n共 {len(iss)} 处问题：")
        for t in TYPES:
            if t in cnt:
                print(f"  {t:<8} {cnt[t]:>4} 处　→ {AUTO.get(t, '')}")
        print("\n前 30 处：")
        for x in iss[:30]:
            print(f"  第 {x['ln']} 行 ｜ {x['time']} ｜ {x['type']} ｜ {x['text'][:46]}")
        if len(iss) > 30:
            print(f"  ……还有 {len(iss) - 30} 处，见 Excel")
    rows = [[x["ln"], x["no"], x["time"], x["type"], x["text"], x["fix"]] for x in iss]
    summ = [[t, cnt[t], AUTO.get(t, "")] for t in TYPES if t in cnt]
    out = hk.new_path(Path(a.out_dir or ".") / f"{sub.path.stem}_问题清单.xlsx")
    write_xlsx(out, [("问题清单", ["行号", "第几条", "时间", "类型", "原文", "建议"], rows, [7, 7, 28, 12, 50, 50]),
                     ("汇总", ["类型", "处数", "fix 怎么处理"], summ, [14, 8, 60])])
    print(f"\n已存：{out}")
    if iss:
        print(f"接着跑：fix {sub.path.name}　自动修，出修订字幕和修改对照；修完再 check 一遍。")
    return 0


def md_cell(s):
    return str(s).replace("|", "\\|").replace("\n", " ")


def cmd_fix(a):
    o = opts_of(a)
    sub = load(a.file)
    print(summary_line(sub))
    before = analyze(sub, o)
    cues, glog = do_fix(sub, o)
    new = Sub(sub.kind, cues, sub.enc, sub.path, sub.head, sub.tail, sub.fmt, sub.crlf, sub.extra)
    after = analyze(Sub(sub.kind, [c.clone(ident=str(i), ok=True) for i, c in enumerate(cues, 1)], sub.enc, sub.path,
                        sub.head, sub.tail, sub.fmt, sub.crlf, sub.extra), o)
    d = Path(a.out_dir or ".")
    out, enc = save(new, render(new, renumber=True), d / f"{sub.path.stem}_修订{sub.path.suffix.lower()}", a.encoding)
    cb, ca = counts(before), counts(after)
    md = [f"# 字幕修改对照：{sub.path.name}", "",
          f"- 原文件：{sub.kind.upper()}，{ENC_NAME.get(sub.enc, sub.enc)}，{len(sub.cues)} 条",
          f"- 修订版：{out.name}，{enc}，{len(cues)} 条", "",
          "## 问题数（修前 → 修后）", "", "| 类型 | 修前 | 修后 |", "|---|---|---|"]
    md += [f"| {t} | {cb.get(t, 0)} | {ca.get(t, 0)} |" for t in TYPES if cb.get(t) or ca.get(t)]
    if glog:
        md += ["", "## 整体改动", ""] + [f"- {x}" for x in glog]
    md += ["", "## 逐条改动", "", "| 新序号 | 原行号 | 时间（修后） | 改了什么 | 原文 | 修后 |", "|---|---|---|---|---|---|"]
    nchg = 0
    for i, c in enumerate(cues, 1):
        now = " / ".join(c.lines)
        if c.log or now != c.orig:
            nchg += 1
            md.append(f"| {i} | {c.src} | {tspan(c, sub.kind)} | {md_cell('；'.join(dict.fromkeys(c.log)) or '改文字')} | "
                      f"{md_cell(c.orig)} | {md_cell(now)} |")
    if after:
        md += ["", "## 修完还剩的（要人看）", "", "| 第几条 | 时间 | 类型 | 内容 | 建议 |", "|---|---|---|---|---|"]
        md += [f"| {x['no']} | {x['time']} | {x['type']} | {md_cell(x['text'])} | {md_cell(x['fix'])} |" for x in after]
    md += ["", "> 自动修只动时间轴、断行和明确的错字标点，不改意思；拆条的时间按字数分，最好对着视频过一遍。"]
    mout = hk.new_path(d / f"{sub.path.stem}_修改对照.md")
    mout.write_text("\n".join(md) + "\n", encoding="utf-8")
    print(f"修前 {len(before)} 处问题，修后剩 {len(after)} 处；改动了 {nchg} 条（{len(sub.cues)} 条 → {len(cues)} 条）")
    for t in TYPES:
        if cb.get(t) or ca.get(t):
            print(f"  {t:<8} {cb.get(t, 0):>3} → {ca.get(t, 0)}")
    for x in glog:
        print("  · " + x)
    print(f"已存：{out}（{enc}）")
    print(f"已存：{mout}")
    if after:
        print("剩下的在修改对照末尾，多半是要删字或要对视频才能定的。")
    return 0


def parse_offset(s):
    m = re.fullmatch(r"\s*([+-]?)\s*(\d+(?:\.\d+)?)\s*(ms|毫秒|s|秒)?\s*", s)
    if not m:
        raise hk.UserError("平移量写成 +500（毫秒）、-1200、+1.5s 这样")
    v = float(m.group(2)) * (1000 if m.group(3) in ("s", "秒") else 1)
    return int(round(-v if m.group(1) == "-" else v))


def cmd_shift(a):
    off = parse_offset(a.offset)
    sub = load(a.file)
    print(summary_line(sub))
    clip = 0
    for c in sub.cues:
        if c.start is None:
            continue
        s, e = c.start + off, c.end + off
        if s < 0:
            clip += 1
        c.start, c.end = max(0, s), max(0, e)
    sign = "+" if off >= 0 else "-"
    out, enc = save(sub, render(sub), Path(a.out_dir or ".") / f"{sub.path.stem}_平移{sign}{abs(off)}ms{sub.path.suffix.lower()}",
                    a.encoding)
    print(f"整体{'推后' if off >= 0 else '提前'} {abs(off)} 毫秒，{len(sub.cues)} 条。")
    if clip:
        print(f"⚠ 有 {clip} 条平移后跑到 0 秒之前，已截到 0 秒，看一下开头几条。")
    print(f"已存：{out}（{enc}）")
    return 0


def cmd_convert(a):
    sub = load(a.file)
    print(summary_line(sub))
    to = (a.to or ("srt" if sub.kind != "srt" else "vtt")).lower().lstrip(".")
    if to not in ("srt", "vtt"):
        raise hk.UserError("--to 只能是 srt 或 vtt（ASS 可以转成这两种，反过来不做）")
    if to == sub.kind:
        raise hk.UserError(f"已经是 {to.upper()} 了；想改编码用 fix --encoding utf-8")
    dropped = 0
    cues = []
    for c in sub.cues:
        lines = []
        for x in c.lines:
            y = re.sub(r"\{[^}]*\}", "", x).replace("\\h", " ")
            if to == "srt":
                y = re.sub(r"</?(?!/?[ibu]>)[^>]+>", "", y)
            if y != x:
                dropped += 1
            lines.append(y)
        cues.append(c.clone(lines=lines, settings="" if to == "srt" else c.settings,
                            ident=c.ident if (to == "vtt" and sub.kind == "vtt") else ""))
        if to == "srt" and c.settings:
            dropped += 1
    new = Sub(to, cues, "utf-8", sub.path, head=["WEBVTT"] if to == "vtt" else [], crlf=sub.crlf)
    out, enc = save(new, render(new, renumber=True), Path(a.out_dir or ".") / f"{sub.path.stem}.{to}", "utf-8")
    print(f"{sub.kind.upper()} → {to.upper()}，{len(cues)} 条，时间轴原样（毫秒不变"
          + ("；ASS 是厘秒精度" if sub.kind == "ass" else "") + "）。")
    if dropped:
        print(f"去掉了 {dropped} 处 {to.upper()} 不认的样式标签 / 位置设置（文字没动）。")
    print(f"已存：{out}（{enc}）")
    return 0


SAMPLE_SRT = [
    ("1", "00:00:01,000 --> 00:00:03,200", ["大家好，欢迎来到今天的发布会。"]),
    ("2", "00:00:03,400 --> 00:00:06,000", ["今天我们带来三款新产品。"]),
    ("3", "00:00:06,000 --> 00:00:11,000", ["首先，我们来看第一款智能手表，它在续航、屏幕亮度和健康监测上都做了全面升级。"]),
    ("4", "00:00:10,600 --> 00:00:13,800", ["单次充电可以用十四天。"]),
    ("5", "00:00:14,000 --> 00:00:16,000", ["在次感谢合作伙伴的支持。"]),
    ("6", "00:00:16,200 --> 00:00:17,400", ["这款耳机的降噪深度达到了四十八分贝"]),
    ("7", "00:00:19,500 --> 00:00:21,000", ["我们以经准备好了,"]),
    ("8", "00:00:21,100 --> 00:00:21,500", ["对，"]),
    ("9", "00:00:21,600 --> 00:00:23,500", ["就是现在。"]),
    ("11", "00:00:24,000 --> 00:00:26,500", ["即然大家都很期待，"]),
    ("12", "00:00:27.000 --> 00:00:29,500", ["那我们就直接上手体验。"]),
    ("13", "00:00:30,000 --> 00:00:31,000", []),
    ("14", "00:00:31,500 --> 00:00:40,500", ["第一步，打开手机蓝牙。", "第二步，长按耳机两秒。", "第三步，在弹窗里点连接。"]),
    ("15", "00:00:41,000 --> 00:00:45,000", [" Thank you all for coming today，and please enjoy the live demo session。 "]),
    ("16", "00:00:45,500 --> 00:00:48,000", ["谢谢大家！"]),
]

SAMPLE_ASS = """[Script Info]
Title: 示例
ScriptType: v4.00+
PlayResX: 1920
PlayResY: 1080

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Default,Microsoft YaHei,60,&H00FFFFFF,&H000000FF,&H00000000,&H64000000,0,0,0,0,100,100,0,0,1,2,1,2,30,30,40,1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
Dialogue: 0,0:00:01.00,0:00:03.50,Default,,0,0,0,,欢迎收看本期节目。
Dialogue: 0,0:00:03.20,0:00:06.00,Default,,0,0,0,,今天聊聊{\\i1}旅行{\\i0}这件事。
Dialogue: 0,0:00:06.20,0:00:09.00,Default,,0,0,0,,出门在外必竟安全第一。
Dialogue: 0,0:00:00.00,0:00:05.00,Default,,0,0,0,,{\\pos(960,80)}第 12 期
"""


def cmd_sample(a):
    d = Path(a.out_dir or ".")
    body = []
    for ident, t, lines in SAMPLE_SRT:
        body += [ident, t] + lines + [""]
    srt = hk.new_path(d / "示例字幕.srt")
    srt.write_bytes("\r\n".join(body).encode("gbk"))
    ass = hk.new_path(d / "示例字幕.ass")
    ass.write_bytes(SAMPLE_ASS.encode("utf-8-sig"))
    print(f"已存：{srt}（GBK 编码，老剪辑软件导出的常见情况，{len(SAMPLE_SRT)} 条）")
    print(f"已存：{ass}（UTF-8 带 BOM 的 ASS，4 条）")
    print("\n示例字幕.srt 里故意留了这些问题：")
    print("  1. 第 3 条一行 37 个字，超过 16 字；第 3、4 条重叠 0.4 秒")
    print("  2. 第 6 条 17 个字只显示 1.2 秒，读速每秒 14 字（上限 9）")
    print("  3. 错别字：第 5 条「在次」、第 7 条「以经」、第 10 条「即然」")
    print("  4. 第 7 条中文后面用了半角逗号；第 14 条英文里用了全角逗号句号，还带首尾空格、超过 42 字符")
    print("  5. 第 8 条「对，」只显示 0.4 秒，太碎；序号 9 后面直接跳到 11")
    print("  6. 第 11 条时间写成 00:00:27.000（SRT 应该用逗号）；第 12 条是空字幕")
    print("  7. 第 13 条三行、显示 9 秒，超过 2 行和 7 秒")
    print("示例字幕.ass：第 1、2 条重叠，第 3 条「必竟」，第 4 条是带 \\pos 的角标（不算重叠）。")
    print("\n接着跑：check 示例字幕.srt　→　fix 示例字幕.srt　→　check 示例字幕_修订.srt")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    print("只用 Python 自带的库：读写 SRT / VTT / ASS、出问题清单 Excel（自己写 xlsx）都不用另装包。")
    try:
        "测试".encode("gb18030")
        print("编码：UTF-8、UTF-8 带 BOM、UTF-16、GBK / GB18030 都能读；修订版默认按原编码存。")
    except LookupError:
        print("⚠ 这个 Python 没有 GBK 编码表，GBK 字幕读不了")
    print(f"内置错别字词表 {len(TYPOS)} 条（只收确定写错的，「的地得」这类不判）。")
    print("这个技能在本机运行：不联网、不用 Key、不上传字幕，也不调模型。")
    print("结论：可以用。")
    return 0


def add_opts(p):
    p.add_argument("--cn-max", type=int, default=CN_MAX, help=f"中文每行最多几个字（默认 {CN_MAX}）")
    p.add_argument("--en-max", type=int, default=EN_MAX, help=f"英文每行最多几个字符（默认 {EN_MAX}）")
    p.add_argument("--max-lines", type=int, default=MAX_LINES, help="每条最多几行（默认 2）")
    p.add_argument("--min-dur", type=float, default=MIN_DUR, help="最短显示几秒（默认 0.7）")
    p.add_argument("--max-dur", type=float, default=MAX_DUR, help="最长显示几秒（默认 7）")
    p.add_argument("--cps-cn", type=float, default=CPS_CN, help="中文每秒最多几个字（默认 9）")
    p.add_argument("--cps-en", type=float, default=CPS_EN, help="英文每秒最多几个字符（默认 20）")
    p.add_argument("--gap", type=int, default=0, help="修重叠时两条之间留几毫秒（默认 0）")
    p.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")


def main(argv=None):
    p = argparse.ArgumentParser(prog="sc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("check", help="查字幕：时间轴、行长、读速、错别字、标点，出问题清单 Excel")
    c.add_argument("file")
    add_opts(c)
    c = s.add_parser("fix", help="自动修：重叠、短时长、超长行、碎条、序号、标点，出修订字幕和修改对照")
    c.add_argument("file")
    add_opts(c)
    c.add_argument("--encoding", choices=["same", "utf-8", "utf-8-bom", "gbk"], default="same",
                   help="修订版存什么编码（默认和原文件一样）")
    c = s.add_parser("shift", help="整体平移时间轴，+500 推后半秒，-1200 提前 1.2 秒")
    c.add_argument("file")
    c.add_argument("offset", help="+500 / -1200（毫秒），也认 +1.5s")
    c.add_argument("--out-dir")
    c.add_argument("--encoding", choices=["same", "utf-8", "utf-8-bom", "gbk"], default="same")
    c = s.add_parser("convert", help="SRT 和 VTT 互转（ASS 也能转成这两种）")
    c.add_argument("file")
    c.add_argument("--to", choices=["srt", "vtt"])
    c.add_argument("--out-dir")
    c = s.add_parser("sample", help="造一份 GBK 编码的示例 SRT 和一份 ASS，故意留了各类问题")
    c.add_argument("--out-dir")
    return hk.run(p, {"check": cmd_check, "fix": cmd_fix, "shift": cmd_shift, "convert": cmd_convert,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
