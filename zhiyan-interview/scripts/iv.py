"""采访稿 / 访谈逐字稿：录音转成分说话人的逐字稿（要 Key）；已有的转写稿（飞书妙记、讯飞听见、通义听悟导出的
txt / docx、字幕 srt / vtt、自己打的稿）整理成论文附录用的逐字稿 Word（带行号）、问答体采访稿、编码用 Excel，
改说话人名字、匿名化、去口头语、隐私检查（本机免费）。

标准格式（listen 存的、用户自己改的都是这样，一段一行）：
  [00:01:23] 访谈者：您平时工作中接触最多的是哪类居民？
  [00:01:30] 受访者：主要还是老年人……
时间可以不写；说话人后面用中文或英文冒号。
"""
from __future__ import annotations

import argparse
import base64
import json
import re
import subprocess
import sys
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import hk_paid as pay
import hk_route as hk

OUT = "采访稿"
MODEL = "qwen3.8-omni-flash"
UNIT = 0.004                # ¥/分钟，按 2026-12 实测（约 ¥0.002/分钟）留余量
PROMPT_V = "i1"
SEG, SEG_MAX = 150, 180      # 每段约 2.5 分钟，最长 3 分钟（太长模型会断开）
RATE = 16000
AUDIO_EXT = (".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg", ".opus", ".wma", ".amr",
             ".mp4", ".mov", ".mkv", ".webm", ".m4v", ".3gp")
TEXT_EXT = (".txt", ".md", ".docx", ".srt", ".vtt")

ASKER = re.compile(r"^(访谈者|采访者|访问者|访员|记者|主持人?|研究者|调研员|问|Q|I|Interviewer|采访人)\d*$", re.I)
ROLE_WORDS = re.compile(r"^(访谈者|采访者|访问者|访员|记者|主持人?|研究者|调研员|受访者|被访者|被采访者|嘉宾|问|答|Q|A|I|R|"
                        r"Interviewer|Interviewee|说话人\s*\d+|发言人\s*\d+|讲话人\s*\d+|Speaker\s*\d+|S\d+)$", re.I)
TS = r"(?:\d{1,2}:)?\d{1,2}:\d{2}(?:[.,]\d{1,3})?"
LINE = re.compile(rf"^\s*(?:[\[【(（]\s*({TS})\s*[\]】)）]|({TS}))?\s*([^\s:：，。？！、]{{1,12}}?(?:\s?\d{{1,2}})?)\s*[:：]\s*(.*)$")
HEAD = re.compile(rf"^\s*(?:(.{{1,16}}?)\s+[\[【(（]?({TS})[\]】)）]?|[\[【(（]?({TS})[\]】)）]?\s+(.{{1,16}}?))\s*$")
SRT_T = re.compile(r"^\s*(\d{1,2}:\d{2}:\d{2}[.,]\d{1,3}|\d{1,2}:\d{2}[.,]\d{1,3})\s*-->\s*")
FILLER = re.compile(r"(^|[，。？！、；：,.?!\s…])(?:嗯+|啊+|呃+|额+|唔+|哦+|噢+|诶+|欸+|呐+|哈+)(?:[，、,\s]+|(?=[。？！?!]))")
REPEAT = re.compile(r"(就是说|就是|那个|这个|然后|所以|但是|我们|我|他们|他|她|你|对|是|嗯)(?:[，、,\s]?\1)+")
PHONE = re.compile(r"(?<!\d)1[3-9]\d(?:[\s-]?\d{4}){2}(?!\d)")
IDNO = re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)")
EMAIL = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
UNCLEAR = re.compile(r"[\[【(（]\s*(?:听不清|听不清楚|不清楚|inaudible|\?\?+)\s*[\]】)）]", re.I)
SURNAME = set("王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈"
              "姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤")
TITLES = "老师|医生|大夫|护士|阿姨|叔叔|大爷|大妈|奶奶|爷爷|主任|经理|总|校长|书记|局长|科长|处长|院长|师傅|老板|姐|哥|同学|教授|律师"
WHO_NAME = re.compile(rf"(?:我叫|我是|叫做|名叫|姓名是)\s*([{''.join(sorted(SURNAME))}][一-鿿]{{1,2}})")
TITLE_NAME = re.compile(rf"(?:小|老)?([{''.join(sorted(SURNAME))}])(?:{TITLES})")


# ---------------------------------------------------------------- 时间

def secs(t: str | None) -> float | None:
    if not t:
        return None
    t = t.replace(",", ".")
    parts = [float(x) for x in t.split(":")]
    v = 0.0
    for x in parts:
        v = v * 60 + x
    return v


def hms(s: float | None) -> str:
    if s is None:
        return ""
    s = int(s)
    return f"{s // 3600:02d}:{s % 3600 // 60:02d}:{s % 60:02d}"


# ---------------------------------------------------------------- 读转写稿

def _speaker_ok(name: str, counts: Counter) -> bool:
    name = name.strip()
    return bool(ROLE_WORDS.match(name)) or counts[name] >= 2


def parse(path: Path) -> list[dict]:
    """转写稿 → [{t, who, text}]。认得：标准格式、「名字 时间」单独一行的（飞书、讯飞、听悟导出）、srt / vtt、问答体"""
    raw = hk.read_text(path) if path.suffix.lower() == ".docx" else _read(path)
    lines = [x.rstrip() for x in raw.replace("\r", "").split("\n")]
    if path.suffix.lower() in (".srt", ".vtt") or sum(1 for x in lines if SRT_T.match(x)) >= 3:
        return _parse_subs(lines)
    counts = Counter()
    for x in lines:
        m = LINE.match(x)
        if m and m.group(4).strip():
            counts[m.group(3).strip()] += 1
        h = HEAD.match(x)
        if h:
            counts[(h.group(1) or h.group(4) or "").strip()] += 1
    turns: list[dict] = []
    pending = None                          # 「名字 时间」单独一行，下面几行是话
    for x in lines:
        s = x.strip()
        if not s or s in ("WEBVTT",):
            continue
        h = HEAD.match(s)
        if h:
            who = (h.group(1) or h.group(4) or "").strip()
            if _speaker_ok(who, counts):
                pending = {"t": secs(h.group(2) or h.group(3)), "who": norm_who(who), "text": ""}
                turns.append(pending)
                continue
        m = LINE.match(s)
        if m and _speaker_ok(m.group(3), counts):
            pending = None
            turns.append({"t": secs(m.group(1) or m.group(2)), "who": norm_who(m.group(3)), "text": m.group(4).strip()})
            continue
        tm = re.match(rf"^\s*[\[【(（]?({TS})[\]】)）]?\s+(.+)$", s)      # 只有时间没有名字
        if tm and not pending:
            turns.append({"t": secs(tm.group(1)), "who": "", "text": tm.group(2).strip()})
            continue
        if turns:
            turns[-1]["text"] = join_text(turns[-1]["text"], s)
        else:
            turns.append({"t": None, "who": "", "text": s})
    turns = [t for t in turns if t["text"].strip()]
    first = next((i for i, t in enumerate(turns) if t["who"]), 0)
    if first and sum(1 for t in turns if t["who"]) >= 2:      # 开头的标题、会议信息这些不是对话
        print("开头这几行不是对话，没放进稿子：" + " / ".join(t["text"][:30] for t in turns[:first]))
        turns = turns[first:]
    return turns


def _read(path: Path) -> str:
    data = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", "replace")


def _parse_subs(lines: list[str]) -> list[dict]:
    """字幕：一条一条读出来，有「名字：」的认名字，没有的按停顿合成段"""
    cues, cur = [], None
    for x in lines:
        s = x.strip()
        m = SRT_T.match(s)
        if m:
            end = re.search(r"-->\s*([\d:.,]+)", s)
            cur = {"t": secs(m.group(1)), "end": secs(end.group(1)) if end else None, "text": ""}
            cues.append(cur)
        elif cur is not None and s and not s.isdigit():
            s = re.sub(r"<v\s+([^>]+)>", r"\1：", s)
            s = re.sub(r"</?[^>]+>", "", s)
            cur["text"] = join_text(cur["text"], s)
    turns: list[dict] = []
    for c in cues:
        m = re.match(r"^([^\s:：，。？！]{1,10})[:：]\s*(.+)$", c["text"])
        who, text = (norm_who(m.group(1)), m.group(2)) if m else ("", c["text"])
        last = turns[-1] if turns else None
        gap = (c["t"] - last["end"]) if last and last.get("end") is not None and c["t"] is not None else 0
        if last and (who == last["who"] or (not who and not last["who"])) and gap < 2.0 and len(last["text"]) < 300:
            last["text"] = join_text(last["text"], text)
            last["end"] = c["end"]
        else:
            turns.append({"t": c["t"], "who": who, "text": text, "end": c["end"]})
    for t in turns:
        t.pop("end", None)
    return turns


def norm_who(w: str) -> str:
    w = re.sub(r"\s+", "", w.strip())
    return re.sub(r"^(说话人|发言人|讲话人|Speaker|S)(\d+)$", lambda m: f"说话人{m.group(2)}", w, flags=re.I)


def join_text(a: str, b: str) -> str:
    if not a:
        return b
    if re.search(r"[A-Za-z0-9,.!?]$", a) and re.match(r"^[A-Za-z0-9]", b):
        return a + " " + b
    return a + b


# ---------------------------------------------------------------- 整理

def merge_same(turns: list[dict]) -> list[dict]:
    out: list[dict] = []
    for t in turns:
        if out and t["who"] == out[-1]["who"]:
            out[-1]["text"] = join_text(out[-1]["text"], t["text"])
        else:
            out.append(dict(t))
    return out


def pairs(spec: str | None, what: str) -> list[tuple[str, str]]:
    out = []
    for part in re.split(r"[,，;；\n]", spec or ""):
        if not part.strip():
            continue
        if "=" not in part:
            raise hk.UserError(f"{what} 要写成「原来=改成」，多个用逗号隔开，如 说话人1=访谈者,说话人2=王医生")
        a, b = part.split("=", 1)
        if a.strip():
            out.append((a.strip(), b.strip()))
    return out


def rename(turns: list[dict], spec: str | None) -> list[dict]:
    m = {norm_who(a): b for a, b in pairs(spec, "--who")}
    if not m:
        return turns
    names = {t["who"] for t in turns}
    miss = [a for a in m if a not in names]
    if miss:
        raise hk.UserError(f"稿子里没有说话人「{'、'.join(miss)}」；现在的说话人：{'、'.join(sorted(n or '（没写名字）' for n in names))}")
    for t in turns:
        t["who"] = m.get(t["who"], t["who"])
    return turns


def clean(text: str) -> str:
    """去口头语：单独的嗯啊呃、重复的「就是就是」「我我我」；意思不改"""
    t = text
    for _ in range(2):
        t = FILLER.sub(lambda m: m.group(1), t)
        t = REPEAT.sub(r"\1", t)
    t = re.sub(r"([，、])[，、]+", r"\1", t)
    t = re.sub(r"[，、]([。？！])", r"\1", t)
    t = re.sub(r"^[，、。\s]+", "", t)
    return t.strip()


def hide(turns: list[dict], spec: str | None, mask: bool) -> Counter:
    rep = sorted(pairs(spec, "--hide"), key=lambda x: -len(x[0]))
    got = Counter()

    def sub(s: str) -> str:
        for a, b in rep:
            n = s.count(a)
            if n:
                got[f"{a} → {b}"] += n
                s = s.replace(a, b)
        if mask:
            for rx, lab in ((IDNO, "[身份证号]"), (PHONE, "[手机号]"), (EMAIL, "[邮箱]")):
                s, n = rx.subn(lab, s)
                if n:
                    got[lab] += n
        return s

    for t in turns:
        t["text"] = sub(t["text"])
        t["who"] = sub(t["who"])
    return got


def privacy(turns: list[dict]) -> list[str]:
    """可能要匿名的：手机号、身份证号、邮箱、「我叫某某」、「王阿姨」这类"""
    out, seen = [], set()
    for i, t in enumerate(turns, 1):
        for rx, lab in ((PHONE, "手机号"), (IDNO, "身份证号"), (EMAIL, "邮箱"), (WHO_NAME, "姓名"), (TITLE_NAME, "称呼")):
            for m in rx.finditer(t["text"]):
                v = m.group(1) if rx in (WHO_NAME,) else m.group(0)
                if (lab, v) in seen:
                    continue
                seen.add((lab, v))
                out.append(f"第{i}段{(' ' + hms(t['t'])) if t['t'] is not None else ''} {lab}：{v}")
        if t["who"] and not ROLE_WORDS.match(t["who"]) and ("说话人名字", t["who"]) not in seen \
                and re.fullmatch(rf"[{''.join(SURNAME)}][一-鿿]{{1,2}}", t["who"]):
            seen.add(("说话人名字", t["who"]))
            out.append(f"说话人名字：{t['who']}")
    return out


def guess_asker(turns: list[dict]) -> str | None:
    """谁是提问的人：名字像访谈者的；不然看谁的话问号多、句子短"""
    names = [w for w in dict.fromkeys(t["who"] for t in turns) if w]
    for w in names:
        if ASKER.match(w):
            return w
    if len(names) < 2:
        return None

    def score(w):
        ts = [t["text"] for t in turns if t["who"] == w]
        q = sum(1 for x in ts if re.search(r"[？?]|吗|呢$|什么|怎么|如何|为什么|哪", x))
        avg = sum(len(x) for x in ts) / max(1, len(ts))
        return q / max(1, len(ts)) - avg / 400
    return max(names, key=score)


def stats(turns: list[dict]) -> dict:
    chars = Counter()
    n = Counter()
    for t in turns:
        k = t["who"] or "（没写名字）"
        chars[k] += len(re.sub(r"\s", "", t["text"]))
        n[k] += 1
    times = [t["t"] for t in turns if t["t"] is not None]
    return {"chars": chars, "turns": n, "total": sum(chars.values()), "dur": max(times) if times else None}


def real_dur(a, st: dict) -> None:
    if getattr(a, "_dur", None):
        st["dur"] = a._dur


# ---------------------------------------------------------------- 输出

def write_txt(turns: list[dict], out: Path, with_time: bool) -> Path:
    lines = []
    for t in turns:
        ts = f"[{hms(t['t'])}] " if with_time and t["t"] is not None else ""
        lines.append(f"{ts}{t['who']}：{t['text']}" if t["who"] else f"{ts}{t['text']}")
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return out


def _font(run, name="宋体", size=12, bold=False, color=None):
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    run.font.name = name
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def write_docx(turns: list[dict], out: Path, a, st: dict, asker: str | None) -> Path:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt

    qa = a.style == "问答"
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.5)
    sec.top_margin = sec.bottom_margin = Cm(2.5)
    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(12)
    if not qa and not a.no_lines:          # Word 自带行号，论文引用「第几行」用
        ln = OxmlElement("w:lnNumType")
        ln.set(qn("w:countBy"), "1")
        ln.set(qn("w:restart"), "continuous")
        ln.set(qn("w:distance"), "300")
        sec._sectPr.append(ln)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _font(p.add_run(a.title or (out.stem.rsplit("_", 1)[0] + ("" if qa else " 访谈逐字稿"))), "黑体", 16, True)
    _no_ln(p)
    info = [("访谈主题", a.topic), ("访谈日期", a.date), ("访谈地点", a.place),
            ("访谈者", asker if asker and not qa else ""),
            ("受访者", "、".join(w for w in st["chars"] if w != asker and w != "（没写名字）") if not qa else ""),
            ("录音时长（约）", hms(st["dur"]) if st["dur"] else ""), ("字数", f"{st['total']} 字")]
    info = [(k, v) for k, v in info if v]
    if info and not qa:
        tb = doc.add_table(rows=len(info), cols=2)
        tb.style = "Table Grid"
        tb.alignment = WD_TABLE_ALIGNMENT.CENTER
        for r, (k, v) in enumerate(info):
            for c, txt in enumerate((k, v)):
                cell = tb.cell(r, c)
                cell.width = Cm(3) if c == 0 else Cm(13)
                pp = cell.paragraphs[0]
                _font(pp.add_run(txt), "宋体", 10.5, c == 0)
                _no_ln(pp)
        note = doc.add_paragraph()
        _font(note.add_run("说明：[听不清] 为录音听不清处；时间为录音中的大约位置。"
                           + ("已去除口头语。" if a.clean else "逐字照录，保留口头语。")), "宋体", 9, color="666666")
        _no_ln(note)
    elif qa and a.topic:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _font(p.add_run(a.topic), "宋体", 12, color="444444")

    for t in turns:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = 1.5
        pf.space_after = Pt(6)
        if qa:
            is_q = asker is not None and t["who"] == asker
            many = len([w for w in st["chars"] if w != asker]) > 1
            lab = "问" if is_q else ("答" if not many or not t["who"] else f"{t['who']}")
            _font(p.add_run(f"{lab}："), "黑体" if is_q else "宋体", 12, True)
            _font(p.add_run(t["text"]), "楷体" if is_q else "宋体", 12, is_q)
        else:
            if t["t"] is not None and not a.no_time:
                _font(p.add_run(f"[{hms(t['t'])}] "), "Arial", 9, color="888888")
            if t["who"]:
                _font(p.add_run(f"{t['who']}："), "黑体", 12, True)
            for k, piece in enumerate(UNCLEAR.split(t["text"])):
                if k:
                    _font(p.add_run("[听不清]"), "宋体", 12, color="C00000")
                if piece:
                    _font(p.add_run(piece), "宋体", 12)
    doc.save(str(out))
    return out


def _no_ln(p):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    s = OxmlElement("w:suppressLineNumbers")
    p._p.get_or_add_pPr().append(s)


def write_xlsx(turns: list[dict], out: Path, st: dict, asker: str | None, flags: list[str]) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "逐字稿"
    ws.append(["编号", "时间", "说话人", "内容", "字数", "编码", "备注"])
    for i, t in enumerate(turns, 1):
        note = "有听不清处" if UNCLEAR.search(t["text"]) else ""
        ws.append([i, hms(t["t"]), t["who"], t["text"], len(re.sub(r"\s", "", t["text"])), "", note])
        if note:
            ws.cell(row=i + 1, column=7).fill = PatternFill("solid", fgColor="FFF2A8")
        if asker and t["who"] == asker:
            ws.cell(row=i + 1, column=3).font = Font(color="1F4E79", bold=True)
    for c, w in zip("ABCDEFG", (6, 10, 10, 80, 7, 18, 16)):
        ws.column_dimensions[c].width = w
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="E8EEF7")
    ws.freeze_panes = "A2"
    s2 = wb.create_sheet("统计")
    s2.append(["说话人", "段数", "字数", "占比"])
    for w, c in st["chars"].most_common():
        s2.append([w, st["turns"][w], c, round(c / max(1, st["total"]), 3)])
        s2.cell(row=s2.max_row, column=4).number_format = "0.0%"
    s2.append([])
    s2.append(["总字数", "", st["total"]])
    if st["dur"]:
        s2.append(["录音时长（约）", "", hms(st["dur"])])
    for c, w in zip("ABCD", (16, 8, 10, 8)):
        s2.column_dimensions[c].width = w
    if flags:
        s3 = wb.create_sheet("隐私检查")
        s3.append(["可能要匿名的（用 --hide 替换，见 SKILL.md）"])
        for f in flags:
            s3.append([f])
        s3.column_dimensions["A"].width = 60
    wb.save(str(out))
    return out


def produce(turns: list[dict], a, stem: str) -> int:
    turns = merge_same(rename(turns, a.who))
    if a.clean or (a.style == "问答" and not a.verbatim):
        a.clean = True
        for t in turns:
            t["text"] = clean(t["text"])
        turns = [t for t in turns if t["text"]]
    got = hide(turns, a.hide, bool(a.hide) or a.mask)
    turns = merge_same(turns)
    if not turns:
        raise hk.UserError("稿子里没读出内容")
    asker = a.asker or guess_asker(turns)
    if a.asker and a.asker not in {t["who"] for t in turns}:
        raise hk.UserError(f"没有说话人「{a.asker}」")
    st = stats(turns)
    real_dur(a, st)
    flags = privacy(turns)
    root = Path(a.out or OUT).expanduser()
    root.mkdir(parents=True, exist_ok=True)
    kind = "采访稿" if a.style == "问答" else "逐字稿"
    docx = write_docx(turns, hk.new_path(root / f"{stem}_{kind}.docx"), a, st, asker)
    xlsx = write_xlsx(turns, hk.new_path(root / f"{stem}_逐字稿.xlsx"), st, asker, flags)
    txt = write_txt(turns, hk.new_path(root / f"{stem}_整理.txt"), True)
    print(f"Word（{kind}{'，带行号' if kind == '逐字稿' and not a.no_lines else ''}）：{docx}")
    print(f"Excel（一段一行，留了「编码」列）：{xlsx}")
    print(f"文字稿（可以直接改，改完 tidy 重出）：{txt}")
    report(turns, st, asker, flags, got)
    return 0


def report(turns, st, asker, flags, got=None):
    print(f"\n{len(turns)} 段，{st['total']} 字" + (f"，录音约 {hms(st['dur'])}" if st["dur"] else ""))
    for w, c in st["chars"].most_common():
        print(f"  {w}{'（提问）' if w == asker else ''}：{st['turns'][w]} 段，{c} 字，占 {c / max(1, st['total']):.0%}")
    if asker and st["total"] and st["chars"][asker] / st["total"] > 0.4 and len(st["chars"]) >= 2:
        print(f"  提问的人说的话占了 {st['chars'][asker] / st['total']:.0%}，偏多（访谈一般受访者说得多）；"
              "如果认错了提问的人，加 --asker 名字")
    unclear = [f"第{i}段 {hms(t['t'])}".strip() for i, t in enumerate(turns, 1) if UNCLEAR.search(t["text"])]
    if unclear:
        print(f"听不清的 {len(unclear)} 处（对照录音补上）：" + "、".join(unclear[:15]) + ("……" if len(unclear) > 15 else ""))
    noname = sum(1 for t in turns if not t["who"])
    if noname:
        print(f"有 {noname} 段没有说话人名字（原稿没写）")
    if got:
        print("已替换：" + "；".join(f"{k} {v} 处" for k, v in got.items()))
    if flags:
        print(f"可能要匿名的 {len(flags)} 处（Excel「隐私检查」表里也有）：")
        for f in flags[:12]:
            print("  " + f)
        if len(flags) > 12:
            print(f"  ……还有 {len(flags) - 12} 处")


# ---------------------------------------------------------------- 录音转写（要 Key）

def probe_pcm(src: Path) -> bytes:
    r = subprocess.run([pay.ffmpeg(), "-hide_banner", "-loglevel", "error", "-i", str(src), "-vn", "-f", "s16le",
                        "-ac", "1", "-ar", str(RATE), "-"], capture_output=True)
    if r.returncode or not r.stdout:
        raise hk.UserError(f"读不了 {src.name}：{r.stderr.decode('utf-8', 'replace')[-160:]}")
    return r.stdout


def silences(pcm: bytes) -> list[tuple[float, float]]:
    r = subprocess.run([pay.ffmpeg(), "-hide_banner", "-f", "s16le", "-ar", str(RATE), "-ac", "1", "-i", "-",
                        "-af", "silencedetect=noise=-35dB:d=0.4", "-f", "null", "-"], input=pcm, capture_output=True)
    log = r.stderr.decode("utf-8", "replace")
    st = [float(x) for x in re.findall(r"silence_start: (-?[\d.]+)", log)]
    en = [float(x) for x in re.findall(r"silence_end: ([\d.]+)", log)]
    total = len(pcm) / 2 / RATE
    return [(max(0.0, s), en[i] if i < len(en) else total) for i, s in enumerate(st)]


def plan(pcm: bytes) -> list[tuple[float, float, float]]:
    """切成约 2.5 分钟一段，切在停顿中间；返回 (起, 止, 这段里有声音的秒数)"""
    total = len(pcm) / 2 / RATE
    sil = silences(pcm)
    cuts, pos = [], 0.0
    while total - pos > SEG_MAX:
        cand = [(s + e) / 2 for s, e in sil if pos + 90 <= (s + e) / 2 <= pos + SEG_MAX]
        if cand:     # 越靠近 2.5 分钟、停得越久越好
            best = min(cand, key=lambda c: abs(c - pos - SEG) - 20 * min(2.0, next(e - s for s, e in sil if (s + e) / 2 == c)))
        else:
            best = pos + SEG
        cuts.append(best)
        pos = best
    edges = [0.0] + cuts + [total]
    out = []
    for a, b in zip(edges, edges[1:]):
        quiet = sum(max(0.0, min(e, b) - max(s, a)) for s, e in sil)
        out.append((a, b, max(0.0, b - a - quiet)))
    return out


def mp3_of(pcm: bytes, a: float, b: float) -> bytes:
    i, j = int(a * RATE) * 2, int(b * RATE) * 2
    r = subprocess.run([pay.ffmpeg(), "-hide_banner", "-loglevel", "error", "-f", "s16le", "-ar", str(RATE), "-ac", "1",
                        "-i", "-", "-c:a", "libmp3lame", "-b:a", "48k", "-f", "mp3", "-"], input=pcm[i:j], capture_output=True)
    if r.returncode or not r.stdout:
        raise hk.UserError("切音频失败：" + r.stderr.decode("utf-8", "replace")[-160:])
    return r.stdout


def prompt(a, dur: float) -> str:
    people = a.people or 2
    tell = ("录音里有 2 个人：一个提问的（标「访谈者」），一个回答的（标「受访者」）。" if people <= 2 else
            f"录音里大约有 {people} 个人：提问的标「访谈者」，回答的按声音标「受访者1」「受访者2」……同一个声音始终用同一个标签。")
    extra = []
    if a.lang:
        extra.append(f"录音语言：{a.lang}，照原话写，不要翻译。")
    if a.terms:
        extra.append(f"录音里可能出现这些人名、地名、专有名词，听到了按这个写：{a.terms}")
    return f"""这是一段采访 / 访谈录音（约 {int(dur)} 秒，是整段录音中间切出来的一段，开头结尾可能话没说完）。请逐字转写，按说话人分段。
{tell}访谈者一般是问问题、引导话题的人。
只输出 JSON：{{"turns":[{{"s":"访谈者","t":3.2,"text":"这一段说的话"}}]}}
- s 是说话人标签；t 是这段话在本段录音里开始的秒数（数字）。换人说话就新起一段。
- 逐字照录：嗯、啊、就是、那个这些口头语和重复都保留，说错又改口的也照写；加上中文标点。
- 听不清的地方写 [听不清]，不要猜；没有人说话的地方不要编内容。
- 数字、年份照说的写（说「一千三百多户」就写一千三百多户）。
- 不要总结、不要改写、不要翻译、不要加说明。
{chr(10).join(extra)}""".strip()


def cache_path(root: Path, mp3: bytes, a) -> Path:
    import hashlib
    h = hashlib.sha1(mp3 + "|".join([MODEL, PROMPT_V, str(a.people or 2), a.lang or "", a.terms or ""]).encode()).hexdigest()[:20]
    d = root / ".转写缓存"
    d.mkdir(parents=True, exist_ok=True)
    return d / f"{h}.json"


def looks_bad(turns: list[dict], voiced: float) -> str:
    text = "".join(t["text"] for t in turns)
    n = len(re.sub(r"[\s，。？！、；：,.?!…“”\"'\[\]]|听不清", "", text))
    if voiced > 15 and n < voiced * 1.2:
        return f"有声音约 {int(voiced)} 秒，只转出 {n} 字，可能漏了"
    sents = [x for x in re.split(r"[。？！?!]", text) if len(x) >= 6]
    top = Counter(sents).most_common(1)
    if top and top[0][1] >= 4:
        return f"同一句话重复了 {top[0][1]} 次，像是模型卡住了"
    return ""


def transcribe(key: str, mp3: bytes, a, dur: float, voiced: float, cache: Path) -> tuple[list[dict], str, bool]:
    if cache.exists():
        d = json.loads(cache.read_text(encoding="utf-8"))
        return d["turns"], d.get("warn", ""), True
    part = {"type": "input_audio", "input_audio": {"data": "data:;base64," + base64.b64encode(mp3).decode(), "format": "mp3"}}
    warn = ""
    for attempt in range(2):
        txt, fr = pay.chat(MODEL, [part, {"type": "text", "text": prompt(a, dur)}], key,
                           max_tokens=8000, temperature=0 if attempt == 0 else 0.3, timeout=240)
        try:
            j = pay.json_from(txt)
            turns = [{"t": float(x.get("t") or 0), "who": str(x.get("s") or "").strip(), "text": str(x.get("text") or "").strip()}
                     for x in (j.get("turns") if isinstance(j, dict) else j) or [] if isinstance(x, dict)]
        except Exception:  # noqa: BLE001
            turns = [{"t": 0.0, "who": "", "text": t} for t in txt.strip().split("\n") if t.strip()] if txt.strip() else []
        warn = looks_bad(turns, voiced) or ("输出太长被截断了" if fr == "length" else "")
        if not warn:
            break
    cache.write_text(json.dumps({"turns": turns, "warn": warn}, ensure_ascii=False), encoding="utf-8")
    return turns, warn, False


def fix_times(turns: list[dict], a: float, b: float) -> None:
    """模型给的秒数不可靠的（倒退、超出这一段）按字数比例补"""
    dur = b - a
    total = sum(len(t["text"]) for t in turns) or 1
    acc, last = 0, -1.0
    for t in turns:
        guess = dur * acc / total
        v = t.get("t")
        if not isinstance(v, (int, float)) or v < last or v > dur:
            v = max(guess, last if last >= 0 else 0)
        t["t"] = a + v
        last = v
        acc += len(t["text"])


def cmd_listen(a):
    files = []
    for x in a.audio:
        p = Path(x).expanduser()
        if p.is_dir():
            files += sorted(f for f in p.iterdir() if f.suffix.lower() in AUDIO_EXT)
        else:
            files.append(hk.need_file(x, *AUDIO_EXT))
    if not files:
        raise hk.UserError("没找到录音（mp3、m4a、wav、amr、mp4 这些都行）")
    jobs = []
    for f in files:
        pcm = probe_pcm(f)
        segs = plan(pcm)
        jobs.append((f, pcm, segs))
    root = Path(a.out or OUT).expanduser()
    mins = sum(len(p) / 2 / RATE for _, p, _ in jobs) / 60
    todo, done = 0, 0
    for f, pcm, segs in jobs:
        for s, e, v in segs:
            if cache_path(root, mp3_of(pcm, s, e), a).exists():
                done += 1
            else:
                todo += 1
    nseg = todo + done
    left = mins * todo / max(1, nseg)
    for f, pcm, segs in jobs:
        print(f"{f.name}：约 {hms(len(pcm) / 2 / RATE)}，切成 {len(segs)} 段")
    if done:
        print(f"其中 {done} 段以前转过，不再收钱")
    cost = max(0.01, left * UNIT) if todo else 0
    if todo and not pay.quote(f"转写录音约 {left:.0f} 分钟（{todo} 段）", cost,
                              f"录音切成每段 2～3 分钟的 mp3，发给 Hopkit 的 {MODEL}", a.yes,
                              note="听不全、重复的段会自动再转一次，一般不多收；同一段录音再做不再收钱"):
        return 0
    key, before = pay.begin(cost) if todo else (pay.get_key(), None)
    for f, pcm, segs in jobs:
        results: list = [None] * len(segs)

        def one(i):
            s, e, v = segs[i]
            mp3 = mp3_of(pcm, s, e)
            return transcribe(key, mp3, a, e - s, v, cache_path(root, mp3, a))

        with ThreadPoolExecutor(4) as ex:
            futs = {i: ex.submit(one, i) for i in range(len(segs))}
            for i, fu in futs.items():
                try:
                    results[i] = fu.result()
                except (hk.UserError, pay.Unsure) as e:
                    results[i] = ([], f"没转出来：{e}", False)
        turns, warns = [], []
        for (s, e, _), (ts, warn, _) in zip(segs, results):
            ts = [dict(t) for t in ts]
            fix_times(ts, s, e)
            if warn:
                warns.append(f"{hms(s)}–{hms(e)}：{warn}")
                ts.append({"t": e, "who": "", "text": f"[这一段 {hms(s)}–{hms(e)} {warn}，请对照录音听]"})
            turns += ts
        for t in turns:
            t["who"] = norm_who(t["who"])
        raw = write_txt(merge_same(turns), hk.new_path(root / f"{f.stem}_原始.txt"), True)
        print(f"\n== {f.name}")
        print(f"原始转写：{raw}")
        if warns:
            print("要对照录音听的段：")
            for w in warns:
                print("  " + w)
        a._dur = len(pcm) / 2 / RATE
        produce(turns, a, f.stem)
    if todo:
        pay.finish(key, before)
    print("\n转写是模型听出来的：人名、数字、专有名词和标了 [听不清] 的地方请对照录音核对；"
          "说话人标错的，改文字稿或用 --who 换名字后 tidy 重出（不收钱）。")
    return 0


# ---------------------------------------------------------------- 本机命令

def need_text(x: str) -> Path:
    return hk.need_file(x, *TEXT_EXT)


def cmd_tidy(a):
    f = need_text(a.file)
    turns = parse(f)
    if not turns:
        raise hk.UserError("没读出内容；稿子是「说话人：内容」一行一段，或飞书、讯飞、听悟导出的 txt / docx、srt 字幕")
    print(f"{f.name}：读出 {len(turns)} 段，说话人：{'、'.join(dict.fromkeys(t['who'] or '（没写名字）' for t in turns))}")
    stem = re.sub(r"_(原始|整理|逐字稿|采访稿)(_\d+)?$", "", f.stem)
    return produce(turns, a, stem)


def cmd_check(a):
    f = need_text(a.file)
    turns = merge_same(rename(parse(f), a.who))
    if not turns:
        raise hk.UserError("没读出内容")
    st = stats(turns)
    names = list(st["chars"])
    print(f"{f.name}：读出 {len(turns)} 段，说话人：{'、'.join(names)}")
    report(turns, st, a.asker or guess_asker(turns), privacy(turns))
    fill = sum(len(FILLER.findall(t["text"])) + len(REPEAT.findall(t["text"])) for t in turns)
    if fill:
        print(f"口头语、重复约 {fill} 处（要去掉加 --clean；论文逐字稿一般保留）")
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for mod, why in (("docx", "出 Word"), ("openpyxl", "出 Excel")):
        try:
            __import__(mod)
            print(f"  {mod}：有（{why}）")
        except ImportError:
            print(f"  {mod}：没有（{why}用不了）")
    try:
        print(f"  音频工具：有（{Path(pay.ffmpeg()).name}）")
    except hk.UserError as e:
        print(f"  音频工具：{e}")
    print("Key：" + ("已配置" if pay.get_key() else "还没配（只有录音转写这一步要）"))
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="iv.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def shape(c):
        c.add_argument("--who", help="改说话人名字：说话人1=访谈者,说话人2=王医生")
        c.add_argument("--asker", help="提问的人是谁（默认自动认）")
        c.add_argument("--style", choices=["逐字稿", "问答"], default="逐字稿",
                       help="逐字稿：带时间、行号，论文附录用；问答：问/答体采访稿，默认去口头语")
        c.add_argument("--clean", action="store_true", help="去掉嗯啊呃、重复的「就是就是」")
        c.add_argument("--verbatim", action="store_true", help="问答体也保留口头语")
        c.add_argument("--hide", help="匿名化：王建国=受访者A,李阿姨=L阿姨（同时把手机号、身份证号、邮箱换掉）")
        c.add_argument("--mask", action="store_true", help="只把手机号、身份证号、邮箱换掉")
        c.add_argument("--title")
        c.add_argument("--topic", help="访谈主题")
        c.add_argument("--date", help="访谈日期")
        c.add_argument("--place", help="访谈地点")
        c.add_argument("--no-time", action="store_true", help="Word 里不写时间")
        c.add_argument("--no-lines", action="store_true", help="Word 不加行号")
        c.add_argument("--out", help=f"放在哪个文件夹（默认「{OUT}」）")

    c = s.add_parser("tidy", help="整理已有的转写稿：Word 逐字稿 / 问答体、Excel")
    c.add_argument("file")
    shape(c)
    c = s.add_parser("check", help="只看不出文件：说话人、字数占比、听不清、要匿名的")
    c.add_argument("file")
    c.add_argument("--who")
    c.add_argument("--asker")
    c = s.add_parser("listen", help="录音转逐字稿（要 Key）")
    c.add_argument("audio", nargs="+")
    c.add_argument("--people", type=int, help="录音里几个人（默认 2）")
    c.add_argument("--lang", help="不是普通话的写上，如 粤语、四川话、英文")
    c.add_argument("--terms", help="会出现的人名、专有名词，逗号隔开")
    c.add_argument("--yes", action="store_true")
    shape(c)
    return hk.run(p, {"tidy": cmd_tidy, "check": cmd_check, "listen": cmd_listen}, argv)


if __name__ == "__main__":
    sys.exit(main())
