"""定制歌曲·生日歌：按场合出问卷（称呼、三件具体的事、口头禅、心里话、想要的感觉和曲风），把答案排成歌词骨架
（每段每句写什么、几个字、副歌押哪个辙、同韵字），给做歌用的风格提示词；检查歌词：没填的【】、称呼和那几件事写进去没有、
空词太多、每段押韵、长句、副歌、忌讳词、手机号门牌号、点名歌手；出能打印送人的歌词卡 Word，和做歌用的纯歌词。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from datetime import date
from pathlib import Path

import hk_route as hk
from cs_data import (COPY_HINT, EMPTY, GENRE_ALIAS, GENRES, KIND_ALIAS, KINDS, MOODS, QUESTIONS, SINGERS, SLOT_HINT,
                     SLOT_PLAN, STOP2)

TEXT_EXT = (".md", ".txt", ".docx")
ZHE = {"发花": "a ia ua", "梭坡": "o e uo", "乜斜": "ie ve", "一七": "i v er", "姑苏": "u", "怀来": "ai uai",
       "灰堆": "ei uei", "遥条": "ao iao", "油求": "ou iou", "言前": "an ian uan van", "人辰": "en in uen vn",
       "江阳": "ang iang uang", "中东": "eng ing ong iong ueng"}
OF = {f: z for z, fs in ZHE.items() for f in fs.split()}
CHARS = {"发花": "家话下画花她妈大啦呀沙涯他", "梭坡": "歌河多我过火说错朵果窝着和坐", "乜斜": "夜月雪写叶街谢姐些蝶别学",
         "一七": "你里气起米意雨去地洗齐衣喜期", "姑苏": "路书树湖哭出读住舞福哭步护幕", "怀来": "来爱海开外快在白才带怀待",
         "灰堆": "飞回美岁归杯水谁对嘴追泪最陪", "遥条": "笑桥好跑高早少找要老抱到聊绕", "油求": "手走游秋头楼友口久后就留",
         "言前": "天年边见山安看圆暖眼变线伴甜", "人辰": "心人春们真云门问亲今林新深等", "江阳": "光阳长上房江香亮床窗望方忘想",
         "中东": "风中空星声行红冬东灯听重轻梦"}
TAG = {"主歌1": "Verse 1", "主歌2": "Verse 2", "第一段": "Verse 1", "第二段": "Verse 2", "预副歌": "Pre-Chorus", "副歌": "Chorus",
       "桥段": "Bridge", "尾声": "Outro"}
TAG_CN = {"verse": "主歌", "pre-chorus": "预副歌", "prechorus": "预副歌", "chorus": "副歌", "hook": "副歌", "bridge": "桥段",
          "outro": "尾声", "intro": "前奏", "interlude": "间奏"}
SEC_NAMES = r"(?:主歌|副歌|预副歌|导歌|桥段|尾声|前奏|间奏|第.段|Verse|Chorus|Pre-Chorus|Hook|Bridge|Outro|Intro)"
HEAD_RE = re.compile(r"^\s*#{1,4}\s*(" + SEC_NAMES + r"[^\n#]{0,6}?)\s*$", re.I)
TAG_RE = re.compile(r"^\s*[\[［]([^\]］]{1,30})[\]］]\s*$|^\s*【((?:主歌|副歌|预副歌|导歌|桥段|尾声|前奏|间奏|第.段|Verse|Chorus|Hook|Bridge|Outro|Intro)[^】：:]{0,6})】\s*$|^\s*[—–-]+\s*((?:主歌|副歌|预副歌|桥段|尾声|前奏|间奏)\d?)\s*[—–-]+\s*$", re.I)


def out_file(o, default):
    """--out：没写用默认名；写的是文件夹就放进去；没写后缀补上默认的后缀；文件夹不在就建；已有的文件不覆盖"""
    default = Path(default)
    if not o:
        return hk.new_path(default)
    p = Path(o).expanduser()
    if p.is_dir() or str(o).endswith(("/", "\\")):
        p = p / default.name
    elif not p.suffix:
        p = p.with_name(p.name + default.suffix)
    p.parent.mkdir(parents=True, exist_ok=True)
    return hk.new_path(p)


def han(s):
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"[A-Za-z]+", s))


def zhe_of(ch):
    from pypinyin import Style, pinyin
    f = pinyin(ch, style=Style.FINALS, strict=True, errors="ignore")
    return OF.get(f[-1][0]) if f and f[-1] else None


def last_han(line):
    m = re.findall(r"[一-鿿]", line)
    return m[-1] if m else None


def pick(s, table, alias, what):
    s = (s or "").strip()
    if not s:
        return None
    if s in table:
        return s
    for k, v in alias.items():
        if k.lower() in s.lower():
            return v
    for k in table:
        if k in s or s in k:
            return k
    raise hk.UserError(f"{what}写：{'、'.join(table)}")


def kind_of(s):
    return pick(s, KINDS, KIND_ALIAS, "--kind ")


def genre_of(s):
    s = (s or "").strip()
    for k in GENRES:
        if k in s:
            return k
    for k, v in GENRE_ALIAS.items():
        if k.lower() in s.lower():
            return v
    return None


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:16] or "定制歌曲"


# ---------- 问卷 ----------

def ask_md(kind, to):
    k = KINDS[kind]
    qs = list(QUESTIONS) + [(key, key, q) for key, q in k["extra"]]
    out = [f"# 定制歌曲问卷：{kind}" + (f" · 写给{to}" if to else ""), "",
           "> 每题在「答：」后面写，想不起来的空着。写真实、具体的事（哪年哪天、在哪儿、说了什么），越具体越像写给 TA 的。",
           f"> 场合：{kind}（常写给：{k['who']}）。{k['tip']}。", ""]
    for i, (key, title, q) in enumerate(qs, 1):
        pre = to if key == "称呼" and to else ""
        out += [f"## {i}. {title}", "", q, "", f"答：{pre}", ""]
    return "\n".join(out)


def parse_ask(text):
    titles = {t: key for key, t, _ in QUESTIONS}
    ans = {}
    for m in re.finditer(r"^##\s*\d+\.\s*(.+?)\s*\n(.*?)(?=^##\s|\Z)", text, re.M | re.S):
        t, body = m.group(1).strip(), m.group(2)
        a = re.search(r"答[:：](.*)", body, re.S)
        v = (a.group(1) if a else "").strip()
        v = "\n".join(x.strip() for x in v.split("\n") if x.strip())
        ans[titles.get(t, t)] = v
    k = re.search(r"^#\s*定制歌曲问卷[:：]\s*([^\s·]+)(?:\s*·\s*写给(.+))?$", text, re.M)
    return ans, (k.group(1).strip() if k else None), (k.group(2).strip() if k and k.group(2) else None)


def name_of(s):
    s = (s or "").strip()
    if not s:
        return None
    first = re.split(r"[，,。；;、/\s（(]", s)[0]
    m = re.findall(r"(?:叫|喊)(?:她|他|TA|ta)?[「“\"]?([^，,。；;、\s「」“”\"]{1,6})", first)
    return (m[-1] if m else first[:6]) or None


def memories(s):
    parts = [re.sub(r"^\s*(?:\d+|[一二三四五六七八九十])[.、．)）]\s*|^\s*[-*]\s*", "", x).strip()
             for x in re.split(r"\n|[；;]|(?<=。)", s or "")]
    return [p for p in parts if han(p) >= 3][:5]


def short(s, n=30):
    s = re.sub(r"\s+", " ", s or "").strip()
    return s if len(s) <= n else s[:n] + "…"


def style_text(kind=None, mood=None, genre=None, voice=None, speed=None, extra=None):
    k = KINDS.get(kind or "", {})
    mood = mood or k.get("mood") or "温暖"
    genre = genre or k.get("genre") or "流行"
    parts, pace = [], None
    for m in re.split(r"[，,、/\s]+", mood):
        key = next((x for x in MOODS if x in m), None)
        if key:
            parts.append(MOODS[key][0])
            pace = pace or MOODS[key][1]
        elif m and not re.search(r"有点|一点|就行|都行|随便", m):
            parts.append(m)
    parts.append(GENRES[genre]["style"] if genre in GENRES else genre)
    if voice:
        parts.append(voice if "声" in voice or "唱" in voice else voice + "声")
    parts.append({"快": "快速", "慢": "慢速", "中": "中速"}.get(speed, speed) if speed else pace or "中速")
    if kind:
        parts.append({"生日": "生日祝福", "婚礼": "婚礼", "宝宝": "摇篮曲", "毕业": "毕业季", "班歌队歌": "合唱 齐唱"}.get(kind, ""))
    if extra:
        parts.append(extra)
    words = []
    for w in " ".join(parts).split():
        if w not in words:
            words.append(w)
    return " ".join(words)[:180]


def copy_hits(s):
    hits = [x for x in SINGERS if x.lower() in (s or "").lower()]
    hits += [m.group(0) for m in re.finditer(COPY_HINT, s or "")]
    return list(dict.fromkeys(hits))


# ---------- 骨架 ----------

def guess_zhe(*words):
    for w in words:
        ch = last_han(w or "")
        z = zhe_of(ch) if ch else None
        if z:
            return z, ch
    return "江阳", None


def skeleton_md(ans, kind, genre, zhe, title, to):
    k = KINDS[kind]
    g = GENRES[genre]
    name = to or name_of(ans.get("称呼"))
    mem = memories(ans.get("事情"))
    fill = {"称呼": name or "TA 的名字或小名", "样子": short(ans.get("样子")) or "一想到 TA 脑子里的那个画面",
            "口头禅": short(ans.get("口头禅")) or "TA 常说的一句话、一个小习惯",
            "心里话": short(ans.get("心里话")) or "一直想说没说出口的那句话", "愿望": k["wish"], "歌名": title}
    for i in range(3):
        fill[f"事情{i + 1}"] = short(mem[i]) if i < len(mem) else "一件你们之间的真事（什么时候、在哪儿、做了什么）"
    if not zhe:
        zhe, ch = guess_zhe(name or "", k["wish"])
        why = f"按「{ch}」字猜的" if ch else "随便挑的"
    else:
        why = "你指定的"
    lo, hi = g["lo"], g["hi"]
    n_words = f"{lo} 字" if lo == hi else f"{lo}～{hi} 字"
    style = style_text(kind, ans.get("感觉") or None, genre, voice_of(ans.get("曲风")), speed_of(ans.get("曲风")))
    lacks = [t for key, t, _ in QUESTIONS if key in ("称呼", "事情", "口头禅", "心里话") and not ans.get(key)
             and not (key == "称呼" and to)]
    out = [f"# {title}", "", f"> {kind} · 写给{name or ' TA'} · {genre}，每句 {n_words} · 副歌押「{zhe}」辙（{why}）", "",
           "## 写之前", "", f"- 风格提示词（做歌时用）：{style}"]
    if not ans:
        out.append("- 没有问卷：先跑 ask 出问卷，把称呼、三件真事、口头禅、心里话问清楚，骨架会把答案填到每一句的提示里")
    elif lacks:
        out.append(f"- 问卷还空着：{'、'.join(lacks)}；能补就补，歌才像写给 TA 的")
    if 0 < len(mem) < 3:
        out.append(f"- 具体的事只有 {len(mem)} 件，主歌最好有三件真事撑着")
    if ans.get("不能写"):
        out.append(f"- 不能写：{short(ans['不能写'], 40)}")
    out += [f"- {k['tip']}", "- 一句一行，写大白话；多写只有你们知道的细节，少用「梦想」「远方」这种谁都能用的词", "", "## 歌词", ""]
    seen = set()
    for sec, n in g["order"]:
        out.append(f"[{TAG[sec]}]")
        if sec == "副歌" and sec in seen:
            out += ["【照抄上面的副歌；最后一遍可以把最后一句改一改】", ""]
            continue
        seen.add(sec)
        plan = SLOT_PLAN.get(sec, ["称呼"] * n)
        plan = (plan * ((n + len(plan) - 1) // len(plan)))[:n] if len(plan) < n else plan[:n]
        for i, slot in enumerate(plan, 1):
            hint = SLOT_HINT[slot].format(**fill)
            rhyme = "，句尾押" + zhe + "辙" if sec in ("副歌", "尾声") and i % 2 == 0 else ""
            out.append(f"【{sec}第{i}句：{hint}，{n_words}{rhyme}】")
        out.append("")
    out += ["## 押韵字", "", f"{zhe}辙：" + "　".join(CHARS[zhe]), "",
            "主歌押不押都行，读着顺最要紧；副歌的双数句尽量押上，唱起来才好记。换别的辙：skeleton 加 --zhe 江阳。", "",
            "## 下一步", "", "1. 把【】换成歌词（一行一句），删掉没用上的提示。",
            "2. 跑 check 这个文件 --ask 问卷文件，看称呼和那几件事写进去没有、押韵、长句。",
            "3. 跑 export 出纯歌词，转到 hopkit-song-writer 做成歌（收费，先报价）；跑 card 出能打印送人的歌词卡。"]
    return "\n".join(out), style


def voice_of(s):
    s = s or ""
    for v in ("童声", "男女对唱", "合唱", "男声", "女声"):
        if v in s:
            return v
    return "男声" if "男" in s else "女声" if "女" in s else None


def speed_of(s):
    s = s or ""
    return "快" if re.search(r"快|欢|跳", s) else "慢" if "慢" in s else None


# ---------- 读歌词 ----------

def sections(text):
    """返回 [(段名, [句子])]；只读「## 歌词」那一块（有的话）"""
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    m = re.search(r"^## 歌词[^\n]*\n(.*?)(?=^## (?!" + SEC_NAMES + r")|\Z)", text, re.M | re.S | re.I)
    body = m.group(1) if m and han(m.group(1)) else text
    out, cur = [], None
    for l in body.split("\n"):
        t = TAG_RE.match(l) or HEAD_RE.match(l)
        if t:
            raw = next(g for g in t.groups() if g).strip()
            base = re.sub(r"\s*\d+$", "", raw).lower()
            cur = (TAG_CN.get(base, raw), [])
            out.append(cur)
            continue
        if re.match(r"^\s*(?:#|>|\||-{3,})", l):
            continue
        l = re.sub(r"^\s*[-*]\s+", "", l).strip()
        if not han(l):
            continue
        if cur is None:
            cur = ("", [])
            out.append(cur)
        cur[1].append(l)
    return [s for s in out if s[1]]


def read_doc(a, what="歌词"):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not getattr(a, "file", None):
        raise hk.UserError(f"给{what}文件（txt、md、Word），或者用 --text 直接贴（换行写 \\n）")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def title_of(text, f):
    m = re.search(r"^#\s+(.+)$", text, re.M)
    t = m.group(1).strip() if m else (f.stem if f else "定制歌曲")
    return re.sub(r"[（(]歌词骨架[)）]$", "", t).strip()


# ---------- 检查 ----------

def bigrams(s):
    h = re.sub(r"[^一-鿿]", " ", s)
    out = set()
    for seg in h.split():
        for i in range(len(seg) - 1):
            b = seg[i:i + 2]
            if b not in STOP2:
                out.add(b)
    return out


def rhyme_rate(lines):
    ends = [zhe_of(last_han(l)) if last_han(l) else None for l in lines]
    best = None
    for pick_ in (ends, ends[1::2]):
        c = Counter(z for z in pick_ if z)
        if c:
            z, n = c.most_common(1)[0]
            r = n / max(1, len(pick_))
            if not best or r > best[1]:
                best = (z, r, [(l, last_han(l)) for l, e in zip(lines if pick_ is ends else lines[1::2], pick_) if e != z])
    return best


def check_song(text, ans=None, kind=None, genre=None, name=None):
    ans = ans or {}
    res = []
    secs = sections(text)
    lines = [l for _, ls in secs for l in ls]
    if not lines:
        raise hk.UserError("没读到歌词")
    allt = "\n".join(lines)
    ph = re.findall(r"【[^】]+】", allt)
    if ph:
        res.append(("✘", f"还有 {len(ph)} 处没填的【】：{'、'.join(short(x, 20) for x in list(dict.fromkeys(ph))[:3])}"))
        secs = [(n, [l for l in ls if not re.search(r"【[^】]+】", l)]) for n, ls in secs]
        secs = [s for s in secs if s[1]]
        lines = [l for _, ls in secs for l in ls]
        allt = "\n".join(lines)
        if not lines:
            return res, secs
    flat = re.sub(r"\s+", "", allt)
    name = name or name_of(ans.get("称呼"))
    if name and name not in flat:
        res.append(("⚠", f"歌里没出现称呼「{name}」：至少在副歌里叫一声，听的人才知道是写给 TA 的"))
    chorus = [ls for n, ls in secs if n.startswith("副歌")]
    if not chorus and len(lines) >= 8:
        res.append(("⚠", "没有标出副歌（[Chorus]）：副歌是反复唱的那几句，做歌时也靠它分段"))
    elif chorus and name and name in flat and name not in "".join(chorus[0]):
        res.append(("·", f"副歌里没有「{name}」：放进副歌最容易记住"))
    mem = memories(ans.get("事情"))
    if mem:
        got = bigrams(flat)
        miss = [m for m in mem if not (bigrams(m) & got)]
        if len(miss) == len(mem):
            res.append(("⚠", f"问卷里写的 {len(mem)} 件事一件都没写进歌里，比如「{short(miss[0])}」：真事是定制歌最打动人的地方"))
        elif miss:
            res.append(("·", f"{len(miss)} 件事没写进去：" + "；".join(f"「{short(m)}」" for m in miss[:3])))
    for key in ("口头禅", "心里话"):
        v = ans.get(key)
        if v and not (bigrams(v) & bigrams(flat)):
            res.append(("·", f"问卷里的{key}没用上：{short(v)}"))
    emp = [w for w in EMPTY if w in flat]
    if len(emp) >= 4:
        res.append(("⚠", f"空词有点多：{'、'.join(emp[:8])}；换成只有你们才有的细节（一道菜、一句原话、一个地方）"))
    elif len(emp) >= 2:
        res.append(("·", f"用了 {'、'.join(emp)}：不是不能用，别让它们占了具体的事的位置"))
    g = GENRES.get(genre or "")
    hi = g["hi"] + 3 if g else 16
    longs = [l for l in lines if han(l) > hi]
    if longs:
        res.append(("⚠", f"{len(longs)} 句超过 {hi} 个字，唱起来赶：「{short(longs[0], 30)}」；拆成两句"))
    for n, ls in secs:
        if n.startswith("副歌") and len(ls) >= 3:
            lens = [han(l) for l in ls]
            if max(lens) - min(lens) > 5:
                res.append(("·", f"副歌每句字数差得多（{'、'.join(map(str, lens))} 字）：副歌字数整齐一点好记好唱"))
            break
    done = set()
    for n, ls in secs:
        if len(ls) < 3 or (n, tuple(ls)) in done:
            continue
        done.add((n, tuple(ls)))
        r = rhyme_rate(ls)
        if not r:
            continue
        z, rate, miss = r
        label = n or "开头"
        if rate < 0.5:
            lv = "⚠" if n.startswith("副歌") else "·"
            res.append((lv, f"{label}句尾不太押韵（「{'」「'.join(last_han(l) or '' for l in ls[:6])}」）；"
                            f"双数句尾换成同一辙，比如{z}辙的「{'」「'.join(CHARS[z][:6])}」"))
    if kind and KINDS[kind]["taboo"]:
        bad = list(dict.fromkeys(re.findall(KINDS[kind]["taboo"], flat)))
        if bad:
            res.append(("⚠", f"{kind}的歌里有「{'」「'.join(bad)}」：喜庆的场合听着不舒服，换个说法"))
    if kind and KINDS[kind]["must"] and not re.search(KINDS[kind]["must"], flat):
        res.append(("·", f"{kind}的歌里没看到场合的词（比如「{KINDS[kind]['wish']}」）：放一句，大家一听就知道是什么歌"))
    pv = re.findall(r"1[3-9]\d{9}|\d{17}[\dXx]|\d+号楼|\d+栋|\d+单元|\d{3,4}室|\d+号院", flat)
    if pv:
        res.append(("⚠", f"有手机号、身份证号或门牌号（{'、'.join(pv[:3])}）：歌要放给别人听、可能发到网上，别写进去"))
    cp = list(dict.fromkeys(m.group(0) for m in re.finditer(COPY_HINT, allt)))
    if cp:
        res.append(("⚠", f"歌词里有「{'」「'.join(cp[:3])}」：不点名歌手、不说翻唱，曲风用 style 写（民谣、钢琴、女声）"))
    total = len(lines)
    if total < 8:
        res.append(("·", f"只有 {total} 句，做出来不到 1 分钟；想要 2～3 分钟的写满主歌、副歌、桥段"))
    elif total > 48:
        res.append(("·", f"{total} 句，做出来可能超过 5 分钟；删掉重复的主歌"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2)), secs


# ---------- 歌词卡 Word ----------

def write_card(out, title, secs, to=None, frm=None, when=None, note=None):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    n = sum(len(ls) for _, ls in secs) + len(secs)
    size = 16 if n <= 26 else 14 if n <= 36 else 12 if n <= 48 else 10.5
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(3)
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "楷体")
    st.font.size = Pt(size)
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.line_spacing = 1.25

    def para(text, sz=size, bold=False, color=None, before=0, after=0, font=None):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(before), Pt(after)
        r = p.add_run(text)
        r.bold, r.font.size = bold, Pt(sz)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        if font:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        return p

    para(title, 24, True, "2E6B4F", before=36 if n <= 26 else 0, after=4, font="黑体")
    sub = "　".join(x for x in [f"写给 {to}" if to else "", f"{frm}" if frm else "", when or ""] if x)
    if sub:
        para(sub, 11, color="888888", after=10)
    for name, ls in secs:
        if name:
            para(f"— {name} —", 9, color="9AA8A0", before=8, after=2)
        for l in ls:
            para(l)
    if note:
        para(note, 11, color="666666", before=16)
    doc.save(str(out))


def lyric_txt(secs):
    rev = {}
    for cn, en in TAG.items():
        rev.setdefault(re.sub(r"\d$", "", cn), re.sub(r"\s*\d$", "", en))
    out, cnt = [], Counter()
    for name, ls in secs:
        if name:
            base = re.sub(r"\d+$", "", name)
            en = rev.get(base) or ("Verse" if base in ("主歌", "第一段", "第二段") else name)
            cnt[en] += 1
            out.append(f"[{en} {cnt[en]}]" if en == "Verse" else f"[{en}]")
        out += ls
        out.append("")
    return "\n".join(out).strip() + "\n"


# ---------- 命令 ----------

SAMPLE_ASK = """# 定制歌曲问卷：生日 · 写给妈妈

## 1. 称呼

答：妈妈，小时候我叫她老妈

## 2. 你们的关系

答：我是她女儿，今年工作第三年，在外地

## 3. 在哪儿放

答：她六十岁生日宴上放，全家都在

## 4. 三件具体的事

答：
1. 高考那天她在考场外站了一上午，手里一直攥着一瓶冰水
2. 每次我回家，她都提前一天去菜市场买排骨，做糖醋排骨
3. 我第一次离家上大学，她在火车站一直挥手，车开远了还没放下

## 5. TA 的口头禅和习惯

答：「到家了发个消息」；喜欢在阳台种花

## 6. TA 的样子

答：系着蓝围裙在厨房回头笑

## 7. 想说没说出口的话

答：妈，你辛苦了，换我照顾你

## 8. 想要的感觉

答：温暖、有点感动

## 9. 曲风和声音

答：民谣，女声，慢一点

## 10. 不能写的

答：别提她生病住院那年

## 11. 几岁

答：六十岁
"""

SAMPLE_BAD = """# 写给你的歌

[Verse 1]
时光匆匆岁月如歌
你像天空最亮的星辰守护我追逐梦想走向远方
风雨中你给我温暖的翅膀
有事打我电话13812345678

[Chorus]
感谢你一路的陪伴
愿你永远年轻
希望未来的日子都灿烂
那年你病得很重我们差点以为你会死

[Verse 2]
【第 2 件事】
就像周杰伦唱的那样
"""


def cmd_kinds(a):
    for k, v in KINDS.items():
        print(f"【{k}】写给：{v['who']}；默认 {v['mood']}、{v['genre']}；{v['tip']}")
    print("\n曲风：" + "、".join(f"{k}（每句 {v['lo']}～{v['hi']} 字）" if v["lo"] != v["hi"] else f"{k}（每句 {v['lo']} 字）"
                             for k, v in GENRES.items()))
    print("先跑 ask --kind 生日 --to 妈妈 出问卷。")
    return 0


def cmd_ask(a):
    kind = kind_of(a.kind) or "生日"
    md = ask_md(kind, a.to)
    out = out_file(a.out, Path.cwd() / f"问卷_{kind}{('_' + safe(a.to)) if a.to else ''}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}（一题一题问用户，把回答写在「答：」后面，再跑 skeleton {out.name}）")
    return 0


def cmd_skeleton(a):
    ans, kind0, to0 = ({}, None, None)
    if a.file or a.text:
        text, f = read_doc(a, "问卷")
        ans, kind0, to0 = parse_ask(text)
        if not ans:
            raise hk.UserError("没读到问卷：用 ask 出的问卷文件，在「答：」后面写回答")
    kind = kind_of(a.kind) or kind_of(kind0) or "生日"
    genre = genre_of(a.genre) or genre_of(ans.get("曲风")) or KINDS[kind]["genre"]
    zhe = (a.zhe or "").replace("辙", "") or None
    if zhe and zhe not in ZHE:
        raise hk.UserError(f"--zhe 写十三辙之一：{'、'.join(ZHE)}")
    to = a.to or name_of(ans.get("称呼")) or to0
    cp = copy_hits(ans.get("曲风", ""))
    title = a.title or (f"给{to}的歌" if to else {"生日": "生日歌", "班歌队歌": "我们的歌"}.get(kind, f"{kind}之歌"))
    md, style = skeleton_md(ans, kind, genre, zhe, title, to)
    out = out_file(a.out, Path.cwd() / f"歌词骨架_{safe(title)}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    if cp:
        print(f"\n⚠ 问卷的曲风里有「{'」「'.join(cp)}」：不按歌手、不照已有的歌做，风格提示词里已经去掉了")
    print(f"\n已存：{out}")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    ans, kind0 = {}, None
    if a.ask:
        af = hk.need_file(a.ask, *TEXT_EXT)
        ans, kind0, _ = parse_ask(hk.read_text(af))
    kind = kind_of(a.kind) or kind_of(kind0)
    head = re.search(r"^>\s*(\S+)\s*·.*?·\s*(\S+?)，", text, re.M)
    if not kind and head and head.group(1) in KINDS:
        kind = head.group(1)
    genre = genre_of(a.genre) or genre_of(ans.get("曲风")) or (genre_of(head.group(2)) if head else None)
    res, secs = check_song(text, ans, kind, genre, a.name)
    n = sum(len(ls) for _, ls in secs)
    mins = n / 8
    extra = "，".join(x for x in [kind or "", genre or "", f"约 {mins:.1f} 分钟（按 8 句 1 分钟估）" if n else ""] if x)
    print(f"检查：{f.name if f else '贴的歌词'}（{n} 句，{len(secs)} 段{'，' + extra if extra else ''}）\n")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    if not a.ask:
        print("\n加 --ask 问卷文件，能查称呼和那几件事写进去没有。")
    print("押韵按每句最后一个字的十三辙看，多音字可能认错；好不好听最后要唱出来听。")
    return 0


def cmd_style(a):
    kind = kind_of(a.kind)
    genre = genre_of(a.genre) or (a.genre if a.genre else None)
    cp = copy_hits(" ".join(x for x in [a.extra, a.genre, a.mood] if x))
    if cp:
        raise hk.UserError(f"风格里不写歌手、不说翻唱或模仿：{'、'.join(cp)}；写曲风、乐器、男声女声、快慢")
    s = style_text(kind, a.mood, genre, a.voice, a.speed, a.extra)
    print(s)
    print(f"\n（{len(s)} 字）做歌时把它填在 hopkit-song-writer 的 --style 里。")
    return 0


def lyric_secs(a):
    text, f = read_doc(a)
    secs = sections(text)
    if not secs:
        raise hk.UserError("没读到歌词")
    ph = re.findall(r"【[^】]+】", "\n".join(l for _, ls in secs for l in ls))
    if ph:
        raise hk.UserError(f"还有没填的【】：{'、'.join(short(x, 20) for x in list(dict.fromkeys(ph))[:3])}；先填完再出")
    return text, f, secs


def cmd_card(a):
    text, f, secs = lyric_secs(a)
    title = a.title or title_of(text, f)
    out = out_file(a.out, Path.cwd() / f"歌词卡_{safe(title)}.docx")
    when = a.date or f"{date.today().year} 年 {date.today().month} 月 {date.today().day} 日"
    write_card(out, title, secs, a.to, a.sign, when, a.note)
    print(f"已存：{out}（{sum(len(ls) for _, ls in secs)} 句，A4 一页居中排，打印出来可以和歌一起送）")
    return 0


def cmd_export(a):
    text, f, secs = lyric_secs(a)
    title = a.title or title_of(text, f)
    out = out_file(a.out, Path.cwd() / f"歌词_{safe(title)}.txt")
    out.write_text(lyric_txt(secs), encoding="utf-8")
    print(f"已存：{out}（只有段名和歌词，没有说明）\n做成歌：转到 hopkit-song-writer，用这个文件，--title \"{title}\"，风格用骨架里的风格提示词（收费，先报价）")
    return 0


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path.cwd()
    d.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(d / "示例问卷_生日_妈妈.md")
    f1.write_text(SAMPLE_ASK, encoding="utf-8")
    f2 = hk.new_path(d / "示例歌词_有问题.md")
    f2.write_text(SAMPLE_BAD, encoding="utf-8")
    print(f"已存：{f1}（填好的生日问卷）\n已存：{f2}（故意写了空词堆砌、没叫称呼、问卷里的事一件没写、长句、副歌不押韵、"
          f"生日歌里写病和死、手机号、点名歌手、没填的【】）")
    print(f"跑 skeleton {f1.name} 出骨架；跑 check {f2.name} --ask {f1.name} 看看问题")
    return 0


def doctor():
    import docx
    import pypinyin
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，拼音库 {pypinyin.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("kinds", help="列出场合和曲风")
    c = s.add_parser("ask", help="出问卷")
    c.add_argument("--kind")
    c.add_argument("--to", help="写给谁（称呼）")
    c.add_argument("--out")
    c = s.add_parser("skeleton", help="按问卷出歌词骨架")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--kind")
    c.add_argument("--genre", help="流行、民谣、儿歌、说唱、国风")
    c.add_argument("--zhe", help="副歌押哪个辙")
    c.add_argument("--to")
    c.add_argument("--title")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查歌词")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--ask", help="问卷文件")
    c.add_argument("--kind")
    c.add_argument("--genre")
    c.add_argument("--name", help="歌里要出现的称呼")
    c = s.add_parser("style", help="出做歌用的风格提示词")
    c.add_argument("--kind")
    c.add_argument("--mood", help="温暖、欢快、搞笑、感动、温柔、热血、甜")
    c.add_argument("--genre")
    c.add_argument("--voice", help="女声、男声、童声、合唱")
    c.add_argument("--speed", help="快、中、慢")
    c.add_argument("--extra", help="再加的乐器、氛围")
    for n, h in (("card", "出能打印的歌词卡 Word"), ("export", "出做歌用的纯歌词")):
        c = s.add_parser(n, help=h)
        c.add_argument("file", nargs="?")
        c.add_argument("--text")
        c.add_argument("--title")
        c.add_argument("--out")
        if n == "card":
            c.add_argument("--to", help="写给谁")
            c.add_argument("--sign", help="落款，比如「女儿 小雨」")
            c.add_argument("--date", help="日期，默认今天")
            c.add_argument("--note", help="最下面一句话")
    c = s.add_parser("sample", help="出一份填好的问卷和一首有问题的歌词")
    c.add_argument("--out")
    return hk.run(p, {"kinds": cmd_kinds, "ask": cmd_ask, "skeleton": cmd_skeleton, "check": cmd_check, "style": cmd_style,
                      "card": cmd_card, "export": cmd_export, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
