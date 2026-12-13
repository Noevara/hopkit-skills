"""英语听力：听力原文 → 试题纸、原文和答案、挖空填空版、难度和语速检查；自己的听力音频切成一句一句、
每句重复几遍留跟读时间、放慢（本机免费）；把原文按考试格式念成听力音频，男女声分角色（要 Key）。

原文格式（txt / md / docx）：
  # Text 1                        以 # 开头（或 Text 1、Conversation 1、第1段）是一段材料
  M: Excuse me, where is the library?     M / W / Man / Woman / Boy / Girl / A / B / 人名 加冒号是对话
  W: It's next to the gym.
  1. Where is the library?        数字或 Q 开头是题目
  A. Next to the gym.  B. Behind the hall.  C. Near the gate.
  答案：1A 2C                      答案（也可以 Answer: A）
  没有冒号的段落是独白 / 短文，用旁白的声音念。
"""
from __future__ import annotations

import argparse
import re
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import hk_paid as pay
import hk_route as hk

OUT = "听力"
MODEL = "MiniMax/speech-2.6-turbo"
UNIT = 0.0002                # ¥/字符，2026-12 Hopkit 标价（英文按字母、空格、标点算）
VOICES = {"英文女声": "English_CalmWoman", "英文女声2": "English_Graceful_Lady", "英文男声": "English_Trustworth_Man",
          "英文男声2": "English_Gentle-voiced_man", "女孩": "English_radiant_girl", "男孩": "English_ReservedYoungMan",
          "旁白": "English_expressive_narrator", "中文女声": "female-yujie", "中文男声": "male-qn-jingying"}
MALE = re.compile(r"^(m|man|men|male|boy|mr\.?|father|dad|son|brother|uncle|grandpa|男|男生|男孩)$", re.I)
FEMALE = re.compile(r"^(w|f|woman|women|female|girl|mrs\.?|ms\.?|miss|mother|mom|mum|daughter|sister|aunt|grandma|女|女生|女孩)$", re.I)
SPEAKER = re.compile(r"^([A-Za-z][A-Za-z .']{0,18}|[男女]生?|[男女]孩)\s*[:：]\s*(.+)$")
QUESTION = re.compile(r"^(?:Q\s*)?(\d{1,3})\s*[.、)）]\s*(.+)$", re.I)
OPTION = re.compile(r"(?:^|\s)([A-D])\s*[.、)）]\s*")
ANSWER = re.compile(r"^(?:答案|参考答案|answers?|keys?)\s*[:：]\s*(.+)$", re.I)
HEAD = re.compile(r"^(?:#+\s*(.*)|((?:text|conversation|dialogue|passage|section|part)\s*\d+.*|第\s*[\d一二三四五六七八九十]+\s*[段节篇].*))$", re.I)
NUMS = "零一二三四五六七八九十"
STOP = set("""a an the and or but if of to in on at by for with from as is are was were be been am do does did have has
had i you he she it we they me him her us them my your his its our their this that these those there here what which who
whom whose when where why how not no yes so than too very can could will would shall should may might must just also
then now up down out off over into about after before again all any both each few more most other some such only own
same oh well ok okay let let's i'm it's don't""".split())


# ---------------------------------------------------------------- 原文

def parse(path: Path) -> list[dict]:
    """[{title, lines:[(说话人或"", 句子)], qs:[{no, text, opts:[...], ans}]}]"""
    secs: list[dict] = []
    cur = None

    def new(title):
        nonlocal cur
        cur = {"title": title or f"Text {len(secs) + 1}", "lines": [], "qs": []}
        secs.append(cur)
        return cur

    answers: dict[int, str] = {}
    for raw in hk.read_text(path).splitlines():
        line = raw.split("//", 1)[0].strip()
        if not line:
            continue
        m = HEAD.match(line)
        if m and (line.startswith("#") or len(line) < 40):
            new((m[1] or m[2] or "").strip())
            continue
        if cur is None:
            new("")
        m = ANSWER.match(line)
        if m:
            got = re.findall(r"(\d{1,3})\s*[.、:：\-]?\s*([A-Da-d])", m[1])
            if got:
                answers.update({int(n): x.upper() for n, x in got})
            elif cur["qs"] and re.fullmatch(r"[A-Da-d]", m[1].strip()):
                cur["qs"][-1]["ans"] = m[1].strip().upper()
            continue
        m = QUESTION.match(line)
        if m and not SPEAKER.match(line):
            body = m[2]
            opts = split_opts(body)
            text = OPTION.split(body, maxsplit=1)[0].strip() if opts else body
            cur["qs"].append({"no": int(m[1]), "text": text, "opts": opts, "ans": ""})
            continue
        if re.match(r"^[A-D]\s*[.、)）]", line) and cur["qs"]:
            cur["qs"][-1]["opts"] += split_opts(line)
            continue
        m = SPEAKER.match(line)
        if m and not re.match(r"^(note|tip|hint|注意|提示)$", m[1].strip(), re.I):
            cur["lines"].append((m[1].strip(), m[2].strip()))
        else:
            cur["lines"].append(("", line))
    for s in secs:
        for q in s["qs"]:
            q["ans"] = q["ans"] or answers.get(q["no"], "")
    secs = [s for s in secs if s["lines"] or s["qs"]]
    if not secs:
        raise hk.UserError(f"{path.name} 里没有原文")
    return secs


def split_opts(text: str) -> list[str]:
    parts = OPTION.split(" " + text)
    if len(parts) < 3:
        return []
    return [f"{parts[i]}. {parts[i + 1].strip()}" for i in range(1, len(parts) - 1, 2)]


def words(text: str) -> list[str]:
    return re.findall(r"[A-Za-z]+(?:['’][A-Za-z]+)?", text)


def syllables(w: str) -> int:
    w = w.lower().strip("'’")
    if len(w) <= 3:
        return 1
    w = re.sub(r"(?:[^laeiouy]es|ed|[^laeiouy]e)$", "", w)
    w = re.sub(r"^y", "", w)
    return max(1, len(re.findall(r"[aeiouy]{1,2}", w)))


def level(text: str) -> tuple[float, str]:
    ws = words(text)
    sents = max(1, len(re.findall(r"[.!?]+(?:\s|$)", text)) or 1)
    if not ws:
        return 0.0, "—"
    g = 0.39 * len(ws) / sents + 11.8 * sum(map(syllables, ws)) / len(ws) - 15.59
    g = max(0.0, g)
    lab = ("小学" if g < 3.5 else "小学高年级、初一" if g < 6 else "初中、中考" if g < 8.5
           else "高中、高考" if g < 11 else "大学四级" if g < 13 else "六级、考研及以上")
    return g, lab


def section_words(s: dict) -> int:
    return sum(len(words(t)) for _, t in s["lines"])


def voice_plan(secs: list[dict], over: dict[str, str]) -> dict[str, str]:
    """说话人 → 声音名"""
    plan, pool_m, pool_f = {}, ["英文男声", "英文男声2", "男孩"], ["英文女声", "英文女声2", "女孩"]
    names = list(dict.fromkeys(sp for s in secs for sp, _ in s["lines"]))
    used_m = used_f = 0
    for sp in names:
        if sp in over:
            plan[sp] = over[sp]
        elif not sp:
            plan[sp] = over.get("旁白", "英文女声")
        elif MALE.match(sp):
            plan[sp] = "英文男声"
        elif FEMALE.match(sp):
            plan[sp] = "英文女声"
    for sp in names:
        if sp in plan:
            continue
        if (used_m + used_f) % 2 == 0:          # 不知道男女的（A / B / 人名）：女、男轮着来
            plan[sp] = pool_f[used_f % 3]
            used_f += 1
        else:
            plan[sp] = pool_m[used_m % 3]
            used_m += 1
    return plan


def cn_num(n: int) -> str:
    if n <= 10:
        return NUMS[n]
    if n < 20:
        return "十" + (NUMS[n % 10] if n % 10 else "")
    return NUMS[n // 10] + "十" + (NUMS[n % 10] if n % 10 else "")


def intro_text(i: int, s: dict, mode: str) -> str:
    nos = [q["no"] for q in s["qs"]]
    if mode == "cn":
        t = f"第{cn_num(i)}段材料"
        if nos:
            t = f"请听{t}，回答第{cn_num(nos[0])}" + (f"至第{cn_num(nos[-1])}题" if len(nos) > 1 else "题")
        return t + "。"
    if mode == "en":
        return f"{s['title']}." if not nos else (f"{s['title']}. Questions {nos[0]} to {nos[-1]}." if len(nos) > 1
                                                  else f"{s['title']}. Question {nos[0]}.")
    return ""


# ---------------------------------------------------------------- 试题纸

def base_doc():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2)
    s.top_margin = s.bottom_margin = Cm(1.8)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(11.5)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    return doc


def title_p(doc, text: str, size: float = 16):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold, r.font.size = True, Pt(size)


def cloze(secs: list[dict], every: int, pick: list[str]) -> tuple[list[dict], list[str]]:
    """挖空：给了 pick 就挖这些词，否则每隔 every 个实词挖一个。返回 (挖好的段, 答案)"""
    ans, out = [], []
    low = {w.lower() for w in pick}
    k = 0
    for s in secs:
        lines = []
        for sp, t in s["lines"]:
            def rep(m):
                nonlocal k
                w = m.group(0)
                hit = w.lower() in low if low else (len(w) >= 4 and w.lower() not in STOP and not w[0].isupper())
                if not hit:
                    return w
                k += 1
                if low or k % every == 0:
                    ans.append(w)
                    return f"({len(ans)})________"
                return w
            lines.append((sp, re.sub(r"[A-Za-z]+(?:['’][A-Za-z]+)?", rep, t)))
        out.append({**s, "lines": lines})
    return out, ans


def write_paper(secs: list[dict], title: str, out: Path, every: int, pick: list[str]) -> Path:
    from docx.enum.text import WD_BREAK
    from docx.shared import Pt
    doc = base_doc()
    name = title if "听力" in title else f"{title}　听力"
    has_q = any(s["qs"] for s in secs)
    if has_q:
        title_p(doc, f"{name}试题")
        doc.add_paragraph("姓名：__________　班级：__________　得分：__________").runs[0].font.size = Pt(10.5)
        for s in secs:
            if not s["qs"]:
                continue
            doc.add_paragraph().add_run(s["title"]).bold = True
            for q in s["qs"]:
                doc.add_paragraph(f"{q['no']}. {q['text']}")
                if q["opts"]:
                    p = doc.add_paragraph("　　" + "　　".join(q["opts"]))
                    p.paragraph_format.space_after = Pt(6)
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    if every or pick:
        cz, ans = cloze(secs, every or 8, pick)
        title_p(doc, f"{name}填空")
        doc.add_paragraph("边听边填，每空一词。").runs[0].font.size = Pt(10.5)
        for s in cz:
            doc.add_paragraph().add_run(s["title"]).bold = True
            for sp, t in s["lines"]:
                p = doc.add_paragraph()
                if sp:
                    p.add_run(f"{sp}: ").bold = True
                p.add_run(t)
                p.paragraph_format.line_spacing = 1.5
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    title_p(doc, f"{name}原文与答案")
    for s in secs:
        doc.add_paragraph().add_run(s["title"]).bold = True
        for sp, t in s["lines"]:
            p = doc.add_paragraph()
            if sp:
                p.add_run(f"{sp}: ").bold = True
            p.add_run(t)
        got = [f"{q['no']}. {q['ans'] or '（没给答案）'}" for q in s["qs"]]
        if got:
            doc.add_paragraph("答案：" + "　".join(got)).runs[0].bold = True
    if every or pick:
        doc.add_paragraph().add_run("填空答案").bold = True
        doc.add_paragraph("　".join(f"({i}) {w}" for i, w in enumerate(ans, 1)))
    f = hk.new_path(out / f"{title}_听力{'试题' if has_q else '原文'}.docx")
    doc.save(str(f))
    return f


# ---------------------------------------------------------------- 本机音频：切句、跟读、放慢

def decode(src: Path, slow: float) -> bytes:
    af = []
    if abs(slow - 1) > 0.01:
        af = ["-af", f"atempo={max(0.5, min(2.0, slow)):.3f}"]
    r = subprocess.run([pay.ffmpeg(), "-hide_banner", "-loglevel", "error", "-i", str(src), *af, "-f", "s16le",
                        "-ac", "1", "-ar", str(pay.RATE), "-"], capture_output=True)
    if r.returncode or not r.stdout:
        raise hk.UserError(f"读不了这个音频：{r.stderr.decode('utf-8', 'replace')[-160:]}")
    return r.stdout


def split_by_silence(pcm: bytes, noise: float, min_sil: float) -> list[tuple[float, float]]:
    r = subprocess.run([pay.ffmpeg(), "-hide_banner", "-f", "s16le", "-ar", str(pay.RATE), "-ac", "1", "-i", "-",
                        "-af", f"silencedetect=noise={noise}dB:d={min_sil}", "-f", "null", "-"],
                       input=pcm, capture_output=True)
    log = r.stderr.decode("utf-8", "replace")
    starts = [float(x) for x in re.findall(r"silence_start: ([\d.]+)", log)]
    ends = [float(x) for x in re.findall(r"silence_end: ([\d.]+)", log)]
    total = pay.seconds(pcm)
    segs, pos = [], 0.0
    for i, s in enumerate(starts):
        if s - pos > 0.25:
            segs.append((pos, s))
        pos = ends[i] if i < len(ends) else total
    if total - pos > 0.25:
        segs.append((pos, total))
    merged: list[list[float]] = []      # 太短的（不到 1 秒）并到挨得近的前一句
    for a, b in segs:
        if merged and (a - merged[-1][1] < 0.15 or (b - a < 1.0 and a - merged[-1][1] < 0.8)
                       or (merged[-1][1] - merged[-1][0] < 1.0 and a - merged[-1][1] < 0.8)):
            merged[-1][1] = b
        else:
            merged.append([a, b])
    return [(a, b) for a, b in merged if b - a >= 0.3]


def cut(pcm: bytes, a: float, b: float) -> bytes:
    i, j = int(max(0, a - 0.12) * pay.RATE) * 2, int((b + 0.15) * pay.RATE) * 2
    return pcm[i:j]


# ---------------------------------------------------------------- 命令

def out_root(a) -> Path:
    return Path(a.out or OUT).expanduser()


def need_script(a) -> tuple[list[dict], str]:
    f = hk.need_file(a.script, ".txt", ".md", ".docx")
    secs = parse(f)
    if a.part:
        want = [x.strip() for x in a.part.split(",")]
        secs = [s for i, s in enumerate(secs, 1) if str(i) in want or any(w and w.lower() in s["title"].lower() for w in want)]
        if not secs:
            raise hk.UserError(f"没有「{a.part}」这一段")
    return secs, a.title or f.stem


def cmd_check(a):
    secs, title = need_script(a)
    allw = sum(section_words(s) for s in secs)
    text = " ".join(t for s in secs for _, t in s["lines"])
    g, lab = level(text)
    print(f"《{title}》{len(secs)} 段，{allw} 词，题目 {sum(len(s['qs']) for s in secs)} 道")
    print(f"难度（按句长和音节估，只供参考）：约美国 {g:.1f} 年级，大致相当于 {lab}")
    for i, s in enumerate(secs, 1):
        sp = list(dict.fromkeys(x for x, _ in s["lines"] if x))
        n = section_words(s)
        miss = [q["no"] for q in s["qs"] if not q["ans"]]
        print(f"  {i}. {s['title']}：{n} 词，{'对话（' + '、'.join(sp) + '）' if sp else '独白 / 短文'}，"
              f"题目 {len(s['qs'])} 道" + (f"，第 {'、'.join(map(str, miss))} 题没给答案" if miss else ""))
        long = [t for _, t in s["lines"] for t in re.split(r"(?<=[.!?])\s+", t) if len(words(t)) > 28]
        if long:
            print(f"     有 {len(long)} 句超过 28 个词，听力里偏难：{long[0][:60]}…")
        for q in s["qs"]:
            if q["opts"] and len(q["opts"]) < 3:
                print(f"     第 {q['no']} 题只认出 {len(q['opts'])} 个选项，看看选项是不是写成了 A. B. C.")
    print("语速：1 倍速大约每分钟 150 词（中考一般 100～120，高考、四级 130～150，六级 150～170），"
          f"全部念一遍约 {pay.mmss(allw / 150 * 60)}，0.85 倍速约 {pay.mmss(allw / 128 * 60)}")
    plan = voice_plan(secs, {})
    if any(sp for sp in plan):
        print("说话人和声音：" + "，".join(f"{sp or '旁白'}→{v}" for sp, v in plan.items()))
    return 0


def cmd_paper(a):
    secs, title = need_script(a)
    pick = [w.strip() for w in re.split(r"[,，;；\s]+", a.blank or "") if w.strip()]
    f = write_paper(secs, title, out_root(a), a.cloze, pick)
    print(f"做好了：{f}")
    print("顺序：" + "、".join(x for x, ok in (("试题", any(s["qs"] for s in secs)), ("填空", a.cloze or pick),
                                           ("原文和答案", True)) if ok))
    return 0


def cmd_drill(a):
    f = hk.need_file(a.audio, ".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg", ".mp4", ".wma", ".aiff", ".amr")
    slow = a.slow or 1.0
    pcm = decode(f, slow)
    segs = split_by_silence(pcm, a.noise, a.min_pause)
    if len(segs) < 2:
        raise hk.UserError("没找到句子之间的停顿；录音背景声大的话加 --noise -28 再试，或者用 --min-pause 0.25")
    rep = max(1, min(5, a.repeat))
    buf, rows, t = bytearray(pay.silence(1.0)), [], 1.0
    for i, (s, e) in enumerate(segs, 1):
        clip = cut(pcm, s, e)
        rows.append(f"{i:>3}. 原音频 {pay.mmss(s * slow)}–{pay.mmss(e * slow)}　新音频从 {pay.mmss(t)} 开始")
        for _ in range(rep):
            buf += clip
            buf += pay.silence(a.gap if a.gap >= 0 else max(1.5, (e - s) * a.shadow))
            t = pay.seconds(bytes(buf))
        buf += pay.silence(0.6)
    d = out_root(a) / (a.title or f.stem)
    d.mkdir(parents=True, exist_ok=True)
    tag = f"{'慢速' + format(slow, 'g') + '倍_' if slow != 1 else ''}{'每句' + str(rep) + '遍' if rep > 1 else '切句'}"
    mp3 = pay.write_mp3(bytes(buf), hk.new_path(d / f"{a.title or f.stem}_{tag}.mp3"), bitrate="96k", out_rate=44100)
    tab = hk.new_path(d / f"{a.title or f.stem}_切句时间表.txt")
    tab.write_text(f"// {f.name}：按停顿切成 {len(segs)} 句，每句 {rep} 遍" + (f"，{slow:g} 倍速" if slow != 1 else "")
                   + "\n" + "\n".join(rows) + "\n", encoding="utf-8")
    print(f"切成 {len(segs)} 句，每句念 {rep} 遍，" + ("每遍后停和这句一样长的时间跟读" if a.gap < 0 else f"每遍后停 {a.gap:g} 秒")
          + (f"，放慢到 {slow:g} 倍（音调不变）" if slow != 1 else ""))
    print(f"做好了：{mp3}（{pay.mmss(t)}）\n时间表：{tab}")
    print("按停顿切的：一句话中间停顿长会被切开，两句连得紧会切成一句；请本人听一下，不合适就调 --min-pause（默认 0.35 秒）。")
    return 0


def tts_jobs(secs, plan, intro_mode, speed):
    """要念的每一句：[(声音id, 文字, 倍速)]，按段落组织"""
    jobs = []
    for i, s in enumerate(secs, 1):
        it = intro_text(i, s, intro_mode)
        intro = None
        if it:
            vn = "中文女声" if intro_mode == "cn" else "旁白"
            intro = (VOICES[vn], it, 1.0)
        lines = [(VOICES[plan[sp]], t, speed) for sp, t in s["lines"]]
        jobs.append((intro, lines))
    return jobs


def cmd_audio(a):
    secs, title = need_script(a)
    over = {}
    for kv in a.voice or []:
        k, _, v = kv.partition("=")
        if not v:
            k, v = "旁白", k
        if v not in VOICES:
            raise hk.UserError(f"没有「{v}」，可选：{'、'.join(VOICES)}")
        over[k.strip()] = v.strip()
    plan = voice_plan(secs, over)
    speed = max(0.7, min(1.3, a.speed))
    repeat = max(1, min(3, a.repeat))
    jobs = tts_jobs(secs, plan, a.intro, speed)
    root = out_root(a)
    cache = root / ".音频缓存"
    uniq = list(dict.fromkeys(j for intro, lines in jobs for j in ([intro] if intro else []) + lines))
    todo = [j for j in uniq if not pay.cached(cache, j[0], f"{j[2]:.2f}", j[1]).exists()]
    chars = sum(len(j[1]) for j in todo)
    words_n = sum(section_words(s) for s in secs)
    est = (words_n / (150 * speed) * 60) * repeat + len(secs) * (a.read_time + a.answer_time + 4)
    vlist = "，".join(f"{sp or '旁白'}→{v}" for sp, v in plan.items())
    if not todo:
        print("这些句子都念过（有缓存），不用再调接口，不扣费。")
    elif not pay.quote(f"听力音频《{title}》：{len(secs)} 段、{words_n} 词，每段念 {repeat} 遍，{speed:g} 倍速，{vlist}，"
                       f"全长约 {pay.mmss(est)}", chars * UNIT,
                       f"原文 {chars} 个字符（{len(todo)} 句，如：{todo[0][1][:50]}…）", a.yes,
                       note=f"按字符计费（英文字母、空格都算），每千字符约 ¥{UNIT * 1000:.2f}；念第二遍不另收钱"):
        return 0
    key = before = None
    if todo:
        key, before = pay.begin(chars * UNIT)
        cache.mkdir(parents=True, exist_ok=True)
        done = [0]

        def one(j):
            vid, text, sp = j
            pay.cached(cache, vid, f"{sp:.2f}", text).write_bytes(pay.tts(MODEL, vid, text, key, speed=sp))
            done[0] += 1
            if done[0] % 5 == 0 or done[0] == len(todo):
                print(f"  念好 {done[0]}/{len(todo)} 句", flush=True)
        try:
            with ThreadPoolExecutor(4) as ex:
                list(ex.map(one, todo))
        except hk.UserError as e:
            n = sum(pay.cached(cache, j[0], f"{j[2]:.2f}", j[1]).exists() for j in todo)
            raise hk.UserError(f"{e}。已经念好的 {n} 句存着了，重跑同一条命令只补没念的") from None

    def clip(j):
        return pay.to_pcm(pay.cached(cache, j[0], f"{j[2]:.2f}", j[1]))
    buf, marks = bytearray(pay.silence(2.0)), []
    for (intro, lines), s in zip(jobs, secs):
        marks.append((s["title"], pay.seconds(bytes(buf))))
        if intro:
            buf += clip(intro) + pay.silence(a.read_time if s["qs"] else 1.0)
        for r in range(repeat):
            last = None
            for (vid, text, sp), (who, _) in zip(lines, s["lines"]):
                if last is not None:
                    buf += pay.silence(0.7 if who != last else 0.35)
                buf += clip((vid, text, sp))
                last = who
            buf += pay.silence(a.between if r < repeat - 1 else (a.answer_time if s["qs"] else 2.0))
    d = root / title
    d.mkdir(parents=True, exist_ok=True)
    mp3 = pay.write_mp3(bytes(buf), hk.new_path(d / f"{title}_听力音频.mp3"), bitrate="96k",
                        af="loudnorm=I=-16:TP=-1.5:LRA=11", out_rate=44100)
    tab = hk.new_path(d / f"{title}_时间点.txt")
    tab.write_text("\n".join(f"{t}　{pay.mmss(x)}" for t, x in marks) + "\n", encoding="utf-8")
    print(f"做好了：{mp3}（{pay.mmss(pay.seconds(bytes(buf)))}）\n每段开始的时间：{tab}")
    print("请本人先听一遍：有没有念错、说话人的声音对不对、停的时间够不够答题。")
    if key:
        pay.finish(key, before)
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for mod, why in (("docx", "试题纸"),):
        try:
            __import__(mod)
            print(f"  {mod}：有（{why}）")
        except ImportError:
            print(f"  {mod}：没有（{why}用不了）")
    try:
        print(f"  音频工具：有（{Path(pay.ffmpeg()).name}）")
    except hk.UserError as e:
        print(f"  音频工具：{e}")
    print("Key：" + ("已配置" if pay.get_key() else "还没配（只有把原文念成听力音频这一步要）"))
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="lt.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def script(c):
        c.add_argument("script", help="听力原文：txt / md / docx")
        c.add_argument("--part", help="只要这几段：序号或标题，逗号隔开")
        c.add_argument("--title")
        c.add_argument("--out", help=f"放在哪个文件夹（默认「{OUT}」）")

    c = s.add_parser("check", help="查原文：段落、题目、难度、语速、时长")
    script(c)
    c = s.add_parser("paper", help="出试题纸、填空版、原文和答案（Word）")
    script(c)
    c.add_argument("--cloze", type=int, default=0, help="每隔几个实词挖一个空")
    c.add_argument("--blank", help="指定挖哪些词，逗号隔开")
    c = s.add_parser("drill", help="自己的听力音频：切句、每句重复、留跟读时间、放慢")
    c.add_argument("audio")
    c.add_argument("--repeat", type=int, default=3)
    c.add_argument("--gap", type=float, default=-1, help="每遍后停几秒（默认和这句一样长，方便跟读）")
    c.add_argument("--shadow", type=float, default=1.0, help="默认停顿 = 句长 × 这个数")
    c.add_argument("--slow", type=float, default=0, help="放慢，如 0.8")
    c.add_argument("--noise", type=float, default=-35)
    c.add_argument("--min-pause", type=float, default=0.35)
    c.add_argument("--title")
    c.add_argument("--out")
    c = s.add_parser("audio", help="把原文念成听力音频（要 Key）")
    script(c)
    c.add_argument("--voice", action="append", help="说话人=声音，如 M=英文男声2；只写声音名是旁白")
    c.add_argument("--speed", type=float, default=1.0)
    c.add_argument("--repeat", type=int, default=2)
    c.add_argument("--intro", choices=["cn", "en", "none"], default="cn", help="每段前报「请听第一段材料…」")
    c.add_argument("--read-time", type=float, default=5, help="报完题号后留几秒看题")
    c.add_argument("--between", type=float, default=3, help="两遍之间停几秒")
    c.add_argument("--answer-time", type=float, default=8, help="念完留几秒答题")
    c.add_argument("--yes", action="store_true")
    return hk.run(p, {"check": cmd_check, "paper": cmd_paper, "drill": cmd_drill, "audio": cmd_audio}, argv)


if __name__ == "__main__":
    sys.exit(main())
