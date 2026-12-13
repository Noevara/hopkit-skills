"""小说配音·有声书：本机分章节、标对白角色（免费）；按角色配不同的声音合成每章一个 mp3（收费，先报价）。
做过的句子存在缓存里，中断了重跑、改了几句再跑，都只配没做过的，不重复扣费。"""
from __future__ import annotations

import argparse
import concurrent.futures as cf
import csv
import hashlib
import json
import os
import platform
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
import uuid
import wave
from collections import Counter
from pathlib import Path

import hk_route as hk

BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
UA = "zhiyan-skill/1.0"
KINDS = (".txt", ".md", ".docx")
PRICE_DATE = "2026-11-05"
MODELS = {"turbo": ("MiniMax/speech-2.6-turbo", "快速", 0.0002), "hd": ("MiniMax/speech-2.6-hd", "高清", 0.00035)}
VOICES = [("audiobook_female_1", "女", "有声书女声，讲述感强"), ("presenter_male", "男", "男主持人，稳重"),
          ("female-yujie", "女", "御姐，成熟"), ("female-shaonv", "女", "少女，清亮"),
          ("male-qn-jingying", "男", "精英青年"), ("male-qn-qingse", "男", "青涩青年")]
DEFAULT = {"旁白": "audiobook_female_1", "对白": "presenter_male", "男": "male-qn-jingying", "女": "female-shaonv"}
CPM = 250                 # 中文每分钟大约念多少字
SEG = 400                 # 一次最多发多少字（同一个声音连着的几段合起来）
RATE = 24000
MAX_RUN = 200000          # 一次最多配多少字
GAP_LINE, GAP_TITLE = 0.35, 1.2
TAG = re.compile(r"^【([^】]{1,12})】")
CH_RE = re.compile(r"^\s*(?:#{1,3}\s*)?((?:第[零〇一二两三四五六七八九十百千万\d]{1,8}[章回节卷集部篇幕]|[Cc]hapter\s+\d+|序章|楔子|引子|尾声|后记|番外)[^\n]{0,30})\s*$")
QUOTE = re.compile(r"(“[^”]{1,400}”|「[^」]{1,400}」)")
VERB = r"(?:说|道|问|喊|叫|答|嚷|骂|吼|笑道|叹道|问道|答道|喝道)"
NOT_NAME = set("他她我你它这那谁众人大家对方有人一二三".replace("", " ").split()) | {
    "笑着", "低声", "大声", "轻声", "冷冷", "淡淡", "小声", "沉声", "缓缓", "喃喃", "忍不住", "连忙", "继续", "突然", "接着",
    "回头", "开口", "点头", "摇头", "然后", "于是", "只是", "不禁", "终于", "忽然", "随口", "立刻", "马上", "一边", "笑了笑",
    "叹了口气", "想了想", "顿了顿", "他们", "她们", "我们", "你们", "自己", "听到", "看着", "说着", "问他", "问她", "对他",
    "对她", "跟着", "也", "又", "还", "就", "便", "才", "都", "再"}


def ffmpeg():
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"内置的音视频工具没有准备好（{e}），请运行 doctor")


class Tmp:
    """临时目录用普通 mkdir 建：Windows 上 tempfile 建的目录在沙箱里可能进不去"""
    def __enter__(self):
        base = Path(tempfile.gettempdir())
        while True:
            self.d = base / f"zy-book-{uuid.uuid4().hex[:10]}"
            try:
                self.d.mkdir()
                return self.d
            except FileExistsError:
                continue

    def __exit__(self, *_):
        shutil.rmtree(self.d, ignore_errors=True)


def safe(s, n=24):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", s).strip("_.")[:n] or "章"


def spoken(s):
    """会念出来、要算钱的字：去掉标记和空白"""
    return re.sub(r"\s+", "", TAG.sub("", s.lstrip("# ")))


def minutes(chars):
    return chars / CPM


def dur(chars):
    m = minutes(chars)
    return f"{m / 60:.1f} 小时" if m >= 60 else f"{max(1, round(m))} 分钟"


# ---------------------------------------------------------------- 分章节、标角色（免费）

def chapters(text):
    lines = [x.rstrip() for x in text.replace("\r\n", "\n").replace("\r", "\n").split("\n")]
    out, cur = [], None
    for x in lines:
        m = CH_RE.match(x) if len(x.strip()) <= 40 else None
        if m:
            cur = [m[1].strip(), []]
            out.append(cur)
        elif x.strip():
            if cur is None:
                cur = ["开头", []]
                out.append(cur)
            cur[1].append(x.strip())
    if out and out[0][0] == "开头" and len(out) > 1 and sum(map(len, out[0][1])) < 60:
        out = out[1:]  # 第一章前面只有书名、作者这种短的，不念
    if len(out) <= 1:  # 没有章节标题：按 3000 字左右切
        paras = out[0][1] if out else []
        out, buf, n = [], [], 0
        for p in paras:
            buf.append(p)
            n += len(p)
            if n >= 3000:
                out.append([f"第{len(out) + 1}段", buf])
                buf, n = [], 0
        if buf:
            out.append([f"第{len(out) + 1}段", buf])
    return out


def names_in(paras):
    """在「说 / 道 / 问」前面出现过、全文出现 3 次以上的两三个字，当作人名候选"""
    c = Counter()
    for p in paras:
        for m in re.finditer(r"([一-龥]{2,3})(?=" + VERB + ")", p):
            w = m[1]
            for cand in (w, w[-2:]) if len(w) == 3 else (w,):
                if cand not in NOT_NAME and cand[0] not in "他她我你这那一也又还就便才都再在把被和与跟对向" \
                        and cand[-1] not in "地着了的声又也便就才都再着得说道问":
                    c[cand] += 1
                    break
    full = "".join(paras)
    names = [w for w, n in c.most_common(60) if full.count(w) >= 3][:40]
    # 「林黛玉」「黛玉」都在的，长的算一个人
    return [w for w in names if not any(w != v and w in v and c[v] >= c[w] / 3 for v in names)]


def who(before, after, names):
    """对白前后文里离得最近的人名；只有他 / 她的标成 男 / 女；都没有的标 对白"""
    best = None
    for n in names:
        i = before.rfind(n)
        if i >= 0 and len(before) - i <= 30:
            d = len(before) - i
            if best is None or d < best[0]:
                best = (d, n)
        j = after.find(n)
        if 0 <= j <= 12:
            if best is None or j < best[0]:
                best = (j, n)
    if best:
        return best[1]
    tail, head = before[-8:], after[:6]
    if re.search(r"她" + r"[一-龥]{0,4}" + VERB, tail + "|" + head) or head.startswith("她"):
        return "女"
    if re.search(r"他" + r"[一-龥]{0,4}" + VERB, tail + "|" + head) or head.startswith("他"):
        return "男"
    return "对白"


def tag_para(p, names):
    """一段拆成几行：叙述的原样，引号里的对白单独一行，前面标【角色】"""
    parts = QUOTE.split(p)
    if len(parts) == 1:
        return [p]
    out = []
    for i, s in enumerate(parts):
        if not s.strip():
            continue
        if i % 2:
            before = "".join(parts[:i])
            after = "".join(parts[i + 1:])
            out.append(f"【{who(before, after, names)}】{s}")
        else:
            out.append(s.strip())
    return out


def cmd_plan(a):
    f = hk.need_file(a.book, *KINDS).resolve()
    text = hk.read_text(f)
    chs = chapters(text)
    if not chs:
        raise hk.UserError("文件里没有文字")
    names = [] if a.single else names_in([p for _, ps in chs for p in ps])
    proj = hk.new_path(f.with_name(safe(f.stem, 30) + "_有声书")) if not a.out else Path(a.out).expanduser()
    if proj.exists() and any(proj.iterdir()):
        raise hk.UserError(f"{proj} 已经有东西了，换个 --out")
    (proj / "章节").mkdir(parents=True, exist_ok=True)
    roles = Counter()
    total = 0
    for i, (title, paras) in enumerate(chs, 1):
        lines = [f"# {title}"] if title != "开头" else []
        for p in paras:
            lines += tag_para(p, names) if not a.single else [p]
        for x in lines:
            m = TAG.match(x)
            if m:
                roles[m[1]] += len(spoken(x))
        total += sum(len(spoken(x)) for x in lines)
        (proj / "章节" / f"{i:03d}_{safe(title)}.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    write_roles(proj, roles, a.single, text)
    (proj / "读音.txt").write_text("# 念错的字在这里改，一行一个：原文 => 念法（例：AI => 诶爱、重庆 => 崇庆）\n", encoding="utf-8")
    print(f"《{f.stem}》：{len(chs)} 章，约 {total} 字，念出来约 {dur(total)}")
    print(f"项目文件夹：{proj}")
    show_cost(total)
    if not a.single:
        top = "、".join(f"{r}（{n} 字）" for r, n in roles.most_common(12))
        print(f"对白里认出来的角色：{top or '没有'}")
        print("角色是程序按「XX说」猜的，会有错：打开 章节/ 里的 txt 改每行开头的【角色】；角色.md 里给每个角色挑声音。")
    print("下一步：make 项目文件夹 --chapters 1 --sample 先试听一小段（几分钱）")
    return 0


def gender(name, text):
    """名字后面 20 个字里「她」多还是「他」多，猜男女；差不多的返回 None"""
    she = he = 0
    for m in re.finditer(re.escape(name), text):
        w = text[m.end():m.end() + 20]
        she += w.count("她")
        he += w.count("他")
    if she >= 2 * he and she >= 2:
        return "女"
    if he >= 2 * she and he >= 2:
        return "男"
    return None


def write_roles(proj, roles, single, text=""):
    lines = ["# 每行一个：角色 = 音色。音色可选：" + "、".join(v for v, _, _ in VOICES),
             "# 旁白是叙述；对白是认不出谁说的话；男、女是只知道是「他」「她」说的。写 ? 的角色用「对白」的声音。", ""]
    lines += [f"旁白 = {DEFAULT['旁白']}"]
    if not single:
        lines += [f"对白 = {DEFAULT['对白']}", f"男 = {DEFAULT['男']}", f"女 = {DEFAULT['女']}"]
        pool = {"女": ["female-yujie", "female-shaonv"], "男": ["male-qn-jingying", "male-qn-qingse", "presenter_male"]}
        k = Counter()
        for r, n in roles.most_common(30):
            if r in DEFAULT:
                continue
            g = gender(r, text)
            if g:
                v = pool[g][k[g] % len(pool[g])]
                k[g] += 1
                lines.append(f"{r} = {v}    # {n} 字，按上下文猜是{g}的")
            else:
                lines.append(f"{r} = ?    # {n} 字")
    (proj / "角色.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def show_cost(chars):
    t, h = MODELS["turbo"], MODELS["hd"]
    print(f"全部配完：快速（{t[0]}）约 ¥{chars * t[2]:.2f}，高清约 ¥{chars * h[2]:.2f}（{PRICE_DATE} 的价格，按字数算）")


def cmd_voices(a):
    for v, g, d in VOICES:
        print(f"- {v}：{g}，{d}")
    print(f"价格：快速 ¥{MODELS['turbo'][2] * 1000:.2f}/千字（一小时约 ¥{MODELS['turbo'][2] * CPM * 60:.1f}），"
          f"高清 ¥{MODELS['hd'][2] * 1000:.2f}/千字（一小时约 ¥{MODELS['hd'][2] * CPM * 60:.1f}）。加 --hd 用高清")
    return 0


# ---------------------------------------------------------------- 配音（收费）

def read_roles(proj):
    p = proj / "角色.md"
    if not p.exists():
        raise hk.UserError(f"{proj} 不是 plan 做的项目文件夹（没有 角色.md）")
    ok = {v for v, _, _ in VOICES}
    m = {}
    for i, x in enumerate(p.read_text(encoding="utf-8").splitlines(), 1):
        x = x.split("#", 1)[0].strip()
        if not x:
            continue
        if "=" not in x:
            raise hk.UserError(f"角色.md 第 {i} 行写成 角色 = 音色")
        r, v = (s.strip() for s in x.split("=", 1))
        if v in ("", "?", "？"):
            continue
        if v not in ok:
            raise hk.UserError(f"角色.md 第 {i} 行：没有音色 {v}，可选：" + "、".join(x for x, _, _ in VOICES))
        m[r] = v
    m.setdefault("旁白", DEFAULT["旁白"])
    m.setdefault("对白", m["旁白"])
    return m


def read_fix(proj):
    p = proj / "读音.txt"
    out = []
    if p.exists():
        for x in p.read_text(encoding="utf-8").splitlines():
            if "=>" in x and not x.lstrip().startswith("#"):
                k, v = (s.strip() for s in x.split("=>", 1))
                if k:
                    out.append((k, v))
    return out


def pick(spec, n):
    if not spec or spec == "all":
        return list(range(1, n + 1))
    out = []
    for part in re.split(r"[,，\s]+", spec.strip()):
        m = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
        if not m:
            raise hk.UserError("--chapters 写成 1、1-5、1,3,8 或 all")
        a, b = int(m[1]), int(m[2] or m[1])
        out += list(range(a, b + 1))
    out = sorted({i for i in out if 1 <= i <= n})
    if not out:
        raise hk.UserError(f"一共只有 {n} 章")
    return out


def cut(text, n=SEG):
    """太长的按句号切开"""
    if len(text) <= n:
        return [text]
    out, buf = [], ""
    for s in re.findall(r"[^。！？!?；;\n]+[。！？!?；;”」]*|\n", text):
        if len(buf) + len(s) > n and buf:
            out.append(buf)
            buf = ""
        while len(s) > n:
            out.append(s[:n])
            s = s[n:]
        buf += s
    if buf.strip():
        out.append(buf)
    return out


def segments(path, roles, fix, single):
    """一章 → [(音色, 要念的字, 后面停多久)]：同一个声音连着的几行合成一次"""
    segs = []
    for x in path.read_text(encoding="utf-8").splitlines():
        if not x.strip():
            continue
        title = x.startswith("#")
        m = TAG.match(x)
        role = "旁白" if single or not m else m[1]
        voice = roles.get(role) or roles["对白"]
        t = TAG.sub("", x.lstrip("# ").strip()) if title else TAG.sub("", x).strip()
        for k, v in fix:
            t = t.replace(k, v)
        if not re.search(r"[一-龥A-Za-z0-9]", t):
            continue
        if title:
            segs.append([voice, t, GAP_TITLE])
        elif segs and segs[-1][0] == voice and segs[-1][2] == GAP_LINE and len(segs[-1][1]) + len(t) <= SEG:
            segs[-1][1] += "\n" + t
        else:
            segs.append([voice, t, GAP_LINE])
    out = []
    for v, t, g in segs:
        parts = cut(t)
        out += [(v, p, GAP_LINE if i < len(parts) - 1 else g) for i, p in enumerate(parts)]
    return out


def key_of(model, voice, text):
    return hashlib.sha256(f"{model}\n{voice}\n{text}".encode("utf-8")).hexdigest()[:24]


def get_key():
    for env in ("HOPKIT_API_KEY", "ZHIYAN_API_KEY"):
        if os.environ.get(env, "").strip():
            return os.environ[env].strip()
    try:
        return (Path.home() / ".hopkit" / "api_key").read_text(encoding="utf-8").strip()
    except OSError:
        return ""


def need_key():
    k = get_key()
    if not k:
        raise hk.UserError(f"配音要 Hopkit 的 Key：到 {hk.SIGNUP} 免费注册（新用户送 ¥1 试用），再按 SKILL.md「首次使用」保存")
    return k


class Stop(Exception):
    pass


def synth(model, voice, text, key):
    body = json.dumps({"model": model, "input": text, "voice": voice}).encode("utf-8")
    last = None
    for wait in (0, 5, 15):
        time.sleep(wait)
        req = urllib.request.Request(BASE_URL + "/audio/speech", data=body, method="POST",
                                     headers={"Content-Type": "application/json", "Authorization": f"Bearer {key}", "User-Agent": UA})
        try:
            with urllib.request.urlopen(req, timeout=120) as r:
                data = r.read()
            if len(data) < 512 or data[:1] in (b"{", b"<"):
                raise Stop("返回的不是音频：" + data[:120].decode("utf-8", "replace"))
            return data
        except urllib.error.HTTPError as e:
            msg = e.read()[:300].decode("utf-8", "replace")
            if e.code == 401:
                raise Stop("Key 无效或已删除，请本人重新复制后保存") from None
            if e.code == 402 or "quota" in msg.lower() or "余额" in msg:
                raise Stop("余额不够了，请本人到 https://hopkit.ai 充值；做好的部分已经存下，充值后重跑同一条命令接着做") from None
            if e.code in (429, 500, 502, 503, 504):
                last = f"接口返回 {e.code}"
                continue
            raise Stop(f"配音失败（{e.code}）：{msg}") from None
        except (TimeoutError, socket.timeout, urllib.error.URLError) as e:
            last = getattr(e, "reason", e)
    raise Stop(f"连续 3 次没成功（{last}）；做好的部分已经存下，稍后重跑同一条命令接着做")


def to_pcm(ff, data, tmp):
    raw = tmp / f"r{uuid.uuid4().hex[:8]}.bin"
    raw.write_bytes(data)
    af = ("silenceremove=start_periods=1:start_threshold=-50dB:start_silence=0.05,"
          "areverse,silenceremove=start_periods=1:start_threshold=-50dB:start_silence=0.08,areverse")
    r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-i", str(raw), "-af", af, "-ac", "1", "-ar", str(RATE),
                        "-f", "s16le", "-"], capture_output=True)
    raw.unlink(missing_ok=True)
    if r.returncode != 0:
        raise hk.UserError("配音文件转换失败：" + r.stderr.decode("utf-8", "replace")[:200])
    return r.stdout


def log_cost(proj, chapter, model, voice, chars):
    p = proj / "costs.csv"
    new = not p.exists()
    with p.open("a", encoding="utf-8-sig" if new else "utf-8", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["时间", "章节", "模型", "音色", "字数", "预估费用(元)"])
        w.writerow([time.strftime("%Y-%m-%d %H:%M:%S"), chapter, model, voice, chars, f"{chars * unit_of(model):.4f}"])


def unit_of(model):
    return next(u for m, _, u in MODELS.values() if m == model)


def build(ff, proj, name, segs, cache, out, title, album):
    with Tmp() as tmp:
        pcm = tmp / "all.wav"
        with wave.open(str(pcm), "wb") as w:
            w.setnchannels(1)
            w.setsampwidth(2)
            w.setframerate(RATE)
            w.writeframes(b"\0\0" * int(RATE * 0.5))
            for _, _, gap, k in segs:
                w.writeframes(to_pcm(ff, (cache / f"{k}.mp3").read_bytes(), tmp))
                w.writeframes(b"\0\0" * int(RATE * gap))
        part = tmp / "out.mp3"
        r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-y", "-i", str(pcm), "-af", "loudnorm=I=-18:TP=-1.5:LRA=11",
                            "-ar", "44100", "-ac", "1", "-c:a", "libmp3lame", "-b:a", "64k", "-metadata", f"title={title}",
                            "-metadata", f"album={album}", str(part)], capture_output=True, text=True, encoding="utf-8", errors="replace")
        if r.returncode != 0 or not part.exists():
            raise hk.UserError(f"合成 mp3 失败：{(r.stderr or '').strip()[-300:]}")
        shutil.move(str(part), out)


def cmd_make(a):
    proj = Path(a.project).expanduser().resolve()
    if not (proj / "章节").is_dir():
        raise hk.UserError(f"{proj} 不是 plan 做的项目文件夹：先运行 plan 小说.txt")
    files = sorted((proj / "章节").glob("*.txt"))
    if not files:
        raise hk.UserError("章节/ 里没有 txt")
    roles = read_roles(proj)
    if a.voice:
        if a.voice not in {v for v, _, _ in VOICES}:
            raise hk.UserError("没有这个音色，运行 voices 看可选的")
        roles["旁白"] = a.voice
    fix = read_fix(proj)
    model, mname, unit = MODELS["hd" if a.hd else "turbo"]
    picked = pick(a.chapters, len(files)) if not a.sample else pick(a.chapters or "1", len(files))[:1]
    cache = proj / ".cache"
    cache.mkdir(exist_ok=True)
    jobs = []
    for i in picked:
        segs = [(v, t, g, key_of(model, v, t)) for v, t, g in segments(files[i - 1], roles, fix, a.single)]
        if a.sample:
            keep, n = [], 0
            for s in segs:
                if n >= a.sample_chars:
                    break
                keep.append(s)
                n += len(spoken(s[1]))
            segs = keep
        jobs.append((i, files[i - 1], segs))
    allsegs = [s for _, _, ss in jobs for s in ss]
    todo = {s[3]: s for s in allsegs if not (cache / f"{s[3]}.mp3").exists()}
    chars = sum(len(spoken(t)) for _, t, _, _ in todo.values())
    done_chars = sum(len(spoken(s[1])) for s in allsegs) - chars
    cost = chars * unit
    used_v = Counter(s[0] for s in allsegs)
    what = (f"试听：第 {picked[0]} 章开头约 {a.sample_chars} 字" if a.sample
            else f"第 {a.chapters} 章，共 {len(jobs)} 章" if a.chapters and a.chapters != "all" else f"全部 {len(jobs)} 章")
    print(f"要做：{what}，{len(allsegs)} 段，念出来约 {dur(chars + done_chars)}")
    print(f"声音：{mname}（{model}）" + "；".join(f"{v}（{n} 段）" for v, n in used_v.most_common()))
    if done_chars:
        print(f"其中 {done_chars} 字之前配过，直接用，不再扣费")
    if chars:
        print(f"要配 {chars} 字，费用约 ¥{cost:.2f}（¥{unit * 1000:.2f}/千字，{PRICE_DATE} 的价格；实际以扣费为准）")
        print("会发给 Hopkit 接口的：上面这些章节的文字（一段一段发），不发别的")
    else:
        print("都配过了，不扣费，直接拼成 mp3")
    if chars > MAX_RUN:
        raise hk.UserError(f"一次最多配 {MAX_RUN // 10000} 万字，用 --chapters 分几次（例如 --chapters 1-20）")
    if chars and not a.yes:
        print("\n还没有发送，也没有扣费。把上面的费用告诉用户，同意后在原命令后面加 --yes 再运行。")
        if not get_key():
            print(f"还没有 Key：先到 {hk.SIGNUP} 免费注册 Hopkit（新用户送 ¥1 试用），再按 SKILL.md「首次使用」保存。")
        return 0
    ff = ffmpeg()
    spent_note = ""
    if chars:
        key = need_key()
        import zhiyan_cost
        before = zhiyan_cost.account(BASE_URL, key)
        if before and before["balance"] < cost:
            raise hk.UserError(f"余额约 ¥{before['balance']:.2f}，不够这次的约 ¥{cost:.2f}，请本人充值，或用 --chapters 少配几章。没有扣费")
        chap_of = {s[3]: i for i, _, ss in jobs for s in ss}
        items = list(todo.values())
        print(f"配音中（{len(items)} 段）……", flush=True)
        err, n_ok = None, 0

        def one(s):
            data = synth(model, s[0], s[1], key)
            tmp = cache / f"{s[3]}.part"
            tmp.write_bytes(data)
            tmp.replace(cache / f"{s[3]}.mp3")
            log_cost(proj, chap_of[s[3]], model, s[0], len(spoken(s[1])))
            return s

        with cf.ThreadPoolExecutor(4) as ex:
            futs = [ex.submit(one, s) for s in items]
            for f in cf.as_completed(futs):
                try:
                    f.result()
                    n_ok += 1
                    if n_ok % 20 == 0:
                        print(f"  {n_ok}/{len(items)}", flush=True)
                except Stop as e:
                    err = err or str(e)
                    for g in futs:
                        g.cancel()
        used = zhiyan_cost.spent(BASE_URL, key, before)
        spent_note = (("实际花费不到 ¥0.01" if used < 0.01 else f"实际花费约 ¥{used:.2f}") if used is not None
                      else "实际花费请到控制台的「使用日志」看")
        if err:
            print(spent_note + f"（配好 {n_ok} 段，每段记在 costs.csv）")
            raise hk.UserError(err)
    out_dir = proj / "mp3"
    out_dir.mkdir(exist_ok=True)
    album = proj.name.removesuffix("_有声书")
    made = []
    for i, f, segs in jobs:
        if not segs:
            continue
        title = f.stem.split("_", 1)[-1]
        out = hk.new_path(proj / "试听.mp3") if a.sample else out_dir / f"{f.stem}.mp3"
        build(ff, proj, f.stem, segs, cache, out, title, album)
        made.append(out)
        print(f"  写好了：{out.name}", flush=True)
    if spent_note:
        print(spent_note)
    print(f"放在：{made[0].parent if made else out_dir}")
    print("请本人从头听一遍：角色声音对不对、有没有念错的字。念错的写进 读音.txt，角色错了改 章节/ 里的【角色】，"
          "重跑同一条命令，只重配改过的句子。")
    print("发到网上要标「AI 配音」；小说要是自己写的，或者拿到了作者授权的。")
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ff = ffmpeg()
    enc = subprocess.run([ff, "-hide_banner", "-encoders"], capture_output=True, text=True, encoding="utf-8", errors="replace").stdout
    print(f"音视频工具：{'有' if 'libmp3lame' in enc else '有，但不能出 mp3'}")
    k = get_key()
    print(f"Key：{'已保存（' + k[:6] + '…，' + str(len(k)) + ' 位）' if k else '还没有（分章节、标角色不用 Key，配音要）'}")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="audiobook.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("plan", help="分章节、标对白角色，建项目文件夹（免费）")
    c.add_argument("book"); c.add_argument("--single", action="store_true"); c.add_argument("--out")
    s.add_parser("voices", help="能用的声音和价格")
    c = s.add_parser("make", help="配音，每章一个 mp3（收费，先报价）")
    c.add_argument("project"); c.add_argument("--chapters"); c.add_argument("--hd", action="store_true")
    c.add_argument("--voice"); c.add_argument("--single", action="store_true")
    c.add_argument("--sample", action="store_true"); c.add_argument("--sample-chars", type=int, default=150)
    c.add_argument("--yes", action="store_true")
    return hk.run(p, {"plan": cmd_plan, "voices": cmd_voices, "make": cmd_make}, argv)


if __name__ == "__main__":
    sys.exit(main())
