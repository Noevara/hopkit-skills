#!/usr/bin/env python3
"""zhiyan-voiceover：文案转配音（系统音色或本人克隆的声音），出 mp3 / wav 和字幕。

子命令：
  doctor                  检查音频工具、密钥、余额、IP 档案里的配音设置
  voices [--sample]       列出候选音色（含「我的声音」）；--sample 各配一句试听（收费，几分钱）
  consent                 录音时要念的授权声明和录音要求
  clone  录音             用本人录音创建克隆音色（¥1/个）：不加 --confirm 只检查录音、报价；编号记进 IP档案/voice.md
  delete                  删除本人的克隆音色（不收费）：不加 --confirm 只说明
  plan   内容包或文稿     写配音稿 audio/配音稿.md（一句一行，可写念法、停顿），并核对
  check  内容包           只核对配音稿
  say    内容包           配音：不加 --confirm 只报价；改过的句子才重配；出 audio/配音.mp3、配音.wav、字幕.srt
  status 内容包           做到哪一步、花了多少
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import os
import re
import socket
import subprocess
import sys
import urllib.error
import urllib.request
import uuid
import wave
from contextlib import contextmanager
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import sv_render as sr  # noqa: E402
import sv_story as ss  # noqa: E402
import sv_tts as st  # noqa: E402
import zy_media as zm  # noqa: E402
import zy_spend as sp  # noqa: E402

SKILL = "zhiyan-voiceover"
AUDIO_DIR = "audio"
SCRIPT = "配音稿.md"
TTS_DIR = "tts"
SAMPLE_DIR = "配音试听"
SETTINGS = "settings.json"
OUT_MP3, OUT_WAV, OUT_SRT = "配音.mp3", "配音.wav", "字幕.srt"
STEP_TTS, STEP_SAMPLE, STEP_CLONE, STEP_DELETE = "配音", "试听", "克隆音色", "删除音色"

# 克隆音色（平台的声音克隆渠道）。售价待定时以平台实际扣费为准
CLONE_MODEL = "voice-clone"
CLONE_TTS = "voice-clone-tts"
CLONE_DELETE = "voice-clone-delete"
CLONE_PRICE = 1.0          # ¥/个
CLONE_UNIT = 0.0006        # ¥/字
CLONE_MAX = 2000           # 一次最多字数
CLONE_PRICE_DATE = "2026-10-30"
MINE = {"我的声音", "本人", "mine", "clone", "我的"}
VOICE_ID = re.compile(r"cosyvoice-[a-z0-9.]+(?:-[a-z0-9.]+)*-zy-[0-9a-f]{32}")
CLONE_MIN, CLONE_OK, CLONE_CUT = 8.0, 10.0, 20.0   # 录音最短、建议最短、截取长度（秒）

GAP = 0.25          # 句子之间
PARA_GAP = 0.6      # 段落之间（配音稿里空一行）
PAUSE = 1.0         # 【停顿】
HEAD_PAD, TAIL_PAD = 0.3, 0.5
PAUSE_RE = re.compile(r"^[【\[]\s*(?:停顿|停|pause)\s*([\d.]+)?\s*(?:秒|s)?\s*[】\]]$", re.I)
URL_RE = re.compile(r"https?://|www\.", re.I)
ACRONYM = re.compile(r"(?<![A-Za-z])[A-Z][A-Z0-9]{1,6}(?![A-Za-z])")
COMMON_ACRONYMS = {"AI", "APP", "PPT", "PDF", "OK", "VS", "PK", "CEO", "GPT", "PS", "ID", "DIY", "UP", "VIP", "TV"}
READING = re.compile(r"^\s*[-*]?\s*[「“\"]?(.+?)[」”\"]?\s*(?:读作|读成|念作|念成|=>)\s*[「“\"]?(.+?)[」”\"]?\s*$")
VOICE_MD = """# 配音设置

<!-- 配音、口播视频类技能读这里。没有克隆音色的，用系统音色就行。只能克隆本人的声音。 -->

## 音色

- 系统音色：（留空时由配音技能推荐）
- 本人克隆音色编号：（可选，克隆完成后填）

## 语速和语气

- 语速：1.0
- 语气：【待填写：如「平稳」「轻快」「像聊天」】

## 读法

- 【待填写：容易读错的词怎么读，如「RAG 读作 R-A-G」】
"""
CLONE_LINE = re.compile(r"^(\s*[-*]\s*本人克隆音色编号\s*[：:]).*$", re.M)
CLONE_EMPTY = "（可选，克隆完成后填）"
READ_TEXT = "接下来我用平时说话的语气读一段：今天想和大家聊一个很多人都遇到过的问题。其实答案没有那么复杂，我们一步一步来看。"


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def need_key() -> str:
    key = sp.resolve_key()
    if not key:
        raise zm.UserError("没找到 Hopkit 密钥：先让 Codex、Claude Code 或 OpenCode 接入 Hopkit，或设置环境变量 ZHIYAN_API_KEY")
    return key


def show_balance(info: dict | None) -> None:
    if info:
        where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
        print(f"  {where}约 {sp.money(info['balance'])}")


def report_spent(key: str, info: dict | None, led: sp.Ledger, expect: bool) -> None:
    used = sp.spent(sp.BASE_URL, key, info, expect=expect)
    if used is not None:
        print(f"这次实际扣费 {sp.money(used)}（按平台记账）。")
    ok, to = led.total()
    print(f"累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "") + f"，明细在 {led.path}。")


def yuan(x: float) -> str:
    return sp.money(x) if x >= 0.01 else "不到 ¥0.01"


def mask(vid: str) -> str:
    return vid[:-28] + "…" + vid[-4:] if len(vid) > 40 else vid


# ---------------------------------------------------------------- IP 档案里的配音设置

def try_workspace(given: str | None, pack: Path | None = None) -> Path | None:
    if given:
        return zm.find_workspace(given)
    if pack is not None:
        return zm.find_workspace_of_pack(pack)
    try:
        return zm.find_workspace()
    except zm.UserError:
        return None


def voice_md(ws: Path | None) -> Path | None:
    return zm.profile_dir(ws) / "voice.md" if ws else None


def read_voice_md(ws: Path | None) -> str:
    p = voice_md(ws)
    return zm.strip_comments(p.read_text(encoding="utf-8")) if p and p.exists() else ""


def field(text: str, name: str) -> str:
    m = re.search(rf"^\s*[-*]\s*{name}\s*[：:]\s*(.*)$", text, re.M)
    v = (m[1].strip() if m else "")
    return "" if not v or v[0] in "（(【" else v


def my_voice(ws: Path | None) -> str | None:
    m = re.search(r"本人克隆音色编号\s*[：:]\s*(" + VOICE_ID.pattern + ")", read_voice_md(ws))
    return m[1] if m else None


def profile_speed(ws: Path | None) -> float | None:
    try:
        return float(field(read_voice_md(ws), "语速"))
    except ValueError:
        return None


def readings(ws: Path | None) -> list[tuple[str, str]]:
    secs = zm.sections(read_voice_md(ws))
    block = zm.find_section(secs, "读法") or ""
    out = []
    for ln in block.splitlines():
        if "【待填写" in ln:
            continue
        m = READING.match(ln)
        if m and m[1].strip() and m[2].strip() and m[1].strip() != m[2].strip():
            out.append((m[1].strip(), m[2].strip()))
    return sorted(out, key=lambda x: -len(x[0]))


def set_my_voice(ws: Path, vid: str | None) -> Path:
    p = voice_md(ws)
    text = p.read_text(encoding="utf-8") if p.exists() else VOICE_MD
    if vid:
        val = f"{vid}（{dt.date.today():%Y-%m-%d} 创建；这串编号就是使用凭证，只给本人用，不要发给别人、不要贴到公开的地方）"
    else:
        val = CLONE_EMPTY
    if CLONE_LINE.search(text):
        text = CLONE_LINE.sub(lambda m: m[1] + val, text, count=1)
    elif re.search(r"^##\s*音色\s*$", text, re.M):
        text = re.sub(r"^(##\s*音色\s*\n)", lambda m: m[1] + f"\n- 本人克隆音色编号：{val.strip()}\n", text, count=1, flags=re.M)
    else:
        text = text.rstrip() + f"\n\n## 音色\n\n- 本人克隆音色编号：{val.strip()}\n"
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(text, encoding="utf-8")
    return p


def nickname(ws: Path | None) -> str:
    p = zm.profile_dir(ws) / "profile.md" if ws else None
    if p and p.exists():
        v = field(zm.strip_comments(p.read_text(encoding="utf-8")), "称呼")
        if v and "待填写" not in v:
            return v
    return ""


# ---------------------------------------------------------------- 音色

def is_mine(spec: str | None) -> bool:
    return bool(spec) and (spec.strip() in MINE or bool(VOICE_ID.fullmatch(spec.strip())))


def resolve_voice(spec: str, ws: Path | None) -> tuple[str, str]:
    """→ (模型, 音色)。「我的声音」取 voice.md 里的克隆音色编号。"""
    spec = spec.strip()
    if VOICE_ID.fullmatch(spec):
        return CLONE_TTS, spec
    if spec in MINE:
        vid = my_voice(ws)
        if not vid:
            where = voice_md(ws) or "IP档案/voice.md"
            raise zm.UserError(f"还没有克隆音色（{where} 里没有编号）。先 consent 看授权声明怎么念，录好后 clone 创建（¥{CLONE_PRICE:.0f}）")
        return CLONE_TTS, vid
    try:
        return st.resolve(spec)
    except ValueError as e:
        raise zm.UserError(str(e)) from None


def describe(model: str, voice: str) -> str:
    return f"我的声音（克隆，{mask(voice)}）" if model == CLONE_TTS else st.describe(model, voice)


def unit(model: str) -> float:
    return CLONE_UNIT if model == CLONE_TTS else st.unit(model)


def max_chars(model: str) -> int:
    return CLONE_MAX if model == CLONE_TTS else st.max_chars(model)


def per_minute(model: str) -> float:
    return unit(model) * st.CPM


# ---------------------------------------------------------------- 内容包和配音稿

def pack_of(arg: str) -> Path:
    p = Path(arg).expanduser().resolve()
    if p.is_file() and p.parent.name == AUDIO_DIR:
        return p.parent.parent
    if p.is_dir() and p.name == AUDIO_DIR and (p / SCRIPT).exists():
        return p.parent
    return zm.resolve_pack(arg)


def audio_dir(pack: Path) -> Path:
    d = pack / AUDIO_DIR
    d.mkdir(exist_ok=True)
    return d


def load_settings(pack: Path) -> dict:
    f = pack / AUDIO_DIR / SETTINGS
    try:
        return json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}
    except ValueError:
        return {}


def save_settings(pack: Path, **kw) -> None:
    s = load_settings(pack)
    s.update({k: v for k, v in kw.items() if v is not None})
    (audio_dir(pack) / SETTINGS).write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")


def source_text(path: Path) -> tuple[str, list[list[str]]]:
    """文稿 → (标题, 段落[句子])。口播稿一行一句；文章按句号拆。"""
    text = zm.strip_comments(zm.read_doc(path))
    title, paras, cur = "", [], []
    for ln in text.splitlines():
        s = ln.strip()
        if not s or s.startswith("#") or re.match(r"^时长[：:]", s) or re.fullmatch(r"[-*_]{3,}", s):
            if s.startswith("# ") and not title:
                title = s[2:].strip()
            if cur:
                paras.append(cur)
                cur = []
            continue
        s = zm.strip_md(s).strip()
        s = re.sub(r"^\d+[.)、]\s+", "", s)
        s = zm._EMOJI.sub("", s).strip()
        for sent in zm._SENT_END.split(s):
            sent = sent.strip()
            if re.search(r"\w", sent):
                cur.append(sent)
    if cur:
        paras.append(cur)
    if not paras:
        raise zm.UserError(f"{path.name} 里没有可念的句子")
    return title or path.stem, paras


def apply_readings(sent: str, table: list[tuple[str, str]]) -> str:
    say = sent
    for word, read in table:
        say = say.replace(word, read)
    return say


SCRIPT_HELP = """<!--
一行一句，按行配音。可以直接改：
- 字幕和念法不一样时写「字幕 => 念法」：左边进字幕，右边是念的字。
  英文缩写：RAG 是什么？ => R A G 是什么？
  多音字换同音字：行长说了算。 => 航长说了算。
  单位、符号：浓度 5 mol/L。 => 浓度五摩尔每升。
- 空一行 = 段落之间停顿（约 0.6 秒）；单独一行【停顿】= 停 1 秒，【停顿 2】= 停 2 秒。
- 逗号结尾的行和下一行连起来念；想断开就改成句号。
- IP档案/voice.md「读法」里的词已经自动换好（=> 右边）。
改完运行 check；配音时只重配改过的句子。
-->"""


def write_script(path: Path, title: str, paras: list[list[str]], table: list[tuple[str, str]], src: str) -> int:
    out = [f"# 配音稿：{title}", "", f"<!-- 来源：{src} -->", SCRIPT_HELP, ""]
    n = 0
    for i, para in enumerate(paras):
        if i:
            out.append("")
        for s in para:
            say = apply_readings(s, table)
            out.append(f"{s} => {say}" if say != s else s)
            n += say != s
    path.write_text("\n".join(out) + "\n", encoding="utf-8")
    return n


def parse_script(path: Path) -> tuple[str, list[dict]]:
    """配音稿 → (标题, 条目)。条目：{"lines": [(字幕, 念法)…], "line_no": [...]} 或 {"pause": 秒}。"""
    if not path.exists():
        raise zm.UserError(f"还没有配音稿 {path}，先运行 plan")
    raw = path.read_text(encoding="utf-8")
    raw = re.sub(r"<!--.*?-->", lambda m: "\n" * m[0].count("\n"), raw, flags=re.S)
    title, items, cur, nos = path.stem, [], [], []
    gap_explicit, gap_para = 0.0, False

    def flush():
        nonlocal cur, nos
        if cur:
            items.append({"lines": cur, "line_no": nos})
            cur, nos = [], []

    def push_gap():
        nonlocal gap_explicit, gap_para
        if gap_explicit or gap_para:
            g = gap_explicit or PARA_GAP
            if items and "pause" in items[-1]:
                items[-1]["pause"] = max(items[-1]["pause"], g)
            elif items:
                items.append({"pause": g})
        gap_explicit, gap_para = 0.0, False

    for no, ln in enumerate(raw.splitlines(), 1):
        s = ln.strip()
        if s.startswith("# "):
            if title == path.stem:
                title = re.sub(r"^配音稿[：:]\s*", "", s[2:].strip()) or title
            flush()
            gap_para = True
            continue
        if not s or s.startswith("#"):
            flush()
            gap_para = gap_para or bool(items)
            continue
        m = PAUSE_RE.match(s)
        if m:
            flush()
            try:
                gap_explicit += float(m[1]) if m[1] else PAUSE
            except ValueError:
                gap_explicit += PAUSE
            continue
        push_gap()
        show, say = ss.split_say(s)
        cur.append((show, say))
        nos.append(no)
        if not say.rstrip().endswith(tuple(ss.JOIN_END)):
            flush()
    flush()
    while items and "pause" in items[-1]:
        items.pop()
    return title, items


def segments(items: list[dict], model: str, voice: str) -> list[dict]:
    out = []
    for it in items:
        if "pause" in it:
            continue
        say = ss.join_say([p[1] for p in it["lines"]])
        it["key"] = sp.fingerprint(model, voice, say)
        it["say"] = say
        out.append(it)
    return out


def tts_path(pack: Path, key: str) -> Path:
    return pack / AUDIO_DIR / TTS_DIR / f"{key}.wav"


def check_items(items: list[dict], model: str | None) -> list[tuple[str, str, str]]:
    found = []
    segs = [it for it in items if "pause" not in it]
    if not segs:
        found.append(("✗", "配音稿", "没有要念的句子"))
    acr = set()
    lim = max_chars(model) if model else None
    for it in items:
        if "pause" in it:
            if not 0 < it["pause"] <= 5:
                found.append(("✗", "停顿", f"停顿 {it['pause']:g} 秒，要在 0～5 秒之间"))
            continue
        where = f"第 {it['line_no'][0]} 行"
        say = ss.join_say([p[1] for p in it["lines"]])
        for show, s in it["lines"]:
            if not s:
                found.append(("✗", where, f"「{show[:16]}」=> 右边是空的"))
            if not show:
                found.append(("✗", where, "=> 左边（字幕）是空的"))
        if lim and len(say) > lim:
            found.append(("✗", where, f"连着念的一段 {len(say)} 字，超过这个音色一次 {lim} 字的上限：中间的逗号改成句号"))
        if URL_RE.search(say):
            found.append(("⚠", where, "有网址，念出来很怪：写成「字幕 => 念法」，念的那边删掉或说「链接放在评论区」"))
        bad = sorted(set(ss.UNSPEAKABLE.findall(say)))
        if bad:
            found.append(("⚠", where, f"有 {' '.join(bad)} 之类的符号，可能被念出来或跳过：用 => 写念法"))
        for w in ACRONYM.findall(say):
            if w not in COMMON_ACRONYMS:
                acr.add(w)
    if acr:
        found.append(("·", "英文缩写", "、".join(sorted(acr)) + "：念法拿不准的先试听（voices --sample --text \"那一句\"），"
                      "要逐个字母念就写 => 加空格，如 R A G"))
    return found


def show_items(found: list[tuple[str, str, str]]) -> bool:
    for lv, where, msg in found:
        print(f"  {lv} {where}：{msg}")
    return not any(f[0] == "✗" for f in found)


# ---------------------------------------------------------------- 音频拼接

def read_frames(p: Path) -> bytes:
    with wave.open(str(p), "rb") as w:
        if w.getframerate() != st.RATE or w.getnchannels() != 1 or w.getsampwidth() != 2:
            raise zm.UserError(f"缓存的配音 {p.name} 格式不对，删掉它重配")
        return w.readframes(w.getnframes())


def silence(sec: float) -> bytes:
    return b"\x00\x00" * int(round(sec * st.RATE))


def assemble(pack: Path, items: list[dict], speed: float) -> tuple[float, list]:
    """把各段配音按顺序拼起来，段间加停顿；出 配音.wav / 配音.mp3 / 字幕.srt。返回 (秒数, 字幕)。"""
    ad = audio_dir(pack)
    ff = sr.ffmpeg_exe()
    buf = [silence(HEAD_PAD)]
    t = HEAD_PAD
    cues = []
    prev_seg = False
    for it in items:
        if "pause" in it:
            buf.append(silence(it["pause"]))
            t += it["pause"]
            prev_seg = False
            continue
        if prev_seg:
            buf.append(silence(GAP))
            t += GAP
        frames = read_frames(tts_path(pack, it["key"]))
        dur = len(frames) / 2 / st.RATE
        buf.append(frames)
        ws = [ss.weight(p[1]) for p in it["lines"]]
        a = t
        for (show, _), w in zip(it["lines"], ws):
            b = a + dur * w / sum(ws)
            cues.append((a, b, ss.wrap(show)))
            a = b
        t += dur
        prev_seg = True
    buf.append(silence(TAIL_PAD))
    t += TAIL_PAD
    raw = ad / (OUT_WAV + ".tmp.wav")
    with wave.open(str(raw), "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(st.RATE)
        w.writeframes(b"".join(buf))
    try:
        af = ["-af", f"atempo={speed:.3f}"] if abs(speed - 1) > 1e-3 else []
        for out, codec in ((OUT_WAV, ["-c:a", "pcm_s16le"]), (OUT_MP3, ["-c:a", "libmp3lame", "-b:a", "128k"])):
            r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-y", "-i", str(raw), *af, "-ac", "1",
                                "-ar", str(st.RATE), *codec, str(ad / out)], capture_output=True)
            if r.returncode != 0:
                raise zm.UserError(f"生成 {out} 失败：{r.stderr.decode('utf-8', 'replace')[:200]}")
    finally:
        raw.unlink(missing_ok=True)
    cues = [(a / speed, b / speed, lines) for a, b, lines in cues]
    (ad / OUT_SRT).write_text(sr.srt_text(cues), encoding="utf-8")
    return t / speed, cues


# ---------------------------------------------------------------- 平台请求（克隆、删除）

def request(path: str, body: bytes, ctype: str, key: str, timeout: int) -> dict:
    req = urllib.request.Request(sp.BASE_URL + path, data=body, method="POST", headers={
        "Content-Type": ctype, "Authorization": f"Bearer {key}", "User-Agent": sp.UA})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        msg = sp.error_text(e)
        if e.code in (502, 504) and ("超时" in msg or "<" in msg or not msg or "Gateway" in msg):
            raise sp.SpendError(f"模型服务响应超时（{e.code}）", sp.TIMEOUT) from None
        if e.code == 401:
            raise sp.SpendError(f"密钥无效或已过期（401，密钥取自{sp.KEY_FROM or '未知'}）") from None
        if e.code == 429:
            raise sp.SpendError("请求太频繁（429），等一分钟再试") from None
        if e.code == 402 or "quota" in msg.lower() or "余额" in msg:
            raise sp.SpendError("余额不足，请先充值") from None
        if e.code == 404 and ("model" in msg.lower() or "模型" in msg) and "音色" not in msg:
            raise sp.SpendError("平台还没有开通声音克隆（找不到模型），请联系客服") from None
        raise sp.SpendError(f"（{e.code}）{msg}") from None
    except (TimeoutError, socket.timeout):
        raise sp.SpendError(f"等了 {timeout} 秒没有返回", sp.TIMEOUT) from None
    except urllib.error.URLError as e:
        if isinstance(e.reason, (TimeoutError, socket.timeout)):
            raise sp.SpendError(f"等了 {timeout} 秒没有返回", sp.TIMEOUT) from None
        raise sp.SpendError(f"连不上模型服务：{e.reason}") from None
    except ValueError:
        raise sp.SpendError("模型服务返回的不是 JSON", sp.TIMEOUT) from None


def upload_clone(wav: bytes, key: str) -> str:
    b = "----zyvoice" + uuid.uuid4().hex
    body = (f"--{b}\r\nContent-Disposition: form-data; name=\"model\"\r\n\r\n{CLONE_MODEL}\r\n"
            f"--{b}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"sample.wav\"\r\n"
            f"Content-Type: audio/wav\r\n\r\n").encode() + wav + f"\r\n--{b}--\r\n".encode()
    d = request("/audio/transcriptions", body, f"multipart/form-data; boundary={b}", key, timeout=180)
    vid = str(d.get("text") or "").strip()
    if not VOICE_ID.fullmatch(vid):
        raise sp.SpendError(f"返回里没有音色编号：{json.dumps(d, ensure_ascii=False)[:120]}", sp.TIMEOUT)
    return vid


def delete_clone(vid: str, key: str) -> None:
    body = json.dumps({"model": CLONE_DELETE, "messages": [{"role": "user", "content": vid}]}).encode("utf-8")
    request("/chat/completions", body, "application/json", key, timeout=60)


def prepare_sample(src: Path, start: float, cut: float, out: Path) -> tuple[float, float]:
    """任意音频 / 视频 → 24kHz 单声道 16 位 WAV，去掉开头静音，截前 cut 秒。返回 (秒数, 平均音量 dB)。"""
    ff = sr.ffmpeg_exe()
    af = "silenceremove=start_periods=1:start_threshold=-45dB:start_silence=0.1"
    r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-y", "-ss", f"{start:.2f}", "-i", str(src), "-vn",
                        "-af", af, "-t", f"{cut:.2f}", "-ac", "1", "-ar", str(st.RATE), "-c:a", "pcm_s16le", str(out)],
                       capture_output=True)
    if r.returncode != 0 or not out.exists():
        raise zm.UserError(f"读不了这个录音（{src.name}）：{r.stderr.decode('utf-8', 'replace')[:160]}")
    sec = st.wav_seconds(out)
    r = subprocess.run([ff, "-hide_banner", "-i", str(out), "-af", "volumedetect", "-f", "null", "-"],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    m = re.search(r"mean_volume:\s*(-?[\d.]+) dB", r.stderr)
    return sec, float(m[1]) if m else 0.0


# ---------------------------------------------------------------- doctor / voices / consent

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    try:
        sr.ffmpeg_exe()
        print("  ✓ 音频工具可用（自带，不用另装 ffmpeg）")
    except sr.RenderError as e:
        ok = False
        print(f"  ✗ {e}")
    key = sp.resolve_key()
    if key:
        print(f"  ✓ Hopkit 密钥已配置（取自{sp.KEY_FROM}）")
        info = sp.account(sp.BASE_URL, key)
        if info:
            show_balance(info)
        else:
            print("  · 查不到余额：可能是网络不通。配音要联网，Codex 沙箱不让联网时请对命令申请提权")
    else:
        ok = False
        print("  ✗ 没找到 Hopkit 密钥（配音要用）")
    ws = try_workspace(a.workspace)
    vm = voice_md(ws)
    if not vm:
        print("  · 没找到 IP 档案：配音照样能做；要克隆本人声音、记住音色和读法，先用 zhiyan-ip-profile 建档")
    elif not vm.exists():
        print(f"  · {vm} 还没有：克隆或第一次配音后会自动建")
    else:
        text = read_voice_md(ws)
        vid = my_voice(ws)
        print(f"  ✓ 配音设置 {vm}")
        print(f"    系统音色：{field(text, '系统音色') or '未选'}；克隆音色：{mask(vid) if vid else '没有'}；"
              f"语速：{profile_speed(ws) or 1.0:g}；读法 {len(readings(ws))} 条")
    print(f"  · 价格：系统音色每分钟约 ¥{st.per_minute(st.CHEAP):.2f}–¥{st.per_minute(st.BEST):.2f}"
          f"（{st.PRICE_DATE}）；克隆本人声音 ¥{CLONE_PRICE:.0f}/个，用它配音每分钟约 ¥{per_minute(CLONE_TTS):.2f}"
          f"（{CLONE_PRICE_DATE}）；拼接、字幕 ¥0")
    print("结论：" + ("可以配音。" if ok else "先按上面的 ✗ 处理。"))
    return 0 if ok else 1


def cmd_voices(a) -> int:
    ws = try_workspace(a.workspace)
    vid = my_voice(ws)
    if not a.sample:
        print("候选音色（先试听再选；每分钟价格按约 250 字算）：")
        for i, (m, v) in enumerate(st.SHORTLIST, 1):
            print(f"  {i}. {st.describe(m, v)}  —— --voice {m}:{v}  每分钟约 ¥{st.per_minute(m):.2f}")
        if vid:
            print(f"  ★ 我的声音（克隆，{mask(vid)}）—— --voice 我的声音  每分钟约 ¥{per_minute(CLONE_TTS):.2f}")
        else:
            print(f"  ★ 我的声音：还没有。想用本人的声音，先 consent 看怎么录，再 clone 创建（¥{CLONE_PRICE:.0f}/个）")
        if a.all:
            print("全部系统音色：")
            for m, (name, _, lim, vs) in st.VOICE_MODELS.items():
                print(f"  {name}（{m}，每分钟约 ¥{st.per_minute(m):.2f}，一段最多 {lim} 字）："
                      + "、".join(f"{v}（{n}）" for v, n in vs))
        else:
            print("还有英文音色：加 --all 列出全部。")
        print("试听：voices --sample [--voice 模型:音色 / 我的声音 ...]，不写 --voice 就试听上面 6 个，合计约 "
              f"¥{sum(st.cost(m, len(st.SAMPLE_TEXT)) for m, _ in st.SHORTLIST):.2f}。")
        return 0
    picks = [resolve_voice(v, ws) for v in a.voice] if a.voice else list(st.SHORTLIST)
    text = (a.text or st.SAMPLE_TEXT).strip()
    folder = (zm.profile_dir(ws) if ws else Path.cwd()) / SAMPLE_DIR
    led = sp.Ledger(zm.profile_dir(ws) if ws else folder, SKILL)
    todo, have = [], []
    for m, v in picks:
        name = "我的声音" if m == CLONE_TTS else f"{zm.safe_name(st.VOICE_MODELS[m][0], 12)}-{v}"
        fp = sp.fingerprint(m, v, text)
        f = folder / f"{name}-{fp[:6]}.wav"
        (have if f.exists() else todo).append((m, v, f, fp))
    for m, v, f, _ in have:
        print(f"  已有：{f}（{describe(m, v)}）")
    if not todo:
        print("要试听的都已经有了，没有调用、没有扣费。")
        return 0
    hi = sum(unit(m) * len(text) for m, *_ in todo)
    print(f"试听句子：{text}（{len(text)} 字）")
    print(f"报价：{len(todo)} 个音色，合计约 {yuan(hi)}（以实际扣费为准）")
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    folder.mkdir(parents=True, exist_ok=True)
    ff = sr.ffmpeg_exe()
    made = 0
    for m, v, f, fp in todo:
        c = unit(m) * len(text)
        try:
            sec = st.to_wav(ff, st.synth(m, v, text, key), f)
        except sp.SpendError as e:
            led.add(STEP_SAMPLE, m, 1, c, e.status, "", fp, f"{mask(v)}：{e}")
            print(f"  ✗ {describe(m, v)}：{e}")
            continue
        led.add(STEP_SAMPLE, m, 1, c, sp.OK, os.path.relpath(f, led.path.parent), fp, mask(v))
        made += 1
        print(f"  ✓ {f}（{sec:.1f} 秒，{describe(m, v)}）")
    report_spent(key, info, led, made > 0)
    print("请本人逐个打开听，选一个告诉你；之后 say 用 --voice。")
    return 0 if made else 1


def statement(name: str) -> str:
    return f"我是{name or '（你的名字）'}，这是我本人的声音，我同意用它生成 AI 配音。"


def cmd_consent(a) -> int:
    ws = try_workspace(a.workspace)
    nick = nickname(ws).strip()
    given = (a.name or "").strip()
    if given in ("本人", "我", "你", "自己", "你的名字", "名字"):
        print(f"（--name「{given}」不是名字，没有用。声明里要念本人自己的名字或昵称）")
        given = ""
    name = given or nick
    if given and nick and given != nick:
        print(f"（IP 档案的称呼是「{nick}」，这次用了 --name「{given}」。声明里必须是录音的本人自己的名字，不能是别人的）")
    print("录一段 10～20 秒的录音，开头先念授权声明（必须是本人念，原话照念）：")
    print()
    print(f"  「{statement(name)}」")
    print()
    print("然后用平时说话的语气接着念一段，比如：")
    print(f"  「{READ_TEXT}」")
    print()
    print("录音要求：")
    print("  1. 只有本人一个人的声音，没有背景音乐、别人说话；安静的房间，手机离嘴 20～30 厘米。")
    print("  2. 先念授权声明，再念正文；一共 10～20 秒（超过 20 秒只取前 20 秒）。")
    print("  3. 用手机自带的录音（语音备忘录）就行，m4a、mp3、wav 都可以，视频文件也行（只取声音）。")
    print("  4. 只能录本人的声音。别人的声音（包括家人、明星、公开视频里的声音）一律不能克隆。")
    if not name:
        print("（IP 档案里没有称呼，声明里的「（你的名字）」换成本人的名字或昵称；也可以加 --name）")
    print(f"录好后：clone 录音文件。先只检查录音、报价（¥{CLONE_PRICE:.0f}），本人同意后加 --confirm 才创建；"
          "识别不到授权声明不会创建、不扣费。")
    return 0


# ---------------------------------------------------------------- clone / delete

def cmd_clone(a) -> int:
    ws = zm.find_workspace(a.workspace)
    pd = zm.profile_dir(ws)
    src = Path(a.audio).expanduser().resolve()
    if not src.is_file():
        raise zm.UserError(f"找不到录音文件：{a.audio}")
    old = my_voice(ws)
    if old and not a.replace:
        print(f"已经有克隆音色 {mask(old)}（记在 {voice_md(ws)}），一个人有一个就够了。")
        print("要用新录音重新克隆：加 --replace（新的建好后删掉旧的，再收 ¥1）；用旧的配音：say --voice 我的声音。")
        return 1
    led = sp.Ledger(pd, SKILL)
    with sr.work_tmp() as tmp:
        wav_path = tmp / "sample.wav"
        sec, vol = prepare_sample(src, a.start, CLONE_CUT, wav_path)
        print(f"录音：{src.name}，取{'从第 %g 秒起' % a.start if a.start else ''}前 {sec:.1f} 秒（去掉开头静音），平均音量 {vol:.0f} dB")
        if sec < CLONE_MIN:
            raise zm.UserError(f"录音只有 {sec:.1f} 秒，至少 {CLONE_MIN:.0f} 秒（10～20 秒最好）。重新录一段，先念授权声明再念正文")
        if vol < -45:
            raise zm.UserError("录音几乎没有声音，检查一下麦克风，离近一点重录")
        if sec < CLONE_OK:
            print(f"  ⚠ 不到 {CLONE_OK:.0f} 秒，能用，但 10～20 秒效果更好")
        if vol < -35:
            print("  ⚠ 声音偏小，克隆出来可能发虚；条件允许就离麦克风近一点重录")
        data = wav_path.read_bytes()
    fp = hashlib.sha256(data).hexdigest()[:16]
    last = led.last(fp)
    if last and last["状态"] == sp.TIMEOUT and not a.retry:
        print(f"✗ 这段录音上次克隆{last['状态']}（{last['时间']}），可能已经建好并扣费，不会自动重来。")
        print("请本人到 Hopkit 控制台「使用日志」看看有没有 voice-clone 的扣费；确认没建成再加 --retry。")
        return 3
    print(f"报价：创建 1 个克隆音色 ¥{CLONE_PRICE:.2f}（{CLONE_PRICE_DATE}，以实际扣费为准）；"
          f"之后用它配音每字 ¥{CLONE_UNIT}，一分钟约 ¥{per_minute(CLONE_TTS):.2f}。")
    print("  录音会发给平台识别授权声明并创建音色；平台不保存录音，只记识别出的文字。识别不到授权声明不创建、不扣费。")
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有上传，也没有扣费。请先确认：这是本人自己的声音、开头念了授权声明；"
              "再把报价告诉本人，本人同意后原命令加 --confirm 运行。")
        return 0
    if not sp.check(CLONE_PRICE, True, info):
        return 0
    print("上传并创建中（约 20 秒）…", flush=True)
    try:
        vid = upload_clone(data, key)
    except sp.SpendError as e:
        led.add(STEP_CLONE, CLONE_MODEL, 1, CLONE_PRICE, e.status, "", fp, str(e)[:120])
        print(f"✗ 没有建成：{e}")
        if "授权声明" in str(e):
            print(f"  请本人重录：开头清楚地念「{statement(nickname(ws))}」，再 clone。这次没有扣费。")
        elif e.status == sp.TIMEOUT:
            print("  可能已经建好并扣费。请本人到 Hopkit 控制台「使用日志」看看，不要直接重试。")
        return 1
    p = set_my_voice(ws, vid)
    led.add(STEP_CLONE, CLONE_MODEL, 1, CLONE_PRICE, sp.OK, os.path.relpath(p, led.path.parent), fp, mask(vid))
    print(f"✓ 克隆音色建好了：{mask(vid)}，完整编号记在 {p}。")
    print("  这串编号就是使用凭证：谁拿到都能用这个声音配音，不要发给别人、不要贴到公开的地方。")
    if old and old != vid:
        try:
            delete_clone(old, key)
            led.add(STEP_DELETE, CLONE_DELETE, 1, 0, sp.OK, "", sp.fingerprint(old), mask(old))
            print(f"  旧音色 {mask(old)} 已删除。")
        except sp.SpendError as e:
            print(f"  ⚠ 旧音色 {mask(old)} 没删掉（{e}），之后可以 delete --id 旧编号 再删一次。")
    report_spent(key, info, led, True)
    print("下一步：voices --sample --voice 我的声音 先试听一句（几厘钱），再 say 内容包 --voice 我的声音。")
    return 0


def cmd_delete(a) -> int:
    ws = try_workspace(a.workspace)
    vid = (a.id or "").strip() or my_voice(ws)
    if not vid:
        print("没有克隆音色，不用删。")
        return 0
    if not VOICE_ID.fullmatch(vid):
        raise zm.UserError("音色编号不对：要用 clone 时返回的那串（cosyvoice-…-zy-…）")
    print(f"要删除克隆音色 {mask(vid)}。删除后这个声音不能再配音，也不能恢复；已经配好的音频文件不受影响。不收费。")
    if not a.confirm:
        print("还没有删除。请本人确认后，原命令加 --confirm 运行。")
        return 0
    key = need_key()
    gone = False
    try:
        delete_clone(vid, key)
        gone = True
    except sp.SpendError as e:
        if "没有这个音色" in str(e) or "（404）" in str(e):
            print("平台那边已经没有这个音色了。")
            gone = True
        else:
            print(f"✗ 没删掉：{e}")
            return 1
    if gone and ws and my_voice(ws) == vid:
        set_my_voice(ws, None)
        print(f"已从 {voice_md(ws)} 去掉编号。")
    if ws:
        sp.Ledger(zm.profile_dir(ws), SKILL).add(STEP_DELETE, CLONE_DELETE, 1, 0, sp.OK, "", sp.fingerprint(vid), mask(vid))
    print(f"✓ 已删除 {mask(vid)}。想再用本人的声音，重新 consent → clone。")
    return 0


# ---------------------------------------------------------------- plan / check / say / status

def cmd_plan(a) -> int:
    p = Path(a.source).expanduser().resolve()
    if p.is_dir():
        pack = p
        src = Path(a.script).expanduser().resolve() if a.script else pack / ss.SCRIPT
        if not src.exists():
            raise zm.UserError(f"找不到口播稿 {src}。先用 zhiyan-talk-script 写口播稿（或 zhiyan-multi-platform 的「口播」版本），或用 --script 指定一份稿子")
    elif p.is_file():
        if p.name == SCRIPT:
            return cmd_check(a)
        src, pack = p, zm.resolve_pack(str(p))
    else:
        raise zm.UserError(f"找不到：{a.source}")
    out = audio_dir(pack) / SCRIPT
    ws = try_workspace(a.workspace, pack)
    if out.exists() and not a.force:
        print(f"配音稿已经有了：{out}（不覆盖，免得丢掉改过的念法）。要按原稿重写加 --force。下面是核对结果：")
        return check_and_report(pack, a, ws)
    title, paras = source_text(src)
    table = readings(ws)
    n = write_script(out, title, paras, table, os.path.relpath(src, pack) if src.is_relative_to(pack) else str(src))
    total = sum(len(x) for para in paras for x in para)
    print(f"写好配音稿：{out}（{len(paras)} 段、{sum(len(x) for x in paras)} 句、约 {total} 字，念出来约 "
          f"{ss.est_seconds(''.join(s for para in paras for s in para)) / 60:.1f} 分钟）")
    if table:
        print(f"  按 voice.md 的读法改了 {n} 句（=> 右边）")
    return check_and_report(pack, a, ws)


def check_and_report(pack: Path, a, ws: Path | None) -> int:
    _, items = parse_script(pack / AUDIO_DIR / SCRIPT)
    model = None
    spec = getattr(a, "voice", None) or load_settings(pack).get("spec")
    if spec:
        try:
            model = resolve_voice(spec, ws)[0]
        except zm.UserError:
            model = None
    found = check_items(items, model)
    if not found:
        print("核对：没发现问题。请本人看一遍配音稿（尤其英文、数字、多音字），没问题就 say。")
        return 0
    show_items(found)
    if any(f[0] == "✗" for f in found):
        print("有 ✗，改完配音稿再 check。")
        return 1
    print("没有 ✗。⚠ 和 · 请本人看一眼，要改就改配音稿；没问题就 say。")
    return 0


def cmd_check(a) -> int:
    pack = pack_of(a.source if hasattr(a, "source") else a.pack)
    return check_and_report(pack, a, try_workspace(a.workspace, pack))


def pick(pack: Path, ws: Path | None, given: str | None) -> tuple[str, str, str]:
    spec = given or load_settings(pack).get("spec") or field(read_voice_md(ws), "系统音色")
    if not spec:
        raise zm.UserError("还没选音色。先 voices 列出候选（voices --sample 试听），本人选定后 say 加 --voice 模型:音色"
                           "（或 --voice 我的声音）。刚报过价的：报价时的 --voice 也要带上，"
                           "即原命令加 --confirm（音色在 --confirm 配音后才记住）")
    m, v = resolve_voice(spec, ws)
    return m, v, ("我的声音" if m == CLONE_TTS else f"{m}:{v}")


def pick_speed(pack: Path, ws: Path | None, given: float | None) -> float:
    sp_ = given or load_settings(pack).get("speed") or profile_speed(ws) or 1.0
    if not 0.5 <= sp_ <= 2.0:
        raise zm.UserError(f"语速 {sp_:g} 不对，要在 0.5～2 之间（1.0 是正常，1.1 稍快）")
    return float(sp_)


def cmd_say(a) -> int:
    from concurrent.futures import ThreadPoolExecutor
    pack = pack_of(a.pack)
    ws = try_workspace(a.workspace, pack)
    model, voice, spec = pick(pack, ws, a.voice)
    speed = pick_speed(pack, ws, a.speed)
    title, items = parse_script(pack / AUDIO_DIR / SCRIPT)
    found = check_items(items, model)
    if any(f[0] == "✗" for f in found):
        show_items(found)
        print("配音稿有 ✗，改完再配音（没有调用、没有扣费）。")
        return 1
    segs = segments(items, model, voice)
    uniq = list({g["key"]: g for g in segs}.values())
    todo = [g for g in uniq if not tts_path(pack, g["key"]).exists()]
    chars = sum(len(g["say"]) for g in todo)
    led = sp.Ledger(pack, SKILL)
    print(f"音色：{describe(model, voice)}；语速 {speed:g}")
    old = load_settings(pack)
    if old.get("spec") and old["spec"] != spec:
        print(f"  · 换了音色（之前是 {old['spec']}），所有句子要按新音色重配")
    print(f"配音稿：{len(uniq)} 段；已有 {len(uniq) - len(todo)} 段，要配 {len(todo)} 段")
    if todo:
        for g in todo:
            last = led.last(g["key"])
            if last and last["状态"] == sp.TIMEOUT and not a.retry:
                print(f"✗ 「{g['say'][:16]}」上次{last['状态']}（{last['时间']}）。可能已经扣费，不会自动重来。")
                print("请本人到 Hopkit 控制台「使用日志」看看；确认要重配，原命令加 --retry。")
                return 3
        hi = unit(model) * chars
        print(f"报价：{chars} 字 × ¥{unit(model):.5f}/字 = {yuan(hi)}（以实际扣费为准）")
        key = need_key()
        info = sp.account(sp.BASE_URL, key)
        if not a.confirm:
            show_balance(info)
            print("还没有配音，也没有扣费。请把音色和报价告诉本人；本人同意后，原命令加 --confirm 运行。")
            return 0
        if not sp.check(hi, True, info):
            return 0
        save_settings(pack, spec=spec, speed=speed)
        (pack / AUDIO_DIR / TTS_DIR).mkdir(parents=True, exist_ok=True)
        ff = sr.ffmpeg_exe()

        def one(g):
            try:
                return g, st.to_wav(ff, st.synth(model, voice, g["say"], key), tts_path(pack, g["key"])), None
            except sp.SpendError as e:
                return g, 0.0, e

        made, fails, timeouts = 0, 0, 0
        # 克隆音色上游有频率上限，并发开小一点
        with ThreadPoolExecutor(max_workers=2 if model == CLONE_TTS else 4) as ex:
            for g, sec, err in ex.map(one, todo):
                c = unit(model) * len(g["say"])
                if err:
                    led.add(STEP_TTS, model, 1, c, err.status, "", g["key"], f"{spec}：{g['say'][:30]}｜{err}")
                    print(f"  ✗ 「{g['say'][:16]}」{err.status}：{err}")
                    fails += 1
                    timeouts += err.status == sp.TIMEOUT
                    continue
                led.add(STEP_TTS, model, 1, c, sp.OK, os.path.relpath(tts_path(pack, g["key"]), pack), g["key"],
                        f"{spec}：{g['say'][:30]}")
                made += 1
                print(f"  ✓ {sec:4.1f} 秒  {g['say'][:24]}", flush=True)
        report_spent(key, info, led, made > 0)
        if fails:
            print(f"有 {fails} 段没配好。" + ("超时的可能已经扣费，请本人看使用日志后决定是否 --retry。" if timeouts
                                          else "原命令再跑一次只补没配好的。"))
            return 1
    else:
        print("配音都有了，没有调用、没有扣费。")
    save_settings(pack, spec=spec, speed=speed)
    total, cues = assemble(pack, items, speed)
    ad = pack / AUDIO_DIR
    print(f"✓ {ad / OUT_MP3}（{total:.1f} 秒，{len(cues)} 条字幕）")
    print(f"  同时出了 {OUT_WAV}（剪辑软件用）和 {OUT_SRT}（字幕，剪映等可以直接导入）")
    print("请本人完整听一遍：哪个词念错了，在配音稿那一行写「字幕 => 念法」再 say（只重配那一句）；"
          "整体快慢用 --speed（不重新配音、不花钱）。发布时按平台要求标注「AI 合成配音」。")
    return 0


def cmd_status(a) -> int:
    pack = pack_of(a.pack)
    ws = try_workspace(a.workspace, pack)
    ad = pack / AUDIO_DIR
    print(f"内容包：{pack}")
    s = load_settings(pack)
    sc = ad / SCRIPT
    if not sc.exists():
        print("  1. 配音稿：还没有（plan）")
    else:
        _, items = parse_script(sc)
        print(f"  1. 配音稿：{sc.name}，{sum('pause' not in i for i in items)} 段")
        if s.get("spec"):
            try:
                m, v = resolve_voice(s["spec"], ws)
                segs = segments(items, m, v)
                left = [g for g in segs if not tts_path(pack, g["key"]).exists()]
                print(f"  2. 配音：{describe(m, v)}，语速 {s.get('speed', 1.0):g}；"
                      + (f"还有 {len(left)} 段没配（{sum(len(g['say']) for g in left)} 字）" if left else "都配好了"))
            except zm.UserError as e:
                print(f"  2. 配音：{e}")
        else:
            print("  2. 配音：还没选音色（voices → say --voice）")
    mp3 = ad / OUT_MP3
    if mp3.exists():
        fresh = sc.exists() and mp3.stat().st_mtime >= sc.stat().st_mtime
        print(f"  3. 成品：{mp3}（{sr.media_seconds(sr.ffmpeg_exe(), mp3):.1f} 秒）" + ("" if fresh else "；配音稿改过，要重新 say"))
    else:
        print("  3. 成品：还没有")
    led = sp.Ledger(pack, SKILL)
    ok, to = led.total()
    print(f"  花费：记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "") + f"（{led.path}）")
    return 0


# ---------------------------------------------------------------- 入口

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="voiceover.py", description="文案转配音、克隆本人声音")
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--workspace", help="自媒体工作区（放 IP档案 的文件夹，默认自动找）")
    sub = p.add_subparsers(dest="command", required=True)

    def cmd(name: str, help_: str) -> argparse.ArgumentParser:
        return sub.add_parser(name, help=help_, parents=[common])

    cmd("doctor", "检查环境、密钥、余额、配音设置")
    v = cmd("voices", "列出候选音色；--sample 试听（收费）")
    v.add_argument("--all", action="store_true", help="列出全部系统音色")
    v.add_argument("--sample", action="store_true", help="给音色各配一句试听")
    v.add_argument("--voice", action="append", help="模型:音色 或 我的声音，可写多次")
    v.add_argument("--text", help="试听用的句子")
    v.add_argument("--confirm", action="store_true")
    c = cmd("consent", "录音时要念的授权声明")
    c.add_argument("--name", help="声明里的名字（默认取 IP 档案的称呼）")
    c = cmd("clone", "用本人录音创建克隆音色（收费）")
    c.add_argument("audio", help="录音文件（m4a、mp3、wav、视频都行）")
    c.add_argument("--start", type=float, default=0.0, help="从第几秒开始取（默认 0）")
    c.add_argument("--replace", action="store_true", help="已有克隆音色时，换成这段录音的（旧的删掉）")
    c.add_argument("--confirm", action="store_true")
    c.add_argument("--retry", action="store_true", help="上次超时的，本人确认没建成后重来")
    d = cmd("delete", "删除本人的克隆音色（不收费）")
    d.add_argument("--id", help="要删的音色编号（默认 voice.md 里的）")
    d.add_argument("--confirm", action="store_true")
    q = cmd("plan", "写配音稿 audio/配音稿.md")
    q.add_argument("source", help="内容包文件夹（用口播稿），或一份文稿（md、txt、docx）")
    q.add_argument("--script", help="内容包里用这份稿子代替 platforms/talk-script.md")
    q.add_argument("--voice", help="打算用的音色（核对一次最多字数用）")
    q.add_argument("--force", action="store_true", help="覆盖已有的配音稿")
    q = cmd("check", "核对配音稿")
    q.add_argument("source", help="内容包文件夹（或 audio/配音稿.md）")
    q.add_argument("--voice")
    q = cmd("say", "配音（收费）")
    q.add_argument("pack", help="内容包文件夹（或 audio/配音稿.md）")
    q.add_argument("--voice", help="模型:音色 或 我的声音（第一次必填，之后沿用）")
    q.add_argument("--speed", type=float, help="语速 0.5–2，默认取 voice.md，1.0 正常")
    q.add_argument("--confirm", action="store_true")
    q.add_argument("--retry", action="store_true", help="上次超时的，本人确认后重配")
    q = cmd("status", "做到哪一步、花了多少")
    q.add_argument("pack")
    return p


def lock_dir(a) -> Path | None:
    """要花钱、会改账本的命令（加了 --confirm）锁住所在文件夹；其他命令不锁。"""
    if not getattr(a, "confirm", False):
        return None
    if a.command == "say":
        return audio_dir(pack_of(a.pack))
    if a.command in ("clone", "delete") or (a.command == "voices" and a.sample):
        ws = try_workspace(a.workspace)
        return zm.profile_dir(ws) if ws and zm.profile_dir(ws).is_dir() else Path.cwd()
    return None


@contextmanager
def single_run(folder: Path | None):
    """同一个文件夹同时只跑一个收费命令：上一个还没结束时再跑会重复配音、重复扣费。
    用系统文件锁，进程退出（包括被中断）自动释放，不会留下死锁。"""
    if folder is None:
        yield
        return
    f = open(folder / ".voiceover.lock", "a+b")
    try:
        if os.name == "nt":
            import msvcrt
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(f.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        f.close()
        raise zm.UserError("上一个配音命令还在运行（同一个文件夹）。等它结束、看完它的输出再决定要不要再跑；"
                           "这次没有调用、没有扣费。") from None
    try:
        yield
    finally:
        f.close()


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "voices": cmd_voices, "consent": cmd_consent, "clone": cmd_clone,
          "delete": cmd_delete, "plan": cmd_plan, "check": cmd_check, "say": cmd_say, "status": cmd_status}[a.command]
    try:
        with single_run(lock_dir(a)):
            return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1
    except sr.RenderError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\n已中断。配好的句子已缓存，再跑只补没配的。", file=sys.stderr)
        return 130


if __name__ == "__main__":
    sys.exit(main())
