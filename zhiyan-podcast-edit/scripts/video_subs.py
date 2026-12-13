"""会议视频自动剪辑：扫描录屏画面定出剪辑设置，Hopkit 按说话停顿逐段转写出 SRT，再一次完成剪辑和烧字幕。

  doctor      检查运行环境、Hopkit 密钥和转写模型（不扣费）
  join        分段录、重录的几个视频：按 分段.txt 各取一截，统一帧率和响度，切点挪进停顿，拼成一条，出接缝试听（不扣费）
  scan        看画面和声音，找幻灯片框、演示段、头尾，写出 剪辑设置.txt 和截图（本机分析，不扣费）
  transcribe  视频 / 录音转字幕（先报时长和费用；超过 ¥10 或余额不够时要加 --confirm 才转写）
  build       改了 校对表.txt 之后重新生成字幕（不调用转写，不扣费）
  burn        按 剪辑设置.txt 去头尾、剪段、剪静音、裁幻灯片、排演示段、定格、静音，烧进字幕，生成「视频名-字幕版.mp4」
  snap        从成片里抽几帧截图，检查排版和字幕
  points      口播：找说错重说、对照口播稿、标出插画面的位置，写出 剪辑要点.txt（不调用转写，不扣费）
  seams       把「剪掉」的切点挪进停顿，每个接缝导出前后 4 秒的试听（不扣费）

竖屏视频（或 scan --mode 口播）按口播模式：句间停顿 0.8 秒以上剪掉、字幕大字一行放在画面下方、重读词换色。

转写用 qwen3.8-omni-flash（关思考，便宜、不漏字）。每段几秒，字幕时间按段内字数分配，误差一般在 1 秒内。
转写结果可疑的段落（没字、字太少、重复、快得不正常、模型加了说明）再用 mimo-v2.5-asr 重转一次，
仍然可疑的列进 可疑段落.txt 请人对照视频听。

源文件在 _shared/video_subs.py，打包时复制进 zhiyan-video-subs、zhiyan-go-global、zhiyan-style-writer，不要在技能里单独改。
"""

from __future__ import annotations

import argparse
import base64
import hashlib
import json
import math
import os
import platform
import re
import shlex
import shutil
import subprocess
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import zhiyan_cost
from zy_tmp import work_tmp

BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
MODEL = os.environ.get("ZHIYAN_ASR_MODEL") or "qwen3.8-omni-flash"
RECHECK_MODEL = os.environ.get("ZHIYAN_RECHECK_MODEL") or "mimo-v2.5-asr"
RECHECK_PRICE = 0.15                       # mimo 按次计费，每段 ¥0.15
YUAN_IN, YUAN_OUT = 1.6e-6, 5.4e-6         # qwen3.8-omni-flash Hopkit 标价（每 token），实际按用户分组折扣
YUAN_PER_MIN = 0.005                       # 实测约 ¥0.0045 / 分钟，报价按 0.005
UA = "zhiyan-video-subs/1.0"
WORKERS = 8
MEDIA_EXT = {".mp4", ".mov", ".mkv", ".webm", ".m4v", ".avi", ".flv", ".wmv", ".ts", ".mts", ".m2ts", ".3gp", ".mpg", ".mpeg",
             ".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg", ".opus", ".wma", ".amr"}
PROGRESS = "转写进度.json"
SRT_NAME = "字幕.srt"
FIXES_NAME = "校对表.txt"
SUSPECT_NAME = "可疑段落.txt"
AUDIO_TMP = ".audio.wav"

ASK = ("把这段中文录音逐字转写成简体中文，带标点。要求：一字不漏，口头禅和重复也照写；"
       "不要省略、不要总结、不要改写、不要加任何说明。听不到人声就输出空。")

FIXES_TEMPLATE = """# 字幕校对表：每行「错 => 对」，按原样替换字幕里的文字，从上到下依次套用。
# 改好后运行 build 重新生成字幕（不重新转写，不扣费）。# 开头的行是注释。
# 例：
# 反方便手 => 反方辩手
# 斯格拉底 => 苏格拉底
"""


class UserError(Exception):
    pass


# ---------------------------------------------------------------- 工具

def ffmpeg_exe() -> str:
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise UserError(f"内置的音视频工具没有准备好（{e}）。请让 Codex 运行 doctor 重新准备运行环境。")


def run_ff(args: list[str], **kw) -> subprocess.CompletedProcess:
    return subprocess.run([ffmpeg_exe(), "-hide_banner", *args], capture_output=True, **kw)


def resolve_key() -> tuple[str, str]:
    """先看 ZHIYAN_API_KEY，再看 Codex 接入 Hopkit 时写的 ~/.codex/auth.json，最后才用 OPENAI_API_KEY
    （它常常是别家的密钥）。"""
    if os.environ.get("ZHIYAN_API_KEY"):
        return os.environ["ZHIYAN_API_KEY"].strip(), "环境变量 ZHIYAN_API_KEY"
    p = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex") / "auth.json"
    if p.exists():
        try:
            k = json.loads(p.read_text(encoding="utf-8")).get("OPENAI_API_KEY")
            if k:
                return k.strip(), str(p)
        except (OSError, ValueError):
            pass
    if os.environ.get("OPENAI_API_KEY"):
        return os.environ["OPENAI_API_KEY"].strip(), "环境变量 OPENAI_API_KEY"
    raise UserError("没有找到 Hopkit 密钥。请先让 Codex、Claude Code 或 OpenCode 接入 Hopkit，"
                    "或设置环境变量 ZHIYAN_API_KEY。")


def probe(path: Path) -> dict:
    r = run_ff(["-i", str(path)], text=True, encoding="utf-8", errors="replace")
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", r.stderr)
    if not m or "Audio:" not in r.stderr:
        raise UserError(f"「{path.name}」读不出声音，可能不是视频 / 录音文件，或文件已损坏。")
    v = re.search(r"Video:.*?(\d{2,5})x(\d{2,5})", r.stderr)
    rot = re.search(r"rotat\w*(?:\s*[:=]\s*|\s+of\s+)(-?\d+)", r.stderr)
    fps = re.search(r"Video:.*?,\s*(\d+(?:\.\d+)?)\s*(?:fps|tbr)", r.stderr)
    w, h = (int(v[1]), int(v[2])) if v else (0, 0)
    if rot and abs(int(rot[1])) % 180 == 90:
        w, h = h, w
    return {"dur": int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3]), "w": w, "h": h, "fps": float(fps[1]) if fps else 0.0}


def fingerprint(path: Path) -> str:
    """大小 + 头尾各 4MB 的 md5，几个 G 的视频也是秒出。"""
    size = path.stat().st_size
    h = hashlib.md5(str(size).encode())
    with open(path, "rb") as f:
        h.update(f.read(4 << 20))
        if size > 8 << 20:
            f.seek(-(4 << 20), 2)
            h.update(f.read())
    return h.hexdigest()


def hms(t: float) -> str:
    t = max(t, 0)
    return f"{int(t // 3600)}:{int(t % 3600 // 60):02d}:{int(t % 60):02d}" if t >= 3600 else f"{int(t // 60):02d}:{int(t % 60):02d}"


def srt_ts(t: float) -> str:
    ms = int(round(max(t, 0) * 1000))
    return f"{ms // 3600000:02d}:{ms // 60000 % 60:02d}:{ms // 1000 % 60:02d},{ms % 1000:03d}"


def ass_ts(t: float) -> str:
    cs = int(round(max(t, 0) * 100))
    return f"{cs // 360000}:{cs // 6000 % 60:02d}:{cs // 100 % 60:02d}.{cs % 100:02d}"


def parse_ts(s: str) -> float:
    s = s.strip().replace(",", ".")
    parts = [float(x) for x in s.split(":")]
    t = 0.0
    for x in parts:
        t = t * 60 + x
    return t


def money(x: float) -> str:
    return f"¥{x:.2f}" if x >= 0.01 else "不到 ¥0.01"


# ---------------------------------------------------------------- 切段

def extract_audio(src: Path, start: float, end: float, dst: Path) -> None:
    r = run_ff(["-loglevel", "error", "-y", "-ss", f"{start:.3f}", "-to", f"{end:.3f}", "-i", str(src),
                "-vn", "-ac", "1", "-ar", "16000", "-c:a", "pcm_s16le", str(dst)])
    if r.returncode != 0 or not dst.exists():
        raise UserError(f"取不出「{src.name}」的声音：{r.stderr.decode('utf-8', 'replace')[:200]}")


def silences(wav: Path, noise: int, dur: float) -> list[tuple[float, float]]:
    log = run_ff(["-i", str(wav), "-af", f"silencedetect=noise={noise}dB:d=0.25", "-f", "null", "-"],
                 text=True, encoding="utf-8", errors="replace").stderr
    st = [float(x) for x in re.findall(r"silence_start: (-?[\d.]+)", log)]
    en = [float(x) for x in re.findall(r"silence_end: ([\d.]+)", log)]
    return list(zip([max(x, 0) for x in st], en + [dur] * (len(st) - len(en))))


def plan(sil: list[tuple[float, float]], dur: float) -> tuple[list[list[float]], int]:
    """在停顿中点切开，每段 2–6 秒（没有合适的停顿放宽到 10 秒，再不行 6 秒硬切），再去掉段首段尾的静音。"""
    cuts = [(a + b) / 2 for a, b in sil]
    chunks, forced, s = [], 0, 0.0
    while s < dur - 0.3:
        ok = [c for c in cuts if s + 2 <= c <= s + 6]
        far = [c for c in cuts if s + 6 < c <= s + 10]
        if ok:
            e = ok[-1]
        elif far:
            e = far[0]
        else:
            e = min(s + 6, dur)
            forced += e < dur
        if dur - e < 1:
            e = dur
        a, b = s, e
        for x, y in sil:
            if x <= a + 0.01 and y > a:
                a = min(y, e)
            if x < b and y >= b - 0.01:
                b = max(x, a)
        if b - a > 0.3:
            chunks.append([round(a, 3), round(b, 3)])
        s = e
    return chunks, forced


def make_chunks(wav: Path, dur: float) -> tuple[list[list[float]], int]:
    """先按 -35dB 找停顿；录音底噪大（硬切太多）或音量小（几乎全是「静音」）时换个门限。"""
    best = None
    for noise in (-35, -30, -25, -45, -55):
        chunks, forced = plan(silences(wav, noise, dur), dur)
        voiced = sum(b - a for a, b in chunks)
        score = (voiced >= 0.25 * dur, -forced / max(len(chunks), 1))
        if best is None or score > best[0]:
            best = (score, chunks, noise)
        if voiced >= 0.25 * dur and forced <= 0.3 * max(len(chunks), 1):
            break
    return best[1], best[2]


def cut_mp3(wav: Path, a: float, b: float, total: float) -> bytes:
    a, b = max(a - 0.15, 0), min(b + 0.15, total)
    r = run_ff(["-loglevel", "error", "-ss", f"{a:.3f}", "-to", f"{b:.3f}", "-i", str(wav),
                "-ac", "1", "-ar", "16000", "-b:a", "48k", "-f", "mp3", "pipe:1"])
    if r.returncode != 0 or not r.stdout:
        raise RuntimeError(f"切段失败：{r.stderr.decode('utf-8', 'replace')[:200]}")
    return r.stdout


# ---------------------------------------------------------------- 转写

_SESSION = None
_SESSION_LOCK = threading.Lock()


def session():
    """优先直连 Hopkit；直连不通才走系统代理。很多人电脑上开着翻墙代理，
    Python 会自动走它，绕一圈出国再回来，又慢又容易断（SSL EOF）。"""
    global _SESSION
    with _SESSION_LOCK:
        if _SESSION is None:
            import requests
            direct = requests.Session()
            direct.trust_env = False
            direct.headers["User-Agent"] = UA
            _SESSION = direct
            try:
                direct.get(f"{BASE_URL}/models", timeout=10)
            except requests.RequestException:
                proxied = requests.Session()
                proxied.headers["User-Agent"] = UA
                try:
                    proxied.get(f"{BASE_URL}/models", timeout=10)
                    _SESSION = proxied
                except requests.RequestException:
                    pass
        return _SESSION


def _post(payload: dict, key: str) -> dict:
    r = session().post(f"{BASE_URL}/chat/completions", json=payload, timeout=120,
                       headers={"Authorization": f"Bearer {key}"})
    if r.status_code == 200:
        return r.json()
    msg = r.text[:300]
    if r.status_code == 401:
        raise UserError("Hopkit 密钥无效（401）。请检查 Codex / Claude Code / OpenCode 接入的是不是 Hopkit 的密钥。")
    if r.status_code in (402, 403) or re.search(r"quota|余额|额度|insufficient", msg, re.I):
        raise UserError(f"Hopkit 余额不足或没有转写模型的权限（HTTP {r.status_code}）。请到 Hopkit 控制台充值后重试，"
                        "已经转好的段落不会重复扣费。")
    raise RuntimeError(f"HTTP {r.status_code}：{msg}")


def _retry(fn):
    last = None
    for wait in (0, 3, 10):
        if wait:
            time.sleep(wait)
        try:
            return fn()
        except UserError:
            raise
        except Exception as e:  # noqa: BLE001  网络错误、5xx、429 重试
            last = e
    raise UserError(f"转写服务连续 3 次失败：{last}。已经转好的段落保存在进度文件里，稍后重新运行会从断点继续。")


def _content(d: dict) -> str:
    c = ((d.get("choices") or [{}])[0].get("message") or {}).get("content") or ""
    if isinstance(c, list):
        c = "".join(x.get("text", "") for x in c if isinstance(x, dict))
    return re.sub(r"\s*\n+\s*", " ", c).strip().strip("\"“”")


def asr_main(audio: bytes, key: str, terms: str) -> tuple[str, list[int]]:
    ask = ASK + (f"术语参考：{terms}" if terms else "")
    payload = {"model": MODEL, "temperature": 0, "enable_thinking": False, "messages": [{"role": "user", "content": [
        {"type": "input_audio", "input_audio": {"data": "data:audio/mp3;base64," + base64.b64encode(audio).decode(),
                                                "format": "mp3"}},
        {"type": "text", "text": ask}]}]}

    def go():
        d = _post(payload, key)
        u = d.get("usage") or {}
        return _content(d), [u.get("prompt_tokens") or 0, u.get("completion_tokens") or 0]
    return _retry(go)


def asr_recheck(audio: bytes, key: str) -> str:
    payload = {"model": RECHECK_MODEL, "messages": [{"role": "user", "content": [
        {"type": "input_audio", "input_audio": {"data": base64.b64encode(audio).decode(), "format": "mp3"}}]}]}
    return _retry(lambda: _content(_post(payload, key)))


_LOOP = re.compile(r"(.{2,20}?)\1{4,}")
_NOTE = re.compile(r"^(以下是|这段(录音|音频))|[（(][^）)]*(听不清|无法|音频|录音|静音|噪音|人声)[^）)]*[）)]")
_PUNCT = re.compile(r"[\s，。？！、；：,.?!;:“”\"'‘’（）()…—-]")
SERIOUS = ("empty", "loop", "fast", "note")


def nchars(t: str) -> int:
    return len(_PUNCT.sub("", t))


def quality(text: str, seconds: float) -> tuple[str, str]:
    """可疑时返回 (代号, 原因)，正常返回 ("", "")。"""
    n = nchars(text)
    if n == 0:
        return "empty", "没有识别出文字"
    if _LOOP.search(text):
        return "loop", "同一句话重复了很多遍"
    if _NOTE.search(text):
        return "note", "模型加了说明文字"
    rate = n / max(seconds, 1)
    if rate > 9:
        return "fast", f"每秒 {rate:.1f} 字，快得不正常，可能有编造"
    if seconds >= 2 and n / seconds < 1.5:      # 正常讲课最慢的段也有每秒 2 字以上
        return "sparse", f"{seconds:.1f} 秒只有 {n} 个字，可能漏了话"
    return "", ""


def choose(main: str, other: str, seconds: float) -> str:
    """重转后用哪个：另一个模型的结果本身坏了就不用；主模型坏了就用另一个；都正常时取字多的（防漏字）。"""
    if quality(other, seconds)[0] in SERIOUS:
        return main
    if quality(main, seconds)[0] in SERIOUS:
        return other
    return other if nchars(other) > nchars(main) else main


# ---------------------------------------------------------------- 文字 → 字幕

FILLERS = {"对", "对吧", "嗯", "啊", "然后", "那么", "就是", "对对", "对对对", "好", "OK", "ok", "那", "呃", "然后的话", "这个", "哦", "额"}
MAX_CHARS = 22     # 合并后每条最多这么多字
SPLIT_AT = 26      # 没有标点的长句超过这么多字从中间拆开
WRAP_AT = 30       # 超过这么多字折成两行
MAX_DUR = 6.0
_HAN = "一-鿿"
TALK = "口播"
TALK_MAX = 14      # 口播模式每条字幕最多这么多字，一行放得下
_WORDS = "这个|那个|就是|然后|我们|你们|他们|它们|因为|所以|但是|如果|比如|还是|一个|一些|这些|那些|什么|怎么|这样|那么|可以|这里|那里|其实|的话|也是|是不是"


# 这些字叠着说基本是口吃（看看、刚刚、好好之类不动）。能、在、会、的、是、有、要常在词尾（技能能、存在在），不收
_STUTTER = "就也很我你他她它这那把让跟给都还再又去从被"


def tidy(t: str) -> str:
    """口吃式重复只留一遍：去去去 → 去，这个这个 → 这个，一定是一定是 → 一定是，去，去看 → 去看。"""
    t = re.sub(rf"([{_HAN}])\1{{2,}}", r"\1", t)
    t = re.sub(rf"([{_STUTTER}和来最])[，、]\1(?=[{_HAN}])", r"\1", t)   # 只限口吃常见字：「提问，问的你」的「问」不能吞
    t = re.sub(rf"({_WORDS})(?:[，、]?\1)+", r"\1", t)
    t = re.sub(rf"([{_HAN}]{{3,8}})(?:[，、]?\1)+", r"\1", t)
    t = re.sub(rf"([{_STUTTER}])\1(?=[{_HAN}])", r"\1", t)
    return t


def norm(t: str, keep_spaces: bool = False) -> str:
    """统一标点和空格。keep_spaces=True 时保留汉字之间的空格（字幕里用空格隔开合并的短句）。"""
    t = t.replace(",", "，").replace("?", "？").replace("!", "！").replace(";", "；")
    t = re.sub(r"(?<=[一-鿿])\.", "。", t)
    t = re.sub(r"\s+", " ", t)
    if not keep_spaces:
        t = re.sub(rf"(?<=[{_HAN}，。？！；：、])\s+|\s+(?=[{_HAN}，。？！；：、])", "", t)
    else:
        t = re.sub(r"(?<=[，。？！；：、])\s+|\s+(?=[，。？！；：、])", "", t)
    t = re.sub(rf"(?<=[{_HAN}])(?=[A-Za-z0-9])|(?<=[A-Za-z0-9])(?=[{_HAN}])", " ", t)
    return t.strip(" ，、。；：")


_CONJ = re.compile(r"(然后|所以|但是|因为|如果|其实|比如|而且|或者|还有|另外|结果|虽然|就是|那么|包括|特别)")
_BAD_END = re.compile(r"(然后|所以|但是|因为|如果|其实|比如|而且|或者|就是|那个|这个|一个|[的在是我你他她把对并很最不]|什么)$")
_PAIRS = tuple(w for w in (_WORDS + "|" + _CONJ.pattern.strip("()")).split("|") if len(w) >= 2)


def _split_long(t: str, n: int = SPLIT_AT) -> list[str]:
    """没有标点的长句从中间附近拆开：优先切在语气词（了呢吧嘛）后、连接词（然后、所以、比如）前；
    不切在「的在是我」后面、不拆开常用词和英文数字（「1.6」「Codex」），两截都不少于 4 个字。"""
    if len(t) <= n:
        return [t]
    L = len(t)

    def score(i):
        a, b = t[:i].rstrip(), t[i:].lstrip()
        if not a or not b or (re.search(r"[A-Za-z0-9.]$", a) and re.match(r"[A-Za-z0-9]", b)):
            return None
        s = -abs(i - L / 2) / L
        if t[i - 1] == " " or t[i] == " ":
            s += 0.2
        particle = re.search(r"[了呢吧嘛啊哈呀]$|的话$", a) and not re.match(r"[解的得]", b)
        if particle:
            s += 0.35
        if _CONJ.match(b):
            s += 0.35
        if _BAD_END.search(a) or re.match(r"[的得地了]", b):
            s -= 0.3
        if any(t[max(i - k, 0):i - k + len(w)] == w for w in _PAIRS for k in range(1, len(w))):
            s -= 0.5                       # 切在「这|个」「所|以」中间
        if min(nchars(a), nchars(b)) < 4:
            s -= 1
        return s
    cand = [(s, i) for i in range(1, L) for s in [score(i)] if s is not None]
    if not cand:
        return [t]
    i = max(cand)[1]
    return _split_long(t[:i].strip(), n) + _split_long(t[i:].strip(), n)


def chunk_cues(a: float, b: float, text: str, split_at: int = SPLIT_AT) -> list[list]:
    """一段的文字按标点拆短句，段内时间按字数分给各句。"""
    parts = []
    for p in re.split(r"(?<=[，。？！；])", norm(tidy(text))):
        p = norm(p)
        if p:
            parts += _split_long(p, split_at)
    total = sum(max(nchars(p), 1) for p in parts)
    out, pos = [], a
    for p in parts:
        d = (b - a) * max(nchars(p), 1) / total
        out.append([pos, pos + d, p])
        pos += d
    return out


def merge(cues: list[list], max_chars: int = MAX_CHARS, gap: float = 0.4) -> list[list]:
    out = []
    for s, e, t in cues:
        bare = re.sub(r"[，。、！？\s]", "", t)
        if not bare or bare in FILLERS:
            continue
        if out and out[-1][2] == t:
            out[-1][1] = e
            continue
        out.append([s, e, t])
    merged = []
    for s, e, t in out:
        if merged:
            ps, pe, pt = merged[-1]
            if s - pe < gap and len(pt) + len(t) + 1 <= max_chars and e - ps <= MAX_DUR:
                merged[-1] = [ps, e, f"{pt} {t}"]
                continue
        merged.append([s, e, t])
    for i, c in enumerate(merged):           # 补上短空隙，每条至少显示 0.8 秒
        nxt = merged[i + 1][0] if i + 1 < len(merged) else None
        if nxt is not None and nxt - c[1] < 0.5:
            c[1] = nxt
        if c[1] - c[0] < 0.8:
            c[1] = c[0] + 0.8 if nxt is None else min(c[0] + 0.8, nxt)
    final, carry = [], None                  # 太短的并进下一条，不能丢字
    for c in merged:
        if carry:
            c = [carry[0], c[1], f"{carry[2]} {c[2]}"]
            carry = None
        if c[1] - c[0] < 0.5:
            carry = c
        else:
            final.append(c)
    if carry:
        if final:
            final[-1] = [final[-1][0], carry[1], f"{final[-1][2]} {carry[2]}"]
        else:
            final.append(carry)
    return final


def wrap(t: str) -> list[str]:
    if len(t) <= WRAP_AT:
        return [t]
    mid = len(t) // 2
    cut = min((i for i, ch in enumerate(t) if ch in " ，"), key=lambda i: abs(i - mid), default=mid)
    a, b = t[:cut].strip(" ，"), t[cut:].strip(" ，")
    return [a, b] if a and b else [t[:mid], t[mid:]]


def read_text_any(path: Path) -> str:
    """用户手改的文本文件：Windows 老版记事本默认存成 GBK（「ANSI」），选「Unicode」存的是 UTF-16。"""
    raw = path.read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16")
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw.decode("gb18030", "replace")


def load_fixes(path: Path) -> list[tuple[str, str]]:
    pairs = []
    if path.exists():
        for line in read_text_any(path).splitlines():
            # 中文输入法下打出来的是全角「＝＞」，一样认
            parts = re.split(r"[=＝][>＞]", line, maxsplit=1)
            if len(parts) == 2 and not line.lstrip().startswith("#"):
                a, b = parts[0], re.sub(r"\s+#.*$", "", parts[1])
                if a.strip():
                    pairs.append((a.strip(), b.strip()))
    return pairs


def apply_fixes(cues: list[list], pairs: list[tuple[str, str]]) -> tuple[list[list], list[str]]:
    used, out = set(), []
    for s, e, t in cues:
        for a, b in pairs:
            if a in t:
                t = t.replace(a, b)
                used.add(a)
        t = norm(t, keep_spaces=True)
        if t:
            out.append([s, e, t])
        elif out:
            out[-1][1] = e
    return out, [a for a, _ in pairs if a not in used]


def write_srt(cues: list[list], path: Path, shift: float = 0.0) -> None:
    with open(path, "w", encoding="utf-8") as f:
        for i, (s, e, t) in enumerate(cues, 1):
            f.write(f"{i}\n{srt_ts(s - shift)} --> {srt_ts(e - shift)}\n" + "\n".join(wrap(t)) + "\n\n")


def read_srt(path: Path) -> list[list]:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise UserError(f"「{path.name}」的文字编码认不出来，请另存为 UTF-8 再试")
    cues = []
    for b in re.split(r"\n\s*\n", text.replace("\r", "").strip()):
        lines = b.strip().splitlines()
        k = next((i for i, ln in enumerate(lines) if "-->" in ln), None)
        if k is None:
            continue
        a, z = lines[k].split("-->")
        body = [ln.strip() for ln in lines[k + 1:] if ln.strip()]
        if body:
            cues.append([parse_ts(a), parse_ts(z.split()[0]), body])
    if not cues:
        raise UserError(f"「{path.name}」里没有读出字幕")
    return cues


# ---------------------------------------------------------------- 进度

class Progress:
    def __init__(self, path: Path):
        self.path = path
        self.lock = threading.Lock()
        self.d = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}

    def save(self) -> None:
        with self.lock:
            tmp = self.path.with_suffix(".tmp")
            tmp.write_text(json.dumps(self.d, ensure_ascii=False, indent=0), encoding="utf-8")
            for wait in (0.2, 0.5, 1, 2, 0):    # Windows 上杀毒软件、OneDrive 同步会短暂占住文件，等一下再换
                try:
                    os.replace(tmp, self.path)
                    break
                except PermissionError:
                    if not wait:
                        raise
                    time.sleep(wait)


def build_outputs(out: Path, prog: dict) -> dict:
    """由进度文件生成 字幕.srt 和 可疑段落.txt，返回统计。"""
    cues, sus = [], []
    done, rech = prog.get("done", {}), prog.get("recheck", {})
    talk = edit_mode(out) == TALK
    for i, (a, b) in enumerate(prog["chunks"]):
        rec = done.get(str(i))
        if rec is None:
            continue
        text = rech.get(str(i), {}).get("final", rec["text"])
        cues += chunk_cues(a, b, text, TALK_MAX if talk else SPLIT_AT)
        code, why = quality(text, b - a)
        if code:
            sus.append((a, b, why, text, rech.get(str(i))))
    cues = merge(cues, TALK_MAX, 0.15) if talk else merge(cues)
    pairs = load_fixes(out / FIXES_NAME)
    cues, unused = apply_fixes(cues, pairs)
    if not cues:
        raise UserError("没有转写出任何文字。视频里是不是没有人说话，或者声音太小？")
    write_srt(cues, out / SRT_NAME)
    L = ["# 可疑段落：转写结果可能不对，请对照视频听一下（时间是原视频里的时间）。",
         f"# 有错的话写进 {FIXES_NAME}（错 => 对），再运行 build。", ""]
    for a, b, why, text, r in sus:
        L.append(f"{hms(a)}–{hms(b)}  {why}")
        L.append(f"  字幕用的：{text or '（空）'}")
        if r and r.get("other") is not None and r["other"] != text:
            L.append(f"  另一个模型：{r['other'] or '（空）'}")
        L.append("")
    if not sus:
        L.append("没有可疑段落。")
    (out / SUSPECT_NAME).write_text("\n".join(L), encoding="utf-8")
    return {"cues": len(cues), "chars": sum(nchars(c[2]) for c in cues), "sus": len(sus),
            "fixes": len(pairs), "unused": unused}


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, pkg, use in (("imageio_ffmpeg", "imageio-ffmpeg", "读视频、切段、烧字幕（自带，不用另装 ffmpeg）"),
                          ("requests", "requests", "调用转写服务")):
        try:
            __import__(mod)
            print(f"  ✓ {pkg} {version(pkg)}：{use}")
        except (ImportError, PackageNotFoundError):
            ok = False
            print(f"  ✗ {pkg} 没有安装（{use}）。请让 Codex 用技能自带的方式运行，会自动安装")
    if not ok:
        print("结论：运行环境不完整，见上面的 ✗。")
        return 2
    try:
        filters = run_ff(["-filters"], text=True, encoding="utf-8", errors="replace").stdout
        if re.search(r"^\s*\S+\s+ass\s", filters, re.M):
            print("  ✓ 音视频工具可用，支持烧录字幕")
        else:
            ok = False
            print("  ✗ 音视频工具不支持烧录字幕（缺 libass），只能生成 SRT")
    except UserError as e:
        print(f"  ✗ {e}")
        return 2
    try:
        key, where = resolve_key()
        print(f"  ✓ 找到 Hopkit 密钥（来自 {where}）")
    except UserError as e:
        print(f"  ✗ {e}")
        return 2
    try:
        r = session().get(f"{BASE_URL}/models", timeout=20, headers={"Authorization": f"Bearer {key}"})
        print("  ✓ 连接 Hopkit：" + ("直连" if not session().trust_env else "经系统代理"))
        if r.status_code == 401:
            print("  ✗ 密钥无效（401）。请检查 Codex / Claude Code / OpenCode 接入的是不是 Hopkit 的密钥")
            return 2
        if r.status_code == 200:
            ids = {m.get("id") for m in (r.json().get("data") or [])}
            for m, use in ((MODEL, "转写"), (RECHECK_MODEL, "重转可疑段落")):
                if m in ids:
                    print(f"  ✓ 可以用 {m}（{use}）")
                else:
                    ok = ok and m != MODEL
                    print(f"  {'✗' if m == MODEL else '⚠'} 密钥用不了 {m}（{use}）。请联系 Hopkit 客服开通")
        else:
            print(f"  ⚠ 检查密钥时服务返回 HTTP {r.status_code}，转写时再看")
    except Exception as e:  # noqa: BLE001
        print(f"  ⚠ 连不上 Hopkit（{type(e).__name__}），请检查网络")
    print("检查只查询可用模型，不扣费。")
    print("结论：" + ("可以转写字幕、烧录字幕。" if ok else "暂不可用，见上面的 ✗。"))
    return 0 if ok else 2


# ---------------------------------------------------------------- transcribe

def _media(s: str) -> Path:
    p = Path(s).expanduser().resolve()
    if not p.exists():
        raise UserError(f"找不到「{s}」。请告诉 Codex 视频文件的准确位置")
    if p.is_dir():
        raise UserError(f"「{p.name}」是文件夹，请给出具体的视频文件")
    if p.suffix.lower() not in MEDIA_EXT:
        raise UserError(f"「{p.name}」不是支持的视频 / 录音格式（支持 {'、'.join(sorted(MEDIA_EXT))}）")
    return p


def _out_dir(src: Path, given: str | None) -> Path:
    return Path(given).expanduser().resolve() if given else src.parent / f"{src.stem}_字幕"


def _range(a, dur: float) -> tuple[float, float]:
    s = parse_ts(a.start) if a.start else 0.0
    e = parse_ts(a.end) if a.end else dur
    e = min(e, dur)
    if not 0 <= s < e:
        raise UserError(f"起止时间不对：从 {hms(s)} 到 {hms(e)}（视频长 {hms(dur)}）")
    return s, e


def cmd_transcribe(a) -> int:
    src = _media(a.video)
    info = probe(src)
    out = _out_dir(src, a.out)
    if (out / EDIT_NAME).exists() and not (out / PROGRESS).exists() and info["w"] and not (a.start or a.end):
        ed = load_edit(out / EDIT_NAME, info["w"], info["h"])
        a.start = str(ed["start"]) if ed["start"] is not None else None
        a.end = str(ed["end"]) if ed["end"] is not None else None
        if a.start or a.end:
            print(f"  按 {EDIT_NAME} 只转写 {tfmt(ed['start'] or 0)}–{tfmt(ed['end'] or info['dur'])}")
    start, end = _range(a, info["dur"])
    prog = Progress(out / PROGRESS)
    fp = fingerprint(src)
    terms = re.sub(r"\s+", " ", a.terms or "").strip()
    d = prog.d
    if d:
        if d.get("fingerprint") != fp or abs(d.get("start", 0) - start) > 0.01 or abs(d.get("end", 0) - end) > 0.01:
            raise UserError(f"结果文件夹「{out.name}」里已经有另一次转写（别的视频或起止时间不同）。"
                            f"要重新转写，请先把它改名或删掉；或者用 --out 指定新的结果文件夹")
        if d.get("finished"):
            st = build_outputs(out, d)
            print(f"这个视频已经转写过，没有重新转写，也没有扣费。按 {FIXES_NAME} 重新生成了字幕：{st['cues']} 条。")
            print(f"字幕：{out / SRT_NAME}")
            return 0
        if terms and terms != d.get("terms"):
            print(f"  提示：接着上次的进度转写，沿用上次的术语（{d.get('terms') or '无'}）")
        terms = d.get("terms", "")

    minutes = (end - start) / 60
    cap = max(3, math.ceil(minutes * 0.3))
    left = 1 - len(d.get("done", {})) / max(len(d.get("chunks", [])), 1) if d.get("chunks") else 1
    est = minutes * YUAN_PER_MIN * left
    print(f"「{src.name}」：全长 {hms(info['dur'])}，转写 {hms(start)}–{hms(end)}，共 {minutes:.1f} 分钟"
          + (f"（上次已转好 {1 - left:.0%}）" if left < 1 else ""))
    print(f"预计费用：转写约 {money(est)}（{MODEL}，约 ¥0.005 / 分钟）；"
          f"结果可疑的段落用 {RECHECK_MODEL} 重转，每段 ¥{RECHECK_PRICE:.2f}，一般每小时 5～10 段，"
          f"这次最多重转 {cap} 段（≤ {money(cap * RECHECK_PRICE)}）。合计最多 {money(est + cap * RECHECK_PRICE)}，从 Hopkit 余额扣。")
    print("视频里的声音会上传到 Hopkit 转写服务。" + ("" if terms else "没有给术语：用 --terms 传入课程名、讲者、常用术语能少很多错字。"))
    key, where = resolve_key()
    before = zhiyan_cost.account(BASE_URL, key)
    if not zhiyan_cost.check(est + cap * RECHECK_PRICE, a.confirm, before):
        return 0

    out.mkdir(parents=True, exist_ok=True)
    wav = out / AUDIO_TMP
    t0 = time.time()
    if not d.get("chunks") or not wav.exists():
        print("取出声音、按停顿切段……")
        extract_audio(src, start, end, wav)
    total = end - start
    if not d.get("chunks"):
        rel, noise = make_chunks(wav, total)
        if not rel:
            raise UserError("视频里没找到说话的声音（可能是静音，或者音量太小）")
        d.update({"version": 1, "video": str(src), "fingerprint": fp, "start": start, "end": end, "terms": terms,
                  "noise": noise, "chunks": [[round(x + start, 3), round(y + start, 3)] for x, y in rel],
                  "done": {}, "recheck": {}})
        prog.save()
        L = [y - x for x, y in rel]
        print(f"  切成 {len(rel)} 段，平均 {sum(L) / len(L):.1f} 秒，说话部分合计 {sum(L) / 60:.1f} 分钟")
    chunks, done = d["chunks"], d["done"]
    todo = [i for i in range(len(chunks)) if str(i) not in done]
    print(f"开始转写（密钥来自 {where}，{WORKERS} 路并发）：还要转 {len(todo)} 段")

    def job(i):
        x, y = chunks[i]
        text, usage = asr_main(cut_mp3(wav, x - start, y - start, total), key, terms)
        with prog.lock:
            done[str(i)] = {"text": text, "usage": usage}
        return i

    _pool(job, todo, prog, "转写")

    # 可疑段落重转：严重的（没字、重复、编造、加说明）先转，再按字数密度从低到高
    rech = d["recheck"]
    sus = []
    for i, (x, y) in enumerate(chunks):
        if str(i) in rech:
            continue
        code, _ = quality(done[str(i)]["text"], y - x)
        if code:
            sus.append((code not in SERIOUS, nchars(done[str(i)]["text"]) / max(y - x, 0.1), i))
    sus.sort()
    quota = max(0, cap - sum(1 for r in rech.values() if r.get("other") is not None))
    pick, skipped = [i for *_, i in sus[:quota]], [i for *_, i in sus[quota:]]
    if pick:
        print(f"有 {len(sus)} 段结果可疑，用 {RECHECK_MODEL} 重转 {len(pick)} 段" + (f"（超过上限，{len(skipped)} 段直接列进 {SUSPECT_NAME}）" if skipped else ""))

        def rjob(i):
            x, y = chunks[i]
            other = asr_recheck(cut_mp3(wav, x - start, y - start, total), key)
            with prog.lock:
                rech[str(i)] = {"other": other, "final": choose(done[str(i)]["text"], other, y - x)}
            return i

        _pool(rjob, pick, prog, "重转")
    d["finished"] = True
    prog.save()
    wav.unlink(missing_ok=True)
    if not (out / FIXES_NAME).exists():
        (out / FIXES_NAME).write_text(FIXES_TEMPLATE, encoding="utf-8")

    st = build_outputs(out, d)
    pt = sum(r["usage"][0] for r in done.values())
    ct = sum(r["usage"][1] for r in done.values())
    nre = sum(1 for r in rech.values() if r.get("other") is not None)
    used = sum(1 for i, r in rech.items() if r["final"] != done[i]["text"])
    print(f"转写完成，用时 {time.time() - t0:.0f} 秒：{len(chunks)} 段 → 字幕 {st['cues']} 条，共 {st['chars']} 字。")
    spent = zhiyan_cost.spent(BASE_URL, key, before, expect=bool(todo or pick))
    if spent:
        print(f"本次花费 {money(spent)}（这个密钥的余额变化，同时间用同一密钥的其他对话也算在内；重转 {nre} 段，其中 {used} 段采用了重转的结果）")
    else:
        print(f"费用约 {money(pt * YUAN_IN + ct * YUAN_OUT + nre * RECHECK_PRICE)}（转写 {pt + ct} token "
              f"≈ {money(pt * YUAN_IN + ct * YUAN_OUT)}，重转 {nre} 段 = {money(nre * RECHECK_PRICE)}，"
              f"其中 {used} 段采用了重转的结果；按标价估算，实际以 Hopkit 账单为准）")
    print(f"结果文件夹：{out}")
    print(f"  {SRT_NAME}：字幕（时间是原视频里的时间）")
    print(f"  {SUSPECT_NAME}：{st['sus']} 段可能转错，请对照视频听" if st["sus"] else f"  {SUSPECT_NAME}：没有可疑段落")
    print(f"  {FIXES_NAME}：校对表，写「错 => 对」后运行 build 重新生成字幕")
    print(f"  {PROGRESS}：转写结果和进度，留着改字幕不用重新转写")
    nh = getattr(a, "next_hint", None)  # 别的技能调用时换成自己的下一步（空字符串就不打印）
    if nh is None:
        nh = "下一步：Codex 通读字幕，把明显听错的词（人名、术语、同音字）列给用户确认，确认后写进校对表再 build；要烧进视频就运行 burn。"
    if nh:
        print(nh)
    return 0


def _pool(fn, items: list[int], prog: Progress, label: str) -> None:
    if not items:
        return
    n, err, last = 0, None, time.time()
    with ThreadPoolExecutor(WORKERS) as ex:
        futs = [ex.submit(fn, i) for i in items]
        try:
            for f in as_completed(futs):
                try:
                    f.result()
                except UserError as e:
                    err = e
                    for g in futs:
                        g.cancel()
                    break
                n += 1
                if n % 20 == 0 or n == len(items):
                    prog.save()
                if time.time() - last > 10 or n == len(items):
                    print(f"  {label} {n}/{len(items)}")
                    last = time.time()
        finally:
            prog.save()
    prog.save()
    if err:
        raise err


# ---------------------------------------------------------------- build

def cmd_build(a) -> int:
    out = Path(a.folder).expanduser().resolve()
    if out.is_file():
        out = out.parent
    p = out / PROGRESS
    if not p.exists():
        raise UserError(f"「{out}」里没有 {PROGRESS}。请给出 transcribe 生成的结果文件夹（视频名_字幕）")
    d = json.loads(p.read_text(encoding="utf-8"))
    if not d.get("finished"):
        raise UserError("这个视频还没有转写完。请先把 transcribe 原命令再运行一次，会从断点继续")
    st = build_outputs(out, d)
    print(f"已按 {FIXES_NAME}（{st['fixes']} 条）重新生成字幕：{st['cues']} 条，共 {st['chars']} 字。没有调用转写，没有扣费。")
    for u in st["unused"]:
        print(f"  ⚠ 校对条目没匹配上：{u}")
    print(f"字幕：{out / SRT_NAME}")
    print(f"可疑段落：{st['sus']} 段，见 {SUSPECT_NAME}" if st["sus"] else "没有可疑段落。")
    return 0


# ---------------------------------------------------------------- 剪辑设置

EDIT_NAME = "剪辑设置.txt"
CHECK_DIR = "画面检查"
EDIT_KEYS = {"开始": "start", "结束": "end", "剪掉": "cuts", "剪静音": "silence", "幻灯片框": "box", "演示": "demo",
             "演示框": "demo_box", "定格": "freeze", "静音": "mute", "模式": "mode", "稿子": "script", "重点词": "hl",
             "跳切放大": "zoom"}
SILENCE_MIN = 3.0      # 剪静音默认剪多长以上的
SILENCE_PAD = 0.5      # 剪静音时两头各留这么多，接缝不突兀
TALK_SILENCE = 0.8     # 口播模式：句间停顿 0.8 秒以上的剪掉
TALK_PAD = 0.2         # 口播模式两头各留 0.2 秒，剪完句间约 0.4 秒，节奏紧但不吞字
POINTS_NAME = "剪辑要点.txt"


def tfmt(t: float) -> str:
    """剪辑设置里的时间写法：8:55.5、1:02:03.0。"""
    t = round(max(t, 0), 1)
    if t >= 3600:
        return f"{int(t // 3600)}:{int(t % 3600 // 60):02d}:{t % 60:04.1f}"
    return f"{int(t // 60)}:{t % 60:04.1f}"


def _norm_edit(s: str) -> str:
    for a, b in (("：", ":"), ("－", "-"), ("–", "-"), ("—", "-"), ("~", "-"), ("～", "-"), ("至", "-"),
                 ("＠", "@"), ("，", " "), (",", " "), ("、", " ")):
        s = s.replace(a, b)
    return s


def _ranges(key: str, s: str) -> list[tuple[float, float]]:
    out = []
    for tok in _norm_edit(s).split():
        m = re.fullmatch(r"([\d:.]+)-([\d:.]+)", tok)
        if not m:
            raise UserError(f"{EDIT_NAME} 里「{key}」的「{tok}」看不懂，应写成 起-止，如 8:55.5-18:00.9")
        a, b = parse_ts(m[1]), parse_ts(m[2])
        if b <= a:
            raise UserError(f"{EDIT_NAME} 里「{key}」的「{tok}」结束不晚于开始")
        out.append((a, b))
    return sorted(out)


def _box(key: str, s: str, w: int, h: int):
    s = _norm_edit(s).strip()
    if s in ("", "无", "不裁", "不裁剪"):
        return None
    m = re.fullmatch(r"(\d+):(\d+):(\d+):(\d+)", s.replace(" ", ""))
    if not m:
        raise UserError(f"{EDIT_NAME} 里「{key}」应写成 宽:高:左:上（如 1664:936:128:89），或写「无」")
    bw, bh, x, y = map(int, m.groups())
    if bw < 16 or bh < 16 or x + bw > w or y + bh > h:
        raise UserError(f"{EDIT_NAME} 里「{key}」{s} 超出了画面（{w}×{h}）")
    return bw, bh, x, y


def load_edit(path: Path, w: int, h: int) -> dict:
    d = {"start": None, "end": None, "cuts": [], "silence": None, "box": None, "demo": [], "demo_box": None,
         "freeze": [], "mute": [], "mode": "", "script": "", "hl": [], "zoom": None}
    for n, line in enumerate(read_text_any(path).splitlines(), 1):
        line = re.sub(r"#.*$", "", line).strip()
        if not line:
            continue
        k, sep, v = line.replace("＝", "=").partition("=")
        k, v = k.strip(), v.strip()
        if not sep or k not in EDIT_KEYS:
            raise UserError(f"{EDIT_NAME} 第 {n} 行看不懂：{line}（能写的项：{'、'.join(EDIT_KEYS)}）")
        key = EDIT_KEYS[k]
        if key in ("start", "end"):
            d[key] = parse_ts(_norm_edit(v)) if v else None
        elif key == "mode":
            if v not in ("", TALK, "录屏"):
                raise UserError(f"{EDIT_NAME} 里「模式」写「{TALK}」或「录屏」")
            d[key] = v
        elif key == "script":
            d[key] = v
        elif key == "hl":
            d[key] = [x for x in re.split(r"[\s、，,]+", v) if x and x != "无"]
        elif key == "zoom":
            v = v.replace("%", "").strip()
            if v in ("", "无", "不放大", "否", "0"):
                d[key] = None
                continue
            try:
                z = float(v)
            except ValueError:
                raise UserError(f"{EDIT_NAME} 里「跳切放大」写放大百分比（如 8，接缝后那段放大 8%），不放大写「无」") from None
            if not 3 <= z <= 20:
                raise UserError(f"{EDIT_NAME} 里「跳切放大」= {v} 不合适，写 3～20（一般 8），不放大写「无」")
            d[key] = z
        elif key == "silence":
            v = v.replace("秒", "").strip()
            if v in ("", "无", "不剪", "否", "0"):
                d[key] = None
                continue
            try:
                d[key] = float(v)
            except ValueError:
                raise UserError(f"{EDIT_NAME} 里「{k}」写秒数（如 3，剪掉 3 秒以上的静音），不剪写「无」") from None
        elif key in ("box", "demo_box"):
            d[key] = _box(k, v, w, h)
        elif key == "freeze":
            for tok in _norm_edit(v).split():
                m = re.fullmatch(r"([\d:.]+-[\d:.]+)@([\d:.]+)", tok)
                if not m:
                    raise UserError(f"{EDIT_NAME} 里「定格」的「{tok}」应写成 起-止@取哪一刻的画面，如 1:40-3:00.8@3:10")
                d["freeze"].append((*_ranges(k, m[1])[0], parse_ts(m[2])))
        else:
            d[key] = _ranges(k, v)
    lo = 0.5 if d["mode"] == TALK else 1.5
    if d["silence"] is not None and not lo <= d["silence"] <= 600:
        raise UserError(f"{EDIT_NAME} 里「剪静音」= {d['silence']:g} 不合适：两头各留 {silence_pad(d['mode'])} 秒，"
                        f"要写 {lo:g} 以上，一般写 {TALK_SILENCE if d['mode'] == TALK else SILENCE_MIN:g}")
    return d


def silence_pad(mode: str) -> float:
    return TALK_PAD if mode == TALK else SILENCE_PAD


def edit_mode(folder: Path) -> str:
    """结果文件夹的剪辑设置是不是口播模式（只看「模式」这一行，别的行写错了不影响生成字幕）。"""
    f = folder / EDIT_NAME
    if not f.exists():
        return ""
    for line in read_text_any(f).splitlines():
        k, sep, v = re.sub(r"#.*$", "", line).replace("＝", "=").partition("=")
        if sep and k.strip() == "模式":
            return TALK if v.strip() == TALK else ""
    return ""


def default_demo_box(box, w: int, h: int):
    """演示框：左右同幻灯片框（各收 1 像素），上面去掉菜单栏，下面到幻灯片底边（去掉 Dock 和会议工具栏）。"""
    if not box:
        return w, h, 0, 0
    bw, bh, x, y = box
    top = round(h * 0.035)
    return bw - 2, y + bh - 1 - top, x + 1, top


def slide_vf(box, w: int, h: int) -> str:
    if not box:
        return "setsar=1"
    bw, bh, x, y = box
    if abs(bw / bh - w / h) <= 0.02 * w / h:
        return f"crop={bw}:{bh}:{x}:{y},scale={w}:{h}:flags=lanczos,setsar=1"
    return (f"crop={bw}:{bh}:{x}:{y},scale={w}:{h}:force_original_aspect_ratio=decrease:flags=lanczos,"
            f"pad={w}:{h}:(ow-iw)/2:(oh-ih)/2,setsar=1")


def demo_vf(dbox, w: int, h: int) -> str:
    """演示段缩小贴顶居中，底部留约 11% 高的字幕带，字幕不挡终端最下面的命令行。1080p 时是 1620×962、左 150 上 4。"""
    bw, bh, x, y = dbox
    sh = h - round(h * 0.109)
    sw = int(bw * sh / bh) // 4 * 4
    if sw > w - 2 * round(w * 0.02):
        sw = (w - 2 * round(w * 0.02)) // 4 * 4
        sh = int(bh * sw / bw) // 2 * 2
    return f"crop={bw}:{bh}:{x}:{y},scale={sw}:{sh}:flags=lanczos,pad={w}:{h}:{(w - sw) // 2}:{round(h * 0.0037)},setsar=1"


def keep_pieces(start: float, end: float, cuts: list) -> list[list[float]]:
    pieces = [[start, end]]
    for a, b in cuts:
        nxt = []
        for x, y in pieces:
            if b <= x or a >= y:
                nxt.append([x, y])
                continue
            if a > x:
                nxt.append([x, a])
            if b < y:
                nxt.append([b, y])
        pieces = nxt
    return [p for p in pieces if p[1] - p[0] > 0.05]


def time_map(pieces: list[list[float]]):
    """原视频时间段 → 成片时间段（跨过剪掉的地方会连成一段）。"""
    offs, o = [], 0.0
    for a, b in pieces:
        offs.append(o)
        o += b - a

    def f(s: float, e: float):
        ss = ee = None
        for (a, b), off in zip(pieces, offs):
            lo, hi = max(s, a), min(e, b)
            if lo < hi:
                ss = off + lo - a if ss is None else ss
                ee = off + hi - a
        return (ss, ee) if ss is not None and ee - ss > 0.02 else None
    return f, o


# ---------------------------------------------------------------- scan

_BRIGHT = bytes(1 if i > 45 else 0 for i in range(256))
_DARK = bytes(1 if i < 20 else 0 for i in range(256))
BAND_DARK = 12      # 幻灯片框上方那条带子的平均亮度低于它，算全屏放映


def gray_frame(video: Path, t: float, w: int, h: int, scale: bool = False) -> bytes | None:
    vf = ["-vf", f"scale={w}:{h}"] if scale else []
    r = run_ff(["-v", "error", "-ss", f"{t:.3f}", "-i", str(video), "-an", "-frames:v", "1", *vf,
                "-f", "rawvideo", "-pix_fmt", "gray", "-"])
    return r.stdout[:w * h] if len(r.stdout) >= w * h else None


def gray_frames(video: Path, a: float, b: float, fps: float, w: int, h: int):
    p = subprocess.Popen([ffmpeg_exe(), "-v", "error", "-ss", f"{a:.3f}", "-to", f"{b:.3f}", "-i", str(video), "-an",
                          "-vf", f"fps={fps},scale={w}:{h}", "-f", "rawvideo", "-pix_fmt", "gray", "-"],
                         stdout=subprocess.PIPE, stderr=subprocess.DEVNULL)
    try:
        while True:
            buf = p.stdout.read(w * h)
            if len(buf) < w * h:
                break
            yield buf
    finally:
        p.stdout.close()
        p.wait()


def find_box(fr: bytes, w: int, h: int):
    """亮区（> 45）占中间一截 60% 以上的列和行，取外框。"""
    m = fr.translate(_BRIGHT)
    r0, r1 = round(h * 200 / 1080), round(h * 900 / 1080)
    c0, c1 = round(w * 600 / 1920), round(w * 1300 / 1920)
    cols = [x for x in range(w) if m[r0 * w + x:r1 * w + x:w].count(1) > 0.6 * (r1 - r0)]
    rows = [y for y in range(h) if m[y * w + c0:y * w + c1].count(1) > 0.6 * (c1 - c0)]
    if not cols or not rows:
        return None
    x0, x1, y0, y1 = cols[0], cols[-1], rows[0], rows[-1]
    if x1 - x0 < 0.4 * w or y1 - y0 < 0.4 * h:
        return None
    return x1 - x0 + 1, y1 - y0 + 1, x0, y0


def band_of(box, w: int, h: int, sw: int, sh: int):
    """幻灯片框上方、屏幕顶边下面的那条带子（缩放后的坐标）。全屏放映时它是纯黑的，切到终端、浏览器、PPT 编辑界面就有内容。"""
    bw, _, x, y = box
    if y < 16:
        return None
    k, kx = sh / h, sw / w
    y0, y1 = int(y * 0.5 * k), max(int(y * 0.5 * k) + 1, int((y - 4) * k))
    x0, x1 = int((x + 0.05 * bw) * kx), int((x + 0.95 * bw) * kx)
    return y0, y1, x0, x1


def band_mean(fr: bytes, band, sw: int) -> float:
    y0, y1, x0, x1 = band
    return sum(sum(fr[y * sw + x0:y * sw + x1]) for y in range(y0, y1)) / ((y1 - y0) * (x1 - x0))


def speech_spans(video: Path, dur: float, noise: int = -35) -> list[tuple[float, float]]:
    log = run_ff(["-vn", "-i", str(video), "-af", f"silencedetect=noise={noise}dB:d=0.5", "-f", "null", "-"],
                 text=True, encoding="utf-8", errors="replace").stderr
    st = [max(float(x), 0) for x in re.findall(r"silence_start: (-?[\d.]+)", log)]
    en = [float(x) for x in re.findall(r"silence_end: ([\d.]+)", log)]
    sil = list(zip(st, en + [dur] * (len(st) - len(en))))
    spans, pos = [], 0.0
    for a, b in sil:
        if a - pos >= 0.5:
            spans.append((pos, a))
        pos = b
    if dur - pos >= 0.5:
        spans.append((pos, dur))
    return spans


def silence_noise(folder: Path) -> int:
    """剪静音的门限：比转写切段用的门限再低 5dB（只剪真没声音的地方）；还没转写就用 -40dB。"""
    try:
        noise = json.loads((folder / PROGRESS).read_text(encoding="utf-8")).get("noise")
    except (OSError, ValueError):
        noise = None
    return int(noise) - 5 if isinstance(noise, (int, float)) else -40


def long_silences(video: Path, start: float, end: float, min_len: float, noise: int,
                  pad: float = SILENCE_PAD) -> list[tuple[float, float]]:
    """start–end 里 min_len 秒以上没声音的地方，两头各留 pad 秒，返回要剪掉的段（原视频时间）。"""
    log = run_ff(["-ss", f"{start:.3f}", "-to", f"{end:.3f}", "-vn", "-i", str(video),
                  "-af", f"silencedetect=noise={noise}dB:d={min_len}", "-f", "null", "-"],
                 text=True, encoding="utf-8", errors="replace").stderr
    st = [max(float(x), 0) + start for x in re.findall(r"silence_start: (-?[\d.]+)", log)]
    en = [float(x) + start for x in re.findall(r"silence_end: ([\d.]+)", log)]
    out = []
    for a, b in zip(st, en + [end] * (len(st) - len(en))):
        a, b = a + pad, min(b, end) - pad
        if b - a >= min(0.3, min_len - 2 * pad):
            out.append((round(a, 2), round(b, 2)))
    return out


def silence_note(cuts: list[tuple[float, float]]) -> str:
    if not cuts:
        return "0 处"
    tot = sum(b - a for a, b in cuts)
    top = sorted(cuts, key=lambda r: r[0] - r[1])[:3]
    return (f"{len(cuts)} 处，共 {f'{int(tot // 60)} 分 {int(tot % 60)} 秒' if tot >= 60 else f'{tot:.0f} 秒'}；最长的 "
            + "、".join(f"{tfmt(a)}–{tfmt(b)}（{b - a:.0f} 秒）" for a, b in sorted(top)))


def save_png(video: Path, t: float, vf: str, dst: Path) -> None:
    run_ff(["-v", "error", "-y", "-ss", f"{t:.3f}", "-i", str(video), "-frames:v", "1", "-vf", vf, str(dst)])


def cmd_scan(a) -> int:
    src = _media(a.video)
    info = probe(src)
    w, h, dur = info["w"], info["h"], info["dur"]
    if not w:
        raise UserError(f"「{src.name}」没有画面，不用剪辑，直接转写字幕即可")
    out = _out_dir(src, a.out)
    chk = out / CHECK_DIR
    chk.mkdir(parents=True, exist_ok=True)
    for old in chk.glob("*.png"):
        old.unlink()
    talk = a.mode == TALK or (h > w and a.mode != "录屏")
    print(f"扫描「{src.name}」：{w}×{h}，长 {hms(dur)}。只在本机分析画面和声音，不上传、不扣费。")
    if talk:
        return scan_talk(a, src, out, chk, w, h, dur)

    # 1. 幻灯片框：均匀抽 15 帧，取出现最多的框；框上方带子不黑的（演示画面）不算
    boxes = []
    for k in range(15):
        fr = gray_frame(src, dur * (k + 0.5) / 15, w, h)
        bx = fr and find_box(fr, w, h)
        bd = bx and band_of(bx, w, h, w, h)
        if bx and bd and band_mean(fr, bd, w) < BAND_DARK:
            boxes.append(bx)
    box = max(set(boxes), key=boxes.count) if boxes else None
    if box and box[0] >= w * 0.97 and box[1] >= h * 0.97:
        box = None
    sw = 384
    sh = round(h * sw / w / 2) * 2
    band = box and band_of(box, w, h, sw, sh)

    # 2. 分段：1 秒一帧判断幻灯片 / 其他，1–2 秒的闪动并进前后，切换点再按 0.1 秒精扫
    segs = [["幻灯片", 0.0, dur]]
    if band:
        print("  逐秒看画面……")
        modes = ["幻灯片" if band_mean(fr, band, sw) < BAND_DARK else "其他" for fr in gray_frames(src, 0, dur, 1, sw, sh)]
        runs = []
        for i, m in enumerate(modes):
            if runs and runs[-1][0] == m:
                runs[-1][2] = i + 1
            else:
                runs.append([m, i, i + 1])
        changed = True
        while changed and len(runs) > 1:
            changed = False
            for j, r in enumerate(runs):
                if r[2] - r[1] <= 2:
                    k = j - 1 if j > 0 else j + 1
                    lo, hi = min(r[1], runs[k][1]), max(r[2], runs[k][2])
                    runs[min(j, k)] = [runs[k][0], lo, hi]
                    del runs[max(j, k)]
                    merged = [runs[0]]
                    for r2 in runs[1:]:
                        if r2[0] == merged[-1][0]:
                            merged[-1][2] = r2[2]
                        else:
                            merged.append(r2)
                    runs = merged
                    changed = True
                    break
        segs = []
        for j, (m, i0, i1) in enumerate(runs):
            t0 = 0.0
            if j:
                t0 = float(i0)
                for n, fr in enumerate(gray_frames(src, i0 - 1, i0 + 1.05, 10, sw, sh)):   # 1 秒一帧取的是每秒后半截的画面
                    if ("幻灯片" if band_mean(fr, band, sw) < BAND_DARK else "其他") == m:
                        t0 = i0 - 1 + n / 10
                        break
                segs[-1][2] = t0
            segs.append([m, t0, dur])

    # 3. 头尾：第一句话前留 0.5 秒，最后一句话后留 1 秒；中间 3 秒以上的静音（等 AI 输出、操作电脑）列出来，默认剪掉
    spans = speech_spans(src, dur)
    if spans:
        start, end = max(0.0, spans[0][0] - 0.5), min(dur, spans[-1][1] + 1.0)
    else:
        start, end = 0.0, dur
    sil = long_silences(src, start, end, SILENCE_MIN, silence_noise(out)) if spans else []

    # 4. 每段抽一帧，加两张排好版的预览
    dbox = default_demo_box(box, w, h)
    vf_prev = "scale=960:-2"
    lines = []
    for n, (m, t0, t1) in enumerate(segs, 1):
        mid = (t0 + t1) / 2
        note = ""
        fr = gray_frame(src, mid, sw, sh, scale=True)
        if fr and fr.translate(_DARK).count(1) > 0.75 * len(fr) and m == "其他":
            note = "，多半是黑屏或参会者宫格"
        name = f"段{n:02d}-{m}-{tfmt(t0).replace(':', '分', 1)}.png"
        if n <= 40:
            save_png(src, mid, vf_prev, chk / name)
        lines.append((m, t0, t1, note, name))
    slide_at = next(((t0 + t1) / 2 for m, t0, t1, *_ in lines if m == "幻灯片" and t1 > start and t0 < end), None)
    demo_at = next(((t0 + t1) / 2 for m, t0, t1, *_ in lines if m == "其他" and t1 > start and t0 < end), None)
    if box and slide_at is not None:
        save_png(src, slide_at, slide_vf(box, w, h) + "," + vf_prev, chk / "预览-幻灯片排版.png")
    if demo_at is not None:
        save_png(src, demo_at, demo_vf(dbox, w, h) + "," + vf_prev, chk / "预览-演示排版.png")
    save_png(src, min(start + 1, dur - 0.1), vf_prev, chk / f"开头-{tfmt(start + 1).replace(':', '分', 1)}.png")
    save_png(src, max(end - 1, 0), vf_prev, chk / f"结尾-{tfmt(end - 1).replace(':', '分', 1)}.png")

    demo = [(max(t0, start), min(t1, end)) for m, t0, t1, note, _ in lines if m == "其他" and not note and t1 > start and t0 < end]
    grids = [(max(t0, start), min(t1, end)) for m, t0, t1, note, _ in lines if m == "其他" and note and t1 > start and t0 < end]
    rng = lambda rs: " ".join(f"{tfmt(x)}-{tfmt(y)}" for x, y in rs)
    text = [f"# 剪辑设置：burn 按这里剪辑，由 scan 生成（{time.strftime('%Y-%m-%d %H:%M')}）。",
            "# 时间都是原视频里的时间，写秒数或 分:秒；多段用空格隔开，每段写 起-止。# 后面是说明。",
            f"开始 = {tfmt(start)}      # 第一句话前 0.5 秒。开头说错重说的，改到重新开讲前",
            f"结束 = {tfmt(end)}      # 最后一句话后 1 秒",
            f"剪静音 = {SILENCE_MIN:g}      # 剪掉这么多秒以上没声音的地方（等 AI 输出、操作电脑），两头各留 {SILENCE_PAD} 秒；"
            f"不剪写「无」。按现在的设置找到 {silence_note(sil)}",
            "剪掉 =      # 中间要剪掉的段（说错重说等）",
            f"幻灯片框 = {':'.join(map(str, box)) if box else '无'}      # 宽:高:左:上，裁出幻灯片放大到满屏；写「无」不裁剪",
            "演示 = " + rng(demo) + "      # 终端、浏览器、PPT 编辑界面等：缩小贴顶，底部留出字幕带",
            f"演示框 = {':'.join(map(str, dbox))}      # 演示段裁哪一块（去掉菜单栏和 Dock）",
            "定格 = " + " ".join(f"{tfmt(x)}-{tfmt(y)}@{tfmt(max(x - 1, 0))}" for x, y in grids)
            + "      # 这段画面换成 @ 那一刻的画面，声音不动（遮参会者宫格、黑屏等）",
            "静音 =      # 咳嗽等要静音的地方，如 51:07.0-51:07.3"]
    dst = out / EDIT_NAME
    if dst.exists():
        dst = out / "剪辑设置.建议.txt"
    dst.write_text("\n".join(text) + "\n", encoding="utf-8")

    print(f"幻灯片框：{':'.join(map(str, box)) + '（宽:高:左:上）' if box else '没找到带黑边的幻灯片画面，不裁剪'}")
    if box and not band:
        print("  幻灯片上方没有黑边，分不出演示段，全片按幻灯片处理")
    print(f"建议头尾：{tfmt(start)} – {tfmt(end)}（按说话的声音，成片约 {hms(end - start)}）")
    print("画面分段：")
    for m, t0, t1, note, name in lines:
        tag = "" if t1 > start and t0 < end else "（在头尾之外）"
        print(f"  {tfmt(t0)} – {tfmt(t1)}  {m}{note}{tag}  {name if lines.index((m, t0, t1, note, name)) < 40 else ''}")
    if sil:
        print(f"{SILENCE_MIN:g} 秒以上的静音：{silence_note(sil)}。已写成「剪静音 = {SILENCE_MIN:g}」，烧录时剪掉，不剪改成「无」")
    print(f"已写入：{dst}")
    print(f"截图：{chk}（每段一张；预览-*.png 是排好版的样子）")
    print("下一步：Codex 看截图确认分段（「其他」里可能有演示、PPT 编辑界面、参会者宫格、头像画面），"
          f"再对照字幕找说错重说的地方，把头尾、剪掉、演示、定格列给用户确认后改 {EDIT_NAME}，然后试烧一小段。")
    return 0


# ---------------------------------------------------------------- 口播：稿子、重说、剪辑要点

_NOTE_RX = re.compile(r"<!--\s*画面\s*[：:]\s*(.*?)\s*-->", re.S)
_CN_NUM = str.maketrans("〇零一二两三四五六七八九", "001223456789")
_RETAKE_WORDS = re.compile(r"说错了|说错|重新说|重说|重新来|重来|再来一遍|再说一遍|不对不对|刚才那句|这句不要")
_NUM_RX = re.compile(r"\d+(?:点\d+)?")
RETAKE_RUN = 5      # 连续这么多字说了两遍才算重说
RETAKE_SPAN = 60    # 两遍的开头最多隔这么多字


def spoken_key(t: str) -> str:
    """比对用的写法：去标点、数字统一成阿拉伯数字，「0.5」「零点五」写法一样。每个字对应原文一个字，不改长度以外的顺序。"""
    t = t.translate(_CN_NUM).lower()
    t = re.sub(r"(?<=\d)\.(?=\d)", "点", t)
    return _PUNCT.sub("", t)


def parse_talk_script(path: Path) -> dict:
    """talk-script.md → 每句的文字、所在小节、句前的画面提示、**重读** 的词、目标时长（秒）。"""
    md = read_text_any(path).replace("\r\n", "\n")
    md = _NOTE_RX.sub(lambda m: "\n\x00" + " ".join(m.group(1).split()) + "\n", md)
    md = re.sub(r"<!--.*?-->", "", md, flags=re.S)
    lines, notes, sect, target = [], [], "", None
    for ln in md.split("\n"):
        s = ln.strip()
        if s.startswith("\x00"):
            notes.append(s[1:])
        elif s.startswith("#"):
            m = re.match(r"^#{2,6}\s+(.+)$", s)
            sect = m.group(1).strip() if m else sect
        elif s.startswith("时长"):
            m = re.search(r"(\d+(?:\.\d+)?)\s*(分钟|分|秒)", s)
            target = float(m[1]) * (1 if m[2] == "秒" else 60) if m else target
        elif s and not re.fullmatch(r"[-*_]{3,}", s):
            plain = s.replace("**", "")
            lines.append({"text": plain, "key": spoken_key(plain), "sect": sect, "notes": notes})
            notes = []
    if not lines:
        raise UserError(f"「{path.name}」里没读出口播稿的句子")
    hl = list(dict.fromkeys(re.findall(r"\*\*(.+?)\*\*", md)))
    return {"lines": lines, "hl": hl, "target": target, "tail": notes}


def script_terms(sc: dict) -> str:
    """稿子里的英文、缩写和重读词，转写时当术语传进去。不传整篇稿子：模型会照稿子写，念错的地方就查不出来了。"""
    words = re.findall(r"[A-Za-z][A-Za-z0-9/+.-]+", " ".join(x["text"] for x in sc["lines"]))
    return ",".join(dict.fromkeys([*words, *sc["hl"]]))[:300]


def char_stream(prog: dict) -> list[tuple[str, float, float]]:
    """把转写原文（不去结巴）摊成一个个字，每个字带时间；段内按字数平均分。"""
    out = []
    rech = prog.get("recheck", {})
    for i, (a, b) in enumerate(prog["chunks"]):
        rec = prog.get("done", {}).get(str(i))
        if rec is None:
            continue
        key = spoken_key(rech.get(str(i), {}).get("final", rec["text"]))
        d = (b - a) / max(len(key), 1)
        out += [(c, a + n * d, a + (n + 1) * d) for n, c in enumerate(key)]
    return out


def run_weight(t: str) -> int:
    """汉字一个算一个，一串英文或数字算一个：mol/L 念两遍不等于说了五个字。"""
    return len(re.findall(rf"[{_HAN}]|[^{_HAN}]+", t))


def find_retakes(st: list[tuple[str, float, float]]) -> list[list]:
    """同一串话说了两遍：留后一遍，剪掉前一遍和它后面没说完的尾巴。返回 [字起, 字止, 重复几个字]（字止是后一遍的第一个字）。
    没说完的尾巴比重复的部分还长，多半是排比或者前后呼应，不算重说。"""
    text = "".join(c[0] for c in st)
    found, p = [], 0
    while p < len(text) - RETAKE_RUN:
        best, size = None, 0
        for q in range(p + RETAKE_RUN, min(p + RETAKE_SPAN, len(text) - RETAKE_RUN + 1)):
            n = 0
            while q + n < len(text) and p + n < q and text[p + n] == text[q + n]:
                n += 1
            w = run_weight(text[p:p + n])
            if w >= RETAKE_RUN and q - p - n <= n and n > size:
                best, size = q, n
        if best:
            found.append([p, best, size])
            p = best
        else:
            p += 1
    return found


def short_pauses(video: Path, start: float, end: float, noise: int) -> list[tuple[float, float]]:
    log = run_ff(["-ss", f"{start:.3f}", "-to", f"{end:.3f}", "-vn", "-i", str(video),
                  "-af", f"silencedetect=noise={noise}dB:d=0.12", "-f", "null", "-"],
                 text=True, encoding="utf-8", errors="replace").stderr
    st = [max(float(x), 0) + start for x in re.findall(r"silence_start: (-?[\d.]+)", log)]
    en = [float(x) + start for x in re.findall(r"silence_end: ([\d.]+)", log)]
    return list(zip(st, en))


def snap(t: float, pauses: list, reach: float = 0.7) -> tuple[float, bool]:
    """把估算的时间挪到最近的停顿里。转写时间是按字数估的，直接下刀容易切在字中间。"""
    near = [(min(abs(t - a), abs(t - b)) if not a <= t <= b else 0, a, b) for a, b in pauses]
    near = [x for x in near if x[0] <= reach]
    if not near:
        return t, False
    _, a, b = min(near)
    return (a + b) / 2, True


def align_script(sc: dict, st: list) -> dict:
    """稿子和实际念的逐字比：哪句漏了、哪句的数字不一样、哪些话稿子里没有、每句在视频里的时间。"""
    from difflib import SequenceMatcher
    said = "".join(c[0] for c in st)
    plan_txt, owner = "", []
    for n, x in enumerate(sc["lines"]):
        plan_txt += x["key"]
        owner += [n] * len(x["key"])
    sm = SequenceMatcher(None, plan_txt, said, autojunk=False)
    hits: dict[int, list[int]] = {}
    used = [False] * len(said)
    for i, j, k in sm.get_matching_blocks():
        if k < 2:
            continue
        for d in range(k):
            hits.setdefault(owner[i + d], []).append(j + d)
            used[j + d] = True
    missed, nums, times = [], [], {}
    for n, x in enumerate(sc["lines"]):
        got = hits.get(n, [])
        if len(got) < 0.5 * max(len(x["key"]), 1):
            missed.append(x["text"])
        if got:
            times[n] = (st[got[0]][1], st[got[-1]][2])
            part = said[got[0]:got[-1] + 1]
            a, b = _NUM_RX.findall(x["key"]), _NUM_RX.findall(part)
            if a != b and len(got) >= 0.5 * len(x["key"]):
                nums.append((times[n][0], x["text"], part))
    extra, i = [], 0
    while i < len(said):
        if used[i]:
            i += 1
            continue
        j = i
        while j < len(said) and not used[j]:
            j += 1
        if j - i >= 8:
            extra.append((st[i][1], st[j - 1][2], said[i:j]))
        i = j
    return {"missed": missed, "nums": nums, "extra": extra, "times": times}


def cmd_points(a) -> int:
    out = Path(a.folder).expanduser().resolve()
    if out.is_file():
        out = out.parent
    if not (out / PROGRESS).exists():
        raise UserError(f"「{out}」里没有 {PROGRESS}，先运行 transcribe")
    prog = json.loads((out / PROGRESS).read_text(encoding="utf-8"))
    if not prog.get("finished"):
        raise UserError("这个视频还没有转写完。请先把 transcribe 原命令再运行一次，会从断点继续")
    video = Path(prog.get("video") or "")
    if not video.is_file():
        raise UserError(f"找不到原视频：{video}")
    info = probe(video)
    ed = load_edit(out / EDIT_NAME, info["w"], info["h"]) if (out / EDIT_NAME).exists() else {}
    start, end = ed.get("start") or prog["start"], ed.get("end") or prog["end"]
    script = a.script or ed.get("script")
    sc = None
    if script:
        f = Path(script).expanduser()
        f = f / "talk-script.md" if f.is_dir() else f
        if not f.is_file():
            raise UserError(f"找不到口播稿：{f}")
        sc = parse_talk_script(f)
    done_cuts = ed.get("cuts", [])
    st = char_stream(prog)
    pauses = short_pauses(video, start, end, silence_noise(out))
    said = "".join(c[0] for c in st)

    picks = []                      # (起, 止, 类别, 说明, 接缝在不在停顿上)
    plan_keys = "".join(x["key"] for x in sc["lines"]) if sc else ""
    for p, q, n in find_retakes(st):
        (x, ok1), (y, ok2) = snap(st[p][1], pauses), snap(st[q][1], pauses)
        rep_txt = said[p:p + n]
        if plan_keys.count(rep_txt) >= 2:     # 稿子里本来就说两遍（排比、前后呼应），不是重说
            continue
        sure = (rep_txt in plan_keys) if sc else (n == q - p or run_weight(rep_txt) >= 8)
        picks.append((x, y, "重说", f"「{said[p:q][:24]}」后面又从「{said[q:q + 8]}」说了一遍，留后一遍",
                      ok1 and ok2 and sure))
    heads = [a for a, _ in prog["chunks"]]
    for m in _RETAKE_WORDS.finditer(said):
        t0 = st[m.start()][1]
        i = max(n for n, a in enumerate(heads) if a <= t0 + 1e-6)
        if i and t0 - heads[i] < 0.5:  # 「说错了」开头的一段：说错的是上一段
            i -= 1
        x, y = snap(heads[i], pauses)[0], snap(st[min(m.end(), len(st)) - 1][2], pauses)[0]
        picks.append((x, y, "说错", f"说了「{m.group(0)}」，前面那句要听一下从哪里剪", False))
    for i, (x, y) in enumerate(prog["chunks"]):
        rec = prog.get("done", {}).get(str(i))
        bare = re.sub(r"[，。、！？\s]", "", rec["text"]) if rec else ""
        if bare and bare in FILLERS:
            picks.append((x, y, "口头语", f"这一小段只有「{bare}」", True))
    picks.sort()
    keep = []
    for c in picks:
        if keep and c[0] < keep[-1][1]:
            continue
        if any(x < c[1] and c[0] < y for x, y in done_cuts):
            continue
        keep.append(c)

    al = None
    if sc:
        survive = [c for c in st if not any(x <= c[1] < y for x, y, *_ in keep) and not any(x <= c[1] < y for x, y in done_cuts)]
        al = align_script(sc, survive)
    sil = []
    if ed.get("silence"):
        sil = long_silences(video, start, end, ed["silence"], silence_noise(out), silence_pad(ed.get("mode", "")))
    fmap, total = time_map(keep_pieces(start, end, done_cuts + sil + [(x, y) for x, y, *_ in keep]))
    at = lambda t: tfmt((fmap(t, t + 0.05) or (0, 0))[0])  # noqa: E731

    L = [f"# 剪辑要点：由 points 生成（{time.strftime('%Y-%m-%d %H:%M')}），不扣费。时间都是原视频里的时间，「成片」是全部照建议剪完后的时间。",
         f"# 建议只是建议：听过、本人同意后才写进 {EDIT_NAME} 的「剪掉」；转写时间是按字数估的，标了「听一下」的要对照视频定。", ""]
    L.append(f"## 建议剪掉（{len(keep)} 处）")
    for x, y, kind, why, ok in keep:
        L.append(f"{tfmt(x)}-{tfmt(y)}  {kind}（{y - x:.1f} 秒）：{why}" + ("" if ok else "  ← 听一下"))
    if keep:
        L += ["", "全部同意时这样写：", "剪掉 = " + " ".join(f"{tfmt(x)}-{tfmt(y)}" for x, y, *_ in keep)]
    else:
        L.append("没找到重说和说错。")
    if al:
        L += ["", f"## 和稿子不一样（漏说 {len(al['missed'])}，数字不同 {len(al['nums'])}，稿子外 {len(al['extra'])}）"]
        L += [f"漏说：{t}" for t in al["missed"]]
        L += [f"{tfmt(t)}  数字不同：稿子「{s}」，念的是「{p}」" for t, s, p in al["nums"]]
        L += [f"{tfmt(x)}-{tfmt(y)}  稿子里没有：{t[:30]}" for x, y, t in al["extra"]]
        L += ["", "## 插画面（稿子里的「画面」提示）"]
        marks = [(n, note) for n, ln in enumerate(sc["lines"]) for note in ln["notes"]]
        for n, note in marks:
            t = al["times"].get(n)
            L.append(f"成片 {at(t[0])}（原视频 {tfmt(t[0])}，「{sc['lines'][n]['text'][:14]}」起）：{note}" if t
                     else f"找不到位置（这句漏说了）：{note}")
        if not marks:
            L.append("稿子里没写画面提示。")
    L += ["", "## 节奏", f"照建议剪完后成片约 {tfmt(total)}"
          + (f"（稿子目标 {tfmt(sc['target'])}）" if sc and sc["target"] else "")]
    voiced = sum(max(0, min(y, end) - max(x, start)) for x, y in prog["chunks"])
    if voiced > 0:
        L.append(f"语速约每分钟 {len(said) / voiced * 60:.0f} 字（口播一般 220～300 字）")
    if sc and al:
        hook = [al["times"][n][1] for n, x in enumerate(sc["lines"]) if x["sect"] == "开头" and n in al["times"]]
        if hook:
            secs = (fmap(start, max(hook)) or (0, 0))[1]
            L.append(f"开头说完在成片第 {secs:.1f} 秒" + ("，超过 3 秒，开头可以再收一收" if secs > 3 else ""))
    (out / POINTS_NAME).write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(x for x in L[3:] if x))
    print(f"已写入：{out / POINTS_NAME}（本机分析，没有调用转写，没有扣费）")
    print(f"下一步：把建议剪掉的列给本人，对照视频听过、同意后写进 {EDIT_NAME} 的「剪掉」，再试烧。")
    return 0


def scan_talk(a, src: Path, out: Path, chk: Path, w: int, h: int, dur: float) -> int:
    """口播：不找幻灯片，只定头尾、找句间停顿，带上稿子和重读词。"""
    sc, script = None, ""
    if a.script:
        f = Path(a.script).expanduser().resolve()
        f = f / "talk-script.md" if f.is_dir() else f
        if not f.is_file():
            raise UserError(f"找不到口播稿：{f}")
        sc, script = parse_talk_script(f), str(f)
    spans = speech_spans(src, dur)
    start, end = (max(0.0, spans[0][0] - 0.3), min(dur, spans[-1][1] + 0.6)) if spans else (0.0, dur)
    sil = long_silences(src, start, end, TALK_SILENCE, silence_noise(out), TALK_PAD) if spans else []
    vf_prev = "scale=-2:960" if h > w else "scale=960:-2"
    save_png(src, min(start + 0.5, dur - 0.1), vf_prev, chk / f"开头-{tfmt(start + 0.5).replace(':', '分', 1)}.png")
    save_png(src, (start + end) / 2, vf_prev, chk / f"中间-{tfmt((start + end) / 2).replace(':', '分', 1)}.png")
    save_png(src, max(end - 0.5, 0), vf_prev, chk / f"结尾-{tfmt(end - 0.5).replace(':', '分', 1)}.png")
    hl = " ".join(sc["hl"]) if sc else ""
    text = [f"# 剪辑设置：burn 按这里剪辑，由 scan 生成（{time.strftime('%Y-%m-%d %H:%M')}，口播模式）。",
            "# 时间都是原视频里的时间，写秒数或 分:秒；多段用空格隔开，每段写 起-止。# 后面是说明。",
            f"模式 = {TALK}      # 字幕大字、一行、放在画面下方三分之一处；改成「录屏」按会议录屏处理",
            f"开始 = {tfmt(start)}      # 第一句话前 0.3 秒。开头试了几次的，改到正式开讲前",
            f"结束 = {tfmt(end)}      # 最后一句话后 0.6 秒",
            f"剪静音 = {TALK_SILENCE:g}      # 句间停顿超过这么多秒的剪掉，两头各留 {TALK_PAD} 秒；不剪写「无」。"
            f"按现在的设置找到 {silence_note(sil)}",
            "剪掉 =      # 说错重说、口头语：transcribe 后运行 points 找，本人听过同意再写",
            f"稿子 = {script}      # 口播稿 talk-script.md，points 拿它对照漏说、数字、插画面的位置；没有就空着",
            f"重点词 = {hl}      # 字幕里换成黄色的词，空格隔开；默认取稿子里 **重读** 的词",
            "跳切放大 =      # 「剪掉」的接缝处换一次景别，放大几 %（如 8），接缝不那么跳；不放大空着",
            "静音 =      # 咳嗽等要静音的地方，如 0:51.0-0:51.3"]
    dst = out / EDIT_NAME
    if dst.exists():
        dst = out / "剪辑设置.建议.txt"
    dst.write_text("\n".join(text) + "\n", encoding="utf-8")
    print(f"口播模式（{'竖屏' if h > w else '按 --mode'}）：不找幻灯片框，字幕按口播样式烧")
    print(f"建议头尾：{tfmt(start)} – {tfmt(end)}（按说话的声音，约 {hms(end - start)}）")
    print(f"{TALK_SILENCE:g} 秒以上的句间停顿：{silence_note(sil)}；烧录时剪掉，剪完句间约 {2 * TALK_PAD:g} 秒")
    if sc:
        print(f"口播稿：{script}（{len(sc['lines'])} 句" + (f"，重读词 {hl}" if hl else "") + "）")
        terms = script_terms(sc)
        if terms:
            print(f"转写时加上：--terms \"{terms}\"")
    print(f"已写入：{dst}")
    print(f"截图：{chk}（开头、中间、结尾）")
    print("下一步：transcribe 转写，再运行 points 找说错重说的地方、对照稿子、标出插画面的位置。")
    return 0


# ---------------------------------------------------------------- join / seams：分段录、重录的课

PARTS_NAME = "分段.txt"
JOIN_STATE = ".拼接.json"
JOIN_LUFS = -20.7       # 各段响度统一到这个值，接缝处音量不跳
FADE = 0.03             # 每段两头 30ms 淡入淡出，接缝不爆音
LEAD, TAIL = 0.3, 0.35  # 切点放在停顿里：开口前留 0.3 秒，说完后留 0.35 秒
SEAM_SEC = 4.0          # 接缝试听：前后各 4 秒
_FADE_AF = f"afade=t=in:d={FADE},areverse,afade=t=in:d={FADE},areverse"


def _natural(p: Path) -> list:
    """meeting_7 排在 meeting_12 前面。"""
    return [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", p.name)]


def keep_until(name: str) -> float | None:
    """文件名里标的保留截止：「06-11.27以后不要」「1 保留到8分25秒」→ 秒数。"""
    m = (re.search(r"(\d+)[.:：分](\d+(?:\.\d+)?)秒?(?:以后|之后)(?:的)?(?:都)?不要", name)
         or re.search(r"保留到(\d+)[.:：分](\d+(?:\.\d+)?)秒?", name))
    return int(m[1]) * 60 + float(m[2]) if m else None


SNAP_MAX = 1.5          # 切点最多挪这么远；再远多半是门限不对（声音小被当成了静音），不挪


def snap_in(t: float, pauses: list, floor: float = 0.0) -> float:
    """开口的时间挪进它前面的停顿里，开口前留 LEAD 秒。"""
    x = _snap_in(t, pauses, floor)
    return x if abs(x - t) <= SNAP_MAX else t


def snap_out(t: float, pauses: list, ceil: float) -> float:
    """说完的时间挪进它后面的停顿里，说完后留 TAIL 秒。"""
    x = _snap_out(t, pauses, ceil)
    return x if abs(x - t) <= SNAP_MAX else t


def _snap_in(t: float, pauses: list, floor: float) -> float:
    for a, b in pauses:
        if a <= t < b:
            return max(a, b - LEAD, floor)
    near = [(abs(b - t), a, b) for a, b in pauses if t - 1.0 <= b <= t + 0.4]
    if near:
        _, a, b = min(near)
        return max(a, b - LEAD, floor)
    return max(t - 0.15, floor)


def _snap_out(t: float, pauses: list, ceil: float) -> float:
    for a, b in pauses:
        if a < t <= b:
            return min(b, a + TAIL, ceil)
    near = [(abs(a - t), a, b) for a, b in pauses if t - 0.4 <= a <= t + 1.0]
    if near:
        _, a, b = min(near)
        return min(b, a + TAIL, ceil)
    return min(t + 0.15, ceil)


def _sec2(t: float) -> str:
    return f"{int(t // 60)}:{t % 60:05.2f}"


def fps_expr(f: float) -> str:
    """ffmpeg -i 显示的帧率是四舍五入的（15.17），还原成精确分数（91/6、30000/1001），统一帧率才不会时不时多一帧、少一帧。"""
    if abs(f - round(f)) < 0.02:
        return str(round(f))
    if abs(f * 1.001 - round(f * 1.001)) < 0.006:
        return f"{round(f * 1.001) * 1000}/1001"
    for d in (2, 3, 4, 6, 12):
        if abs(f * d - round(f * d)) < 0.04:
            return f"{round(f * d)}/{d}"
    return f"{f:.3f}"


def loudness(src: Path, a: float, b: float) -> float | None:
    log = run_ff(["-nostats", "-ss", f"{a:.3f}", "-to", f"{b:.3f}", "-i", str(src), "-vn", "-af", "ebur128", "-f", "null", "-"],
                 text=True, encoding="utf-8", errors="replace").stderr
    m = re.findall(r"I:\s+(-?[\d.]+) LUFS", log)
    return float(m[-1]) if m and float(m[-1]) > -70 else None


def pause_noise(lufs: float | None) -> int:
    """停顿门限：比说话的响度低 18dB，限在 -55～-30dB。"""
    return -35 if lufs is None else int(max(-55, min(-30, lufs - 18)))


def seam_mp3(src: Path, a0: float, a1: float, b0: float, b1: float, dst: Path, src2: Path | None = None) -> None:
    """a0–a1 接 b0–b1（b 段可以在另一个文件里），和拼接时一样两头淡入淡出。"""
    run_ff(["-v", "error", "-y", "-ss", f"{a0:.3f}", "-to", f"{a1:.3f}", "-i", str(src),
            "-ss", f"{b0:.3f}", "-to", f"{b1:.3f}", "-i", str(src2 or src),
            "-filter_complex", f"[0:a]asetpts=PTS-STARTPTS,{_FADE_AF}[x];[1:a]asetpts=PTS-STARTPTS,{_FADE_AF}[y];"
                               "[x][y]concat=n=2:v=0:a=1", "-ac", "1", "-b:a", "96k", str(dst)])


def _parts_template(folder: Path, vids: list[Path]) -> str:
    L = [f"# 分段：join 按这里把各段拼成一条，由 join 生成（{time.strftime('%Y-%m-%d %H:%M')}）。",
         "# 每行一段：文件 起 止 音量。起、止是这个文件里的时间（分:秒）；止写 end 表示到结尾；音量写 auto（统一响度）或 +1.5 这样的 dB。",
         "# 同一个文件可以写几行（去掉中间说错的一截）；整个文件不要就在行首加 #。行尾 # 后面写为什么这么取，留给以后看。",
         "# 起止会自动挪进附近的停顿里（开口前留 0.3 秒、说完后留 0.35 秒），不会切在字中间。", ""]
    for v in vids:
        info = probe(v)
        spans = speech_spans(v, info["dur"], pause_noise(loudness(v, 0, info["dur"])))
        a = max(0.0, spans[0][0] - LEAD) if spans else 0.0
        b = min(info["dur"], spans[-1][1] + TAIL) if spans else info["dur"]
        why = f"{hms(info['dur'])}，第一句话到最后一句话"
        cut = keep_until(v.stem)
        if cut is not None and cut < b:
            b, why = cut, f"{hms(info['dur'])}，文件名写了 {hms(cut)} 以后不要"
        L.append(f"{shlex.quote(v.name)}  {_sec2(a)}  {_sec2(b)}  auto   # {why}")
    return "\n".join(L) + "\n"


def _read_parts(folder: Path, path: Path) -> list[dict]:
    rows = []
    for n, line in enumerate(read_text_any(path).splitlines(), 1):
        body, _, why = line.partition("#") if not line.lstrip().startswith("#") else ("", "", "")
        body = body.strip()
        if not body:
            continue
        try:
            f = shlex.split(body)
        except ValueError:
            f = []
        if len(f) not in (3, 4):
            raise UserError(f"{PARTS_NAME} 第 {n} 行要写「文件 起 止 音量」：{body}")
        src = folder / f[0]
        if not src.is_file():
            raise UserError(f"{PARTS_NAME} 第 {n} 行的文件不在「{folder.name}」里：{f[0]}")
        dur = probe(src)["dur"]
        try:
            a = parse_ts(_norm_edit(f[1]))
            b = dur if f[2].lower() == "end" else min(parse_ts(_norm_edit(f[2])), dur)
        except ValueError:
            raise UserError(f"{PARTS_NAME} 第 {n} 行的起止看不懂：{body}（写 分:秒，如 1:02.5）") from None
        if b <= a:
            raise UserError(f"{PARTS_NAME} 第 {n} 行止要晚于起：{body}")
        gain = f[3] if len(f) == 4 else "auto"
        if gain != "auto":
            try:
                float(gain.replace("dB", ""))
            except ValueError:
                raise UserError(f"{PARTS_NAME} 第 {n} 行的音量写 auto 或 dB 数（如 -1.5）：{body}") from None
        rows.append({"line": n, "file": f[0], "src": src, "dur": dur, "a": a, "b": b, "gain": gain, "why": why.strip()})
    if not rows:
        raise UserError(f"{PARTS_NAME} 里没有要拼的段")
    return rows


def cmd_join(a) -> int:
    folder = Path(a.folder).expanduser().resolve()
    if not folder.is_dir():
        raise UserError(f"「{a.folder}」不是文件夹。join 用来把一个文件夹里分段录的几个视频拼成一条；单个视频直接 scan")
    out = Path(a.out).expanduser().resolve() if a.out else folder.parent / f"{folder.name}_拼接"
    out.mkdir(parents=True, exist_ok=True)
    parts = out / PARTS_NAME
    if not parts.exists():
        vids = sorted((p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in MEDIA_EXT
                       and not p.name.startswith(".") and not re.search(r"剪辑版|字幕版|拼接", p.stem)), key=_natural)
        if not vids:
            raise UserError(f"「{folder.name}」里没有视频")
        print(f"「{folder.name}」里有 {len(vids)} 个视频，按文件名里的序号排（录制顺序）：")
        for v in vids:
            print(f"  {v.name}")
        print("  找每段的第一句和最后一句话……")
        parts.write_text(_parts_template(folder, vids), encoding="utf-8")
        print(f"已写入：{parts}")
        if not a.now:
            print("下一步：核对顺序（按文件名里的序号排的，不对就调整行的顺序）和每段起止（文件名里标的截止已经用上），"
                  "整个不要的文件在行首加 #，改好再运行一次 join 拼接。段内的说错重说等转写后写进剪辑设置.txt 的「剪掉」。")
            return 0

    rows = _read_parts(folder, parts)
    first = probe(rows[0]["src"])
    w, h = first["w"], first["h"]
    if not w:
        raise UserError(f"「{rows[0]['file']}」没有画面。join 只拼视频；录音可以分别转写")
    rates = [fps_expr(probe(p)["fps"] or 30.0) for p in dict.fromkeys(r["src"] for r in rows)]
    fps = max(rates, key=rates.count)      # 各段帧率略有不同（15、181/12），取多数

    moved, cache = [], {}
    for r in rows:                         # 起止挪进停顿；门限按这个文件的响度定，声音小的段也找得到停顿
        key = str(r["src"])
        if key not in cache:
            lu = loudness(r["src"], 0, r["dur"])
            cache[key] = short_pauses(r["src"], 0, r["dur"], pause_noise(lu))
        ps = cache[key]
        a2 = snap_in(r["a"], ps) if r["a"] > 0.05 else r["a"]
        b2 = snap_out(r["b"], ps, r["dur"]) if r["b"] < r["dur"] - 0.05 else r["b"]
        prev = rows[rows.index(r) - 1] if rows.index(r) else None
        if prev and prev["src"] == r["src"] and a2 < prev["b"] < r["b"]:      # 同一个文件前后两截，挪完不能重叠
            a2 = max(r["a"], prev["b"])
        if abs(a2 - r["a"]) >= 0.05 or abs(b2 - r["b"]) >= 0.05:
            moved.append(f"  {r['file']} {_sec2(r['a'])}–{_sec2(r['b'])} → {_sec2(a2)}–{_sec2(b2)}")
        r["a"], r["b"] = round(a2, 2), round(b2, 2)
    for r in rows:
        if r["gain"] == "auto":
            lu = loudness(r["src"], r["a"], r["b"])
            r["db"] = round(max(-12.0, min(12.0, JOIN_LUFS - lu)), 1) if lu is not None else 0.0
            r["lufs"] = lu
            if lu is not None and abs(JOIN_LUFS - lu) > 12:
                print(f"  注意：{r['file']} {_sec2(r['a'])}–{_sec2(r['b'])} 声音特别{'小' if lu < JOIN_LUFS else '大'}"
                      f"（{lu:.1f} LUFS），音量最多调 12 dB，听一下这段是不是录坏了")
        else:
            r["db"] = float(r["gain"].replace("dB", ""))

    name = folder.name
    dst = out / f"{name}-拼接.mp4"
    sig = json.dumps([fps, w, h] + [[r["file"], r["a"], r["b"], r["db"], fingerprint(r["src"])] for r in rows], ensure_ascii=False)
    state = out / JOIN_STATE
    old = json.loads(state.read_text(encoding="utf-8")) if state.exists() else {}
    same = old.get("sig") == sig and dst.exists() and old.get("out") == fingerprint(dst)
    if not same:
        if dst.exists() and any(p.is_dir() and (p / PROGRESS).exists() for p in out.iterdir()):
            print(f"  注意：分段改了，要重新拼接。之前对「{dst.name}」的转写对不上了，拼完后把旧的「{dst.stem}_字幕」文件夹改名再转写")
        args, g, cat = [], "", ""
        for i, r in enumerate(rows):
            args += ["-ss", f"{r['a']:.3f}", "-to", f"{r['b']:.3f}", "-i", str(r["src"])]
            g += (f"[{i}:v]fps={fps},scale={w}:{h}:force_original_aspect_ratio=decrease,"
                  f"pad={w}:{h}:(ow-iw)/2:(oh-ih)/2,setsar=1,setpts=PTS-STARTPTS[v{i}];"
                  f"[{i}:a]aresample=48000,aformat=channel_layouts=stereo,asetpts=PTS-STARTPTS,"
                  f"volume={r['db']}dB,{_FADE_AF}[a{i}];")
            cat += f"[v{i}][a{i}]"
        g += f"{cat}concat=n={len(rows)}:v=1:a=1[v][a]"
        total = sum(r["b"] - r["a"] for r in rows)
        print(f"拼接 {len(rows)} 段，共 {hms(total)}（统一 {fps} 帧、响度 {JOIN_LUFS} LUFS，接缝两头淡入淡出）……")
        tmp = dst.with_name(f".{dst.stem}.part.mp4")
        r = subprocess.run([ffmpeg_exe(), "-hide_banner", "-loglevel", "error", "-stats", "-y", *args, "-filter_complex", g,
                            "-map", "[v]", "-map", "[a]", "-c:v", "libx264", "-preset", "faster", "-crf", "16",
                            "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", "160k", "-movflags", "+faststart", str(tmp)])
        if r.returncode != 0 or not tmp.exists():
            raise UserError("拼接失败，见上面 ffmpeg 的报错。磁盘空间不够、视频正在被别的软件占用都会这样")
        tmp.replace(dst)

    seams_dir = out / "接缝试听"
    seams_dir.mkdir(exist_ok=True)
    for f in seams_dir.glob("接缝*.mp3"):
        f.unlink()
    pos, L = 0.0, [f"# 拼接结果（{time.strftime('%Y-%m-%d %H:%M')}）：{dst.name}，时间是拼接后视频里的时间", ""]
    for i, r in enumerate(rows):
        d = r["b"] - r["a"]
        lu = f"，原 {r['lufs']:.1f} LUFS" if r.get("lufs") is not None else ""
        L.append(f"{i + 1}. {tfmt(pos)}–{tfmt(pos + d)}  {r['file']} {_sec2(r['a'])}–{_sec2(r['b'])}  音量 {r['db']:+.1f} dB{lu}"
                 + (f"  # {r['why']}" if r["why"] else ""))
        pos += d
    L += ["", "## 接缝试听（接缝试听/接缝NN.mp3：前一段最后 4 秒 + 后一段开头 4 秒），听接得顺不顺、有没有吞字、有没有重复"]
    for i, (r, s) in enumerate(zip(rows, rows[1:]), 1):
        f = seams_dir / f"接缝{i:02d}.mp3"
        seam_mp3(r["src"], max(r["a"], r["b"] - SEAM_SEC), r["b"], s["a"], min(s["b"], s["a"] + SEAM_SEC), f, s["src"])
        L.append(f"{f.name}：{r['file']} 的结尾 {_sec2(r['b'])} 接 {s['file']} 的 {_sec2(s['a'])}")
    (out / "拼接结果.txt").write_text("\n".join(L) + "\n", encoding="utf-8")
    state.write_text(json.dumps({"sig": sig, "out": fingerprint(dst)}, ensure_ascii=False), encoding="utf-8")

    print("\n".join(L[2:2 + len(rows)]))
    if moved:
        print("起止挪进了停顿（分段.txt 里的时间没改，以这里为准）：\n" + "\n".join(moved))
    print(("分段没改，没有重新拼接。" if same else "") + f"拼好的视频：{dst}（{hms(probe(dst)['dur'])}）")
    print(f"接缝试听：{seams_dir}（{len(rows) - 1} 个）  拼接结果：{out / '拼接结果.txt'}")
    print("下一步：对拼好的视频 scan → transcribe，通读字幕，段内还有说错重说的写进剪辑设置.txt 的「剪掉」，再运行 seams 对准切点、听接缝。")
    return 0


def _set_edit_line(path: Path, key: str, value: str) -> None:
    """改剪辑设置里某一项的值，行尾的说明留着；没有这一项就加一行。"""
    lines = read_text_any(path).splitlines()
    for i, line in enumerate(lines):
        body, hash_, note = line.partition("#")
        k, sep, _ = body.replace("＝", "=").partition("=")
        if sep and k.strip() == key:
            lines[i] = f"{key} = {value}" + (f"      #{note}" if hash_ else "")
            break
    else:
        lines.append(f"{key} = {value}")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def cmd_seams(a) -> int:
    out = Path(a.folder).expanduser().resolve()
    if out.is_file():
        out = out.parent
    if not (out / PROGRESS).exists() or not (out / EDIT_NAME).exists():
        raise UserError(f"「{out}」里要有 {PROGRESS} 和 {EDIT_NAME}：先 scan、transcribe，再把要剪的写进「剪掉」")
    prog = json.loads((out / PROGRESS).read_text(encoding="utf-8"))
    video = Path(prog.get("video") or "")
    if not video.is_file():
        raise UserError(f"找不到原视频：{video}")
    info = probe(video)
    ed = load_edit(out / EDIT_NAME, info["w"], info["h"])
    if not ed["cuts"]:
        print(f"{EDIT_NAME} 的「剪掉」是空的，没有接缝要看。")
        return 0
    start, end = ed["start"] or 0.0, ed["end"] or info["dur"]
    noise = prog.get("noise") if isinstance(prog.get("noise"), (int, float)) else -35
    print(f"找停顿（{len(ed['cuts'])} 处剪掉）……")
    pauses = short_pauses(video, start, end, int(noise))
    cues = read_srt(out / SRT_NAME) if (out / SRT_NAME).exists() else []
    said = lambda s, e: "".join("".join(c[2]) for c in cues if s <= (c[0] + c[1]) / 2 < e).replace(" ", "")  # noqa: E731

    seams_dir = out / "接缝试听"
    seams_dir.mkdir(exist_ok=True)
    for f in seams_dir.glob("剪掉*.mp3"):
        f.unlink()
    new, L = [], []
    for i, (x, y) in enumerate(ed["cuts"], 1):
        x2 = snap_out(x, pauses, y) if x > start + 0.05 else x
        y2 = snap_in(y, pauses, x2) if y < end - 0.05 else y
        x2, y2 = round(x2, 2), round(y2, 2)
        new.append((x2, y2))
        tag = "" if (abs(x2 - x) < 0.05 and abs(y2 - y) < 0.05) else f"（原来 {tfmt(x)}-{tfmt(y)}，挪进了停顿）"
        f = seams_dir / f"剪掉{i:02d}-{tfmt(x2).replace(':', '分')}.mp3"
        seam_mp3(video, max(start, x2 - SEAM_SEC), x2, y2, min(end, y2 + SEAM_SEC), f)
        before, gone, after = said(x2 - 30, x2)[-14:], said(x2, y2), said(y2, y2 + 30)[:14]
        L.append(f"{i:02d}. 剪 {_sec2(x2)}-{_sec2(y2)}（{y2 - x2:.1f} 秒）{tag}\n"
                 f"    「…{before}」接「{after}…」；剪掉的字幕：{gone[:40] or '（没有）'}\n    试听：{f.name}")
    print("\n".join(L))
    value = " ".join(f"{_sec2(x)}-{_sec2(y)}" for x, y in new)
    if a.apply:
        _set_edit_line(out / EDIT_NAME, "剪掉", value)
        print(f"已把对准后的时间写回 {EDIT_NAME} 的「剪掉」。")
    else:
        print(f"对准后的「剪掉」（听过接缝没问题，加 --apply 写回 {EDIT_NAME}）：\n剪掉 = {value}")
    print(f"接缝试听：{seams_dir}。字幕是按字数估的时间，切点前后差一两个字很常见，一定要听：吞字了往外放，带进了多余的话往里收。")
    return 0


# ---------------------------------------------------------------- burn

def _font() -> tuple[str, list[Path]]:
    """返回字体名和要随字幕带上的字体文件。Windows 版 ffmpeg 没有 fontconfig 配置，按名字找不到系统字体，
    要把字体文件放进 fontsdir 才认得；粗体单独一个文件（msyhbd），不带上会是程序加粗的发虚效果。"""
    sysname = platform.system()
    if sysname == "Darwin":
        return "PingFang SC", []
    if sysname == "Windows":
        fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        for files, name in ((("msyh.ttc", "msyhbd.ttc"), "Microsoft YaHei"), (("msyh.ttf", "msyhbd.ttf"), "Microsoft YaHei"),
                            (("simhei.ttf",), "SimHei")):
            if (fonts / files[0]).exists():
                return name, [fonts / f for f in files if (fonts / f).exists()]
        return "Microsoft YaHei", []
    return "Noto Sans CJK SC", []


def _between(rs: list) -> str:
    return "+".join(f"between(t,{x:.3f},{y:.3f})" for x, y in rs)


def _mute_af(rs: list) -> str:
    """区间内静音，两端各 15ms 余弦过渡（和工具链 mute.py 一样）。"""
    g = "*".join(f"(0.5-0.5*cos(PI*min(1,max(0,{x:.3f}-t)/0.015+max(0,t-{y:.3f})/0.015)))" for x, y in rs)
    return f"asetnsamples=n=64,volume=volume='{g}':eval=frame"


def talk_lines(lines: list[str]) -> list[str]:
    """口播字幕：去掉逗号句号（问号、叹号留着），放不下一行的从中间折成两行。"""
    t = re.sub(r"[，。、；：]|(?<!\d)[,.;:]|[,.;:](?!\d)", " ", " ".join(lines))    # 0.5、20:00 里的不动
    t = re.sub(r"\s+", " ", t).strip()
    if len(t) <= TALK_MAX + 2:
        return [t]
    mid = len(t) // 2
    word = lambda i: re.match(r"[A-Za-z0-9%]", t[i - 1]) or re.match(r"[A-Za-z0-9%]", t[i + 1])  # noqa: E731
    sp = [i for i, ch in enumerate(t) if ch == " " and 0 < i < len(t) - 1]
    cut = min([i for i in sp if not word(i)] or sp, key=lambda i: abs(i - mid), default=mid)
    if abs(cut - mid) > len(t) // 4:
        cut = mid
        while 0 < cut < len(t) - 1 and re.match(r"[A-Za-z0-9]", t[cut - 1]) and re.match(r"[A-Za-z0-9]", t[cut]):
            cut += 1
    return [t[:cut].strip(), t[cut:].strip()]


def ass_text(line: str, hl: list[str]) -> str:
    line = line.replace("{", "｛").replace("}", "｝")
    if hl:
        rx = "|".join(re.escape(w) for w in sorted(hl, key=len, reverse=True))
        line = re.sub(rx, lambda m: "{\\c&H00D7FF&}" + m.group(0) + "{\\c&HFFFFFF&}", line)
    return line


def zoom_flags(pieces: list[list[float]], cuts: list) -> list[bool]:
    """每过一个「剪掉」的接缝换一次景别（放大 / 原样）；剪静音的接缝人没怎么动，不换，不然画面一直跳。"""
    out, on = [False], False
    for prev, nxt in zip(pieces, pieces[1:]):
        if any(x < nxt[0] and y > prev[1] for x, y in cuts):    # 看整个缺口：静音和「剪掉」连在一起时，接缝不在「剪掉」的边上
            on = not on
        out.append(on)
    return out


def cmd_burn(a) -> int:
    given = Path(a.subs).expanduser().resolve()
    srt = given / SRT_NAME if given.is_dir() else given
    if not srt.exists():
        raise UserError(f"找不到字幕「{srt}」。请给出 transcribe 生成的结果文件夹，或一个 .srt 文件")
    video = None
    if a.video:
        video = _media(a.video)
    elif (srt.parent / PROGRESS).exists():
        v = json.loads((srt.parent / PROGRESS).read_text(encoding="utf-8")).get("video")
        video = Path(v) if v and Path(v).exists() else None
    if not video:
        raise UserError("不知道要烧进哪个视频。请用 --video 给出视频文件")
    info = probe(video)
    if not info["w"]:
        raise UserError(f"「{video.name}」没有画面，没法烧字幕。只要字幕的话直接用 {srt.name}")
    w, h, dur = info["w"], info["h"], info["dur"]

    ed_path = srt.parent / EDIT_NAME
    ed = load_edit(ed_path, w, h) if ed_path.exists() and not a.no_edit else None
    if ed:
        if not a.start and ed["start"] is not None:
            a.start = str(ed["start"])
        if not a.end and ed["end"] is not None:
            a.end = str(ed["end"])
    else:
        ed = {"cuts": [], "box": None, "demo": [], "demo_box": None, "freeze": [], "mute": [], "mode": "", "hl": [], "zoom": None}
        ed_path = None
    talk = ed["mode"] == TALK
    start, end = _range(a, dur)
    sil = []
    if ed.get("silence"):
        print(f"  找 {ed['silence']:g} 秒以上的静音……")
        sil = long_silences(video, start, end, ed["silence"], silence_noise(srt.parent), silence_pad(ed["mode"]))
    pieces = keep_pieces(start, end, ed["cuts"] + sil)
    if not pieces:
        raise UserError("剪掉的段把整段都剪没了，请检查剪辑设置")
    fmap, total = time_map(pieces)
    mapped = lambda rs: [r for r in (fmap(x, y) for x, y in rs) if r]

    cues, dropped = [], []
    for s, e, lines in read_srt(srt):
        r = fmap(s, e)
        if talk and r:
            lines = talk_lines(lines)
            gone = sum(max(0, min(e, y) - max(s, x)) for x, y in ed["cuts"])
            if gone > 0.5 * (e - s):      # 这条多半是剪掉的那一遍，留着会显示没念的字
                dropped.append((s, lines))
                continue
        if r:
            cues.append((*r, lines))
        elif s < end and e > start:
            dropped.append((s, lines))
    if not cues:
        raise UserError("这段时间里没有字幕")
    # 剪静音只该剪掉没人说话的地方；有字幕整条落在静音里，多半是门限不合适，要报出来
    lost = [(s, ln) for s, ln in dropped if any(x <= s < y for x, y in sil)]
    box = ed["box"]
    dbox = ed["demo_box"] or default_demo_box(box, w, h)
    demo = mapped(ed["demo"])
    mute = mapped(ed["mute"])
    freeze = [(*r, t) for (x, y, t) in ed["freeze"] for r in [fmap(x, y)] if r]

    size = a.size or round(min(0.045 * h, 0.9 * w / (TALK_MAX + 1))) if talk else a.size or round(min(0.05 * h, 0.9 * w / (WRAP_AT + 1)))
    # 竖屏底部约 20% 是平台的标题和按钮，字幕放在它上面
    margin_v = round(h * (0.26 if h > w else 0.07)) if talk else round(h * 0.033)
    outline = size * (0.09 if talk else 0.065)
    font, font_files = _font()
    font = a.font or font
    outp = Path(a.output).expanduser().resolve() if a.output else video.with_name(f"{video.stem}-字幕版.mp4")
    if outp.exists() and not a.output:
        i = 2
        while outp.with_name(f"{video.stem}-字幕版_{i}.mp4").exists():
            i += 1
        outp = outp.with_name(f"{video.stem}-字幕版_{i}.mp4")
    head = f"""[Script Info]
ScriptType: v4.00+
PlayResX: {w}
PlayResY: {h}
WrapStyle: 2
ScaledBorderAndShadow: yes

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Default,{font},{size},&H00FFFFFF,&H00FFFFFF,&H00000000,&H64000000,1,0,0,0,100,100,1,0,1,{outline:.1f},{size * 0.028:.1f},2,{round(w * 0.0417)},{round(w * 0.0417)},{margin_v},1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
"""
    body = [f"Dialogue: 0,{ass_ts(s)},{ass_ts(e)},Default,,0,0,0,,"
            + "\\N".join(ass_text(x, ed["hl"] if talk else []) for x in lines) for s, e, lines in cues]

    # 滤镜图：剪掉中间的段 → 幻灯片 / 演示两种排版按时间叠 → 定格 → 字幕；音频按需静音
    if len(pieces) == 1:
        g = "[0:v]null[vin];[0:a]anull[ain];"
    else:
        g, ins = "", ""
        zooms = zoom_flags(pieces, ed["cuts"]) if ed["zoom"] else [False] * len(pieces)
        zf = 1 + (ed["zoom"] or 0) / 100
        for n, (x, y) in enumerate(pieces):
            x, y = x - start, y - start
            zv = f",crop=iw/{zf:.3f}:ih/{zf:.3f},scale={w}:{h}:flags=lanczos,setsar=1" if zooms[n] else ",setsar=1"
            g += (f"[0:v]trim={x:.3f}:{y:.3f},setpts=PTS-STARTPTS{zv}[cv{n}];"
                  f"[0:a]atrim={x:.3f}:{y:.3f},asetpts=PTS-STARTPTS[ca{n}];")
            ins += f"[cv{n}][ca{n}]"
        g += f"{ins}concat=n={len(pieces)}:v=1:a=1[vin][ain];"
    if demo:
        g += (f"[vin]split[sa][sb];[sa]{slide_vf(box, w, h)}[sl];[sb]{demo_vf(dbox, w, h)}[dm];"
              f"[sl][dm]overlay=0:0:enable='{_between(demo)}'[v0];")
    else:
        g += f"[vin]{slide_vf(box, w, h)}[v0];"
    for k, (x, y, _) in enumerate(freeze, 1):
        g += f"[v{k - 1}][{k}:v]overlay=0:0:enable='between(t,{x:.3f},{y:.3f})'[v{k}];"
    g += f"[v{len(freeze)}]ass=subs.ass" + (":fontsdir=fonts" if font_files else "") + "[v];"
    g += f"[ain]{_mute_af(mute) if mute else 'anull'}[a]"

    parts = [f"截取 {tfmt(start)}–{tfmt(end)}"] if start > 0 or end < dur - 0.05 else []
    if sil:
        parts.append(f"剪掉静音 {silence_note(sil)}")
    if ed["cuts"]:
        parts.append(f"剪掉 {len(ed['cuts'])} 段")
    if talk:
        parts.append("口播字幕" + (f"，重点词 {'、'.join(ed['hl'])}" if ed["hl"] else ""))
    if ed["zoom"] and len(pieces) > 1:
        parts.append(f"跳切放大 {ed['zoom']:g}%")
    miss = [x for x in ed["hl"] if talk and not any(x in "".join(c[2]) for c in cues)]
    if box:
        parts.append(f"裁出幻灯片 {':'.join(map(str, box))}")
    if demo:
        parts.append(f"{len(demo)} 段演示排版")
    if freeze:
        parts.append(f"{len(freeze)} 段定格")
    if mute:
        parts.append(f"{len(mute)} 处静音")
    print(f"烧录字幕：{video.name} → {outp.name}，成片 {hms(total)}，字体 {font} {size}px，{len(cues)} 条字幕。")
    print("  " + ("按 " + EDIT_NAME + "：" if ed_path else "") + ("，".join(parts) if parts else "整段原样，只加字幕"))
    if demo and len(pieces) > 1:
        print("  演示段在成片里：" + "，".join(f"{tfmt(x)}–{tfmt(y)}" for x, y in demo))
    if lost:
        print(f"  注意：有 {len(lost)} 条字幕整条落在剪掉的静音里，没烧进去（"
              + "；".join(f"{tfmt(s)} {''.join(ln)[:12]}" for s, ln in lost[:5])
              + "）。对照视频听一下，真有人说话的话把「剪静音」改大或写「无」")
    if miss:
        print(f"  注意：重点词 {'、'.join(miss)} 没有整个落在同一条字幕里，没有换色。可以写短一点，或者本人没念这句")
    print("  视频要重新编码：录屏课程一般是视频时长的几十分之一，画面变化多、分辨率高的会慢些，请耐心等。")
    with work_tmp() as tmp:
        Path(tmp, "subs.ass").write_text(head + "\n".join(body) + "\n", encoding="utf-8")
        if font_files:
            os.mkdir(Path(tmp, "fonts"))
            for ff in font_files:
                shutil.copy(ff, Path(tmp, "fonts", ff.name))
        inputs = []
        for k, (_, _, t) in enumerate(freeze, 1):
            in_demo = any(x <= t < y for x, y in ed["demo"])
            png = Path(tmp, f"freeze{k}.png")
            save_png(video, t, demo_vf(dbox, w, h) if in_demo else slide_vf(box, w, h), png)
            if not png.exists():
                raise UserError(f"定格取不到 {tfmt(t)} 的画面，请检查「定格」@ 后面的时间")
            inputs += ["-i", png.name]
        cmd = [ffmpeg_exe(), "-hide_banner", "-loglevel", "error", "-stats", "-y",
               "-ss", f"{start:.3f}", "-to", f"{end:.3f}", "-i", str(video), *inputs,
               "-filter_complex", g, "-map", "[v]", "-map", "[a]",
               "-c:v", "libx264", "-preset", "faster", "-crf", "20", "-pix_fmt", "yuv420p",
               "-c:a", "aac", "-b:a", "128k", "-movflags", "+faststart", str(outp)]
        r = subprocess.run(cmd, cwd=tmp)
        if r.returncode != 0 or not outp.exists():
            raise UserError("烧录失败，见上面 ffmpeg 的报错。磁盘空间不够、视频正在被别的软件占用都会这样")
    out_srt = outp.with_suffix(".srt")
    with open(out_srt, "w", encoding="utf-8") as f:
        for i, (s, e, lines) in enumerate(cues, 1):
            f.write(f"{i}\n{srt_ts(s)} --> {srt_ts(e)}\n" + "\n".join(lines) + "\n\n")
    mb = outp.stat().st_size / 1e6
    print(f"已生成：{outp}（{mb:.0f} MB）")
    print(f"        {out_srt}（和成片时间对齐的字幕，上传到视频平台时可以用）")
    print(f"检查画面：python video_subs.py snap \"{outp}\" 抽几帧看看排版、切换点和字幕位置")
    return 0


# ---------------------------------------------------------------- snap

def cmd_snap(a) -> int:
    src = _media(a.video)
    info = probe(src)
    if not info["w"]:
        raise UserError(f"「{src.name}」没有画面")
    dur = info["dur"]
    times = [parse_ts(_norm_edit(t)) for t in a.times] if a.times else [dur * (k + 0.5) / 8 for k in range(8)]
    out = Path(a.out).expanduser().resolve() if a.out else src.parent / f"{src.stem}_检查"
    out.mkdir(parents=True, exist_ok=True)
    for t in times:
        if not 0 <= t < dur:
            print(f"  跳过 {tfmt(t)}：超出视频长度 {hms(dur)}")
            continue
        save_png(src, t, "scale=960:-2", out / f"{tfmt(t).replace(':', '分', 1)}.png")
    print(f"截图在：{out}（时间是这个视频里的时间）")
    return 0


# ---------------------------------------------------------------- main

def main(argv=None) -> int:
    sys.stdout.reconfigure(line_buffering=True)
    ap = argparse.ArgumentParser(prog="video_subs.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和转写模型")
    t = sub.add_parser("transcribe", help="视频 / 录音转字幕")
    t.add_argument("video", help="视频或录音文件")
    t.add_argument("--confirm", action="store_true", help="费用超过 ¥10 或余额可能不够时，用户同意后加上")
    t.add_argument("--terms", help="课程名、讲者、常用术语，逗号隔开，帮助转写认对词")
    t.add_argument("--start", help="从哪里开始转写（秒数或 分:秒），默认开头")
    t.add_argument("--end", help="转写到哪里（秒数或 分:秒），默认结尾")
    t.add_argument("--out", help="结果文件夹，默认在视频旁边新建「视频名_字幕」")
    b = sub.add_parser("build", help="按校对表重新生成字幕")
    b.add_argument("folder", help="transcribe 生成的结果文件夹")
    u = sub.add_parser("burn", help="把字幕烧进视频")
    u.add_argument("subs", help="结果文件夹（用里面的 字幕.srt），或一个 .srt 文件")
    u.add_argument("--video", help="视频文件，默认是转写的那个视频")
    u.add_argument("--start", help="成片从原视频哪里开始（秒数或 分:秒），用来去掉片头")
    u.add_argument("--end", help="成片到原视频哪里结束，用来去掉片尾")
    u.add_argument("--output", help="输出文件，默认在视频旁边「视频名-字幕版.mp4」")
    u.add_argument("--font", help="字体名，默认 macOS 苹方、Windows 微软雅黑")
    u.add_argument("--size", type=int, help="字号（像素），默认画面高度的 5%%")
    u.add_argument("--no-edit", action="store_true", help=f"不用 {EDIT_NAME}，只截取头尾、烧字幕")
    c = sub.add_parser("scan", help="分析画面，生成剪辑设置和截图")
    c.add_argument("video", help="原始录屏文件")
    c.add_argument("--out", help="结果文件夹，默认在视频旁边「视频名_字幕」（和 transcribe 同一个）")
    c.add_argument("--mode", choices=[TALK, "录屏"], help="口播（真人出镜）或录屏；不写时竖屏视频按口播")
    c.add_argument("--script", help="口播稿 talk-script.md（或它所在的内容包文件夹），口播模式用")
    j = sub.add_parser("join", help="把一个文件夹里分段录的视频拼成一条（不扣费）")
    j.add_argument("folder", help="放分段视频的文件夹")
    j.add_argument("--out", help="结果文件夹，默认在它旁边「文件夹名_拼接」")
    j.add_argument("--now", action="store_true", help="第一次运行时不停下来改分段.txt，各段整段直接拼")
    m = sub.add_parser("seams", help="把「剪掉」的切点挪进停顿，导出接缝试听（不扣费）")
    m.add_argument("folder", help="transcribe 生成的结果文件夹")
    m.add_argument("--apply", action="store_true", help=f"把对准后的时间写回 {EDIT_NAME}")
    q = sub.add_parser("points", help="口播：找说错重说、对照稿子、标出插画面的位置（不扣费）")
    q.add_argument("folder", help="transcribe 生成的结果文件夹")
    q.add_argument("--script", help="口播稿，默认用剪辑设置里「稿子」那一行")
    n = sub.add_parser("snap", help="从视频里抽帧截图")
    n.add_argument("video", help="要检查的视频（一般是烧好的成片）")
    n.add_argument("times", nargs="*", help="截哪些时刻（秒数或 分:秒），默认均匀 8 张")
    n.add_argument("--out", help="截图文件夹，默认在视频旁边「视频名_检查」")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "transcribe": cmd_transcribe, "build": cmd_build, "burn": cmd_burn,
                "scan": cmd_scan, "snap": cmd_snap, "points": cmd_points, "join": cmd_join, "seams": cmd_seams}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("已中断。已经转好的段落保存在进度文件里，原命令再运行一次会从断点继续，不重复扣费。", file=sys.stderr)
        return 130
    except PermissionError as err:
        print(f"出错了：没法读写「{Path(err.filename or '').name or err.filename}」。文件可能正在被别的软件打开，关掉后再试。",
              file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
