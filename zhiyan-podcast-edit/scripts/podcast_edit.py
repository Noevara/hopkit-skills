"""播客采访剪辑：把采访、对谈、播客的录音剪成一整期可以直接发布的节目。

  doctor      检查运行环境、Hopkit 密钥和转写模型（不扣费）
  transcribe  录音转成带说话人的逐句稿（先报时长和费用；超过 ¥10 或余额不够时要加 --confirm 才转写）
  speakers    改说话人：把 A、B 换成名字，或者把某几句改成另一个人（不扣费）
  plan        核对 AI 助手写的 剪辑方案.md，算出剪完多长，导出每个接缝的试听（不扣费）
  render      按剪辑方案出成片：mp3、wav、带说话人的文字稿（Word、md）、SRT、章节时间点（不扣费）

一个人一条音轨的多轨录音（每人一个麦）：transcribe 给多个文件并加 --tracks，按音轨分说话人，最准。

转写：录音按停顿切成几秒一段，每次请求带 30～40 段，转写模型同时按声音分说话人，每段的起止时间来自本机找到的
停顿，所以剪辑切点准。长录音每批第一段之前附上已确认的说话人声音样本，让各批的 A、B 对得上。
"""

from __future__ import annotations

import argparse
import base64
import difflib
import json
import math
import re
import sys
import threading
import time
from pathlib import Path

import zhiyan_cost
import video_subs as vs
from video_subs import UserError, hms, money, nchars, parse_ts, run_ff

MODEL = vs.MODEL
UA = "zhiyan-podcast-edit/1.0"
vs.UA = UA
PROGRESS = "转写进度.json"
SCRIPT_MD = "逐句稿.md"
PLAN_MD = "剪辑方案.md"
FIXES_NAME = "校对表.txt"
SEAM_DIR = "接缝试听"
AUDIO_TMP = ".audio.wav"
PIECE_MAX = 10.0        # 一段最长这么多秒，再长在最长的短停顿处劈开
PIECE_MIN = 0.25        # 短于这个的声音当成杂音，不送转写
MERGE_GAP = 0.5         # 短于这个的停顿不切开
PIECE_SHORT = 2.0       # 短于这个的段和下一段并起来（停顿 1.5 秒以内）
BATCH_SEC = 150.0       # 每次请求最多带这么多秒的录音
BATCH_N = 40            # 每次请求最多带这么多段
REF_SEC = 6.0           # 每个说话人的声音样本最长这么多秒
YUAN_PER_MIN = 0.006    # 带说话人比单纯转写多出一些输出，报价按 ¥0.006 / 分钟
TARGET_LUFS = -16.0     # 播客平台通用响度（Apple、小宇宙都在 -16 左右）
TRUE_PEAK = -1.5
PAUSE_KEEP = 0.6        # 长停顿压到这么长
PAUSE_LONG = 1.2        # 长于这个的停顿才压
XFADE = 0.012           # 接缝两边各淡入淡出 12ms，不爆音、不吞字
SEAM_SEC = 4.0
LETTERS = "ABCDEFGH"
DENOISE = {"不降": "none", "不": "none", "否": "none", "无": "none", "轻": "light", "中": "mid"}
DENOISE_NAME = {"none": "不降", "light": "轻", "mid": "中"}
RNN_MODEL = "lq.rnnn"       # RNNoise 模型（GregorR/rnnoise-models 的 leavened-quisling：人声含笑声，一般噪声；不受版权保护）
COMPARE_DIR = "降噪对比"

ASK = ("逐段转写上面的片段：简体中文，带标点，一字不漏，口头语（嗯、啊、那个、就是）、说错和重复都照写，"
       "不要省略、不要总结、不要改写、不要加说明；听不到人声的片段 t 写空字符串。"
       "按声音区分说话人：{who}同一个人始终用同一个字母。一个片段里换了人说话的，按人拆成几行，同一片段序号。"
       "每行输出一个 JSON：{{\"i\":片段序号,\"spk\":\"A\",\"t\":\"文字\"}}，每个片段至少一行，按顺序输出。只输出 JSON 行。")


# ---------------------------------------------------------------- 文件

def _inputs(items: list[str]) -> list[Path]:
    out = []
    for s in items:
        p = Path(s).expanduser().resolve()
        if not p.exists():
            raise UserError(f"找不到「{s}」。请告诉 AI 助手录音的准确位置")
        if p.is_dir():
            fs = sorted((x for x in p.iterdir() if x.suffix.lower() in vs.MEDIA_EXT and not x.name.startswith(".")),
                        key=vs._natural)
            if not fs:
                raise UserError(f"文件夹「{p.name}」里没有录音或视频")
            out += fs
        elif p.suffix.lower() in vs.MEDIA_EXT:
            out.append(p)
        else:
            raise UserError(f"「{p.name}」不是支持的录音 / 视频格式（支持 {'、'.join(sorted(vs.MEDIA_EXT))}）")
    return out


def _out_dir(first: Path, given: str | None) -> Path:
    return Path(given).expanduser().resolve() if given else first.parent / f"{first.stem}_播客剪辑"


def _folder(s: str) -> Path:
    p = Path(s).expanduser().resolve()
    if p.is_file():
        p = p.parent
    if not (p / PROGRESS).exists():
        raise UserError(f"「{p}」里没有 {PROGRESS}。请给出 transcribe 生成的结果文件夹（录音名_播客剪辑）")
    return p


def _load(out: Path) -> dict:
    d = json.loads((out / PROGRESS).read_text(encoding="utf-8"))
    if not d.get("finished"):
        raise UserError("这期录音还没有转写完。请把 transcribe 原命令再运行一次，会从断点继续，不重复扣费")
    return d


def to_wav(srcs: list[Path], dst: Path, tracks: bool) -> list[float]:
    """单轨：几段录音按顺序接成一条 16k 单声道；多轨：各轨对齐后各自取出，返回每条的时长。"""
    if tracks:
        durs = []
        for k, s in enumerate(srcs):
            t = dst.with_name(f".track{k}.wav")
            vs.extract_audio(s, 0, vs.probe(s)["dur"], t)
            durs.append(vs.probe(t)["dur"])
        n = min(durs)
        args = []
        for k in range(len(srcs)):
            args += ["-i", str(dst.with_name(f".track{k}.wav"))]
        mix = "".join(f"[{k}:a]" for k in range(len(srcs))) + f"amix=inputs={len(srcs)}:normalize=0[m]"
        r = run_ff(["-loglevel", "error", "-y", *args, "-filter_complex", mix, "-map", "[m]", "-t", f"{n:.3f}",
                    "-ac", "1", "-ar", "16000", "-c:a", "pcm_s16le", str(dst)])
        if r.returncode:
            raise UserError(f"多轨混合失败：{r.stderr.decode('utf-8', 'replace')[:200]}")
        return durs
    if len(srcs) == 1:
        vs.extract_audio(srcs[0], 0, vs.probe(srcs[0])["dur"], dst)
        return [vs.probe(dst)["dur"]]
    args, durs = [], []
    for s in srcs:
        args += ["-i", str(s)]
        durs.append(vs.probe(s)["dur"])
    cat = "".join(f"[{k}:a]aresample=16000,aformat=channel_layouts=mono[a{k}];" for k in range(len(srcs)))
    cat += "".join(f"[a{k}]" for k in range(len(srcs))) + f"concat=n={len(srcs)}:v=0:a=1[m]"
    r = run_ff(["-loglevel", "error", "-y", *args, "-filter_complex", cat, "-map", "[m]",
                "-ac", "1", "-ar", "16000", "-c:a", "pcm_s16le", str(dst)])
    if r.returncode:
        raise UserError(f"几段录音接不起来：{r.stderr.decode('utf-8', 'replace')[:200]}")
    return durs


# ---------------------------------------------------------------- 切段

def pauses(wav: Path, noise: int, d: float = 0.12) -> list[tuple[float, float]]:
    log = run_ff(["-i", str(wav), "-af", f"silencedetect=noise={noise}dB:d={d}", "-f", "null", "-"],
                 text=True, encoding="utf-8", errors="replace").stderr
    st = [max(float(x), 0) for x in re.findall(r"silence_start: (-?[\d.]+)", log)]
    en = [float(x) for x in re.findall(r"silence_end: ([\d.]+)", log)]
    dur = vs.probe(wav)["dur"]
    return list(zip(st, en + [dur] * (len(st) - len(en))))


def pieces_of(wav: Path, dur: float) -> tuple[list[list[float]], int, list]:
    """按停顿切成 2～10 秒的说话段：0.5 秒以下的停顿不切（太碎的段转写模型对不上号，文字会往后串），
    换人说话一般停得更久；太长的在段内最长的停顿处劈开。返回 (段, 门限, 全部短停顿)。"""
    lufs = vs.loudness(wav, 0, dur)
    noise = vs.pause_noise(lufs)
    sil = pauses(wav, noise, 0.25)
    fine = pauses(wav, noise, 0.08)
    voiced, t = [], 0.0
    for a, b in sil + [(dur, dur)]:
        if a - t >= PIECE_MIN:
            voiced.append([t, a])
        t = b
    merged = []
    for a, b in voiced:
        if merged:
            pa, pb = merged[-1]
            gap = a - pb
            if (gap < MERGE_GAP or pb - pa < PIECE_SHORT) and b - pa <= PIECE_MAX and gap < 1.5:
                merged[-1][1] = b
                continue
        merged.append([a, b])
    out = []
    for a, b in merged:
        out += _split(a, b, fine)
    return [[round(x, 3), round(y, 3)] for x, y in out], noise, fine


def _split(a: float, b: float, fine: list) -> list[tuple[float, float]]:
    if b - a <= PIECE_MAX:
        return [(a, b)]
    inner = [(y - x, (x + y) / 2) for x, y in fine if a + 2 < x and y < b - 2]
    if inner:
        _, m = max(inner)
    else:
        m = a + PIECE_MAX * 0.8
    return _split(a, m, fine) + _split(m, b, fine)


def batches(pieces: list, refs: bool) -> list[list[int]]:
    out, cur, sec = [], [], 0.0
    cap = BATCH_SEC - (2 * REF_SEC if refs else 0)
    for i, (a, b) in enumerate(pieces):
        if cur and (len(cur) >= BATCH_N or sec + (b - a) > cap):
            out.append(cur)
            cur, sec = [], 0.0
        cur.append(i)
        sec += b - a
    if cur:
        out.append(cur)
    return out


# ---------------------------------------------------------------- 转写

def _b64(mp3: bytes) -> str:
    return "data:audio/mp3;base64," + base64.b64encode(mp3).decode()


def _parse_lines(text: str, idx: list[int]) -> list[dict]:
    rows = []
    for line in text.splitlines():
        line = line.strip().strip(",").strip()
        if not line.startswith("{"):
            continue
        line = re.sub(r'"t"\s*:\s*(?!")(.*?)"\s*}\s*$', r'"t":"\1"}', line)   # 模型偶尔漏掉 t 前面的引号
        try:
            r = json.loads(line)
        except ValueError:
            continue
        try:
            k = int(r.get("i"))
        except (TypeError, ValueError):
            continue
        if 1 <= k <= len(idx):
            spk = str(r.get("spk") or "A").strip().upper()[:1]
            rows.append({"p": idx[k - 1], "spk": spk if spk in LETTERS else "A", "t": str(r.get("t") or "").strip()})
    return rows


def asr_batch(wav: Path, total: float, pieces: list, idx: list[int], key: str, terms: str,
              refs: dict, nspk: int, refs_after: bool = False) -> tuple[list[dict], list[int]]:
    content, samples = [], []
    if refs:
        samples.append({"type": "text", "text": ("最后是说话人的声音样本，只用来认人，样本本身不要转写、不要输出：" if refs_after
                                                 else "先听说话人的声音样本（只用来认人，样本本身不要转写、不要输出）：")})
        for s in sorted(refs):
            a, b = refs[s]
            samples += [{"type": "text", "text": f"说话人 {s} 的声音样本："},
                        {"type": "input_audio", "input_audio": {"data": _b64(vs.cut_mp3(wav, a, b, total)), "format": "mp3"}}]
        who = ("说话人用声音样本的字母（" + "、".join(sorted(refs)) + "），只按声音判断，不要按谁在提问判断；听不出是谁的按最像的写。"
               "片段1 是第一个要转写的片段，声音样本不算片段。")
        if not refs_after:
            content += samples
    else:
        who = (f"第一个说话的人记作 A，第二个记作 B，依次类推（这期大约 {nspk} 个人）。" if nspk else
               "第一个说话的人记作 A，第二个记作 B，依次类推。")
    content.append({"type": "text", "text": f"下面是一段采访录音按停顿切成的 {len(idx)} 个片段："})
    for k, i in enumerate(idx, 1):
        a, b = pieces[i]
        content += [{"type": "text", "text": f"片段{k}（{b - a:.1f} 秒）："},
                    {"type": "input_audio", "input_audio": {"data": _b64(vs.cut_mp3(wav, a, b, total)), "format": "mp3"}}]
    if refs_after:
        content += samples
    ask = ASK.format(who=who) + (f"术语和人名参考：{terms}" if terms else "")
    content.append({"type": "text", "text": ask})
    payload = {"model": MODEL, "temperature": 0, "enable_thinking": False,
               "messages": [{"role": "user", "content": content}]}

    def go():
        d = vs._post(payload, key)
        rows = _parse_lines(_raw(d), idx)
        if not rows:
            raise RuntimeError("转写结果没有按格式输出")
        u = d.get("usage") or {}
        return rows, [u.get("prompt_tokens") or 0, u.get("completion_tokens") or 0]
    return vs._retry(go)


def _raw(d: dict) -> str:
    c = ((d.get("choices") or [{}])[0].get("message") or {}).get("content") or ""
    if isinstance(c, list):
        c = "".join(x.get("text", "") for x in c if isinstance(x, dict))
    return c


def _dip(wav: Path, t: float, lo: float, hi: float) -> float:
    """在 [lo, hi] 里找能量最低的一帧（10ms）当切点：音节之间有缝，切在缝上不留半个字。
    离 t 越远扣分越多（每秒 12dB），免得跑到别处的停顿上。"""
    import numpy as np
    lo = max(0.0, lo)
    hi = max(lo + 0.02, hi)
    r = run_ff(["-loglevel", "error", "-ss", f"{lo:.3f}", "-t", f"{hi - lo:.3f}", "-i", str(wav),
                "-ac", "1", "-ar", "16000", "-f", "f32le", "pipe:1"])
    x = np.frombuffer(r.stdout, dtype=np.float32)
    hop = 160
    n = len(x) // hop
    if n < 3:
        return t
    e = np.sqrt((x[: n * hop].reshape(n, hop) ** 2).mean(axis=1) + 1e-12)
    db = 20 * np.log10(e)
    i0 = int(round((t - lo) / 0.01))
    pen = 12 * 0.01 * np.abs(np.arange(n) - i0)      # 每秒 12dB
    i = int(np.argmin(db + pen))
    return lo + (i + 0.5) * 0.01


def _plain(t: str) -> str:
    return re.sub(r"[^\w]", "", t)


def suspect_rows(rows: list[dict], ref_text: dict, pieces: list) -> str:
    """转写结果是不是和片段错开了：
    1) 模型把声音样本也当成一个片段转写了（某个片段的字和样本几乎一样）；
    2) 两个不同片段的字几乎一样（模型重复输出了一段）。两种情况后面的字都会整体错一个片段。"""
    for s, rt in ref_text.items():
        rp = _plain(rt)
        if len(rp) < 6:
            continue
        for r in rows:
            if len(_plain(r["t"])) >= 6 and difflib.SequenceMatcher(None, _plain(r["t"]), rp).ratio() > 0.75:
                return f"把说话人 {s} 的声音样本也转写了"
    by = {}
    for r in rows:
        by[r["p"]] = by.get(r["p"], "") + _plain(r["t"])
    ps = sorted(by)
    for x, y in zip(ps, ps[1:]):
        if len(by[x]) >= 8 and difflib.SequenceMatcher(None, by[x], by[y]).ratio() > 0.85:
            return "相邻两个片段的字几乎一样"
    return ""


def relabel(rows: list[dict]) -> None:
    """说话人字母按第一次开口的先后排成 A、B、C（第一个片段没人说话时，模型会先占掉 A）。"""
    order = []
    for r in sorted(rows, key=lambda r: r["p"]):
        if r["t"].strip() and r["spk"] not in order:
            order.append(r["spk"])
    m = {s: LETTERS[i] for i, s in enumerate(order)}
    for r in rows:
        r["spk"] = m.get(r["spk"], r["spk"])


def pick_refs(rows: list[dict], pieces: list) -> dict:
    """每个说话人挑一段 2～6 秒、只有他一个人说话的片段当声音样本。"""
    by_piece = {}
    for r in rows:
        by_piece.setdefault(r["p"], set()).add(r["spk"])
    best = {}
    for r in rows:
        p = r["p"]
        if len(by_piece[p]) != 1:
            continue
        a, b = pieces[p]
        L = b - a
        if L < 1.5 or nchars(r["t"]) < 4:
            continue
        score = -abs(L - 4.5)
        if r["spk"] not in best or score > best[r["spk"]][0]:
            best[r["spk"]] = (score, [a, min(b, a + REF_SEC)])
    return {s: v[1] for s, v in best.items()}


def track_speaker(tracks: list[Path], a: float, b: float) -> int:
    """多轨：这一段哪条音轨最响，就是谁在说。"""
    best, k = -999.0, 0
    for i, t in enumerate(tracks):
        L = vs.loudness(t, a, b)
        if L is not None and L > best:
            best, k = L, i
    return k


# ---------------------------------------------------------------- 逐句稿

_SENT = re.compile(r"(?<=[。？！?!…])|(?<=——)")


def _sentences(t: str) -> list[str]:
    """按句号、问号、叹号、省略号拆句；太长的（超过 40 字）再在逗号处拆。"""
    out = []
    for s in _SENT.split(t):
        s = s.strip()
        if not s:
            continue
        if out and nchars(s) == 0:          # 「……」拆出来的半截标点并回上一句
            out[-1] += s
            continue
        while nchars(s) > 40:
            cuts = [m.end() for m in re.finditer(r"[，,；;]", s) if 12 <= nchars(s[:m.end()]) <= 40]
            if not cuts:
                break
            out.append(s[:cuts[-1]])
            s = s[cuts[-1]:].strip()
        if s:
            out.append(s)
    return out


def _snap_mid(t: float, fine: list, a: float, b: float, reach: float = 0.6) -> float:
    """按字数估的句子边界挪到附近最近的停顿中间。"""
    best = None
    for x, y in fine:
        if y < a or x > b:
            continue
        m = (x + y) / 2
        if abs(m - t) <= reach and (best is None or abs(m - t) < abs(best - t)):
            best = m
    return best if best is not None else t


def lines_of(d: dict) -> list[dict]:
    """逐句（行号 L1、L2…）。转写完时拆好存进进度文件（d["lines"]），之后行号固定不变，剪辑方案才不会错位；
    改说话人（spk_over）在这里套用。"""
    if "lines" not in d:
        d["lines"] = split_lines(d)
    over = {int(k): v for k, v in d.get("spk_over", {}).items()}
    out = []
    for ln in d["lines"]:
        ln = dict(ln)
        if ln["n"] in over:
            ln["spk"] = over[ln["n"]]
        out.append(ln)
    return out


def split_lines(d: dict) -> list[dict]:
    """转写结果 → 逐句：一段里按人、按句拆开，时间按字数分，再挪到最近的停顿上。"""
    pieces = d["pieces"]
    fine = d.get("fine", [])
    by_p = {}
    for r in d["rows"]:
        by_p.setdefault(r["p"], []).append(r)
    out = []
    for p in sorted(by_p):
        a, b = pieces[p]
        sents = [(r["spk"], s) for r in by_p[p] if r["t"] for s in _sentences(r["t"])]
        if not sents:
            continue
        total = sum(max(nchars(s), 1) for _, s in sents)
        local = [f for f in fine if a < f[0] and f[1] < b]
        pos, acc = a, 0
        for k, (spk, s) in enumerate(sents):
            acc += max(nchars(s), 1)
            e = b if k == len(sents) - 1 else _snap_mid(a + (b - a) * acc / total, local, pos, b)
            out.append({"s": round(pos, 2), "e": round(e, 2), "spk": spk, "t": s, "p": p})
            pos = e
    for k, ln in enumerate(out, 1):
        ln["n"] = k
    return out


def names(d: dict) -> dict:
    return d.get("names", {})


def who(d: dict, s: str) -> str:
    n = names(d).get(s)
    return f"{s}（{n}）" if n else s


def write_script(out: Path, d: dict) -> list[dict]:
    lines = lines_of(d)
    nm = names(d)
    L = [f"# 逐句稿：{Path(d['files'][0]).name}" + (f" 等 {len(d['files'])} 个文件" if len(d["files"]) > 1 else ""),
         "",
         f"全长 {hms(d['total'])}，{len(lines)} 句。行号写成 L12，剪辑方案按行号写。时间是录音里的时间。",
         "说话人：" + "，".join(f"{s} = {nm.get(s, '（还没确认是谁）')}" for s in sorted({x['spk'] for x in lines})),
         ""]
    last = None
    for ln in lines:
        if ln["spk"] != last:
            L.append("")
            last = ln["spk"]
        L.append(f"L{ln['n']} [{hms(ln['s'])}] {who(d, ln['spk'])}：{ln['t']}")
    (out / SCRIPT_MD).write_text("\n".join(L) + "\n", encoding="utf-8")
    return lines


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, pkg, use in (("imageio_ffmpeg", "imageio-ffmpeg", "读录音、切段、出成片（自带，不用另装 ffmpeg）"),
                          ("requests", "requests", "调用转写服务"),
                          ("numpy", "numpy", "拼接、调音量"),
                          ("docx", "python-docx", "生成 Word 文字稿")):
        try:
            __import__(mod)
            print(f"  ✓ {pkg} {version(pkg)}：{use}")
        except (ImportError, PackageNotFoundError):
            ok = False
            print(f"  ✗ {pkg} 没有安装（{use}）。请让 AI 助手用技能自带的方式运行，会自动安装")
    if not ok:
        print("结论：运行环境不完整，见上面的 ✗。")
        return 2
    try:
        enc = run_ff(["-encoders"], text=True, encoding="utf-8", errors="replace").stdout
        flt = run_ff(["-filters"], text=True, encoding="utf-8", errors="replace").stdout
        need = [f for f in ("loudnorm", "ebur128", "silencedetect", "highpass") if not re.search(rf"^\s*\S+\s+{f}\s", flt, re.M)]
        if "libmp3lame" not in enc or need:
            ok = False
            print("  ✗ 音视频工具缺少 " + "、".join((["mp3 编码"] if "libmp3lame" not in enc else []) + need))
        else:
            print("  ✓ 音视频工具可用：出 mp3、调响度、找停顿")
    except UserError as e:
        print(f"  ✗ {e}")
        return 2
    try:
        key, where = vs.resolve_key()
        print(f"  ✓ 找到 Hopkit 密钥（来自 {where}）")
    except UserError as e:
        print(f"  ✗ {e}")
        return 2
    try:
        r = vs.session().get(f"{vs.BASE_URL}/models", timeout=20, headers={"Authorization": f"Bearer {key}"})
        print("  ✓ 连接 Hopkit：" + ("直连" if not vs.session().trust_env else "经系统代理"))
        if r.status_code == 401:
            print("  ✗ 密钥无效（401）。请检查 AI 助手接入的是不是 Hopkit 的密钥")
            return 2
        if r.status_code == 200:
            ids = {m.get("id") for m in (r.json().get("data") or [])}
            if MODEL in ids:
                print(f"  ✓ 可以用 {MODEL}（转写并分说话人）")
            else:
                ok = False
                print(f"  ✗ 密钥用不了 {MODEL}（转写）。请联系 Hopkit 客服开通")
        else:
            print(f"  ⚠ 检查密钥时服务返回 HTTP {r.status_code}，转写时再看")
    except Exception as e:  # noqa: BLE001
        print(f"  ⚠ 连不上 Hopkit（{type(e).__name__}），请检查网络")
    print("检查只查询可用模型，不扣费。")
    print("结论：" + ("可以转写、剪辑、出成片。" if ok else "暂不可用，见上面的 ✗。"))
    return 0 if ok else 2


# ---------------------------------------------------------------- transcribe

def cmd_transcribe(a) -> int:
    srcs = _inputs(a.files)
    if a.tracks and len(srcs) < 2:
        raise UserError("--tracks 是每人一条音轨的多轨录音，请给出两个以上的音轨文件")
    out = _out_dir(srcs[0], a.out)
    prog = vs.Progress(out / PROGRESS)
    d = prog.d
    fps = [vs.fingerprint(s) for s in srcs]
    terms = re.sub(r"\s+", " ", a.terms or "").strip()
    if d:
        if d.get("fingerprints") != fps or bool(d.get("tracks")) != bool(a.tracks):
            raise UserError(f"结果文件夹「{out.name}」里已经有另一期的转写（录音不同）。要重新转写，请先把它改名或删掉，"
                            "或者用 --out 指定新的结果文件夹")
        if d.get("finished"):
            write_script(out, d)
            print(f"这期已经转写过，没有重新转写，也没有扣费。逐句稿：{out / SCRIPT_MD}")
            return 0
        terms = d.get("terms", terms)
    total = sum(vs.probe(s)["dur"] for s in srcs) if not a.tracks else min(vs.probe(s)["dur"] for s in srcs)
    minutes = total / 60
    left = 1 - len(d.get("done", {})) / max(len(d.get("batches", [])), 1) if d.get("batches") else 1
    est = minutes * YUAN_PER_MIN * left + 0.02
    print(f"共 {len(srcs)} 个文件{'（多轨，每人一条音轨）' if a.tracks else ''}，全长 {hms(total)}（{minutes:.1f} 分钟）"
          + (f"，上次已转好 {1 - left:.0%}" if left < 1 else ""))
    print(f"预计费用：转写并区分说话人约 {money(est)}（{MODEL}，约 ¥{YUAN_PER_MIN} / 分钟），从 Hopkit 余额扣。")
    print("录音会上传到 Hopkit 转写服务。" + ("" if terms else "没有给人名和术语：用 --terms 传入嘉宾名字、节目名、专业词，错字会少很多。"))
    key, where = vs.resolve_key()
    before = zhiyan_cost.account(vs.BASE_URL, key)
    if not zhiyan_cost.check(est, a.confirm, before):
        return 0

    out.mkdir(parents=True, exist_ok=True)
    wav = out / AUDIO_TMP
    t0 = time.time()
    if not d.get("pieces") or not wav.exists():
        print("取出声音、找停顿、切段……（在本机做，不扣费）")
        durs = to_wav(srcs, wav, a.tracks)
        total = vs.probe(wav)["dur"]
        pieces, noise, fine = pieces_of(wav, total)
        if not pieces:
            raise UserError("录音里没找到说话的声音（可能是静音，或者音量太小）")
        if not d.get("pieces"):
            d.update({"version": 1, "files": [str(s) for s in srcs], "fingerprints": fps, "durs": durs,
                      "tracks": bool(a.tracks), "total": total, "terms": terms, "noise": noise, "pieces": pieces,
                      "fine": [[round(x, 3), round(y, 3)] for x, y in fine],
                      "nspk": a.speakers or (len(srcs) if a.tracks else 0), "done": {}, "rows": [], "refs": {}})
            prog.save()
    pieces, total = d["pieces"], d["total"]
    talk = sum(b - a for a, b in pieces)
    print(f"  切成 {len(pieces)} 段，说话部分合计 {talk / 60:.1f} 分钟")

    track_wavs = [out / f".track{k}.wav" for k in range(len(srcs))] if a.tracks else []
    if a.tracks and not all(t.exists() for t in track_wavs):
        to_wav(srcs, wav, True)

    if not d.get("batches"):
        d["batches"] = batches(pieces, refs=not a.tracks)
        prog.save()
    bt = d["batches"]
    todo = [k for k in range(len(bt)) if str(k) not in d["done"]]
    print(f"开始转写（密钥来自 {where}）：共 {len(bt)} 批，还要转 {len(todo)} 批")

    # 第一批先单独转，挑出每个人的声音样本，后面各批带着样本转，A、B 才对得上
    lock = threading.Lock()

    def job(k: int):
        refs = {} if a.tracks else d.get("refs", {})
        nspk = d.get("nspk") or 0
        rows, usage = asr_batch(wav, total, pieces, bt[k], key, terms, refs, nspk)
        why = suspect_rows(rows, d.get("ref_text", {}), pieces) if refs else ""
        if why:
            # 模型把声音样本也当成片段转写了（或者重复了一段），后面的字会整体错一个片段：样本放到最后重转
            rows2, u2 = asr_batch(wav, total, pieces, bt[k], key, terms, refs, nspk, refs_after=True)
            usage = [x + y for x, y in zip(usage, u2)]
            rows, why = rows2, suspect_rows(rows2, d.get("ref_text", {}), pieces)
        if why and len(bt[k]) > 1:
            h = len(bt[k]) // 2
            rows = []
            for part in (bt[k][:h], bt[k][h:]):
                r3, u3 = asr_batch(wav, total, pieces, part, key, terms, refs, nspk, refs_after=True)
                usage = [x + y for x, y in zip(usage, u3)]
                rows += r3
            why = suspect_rows(rows, d.get("ref_text", {}), pieces)
        if why:
            with lock:
                d.setdefault("warn", {})[str(k)] = why
        if a.tracks:
            for r in rows:
                pa, pb = pieces[r["p"]]
                r["spk"] = LETTERS[track_speaker(track_wavs, pa, pb)]
        with lock:
            d["done"][str(k)] = {"usage": usage}
            d["rows"] = [r for r in d["rows"] if r["p"] not in set(bt[k])] + rows
        return k

    if todo and todo[0] == 0:
        job(0)
        prog.save()
        todo = todo[1:]
        if not a.tracks:
            relabel(d["rows"])
            d["refs"] = pick_refs([r for r in d["rows"] if r["p"] in set(bt[0])], pieces)
            d["ref_text"] = {s: " ".join(r["t"] for r in d["rows"] if r["spk"] == s and pieces[r["p"]][0] == v[0])
                             for s, v in d["refs"].items()}
            prog.save()
            if len(bt) > 1:
                print(f"  第 1 批转好，找到 {len(d['refs'])} 个人的声音样本，后面各批按样本认人")
    vs.WORKERS = 6
    vs._pool(job, todo, prog, "转写")
    d["rows"].sort(key=lambda r: (r["p"]))
    d["lines"] = split_lines(d)
    d["finished"] = True
    prog.save()
    for t in track_wavs:
        t.unlink(missing_ok=True)
    lines = write_script(out, d)
    if not (out / FIXES_NAME).exists():
        (out / FIXES_NAME).write_text(vs.FIXES_TEMPLATE.replace("字幕", "文字稿"), encoding="utf-8")
    spk = {}
    for ln in lines:
        spk[ln["spk"]] = spk.get(ln["spk"], 0) + (ln["e"] - ln["s"])
    print(f"转写完成，用时 {time.time() - t0:.0f} 秒：{len(lines)} 句。")
    print("说话人：" + "，".join(f"{s} 约 {v / 60:.1f} 分钟" for s, v in sorted(spk.items())))
    for k, why in sorted(d.get("warn", {}).items(), key=lambda x: int(x[0])):
        ps = bt[int(k)]
        print(f"  ⚠ {hms(pieces[ps[0]][0])}～{hms(pieces[ps[-1]][1])} 这一段转写可能和声音错开了（{why}），重转两次还是这样："
              "剪这一段前请先听接缝试听")
    empty = [p for p in range(len(pieces)) if not any(r["p"] == p and r["t"] for r in d["rows"])]
    if empty:
        print(f"  {len(empty)} 段没转出文字（多半是笑声、咳嗽、杂音），剪辑时按停顿处理")
    spent = zhiyan_cost.spent(vs.BASE_URL, key, before)
    if spent:
        print(f"本次花费 {money(spent)}（这个密钥的余额变化，同时间用同一密钥的其他对话也算在内）")
    print(f"结果文件夹：{out}")
    print(f"  {SCRIPT_MD}：带行号、时间和说话人的逐句稿")
    print(f"  {PROGRESS}：转写结果，留着改说话人、改字、剪辑都不用重新转写")
    print("下一步：AI 助手读逐句稿，按开头几句判断谁是主持人、谁是嘉宾，问用户确认名字后运行 speakers；"
          "说话人有明显认错的句子（比如提问被记成嘉宾）也列给用户确认。")
    return 0


# ---------------------------------------------------------------- speakers

def cmd_speakers(a) -> int:
    out = _folder(a.folder)
    prog = vs.Progress(out / PROGRESS)
    d = prog.d
    if not d.get("finished"):
        raise UserError("这期录音还没有转写完")
    changed = []
    for s in a.name or []:
        k, sep, v = s.replace("＝", "=").partition("=")
        k = k.strip().upper()
        if not sep or k not in LETTERS or not v.strip():
            raise UserError(f"「{s}」看不懂，应写成 A=刘强")
        d.setdefault("names", {})[k] = v.strip()
        changed.append(f"{k} = {v.strip()}")
    lines = lines_of(d)
    for s in a.line or []:
        rng, sep, v = s.replace("＝", "=").partition("=")
        v = v.strip().upper()
        if not sep or v not in LETTERS:
            raise UserError(f"「{s}」看不懂，应写成 L12-L15=B（把第 12 到 15 句改成 B 说的）")
        m = re.fullmatch(r"\s*L?(\d+)\s*(?:[-–~～]\s*L?(\d+))?\s*", rng, re.I)
        if not m:
            raise UserError(f"「{rng}」看不懂，应写成 L12 或 L12-L15")
        x, y = int(m[1]), int(m[2] or m[1])
        if not 1 <= x <= y <= len(lines):
            raise UserError(f"行号 L{x}–L{y} 超出范围（共 {len(lines)} 句）")
        for n in range(x, y + 1):
            d.setdefault("spk_over", {})[str(n)] = v
        changed.append(f"L{x}" + (f"–L{y}" if y > x else "") + f" 改成 {v}")
    if a.swap:
        x, y = [c.strip().upper() for c in a.swap.split(",")]
        for r in d["rows"] + d.get("lines", []):
            r["spk"] = {x: y, y: x}.get(r["spk"], r["spk"])
        nm = d.get("names", {})
        nm[x], nm[y] = nm.get(y), nm.get(x)
        d["names"] = {k: v for k, v in nm.items() if v}
        d["spk_over"] = {k: {x: y, y: x}.get(v, v) for k, v in d.get("spk_over", {}).items()}
        changed.append(f"{x}、{y} 对调")
    prog.save()
    write_script(out, d)
    print("已改：" + ("；".join(changed) if changed else "没有改动"))
    print(f"逐句稿已更新：{out / SCRIPT_MD}。没有调用转写，没有扣费。")
    return 0


# ---------------------------------------------------------------- 剪辑方案

PLAN_TEMPLATE = """# 剪辑方案

<!-- 剪辑方案由 AI 助手按逐句稿写，用户确认后 render 出成片。行号见 逐句稿.md。
  节目名 / 本期标题 / 主持人 / 嘉宾：写成品文字稿和简介用
  保留：按播放顺序写要留的句子范围，每行一段，如「L1-L40」。可以调换顺序（把后面讲的精彩段落提到前面）
  去掉：写清每处去掉什么、为什么，如「L12-L14 说错重说」。只给人看，render 以「保留」为准
  删词：句子里只删几个字，如「L23 那个，那个 => 」「L30 啊不对，我重新说一下。 => 」（=> 后面空着就是删掉）
  口头语：轻（只删卡壳、重复）/ 中（再删句首的嗯、啊、那个）/ 不删
  压停顿：是 / 否（长于 1.2 秒的停顿压到 0.6 秒）
  降噪：不降 / 轻 / 中。轻：去低频嗡嗡声和稳定底噪（空调、风扇、电流声），几乎不伤人声；
        中：再加神经网络降噪，键盘声、远处人声、街上的声音也压下去，人声会薄一点。plan 会按录音的底噪给建议，
        并导出同一段 10 秒的「不降 / 轻 / 中」对比试听，听了再定。去回声（空房间的嗡嗡声）做不到
  片头音乐 / 片尾音乐：音乐文件的路径，不要就空着
  章节：「L1 开场」一行一章，写章节标题，render 换算成成片时间
-->

节目名：
本期标题：
主持人：
嘉宾：
口头语：轻
压停顿：是
降噪：不降
片头音乐：
片尾音乐：

## 保留

## 去掉

## 删词

## 章节

## 简介
"""

_KEYS = {"节目名": "show", "本期标题": "title", "主持人": "host", "嘉宾": "guest", "口头语": "filler",
         "压停顿": "squeeze", "降噪": "denoise", "片头音乐": "intro", "片尾音乐": "outro"}
_RANGE = re.compile(r"L(\d+)\s*(?:[-–~～至到]\s*L?(\d+))?", re.I)


def read_plan(out: Path, nlines: int) -> dict:
    p = out / PLAN_MD
    if not p.exists():
        raise UserError(f"结果文件夹里还没有 {PLAN_MD}。请 AI 助手按逐句稿写好剪辑方案（plan --new 生成空白模板）")
    text = vs.read_text_any(p)
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    cfg = {v: "" for v in _KEYS.values()}
    cfg.update({"keep": [], "edits": [], "chapters": [], "intro_text": "", "drop": []})
    sec = ""
    for raw in text.splitlines():
        line = raw.strip()
        if line.startswith("## "):
            sec = line[3:].strip()
            continue
        if not line or line.startswith("#"):
            continue
        if not sec:
            k, sep, v = line.replace("：", ":").partition(":")
            if sep and k.strip() in _KEYS:
                cfg[_KEYS[k.strip()]] = v.strip()
            continue
        body = re.sub(r"^[-*•]\s*", "", line)
        if sec == "保留":
            for m in _RANGE.finditer(body.split("#")[0]):
                x, y = int(m[1]), int(m[2] or m[1])
                if not 1 <= x <= y <= nlines:
                    raise UserError(f"{PLAN_MD}「保留」里的 L{x}–L{y} 超出范围（逐句稿共 {nlines} 句）")
                cfg["keep"].append((x, y))
        elif sec == "去掉":
            cfg["drop"].append(body)
        elif sec == "删词":
            m = re.match(r"L(\d+)\s+(.*?)\s*[=＝][>＞]\s*(.*)$", body, re.I)
            if not m:
                raise UserError(f"{PLAN_MD}「删词」这行看不懂：{body}（应写成 L23 原文片段 => 改后，删掉就留空）")
            cfg["edits"].append((int(m[1]), m[2], m[3]))
        elif sec == "章节":
            m = re.match(r"L(\d+)\s+(.+)$", body, re.I)
            if m:
                cfg["chapters"].append((int(m[1]), m[2].strip()))
        elif sec == "简介":
            cfg["intro_text"] += body + "\n"
    if not cfg["keep"]:
        raise UserError(f"{PLAN_MD} 的「保留」是空的。至少写一行，比如 L1-L{nlines}")
    cfg["filler"] = {"不删": "none", "轻": "light", "中": "mid"}.get(cfg["filler"] or "轻", "light")
    cfg["squeeze"] = (cfg["squeeze"] or "是") not in ("否", "不", "不要", "no")
    dn = (cfg["denoise"] or "不降").strip()
    if dn not in DENOISE:
        raise UserError(f"{PLAN_MD} 里「降噪」写成了「{dn}」，只能写 不降 / 轻 / 中")
    cfg["denoise"] = DENOISE[dn]
    return cfg


# 口头语：轻档只删卡壳的重复（「那个，那个」「我我我」）；中档再删句首和逗号后的嗯、啊、呃、那个
_LIGHT = [re.compile(r"(那个|就是|这个|然后)[，、]?(?=\1)"), re.compile(r"([我你他她这那就也])\1+(?=[一-鿿])")]
_MID = re.compile(r"(?:(?<=^)|(?<=[，。？！、]))\s*(?:嗯+|啊+|呃+|额+|那个|就是说)[，、。]?")


def clean_words(t: str, level: str) -> str:
    if level == "none":
        return t
    t = _LIGHT[0].sub("", t)
    t = _LIGHT[1].sub(r"\1", t)             # 「我我我觉得」留一个「我」
    t = re.sub(r"……+", "，", t)
    if level == "mid":
        t = _MID.sub("", t)
    return re.sub(r"^[，、]+", "", t).strip()


def word_cuts(ln: dict, frm: str, to: str, fine: list, wav: Path | None = None,
              warn: list | None = None) -> tuple[list[tuple[float, float]], str]:
    """一句里删掉 frm（或改成 to）：按字数估出 frm 在这句里的时间，挪到最近的短停顿上剪掉。
    返回要剪掉的时间段和改后的文字。to 不为空时只改文字稿，不剪声音（用来改错字）。"""
    t = ln["t"]
    k = t.find(frm)
    if k < 0:
        raise UserError(f"{PLAN_MD}「删词」L{ln['n']}：这句里没有「{frm}」。原句：{t}")
    new = t[:k] + to + t[k + len(frm):]
    if to.strip():
        return [], new
    n = max(nchars(t), 1)
    a = ln["s"] + (ln["e"] - ln["s"]) * nchars(t[:k]) / n
    b = ln["s"] + (ln["e"] - ln["s"]) * nchars(t[:k + len(frm)]) / n
    # 只认真正的停顿边界：前面一个停顿结束在这里之前、后面一个停顿开始在这里之后，两者都离得近
    pre = max((p for p in fine if p[1] <= a + 0.06), key=lambda p: p[1], default=None)
    post = min((p for p in fine if p[0] >= b - 0.06), key=lambda p: p[0], default=None)
    ok_pre = pre is not None and a - pre[1] < 0.7
    ok_post = post is not None and post[0] - b < 0.7
    if ok_pre and ok_post:          # 两头都落在停顿里：精确，剪掉的是这一处的声音
        a2, b2 = max(pre[1], ln["s"]), min(post[0], ln["e"])
    elif ok_pre or ok_post:         # 只有一边有停顿：另一边按字数估，可能差几十分之一秒
        a2 = max(pre[1], ln["s"]) if ok_pre else a
        b2 = min(post[0], ln["e"]) if ok_post else b
        if warn is not None:
            warn.append(f"删词 L{ln['n']}「{frm}」只有一边有停顿，另一头是按字数估的，出成片前听一下接缝")
    else:
        a2, b2 = a, b
        if warn is not None:
            warn.append(f"删词 L{ln['n']}「{frm}」夹在字中间、前后没有停顿，切点只能按字数估，可能留半个字或吃掉半个字")
    if b2 - a2 < 0.08:
        a2, b2 = a, min(b + 0.25, ln["e"])
    return [(max(a2, ln["s"]), min(b2, ln["e"]))], new


def build_edl(d: dict, lines: list[dict], cfg: dict, fine: list,
              wav: Path | None = None) -> tuple[list[list[float]], list[dict], list[str]]:
    """保留的句子 → 原录音里要拼起来的片段 [起, 止]；同时得出成片里每句的新时间。"""
    by_n = {ln["n"]: ln for ln in lines}
    edits = {}
    for n, frm, to in cfg["edits"]:
        if n not in by_n:
            raise UserError(f"{PLAN_MD}「删词」里的 L{n} 不在逐句稿里")
        edits.setdefault(n, []).append((frm, to))
    total = d["total"]
    warn = []
    segs, kept = [], []
    for x, y in cfg["keep"]:
        run = [by_n[n] for n in range(x, y + 1) if n in by_n]
        if not run:
            continue
        a = vs._snap_in(run[0]["s"], fine, 0.0)
        b = vs._snap_out(run[-1]["e"], fine, total)
        cuts = []
        # 句间长停顿压短
        if cfg["squeeze"]:
            for p, q in zip(run, run[1:]):
                gap = q["s"] - p["e"]
                if gap > PAUSE_LONG:
                    m = (p["e"] + q["s"]) / 2
                    cuts.append((m - (gap - PAUSE_KEEP) / 2, m + (gap - PAUSE_KEEP) / 2))
        for ln in run:
            for frm, to in edits.get(ln["n"], []):
                c, ln["t2"] = word_cuts(dict(ln, t=ln.get("t2", ln["t"])), frm, to, fine, wav, warn)
                cuts += c
        cuts.sort()
        pos = a
        for c0, c1 in cuts:
            if c0 > pos + 0.05:
                segs.append([pos, c0])
            pos = max(pos, c1)
        if b > pos + 0.05:
            segs.append([pos, b])
        kept += run
    # 成片时间
    out_t, acc = [], 0.0
    for s0, s1 in segs:
        out_t.append((s0, s1, acc))
        acc += s1 - s0
    def remap(t):
        for s0, s1, base in out_t:
            if s0 - 0.01 <= t <= s1 + 0.01:
                return base + min(max(t - s0, 0), s1 - s0)
        # 句子开头落在被切掉的停顿里（切点挪进了停顿），算到下一段的开头
        for s0, s1, base in out_t:
            if s0 - 1.5 <= t < s0:
                return base
        return None
    final = []
    for ln in kept:
        s, e = remap(ln["s"]), remap(ln["e"])
        if s is None and e is None:
            continue
        s = s if s is not None else e
        e = e if e is not None else s
        text = clean_words(ln.get("t2", ln["t"]), cfg["filler"])
        if text:
            final.append({"n": ln["n"], "s": s, "e": max(e, s + 0.3), "spk": ln["spk"], "t": text})
    seen = set()
    for x, y in cfg["keep"]:
        for n in range(x, y + 1):
            if n in seen:
                warn.append(f"L{n} 在「保留」里出现了不止一次，成片里会播两遍")
                break
            seen.add(n)
    return segs, final, warn


def cmd_plan(a) -> int:
    out = _folder(a.folder)
    d = _load(out)
    lines = lines_of(d)
    if a.new or not (out / PLAN_MD).exists():
        if (out / PLAN_MD).exists() and not a.force:
            raise UserError(f"{PLAN_MD} 已经有了。要重写请加 --force（旧的会被覆盖）")
        nm = names(d)
        host = [v for k, v in sorted(nm.items())][:1]
        (out / PLAN_MD).write_text(PLAN_TEMPLATE.replace("主持人：\n", f"主持人：{host[0] if host else ''}\n"),
                                   encoding="utf-8")
        print(f"已生成空白的 {PLAN_MD}，请 AI 助手按逐句稿填好「保留」「去掉」「删词」「章节」，再运行 plan 核对。")
        return 0
    cfg = read_plan(out, len(lines))
    wav = out / AUDIO_TMP
    if not wav.exists():
        to_wav([Path(f) for f in d["files"]], wav, d.get("tracks", False))
    fine = pauses(wav, d["noise"], 0.08)
    segs, final, warn = build_edl(d, lines, cfg, fine, wav)
    kept_n = {ln["n"] for ln in final}
    dropped = [ln for ln in lines if ln["n"] not in kept_n]
    dur = sum(b - a for a, b in segs)
    print(f"剪辑方案：保留 {len(kept_n)} 句、去掉 {len(dropped)} 句；成片约 {hms(dur)}（原录音 {hms(d['total'])}），"
          f"接缝 {max(len(segs) - 1, 0)} 处。口头语：{ {'none': '不删', 'light': '轻', 'mid': '中'}[cfg['filler']] }；"
          f"压停顿：{'是' if cfg['squeeze'] else '否'}")
    for w in warn:
        print(f"  ⚠ {w}")
    # 被去掉、方案里又没写理由的大段，提醒看一眼
    runs, cur = [], []
    for ln in lines:
        if ln["n"] in kept_n:
            if cur:
                runs.append(cur)
            cur = []
        else:
            cur.append(ln)
    if cur:
        runs.append(cur)
    drop_text = " ".join(cfg["drop"])
    silent = [r for r in runs if sum(nchars(x["t"]) for x in r) >= 30 and not any(f"L{x['n']}" in drop_text for x in r)]
    for r in silent[:10]:
        print(f"  ⚠ L{r[0]['n']}–L{r[-1]['n']} 没保留，「去掉」里也没写原因（{sum(nchars(x['t']) for x in r)} 字）："
              f"{r[0]['t'][:24]}……")
    for k, v in (("intro", "片头音乐"), ("outro", "片尾音乐")):
        if cfg[k] and not Path(cfg[k]).expanduser().exists():
            print(f"  ⚠ 找不到{v}「{cfg[k]}」")
    # 接缝试听：只导出「跳过了内容」的接缝（同一段里压停顿、删词的接缝也导出，方便听）
    sd = out / SEAM_DIR
    if sd.exists():
        for f in sd.glob("*.mp3"):
            f.unlink()
    sd.mkdir(exist_ok=True)
    src_hi = _hi_source(out, d)
    for k, (p, q) in enumerate(zip(segs, segs[1:]), 1):
        a0, a1 = max(p[1] - SEAM_SEC, p[0]), p[1]
        b0, b1 = q[0], min(q[0] + SEAM_SEC, q[1])
        vs.seam_mp3(src_hi, a0, a1, b0, b1, sd / f"接缝{k:02d}_{hms(a1).replace(':', '.')}.mp3")
    if len(segs) > 1:
        print(f"接缝试听：{sd}（{len(segs) - 1} 个，每个是接缝前后各 4 秒，听听接得顺不顺）")
    nf, sp = noise_floor(out / AUDIO_TMP, d)
    rec, why = denoise_advice(nf, sp)
    print(f"降噪：方案里写的是「{DENOISE_NAME[cfg['denoise']]}」；{why}。")
    clips = compare_clips(src_hi, d, out, nf)
    print(f"降噪对比：{out / COMPARE_DIR}（同一段 10 秒：{'、'.join(c.stem for c in clips)}），请用户听了选，"
          "人声发闷、有水下感就退一档。")
    print("核对完，没有调用转写，没有扣费。用户确认后运行 render 出成片。")
    return 0


def _hi_source(out: Path, d: dict) -> Path:
    """出成片用的原音质单轨（几段录音接起来 / 多轨混在一起，44.1k 立体声）。"""
    p = out / ".source.wav"
    srcs = [Path(f) for f in d["files"]]
    if p.exists():
        return p
    args = []
    for s in srcs:
        args += ["-i", str(s)]
    n = len(srcs)
    pre = "".join(f"[{k}:a]aresample=44100,aformat=channel_layouts=stereo[a{k}];" for k in range(n))
    if d.get("tracks") and n > 1:
        flt = pre + "".join(f"[a{k}]" for k in range(n)) + f"amix=inputs={n}:normalize=0[m]"
    else:
        flt = pre + "".join(f"[a{k}]" for k in range(n)) + f"concat=n={n}:v=0:a=1[m]"
    r = run_ff(["-loglevel", "error", "-y", *args, "-filter_complex", flt, "-map", "[m]", "-c:a", "pcm_s16le", str(p)])
    if r.returncode:
        raise UserError(f"读不出原录音：{r.stderr.decode('utf-8', 'replace')[:200]}")
    return p


# ---------------------------------------------------------------- 降噪

def assets_dir() -> Path:
    return Path(__file__).resolve().parent.parent / "assets"


def denoise_filter(level: str, nf: float | None) -> str:
    """降噪滤镜链（在 44.1k 立体声上用）。nf 是测出来的底噪（dBFS），给 afftdn 当起点。
    中档的 arnndn 模型用相对路径（ffmpeg 在 assets 目录里跑），Windows 盘符的冒号写进滤镜参数要转义，容易出错。"""
    if level == "none":
        return ""
    floor = max(-80.0, min(-25.0, (nf if nf is not None else -55.0) + 3))
    light = f"highpass=f=80,afftdn=nr=20:nf={floor:.0f}:tn=1"
    if level == "light":
        return light
    return f"highpass=f=80,arnndn=m={RNN_MODEL}:mix=0.85,afftdn=nr=8:nf={floor:.0f}:tn=1"


def run_denoise(args: list[str], **kw):
    return run_ff(args, cwd=str(assets_dir()), **kw)


def noise_floor(wav16: Path, d: dict) -> tuple[float | None, float | None]:
    """底噪（没人说话的地方的音量，dBFS）和说话的音量（dBFS），用转写时取出的 16k 单声道算。"""
    import numpy as np
    r = run_ff(["-loglevel", "error", "-i", str(wav16), "-f", "s16le", "-ac", "1", "-ar", "16000", "pipe:1"])
    if r.returncode or not r.stdout:
        return None, None
    x = np.frombuffer(r.stdout, dtype=np.int16).astype(np.float32) / 32768
    sr = 16000
    def db(a):
        return float(20 * np.log10(np.sqrt(np.mean(a ** 2)) + 1e-9)) if len(a) else None
    gaps = [(a, b) for a, b in d.get("fine", []) if b - a >= 0.3]
    quiet = np.concatenate([x[int((a + 0.08) * sr):int((b - 0.08) * sr)] for a, b in gaps]) if gaps else np.zeros(0)
    loud = np.concatenate([x[int(a * sr):int(b * sr)] for a, b in d["pieces"]]) if d.get("pieces") else np.zeros(0)
    if len(quiet) < sr:                       # 停顿太少：取最安静的 5% 的 50ms 小窗
        w = int(0.05 * sr)
        n = len(x) // w
        if n < 20:
            return None, db(loud)
        e = np.sort(np.sqrt(np.mean(x[:n * w].reshape(n, w) ** 2, axis=1)))
        return float(20 * np.log10(np.mean(e[: max(1, n // 20)]) + 1e-9)), db(loud)
    return db(quiet), db(loud)


def denoise_advice(nf: float | None, sp: float | None) -> tuple[str, str]:
    if nf is None:
        return "light", "测不出底噪（几乎没有停顿），建议先听对比"
    snr = (sp - nf) if sp is not None else None
    tail = f"底噪约 {nf:.0f} dBFS" + (f"，人声比底噪高 {snr:.0f} dB" if snr is not None else "")
    if nf < -62 and (snr is None or snr > 40):
        return "none", tail + "，录音很干净，不用降噪"
    if nf < -48 and (snr is None or snr > 25):
        return "light", tail + "，有一点底噪，建议「轻」"
    return "mid", tail + "，背景声比较明显，建议「中」，先听对比再定"


def compare_clips(src_hi: Path, d: dict, out: Path, nf: float | None) -> list[Path]:
    """挑一段 10 秒（有说话也有停顿、底噪最明显的），导出不降 / 轻 / 中三个版本，都调到 -16 LUFS 方便比较。"""
    pieces = d["pieces"]
    total = d["total"]
    best, best_t = -1.0, 0.0
    for a, _ in pieces:
        t0, t1 = max(0.0, a - 1.0), min(total, a + 9.0)
        talk = sum(max(0, min(y, t1) - max(x, t0)) for x, y in pieces)
        if 4.0 <= talk <= 8.5 and t1 - t0 >= 8:
            score = 10 - abs(talk - 6.5)
            if score > best:
                best, best_t = score, t0
    cd = out / COMPARE_DIR
    cd.mkdir(exist_ok=True)
    for f in cd.glob("*.mp3"):
        f.unlink()
    res = []
    for lv in ("none", "light", "mid"):
        chain = denoise_filter(lv, nf)
        af = (chain + "," if chain else "") + f"loudnorm=I={TARGET_LUFS}:TP={TRUE_PEAK}"
        dst = cd / f"{['1', '2', '3'][['none', 'light', 'mid'].index(lv)]}_{DENOISE_NAME[lv]}.mp3"
        r = run_denoise(["-loglevel", "error", "-y", "-ss", f"{best_t:.2f}", "-t", "10", "-i", str(src_hi),
                         "-af", af, "-ar", "44100", "-b:a", "128k", str(dst)])
        if r.returncode:
            raise UserError(f"降噪对比没导出来（{DENOISE_NAME[lv]}）：{r.stderr.decode('utf-8', 'replace')[:200]}")
        res.append(dst)
    return res


# ---------------------------------------------------------------- render

def spk_gains(src: Path, d: dict, lines: list[dict]) -> dict:
    """每个说话人的响度，调到一样大（最多加减 12dB）。"""
    lufs = {}
    for s in sorted({ln["spk"] for ln in lines}):
        segs = sorted(((ln["s"], ln["e"]) for ln in lines if ln["spk"] == s), key=lambda x: x[1] - x[0], reverse=True)[:12]
        vals = [v for v in (vs.loudness(src, a, b) for a, b in segs) if v is not None]
        if vals:
            lufs[s] = sorted(vals)[len(vals) // 2]
    if len(lufs) < 2:
        return {}
    ref = max(lufs.values())
    return {s: max(-12.0, min(12.0, ref - v)) for s, v in lufs.items()}


def render_audio(src: Path, segs: list, gains: dict, lines: list[dict], cfg: dict, dst_wav: Path,
                 nf: float | None = None) -> float:
    """拼接、按说话人调音量、接缝淡入淡出、加片头片尾音乐、整体响度到 -16 LUFS。返回成片时长。"""
    import numpy as np
    sr = 44100
    r = run_ff(["-loglevel", "error", "-i", str(src), "-f", "f32le", "-ac", "2", "-ar", str(sr), "pipe:1"])
    if r.returncode:
        raise UserError(f"读不出原录音：{r.stderr.decode('utf-8', 'replace')[:200]}")
    x = np.frombuffer(r.stdout, dtype=np.float32).reshape(-1, 2).copy()
    if gains:
        g = np.ones(len(x), dtype=np.float32)
        for ln in lines:
            db = gains.get(ln["spk"], 0.0)
            if abs(db) > 0.5:
                a, b = int(ln["s"] * sr), int(ln["e"] * sr)
                g[a:b] = 10 ** (db / 20)
        k = int(0.05 * sr)                      # 音量变化 50ms 过渡，不跳
        g = np.convolve(g, np.ones(k, dtype=np.float32) / k, mode="same")
        x *= g[:, None]
    f = int(XFADE * sr)
    ramp = np.linspace(0, 1, f, dtype=np.float32)[:, None]
    parts = []
    for a, b in segs:
        y = x[int(a * sr):int(b * sr)].copy()
        if len(y) > 2 * f:
            y[:f] *= ramp
            y[-f:] *= ramp[::-1]
        parts.append(y)
    body = np.concatenate(parts) if parts else np.zeros((0, 2), dtype=np.float32)
    tmp = dst_wav.with_name(".body.f32")
    tmp.write_bytes(body.astype(np.float32).tobytes())
    dur = len(body) / sr
    ins = ["-f", "f32le", "-ar", str(sr), "-ac", "2", "-i", str(tmp)]
    flt, last = "", "[0:a]"
    chain = denoise_filter(cfg.get("denoise", "none"), nf)
    if chain:                                   # 只给人声降噪，片头片尾音乐不动
        flt += f"[0:a]{chain}[dn];"
        last = "[dn]"
    k = 1
    if cfg["intro"]:
        ins += ["-i", str(Path(cfg["intro"]).expanduser())]
        flt += (f"[{k}:a]aresample={sr},aformat=channel_layouts=stereo,volume=-14dB,afade=t=out:st=6:d=3,atrim=0:9[in];"
                f"[in]{last}concat=n=2:v=0:a=1[c{k}];")
        last, k = f"[c{k}]", k + 1
        dur += 9 - 0
    if cfg["outro"]:
        ins += ["-i", str(Path(cfg["outro"]).expanduser())]
        flt += (f"[{k}:a]aresample={sr},aformat=channel_layouts=stereo,volume=-14dB,atrim=0:12,afade=t=in:d=1,"
                f"afade=t=out:st=9:d=3[out];{last}[out]concat=n=2:v=0:a=1[c{k}];")
        last, k = f"[c{k}]", k + 1
        dur += 12
    flt += f"{last}highpass=f=70,loudnorm=I={TARGET_LUFS}:TP={TRUE_PEAK}:LRA=11[o]"
    r = run_denoise(["-loglevel", "error", "-y", *ins, "-filter_complex", flt, "-map", "[o]", "-ar", str(sr),
                     "-c:a", "pcm_s16le", str(dst_wav)])
    tmp.unlink(missing_ok=True)
    if r.returncode:
        raise UserError(f"出成片失败：{r.stderr.decode('utf-8', 'replace')[:300]}")
    return vs.probe(dst_wav)["dur"]


def cmd_render(a) -> int:
    out = _folder(a.folder)
    d = _load(out)
    lines = lines_of(d)
    cfg = read_plan(out, len(lines))
    pairs = vs.load_fixes(out / FIXES_NAME)
    for ln in lines:
        for x, y in pairs:
            ln["t"] = ln["t"].replace(x, y)
    wav16 = out / AUDIO_TMP
    if not wav16.exists():
        to_wav([Path(f) for f in d["files"]], wav16, d.get("tracks", False))
    fine = pauses(wav16, d["noise"], 0.08)
    segs, final, warn = build_edl(d, lines, cfg, fine, wav16)
    for w in warn:
        print(f"  ⚠ {w}")
    src = _hi_source(out, d)
    print("调平两个人的音量……" if len({ln["spk"] for ln in lines}) > 1 else "处理音频……")
    gains = {} if a.no_level else spk_gains(src, d, lines)
    for s, g in sorted(gains.items()):
        if abs(g) > 0.5:
            print(f"  {who(d, s)} 调 {g:+.1f} dB")
    stem = (cfg["title"] or Path(d["files"][0]).stem).strip()
    stem = re.sub(r'[\\/:*?"<>|]', "_", stem)[:40] or "成片"
    wav = out / f"{stem}.wav"
    nf = noise_floor(wav16, d)[0] if cfg["denoise"] != "none" else None
    print("拼接、淡入淡出、" + (f"降噪（{DENOISE_NAME[cfg['denoise']]}）、" if cfg["denoise"] != "none" else "")
          + "整体响度调到 -16 LUFS……（在本机做，不扣费）")
    dur = render_audio(src, segs, gains, lines, cfg, wav, nf)
    mp3 = out / f"{stem}.mp3"
    r = run_ff(["-loglevel", "error", "-y", "-i", str(wav), "-c:a", "libmp3lame", "-b:a", "128k", "-id3v2_version", "3",
                "-metadata", f"title={cfg['title'] or stem}", "-metadata", f"artist={cfg['show'] or ''}", str(mp3)])
    if r.returncode:
        raise UserError(f"转 mp3 失败：{r.stderr.decode('utf-8', 'replace')[:200]}")
    shift = 9.0 if cfg["intro"] else 0.0
    for ln in final:
        ln["s"] += shift
        ln["e"] += shift
    nm = names(d)
    label = lambda s: nm.get(s) or s  # noqa: E731
    # SRT（每句一条，带说话人）
    cues = [[ln["s"], ln["e"], f"{label(ln['spk'])}：{ln['t']}"] for ln in final]
    for i in range(len(cues) - 1):
        cues[i][1] = min(cues[i][1], cues[i + 1][0])
    with open(out / f"{stem}.srt", "w", encoding="utf-8") as f:
        for i, (s, e, t) in enumerate(cues, 1):
            f.write(f"{i}\n{vs.srt_ts(s)} --> {vs.srt_ts(e)}\n{t}\n\n")
    # 章节
    by_n = {ln["n"]: ln for ln in final}
    chap = []
    for n, title in cfg["chapters"]:
        hit = by_n.get(n) or next((ln for ln in final if ln["n"] >= n), None)
        if hit:
            chap.append((0.0 if not chap and hit["s"] - shift < 5 else hit["s"], title))
    # 文字稿（md + Word），同一人连续说的并成一段
    head = cfg["title"] or stem
    md = [f"# {head}", ""]
    meta = [f"节目：{cfg['show']}" if cfg["show"] else "", f"主持人：{cfg['host']}" if cfg["host"] else "",
            f"嘉宾：{cfg['guest']}" if cfg["guest"] else "", f"时长：{hms(dur)}"]
    md.append("　".join(x for x in meta if x))
    md.append("")
    if cfg["intro_text"].strip():
        md += ["## 本期简介", "", cfg["intro_text"].strip(), ""]
    if chap:
        md += ["## 章节", ""] + [f"- {hms(t)} {title}" for t, title in chap] + [""]
    md += ["## 文字稿", ""]
    cur, buf, t0 = None, [], 0.0
    ch_iter = list(chap)
    for ln in final:
        while ch_iter and ln["s"] >= ch_iter[0][0] - 0.01:
            if buf:
                md.append(f"**{label(cur)}**（{hms(t0)}）：{''.join(buf)}")
                md.append("")
                buf, cur = [], None
            md += [f"### {ch_iter[0][1]}", ""]
            ch_iter.pop(0)
        if ln["spk"] != cur:
            if buf:
                md.append(f"**{label(cur)}**（{hms(t0)}）：{''.join(buf)}")
                md.append("")
            cur, buf, t0 = ln["spk"], [], ln["s"]
        buf.append(ln["t"] if re.search(r"[。？！…”」]$", ln["t"]) else ln["t"] + ("" if ln["t"].endswith("，") else "，"))
    if buf:
        md.append(f"**{label(cur)}**（{hms(t0)}）：{''.join(buf)}")
    text_md = "\n".join(md).replace("，**", "。**") + "\n"
    (out / f"{stem}_文字稿.md").write_text(text_md, encoding="utf-8")
    try:
        import zy_docx
        zy_docx.md_to_docx(text_md, out / f"{stem}_文字稿.docx", kind="resume")
    except Exception as e:  # noqa: BLE001
        print(f"  ⚠ Word 文字稿没生成（{e}），md 版已经有了")
    # 发布用的简介 + 章节时间点
    shownotes = [f"{head}", ""]
    if cfg["intro_text"].strip():
        shownotes += [cfg["intro_text"].strip(), ""]
    if cfg["guest"]:
        shownotes += [f"本期嘉宾：{cfg['guest']}", ""]
    if chap:
        shownotes += ["时间轴："] + [f"{hms(t)} {title}" for t, title in chap]
    (out / f"{stem}_简介与章节.txt").write_text("\n".join(shownotes).strip() + "\n", encoding="utf-8")
    lufs = vs.loudness(wav, 0, dur)
    print(f"成片：{mp3}")
    print(f"  时长 {hms(dur)}（原录音 {hms(d['total'])}），响度 {lufs:.1f} LUFS" if lufs is not None else f"  时长 {hms(dur)}")
    print(f"  {wav.name}：无损版（剪映、Audition 里再加工用）")
    print(f"  {stem}_文字稿.docx / .md：带说话人的文字稿" + (f"，{len(chap)} 个章节" if chap else ""))
    print(f"  {stem}_简介与章节.txt：发布时贴到节目简介里（小宇宙、喜马拉雅等识别时间点）")
    print(f"  {stem}.srt：和成片对齐的字幕（做视频版时用）")
    print("出成片在本机完成，没有调用转写，没有扣费。发布前请完整听一遍，重点听接缝。")
    if a.cleanup:
        for p in (out / ".source.wav", wav16):
            p.unlink(missing_ok=True)
    return 0


# ---------------------------------------------------------------- main

def main(argv=None) -> int:
    sys.stdout.reconfigure(line_buffering=True)
    ap = argparse.ArgumentParser(prog="podcast_edit.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和转写模型")
    t = sub.add_parser("transcribe", help="录音转成带说话人的逐句稿")
    t.add_argument("files", nargs="+", help="录音文件（几段按给出的顺序接起来），或放录音的文件夹")
    t.add_argument("--tracks", action="store_true", help="多轨录音：每个文件是一个人的音轨，按音轨分说话人")
    t.add_argument("--speakers", type=int, help="这期有几个人说话（不填自动判断）")
    t.add_argument("--terms", help="嘉宾名字、节目名、专业词，用逗号隔开")
    t.add_argument("--confirm", action="store_true", help="费用超过 ¥10 或余额可能不够时，用户同意后加上")
    t.add_argument("--out", help="结果文件夹，默认在录音旁边新建「录音名_播客剪辑」")
    s = sub.add_parser("speakers", help="改说话人（不扣费）")
    s.add_argument("folder", help="transcribe 生成的结果文件夹")
    s.add_argument("--name", action="append", help="给说话人起名字，如 A=刘强（可以写多次）")
    s.add_argument("--line", action="append", help="把某几句改成另一个人说的，如 L12-L15=B（可以写多次）")
    s.add_argument("--swap", help="两个人整体对调，如 A,B")
    p = sub.add_parser("plan", help="核对剪辑方案，导出接缝试听（不扣费）")
    p.add_argument("folder", help="transcribe 生成的结果文件夹")
    p.add_argument("--new", action="store_true", help="生成空白的剪辑方案模板")
    p.add_argument("--force", action="store_true", help="和 --new 一起用：覆盖已有的剪辑方案")
    r = sub.add_parser("render", help="按剪辑方案出成片（不扣费）")
    r.add_argument("folder", help="transcribe 生成的结果文件夹")
    r.add_argument("--no-level", action="store_true", help="不调平说话人之间的音量")
    r.add_argument("--cleanup", action="store_true", help="出完成片删掉中间文件（之后改方案要重新取音频，仍不扣费）")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "transcribe": cmd_transcribe, "speakers": cmd_speakers,
                "plan": cmd_plan, "render": cmd_render}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("已中断。已经转好的部分保存在进度文件里，原命令再运行一次会从断点继续，不重复扣费。", file=sys.stderr)
        return 130
    except PermissionError as err:
        print(f"出错了：没法读写「{Path(err.filename or '').name or err.filename}」。文件可能正在被别的软件打开，关掉后再试。",
              file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
