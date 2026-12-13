"""声音克隆·复刻自己的声音：克隆之前先把录音样本准备好——出要念的文本（音素覆盖、日常语气、
情绪句、数字和英文），检查录音（时长、采样率、声道、音量、削波、静音、噪声底），告诉你能不能
拿去克隆、哪里要重录；裁掉首尾静音、统一采样率和音量，导出干净样本；出录音说明和授权提醒。
不联网、不上传录音。真正克隆和合成声音转到 hopkit-voiceover（收费，先报价）。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import wave
from pathlib import Path

import hk_route as hk

MIN_SEC, GOOD_SEC = 60, 180      # 少于 1 分钟基本没法克隆；3 分钟以上比较稳
RATE_MIN = 16000
TARGET_RATE = 24000


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:24] or "录音"


def out_file(o, default):
    return hk.new_path(Path(o).expanduser() if o else Path.cwd() / default)


def secs(x):
    return f"{x:.1f} 秒" if x < 60 else f"{int(x // 60)} 分 {x % 60:.0f} 秒"


# ---------- 读 wav ----------

def read_wav(f):
    try:
        with wave.open(str(f), "rb") as w:
            n, sw, ch, rate, _, _ = w.getframerate(), w.getsampwidth(), w.getnchannels(), w.getframerate(), w.getnframes(), None
            n = w.getnframes()
            raw = w.readframes(n)
            return {"rate": rate, "ch": ch, "width": sw, "frames": n, "raw": raw}
    except (wave.Error, EOFError):
        raise hk.UserError(f"{f.name} 不是标准 wav；mp3、m4a 先用播放器或剪辑软件导出成 wav（16 位、单声道、16k 以上）") from None


def samples(d):
    """→ 0～1 的单声道浮点列表（16 位）"""
    raw, ch, sw = d["raw"], d["ch"], d["width"]
    if sw != 2:
        raise hk.UserError(f"采样位深是 {sw * 8} 位；导出成 16 位 wav")
    import array
    a = array.array("h")
    a.frombytes(raw[: len(raw) // 2 * 2])
    if sys.byteorder == "big":
        a.byteswap()
    out = [x / 32768.0 for x in a]
    if ch == 2:
        out = [(out[i] + out[i + 1]) / 2 for i in range(0, len(out) - 1, 2)]
    return out


def analyze(x, rate):
    n = len(x)
    if not n:
        raise hk.UserError("这个 wav 是空的")
    dur = n / rate
    peak = max(abs(v) for v in x)
    rms = math.sqrt(sum(v * v for v in x) / n)
    clip = sum(1 for v in x if abs(v) >= 0.995) / n
    # 按 20ms 一帧看静音和噪声底
    fr = max(1, int(rate * 0.02))
    frames = [x[i:i + fr] for i in range(0, n, fr)]
    e = [math.sqrt(sum(v * v for v in f) / len(f)) for f in frames]
    quiet = sum(1 for v in e if v < 0.005) / max(1, len(e))
    noise = sorted(e)[max(0, int(len(e) * 0.1))] if e else 0
    loud = sum(1 for v in e if v > 0.005) / max(1, len(e))
    return {"dur": dur, "peak": peak, "rms": rms, "clip": clip, "quiet": quiet,
            "noise": noise, "speech": loud, "rate": rate}


def db(v):
    return 20 * math.log10(max(1e-6, v))


def verdict(st):
    issues, score = [], 100
    if st["dur"] < MIN_SEC:
        score -= 45
        issues.append(("✘", f"只有 {secs(st['dur'])}；克隆至少要 1 分钟干净人声，3 分钟以上更稳"))
    elif st["dur"] < GOOD_SEC:
        score -= 12
        issues.append(("·", f"{secs(st['dur'])}，能用；能录到 3 分钟以上效果更稳"))
    if st["rate"] < RATE_MIN:
        score -= 20
        issues.append(("⚠", f"采样率 {st['rate']} Hz 太低；用 16000 Hz 以上，24000 或 44100 更好"))
    if st["clip"] > 0.001:
        score -= 25
        issues.append(("⚠", f"有 {st['clip']:.1%} 的采样削顶（音量爆了），这一段要重录或调小音量"))
    if db(st["rms"]) < -38:
        score -= 25
        issues.append(("⚠", f"整体太小声（{db(st['rms']):.0f} dBFS）；离麦近一点、调大增益"))
    elif db(st["rms"]) > -8:
        score -= 15
        issues.append(("⚠", f"整体太大声（{db(st['rms']):.0f} dBFS），容易爆音"))
    if st["quiet"] >= 0.03 and st["noise"] > 0.02:   # 几乎没有静音段时，底噪估计不可靠，不判
        score -= 20
        issues.append(("⚠", f"底噪偏高（安静段约 {db(st['noise']):.0f} dBFS）；关空调风扇，换安静房间"))
    if st["quiet"] > 0.45:
        score -= 10
        issues.append(("·", f"{st['quiet']:.0%} 的时间几乎没有声音；停顿太多，录的时候连贯一点"))
    if st["speech"] < 0.3:
        score -= 20
        issues.append(("⚠", "有声内容太少，大部分是静音或噪声"))
    return max(0, score), issues


def cmd_check(a):
    fs = [Path(a.audio).expanduser()] if a.audio else []
    if a.dir:
        d = Path(a.dir).expanduser()
        fs = sorted(x for x in d.iterdir() if x.suffix.lower() in (".wav", ".WAV")) if d.is_dir() else []
    if not fs:
        raise hk.UserError("给一个 wav 文件，或者用 --dir 指一个文件夹")
    for f in fs:
        if not f.is_file():
            raise hk.UserError(f"找不到：{f}")
        d = read_wav(f)
        st = analyze(samples(d), d["rate"])
        score, issues = verdict(st)
        print(f"【{f.name}】{st['rate']} Hz，{d['ch']} 声道，{secs(st['dur'])}")
        print(f"  峰值 {db(st['peak']):.0f} dBFS，平均 {db(st['rms']):.0f} dBFS，削顶 {st['clip']:.2%}，"
              f"静音 {st['quiet']:.0%}，底噪 {db(st['noise']):.0f} dBFS")
        print(f"  评分 {score}/100：" + ("可以直接拿去克隆" if score >= 75 else ("能用，但建议重录问题项" if score >= 50 else "先重录")))
        for lv, msg in issues:
            print(f"  {lv} {msg}")
        print()
    print("克隆和合成：hopkit-voiceover（收费，先报价）。只裁静音、统一音量可以跑 trim。")
    return 0


# ---------- 出录音文本 ----------

PHON = {
    "声母全覆盖": "爸爸妈妈的飞机，哥哥姐姐喝水，弟弟踢球，天太冷，早上好，安静，西安，认真，走路，吃饭，睡觉",
    "韵母全覆盖": "一二三四五六七八九十，藕、鹅、衣、乌、鱼，白猫黑狗，花草树木，山高水长，风清月明",
    "日常语气": "今天天气不错，我们下午去公园走走吧。你吃饭了没有？我等会儿再给你打电话。",
    "数字和单位": "二零二六年，三百五十块，百分之十五，三点五公斤，一米八，上午九点半。",
    "英文和缩写": "这台电脑的 CPU 和 GPU 都不错，WiFi 信号满格，APP 已经更新了。",
    "情绪句": "太好了，终于做完了！这个真的有点麻烦，我再想想。别着急，慢慢来，来得及。",
    "绕口令": "四是四，十是十，十四是十四，四十是四十。红鲤鱼与绿鲤鱼与驴。",
}
MOODS = {"平静": "像平时说话，不快不慢", "高兴": "语速稍快，句尾上扬", "低落": "慢一点，音量小一点",
         "惊讶": "句尾抬高，重音落在关键词", "严肃": "平稳、清楚，不用拖音", "温柔": "轻一点、慢一点"}


def cmd_script(a):
    moods = list(MOODS) if a.all else [m for m in (a.mood or "平静").split(",") if m]
    lines = [f"# 声音克隆录音稿：{a.name or '样本'}", "",
             f"目标：{secs(a.minutes * 60)} 以上干净人声；安静房间，离麦一拳，不要喷麦。", "",
             "> 每段读完停半秒再读下一段；读错了整句重来，不要在一句中间剪。", ""]
    for title, text in PHON.items():
        lines += [f"## {title}", "", text, ""]
    for m in moods:
        if m not in MOODS:
            raise hk.UserError(f"情绪写：{'、'.join(MOODS)}")
        lines += [f"## 情绪：{m}（{MOODS[m]}）", "", "用这个情绪读下面三句：", "",
                  "「今天的天气真好，我们出去走走吧。」", "「你不用担心，这件事我来处理。」",
                  "「真的吗？那太好了！」", ""]
    lines += ["## 录音要求", "", "- 安静房间，关空调、风扇、窗户；手机静音放远", "- 离麦克风一拳，别对着吹气，不要戴耳机线摩擦衣服",
              "- 16 位、单声道、24000 Hz 或 44100 Hz 的 wav", "- 至少 3 分钟，句子之间停顿 0.5 秒",
              "- 用别人的声音克隆要本人书面同意；不做冒充他人的声音", ""]
    out = out_file(a.out, f"录音稿_{safe(a.name or '样本')}.md")
    out.write_text("\n".join(lines), encoding="utf-8")
    print("\n".join(lines))
    print(f"\n已存：{out}\n录完跑：vc.py check 录音.wav")
    return 0


# ---------- 裁静音、统一音量 ----------

def write_wav(out, x, rate):
    import array
    a = array.array("h", [int(max(-1, min(1, v)) * 32767) for v in x])
    if sys.byteorder == "big":
        a.byteswap()
    with wave.open(str(out), "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(rate)
        w.writeframes(a.tobytes())


def cmd_trim(a):
    f = hk.need_file(a.audio, ".wav", ".WAV")
    d = read_wav(f)
    x = samples(d)
    rate = d["rate"]
    # 首尾静音
    fr = max(1, int(rate * 0.02))
    e = []
    for i in range(0, len(x), fr):
        seg = x[i:i + fr]
        e.append(math.sqrt(sum(v * v for v in seg) / max(1, len(seg))))
    thr = max(0.004, sorted(e)[max(0, int(len(e) * 0.1))] * 1.5)
    head = next((i for i, v in enumerate(e) if v > thr), 0)
    tail = next((i for i in range(len(e) - 1, -1, -1) if e[i] > thr), len(e) - 1)
    x = x[head * fr:(tail + 1) * fr]
    if not x:
        raise hk.UserError("整段都很安静，没找到人声；确认录的是不是空的")
    # 统一到 -20 dBFS 左右
    rms = math.sqrt(sum(v * v for v in x) / len(x))
    if rms > 0:
        gain = min(4.0, 10 ** (-20 / 20) / rms)
        x = [max(-1, min(1, v * gain)) for v in x]
    if a.rate and a.rate != rate:
        x = resample(x, rate, a.rate)
        rate = a.rate
    out = out_file(a.out, f"{f.stem}_干净.wav")
    write_wav(out, x, rate)
    print(f"已存：{out}（{secs(len(x) / rate)}，{rate} Hz，裁掉首尾 {secs(head * fr / d['rate'])} / "
          f"{secs((len(e) - tail - 1) * fr / d['rate'])}）")
    print("再跑一次 check 看评分有没有上去。")
    return 0


def resample(x, sr, tr):
    """线性插值降／升采样。只用于把 44.1k 降到 24k 这种准备用途。"""
    n = max(1, round(len(x) * tr / sr))
    out = []
    for i in range(n):
        p = i * sr / tr
        i0 = int(p)
        i1 = min(len(x) - 1, i0 + 1)
        out.append(x[i0] * (1 - (p - i0)) + x[i1] * (p - i0))
    return out


def cmd_sample(a):
    """合成一段 6 秒的示例 wav（不是人声，只演示 check 和 trim 怎么用）"""
    rate = 24000
    x = []
    for i in range(rate * 6):
        t = i / rate
        # 前 1 秒静音、中间一段「说话」似的低频加泛音、最后 1 秒静音
        if 1.0 < t < 5.0:
            v = 0.18 * math.sin(2 * math.pi * 180 * t) + 0.08 * math.sin(2 * math.pi * 360 * t)
            v *= 0.6 + 0.4 * math.sin(2 * math.pi * 4 * t)   # 像音节起伏
        else:
            v = 0.0
        x.append(v)
    out = out_file(a.out, "示例_录音.wav")
    write_wav(out, x, rate)
    print(f"已存：{out}（6 秒，前后各 1 秒静音；不是人声，只用来试命令）")
    print(f"跑 check 看评分：vc.py check {out}")
    print(f"跑 trim 看裁静音：vc.py trim {out}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    print("这个技能在本机运行，不联网、不上传录音、不用 Key。")
    print("只认 wav（16 位）；mp3、m4a 先用剪辑软件或播放器导出。")
    print("克隆和合成声音要调模型：hopkit-voiceover（收费，先报价）。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="vc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("script", help="出录音稿")
    c.add_argument("--name", help="样本名，比如 我自己")
    c.add_argument("--minutes", type=float, default=3, help="想要多长，默认 3 分钟")
    c.add_argument("--mood", help="情绪：平静、高兴、低落、惊讶、严肃、温柔，逗号分隔")
    c.add_argument("--all", action="store_true", help="把所有情绪都写上")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查录音质量")
    c.add_argument("audio", nargs="?")
    c.add_argument("--dir", help="检查一个文件夹里的 wav")
    c = s.add_parser("trim", help="裁首尾静音、统一音量")
    c.add_argument("audio")
    c.add_argument("--rate", type=int, help="重采样到多少 Hz，比如 24000")
    c.add_argument("--out")
    c = s.add_parser("sample", help="合成一段示例 wav（不是人声）")
    c.add_argument("--out")
    return hk.run(p, {"script": cmd_script, "check": cmd_check, "trim": cmd_trim,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
