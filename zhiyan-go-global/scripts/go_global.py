#!/usr/bin/env python3
"""zhiyan-go-global：把本人的中文视频做成英文版——转写、翻译、配英文（本人克隆音色或系统音色）、
盖掉原来的中文字幕、烧英文字幕、控制成片体积。

子命令：
  doctor                 检查运行环境、密钥、模型、IP 档案里的克隆音色（不扣费）
  scan       视频        找画面里中文字幕的位置，写 出海设置.txt 和截图（本机，不扣费）
  transcribe 视频        中文转写（约 ¥0.005/分钟）；视频旁边有 video-subs 出的 .srt 就直接用，不扣费
  translate  视频        翻成英文，按原句时长控制长短，写 英文字幕.md（约 ¥0.01/分钟）
  voices [--sample]      英文候选音色和「我的声音」；--sample 试听（收费，几分钱）
  dub        视频        配英文：不加 --confirm 只报价；改过的句子才重配
  shorten    视频        配音后太长的句子让模型改短（几分钱），再 dub 只重配这几句
  render     视频        对齐时间、压低原声、盖中文字幕、烧英文字幕、控制体积，出「视频名-英文版.mp4」（本机，不扣费）
  status     视频        做到哪一步、花了多少
  snap       成片        抽几帧截图检查

「视频」都可以写原视频，也可以写它旁边的「视频名_出海」文件夹。
"""
from __future__ import annotations

import argparse
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import wave
from contextlib import contextmanager
from pathlib import Path
from types import SimpleNamespace

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import sv_tts as st  # noqa: E402
import video_subs as vs  # noqa: E402
import zy_media as zm  # noqa: E402
import zy_spend as sp  # noqa: E402
from zy_tmp import work_tmp  # noqa: E402

SKILL = "zhiyan-go-global"
TRANSLATE_MODEL = os.environ.get("ZHIYAN_TRANSLATE_MODEL", "gpt-5.6-terra")
YUAN_IN, YUAN_OUT = 3e-6, 18e-6        # 翻译模型每 token 约多少元（实测 3 句 ¥0.0066），只用来报价和记账
SETTINGS = "出海设置.txt"
SUBS = "英文字幕.md"
SOURCE = ".source.json"
TTS_DIR = "tts"
VOICE_WAV = "英文配音.wav"
CHECK_DIR = "画面检查"
SAMPLE_DIR = "英文试听"
STEP_TR, STEP_SHORT, STEP_TTS, STEP_SAMPLE = "翻译", "改短", "英文配音", "试听"
EN_CPS = 15.0                 # 英文配音每秒约念多少字符（含空格），翻译时估时长用
SPEED_MIN, SPEED_MAX, SPEED_END = 0.95, 1.3, 1.45   # 全片统一变速的范围；片尾放不下时局部最多加到 1.45
UNIT_MAX = 34                 # 中文字幕合成一句英文时，一句最多这么多字
GROUP_GAP = 0.15              # 中文字幕之间空不到这么多秒的，算同一口气
LABEL_DEFAULT = "AI voice · AI translation"
NONE_WORDS = {"无", "不要", "没有", "none", "no", "0"}


class UserError(Exception):
    pass


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", line_buffering=True)
        except (AttributeError, ValueError):
            pass


def need_key() -> str:
    key = sp.resolve_key()
    if not key:
        raise UserError("没找到 Hopkit 密钥：先让 Codex、Claude Code 或 OpenCode 接入 Hopkit，或设置环境变量 ZHIYAN_API_KEY")
    return key


def show_balance(info: dict | None) -> None:
    if info:
        where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
        print(f"  {where}约 {sp.money(info['balance'])}")


def yuan(x: float) -> str:
    return sp.money(x) if x >= 0.01 else "不到 ¥0.01"


def report_spent(key: str, info: dict | None, led: sp.Ledger, expect: bool) -> None:
    used = sp.spent(sp.BASE_URL, key, info, expect=expect)
    if used is not None:
        print(f"这次实际扣费 {sp.money(used)}（按平台记账，同时间用同一密钥的其他对话也算在内）。")
    ok, to = led.total()
    print(f"累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "") + f"，明细在 {led.path}。")


@contextmanager
def single_run(folder: Path):
    """同一个文件夹同时只跑一个收费命令，免得重复配音、重复扣费。进程退出自动释放。"""
    folder.mkdir(parents=True, exist_ok=True)
    f = open(folder / ".go_global.lock", "a+b")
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
        raise UserError("上一个命令还在运行（同一个视频）。等它结束、看完它的输出再决定要不要再跑；这次没有调用、没有扣费。") from None
    try:
        yield
    finally:
        f.close()


# ---------------------------------------------------------------- 视频和文件夹

def locate(arg: str) -> tuple[Path, Path]:
    """视频或「视频名_出海」文件夹 → (视频, 文件夹)。文件夹和视频按指纹绑定，换了视频不会串。"""
    p = Path(arg).expanduser().resolve()
    if p.is_dir():
        src = p / SOURCE
        if not src.exists():
            raise UserError(f"「{p.name}」不是出海文件夹（里面没有 {SOURCE}）。请给出原视频文件")
        d = json.loads(src.read_text(encoding="utf-8"))
        video = Path(d["video"])
        if not video.exists():
            raise UserError(f"原视频「{video}」找不到了（移动或改名过？）。请用视频文件运行，文件夹会跟着更新")
        return video, p
    video = vs._media(arg)
    folder = video.parent / f"{video.stem}_出海"
    fp = vs.fingerprint(video)
    src = folder / SOURCE
    if src.exists():
        d = json.loads(src.read_text(encoding="utf-8"))
        if d.get("fingerprint") != fp:
            raise UserError(f"「{folder.name}」里做的是另一个版本的视频（文件内容不同）。"
                            "要重新做，先把这个文件夹改名或删掉")
        if d.get("video") != str(video):
            d["video"] = str(video)
            src.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding="utf-8")
    else:
        folder.mkdir(exist_ok=True)
        src.write_text(json.dumps({"video": str(video), "fingerprint": fp}, ensure_ascii=False, indent=2), encoding="utf-8")
    return video, folder


# ---------------------------------------------------------------- 出海设置.txt

SETTINGS_HEAD = """# 出海设置：改完重新 render（不花钱）；音色改了要重新 dub。# 后面是说明
"""
KEYS = {"中文字幕": "band", "原声音量": "orig", "背景音乐": "bgm", "背景音乐音量": "bgm_vol", "音色": "voice",
        "体积上限": "limit", "英文字号": "size", "画面标注": "label", "译法": "terms"}


def write_settings(folder: Path, band, w: int, h: int, size: int) -> Path:
    band_s = f"{band[0]} {band[1]}" if band else "无"
    text = SETTINGS_HEAD + f"""中文字幕 = {band_s}    # 原视频里中文字幕那一条：从上往下第几像素开始、多高（画面 {w}×{h}）；写「无」不遮
原声音量 = 10    # 原视频的声音留多少（%）：0 = 完全去掉；10 = 隐约听到原来的背景和说话
背景音乐 = 无    # 本人有权使用的音乐文件路径，垫在英文配音下面；写「无」不加
背景音乐音量 = 25    # %
音色 =     # 「我的声音」（IP 档案里的克隆音色），或 voices 列出的「模型:音色」
体积上限 = 40    # 成片最大多少 MB
英文字号 = {size}    # 像素
画面标注 = {LABEL_DEFAULT}    # 开头 4 秒左上角的小字，说明是 AI 配音和翻译；写「无」不加
# 固定译法：一行一个，翻译时照用，如
# 译法 = 王老师 => Prof. Wang
"""
    p = folder / SETTINGS
    p.write_text(text, encoding="utf-8")
    return p


def read_settings(folder: Path, w: int = 0, h: int = 0) -> dict:
    s = {"band": None, "orig": 10.0, "bgm": None, "bgm_vol": 25.0, "voice": "", "limit": 40.0, "size": None,
         "label": LABEL_DEFAULT, "terms": []}
    p = folder / SETTINGS
    if not p.exists():
        return s
    for n, ln in enumerate(vs.read_text_any(p).splitlines(), 1):
        if ln.lstrip().startswith("#"):
            continue
        m = re.match(r"^\s*([^=#]+?)\s*[=＝](?![>＞])\s*(.*)$", ln)
        if not m:
            continue
        k, v = KEYS.get(m[1].strip()), re.sub(r"(^|\s+)#.*$", "", m[2]).strip()
        if not k:
            continue
        try:
            if k == "terms":
                pair = re.split(r"\s*[=＝][>＞]\s*", v, maxsplit=1)
                if len(pair) == 2 and pair[0] and pair[1]:
                    s["terms"].append((pair[0], pair[1]))
            elif k == "band":
                if v.lower() in NONE_WORDS or not v:
                    s["band"] = None
                else:
                    y, bh = (int(float(x)) for x in re.split(r"[\s,，]+", v)[:2])
                    if h and not (0 <= y < h and 4 <= bh <= h - y):
                        raise ValueError
                    s["band"] = (y, bh)
            elif k in ("orig", "bgm_vol", "limit"):
                s[k] = float(v.rstrip("%％MBmb "))
            elif k == "size":
                s[k] = int(float(v)) if v else None
            elif k == "bgm":
                s[k] = None if not v or v.lower() in NONE_WORDS else v
            elif k == "label":
                s[k] = "" if v.lower() in NONE_WORDS else (v or LABEL_DEFAULT)
            else:
                s[k] = v
        except ValueError:
            raise UserError(f"{SETTINGS} 第 {n} 行「{ln.strip()}」看不懂，请按说明改") from None
    return s


# ---------------------------------------------------------------- 英文字幕.md

SUBS_HELP = """<!--
一句一段。改「EN:」后面的英文就行，「中：」和时间不要改。
- 字幕和念法不一样时写「字幕 => 念法」，如 EN: It's 0.3 mol/L. => It's zero point three molar.
- 某句不要配音、不出英文字幕：EN: 后面留空。
改完运行 dub（只重配改过的句子），再 render。
-->"""


def write_subs(path: Path, title: str, units: list[dict]) -> None:
    out = [f"# 英文字幕：{title}", "", SUBS_HELP, ""]
    for k, u in enumerate(units, 1):
        out += [f"## {k} · {vs.tfmt(u['start'])}–{vs.tfmt(u['end'])}", f"中：{u['zh']}", f"EN: {u.get('en', '')}", ""]
    path.write_text("\n".join(out), encoding="utf-8")


def read_subs(path: Path) -> list[dict]:
    if not path.exists():
        raise UserError(f"还没有 {SUBS}，先运行 translate")
    units, cur = [], None
    for ln in zm.strip_comments(vs.read_text_any(path)).splitlines():
        m = re.match(r"^##\s*(\d+)\s*[·.]\s*([\d:.]+)\s*[–\-~]\s*([\d:.]+)", ln)
        if m:
            cur = {"n": int(m[1]), "start": vs.parse_ts(m[2]), "end": vs.parse_ts(m[3]), "zh": "", "en": ""}
            units.append(cur)
        elif cur and re.match(r"^\s*中\s*[：:]", ln):
            cur["zh"] = re.sub(r"^\s*中\s*[：:]\s*", "", ln).strip()
        elif cur and re.match(r"^\s*EN\s*[：:]", ln, re.I):
            cur["en"] = re.sub(r"^\s*EN\s*[：:]\s*", "", ln, flags=re.I).strip()
    if not units:
        raise UserError(f"{SUBS} 里没有读出句子（每句要以「## 序号 · 开始–结束」开头）")
    for u in units:
        show, _, say = re.sub(r"[=＝][>＞]", "=>", u["en"]).partition("=>")
        u["show"] = re.sub(r"\s+", " ", show).strip()
        u["say"] = re.sub(r"\s+", " ", say).strip() or u["show"]
    return units


def pending(units: list[dict]) -> list[dict]:
    return [u for u in units if "【待" in u["en"]]


SAY_RISK = re.compile(r"(?:\d+(?:\.\d+)?\s*)?[A-Za-zμµ]+/[A-Za-z]+|[±~×≈≤≥°μµ^‰→]|\d(?:\.\d+)?[eE][-+]?\d+|"
                      r"(?<![\d.])\d+(?:\.\d+)?\s*(?:mg|mL|ml|μL|uL|μm|um|nm|mm|cm|kg|mM|μM|uM|nM|kDa|Hz|kHz|MHz|ppm|rpm|wt%|vol%)\b")


def say_risks(units: list[dict], only: set[str] | None = None) -> list[str]:
    """字幕和念法一样、又带单位或符号的句子：配音可能照字母念。"""
    out = []
    for k, u in enumerate(units, 1):
        if u["say"] != u["show"] or (only is not None and u["say"] not in only):
            continue
        hits = list(dict.fromkeys(m.group(0) for m in SAY_RISK.finditer(u["say"])
                                  if not re.fullmatch(r"[a-z]{3,}/[a-z]{3,}|and/or|he/she|his/her|him/her|yes/no|on/off", m.group(0), re.I)))
        if hits:
            out.append(f"第 {k} 句「{'」「'.join(hits)}」")
    return out


def print_say_risks(risks: list[str]) -> None:
    if risks:
        print("  ⚠ 这几句有单位或符号，配音可能念不对：" + "；".join(risks[:10])
              + f"。请问本人想怎么念；要按口语念的，在 {SUBS} 里写成「字幕 => 念法」"
              "（如 0.3 mol/L => zero point three moles per liter），字幕不变、只改念法。")


# ---------------------------------------------------------------- IP 档案和音色

def try_workspace(given: str | None) -> Path | None:
    if given:
        return zm.find_workspace(given)
    try:
        return zm.find_workspace()
    except zm.UserError:
        return None


def my_voice(ws: Path | None) -> str | None:
    p = zm.profile_dir(ws) / "voice.md" if ws else None
    return st.my_voice_id(zm.strip_comments(p.read_text(encoding="utf-8"))) if p and p.exists() else None


def resolve_voice(spec: str, ws: Path | None) -> tuple[str, str, str]:
    """→ (模型, 音色, 写进设置和账本的代号)。克隆音色编号是凭证，代号里不带编号。"""
    spec = spec.strip()
    if st.is_mine(spec):
        vid = my_voice(ws)
        if not vid:
            raise UserError("IP档案/voice.md 里没有克隆音色。想用本人的声音，先用 zhiyan-voiceover 的 consent、clone 创建（¥1，只能克隆本人）；"
                            "也可以先 voices 选一个系统音色")
        return st.CLONE_TTS, vid, st.clone_tag(vid)
    if st.VOICE_ID.fullmatch(spec):
        raise UserError(f"不要直接写克隆音色编号，写 --voice {st.MY_VOICE}（从 IP档案/voice.md 读）")
    try:
        m, v = st.resolve(spec)
    except ValueError as e:
        raise UserError(str(e)) from None
    return m, v, f"{m}:{v}"


def pick_voice(folder: Path, ws: Path | None, given: str | None) -> tuple[str, str, str, str]:
    spec = given or read_settings(folder)["voice"]
    if not spec and my_voice(ws):
        spec = st.MY_VOICE
    if not spec:
        raise UserError("还没选音色。先 voices 列出候选（voices --sample 试听），本人选定后 dub 加 --voice 模型:音色；"
                        "用本人克隆的声音写 --voice 我的声音")
    return (*resolve_voice(spec, ws), st.MY_VOICE if st.is_mine(spec) else spec)


def set_voice(folder: Path, spec: str) -> None:
    p = folder / SETTINGS
    text = vs.read_text_any(p) if p.exists() else SETTINGS_HEAD + "音色 = \n"
    if re.search(r"^音色\s*[=＝]", text, re.M):
        text = re.sub(r"^音色\s*[=＝].*$", lambda _: f"音色 = {spec}    # 「我的声音」（IP 档案里的克隆音色），或 voices 列出的「模型:音色」",
                      text, count=1, flags=re.M)
    else:
        text = text.rstrip() + f"\n音色 = {spec}\n"
    p.write_text(text, encoding="utf-8")


def cmd_voices(a) -> int:
    ws = try_workspace(a.workspace)
    vid = my_voice(ws)
    if not a.sample:
        print("英文候选音色（先试听再选；每分钟价格按约 900 个英文字符算）：")
        for i, (m, v) in enumerate(st.SHORTLIST_EN, 1):
            print(f"  {i}. {st.describe(m, v)}  —— --voice {m}:{v}  每分钟约 ¥{st.per_minute(m, 'en'):.2f}")
        if vid:
            print(f"  ★ {st.describe(st.CLONE_TTS, vid)} —— --voice {st.MY_VOICE}  每分钟约 ¥{st.per_minute(st.CLONE_TTS, 'en'):.2f}")
        else:
            print("  ★ 我的声音：还没有。用 zhiyan-voiceover 的 consent、clone 创建（¥1/个，只能克隆本人，录音里要念授权声明）")
        print(f"试听：voices --sample [--voice 模型:音色 ...]，不写 --voice 就试听上面 {len(st.SHORTLIST_EN)} 个"
              + (f"，合计约 {yuan(sum(st.cost(m, len(st.SAMPLE_TEXT_EN)) for m, _ in st.SHORTLIST_EN))}。" if st.SHORTLIST_EN else "。"))
        return 0
    picks = [resolve_voice(v, ws)[:2] for v in a.voice] if a.voice else list(st.SHORTLIST_EN)
    text = (a.text or st.SAMPLE_TEXT_EN).strip()
    folder = (zm.profile_dir(ws) if ws else Path.cwd()) / SAMPLE_DIR
    folder.mkdir(parents=True, exist_ok=True)
    led = sp.Ledger(folder, SKILL)
    todo = []
    for m, v in picks:
        tag = st.clone_tag(v) if m == st.CLONE_TTS else f"{m}:{v}"
        fp = sp.fingerprint(tag, text)
        name = st.MY_VOICE if m == st.CLONE_TTS else f"{zm.safe_name(st.VOICE_MODELS[m][0], 12)}-{v}"
        f = folder / f"{name}-{fp[:6]}.wav"
        if f.exists():
            print(f"  已有：{f}（{st.describe(m, v)}）")
        else:
            todo.append((m, v, f, fp))
    if not todo:
        print("要试听的都已经有了，没有调用、没有扣费。")
        return 0
    hi = sum(st.cost(m, len(text)) for m, *_ in todo)
    print(f"试听句子：{text}（{len(text)} 个字符）")
    print(f"报价：{len(todo)} 个音色，合计约 {yuan(hi)}（以实际扣费为准）")
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    ff, made = vs.ffmpeg_exe(), 0
    for m, v, f, fp in todo:
        c = st.cost(m, len(text))
        try:
            sec = st.to_wav(ff, st.synth(m, v, text, key), f)
        except sp.SpendError as e:
            led.add(STEP_SAMPLE, m, 1, c, e.status, "", fp, f"{st.mask(v)}：{e}")
            print(f"  ✗ {st.describe(m, v)}：{e}")
            continue
        led.add(STEP_SAMPLE, m, 1, c, sp.OK, f.name, fp, st.mask(v))
        made += 1
        print(f"  ✓ {f}（{sec:.1f} 秒，{st.describe(m, v)}）")
    report_spent(key, info, led, made > 0)
    print("请本人逐个打开听，选一个告诉你；之后 dub 用 --voice。")
    return 0


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for mod, pkg in (("imageio_ffmpeg", "imageio-ffmpeg"), ("requests", "requests")):
        try:
            __import__(mod)
            print(f"  ✓ {pkg} {version(pkg)}")
        except (ImportError, PackageNotFoundError):
            print(f"  ✗ {pkg} 没有安装。请用技能自带的方式运行（zhiyan_env.mjs run），会自动安装")
            return 2
    filters = vs.run_ff(["-filters"], text=True, encoding="utf-8", errors="replace").stdout
    if not re.search(r"^\s*\S+\s+ass\s", filters, re.M):
        print("  ✗ 内置的音视频工具不支持烧录字幕（缺 libass）")
        return 2
    print("  ✓ 音视频工具可用（自带，不用另装 ffmpeg），支持烧录字幕")
    key = sp.resolve_key()
    if not key:
        print("  ✗ 没找到 Hopkit 密钥：先让 Codex、Claude Code 或 OpenCode 接入 Hopkit，或设置环境变量 ZHIYAN_API_KEY")
        return 2
    print(f"  ✓ 找到 Hopkit 密钥（来自 {sp.KEY_FROM or '配置'}）")
    ok = True
    try:
        r = vs.session().get(f"{sp.BASE_URL}/models", timeout=20, headers={"Authorization": f"Bearer {key}"})
        if r.status_code == 401:
            print("  ✗ 密钥无效（401）。请检查 Codex / Claude Code / OpenCode 接入的是不是 Hopkit 的密钥")
            return 2
        if r.status_code == 200:
            ids = {m.get("id") for m in (r.json().get("data") or [])}
            for m, use, must in ((vs.MODEL, "转写", True), (TRANSLATE_MODEL, "翻译", True),
                                 (st.CHEAP, "英文配音（系统音色）", False), (st.CLONE_TTS, "英文配音（我的声音）", False)):
                if m in ids:
                    print(f"  ✓ 可以用 {m}（{use}）")
                else:
                    ok = ok and not must
                    print(f"  {'✗' if must else '⚠'} 密钥用不了 {m}（{use}）。请联系 Hopkit 客服开通")
        else:
            print(f"  ⚠ 查模型时服务返回 HTTP {r.status_code}，用的时候再看")
    except Exception as e:  # noqa: BLE001
        print(f"  ⚠ 连不上 Hopkit（{type(e).__name__}），请检查网络")
    show_balance(sp.account(sp.BASE_URL, key))
    ws = try_workspace(a.workspace)
    vid = my_voice(ws)
    print(f"  ✓ 克隆音色：{st.describe(st.CLONE_TTS, vid)}" if vid else
          "  · 还没有克隆音色：可以用系统英文音色；想用本人的声音，用 zhiyan-voiceover 的 consent、clone")
    print("检查不扣费。结论：" + ("可以开始。" if ok else "暂不可用，见上面的 ✗。"))
    return 0 if ok else 2


# ---------------------------------------------------------------- scan：找中文字幕那一条

SCAN_W = 360
TEXT_LOW = 0.40               # 只在画面下面 60% 找
BAND_MIN, BAND_MAX = 0.015, 0.20


def row_scores(frame: bytes, w: int, h: int) -> list[float]:
    """每一行有多少「亮字的边」：亮度跳变大、且旁边是很亮的像素。字幕是亮字加深色描边，人脸和衣服很少这样。"""
    out = []
    for y in range(h):
        row, n = frame[y * w:(y + 1) * w], 0
        for x in range(1, w):
            p, q = row[x - 1], row[x]
            if abs(p - q) > 70 and max(p, q) > 170:
                n += 1
        out.append(n / w)
    return out


def find_band(video: Path, dur: float, w: int, h: int) -> tuple[tuple[int, int] | None, float]:
    """抽几帧，看下半屏哪一条一直有字。→ ((上边, 高度) 原画面像素, 出现比例)，没找到是 None。"""
    sw, sh = SCAN_W, max(4, round(SCAN_W * h / w))
    spans = vs.speech_spans(video, dur) or [(0.0, dur)]
    total = sum(y - x for x, y in spans)
    times, walked, k, n = [], 0.0, 0, 12
    for x, y in spans:
        while k < n and (k + 0.5) / n * total <= walked + (y - x):
            times.append(x + (k + 0.5) / n * total - walked)
            k += 1
        walked += y - x
    frames = [f for f in (vs.gray_frame(video, t, sw, sh, scale=True) for t in times) if f]
    if not frames:
        return None, 0.0
    top = int(sh * TEXT_LOW)
    per = [row_scores(f, sw, sh) for f in frames]
    best = None
    for fr in per:
        rows = [y for y in range(top, sh) if fr[y] > 0.06]
        runs, cur = [], []
        for y in rows:
            if cur and y - cur[-1] > max(2, sh // 120):
                runs.append(cur)
                cur = []
            cur.append(y)
        if cur:
            runs.append(cur)
        for r in runs:
            a, b = r[0], r[-1] + 1
            if not BAND_MIN * sh <= b - a <= BAND_MAX * sh:
                continue
            if best is None:
                best = []
            for c in best:
                if a < c["b"] and b > c["a"]:      # 和之前的帧重叠，算同一条
                    c["a"], c["b"], c["n"] = min(a, c["a"]), max(b, c["b"]), c["n"] + 1
                    break
            else:
                best.append({"a": a, "b": b, "n": 1})
    if not best:
        return None, 0.0
    c = max(best, key=lambda x: (x["n"], x["b"]))
    ratio = c["n"] / len(frames)
    if ratio < 0.4 or (c["b"] - c["a"]) > BAND_MAX * sh * 1.2:
        return None, ratio
    k = h / sh
    pad = max(6, round((c["b"] - c["a"]) * k * 0.25))
    y0 = max(0, round(c["a"] * k) - pad)
    y1 = min(h, round(c["b"] * k) + pad)
    y0 -= y0 % 2
    y1 -= (y1 - y0) % 2
    return (y0, y1 - y0), ratio


def default_size(w: int, h: int) -> int:
    return round(min(0.03 * h, 0.054 * w)) if h > w else round(0.05 * h)


def cmd_scan(a) -> int:
    video, folder = locate(a.video)
    info = vs.probe(video)
    w, h, dur = info["w"], info["h"], info["dur"]
    if not w:
        raise UserError(f"「{video.name}」没有画面")
    print(f"「{video.name}」：{w}×{h}（{'竖屏' if h > w else '横屏'}），{vs.hms(dur)}。找画面里的中文字幕……")
    band, ratio = find_band(video, dur, w, h)
    dst = folder / SETTINGS
    if dst.exists() and not a.force:
        print(f"{SETTINGS} 已有，没动（要重新生成加 --force）。")
        band = read_settings(folder, w, h)["band"]
    else:
        write_settings(folder, band, w, h, default_size(w, h))
        print(f"已写入：{dst}")
        if band:
            print(f"中文字幕：从上往下 {band[0]} 像素，高 {band[1]} 像素（抽的画面里 {ratio:.0%} 有字）")
        else:
            print("中文字幕：没找到。视频里确实没有烧进去的字幕，就不用遮；有的话看截图，把位置写进设置的「中文字幕」")
    chk = folder / CHECK_DIR
    if chk.exists():
        shutil.rmtree(chk, ignore_errors=True)
    chk.mkdir()
    box = f"drawbox=x=0:y={band[0]}:w=iw:h={band[1]}:color=red@0.9:t=4," if band else ""
    for frac in (0.2, 0.5, 0.8):
        t = dur * frac
        vs.save_png(video, t, f"{box}scale=540:-2", chk / f"{vs.tfmt(t).replace(':', '分', 1)}.png")
    print(f"截图：{chk}" + ("（红框是要遮的位置）" if band else ""))
    print("请用看图工具看截图：红框要把中文字幕整个框住、不要压到脸；不对就改设置里的「中文字幕」。")
    print("下一步：transcribe 转写，translate 翻译。")
    return 0


# ---------------------------------------------------------------- transcribe

def zh_srt(video: Path, folder: Path) -> Path:
    return folder / "中文字幕.srt"


def find_srt(video: Path) -> Path | None:
    for p in (video.with_suffix(".srt"), video.parent / f"{video.stem}_字幕" / vs.SRT_NAME):
        if p.exists():
            return p
    return None


def cmd_transcribe(a) -> int:
    video, folder = locate(a.video)
    dst = zh_srt(video, folder)
    given = Path(a.srt).expanduser().resolve() if a.srt else None
    if given and not given.exists():
        raise UserError(f"找不到字幕文件「{a.srt}」")
    src = given or find_srt(video)
    if src:
        cues = vs.read_srt(src)
        shutil.copyfile(src, dst)
        print(f"用现成的中文字幕 {src}（{len(cues)} 条），没有转写，也没有扣费。")
        print(f"请确认它和这个视频的时间是对齐的。已复制成 {dst.name}。下一步：translate。")
        return 0
    out = str(video.parent / f"{video.stem}_字幕")
    print("没有现成的中文字幕，开始转写（和 zhiyan-video-subs 同一个结果文件夹，断了能续）。")
    rc = vs.cmd_transcribe(SimpleNamespace(video=str(video), out=out, start=None, end=None, terms=a.terms, confirm=a.confirm,
                                           next_hint=""))
    p = Path(out) / vs.SRT_NAME
    if rc == 0 and p.exists():
        shutil.copyfile(p, dst)
        print(f"已复制成 {dst}。校对中文（{vs.FIXES_NAME} 改完 video-subs build）后再运行一次 transcribe。下一步：translate。")
    return rc


# ---------------------------------------------------------------- translate

EN_SYSTEM = ("You are dubbing the speaker's own Chinese short video into English for overseas platforms "
             "(YouTube Shorts, TikTok, Instagram Reels). Translate each Chinese cue into natural, casual spoken "
             "American English, as if the speaker is talking straight to the camera. Translate the meaning only: "
             "never add facts, numbers, claims, hashtags, links or calls to action that are not in the Chinese. "
             "Keep numbers and units exactly as in the source. Each cue is spoken aloud as its own subtitle and must "
             "fit its time slot: `seconds` is the time available, `max_chars` is a hard limit on length; "
             "condense when needed, but keep each cue a complete, sayable phrase.\n")


def units_from_srt(cues: list[list]) -> list[dict]:
    """中文字幕 → 翻译单位：挨着的短条（中间空不到 0.15 秒、没到句末）合成一句，英文语序常常要前后调。"""
    units = []
    for s, e, lines in cues:
        t = vs.norm("".join(lines) if all(re.search(r"[一-鿿]$", x) for x in lines[:-1]) else " ".join(lines),
                    keep_spaces=True)
        if not t:
            continue
        u = units[-1] if units else None
        if (u and s - u["end"] < GROUP_GAP and not re.search(r"[。？！?!]$", u["zh"])
                and vs.nchars(u["zh"] + t) <= UNIT_MAX):
            u["zh"] += ("" if re.search(r"[，、；：]$", u["zh"]) else " ") + t
            u["end"] = e
        else:
            units.append({"start": s, "end": e, "zh": t})
    return units


def budgets(units: list[dict], dur: float) -> list[float]:
    out = []
    for i, u in enumerate(units):
        nxt = units[i + 1]["start"] if i + 1 < len(units) else dur
        out.append(max(0.6, nxt - u["start"]))
    return out


def max_chars(sec: float) -> int:
    return max(12, int(sec * EN_CPS * 1.1))


def llm(prompt: str, key: str) -> tuple[list[dict], float, str]:
    """→ (JSON 数组, 估算花费, 状态)。失败抛 sp.SpendError。"""
    d = sp._post("/chat/completions", {"model": TRANSLATE_MODEL, "temperature": 0.3,
                                       "messages": [{"role": "user", "content": prompt}]}, key, 240)
    u = d.get("usage") or {}
    cost = (u.get("prompt_tokens") or 0) * YUAN_IN + (u.get("completion_tokens") or 0) * YUAN_OUT
    c = ((d.get("choices") or [{}])[0].get("message") or {}).get("content") or ""
    m = re.search(r"\[.*\]", c, re.S)
    try:
        arr = json.loads(m[0]) if m else None
    except ValueError:
        arr = None
    if not isinstance(arr, list):
        raise sp.SpendError(f"翻译模型没有按格式返回：{c[:120]}", sp.FAILED)
    return [x for x in arr if isinstance(x, dict) and "i" in x], cost, sp.OK


def term_note(terms: list[tuple[str, str]]) -> str:
    return ("Always translate these exactly as given: " + "; ".join(f"{a} = {b}" for a, b in terms) + "\n") if terms else ""


def ask_batches(rows: list[dict], intro: str, key: str, led: sp.Ledger, step: str, fp: str) -> tuple[dict, float]:
    """分批（每批 40 条）翻，→ ({序号: 英文}, 花费)。某批失败就跳过，那几句写【待翻译】。"""
    got, spent = {}, 0.0
    for k in range(0, len(rows), 40):
        part = rows[k:k + 40]
        prompt = (intro + "Return ONLY a JSON array like [{\"i\":0,\"en\":\"...\"}], one entry per cue, same order.\n\n"
                  + json.dumps(part, ensure_ascii=False))
        try:
            arr, cost, status = llm(prompt, key)
        except sp.SpendError as e:
            led.add(step, TRANSLATE_MODEL, 1, None, e.status, "", fp, f"第 {part[0]['i'] + 1}–{part[-1]['i'] + 1} 句：{e}")
            print(f"  ✗ 第 {part[0]['i'] + 1}–{part[-1]['i'] + 1} 句没翻成（{e.status}）：{e}")
            continue
        spent += cost
        led.add(step, TRANSLATE_MODEL, 1, cost, status, SUBS, fp, f"第 {part[0]['i'] + 1}–{part[-1]['i'] + 1} 句")
        for x in arr:
            try:
                i = int(x["i"])
            except (TypeError, ValueError):
                continue
            en = re.sub(r"\s+", " ", str(x.get("en") or "")).strip()
            if en and any(r["i"] == i for r in part):
                got[i] = en.replace("=>", "→")
        print(f"  翻好 {min(k + 40, len(rows))}/{len(rows)}")
    return got, spent


def nickname_note() -> str:
    ws = try_workspace(None)
    p = zm.profile_dir(ws) / "profile.md" if ws else None
    if p and p.exists():
        m = re.search(r"^\s*[-*]\s*称呼\s*[：:]\s*(.+)$", zm.strip_comments(p.read_text(encoding="utf-8")), re.M)
        if m and "待填写" not in m[1] and m[1].strip()[0] not in "（(【":
            return f"The speaker calls themselves 「{m[1].strip()}」 in Chinese; keep that name consistent (romanize it if no English name is given).\n"
    return ""


def cmd_translate(a) -> int:
    video, folder = locate(a.video)
    info = vs.probe(video)
    srt = zh_srt(video, folder)
    if not srt.exists():
        raise UserError("还没有中文字幕，先运行 transcribe（有 video-subs 做好的 .srt 会直接用，不扣费）")
    units = units_from_srt(vs.read_srt(srt))
    path = folder / SUBS
    if path.exists() and not a.force:
        old = read_subs(path)
        todo = [k for k, u in enumerate(old) if not u["en"] or "【待" in u["en"]]
        if not todo or len(old) != len(units):
            print(f"{SUBS} 已有（{len(old)} 句），以它为准，没有重新翻译、没有扣费。"
                  + ("" if len(old) == len(units) else f"中文字幕现在合成 {len(units)} 句，和它对不上；要按新的中文重翻，加 --force（旧的会备份）。"))
            print_say_risks(say_risks(old))
            return 0
        units = [{"start": u["start"], "end": u["end"], "zh": u["zh"], "en": u["en"]} for u in old]
        print(f"{SUBS} 里还有 {len(todo)} 句没翻，只翻这几句。")
    else:
        if path.exists():
            bak = zm.unique(path.with_name(path.stem + ".bak.md"))
            shutil.copyfile(path, bak)
            print(f"旧的 {SUBS} 备份成 {bak.name}")
        todo = list(range(len(units)))
    bud = budgets(units, info["dur"])
    zh_chars = sum(vs.nchars(units[k]["zh"]) for k in todo)
    hi = max(0.01, zh_chars * 0.0002)
    print(f"翻译 {len(todo)} 句（{zh_chars} 个中文字，{TRANSLATE_MODEL}），预计约 {yuan(hi / 2)}，最多 {yuan(hi)}。")
    key = need_key()
    info_b = sp.account(sp.BASE_URL, key)
    if not sp.check(hi, a.confirm, info_b):
        return 0
    s = read_settings(folder)
    intro = EN_SYSTEM + term_note(s["terms"]) + nickname_note()
    rows = [{"i": k, "zh": units[k]["zh"], "seconds": round(bud[k], 1), "max_chars": max_chars(bud[k])} for k in todo]
    led = sp.Ledger(folder, SKILL)
    with single_run(folder):
        got, _ = ask_batches(rows, intro, key, led, STEP_TR, sp.fingerprint(*[u["zh"] for u in units]))
    for k in todo:
        units[k]["en"] = got.get(k) or "【待翻译】"
    write_subs(path, video.stem, units)
    report_spent(key, info_b, led, bool(got))
    miss = [k + 1 for k in todo if k not in got]
    long_ = [(k + 1, len(units[k]["en"]) / EN_CPS, bud[k]) for k in todo if k in got and len(units[k]["en"]) > max_chars(bud[k]) * 1.15]
    print(f"已写入：{path}（{len(units)} 句）")
    if miss:
        print(f"  ✗ 第 {'、'.join(map(str, miss))} 句没翻成，原命令再跑一次只翻这几句。")
    if long_:
        print("  ⚠ 这几句可能念不完（估的）：" + "；".join(f"第 {n} 句约 {x:.1f} 秒 / 只有 {y:.1f} 秒" for n, x, y in long_[:8])
              + "。配音后 render 会报准确的，太快再 shorten。")
    print_say_risks(say_risks(read_subs(path)))
    print("请把英文字幕给本人过一遍（尤其人名、术语、数字）；要改直接改 EN: 那一行。下一步：voices 选音色，dub 配音。")
    return 0 if not miss else 1


# ---------------------------------------------------------------- shorten：配音后太长的句子改短

def tts_file(folder: Path, tag: str, say: str) -> Path:
    return folder / TTS_DIR / f"{sp.fingerprint(tag, say)}.wav"


def cmd_shorten(a) -> int:
    video, folder = locate(a.video)
    info = vs.probe(video)
    ws = try_workspace(a.workspace)
    units = read_subs(folder / SUBS)
    _, _, tag, _ = pick_voice(folder, ws, None)
    bud = budgets(units, info["dur"])
    want = {int(x) for x in re.split(r"[,，、\s]+", a.only.strip()) if x.isdigit()} if a.only else None
    rows = []
    for k, u in enumerate(units):
        f = tts_file(folder, tag, u["say"])
        if not u["say"] or not f.exists() or (want and k + 1 not in want):
            continue
        took = st.wav_seconds(f)
        if want or took > bud[k] * a.over:
            rows.append({"i": k, "zh": u["zh"], "seconds": round(bud[k], 1), "max_chars": max_chars(bud[k] * 0.9),
                         "your_previous_translation": u["say"], "your_previous_took_seconds": round(took, 1)})
    if not rows:
        print(f"没有配音后超过时长 {a.over:g} 倍的句子，不用改短（没有调用、没有扣费）。要指定哪几句用 --only 3,7。")
        return 0
    print("要改短：" + "；".join(f"第 {r['i'] + 1} 句 {r['your_previous_took_seconds']:g} 秒 / {r['seconds']:g} 秒" for r in rows))
    key = need_key()
    info_b = sp.account(sp.BASE_URL, key)
    led = sp.Ledger(folder, SKILL)
    intro = (EN_SYSTEM + term_note(read_settings(folder)["terms"])
             + "These cues ran OVER their time slot when spoken. Make each one NOTICEABLY SHORTER while keeping the "
               "meaning: cut filler, tighten phrasing, use shorter words.\n")
    with single_run(folder):
        got, _ = ask_batches(rows, intro, key, led, STEP_SHORT, sp.fingerprint(*[r["zh"] for r in rows]))
    text = vs.read_text_any(folder / SUBS)
    for k, en in got.items():
        n = k + 1
        text = re.sub(rf"(^##\s*{n}\s*[·.][^\n]*\n(?:(?!##)[^\n]*\n)*?\s*EN\s*[：:]\s*)[^\n]*",
                      lambda m: m[1] + en, text, count=1, flags=re.M | re.I)
        print(f"  第 {n} 句：{units[k]['say']}\n        → {en}")
    (folder / SUBS).write_text(text, encoding="utf-8")
    report_spent(key, info_b, led, bool(got))
    print(f"已改进 {SUBS}。请本人看一眼意思对不对；再 dub（只重配这几句），再 render。")
    return 0


# ---------------------------------------------------------------- dub

def cmd_dub(a) -> int:
    from concurrent.futures import ThreadPoolExecutor
    video, folder = locate(a.video)
    ws = try_workspace(a.workspace)
    units = read_subs(folder / SUBS)
    if pending(units):
        raise UserError(f"{SUBS} 里还有 {len(pending(units))} 句【待翻译】，先 translate 或手动写好（没有调用、没有扣费）")
    model, voice, tag, spec = pick_voice(folder, ws, a.voice)
    say = list(dict.fromkeys(u["say"] for u in units if u["say"]))
    if not say:
        raise UserError(f"{SUBS} 里没有要念的英文")
    long_ = [s for s in say if len(s) > st.max_chars(model)]
    if long_:
        raise UserError(f"有一句太长（{len(long_[0])} 个字符），这个音色一次最多 {st.max_chars(model)}：{long_[0][:40]}…")
    todo = [s for s in say if not tts_file(folder, tag, s).exists()]
    chars = sum(len(s) for s in todo)
    print(f"音色：{st.describe(model, voice)}")
    print(f"英文字幕 {len(say)} 句；已配好 {len(say) - len(todo)} 句，要配 {len(todo)} 句")
    if not todo:
        print("配音都有了，没有调用、没有扣费。下一步：render。")
        set_voice(folder, spec)
        return 0
    led = sp.Ledger(folder, SKILL)
    for s in todo:
        last = led.last(sp.fingerprint(tag, s))
        if last and last["状态"] == sp.TIMEOUT and not a.retry:
            print(f"✗ 「{s[:30]}」上次超时（{last['时间']}），可能已经扣费，不会自动重来。")
            print("请本人到 Hopkit 控制台「使用日志」看看；确认要重配，原命令加 --retry。")
            return 3
    hi = st.cost(model, chars)
    print(f"报价：{chars} 个字符 × ¥{st.unit(model):.5f} = {yuan(hi)}（以实际扣费为准）")
    print_say_risks(say_risks(units, set(todo)))
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有配音，也没有扣费。请把音色和报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    if not sp.check(hi, True, info):
        return 0
    set_voice(folder, spec)
    (folder / TTS_DIR).mkdir(exist_ok=True)
    ff = vs.ffmpeg_exe()

    def one(s):
        try:
            return s, st.to_wav(ff, st.synth(model, voice, s, key), tts_file(folder, tag, s)), None
        except sp.SpendError as e:
            return s, 0.0, e

    made = fails = timeouts = 0
    with single_run(folder), ThreadPoolExecutor(max_workers=2 if model == st.CLONE_TTS else 4) as ex:
        for s, sec, err in ex.map(one, todo):
            c, fp = st.cost(model, len(s)), sp.fingerprint(tag, s)
            if err:
                led.add(STEP_TTS, model, 1, c, err.status, "", fp, f"{tag}：{s[:30]}｜{err}")
                print(f"  ✗ 「{s[:24]}」{err.status}：{err}")
                fails += 1
                timeouts += err.status == sp.TIMEOUT
                continue
            led.add(STEP_TTS, model, 1, c, sp.OK, f"{TTS_DIR}/{tts_file(folder, tag, s).name}", fp, f"{tag}：{s[:30]}")
            made += 1
            print(f"  ✓ {sec:4.1f} 秒  {s[:40]}")
    report_spent(key, info, led, made > 0)
    if fails:
        print(f"有 {fails} 句没配好。" + ("超时的可能已经扣费，请本人看使用日志后决定是否 --retry。" if timeouts
                                      else "原命令再跑一次只补没配好的。"))
        return 1
    print("下一步：render 合成（本机，不花钱），它会报哪几句念得太快。")
    return 0


# ---------------------------------------------------------------- render

def read_pcm(p: Path) -> bytes:
    with wave.open(str(p), "rb") as w:
        if w.getframerate() != st.RATE or w.getnchannels() != 1 or w.getsampwidth() != 2:
            raise UserError(f"配音文件 {p.name} 格式不对，删掉它再 dub")
        return w.readframes(w.getnframes())


def tempo(ff: str, src: Path, f: float, dst: Path) -> bytes:
    if abs(f - 1) < 0.01:
        return read_pcm(src)
    af = ",".join(f"atempo={x:.4f}" for x in ([f] if f <= 2 else [2, f / 2]))
    r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-y", "-i", str(src), "-af", af,
                        "-ac", "1", "-ar", str(st.RATE), "-c:a", "pcm_s16le", str(dst)], capture_output=True)
    if r.returncode != 0:
        raise UserError(f"调语速失败：{r.stderr.decode('utf-8', 'replace')[:200]}")
    return read_pcm(dst)


def fit(units: list[dict], durs: list[float], dur: float) -> tuple[float, list[dict]]:
    """全片统一一个语速（英文总长 / 中文说话的总时长），每句从原句开始的地方念；前一句拖过来就顺延，
    顺延超过 0.8 秒的那一句单独再快一点，片尾放不下的也是。→ (统一语速, [{start, end, speed}])。"""
    idx = [k for k, d in enumerate(durs) if d > 0]
    if not idx:
        raise UserError("没有可用的配音")
    bud = budgets(units, dur)
    need = sum(durs[k] for k in idx)
    room = sum(min(bud[k], units[k]["end"] - units[k]["start"] + 0.6) for k in idx)
    f = max(SPEED_MIN, min(SPEED_MAX, need / max(room, 0.1)))
    out, cursor = [None] * len(units), 0.0
    for n, k in enumerate(idx):
        pos = max(cursor, units[k]["start"])
        nxt = units[idx[n + 1]]["start"] if n + 1 < len(idx) else dur - 0.1
        limit = nxt + (0.8 if n + 1 < len(idx) else 0)
        local = f
        if pos + durs[k] / f > limit:
            local = min(SPEED_END, max(f, durs[k] / max(limit - pos, 0.05)))
        end = pos + durs[k] / local
        if end > dur - 0.05:
            local = min(SPEED_END * 1.2, durs[k] / max(dur - 0.05 - pos, 0.05))
            end = min(dur - 0.05, pos + durs[k] / local)
        out[k] = {"start": pos, "end": end, "speed": local}
        cursor = end + 0.08
    return f, out


def en_pieces(text: str, n: int) -> list[str]:
    """一句英文太长时拆成几条单行字幕：条数最少、长短尽量平均，优先断在标点后面，每条不超过 n 个字符。"""
    words = text.split()
    if len(text) <= n or len(words) < 2:
        return [text]
    m = len(words)
    best: list[tuple | None] = [None] * (m + 1)
    best[0] = (0, 0.0, 0)
    for j in range(1, m + 1):
        for i in range(j - 1, -1, -1):
            ln = len(" ".join(words[i:j]))
            if ln > n and j - i > 1:
                break
            if best[i] is None:
                continue
            soft = 0 if j == m or re.search(r"[,.;:?!—]$", words[j - 1]) else n * n * 0.15
            cost = (best[i][0] + 1, best[i][1] + (n - ln) ** 2 + soft, i)
            if best[j] is None or cost[:2] < best[j][:2]:
                best[j] = cost
    out, j = [], m
    while j:
        i = best[j][2]
        out.append(" ".join(words[i:j]))
        j = i
    return out[::-1]


def line_chars(w: int, size: int) -> int:
    return max(16, int(w * 0.9 / (size * 0.47)))


def cover_band(band, size: int, h: int):
    """英文字比原来的中文字高时，遮挡条以原位置为中心加高，免得英文压出暗条。"""
    if not band:
        return None
    y, bh = band
    need = round(size * 1.45)
    if bh >= need:
        return band
    y = max(0, min(h - need, y - (need - bh) // 2))
    y -= y % 2
    return y, need + need % 2


def en_font() -> tuple[str, list[Path]]:
    sysname = platform.system()
    if sysname == "Windows":
        fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        files = [fonts / f for f in ("arial.ttf", "arialbd.ttf") if (fonts / f).exists()]
        return "Arial", files
    return ("Arial", []) if sysname == "Darwin" else ("DejaVu Sans", [])


def ass_escape(t: str) -> str:
    return t.replace("\\", "/").replace("{", "(").replace("}", ")")


def make_ass(cues: list[tuple[float, float, str]], w: int, h: int, size: int, band, label: str, font: str) -> str:
    if band:
        y, bh = band
        margin_v = max(10, round(h - y - bh + max(0, bh - size * 1.25) / 2))
    else:
        margin_v = round(h * (0.22 if h > w else 0.06))
    lsize = max(14, round(size * 0.42))
    head = f"""[Script Info]
ScriptType: v4.00+
PlayResX: {w}
PlayResY: {h}
WrapStyle: 0
ScaledBorderAndShadow: yes

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: EN,{font},{size},&H00FFFFFF,&H00FFFFFF,&H00000000,&H64000000,1,0,0,0,100,100,0,0,1,{size * 0.045:.1f},{size * 0.02:.1f},2,{round(w * 0.06)},{round(w * 0.06)},{margin_v},1
Style: Label,{font},{lsize},&H40FFFFFF,&H40FFFFFF,&H80000000,&H00000000,0,0,0,0,100,100,0,0,1,{lsize * 0.08:.1f},0,7,{round(w * 0.04)},{round(w * 0.04)},{round(h * 0.03)},1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
"""
    rows = [f"Dialogue: 0,{vs.ass_ts(s)},{vs.ass_ts(e)},EN,,0,0,0,,{ass_escape(t)}" for s, e, t in cues]
    if label:
        rows.append(f"Dialogue: 1,{vs.ass_ts(0)},{vs.ass_ts(4)},Label,,0,0,0,,{ass_escape(label)}")
    return head + "\n".join(rows) + "\n"


def cover_vf(band) -> str:
    if not band:
        return "[0:v]null[vb];"
    y, bh = band
    r = max(1, min(15, bh // 4 - 1))      # 色度平面只有一半高，半径不能超过它的一半
    return (f"[0:v]split[base][fb];[fb]crop=iw:{bh}:0:{y},boxblur={r}:2[bl];[base][bl]overlay=0:{y},"
            f"drawbox=x=0:y={y}:w=iw:h={bh}:color=black@0.55:t=fill[vb];")


def encode(video: Path, voice: Path, bgm: Path | None, s: dict, tmp: Path, outp: Path, dur: float,
           band, has_fonts: bool, vbr: int, exact: bool) -> None:
    ff = vs.ffmpeg_exe()
    g = cover_vf(band) + "[vb]ass=subs.ass" + (":fontsdir=fonts" if has_fonts else "") + "[v];"
    g += "[1:a]aresample=48000,aformat=channel_layouts=stereo[en];"
    mix, n = "[en]", 1
    if s["orig"] > 0:
        g += f"[0:a]aresample=48000,aformat=channel_layouts=stereo,volume={s['orig'] / 100:.3f}[or];"
        mix, n = mix + "[or]", n + 1
    inputs = ["-i", str(video), "-i", str(voice)]
    if bgm:
        inputs = ["-i", str(video), "-i", str(voice), "-stream_loop", "-1", "-i", str(bgm)]
        g += (f"[2:a]aresample=48000,aformat=channel_layouts=stereo,atrim=0:{dur:.3f},"
              f"afade=t=out:st={max(0, dur - 1.5):.3f}:d=1.5,volume={s['bgm_vol'] / 100:.3f}[bg];")
        mix, n = mix + "[bg]", n + 1
    norm = "loudnorm=I=-16:TP=-1.5:LRA=11,aresample=48000[a]"      # 短视频平台常用的响度，TTS 原本偏小声
    g += f"{mix}amix=inputs={n}:duration=first:normalize=0,{norm}" if n > 1 else f"[en]{norm}"
    rate = ["-b:v", f"{vbr}k", "-maxrate", f"{round(vbr * 1.2)}k", "-bufsize", f"{vbr * 2}k"] if exact else \
        ["-crf", "20", "-maxrate", f"{vbr}k", "-bufsize", f"{vbr * 2}k"]
    cmd = [ff, "-hide_banner", "-loglevel", "error", "-stats", "-y", *inputs, "-filter_complex", g,
           "-map", "[v]", "-map", "[a]", "-t", f"{dur:.3f}", "-c:v", "libx264", "-preset", "faster", *rate,
           "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", "128k", "-movflags", "+faststart", str(outp)]
    r = subprocess.run(cmd, cwd=tmp)
    if r.returncode != 0 or not outp.exists() or not outp.stat().st_size:
        outp.unlink(missing_ok=True)
        raise UserError("合成失败，见上面 ffmpeg 的报错。磁盘空间不够、视频正在被别的软件占用都会这样")


def cmd_render(a) -> int:
    video, folder = locate(a.video)
    info = vs.probe(video)
    w, h, dur = info["w"], info["h"], info["dur"]
    if not w:
        raise UserError(f"「{video.name}」没有画面")
    ws = try_workspace(a.workspace)
    s = read_settings(folder, w, h)
    units = read_subs(folder / SUBS)
    if pending(units):
        raise UserError(f"{SUBS} 里还有 {len(pending(units))} 句【待翻译】，先写好")
    model, voice, tag, _ = pick_voice(folder, ws, None)
    miss = [k + 1 for k, u in enumerate(units) if u["say"] and not tts_file(folder, tag, u["say"]).exists()]
    if miss:
        raise UserError(f"第 {'、'.join(map(str, miss[:10]))} 句还没配音（{st.describe(model, voice)}），先 dub")
    bgm = None
    if s["bgm"]:
        bgm = Path(s["bgm"]).expanduser()
        bgm = bgm if bgm.is_absolute() else folder / bgm
        if not bgm.exists():
            raise UserError(f"找不到背景音乐「{s['bgm']}」，改 {SETTINGS} 的「背景音乐」（写「无」不加）")
    ff = vs.ffmpeg_exe()
    durs = [st.wav_seconds(tts_file(folder, tag, u["say"])) if u["say"] else 0.0 for u in units]
    f, slots = fit(units, durs, dur)
    size = a.size or s["size"] or default_size(w, h)
    font, font_files = en_font()
    band = cover_band(s["band"], size, h)
    cues = []
    for u, sl in zip(units, slots):
        if not sl or not u["show"]:
            continue
        ps = en_pieces(u["show"], line_chars(w, size))
        tot, pos = sum(len(p) for p in ps), sl["start"]
        for p in ps:
            d = (sl["end"] - sl["start"]) * len(p) / tot
            cues.append((pos, pos + d, p))
            pos += d
    outp = Path(a.output).expanduser().resolve() if a.output else video.with_name(f"{video.stem}-英文版.mp4")
    limit = s["limit"]
    vbr = max(300, int(limit * 8 * 1024 / max(dur, 1)) - 128 - 16)
    fast = [(k + 1, sl["speed"]) for k, sl in enumerate(slots) if sl and sl["speed"] > SPEED_MAX + 0.02]
    late = [(k + 1, sl["start"] - units[k]["start"]) for k, sl in enumerate(slots) if sl and sl["start"] - units[k]["start"] > 1.5]
    print(f"合成英文版：{video.name} → {outp.name}（{vs.hms(dur)}，{w}×{h}）")
    print(f"  配音 {st.describe(model, voice)}，全片统一语速 ×{f:.2f}（英文 {sum(durs):.1f} 秒 / 中文说话约 "
          f"{sum(u['end'] - u['start'] for u in units):.1f} 秒）")
    print("  " + "，".join(x for x in [
        f"盖住中文字幕 {band[0]}+{band[1]} 像素" if band else "不遮中文字幕",
        f"原声留 {s['orig']:g}%" if s["orig"] > 0 else "去掉原声",
        f"背景音乐 {bgm.name} {s['bgm_vol']:g}%" if bgm else "",
        f"英文字幕 {font} {size}px，{len(cues)} 条",
        f"开头标注「{s['label']}」" if s["label"] else "不加画面标注",
        f"体积上限 {limit:g} MB"] if x))
    if fast:
        print("  ⚠ 这几句念得比较快：" + "，".join(f"第 {n} 句 ×{x:.2f}" for n, x in fast)
              + "。听一下，太快的 shorten --only " + ",".join(str(n) for n, _ in fast) + " 改短再 dub")
    if late:
        print("  · 这几句比原视频晚开始：" + "，".join(f"第 {n} 句晚 {x:.1f} 秒" for n, x in late[:6])
              + "（前面的句子长，顺延过来）；画面对不上的话 shorten 改短前面那句")
    with work_tmp("zy-gg-") as tmp:
        tmp = Path(tmp)
        buf = bytearray(b"\0\0" * int(dur * st.RATE))
        for k, (u, sl) in enumerate(zip(units, slots)):
            if not sl:
                continue
            pcm = tempo(ff, tts_file(folder, tag, u["say"]), sl["speed"], tmp / f"t{k}.wav")
            at = int(sl["start"] * st.RATE) * 2
            pcm = pcm[:max(0, len(buf) - at)]
            buf[at:at + len(pcm)] = pcm
        voice_wav = folder / VOICE_WAV
        with wave.open(str(voice_wav), "wb") as wf:
            wf.setnchannels(1)
            wf.setsampwidth(2)
            wf.setframerate(st.RATE)
            wf.writeframes(bytes(buf))
        (tmp / "subs.ass").write_text(make_ass(cues, w, h, size, band, s["label"], font), encoding="utf-8")
        if font_files:
            (tmp / "fonts").mkdir()
            for x in font_files:
                shutil.copy(x, tmp / "fonts" / x.name)
        print("  视频要重新编码，一分钟的竖屏视频一般几十秒，请耐心等。")
        encode(video, voice_wav, bgm, s, tmp, outp, dur, band, bool(font_files), vbr, False)
        mb = outp.stat().st_size / 1024 / 1024
        if mb > limit:
            if (300 + 144) * dur / 8 / 1024 > limit:
                print(f"  ⚠ 成片 {mb:.0f} MB 超过 {limit:g} MB，但这么长的视频画质不能再低了，保留这个文件。可以截短，或把体积上限改大")
            else:
                print(f"  成片 {mb:.0f} MB 超过 {limit:g} MB，按 {vbr} kbps 再压一遍……")
                encode(video, voice_wav, bgm, s, tmp, outp, dur, band, bool(font_files), round(vbr * 0.93), True)
    srt = outp.with_suffix(".srt")
    with open(srt, "w", encoding="utf-8") as fo:
        for i, (x, y, t) in enumerate(cues, 1):
            fo.write(f"{i}\n{vs.srt_ts(x)} --> {vs.srt_ts(y)}\n{t}\n\n")
    mb = outp.stat().st_size / 1024 / 1024
    print(f"已生成：{outp}（{mb:.1f} MB）")
    print(f"        {srt}（英文字幕，平台能上传字幕的可以另传）")
    print(f"        {folder / VOICE_WAV}（只有英文配音，剪辑软件用）")
    print(f"检查画面：snap \"{outp}\"，看中文字幕盖住没有、英文字幕位置；再完整听一遍。")
    print("发布时：按平台要求标注 AI 生成内容（YouTube「Altered or synthetic content」、TikTok「AI-generated」）；"
          "配音是 AI 合成的，用本人克隆的声音也要标。程序不替本人发布。")
    return 0


# ---------------------------------------------------------------- status / snap

def cmd_status(a) -> int:
    video, folder = locate(a.video)
    ws = try_workspace(a.workspace)
    print(f"视频：{video}\n文件夹：{folder}")
    s = read_settings(folder)
    print("  1. scan：" + (f"{SETTINGS}，" + (f"遮 {s['band'][0]}+{s['band'][1]} 像素" if s["band"] else "不遮中文字幕")
                           if (folder / SETTINGS).exists() else "还没有（scan）"))
    zh = zh_srt(video, folder)
    print("  2. 中文字幕：" + (f"{len(vs.read_srt(zh))} 条" if zh.exists() else "还没有（transcribe）"))
    sub = folder / SUBS
    units = read_subs(sub) if sub.exists() else []
    print("  3. 英文字幕：" + (f"{len(units)} 句" + (f"，{len(pending(units))} 句待翻译" if pending(units) else "")
                           if units else "还没有（translate）"))
    if units:
        try:
            model, voice, tag, _ = pick_voice(folder, ws, None)
            left = [u for u in units if u["say"] and not tts_file(folder, tag, u["say"]).exists()]
            print(f"  4. 配音：{st.describe(model, voice)}，" + (f"还有 {len(left)} 句没配" if left else "都配好了"))
        except UserError as e:
            print(f"  4. 配音：{e}")
    outs = sorted(video.parent.glob(f"{video.stem}-英文版*.mp4"), key=lambda p: p.stat().st_mtime)
    if outs:
        newest = max((p.stat().st_mtime for p in (sub, folder / SETTINGS) if p.exists()), default=0)
        print(f"  5. 成片：{outs[-1]}" + ("" if outs[-1].stat().st_mtime >= newest else "；英文字幕或设置改过，要重新 render"))
    else:
        print("  5. 成片：还没有（render）")
    ok, to = sp.Ledger(folder, SKILL).total()
    print(f"  花费：记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "")
          + "（转写的费用记在 video-subs 的输出里）")
    return 0


def cmd_snap(a) -> int:
    return vs.cmd_snap(SimpleNamespace(video=a.video, times=a.times, out=a.out))


# ---------------------------------------------------------------- 入口

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="go_global.py", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--workspace", help="自媒体工作区（放 IP档案 的文件夹，默认自动找）")
    sub = p.add_subparsers(dest="command", required=True)

    def cmd(name, help_, video=True):
        c = sub.add_parser(name, help=help_, parents=[common])
        if video:
            c.add_argument("video", help="原视频，或旁边的「视频名_出海」文件夹")
        return c

    cmd("doctor", "检查环境、密钥、模型和克隆音色", video=False)
    c = cmd("scan", "找中文字幕位置，写出海设置和截图")
    c.add_argument("--force", action="store_true", help="重新生成出海设置（会覆盖改过的）")
    c = cmd("transcribe", "中文转写；有现成 .srt 直接用")
    c.add_argument("--srt", help="用这个中文字幕文件，不转写")
    c.add_argument("--terms", help="人名、术语，逗号隔开，帮助转写认对词")
    c.add_argument("--confirm", action="store_true", help="费用超过 ¥10 或余额不够时，本人同意后加上")
    c = cmd("translate", "翻成英文，写 英文字幕.md")
    c.add_argument("--force", action="store_true", help="按现在的中文字幕整篇重翻（旧的备份）")
    c.add_argument("--confirm", action="store_true")
    c = cmd("voices", "英文候选音色；--sample 试听", video=False)
    c.add_argument("--sample", action="store_true")
    c.add_argument("--voice", action="append", help="模型:音色，或「我的声音」；可写多个")
    c.add_argument("--text", help="试听句子")
    c.add_argument("--confirm", action="store_true")
    c = cmd("dub", "配英文：先报价，--confirm 才配")
    c.add_argument("--voice", help="模型:音色，或「我的声音」；配过一次会记进出海设置")
    c.add_argument("--confirm", action="store_true")
    c.add_argument("--retry", action="store_true", help="上次超时的句子确认要重配")
    c = cmd("shorten", "配音后太长的句子改短")
    c.add_argument("--only", help="只改这几句，如 3,7")
    c.add_argument("--over", type=float, default=1.3, help="念的时间超过可用时间多少倍算太长，默认 1.3")
    c = cmd("render", "合成英文版成片（本机）")
    c.add_argument("--output", help="输出文件，默认「视频名-英文版.mp4」")
    c.add_argument("--size", type=int, help="英文字号（像素）")
    c = cmd("status", "做到哪一步")
    c = sub.add_parser("snap", help="从成片里抽帧截图")
    c.add_argument("video")
    c.add_argument("times", nargs="*")
    c.add_argument("--out")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "scan": cmd_scan, "transcribe": cmd_transcribe, "translate": cmd_translate,
          "voices": cmd_voices, "dub": cmd_dub, "shorten": cmd_shorten, "render": cmd_render,
          "status": cmd_status, "snap": cmd_snap}[a.command]
    try:
        return fn(a)
    except (UserError, vs.UserError, zm.UserError) as e:
        print(f"出错了：{e}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("已中断。配好的句子都留着，原命令再跑一次只补没做完的，不重复扣费。", file=sys.stderr)
        return 130
    except PermissionError as e:
        print(f"出错了：没法读写「{e.filename}」。文件可能正在被别的软件打开，关掉后再试。", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
