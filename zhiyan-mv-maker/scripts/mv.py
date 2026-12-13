"""MV 制作：歌 + 图片 + 歌词字幕 → 音乐视频（本机 ffmpeg，不联网、不要 Key）；
歌词对时初稿按字数算（免费），要准一点可以让模型听一遍对时（auto，几分钱）；
没有图可以按每段歌词出画面（pics，按张扣费）。收费的都先报价，加 --yes 才提交。"""
from __future__ import annotations

import argparse
import base64
import concurrent.futures as cf
import difflib
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
import uuid
from pathlib import Path

import hk_route as hk

KINDS = (".txt", ".md", ".docx")
PICS = (".jpg", ".jpeg", ".png", ".webp")
SONGS = (".mp3", ".wav", ".m4a", ".flac", ".aac", ".ogg")
BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
UA = "zhiyan-skill/1.0"
FPS, XF, ZOOM = 30, 0.6, 0.06
CANVAS = {"9:16": (1080, 1920), "16:9": (1920, 1080), "1:1": (1080, 1080)}
SUB = {"9:16": (66, 300), "16:9": (58, 70), "1:1": (54, 90)}
PACE = 0.36                       # 一个字大约唱多久（秒），只用来估
ASR_MODEL, ASR_PER_MIN, CHUNK, STEP = "qwen3.8-omni-flash", 0.005, 3.0, 1.0
PIC_MODEL, PIC_UNIT = "seedream-5.0", 0.25
PIC_SIZE = {"9:16": "1440x2560", "16:9": "2560x1440", "1:1": "2048x2048"}
ASK = ("这是一首中文歌里的一小段，约 3 秒。逐字写出这段里人声唱到的歌词，简体中文，不加标点、不加任何说明。"
       "只有伴奏、听不到人唱，就什么都不输出。")
REFUSE = [
    (re.compile(r"周杰伦|林俊杰|陈奕迅|邓紫棋|王菲|邓丽君|张学友|刘德华|薛之谦|毛不易|华晨宇|李荣浩|五月天|杨幂|赵丽颖|迪丽热巴|肖战|王一博|"
                r"易烊千玺|taylor\s*swift|jay\s*chou|bts|blackpink", re.I),
     "画面里不画真实的明星、名人，也不点名模仿。写人物的样子、穿着、场景就行"),
    (re.compile(r"(像|长得像|模仿|照着).{0,12}(明星|歌手|演员|网红|主播)"), "不照着真人的长相画。写人物的样子、穿着、场景就行"),
    (re.compile(r"官方MV|原版MV|(MV|画面|镜头).{0,6}(截图|截取|搬运)"), "不用别人 MV 的画面。用自己的照片，或者让模型按歌词出画面"),
]


# ---------------------------------------------------------------- 读歌词、读歌

def tag_of(ln):
    m = re.match(r"^\s*[\[【［]([^\]】］]{1,30})[\]】］]\s*$", ln)
    return m[1].strip() if m and not re.match(r"\d+:\d", m[1]) else None


def sections(text):
    out = []
    for ln in text.splitlines():
        t = tag_of(ln)
        if t is not None:
            out.append((t, []))
        elif ln.strip():
            if not out:
                out.append(("开头", []))
            out[-1][1].append(ln.strip())
    return [(t, x) for t, x in out if x]


def han(s):
    return re.findall(r"[一-鿿]", s)


def units(s):
    return len(han(s)) or len(re.findall(r"[A-Za-z]+", s)) or 1


def lyric_lines(f):
    secs = sections(hk.read_text(f))
    if not secs:
        raise hk.UserError("没读到歌词")
    return secs


def stamp(t):
    c = round(max(t, 0) * 100)
    return f"{c // 6000:02d}:{c // 100 % 60:02d}.{c % 100:02d}"


def secs_of(s):
    m = re.fullmatch(r"(?:(\d+):)?(\d+(?:\.\d+)?)", str(s).strip())
    if not m:
        raise hk.UserError(f"时间写成 14 或 0:14 这样：{s}")
    return int(m[1] or 0) * 60 + float(m[2])


def read_lrc(f):
    """[(秒, 歌词)]，空歌词表示上一句到这里结束"""
    out = []
    for ln in f.read_text(encoding="utf-8-sig").splitlines():
        ts = re.findall(r"\[(\d+):(\d+(?:\.\d+)?)\]", ln)
        text = re.sub(r"\[[^\]]*\]", "", ln).strip()
        out += [(int(m) * 60 + float(s), text) for m, s in ts]
    out.sort(key=lambda x: x[0])
    if not any(t for _, t in out):
        raise hk.UserError(f"{f.name} 里没有带时间的歌词。先用 time 或 auto 做一份 .lrc")
    return out


def write_lrc(f, rows, title):
    o = hk.new_path(f.with_name(f.stem + ".lrc"))
    o.write_text((f"[ti:{title}]\n" if title else "") + "\n".join(f"[{stamp(t)}]{x}" for t, x in rows) + "\n", encoding="utf-8")
    return o


def ffmpeg():
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"内置的音视频工具没有准备好（{e}），请运行 doctor")


def song_seconds(p):
    r = subprocess.run([ffmpeg(), "-hide_banner", "-i", str(p)], capture_output=True, text=True, encoding="utf-8", errors="replace")
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", r.stderr)
    if not m or not re.search(r"Audio:", r.stderr):
        raise hk.UserError(f"读不出 {p.name} 的声音，文件可能坏了")
    return int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3])


class Tmp:
    """临时目录用普通 mkdir 建：Windows 上 tempfile 建的目录在沙箱里可能进不去"""
    def __enter__(self):
        base = Path(tempfile.gettempdir())
        while True:
            self.d = base / f"zy-mv-{uuid.uuid4().hex[:10]}"
            try:
                self.d.mkdir()
                return self.d
            except FileExistsError:
                continue

    def __exit__(self, *_):
        shutil.rmtree(self.d, ignore_errors=True)


# ---------------------------------------------------------------- 对时

def cmd_time(a):
    f = hk.need_file(a.lyrics, *KINDS)
    song = hk.need_file(a.song, *SONGS)
    secs = lyric_lines(f)
    total = song_seconds(song)
    start = secs_of(a.start)
    end = secs_of(a.end) if a.end else total - 3
    if not 0 <= start < end <= total + 0.5:
        raise hk.UserError(f"歌长 {total:.0f} 秒，--start 和 --end 要在这里面，而且开始比结束早")
    w = [(units(x) + 1, i > 0 and j == 0) for i, (_, xs) in enumerate(secs) for j, x in enumerate(xs)]
    gap = 4  # 换段时多留的空，按字数算
    span = sum(k for k, _ in w) + gap * sum(1 for _, g in w if g)
    rows, t = [], start
    for (k, g), x in zip(w, (x for _, xs in secs for x in xs)):
        if g:
            t += (end - start) * gap / span
        rows.append((t, x))
        t += (end - start) * k / span
    o = write_lrc(f, rows, a.title)
    print(f"写好了：{o}（{len(rows)} 句，{stamp(start)} 开始唱，{stamp(end)} 唱完，歌长 {stamp(total)}）")
    print("这是按字数平均分的初稿，没有听歌：间奏、拖长音的地方会差几秒。请本人边听边改 .lrc 里的时间，"
          "或者用 auto 让模型听一遍对时（几分钱）。")


def asr(key, clip):
    body = {"model": ASR_MODEL, "temperature": 0, "enable_thinking": False, "messages": [{"role": "user", "content": [
        {"type": "input_audio", "input_audio": {"data": "data:audio/mp3;base64," + base64.b64encode(clip).decode(), "format": "mp3"}},
        {"type": "text", "text": ASK}]}]}
    req = urllib.request.Request(BASE_URL + "/chat/completions", data=json.dumps(body).encode(),
                                 headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json", "User-Agent": UA})
    last = None
    for wait in (0, 3, 10):
        time.sleep(wait)
        try:
            with urllib.request.urlopen(req, timeout=90) as r:
                d = json.load(r)
            c = ((d.get("choices") or [{}])[0].get("message") or {}).get("content") or ""
            if isinstance(c, list):
                c = "".join(x.get("text", "") for x in c if isinstance(x, dict))
            return c.strip()
        except urllib.error.HTTPError as e:
            if e.code in (401, 402, 403):
                raise hk.UserError({401: "Key 无效或已删除，请本人重新复制后用 set-key 保存"}.get(
                    e.code, "余额不够或这把 Key 没有权限，请本人到 https://hopkit.ai 看余额"))
            last = f"接口返回 {e.code}"
        except (OSError, ValueError) as e:
            last = e
    raise hk.UserError(f"听写连续 3 次没成功：{last}。稍后再试")


def align(lines, heard):
    """lines: 歌词每句；heard: [(开始, 结束, 听到的字)]，小段互相重叠 → 每句开始的秒数（对不上的按字数插）。
    一个字被相邻几段都听到，就在这几段重叠的那一截里；取那一截靠前四分之一处当它的时间。"""
    L, own = [], []
    for i, x in enumerate(lines):
        for c in han(x):
            L.append(c)
            own.append(i)
    if not L:
        return None
    cand, lo = {}, 0
    for s, e, txt in heard:
        cs = han(txt)
        if not cs:
            continue
        bl = [b for b in difflib.SequenceMatcher(None, cs, L[lo:], autojunk=False).get_matching_blocks() if b.size >= 2]
        for b in bl:
            for k in range(b.size):
                cand.setdefault(lo + b.b + k, []).append((s, e))
        if bl:
            lo += bl[0].b
    est = {}
    for p, ws in cand.items():
        x, y = max(w[0] for w in ws), min(w[1] for w in ws)
        est[p] = x + (y - x) / 4 if x <= y else sorted((w[0] + w[1]) / 2 for w in ws)[len(ws) // 2]
    first = {}
    for p, i in enumerate(own):
        first.setdefault(i, p)
    starts = []
    for i, x in enumerate(lines):
        p0 = first.get(i)
        pts = [(p - p0, est[p]) for p in range(p0, p0 + len(han(x))) if p in est] if p0 is not None else []
        if len(pts) >= 3:  # 按这句里对上的字拟一条线，推到第一个字
            mj, mt = sum(j for j, _ in pts) / len(pts), sum(t for _, t in pts) / len(pts)
            vj = sum((j - mj) ** 2 for j, _ in pts)
            k = sum((j - mj) * (t - mt) for j, t in pts) / vj if vj else PACE
            starts.append(mt - min(max(k, 0.2), 0.8) * mj)
        elif pts:
            starts.append(sum(t - j * PACE for j, t in pts) / len(pts))
        else:
            starts.append(None)
    for i in range(len(starts)):  # 倒着排的当成没对上
        if starts[i] is not None and any(starts[j] is not None and starts[j] >= starts[i] - 0.3 for j in range(i)):
            starts[i] = None
    known = [i for i, s in enumerate(starts) if s is not None]
    if len(known) < max(2, len(lines) // 4):
        return None
    w = [units(x) * PACE + 0.4 for x in lines]
    for i in range(len(lines)):
        if starts[i] is not None:
            continue
        lo = max((k for k in known if k < i), default=None)
        hi = min((k for k in known if k > i), default=None)
        if lo is not None and hi is not None:
            starts[i] = starts[lo] + (starts[hi] - starts[lo]) * sum(w[lo:i]) / sum(w[lo:hi])
        elif hi is not None:
            starts[i] = starts[hi] - sum(w[i:hi])
        else:
            starts[i] = starts[lo] + sum(w[lo:i])
    return [max(0.0, s) for s in starts], len(known)


def cmd_auto(a):
    f = hk.need_file(a.lyrics, *KINDS)
    song = hk.need_file(a.song, *SONGS)
    lines = [x for _, xs in lyric_lines(f) for x in xs]
    total = song_seconds(song)
    if total > 600:
        raise hk.UserError("歌超过 10 分钟，先剪短再对时")
    n = int(max(total - CHUNK, 0) // STEP) + 1
    cost = max(0.01, n * CHUNK / 60 * ASR_PER_MIN * 1.5)
    print(f"要做：让模型听一遍《{song.name}》（{stamp(total)}），切成 {n} 小段（每段 {CHUNK:g} 秒，前后重叠）逐段听写，再和歌词对上，写出 .lrc")
    print(f"费用：约 ¥{cost:.2f}（按 token 计，一般几分钱以内，实际以扣费为准）")
    print("会发给 Hopkit 接口的：这首歌的声音（切成小段、转成单声道），不发歌词")
    if not a.yes:
        print("\n还没有发送，也没有扣费。把上面的费用和要发的内容告诉用户，同意后在原命令后面加 --yes 再运行。")
        if not get_key():
            print(f"还没有 Key：先到 {hk.SIGNUP} 免费注册 Hopkit（新用户送 ¥1 试用），再按 SKILL.md「首次使用」保存。")
        return 0
    key = need_key()
    import zhiyan_cost
    before = zhiyan_cost.account(BASE_URL, key)
    if before and before["balance"] < cost:
        raise hk.UserError(f"余额约 ¥{before['balance']:.2f}，不够这次的约 ¥{cost:.2f}，请本人到 https://hopkit.ai 充值。没有扣费")
    ff = ffmpeg()
    with Tmp() as tmp:
        clips = []
        for i in range(n):
            s = i * STEP
            o = tmp / f"c{i:03d}.mp3"
            subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-y", "-ss", f"{s:.2f}", "-t", f"{CHUNK:.2f}", "-i", str(song),
                            "-ac", "1", "-ar", "16000", "-b:a", "48k", str(o)], capture_output=True)
            if o.exists() and o.stat().st_size > 1000:
                clips.append((s, min(s + CHUNK, total), o.read_bytes()))
        print(f"听写 {len(clips)} 小段……", flush=True)
        with cf.ThreadPoolExecutor(8) as ex:
            texts = list(ex.map(lambda c: asr(key, c[2]), clips))
    heard = [(s, e, t) for (s, e, _), t in zip(clips, texts)]
    got = align(lines, heard)
    used = zhiyan_cost.spent(BASE_URL, key, before)
    print(("实际花费不到 ¥0.01" if used < 0.01 else f"实际花费约 ¥{used:.2f}") if used is not None else "实际花费请到控制台的「使用日志」看（记账有延迟）")
    if not got:
        heard_n = sum(len(han(t)) for t in texts)
        raise hk.UserError(f"模型听出 {heard_n} 个字，和歌词对不上（可能是外语歌或人声太轻）。用 time 按字数做初稿再手改")
    starts, hit = got
    o = write_lrc(f, list(zip(starts, lines)), a.title)
    print(f"写好了：{o}（{len(lines)} 句，听出来对上 {hit} 句" + (f"，另外 {len(lines) - hit} 句按字数补的）" if hit < len(lines) else "）"))
    print("模型是一小段一小段听的，每句开始的时间一般差 1 秒以内，偶尔更多。请本人边听边看，差得多的改 .lrc 里的时间。")


# ---------------------------------------------------------------- AI 画面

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
        raise hk.UserError(f"这一步要 Hopkit 的 Key：到 {hk.SIGNUP} 免费注册（新用户送 ¥1 试用），再按 SKILL.md「首次使用」保存")
    return k


def pic_price():
    try:
        req = urllib.request.Request(BASE_URL.removesuffix("/v1") + "/api/pricing", headers={"User-Agent": UA})
        with urllib.request.urlopen(req, timeout=8) as r:
            for m in json.load(r)["data"]:
                if m["model_name"] == PIC_MODEL and m.get("quota_type") == 1 and 0 < float(m["model_price"]) < 20:
                    return float(m["model_price"]), "现查的价格"
    except Exception:  # noqa: BLE001
        pass
    return PIC_UNIT, "没查到现价，按平时的价格算"


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", s).strip("_.")[:20] or "段"


def cmd_pics(a):
    f = hk.need_file(a.lyrics, *KINDS)
    style = " ".join((a.style or "").split())
    if not style:
        raise hk.UserError("用 --style 写画面风格，比如「水彩 温暖 清晨的阳光」")
    if len(style) > 200:
        raise hk.UserError("--style 太长，200 字以内")
    for pat, why in REFUSE:
        if pat.search(style):
            raise hk.UserError(why)
    seen, todo = set(), []
    for name, xs in lyric_lines(f):
        text = "，".join(xs)
        if text not in seen:  # 重复的副歌只画一张
            seen.add(text)
            todo.append((name, text))
    if len(todo) > a.max:
        print(f"歌词有 {len(todo)} 段，只画前 {a.max} 段（--max 可改，最多 12）")
        todo = todo[:a.max]
    d = Path(a.out).expanduser() if a.out else f.with_name("MV画面")
    have = {p.name[:2] for p in d.glob("*") if p.suffix.lower() in PICS} if d.is_dir() else set()
    jobs = [(i, n, t) for i, (n, t) in enumerate(todo, 1) if f"{i:02d}" not in have]
    unit, src = pic_price()
    print(f"要做：按歌词每段画一张，{a.ratio}（{PIC_SIZE[a.ratio]}），模型 {PIC_MODEL}，存到 {d}")
    for i, n, t in jobs:
        print(f"  {i:02d} [{n}] {t[:40]}{'…' if len(t) > 40 else ''}")
    if not jobs:
        print("每段都已经有图了，不用再出。要重出哪张，先把那张挪走")
        return 0
    if len(jobs) < len(todo):
        print(f"已经有 {len(todo) - len(jobs)} 张，不重出")
    print(f"费用：{len(jobs)} 张 × ¥{unit:g} = 约 ¥{len(jobs) * unit:.2f}（{src}，实际以扣费为准）")
    print("会发给 Hopkit 接口的：每段的歌词和风格「{style}」")
    if not a.yes:
        print("\n还没有提交，也没有扣费。把上面的费用和要发的内容告诉用户，同意后在原命令后面加 --yes 再运行。")
        if not get_key():
            print(f"还没有 Key：先到 {hk.SIGNUP} 免费注册 Hopkit（新用户送 ¥1 试用），再按 SKILL.md「首次使用」保存。")
        return 0
    key = need_key()
    import zhiyan_cost
    before = zhiyan_cost.account(BASE_URL, key)
    if before and before["balance"] < len(jobs) * unit:
        raise hk.UserError(f"余额约 ¥{before['balance']:.2f}，不够这次的 ¥{len(jobs) * unit:.2f}，请本人到 https://hopkit.ai 充值。没有扣费")
    d.mkdir(parents=True, exist_ok=True)
    got = 0
    for i, n, t in jobs:
        prompt = (f"音乐视频（MV）里的一个画面，{style}。画出这段歌词里的场景和情绪：{t}。"
                  "画面里不要出现任何文字、字幕、歌词、水印和标志；不画真实存在的名人。")
        body = {"model": PIC_MODEL, "prompt": prompt, "n": 1, "size": PIC_SIZE[a.ratio], "response_format": "b64_json",
                "watermark": False, "sequential_image_generation": "disabled"}
        print(f"第 {i:02d} 张，等 30 秒到 2 分钟……", flush=True)
        try:
            data = draw(key, body)
        except hk.UserError as e:
            print(f"✘ 第 {i:02d} 张没出来：{e}")
            break
        ext = ".jpg" if data[:3] == b"\xff\xd8\xff" else ".png"
        o = hk.new_path(d / f"{i:02d}-{safe(n)}{ext}")
        o.write_bytes(data)
        got += 1
        print(f"写好了：{o}")
    used = zhiyan_cost.spent(BASE_URL, key, before)
    print(f"实际花费约 ¥{used:.2f}" if used else "实际花费请到控制台的「使用日志」看（记账有延迟）")
    if got < len(jobs):
        print("没出完的，原命令再运行一次只出缺的那几张（已经有的不重出、不扣费）。别马上连着重跑")
    print("请本人看一遍：人物前后像不像同一个人、有没有怪字和多出来的手指。不满意的那张挪走、改 --style 再出那一张。")
    return 0 if got else 2


def draw(key, body):
    req = urllib.request.Request(BASE_URL + "/images/generations", data=json.dumps(body).encode(),
                                 headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json", "User-Agent": UA})
    try:
        with urllib.request.urlopen(req, timeout=300) as r:
            d = json.load(r)
    except urllib.error.HTTPError as e:
        t = e.read().decode("utf-8", "replace")[:300]
        raise hk.UserError({401: "Key 无效或已删除，请本人重新复制后用 set-key 保存", 403: "余额不够或这把 Key 没有权限，请本人到 https://hopkit.ai 看余额",
                            429: "请求太密，等一分钟再试"}.get(e.code, f"接口返回 {e.code}：{t}") + "（这张没有出图）")
    except (OSError, ValueError) as e:
        raise hk.UserError(f"连不上接口或等太久：{e}。有没有扣费请到控制台的「使用日志」看")
    for x in d.get("data") or []:
        if isinstance(x, dict) and x.get("b64_json"):
            return base64.b64decode(x["b64_json"].split(";base64,", 1)[-1])
        if isinstance(x, dict) and x.get("url"):
            with urllib.request.urlopen(urllib.request.Request(x["url"], headers={"User-Agent": UA}), timeout=120) as r:
                return r.read()
    raise hk.UserError(f"接口没有给图：{json.dumps(d, ensure_ascii=False)[:200]}")


# ---------------------------------------------------------------- 合成

def font():
    sysname = platform.system()
    if sysname == "Darwin":
        return "PingFang SC", []
    if sysname == "Windows":
        fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        for files, name in ((("msyh.ttc", "msyhbd.ttc"), "Microsoft YaHei"), (("msyh.ttf", "msyhbd.ttf"), "Microsoft YaHei"),
                            (("simhei.ttf",), "SimHei")):
            if (fonts / files[0]).exists():
                return name, [fonts / x for x in files if (fonts / x).exists()]
        return "Microsoft YaHei", []
    return "Noto Sans CJK SC", []


def frame(img, W, H, out):
    """比例差不多的铺满裁边；差得多的放中间，模糊的原图垫底"""
    from PIL import Image, ImageEnhance, ImageFilter, ImageOps
    im = ImageOps.exif_transpose(Image.open(img)).convert("RGB")
    if abs(im.width / im.height - W / H) / (W / H) < 0.3:
        ImageOps.fit(im, (W, H), Image.LANCZOS).save(out)
        return
    bg = ImageOps.fit(im, (W // 4, H // 4), Image.LANCZOS).filter(ImageFilter.GaussianBlur(12))
    bg = ImageEnhance.Brightness(bg.resize((W, H), Image.LANCZOS)).enhance(0.55)
    fg = ImageOps.contain(im, (W, H), Image.LANCZOS)
    bg.paste(fg, ((W - fg.width) // 2, (H - fg.height) // 2))
    bg.save(out)


def ass_ts(t):
    cs = int(round(max(t, 0) * 100))
    return f"{cs // 360000}:{cs // 6000 % 60:02d}:{cs // 100 % 60:02d}.{cs % 100:02d}"


def cues(rows, total):
    """[(开始, 结束, 唱多久, 歌词)]：到下一句前收起，唱完后最多停 1.5 秒"""
    out = []
    for i, (t, x) in enumerate(rows):
        if not x:
            continue
        nxt = rows[i + 1][0] if i + 1 < len(rows) else total
        sung = min(max(nxt - t - 0.1, 0.5), max(1.5, units(x) * 0.45))
        end = min(nxt - 0.05, t + sung + 1.5, total)
        if end > t + 0.2:
            out.append((t, end, sung, x))
    return out


def ass(ratio, cs, title, sub, karaoke, first):
    W, H = CANVAS[ratio]
    size, margin = SUB[ratio]
    prim, sec = ("&H0000D7FF", "&H00FFFFFF") if karaoke else ("&H00FFFFFF", "&H00FFFFFF")
    head = f"""[Script Info]
ScriptType: v4.00+
PlayResX: {W}
PlayResY: {H}
WrapStyle: 0
ScaledBorderAndShadow: yes

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Lyric,{{FONT}},{size},{prim},{sec},&H00202020,&H80000000,1,0,0,0,100,100,2,0,1,{size * 0.07:.1f},{size * 0.04:.1f},2,70,70,{margin},1
Style: Title,{{FONT}},{round(size * 1.7)},&H00FFFFFF,&H00FFFFFF,&H00202020,&H80000000,1,0,0,0,100,100,6,0,1,{size * 0.1:.1f},{size * 0.05:.1f},5,80,80,0,1
Style: Sub,{{FONT}},{round(size * 0.8)},&H00FFFFFF,&H00FFFFFF,&H00202020,&H80000000,0,0,0,0,100,100,2,0,1,{size * 0.06:.1f},0,5,80,80,0,1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
"""
    esc = lambda s: s.replace("{", "｛").replace("}", "｝").replace("\\", "＼")
    rows = []
    for s, e, sung, x in cs:
        if karaoke:
            parts = re.findall(r"[A-Za-z']+\s*|\S\s*", x)
            k = max(1, round(sung * 100 / max(1, len(parts))))
            text = "".join(f"{{\\kf{k}}}{esc(p)}" for p in parts)
        else:
            text = esc(x)
        rows.append(f"Dialogue: 0,{ass_ts(s)},{ass_ts(e)},Lyric,,0,0,0,,{{\\fad(150,150)}}{text}")
    if title and first >= 3:
        e = min(first - 0.4, 7.0)
        fade = "{\\fad(500,500)}"
        rows.append(f"Dialogue: 1,{ass_ts(0.5)},{ass_ts(e)},Title,,0,0,{round(size * 0.6)},,{fade}{esc(title)}")
        if sub:
            rows.append(f"Dialogue: 1,{ass_ts(0.9)},{ass_ts(e)},Sub,,0,0,0,,{{\\pos({W // 2},{H // 2 + round(size * 1.4)})\\fad(500,500)}}{esc(sub)}")
    return head + "\n".join(rows) + "\n"


def cut_points(starts, gaps, total, n):
    """n 张图：在离等分点近、前面有停顿的句子开头换图"""
    picks, used = [0.0], set()
    for k in range(1, n):
        target = total * k / n
        best = None
        for i, (t, g) in enumerate(zip(starts, gaps)):
            if i in used or t <= picks[-1] + 2 or t >= total - 2:
                continue
            c = abs(t - target) - 1.5 * min(g, 3)
            if best is None or c < best[0]:
                best = (c, i, t)
        if best is None:
            break
        used.add(best[1])
        picks.append(best[2])
    return picks


def cmd_make(a):
    song = hk.need_file(a.song, *SONGS)
    lrc = hk.need_file(a.lrc, ".lrc")
    if a.ratio not in CANVAS:
        raise hk.UserError("--ratio 可选 " + "、".join(CANVAS))
    imgs = [hk.need_file(x) for x in a.images or []]
    if a.dir:
        d = Path(a.dir).expanduser()
        if not d.is_dir():
            raise hk.UserError(f"找不到文件夹：{a.dir}")
        imgs += sorted(p for p in d.iterdir() if p.suffix.lower() in PICS and not p.name.startswith("."))
    bad = [p.name for p in imgs if p.suffix.lower() not in PICS]
    if bad:
        raise hk.UserError("只收 jpg、png、webp 图片：" + "、".join(bad) + "（HEIC 先在手机或电脑上转成 jpg）")
    if not imgs:
        raise hk.UserError("给图片：--images 一张张列出来，或 --dir 图片文件夹（按文件名顺序）。没有图可以先用 pics 按歌词出")
    if len(imgs) > 40:
        raise hk.UserError("图片最多 40 张")
    for p in (a.title or "", a.sub or ""):
        if len(p) > 30:
            raise hk.UserError("--title、--sub 各 30 字以内")
    total = song_seconds(song)
    rows = [(t, x) for t, x in read_lrc(lrc) if t < total]
    cs = cues(rows, total)
    if not cs:
        raise hk.UserError("歌词时间都在歌的长度外面，看看 .lrc 是不是对的是另一首歌")
    starts = [c[0] for c in cs]
    gaps = [s - (cs[i - 1][1] if i else 0) for i, s in enumerate(starts)]
    cuts = cut_points(starts, gaps, total, len(imgs))
    if len(cuts) < len(imgs):
        print(f"歌词句子不够分，只用前 {len(cuts)} 张图")
        imgs = imgs[:len(cuts)]
    bounds = cuts + [total]
    W, H = CANVAS[a.ratio]
    out = Path(a.out).expanduser() if a.out else song.with_name(safe(a.title or song.stem) + "_MV.mp4")
    if out.suffix.lower() != ".mp4":
        out = out.with_suffix(".mp4")
    out = hk.new_path(out)
    print(f"《{a.title or song.stem}》{stamp(total)}，{len(cs)} 句歌词，{len(imgs)} 张图，{a.ratio}（{W}×{H}）")
    for i, p in enumerate(imgs):
        print(f"  {stamp(bounds[i])}–{stamp(bounds[i + 1])}  {p.name}")
    ff = ffmpeg()
    fname, ffiles = font()
    print("合成中，几分钟……", flush=True)
    with Tmp() as tmp:
        (tmp / "subs.ass").write_text(ass(a.ratio, cs, a.title, a.sub, a.karaoke, cs[0][0]).replace("{FONT}", fname), encoding="utf-8")
        if ffiles:
            (tmp / "fonts").mkdir()
            for x in ffiles:
                shutil.copy(x, tmp / "fonts" / x.name)
        args, g, n = [], "", len(imgs)
        for i, p in enumerate(imgs):
            s = bounds[i] - (XF / 2 if i else 0)
            e = bounds[i + 1] + (XF / 2 if i + 1 < n else 0)
            L = e - s
            png = tmp / f"s{i:02d}.png"
            frame(p, W, H, png)
            args += ["-loop", "1", "-framerate", str(FPS), "-t", f"{L:.3f}", "-i", png.name]
            if a.still:
                g += f"[{i}:v]fps={FPS},setsar=1,format=yuv420p[s{i}];"
            else:
                fr = max(1, round(L * FPS))
                z = f"1+{ZOOM}*on/{fr}" if i % 2 == 0 else f"1+{ZOOM}-{ZOOM}*on/{fr}"  # 一张推近、一张拉远
                g += (f"[{i}:v]scale={W * 2}:{H * 2},zoompan=z='{z}':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)'"
                      f":d=1:s={W}x{H}:fps={FPS},setsar=1,format=yuv420p[s{i}];")
        last = "s0"
        for i in range(1, n):
            g += f"[{last}][s{i}]xfade=transition=fade:duration={XF}:offset={bounds[i] - XF / 2:.3f}[x{i}];"
            last = f"x{i}"
        g += f"[{last}]ass=subs.ass" + (":fontsdir=fonts" if ffiles else "") + f",trim=duration={total:.3f}[v];"
        g += f"[{n}:a]aresample=44100,afade=t=out:st={max(0.0, total - 1.5):.3f}:d=1.5[a]"
        args += ["-i", str(song.resolve())]
        part = tmp / "out.mp4"
        cmd = [ff, "-hide_banner", "-loglevel", "error", "-y", *args, "-filter_complex", g, "-map", "[v]", "-map", "[a]",
               "-r", str(FPS), "-c:v", "libx264", "-preset", "faster", "-crf", "21", "-pix_fmt", "yuv420p",
               "-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart", "-t", f"{total:.3f}", str(part)]
        t0 = time.time()
        r = subprocess.run(cmd, cwd=tmp, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if r.returncode != 0 or not part.exists():
            tail = "\n".join((r.stderr or "").strip().splitlines()[-6:])
            raise hk.UserError(f"合成失败：{tail[-600:]}")
        shutil.move(str(part), out)
    cover = hk.new_path(out.with_name(out.stem + "_封面.jpg"))
    subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-y", "-ss", f"{min(cs[0][0] + 1.0, total - 0.5):.2f}", "-i", str(out),
                    "-frames:v", "1", "-q:v", "3", str(cover)], capture_output=True)
    print(f"写好了：{out}（{out.stat().st_size / 1e6:.1f} MB，用了 {time.time() - t0:.0f} 秒）")
    if cover.exists():
        print(f"封面：{cover}")
    print("请本人从头看一遍：字幕和唱的对不对得上、换图的地方顺不顺。对不上就改 .lrc 里那几句的时间再合成一次（不花钱）。")
    print("发到网上按平台规定标「AI 生成」；用了别人的照片要先问过本人。")


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ff = ffmpeg()
    out = subprocess.run([ff, "-hide_banner", "-filters"], capture_output=True, text=True, encoding="utf-8", errors="replace").stdout
    ok = bool(re.search(r"^\s*\S+\s+ass\s", out, re.M))
    print("音视频工具：有" + ("" if ok else "，但不能烧字幕（缺 ass 滤镜）"))
    name, files = font()
    print(f"字幕字体：{name}" + ("（带字体文件）" if files else ""))
    print("Key：" + ("有" if get_key() else "没有。只有 auto 和 pics 要 Key，合成 MV 不用"))
    print("结论：" + ("可以用。" if ok else "合成时字幕会失败，请把 doctor 的结果告诉我们"))
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="mv.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("time", help="按字数给歌词打时间初稿（免费）")
    c.add_argument("lyrics"); c.add_argument("song"); c.add_argument("--start", default="0"); c.add_argument("--end"); c.add_argument("--title")
    c = s.add_parser("auto", help="让模型听歌对时（要 Key，几分钱）")
    c.add_argument("lyrics"); c.add_argument("song"); c.add_argument("--title"); c.add_argument("--yes", action="store_true")
    c = s.add_parser("pics", help="按每段歌词出画面（要 Key，按张）")
    c.add_argument("lyrics"); c.add_argument("--style"); c.add_argument("--ratio", default="9:16", choices=list(CANVAS))
    c.add_argument("--max", type=int, default=6, choices=range(1, 13), metavar="1-12"); c.add_argument("--out"); c.add_argument("--yes", action="store_true")
    c = s.add_parser("make", help="合成 MV（免费）")
    c.add_argument("song"); c.add_argument("lrc"); c.add_argument("--images", nargs="+"); c.add_argument("--dir")
    c.add_argument("--ratio", default="9:16"); c.add_argument("--title"); c.add_argument("--sub")
    c.add_argument("--karaoke", action="store_true"); c.add_argument("--still", action="store_true"); c.add_argument("--out")
    return hk.run(p, {"time": cmd_time, "auto": cmd_auto, "pics": cmd_pics, "make": cmd_make}, argv)


if __name__ == "__main__":
    sys.exit(main())
