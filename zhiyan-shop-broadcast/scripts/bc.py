"""店铺广播：广播稿（促销、开业、清仓、叫卖…）、念法检查（价格、电话、时间改成好念的说法）、广告法用词提醒、
自己录的音做成循环播放的 mp3（本机免费）；把稿子念成广播录音（要 Key）。

稿子格式（txt / md / docx）：
  ## 标准版        以 ## 开头是一段（一份稿子可以放几个版本，念的时候用 --part 选）
  各位顾客……       正文
  // 注释          // 后面的不念
"""
from __future__ import annotations

import argparse
import math
import re
import struct
import subprocess
import sys
import tempfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import hk_paid as pay
import hk_route as hk

OUT = "广播"
MODEL = "MiniMax/speech-2.6-turbo"
UNIT = 0.0002                 # ¥/字，2026-12 Hopkit 标价
VOICES = {"甜美女声": "female-tianmei", "播音男声": "presenter_male", "播音女声": "presenter_female",
          "有力男声": "male-qn-badao", "电台男声": "Chinese (Mandarin)_Radio_Host", "温柔女声": "Chinese (Mandarin)_Lyrical_Voice",
          "成熟女声": "female-yujie", "青年男声": "male-qn-qingse"}
RATE = pay.RATE
OUT_RATE = 44100              # 有的喇叭、U 盘播放器只认 44.1k
CPS = 4.3                     # 每秒大约念几个字（1 倍速）
DIG = "零一二三四五六七八九"
ODD = r"[#*@^_=<>|\\{}\[\]【】~`]"
MEASURE = "斤个件位名盒箱包瓶袋只天块份双张本支杯桶条台套串把束碗辆间"

# 广告法常被罚的绝对化用语（只是提醒，店里口播一般问题不大，印成海报、发到网上要改）
EXTREME = ["全网最低", "史上最低", "最低价", "最便宜", "最好", "最佳", "最优", "最强", "最大", "最高级", "最先进",
           "第一", "唯一", "首选", "顶级", "极品", "国家级", "世界级", "全球级", "绝对", "百分之百", "100%", "万能", "永久",
           "王牌", "销量冠军", "独一无二", "独家", "根治", "包治", "特效", "零风险", "无副作用", "假一罚万", "秒杀全网"]
OK_WORDS = ["最后", "最近", "最新鲜", "第一次", "第一天", "第一批", "第一件", "第一位", "第一个"]


# ---------------------------------------------------------------- 数字念法

def cn_int(n: int, liang: bool = False) -> str:
    """12 → 十二，105 → 一百零五，2000 → 两千；liang=True 时单独的 2 念「两」（两斤、两块）"""
    if n == 0:
        return "零"
    if n >= 10 ** 8:
        return cn_int(n // 10 ** 8) + "亿" + (("零" if n % 10 ** 8 < 10 ** 7 else "") + cn_int(n % 10 ** 8) if n % 10 ** 8 else "")
    if n >= 10 ** 4:
        hi, lo = divmod(n, 10 ** 4)
        return cn_int(hi, True) + "万" + (("零" if lo < 1000 else "") + cn_int(lo) if lo else "")
    out, zero = "", False
    for i, u in ((1000, "千"), (100, "百"), (10, "十"), (1, "")):
        d = n // i % 10
        if d:
            if zero:
                out += "零"
            if u in ("千", "百") and d == 2:
                out += "两" + u
            elif u == "十" and d == 1 and not out:
                out += "十"
            else:
                out += DIG[d] + u
            zero = False
        elif out:
            zero = True
    if out == "二" and liang:
        return "两"
    return out


def digits(s: str, yao: bool = True) -> str:
    return "".join("幺" if (c == "1" and yao) else DIG[int(c)] for c in s if c.isdigit())


def price(s: str) -> str:
    """9.9 → 九块九，2.5 → 两块五，9.99 → 九块九毛九，0.5 → 五毛，20 → 二十块"""
    i, _, d = s.partition(".")
    d = d.rstrip("0")
    n = int(i or 0)
    head = cn_int(n, True) + "块" if n else ""
    if not d:
        return head or "零块"
    if len(d) == 1:
        return head + DIG[int(d)] + ("" if head else "毛")
    if d[0] == "0":
        return (head or "") + "零" + DIG[int(d[1])] + "分"
    return head + DIG[int(d[0])] + "毛" + DIG[int(d[1])]


def to_speech(text: str) -> str:
    """把价格、电话、时间、日期、百分比、单位改成念出来不会错的写法"""
    t = re.sub(r"(?<=\d)[,，](?=\d{3}(?!\d))", "", text)
    t = re.sub(r"(?<!\d)(1[3-9]\d)[\s\-]?(\d{4})[\s\-]?(\d{4})(?!\d)",
               lambda m: f"{digits(m[1])}，{digits(m[2])}，{digits(m[3])}", t)
    t = re.sub(r"(?<!\d)(400|800)[\s\-]?(\d{3})[\s\-]?(\d{4})(?!\d)",
               lambda m: f"{digits(m[1], False)}，{digits(m[2])}，{digits(m[3])}", t)
    t = re.sub(r"(?<!\d)(0\d{2,3})[\s\-](\d{7,8})(?!\d)", lambda m: f"{digits(m[1])}，{digits(m[2])}", t)

    def clock(m):
        pre, h, mi = m[1] or "", int(m[2]), int(m[3])
        if h > 24 or mi > 59:
            return m[0]
        if 12 < h < 24:              # 21:30 → 晚上九点半（广播里少说「二十一点」）
            pre, h = pre or ("下午" if h < 18 else "晚上"), h - 12
        return pre + cn_int(h, True) + "点" + ("" if mi == 0 else "半" if mi == 30 else ("零" if mi < 10 else "") + cn_int(mi) + "分")
    t = re.sub(r"(早上|上午|中午|下午|傍晚|晚上|夜里)?(?<!\d)(\d{1,2})[:：](\d{2})(?!\d)", clock, t)
    t = re.sub(r"双\s*(11|12)", lambda m: "双" + cn_int(int(m[1])), t)
    t = re.sub(r"(?<=\d)\s*[~～\-—–至]+\s*(?=\d)", "到", t)
    t = re.sub(r"(?<=[点分半日号])\s*[~～\-—–]+\s*(?=[\d零一二两三四五六七八九十早上中下傍晚夜])", "到", t)

    unit = {"/斤": "一斤", "/个": "一个", "/件": "一件", "/份": "一份", "/盒": "一盒", "/箱": "一箱", "/袋": "一袋",
            "/瓶": "一瓶", "/只": "一只", "/kg": "一公斤", "/KG": "一公斤", "/公斤": "一公斤", "/位": "一位", "/人": "一位",
            "/杯": "一杯", "/碗": "一碗", "/串": "一串", "/把": "一把", "/束": "一束"}

    def money(m):
        v = price(m["n"])
        tail = m["u"] or ""
        return v + unit.get(tail.replace(" ", ""), tail)
    t = re.sub(r"[¥￥]\s*(?P<n>\d+(?:\.\d{1,2})?)(?P<u>\s*/\s*[^\s，。,；;！!]{1,2})?", money, t)
    t = re.sub(r"(?P<n>\d+(?:\.\d{1,2})?)\s*(?:元|块钱|块)(?P<u>\s*/\s*[^\s，。,；;！!]{1,2})?", money, t)
    t = re.sub(r"(\d+(?:\.\d+)?)\s*[%％]", lambda m: "百分之" + num(m[1]), t)
    t = re.sub(r"(?<![\d.])(\d)(?:\.(\d))?\s*折", lambda m: DIG[int(m[1])] + ("点" + DIG[int(m[2])] if m[2] else "") + "折", t)
    t = re.sub(r"(\d+(?:\.\d+)?)\s*(kg|KG|公斤)", lambda m: num(m[1], True) + "公斤", t)
    t = re.sub(r"(\d+(?:\.\d+)?)\s*(g|G)(?![A-Za-z])", lambda m: num(m[1], True) + "克", t)
    t = re.sub(r"(\d+(?:\.\d+)?)\s*(ml|mL|ML)", lambda m: num(m[1], True) + "毫升", t)
    t = re.sub(r"(\d+(?:\.\d+)?)\s*(cm|CM)", lambda m: num(m[1], True) + "厘米", t)
    t = re.sub(r"(\d+(?:\.\d+)?)\s*(m²|㎡|平米|平方米)", lambda m: num(m[1], True) + "平方米", t)
    t = re.sub(r"(?<![\d.])(\d{4})\s*年", lambda m: digits(m[1], False) + "年", t)
    t = re.sub(r"(\d+(?:\.\d+)?)\s*(?=[" + MEASURE + "])", lambda m: num(m[1], True), t)
    t = re.sub(r"\d+(?:\.\d+)?", lambda m: num(m[0]) if len(m[0].split(".")[0]) <= 9 else digits(m[0], False), t)
    t = t.replace("+", "加").replace("＋", "加").replace("&", "和").replace("/", "，")
    return re.sub(ODD, "", t)


def num(s: str, liang: bool = False) -> str:
    i, _, d = s.partition(".")
    out = cn_int(int(i), liang and not d)
    return out + ("点" + "".join(DIG[int(c)] for c in d) if d else "")


# ---------------------------------------------------------------- 稿子

TYPES = {
    "促销": ("{shop}搞活动啦！{event}{items}欢迎进店选购！",
           "各位顾客朋友们，大家好！{shop}优惠活动正在火热进行中！{event}{items}{time}数量有限，先到先得，欢迎进店选购！"),
    "开业": ("{shop}开业大吉！{event}{items}欢迎光临！",
           "好消息，好消息！{shop}盛大开业啦！开业期间，{event}{items}{time}欢迎新老顾客光临选购！"),
    "清仓": ("{shop}清仓大处理！{event}{items}卖完就没了！",
           "清仓啦，清仓啦！{shop}{event}{items}{time}全场商品处理完为止，走过路过，千万不要错过！"),
    "叫卖": ("走过路过不要错过！{items}{event}快来看一看！",
           "走过路过，不要错过！{items}{event}新鲜又实惠，喜欢的朋友快来看一看、选一选、尝一尝！"),
    "新品": ("{shop}新品到店！{items}欢迎进店品尝！",
           "各位顾客朋友们，{shop}新品上市啦！{items}{event}{time}欢迎进店品尝选购！"),
    "会员": ("{shop}办会员，{event}欢迎咨询收银台！",
           "各位顾客朋友们，{shop}会员优惠来啦！{event}{items}{time}详情请咨询收银台工作人员，欢迎办理！"),
    "节日": ("{shop}{event}欢迎进店选购！",
           "各位顾客朋友们，节日快乐！{shop}{event}{items}{time}祝您节日愉快，欢迎进店选购！"),
    "打烊": ("各位顾客，本店{time}打烊，请抓紧时间选购，谢谢！",
           "各位顾客朋友们，晚上好！本店营业时间即将结束，{time}打烊，请您抓紧时间选购，到收银台结账。"
           "感谢您的光临，祝您生活愉快，欢迎明天再来！"),
    "招聘": ("{shop}招聘{items}有意者请到收银台咨询！",
           "{shop}诚聘{items}{event}有意者请到收银台咨询，或者拨打电话联系，期待你的加入！"),
    "提示": ("温馨提示：{event}谢谢合作！",
           "各位顾客朋友们，温馨提示：{event}祝您购物愉快！"),
}
DEFAULT_EVENT = {"清仓": "全场低价处理，", "节日": "节日特惠，", "会员": "办会员享优惠，",
                 "提示": "请保管好您的随身物品，照看好身边的老人和孩子，"}


def sentence(s: str) -> str:
    s = (s or "").strip().rstrip("，,。.！!；;")
    return s + "，" if s else ""


def draft(kind: str, shop: str, items: list[str], event: str, time_: str, addr: str, phone: str) -> dict[str, str]:
    short, std = TYPES[kind]
    ev = event or DEFAULT_EVENT.get(kind, "")
    items = [re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[\d¥￥])", "", x.strip()) for x in items if x.strip()]
    f = {"shop": shop, "event": sentence(ev),
         "items": "，".join(items) + ("，" if items else ""),
         "time": (time_.strip().rstrip("，。") + ("，" if kind != "打烊" else "")) if time_ else ""}
    if kind == "打烊" and not time_:
        f["time"] = "晚上九点"
    if f["time"] and kind != "打烊" and not re.match(r"^(活动|即日|今|本|从|截至|仅|只)", f["time"]):
        f["time"] = "活动时间：" + f["time"]
    out = {"短版": clean(short.format(**f)), "标准版": clean(std.format(**f))}
    tail = (f"本店地址：{addr.strip().rstrip('。')}。" if addr else "") + (f"联系电话：{phone.strip()}。" if phone else "")
    if tail:
        out["加地址电话版"] = clean(std.format(**f) + tail + (f"{shop}欢迎您！" if shop else ""))
    return out


def clean(s: str) -> str:
    s = re.sub(r"，+([！。？])", r"\1", s)
    s = re.sub(r"[，,]{2,}", "，", s)
    s = re.sub(r"([！。])，", r"\1", s)
    return s.strip("，")


def parse_script(path: Path, part: str | None) -> tuple[str, str]:
    """返回 (段名, 正文)；没有 ## 分段就是全文"""
    secs, name, buf = [], "", []
    for raw in hk.read_text(path).splitlines():
        line = raw.split("//", 1)[0].rstrip()
        if line.startswith("#"):
            if buf and "".join(buf).strip():
                secs.append((name, "\n".join(buf).strip()))
            name, buf = line.lstrip("#").strip(), []
            continue
        buf.append(line)
    if "".join(buf).strip():
        secs.append((name, "\n".join(buf).strip()))
    if not secs:
        raise hk.UserError(f"{path.name} 里没有要念的内容")
    if part:
        hit = [s for s in secs if part in s[0]]
        if not hit:
            raise hk.UserError(f"没有「{part}」这一段，有：{'、'.join(s[0] or '（没标题）' for s in secs)}")
        return hit[0]
    if len(secs) > 1:
        std = [s for s in secs if "标准" in s[0]]
        pick = std[0] if std else secs[0]
        print(f"稿子里有 {len(secs)} 段（{'、'.join(s[0] or '（没标题）' for s in secs)}），用「{pick[0]}」；要别的加 --part")
        return pick
    return secs[0]


def chunks(text: str, limit: int = 300) -> list[str]:
    paras = [p.strip() for p in re.split(r"\n\s*\n|\n", text) if p.strip()]
    out = []
    for p in paras:
        while len(p) > limit:
            cut = max(p.rfind(c, 0, limit) for c in "。！？；")
            cut = cut + 1 if cut > limit // 3 else limit
            out.append(p[:cut])
            p = p[cut:].strip()
        if p:
            out.append(p)
    return out


def secs_of(chars: int, speed: float) -> float:
    return chars / (CPS * speed)


# ---------------------------------------------------------------- 本机音频

def chime(rate: int = RATE) -> bytes:
    """叮咚提示音（本机生成，两声，带衰减）"""
    out = bytearray()
    for f, dur in ((659.25, 0.45), (523.25, 0.75)):
        n = int(rate * dur)
        for i in range(n):
            t = i / rate
            env = math.exp(-4.5 * t / dur) * min(1.0, i / (0.005 * rate))
            v = 0.45 * env * (math.sin(2 * math.pi * f * t) + 0.25 * math.sin(4 * math.pi * f * t))
            out += struct.pack("<h", int(max(-1, min(1, v)) * 32767))
    return bytes(out) + pay.silence(0.25, rate)


def trim(pcm: bytes, rate: int = RATE, th: int = 500) -> bytes:
    """去掉开头结尾的静音（自己录的音前后常有一两秒空白）"""
    n = len(pcm) // 2
    vals = struct.unpack(f"<{n}h", pcm[: n * 2])
    win = int(rate * 0.02)
    first = next((i for i in range(0, n, win) if max(map(abs, vals[i:i + win]), default=0) > th), 0)
    last = next((i for i in range(n - win, 0, -win) if max(map(abs, vals[i:i + win]), default=0) > th), n)
    a, b = max(0, first - int(rate * 0.1)), min(n, last + win + int(rate * 0.2))
    return pcm[a * 2:b * 2] if b > a else pcm


def build(one: bytes, minutes: float, times: int, gap: float, ding: bool) -> tuple[bytes, int]:
    unit = (chime() if ding else b"") + one + pay.silence(gap)
    if minutes:
        n = max(1, round(minutes * 60 / pay.seconds(unit)))
    else:
        n = max(1, times)
    return unit * n, n


def export(pcm: bytes, out: Path, bgm: Path | None, bgm_vol: float) -> Path:
    af = "loudnorm=I=-14:TP=-1.5:LRA=11"
    if not bgm:
        return pay.write_mp3(pcm, out, bitrate="128k", af=af, out_rate=OUT_RATE)
    ff = pay.ffmpeg()
    with tempfile.TemporaryDirectory() as td:
        raw = Path(td) / "voice.raw"
        raw.write_bytes(pcm)
        cmd = [ff, "-hide_banner", "-loglevel", "error", "-y", "-f", "s16le", "-ar", str(RATE), "-ac", "1", "-i", str(raw),
               "-stream_loop", "-1", "-i", str(bgm), "-filter_complex",
               f"[1:a]aformat=channel_layouts=mono,aresample={RATE},volume={bgm_vol:.2f}[b];"
               f"[0:a][b]amix=inputs=2:duration=first:dropout_transition=0:normalize=0,{af}[o]",
               "-map", "[o]", "-ar", str(OUT_RATE), "-ac", "1", "-c:a", "libmp3lame", "-b:a", "128k", str(out)]
        r = subprocess.run(cmd, capture_output=True)
    if r.returncode or not out.exists():
        raise hk.UserError(f"加背景音乐失败：{r.stderr.decode('utf-8', 'replace')[-200:]}")
    return out


def out_root(a) -> Path:
    return Path(a.out or OUT).expanduser()


def finish_audio(a, one: bytes, title: str) -> list[Path]:
    root = out_root(a) / title
    root.mkdir(parents=True, exist_ok=True)
    bgm = hk.need_file(a.bgm, ".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg") if a.bgm else None
    files = []
    single = (chime() if a.ding else b"") + one
    f = export(single + pay.silence(0.6), hk.new_path(root / f"{title}_一遍.mp3"), bgm, a.bgm_vol)
    files.append(f)
    print(f"一遍的：{f}（{pay.mmss(pay.seconds(single))}）")
    if a.minutes or a.times > 1:
        loop, n = build(one, a.minutes, a.times, a.gap, a.ding)
        label = f"循环{a.minutes:g}分钟" if a.minutes else f"循环{n}遍"
        f = export(loop, hk.new_path(root / f"{title}_{label}.mp3"), bgm, a.bgm_vol)
        files.append(f)
        print(f"循环的：{f}（念 {n} 遍，每遍停 {a.gap:g} 秒，共 {pay.mmss(pay.seconds(loop))}）")
    print("都是 44.1kHz 的 mp3，音量统一调过；拷到 U 盘、存进喇叭或手机就能放；喇叭按文件名顺序放的，要先放哪个就把文件名改成 01 开头。")
    return files


# ---------------------------------------------------------------- 命令

def cmd_new(a):
    kind = a.type
    items = [x for x in re.split(r"[；;\n]+", a.items or "") if x.strip()]
    if kind in ("促销", "叫卖", "清仓", "新品") and not items and not a.event:
        raise hk.UserError("至少给一个：--items \"苹果 9.9元/斤；香蕉 2.5元/斤\" 或 --event \"满100减20\"")
    if kind == "招聘" and not items:
        raise hk.UserError("招什么人：--items \"收银员2名；理货员1名\"，待遇写在 --event")
    vers = draft(kind, a.shop or "", items, a.event or "", a.time or "", a.addr or "", a.phone or "")
    title = a.title or f"{a.shop or '本店'}{kind}广播"
    out = hk.new_path(out_root(a) / f"{title}.txt")
    out.write_text(f"// {title}：几个版本，念的时候用 --part 选（默认标准版）。可以直接改字，改完先 check 再念。\n\n"
                   + "\n\n".join(f"## {k}\n{v}" for k, v in vers.items()) + "\n", encoding="utf-8")
    print(f"广播稿：{out}\n")
    for k, v in vers.items():
        print(f"【{k}】约 {secs_of(len(to_speech(v)), 1.0):.0f} 秒\n{v}\n")
    print("这是按模板拼的初稿：按店里的情况改顺口，再 check 看念法和用词。")
    return 0


def cmd_check(a):
    f = hk.need_file(a.script, ".txt", ".md", ".docx")
    name, text = parse_script(f, a.part)
    sp = to_speech(text)
    chars = len(re.sub(r"\s", "", sp))
    print(f"《{name or f.stem}》{chars} 字，1 倍速约 {secs_of(chars, 1):.0f} 秒，1.2 倍速约 {secs_of(chars, 1.2):.0f} 秒")
    n = 0
    for line in [x for x in text.splitlines() if x.strip()]:
        s = to_speech(line)
        if s != line:
            if not n:
                print("\n会改成这样念（价格、电话、时间、单位）：")
            n += 1
            print(f"  原文：{line.strip()}\n  念成：{s.strip()}")
    if not n:
        print("\n没有要改念法的数字。")
    low = text
    hits = sorted({w for w in EXTREME if w in low and not any(ok in low and w in ok for ok in OK_WORDS)})
    hits += sorted({m for m in re.findall(r"最[^\s，。！!、后近新]", low)
                    if not any(m in ok for ok in OK_WORDS) and not any(m in w for w in hits)})
    if hits:
        print(f"\n广告法提醒：{'、'.join(hits)}。绝对化用语店里口播一般没人管，但要发到网上、印成海报，建议换成「超值」「实惠」「人气」这类说法。")
    eng = re.findall(r"[A-Za-z]{2,}", sp)
    if eng:
        print(f"\n有英文：{'、'.join(dict.fromkeys(eng))}。会照英文念，品牌读法特殊的改成中文谐音。")
    odd = re.findall(ODD, text)
    if odd:
        print(f"\n有念不出来的符号：{' '.join(dict.fromkeys(odd))}，念的时候会跳过。")
    if chars > 400:
        print(f"\n稿子偏长（{chars} 字），门口广播一般 15～40 秒一遍最好，听的人走两步就过去了。")
    return 0


def tts_pcm(text: str, voice: str, speed: float, root: Path, yes: bool, label: str):
    """返回 (pcm, key, before)；没同意（没加 --yes）返回 None"""
    parts = chunks(to_speech(text))
    vid = VOICES[voice]
    cache = root / ".录音缓存"
    files = [pay.cached(cache, vid, f"{speed:.2f}", p) for p in parts]
    todo = [(p, f) for p, f in zip(parts, files) if not f.exists()]
    chars = sum(len(p) for p, _ in todo)
    sample = parts[0][:40] + ("…" if len(parts[0]) > 40 or len(parts) > 1 else "")
    if not todo:
        print("这段稿子用同样的声音念过（有缓存），不用再调接口，不扣费。")
    elif not pay.quote(f"把{label}念成广播录音：{voice}，{speed:g} 倍速，一遍约 {secs_of(sum(map(len, parts)), speed):.0f} 秒",
                       chars * UNIT, f"要念的文字 {chars} 字（改好念法后的：{sample}）", yes,
                       note=f"配音按字数计费，每千字约 ¥{UNIT * 1000:.2f}；循环、叮咚、背景音乐都是本机拼的，不另收钱"):
        return None
    key = before = None
    if todo:
        key, before = pay.begin(chars * UNIT)
        cache.mkdir(parents=True, exist_ok=True)

        def one(pf):
            p, f = pf
            f.write_bytes(pay.tts(MODEL, vid, p, key, speed=speed))
            print(f"  念好：{p[:24]}", flush=True)
        try:
            with ThreadPoolExecutor(3) as ex:
                list(ex.map(one, todo))
        except hk.UserError as e:
            n = sum(f.exists() for _, f in todo)
            raise hk.UserError(f"{e}。已经念好的 {n} 段存着了，重跑同一条命令只补没念的") from None
    pcm = b""
    for i, f in enumerate(files):
        pcm += (pay.silence(0.5) if i else b"") + trim(pay.to_pcm(f))
    return pcm, key, before


def cmd_say(a):
    f = hk.need_file(a.script, ".txt", ".md", ".docx")
    name, text = parse_script(f, a.part)
    voice = a.voice or "甜美女声"
    if voice not in VOICES:
        raise hk.UserError(f"没有「{voice}」，可选：{'、'.join(VOICES)}")
    speed = max(0.7, min(1.6, a.speed))
    if a.bgm:
        hk.need_file(a.bgm, ".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg")
    got = tts_pcm(text, voice, speed, out_root(a), a.yes, f"《{name or f.stem}》")
    if got is None:
        return 0
    pcm, key, before = got
    finish_audio(a, pcm, a.title or f.stem)
    print("请本人先听一遍：价格、电话念得对不对，语速、音量合不合适。")
    if key:
        pay.finish(key, before)
    return 0


def cmd_loop(a):
    f = hk.need_file(a.audio, ".mp3", ".wav", ".m4a", ".aac", ".amr", ".flac", ".ogg", ".mp4")
    one = pay.to_pcm(f)
    if not a.keep_silence:
        one = trim(one)
    if pay.seconds(one) < 0.5:
        raise hk.UserError("录音里几乎没有声音")
    if not a.minutes and a.times <= 1:
        a.minutes = 10
    finish_audio(a, one, a.title or f.stem)
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        print(f"  音频工具：有（{Path(pay.ffmpeg()).name}）")
    except hk.UserError as e:
        print(f"  音频工具：{e}")
    print("Key：" + ("已配置" if pay.get_key() else "还没配（只有念成录音这一步要）"))
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="bc.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def audio_opts(c):
        c.add_argument("--minutes", type=float, default=0, help="循环成几分钟")
        c.add_argument("--times", type=int, default=1, help="循环几遍")
        c.add_argument("--gap", type=float, default=3.0, help="每遍之间停几秒")
        c.add_argument("--ding", action="store_true", help="每遍前面加叮咚提示音")
        c.add_argument("--bgm", help="背景音乐文件（自己有版权的）")
        c.add_argument("--bgm-vol", type=float, default=0.12)
        c.add_argument("--title")
        c.add_argument("--out", help=f"放在哪个文件夹（默认「{OUT}」）")

    c = s.add_parser("new", help="按模板出广播稿")
    c.add_argument("--type", choices=list(TYPES), default="促销")
    c.add_argument("--shop")
    c.add_argument("--items", help="商品和价格，分号隔开")
    c.add_argument("--event", help="活动内容，如 满100减20")
    c.add_argument("--time", help="活动时间 / 打烊时间")
    c.add_argument("--addr")
    c.add_argument("--phone")
    c.add_argument("--title")
    c.add_argument("--out")
    c = s.add_parser("check", help="查念法、时长、广告法用词")
    c.add_argument("script")
    c.add_argument("--part")
    c = s.add_parser("say", help="念成广播录音（要 Key）")
    c.add_argument("script")
    c.add_argument("--part")
    c.add_argument("--voice", help="、".join(VOICES))
    c.add_argument("--speed", type=float, default=1.0)
    audio_opts(c)
    c.add_argument("--yes", action="store_true")
    c = s.add_parser("loop", help="自己录的音做成循环播放的 mp3")
    c.add_argument("audio")
    c.add_argument("--keep-silence", action="store_true", help="不去掉前后的空白")
    audio_opts(c)
    return hk.run(p, {"new": cmd_new, "check": cmd_check, "say": cmd_say, "loop": cmd_loop}, argv)


if __name__ == "__main__":
    sys.exit(main())
