"""写歌：本机做歌词结构模板、押韵和字数检查、找同韵字、歌词打时间轴（不联网、不要 Key）；
出歌要调模型，单独一个命令 make：先报价，加 --yes 才提交、才扣费；断了用 resume 接着等，不重复提交。"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

import hk_route as hk

KINDS = (".txt", ".md", ".docx")
BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
ORIGIN = BASE_URL.removesuffix("/v1")
UA = "zhiyan-skill/1.0"
MODEL, CLIPS, UNIT = "suno_music", 2, 0.49
BOOK = "写歌记录.json"
MAX_LYRIC, MAX_STYLE, MAX_TITLE = 2500, 180, 40

ZHE = {"发花": "a ia ua", "梭坡": "o e uo", "乜斜": "ie ve", "一七": "i v er", "姑苏": "u", "怀来": "ai uai",
       "灰堆": "ei uei", "遥条": "ao iao", "油求": "ou iou", "言前": "an ian uan van", "人辰": "en in uen vn",
       "江阳": "ang iang uang", "中东": "eng ing ong iong ueng"}
OF = {f: z for z, fs in ZHE.items() for f in fs.split()}
CHARS = {"发花": "花家话下画芽霞夏涯沙茶妈傻怕达答它她假挂", "梭坡": "歌河多我过火落说错波朵所果窝躲诺破颗和",
         "乜斜": "夜月雪别写叶街谢野姐界鞋灭烈切铁蝶些约缺", "一七": "你里气意起息迹记忆语雨绿曲去系底地理依替",
         "姑苏": "路书树湖苦数哭初故出无读住舞图祝福速度", "怀来": "来爱海开外怀快摆在待彩白猜拍债盖台埃才带",
         "灰堆": "飞回泪美岁醉归累北梅杯陪水辉随味内追谁慧", "遥条": "笑桥老好跑高早少潮找遥飘逃照宝草绕巧要邀",
         "油求": "手走久游秋头流楼候舟友守旧后求愁收柔就口", "言前": "天年远边见念山安晚间看圆船烟散暖延眼变线",
         "人辰": "心人春们真云门神问近信晨音尘深魂温亲今林", "江阳": "光阳乡长望想上堂房江香亮忘床窗向强放场航",
         "中东": "风梦中空星声行情红冬东明灯听城重轻影等生"}
FORMS = {
    "流行": ["[Verse 1] 主歌一：4 句，讲一个具体的画面", "[Pre-Chorus] 导歌：2 句，把情绪往上推", "[Chorus] 副歌：4 句，最想说的话，歌名放这里",
           "[Verse 2] 主歌二：4 句，时间或地点往前走一步", "[Chorus] 副歌：重复", "[Bridge] 桥段：2～4 句，换个角度", "[Chorus] 副歌：重复，最后一句可以改", "[Outro] 尾声"],
    "民谣": ["[Verse 1] 4 句，地点、天气、一个人", "[Verse 2] 4 句，一件小事", "[Chorus] 2～4 句，反复唱的那句", "[Verse 3] 4 句，现在的我", "[Chorus]", "[Outro]"],
    "说唱": ["[Intro]", "[Verse 1] 8～16 句，句尾押韵，两句一换气", "[Hook] 4 句，重复", "[Verse 2] 8～16 句", "[Hook]", "[Outro]"],
    "儿歌": ["[Verse 1] 4 句，每句 5～7 个字", "[Chorus] 2 句，重复的拟声词或口号", "[Verse 2] 4 句，句式和第一段一样", "[Chorus]"],
    "国风": ["[Verse 1] 4 句，景", "[Verse 2] 4 句，人", "[Chorus] 4 句，情", "[Verse 3] 4 句，转折", "[Chorus]", "[Outro] 1～2 句，留白"],
    "祝福": ["[Verse 1] 4 句，一件只有你们知道的事", "[Chorus] 4 句，名字和祝福", "[Verse 2] 4 句，对方的样子、口头禅", "[Chorus]"],
}
REFUSE = [
    (re.compile(r"模仿.{0,10}(声音|唱腔|嗓音|歌手)|像.{1,10}(唱的|的声音|的嗓音|的唱腔)|.{1,8}的(声音|嗓音|音色)(来)?唱|in the style of|sounds? like", re.I),
     "不模仿真人歌手的声音。写风格、情绪、乐器、男声或女声就行"),
    (re.compile(r"周杰伦|林俊杰|陈奕迅|邓紫棋|王菲|邓丽君|张学友|刘德华|薛之谦|毛不易|华晨宇|李荣浩|五月天|taylor\s*swift|jay\s*chou|adele|bts", re.I),
     "风格里不点名歌手、乐队。写风格、情绪、乐器、男声或女声就行"),
    (re.compile(r"翻唱|改编自|和.{1,12}一样的(旋律|曲子|调)|照着.{1,12}的(旋律|曲子|调)"), "不照着已有的歌做旋律或翻唱，那要原作者授权"),
]


def tag_of(ln):
    m = re.match(r"^\s*[\[【［]([^\]】］]{1,30})[\]】］]\s*$", ln)
    return m[1].strip() if m else None


def sections(text):
    """[(段名, [歌词行])]，没有段名的归到「开头」"""
    out = []
    for ln in text.splitlines():
        t = tag_of(ln)
        if t is not None:
            out.append((t, []))
        elif ln.strip():
            if not out:
                out.append(("开头", []))
            out[-1][1].append(ln.strip())
    return out


def han(s):
    return re.findall(r"[一-鿿]", s)


def zhe(ln):
    """一行最后一个汉字的辙；末尾不是汉字的返回 None"""
    from pypinyin import Style, pinyin
    t = re.sub(r"[（(][^（）()]*[)）]", "", ln)
    t = re.sub(r"[\W_]+$", "", t)
    if not t or not re.match(r"[一-鿿]", t[-1]):
        return None
    f = pinyin(t, style=Style.FINALS, strict=True, errors="ignore")
    return OF.get(f[-1][0]) if f else None


def cmd_forms(a):
    for k, v in FORMS.items():
        if a.kind and a.kind != k:
            continue
        print(f"## {k}")
        for x in v:
            print(f"  {x}")
        print()
    if a.kind and a.kind not in FORMS:
        raise hk.UserError("可选：" + "、".join(FORMS))
    print("方括号里的段名照写进歌词，出歌时模型按它分段。")


def cmd_rhyme(a):
    from pypinyin import Style, pinyin
    t = han(a.text)
    if not t:
        raise hk.UserError("给一个汉字或一句歌词")
    z = OF.get(pinyin("".join(t), style=Style.FINALS, strict=True)[-1][0])
    if not z:
        raise hk.UserError(f"没认出「{t[-1]}」的韵")
    print(f"「{t[-1]}」在{z}辙（韵母 {'、'.join(ZHE[z].split())}）")
    print("同韵的常用字：" + " ".join(c for c in CHARS[z] if c != t[-1]))


def cmd_check(a):
    f = hk.need_file(a.file, *KINDS)
    text = hk.read_text(f)
    secs = sections(text)
    if not secs:
        raise hk.UserError("没读到歌词")
    n = len(text.strip())
    print(f"{f.name}：{len(secs)} 段，{sum(len(x) for _, x in secs)} 行，{n} 字符（出歌上限 {MAX_LYRIC}）")
    if secs[0][0] == "开头":
        print("△ 开头没有段名，建议写上 [Verse 1]、[Chorus] 这样的段名")
    if not any(re.search(r"chorus|hook|副歌", t, re.I) for t, _ in secs):
        print("△ 没看到副歌（[Chorus]），歌会没有反复唱的那句")
    for t, lines in secs:
        if not lines:
            continue
        zs = [zhe(x) for x in lines]
        cnt = {z: zs.count(z) for z in zs if z}
        main = max(cnt, key=cnt.get) if cnt else None
        hit = cnt.get(main, 0)
        print(f"\n[{t}] " + (f"{main}辙 {hit}/{len(lines)} 行" if hit > 1 else "没有明显的韵"))
        lens = [len(han(x)) for x in lines]
        for x, z, k in zip(lines, zs, lens):
            note = []
            if hit > 1 and z and z != main:
                note.append(f"{z}辙")
            if k > 16:
                note.append("偏长，唱起来赶")
            print(f"  {k:>2} 字  {x}" + ("   ← " + "，".join(note) if note else ""))
        if len(lens) > 1 and min(lens) and max(lens) >= 2 * min(lens):
            print("  △ 这段各行长短差得多，唱起来不齐")
    print("\n押韵按十三辙、看每行最后一个字；不押韵不一定是毛病，读一遍顺不顺更要紧。多音字可能认错。")


def stamp(t):
    c = round(t * 100)
    return f"{c // 6000:02d}:{c // 100 % 60:02d}.{c % 100:02d}"


def secs_of(s):
    m = re.fullmatch(r"(?:(\d+):)?(\d+(?:\.\d+)?)", s.strip())
    if not m:
        raise hk.UserError(f"时间写成 75 或 1:15 这样：{s}")
    return int(m[1] or 0) * 60 + float(m[2])


def cmd_lrc(a):
    f = hk.need_file(a.file, *KINDS)
    lines = [x for _, ls in sections(hk.read_text(f)) for x in ls]
    if not lines:
        raise hk.UserError("没读到歌词")
    start, end = secs_of(a.start), secs_of(a.end)
    if end <= start:
        raise hk.UserError("--end 要比 --start 晚")
    w = [max(len(han(x)) or len(x.split()), 2) for x in lines]
    out, t = [], start
    for x, k in zip(lines, w):
        out.append((t, x))
        t += (end - start) * k / sum(w)
    o = hk.new_path(f.with_name(f.stem + ".lrc"))
    o.write_text("\n".join(f"[{stamp(t)}]{x}" for t, x in out) + "\n", encoding="utf-8")
    print(f"写好了：{o}（{len(out)} 行）")
    print("时间是按字数平均分的初稿，没有听歌。有间奏的地方一定对不上，要边听边改。")


# ---------------------------------------------------------------- 要 Key 的一步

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


def price():
    try:
        req = urllib.request.Request(ORIGIN + "/api/pricing", headers={"User-Agent": UA})
        with urllib.request.urlopen(req, timeout=8) as r:
            for m in json.load(r)["data"]:
                if m["model_name"] == MODEL:
                    u = float(re.search(r'u\("clips"\)\s*\*\s*([\d.]+)', m.get("billing_expr") or "")[1])
                    if 0 < u < 20:
                        return u, "现查的价格"
    except Exception:  # noqa: BLE001
        pass
    return UNIT, "没查到现价，按平时的价格算"


def load_book(d):
    try:
        return json.loads((d / BOOK).read_text(encoding="utf-8"))
    except OSError:
        return []
    except ValueError:
        raise hk.UserError(f"{d / BOOK} 坏了，看不出有没有提交过，先别再提交，把它挪开再试")


def save_book(d, book):
    d.mkdir(parents=True, exist_ok=True)
    t = d / (BOOK + ".tmp")
    t.write_text(json.dumps(book, ensure_ascii=False, indent=1), encoding="utf-8")
    t.replace(d / BOOK)


def call(method, path, key, body=None, timeout=60):
    req = urllib.request.Request(ORIGIN + path, method=method, data=json.dumps(body).encode() if body else None,
                                 headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json", "User-Agent": UA})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.load(r)


def cmd_make(a):
    d = Path(a.out).expanduser()
    f = hk.need_file(a.file, *KINDS)
    lyric = hk.read_text(f).strip()
    lyric = re.sub(r"[【［]([^\]】］]{1,30})[】］]", r"[\1]", lyric)
    style, title = " ".join(a.style.split()), " ".join(a.title.split())
    for what, n, cap in (("歌词", len(lyric), MAX_LYRIC), ("风格", len(style), MAX_STYLE), ("歌名", len(title), MAX_TITLE)):
        if not n:
            raise hk.UserError(f"{what}是空的")
        if n > cap:
            raise hk.UserError(f"{what}太长：{n} 字符，最多 {cap}")
    for pat, why in REFUSE:
        if pat.search(style) or pat.search(title):
            raise hk.UserError(why)
    fp = hashlib.sha256("\x1f".join((lyric, style, title)).encode()).hexdigest()[:16]
    book = load_book(d)
    old = next((x for x in reversed(book) if x["fp"] == fp), None)
    if old and not a.retry:
        if old["state"] == "完成":
            print("这份歌词和风格已经出过：" + "、".join(old["files"]) + "。再出一次要另外扣费，用户同意了加 --retry")
            return 0
        if old["state"] == "等待":
            print("这份已经提交过，还没收完。运行 resume 接着等，不会再扣费")
            return 0
        if old["state"] == "不确定":
            raise hk.UserError("上次提交后没等到返回，可能已经扣费。请本人到控制台的「使用日志」看，没有扣再加 --retry")
    unit, src = price()
    cost = unit * CLIPS
    print(f"要做：《{title}》，一次出 {CLIPS} 首，歌词一样、曲子不同，长度跟着歌词多少走")
    print(f"费用：{CLIPS} 首 × ¥{unit:g} = 约 ¥{cost:.2f}（{src}，实际以扣费为准）")
    print(f"会发给 Hopkit 接口的：歌名、歌词（{len(lyric)} 字符）和风格「{style}」")
    if not a.yes:
        print("\n还没有提交，也没有扣费。把上面的费用和要发的内容告诉用户，同意后在原命令后面加 --yes 再运行。")
        if not get_key():
            print(f"还没有 Key：先到 {hk.SIGNUP} 免费注册 Hopkit（新用户送 ¥1 试用），再按 SKILL.md「首次使用」保存。")
        return 0
    key = need_key()
    import zhiyan_cost
    before = zhiyan_cost.account(BASE_URL, key)
    if before and before["balance"] < cost:
        raise hk.UserError(f"余额约 ¥{before['balance']:.2f}，不够这次的 ¥{cost:.2f}，请本人到 https://hopkit.ai 充值。没有扣费")
    row = {"fp": fp, "title": title, "style": style, "state": "不确定", "tid": "", "files": [], "time": time.strftime("%Y-%m-%d %H:%M:%S")}
    book.append(row)
    save_book(d, book)  # 先记再提交：断在中间也知道提交过
    body = {"prompt": lyric, "tags": style, "title": title, "make_instrumental": False}

    def undo(msg):
        book.remove(row)
        save_book(d, book)
        raise hk.UserError(msg)
    try:
        r = call("POST", "/suno/submit/music", key, body, 90)
    except urllib.error.HTTPError as e:
        t = e.read().decode("utf-8", "replace")[:300]
        if e.code in (500, 502, 503, 504):
            raise hk.UserError(f"提交时接口返回 {e.code}，可能已经扣费。请本人到控制台的「使用日志」看，没有扣再加 --retry")
        undo({401: "Key 无效或已删除，请本人重新复制后用 set-key 保存", 403: "余额不够或这把 Key 没有权限，请本人到 https://hopkit.ai 看余额",
              402: "余额不够，请本人到 https://hopkit.ai 充值", 429: "请求太密，等一分钟再试"}.get(e.code, f"没提交上（{e.code}）：{t}") + "（没有扣费）")
    except urllib.error.URLError as e:
        if isinstance(e.reason, (TimeoutError, ConnectionResetError)):
            raise hk.UserError("提交后没等到返回，可能已经扣费。请本人到控制台的「使用日志」看，没有扣再加 --retry")
        undo(f"连不上接口：{e.reason}（没有扣费）")
    except (OSError, ValueError) as e:
        raise hk.UserError(f"提交后没等到返回（{e}），可能已经扣费。请本人到控制台的「使用日志」看，没有扣再加 --retry")
    tid = r.get("data") if isinstance(r.get("data"), str) else (r.get("data") or {}).get("task_id")
    if r.get("code") not in ("success", 200, None) or not tid:
        undo(f"没提交上：{r.get('message') or str(r)[:160]}")
    row.update(state="等待", tid=tid)
    save_book(d, book)
    print("提交好了，一般要几分钟。", flush=True)
    rc = collect(d, book, row, key, a.wait)
    if rc == 0 and before:
        used = zhiyan_cost.spent(BASE_URL, key, before)
        print(f"实际花费约 ¥{used:.2f}" if used else "实际花费请到控制台的「使用日志」看（记账有延迟）")
    return rc


def fetch_file(url, o):
    """断了从断的地方接着下"""
    part, got = o.with_name(o.name + ".part"), 0
    for i in range(6):
        got = part.stat().st_size if part.exists() else 0
        h = {"User-Agent": UA, **({"Range": f"bytes={got}-"} if got else {})}
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=h), timeout=60) as r:
                if got and r.status != 206:
                    got = 0
                total = got + int(r.headers.get("Content-Length") or 0)
                with part.open("ab" if got else "wb") as w:
                    while b := r.read(65536):
                        w.write(b)
            if total and part.stat().st_size < total:
                raise OSError("没下完")
            part.replace(o)
            return True
        except urllib.error.HTTPError as e:
            if e.code == 416:
                part.unlink(missing_ok=True)
            elif e.code in (403, 404):
                return False
        except (OSError, ValueError):
            pass
        time.sleep(2 * (i + 1))
    return False


def collect(d, book, row, key, limit):
    end, shown, task = time.monotonic() + limit, "", {}
    while True:
        try:
            task = call("GET", f"/suno/fetch/{row['tid']}", key, timeout=30).get("data") or {}
        except urllib.error.HTTPError as e:
            if e.code in (401, 403):
                raise hk.UserError("Key 无效或没有权限，查不了进度。换成提交时用的那把 Key 再 resume")
            print(f"  查询返回 {e.code}，稍后再查……", flush=True)
        except (OSError, ValueError):
            print("  网络不通，稍后再查……", flush=True)
        st = str(task.get("status") or "")
        clips = [c for c in task.get("data") or [] if isinstance(c, dict) and c.get("audio_url")]
        if st == "SUCCESS" and clips:
            break
        if st == "FAILURE":
            row["state"] = "失败"
            save_book(d, book)
            print(f"✘ 没做出来：{task.get('fail_reason') or '没写原因'}。失败一般会退费，请到「使用日志」核对")
            return 2
        line = f"  {'生成中' if st == 'IN_PROGRESS' else '排队中'} {task.get('progress') or ''}".rstrip()
        if line != shown:
            print(line, flush=True)
            shown = line
        if time.monotonic() + 10 > end:
            print("还没好。过一两分钟运行 resume 接着等，不会再扣费")
            return 0
        time.sleep(10)
    name = re.sub(r'[\\/:*?"<>|\s]+', "_", row["title"]).strip("_.") or "歌"
    miss = 0
    done = set(row.get("got") or [])
    for i, c in enumerate(clips, 1):
        if i in done:
            continue
        o = hk.new_path(d / f"{name}-{i}.mp3")
        print(f"下载第 {i} 首……", flush=True)
        if fetch_file(c["audio_url"], o):
            done.add(i)
            row["files"].append(o.name)
            row["got"] = sorted(done)
            save_book(d, book)
            s = (c.get("metadata") or {}).get("duration") if isinstance(c.get("metadata"), dict) else None
            print(f"写好了：{o}" + (f"（{int(s) // 60} 分 {int(s) % 60:02d} 秒）" if s else ""))
        else:
            miss += 1
            print(f"第 {i} 首没下载成功，可以用浏览器打开保存：{c['audio_url']}")
    if miss:
        print("没下完的运行 resume 再下，不扣费")
        return 0
    row["state"] = "完成"
    save_book(d, book)
    print("请本人都听一遍，挑一首：歌词有没有唱错、多音字对不对。你听不见，不要替用户说好不好听。")
    return 0


def cmd_resume(a):
    d = Path(a.out).expanduser()
    book = load_book(d)
    todo = [x for x in book if x["state"] == "等待"]
    unsure = [x for x in book if x["state"] == "不确定"]
    for x in unsure:
        print(f"《{x['title']}》（{x['time']}）提交后没等到返回，可能已经扣费，请本人到「使用日志」看")
    if not todo:
        print("没有在等的。")
        return 0
    key = need_key()
    rc = 0
    for x in todo:
        print(f"《{x['title']}》")
        rc = collect(d, book, x, key, a.wait) or rc
    return rc


def cmd_songs(a):
    book = load_book(Path(a.out).expanduser())
    if not book:
        print("还没有出过歌。")
    for x in book:
        print(f"- 《{x['title']}》 {x['time']} {x['state']} {'、'.join(x['files'])}")


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import pypinyin
    print(f"拼音库 {pypinyin.__version__}")
    print("Key：" + ("有" if get_key() else "没有。只有 make 和 resume 要 Key，别的都不用"))
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="song.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("forms", help="歌词结构模板"); c.add_argument("kind", nargs="?")
    c = s.add_parser("rhyme", help="找同韵字"); c.add_argument("text")
    c = s.add_parser("check", help="查歌词的押韵、字数、分段"); c.add_argument("file")
    c = s.add_parser("lrc", help="歌词打时间轴初稿"); c.add_argument("file"); c.add_argument("--start", default="0"); c.add_argument("--end", required=True)
    for n, h in (("make", "出歌（要 Key）"), ("resume", "接着等没收完的"), ("songs", "列出出过的歌")):
        c = s.add_parser(n, help=h)
        if n == "make":
            c.add_argument("file"); c.add_argument("--style", required=True); c.add_argument("--title", required=True)
            c.add_argument("--yes", action="store_true"); c.add_argument("--retry", action="store_true")
        c.add_argument("--out", default="写歌"); c.add_argument("--wait", type=int, default=480)
    return hk.run(p, {"forms": cmd_forms, "rhyme": cmd_rhyme, "check": cmd_check, "lrc": cmd_lrc, "make": cmd_make,
                      "resume": cmd_resume, "songs": cmd_songs}, argv)


if __name__ == "__main__":
    sys.exit(main())
