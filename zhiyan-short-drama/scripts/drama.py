#!/usr/bin/env python3
"""zhiyan-short-drama：AI 动画短剧（多集连续、角色复用）。

子命令：
  doctor                     检查音视频工具、字体、密钥、余额、价格
  init   剧名 [--style]       建剧集文件夹和模板（剧集设定、角色、第01集剧本）
  cast   剧 [--role 名]       定妆照（Seedream，收费）；--use 自己画的图（不花钱）
  check  剧 集                核对剧本、估时长、逐项报价（不花钱）
  keys   剧 集 [--shot N]     关键帧（Seedream，带定妆照，收费）
  voices 剧                   给角色选音色、做声音样本（收费，几分钱）
  tts    剧 集                旁白和图片镜头的台词配音（收费）
  motion 剧 集 [--shot N]     动态镜头（Seedance，会动、对口型，收费）
  verify 剧 集                转写动态镜头的声音，和剧本逐句对照（收费，几毛钱）
  bgm    剧                   配乐（Suno，收费）或指定自己的音乐
  render 剧 集                合成成片（本机，不花钱）
  resume 剧                   接着等没完成的动态镜头 / 配乐（不重新提交、不重复扣费）
  status 剧 [集]              做到哪一步、花了多少
  checklist 剧 集             写发布说明
不加 --confirm 的收费命令只报价，不调用、不扣费。
"""
from __future__ import annotations

import argparse
import base64
import datetime as dt
import difflib
import json
import os
import sys
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import dr_base as b  # noqa: E402
import dr_cut as dc  # noqa: E402
import dr_image as di  # noqa: E402
import dr_motion as dm  # noqa: E402
import dr_render as dr  # noqa: E402
import dr_story as ds  # noqa: E402
import sv_music as sm  # noqa: E402
import sv_render as sr  # noqa: E402
import sv_tts as st  # noqa: E402
import zy_media as zm  # noqa: E402
import zy_seedance as sd  # noqa: E402
import zy_spend as sp  # noqa: E402
import zy_video as zv  # noqa: E402

AUDIO_EXT = {".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg"}
MUSIC_DIR, TRY_DIR = "配乐", "配音试听"
WAIT_BGM = 300
DEFAULT_BGM = "短剧配乐，情绪有起伏，前段铺垫悬念，后段推进到反转的高潮，节奏感强但不抢台词，纯音乐，没有人声"


def series_of(a) -> ds.Series:
    try:
        return ds.find_series(a.series)
    except ds.StoryError as e:
        raise zm.UserError(str(e)) from None


def episode_of(a, series: ds.Series) -> Path:
    if getattr(a, "ep", None):
        try:
            d = series.episode_dir(a.ep)
        except ds.StoryError as e:
            raise zm.UserError(str(e)) from None
    else:
        p = Path(a.series).expanduser().resolve()
        d = next((x for x in (p, *p.parents) if x.parent == series.root.resolve() and x.name.startswith("第")), None)
        if d is None:
            raise zm.UserError("要写第几集：例如 check 剧集文件夹 1")
    if not d.is_dir():
        raise zm.UserError(f"还没有 {d.name}：新建 {d}/{ds.SCRIPT}（格式见 references/剧本格式.md）")
    return d


def load(series: ds.Series, ep_dir: Path) -> tuple[str, list[ds.Shot]]:
    try:
        return ds.load_episode(series, ep_dir)
    except ds.StoryError as e:
        raise zm.UserError(str(e)) from None


def pick(shots: list[ds.Shot], nos: list[int] | None) -> list[ds.Shot]:
    if not nos:
        return shots
    have = {s.no for s in shots}
    bad = [n for n in nos if n not in have]
    if bad:
        raise zm.UserError(f"剧本里没有镜头 {'、'.join(map(str, bad))}")
    return [s for s in shots if s.no in nos]


def blocked(series: ds.Series, shots: list[ds.Shot], what: str, only: list[ds.Shot] | None = None) -> bool:
    """剧本有 ✗ 时打印并返回 True。only 给了时只看这些镜头的问题。"""
    items = ds.check(series, shots)
    if only is not None:
        tags = {f"镜头 {s.no}：" for s in only}
        items = [i for i in items if not i[1].startswith("镜头 ") or any(i[1].startswith(t) for t in tags)]
    bad = [i for i in items if i[0] == "✗"]
    if bad:
        ds.show_items(bad)
        print(f"剧本有 ✗，改完再{what}（没有调用、没有扣费）。")
    return bool(bad)


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    try:
        ff = sr.ffmpeg_exe()
        if sr.has_ass(ff):
            print("  ✓ 音视频工具可用（自带，不用另装 ffmpeg），支持字幕")
        else:
            ok = False
            print("  ✗ 音视频工具不支持字幕（缺 libass）")
    except sr.RenderError as e:
        ok = False
        print(f"  ✗ {e}")
    try:
        import PIL
        print(f"  ✓ Pillow {PIL.__version__}（处理图片）")
    except ImportError:
        ok = False
        print("  ✗ 没有 Pillow：请用技能说明里的完整命令运行，会自动准备环境")
    name, files = sr.font()
    if platform.system() == "Windows" and not files:
        print("  ⚠ 没找到微软雅黑 / 黑体字体文件，字幕可能显示成方块")
    else:
        print(f"  ✓ 字幕字体：{name}")
    key = sp.resolve_key()
    if key:
        print(f"  ✓ Hopkit 密钥已配置（取自{sp.KEY_FROM}）")
        info = sp.account(sp.BASE_URL, key)
        if info:
            b.show_balance(info)
            if info["balance"] < sd.HOLD_PER_TASK:
                print(f"  ⚠ 余额少于 ¥{sd.HOLD_PER_TASK:.0f}：平台对每个在跑的动态镜头先预扣，余额太低时动态镜头提交不了")
        else:
            print("  · 查不到余额：可能是网络不通。生成要联网，Codex 沙箱不让联网时请对命令申请提权")
    else:
        ok = False
        print("  ✗ 没找到 Hopkit 密钥")
    print(f"  · 价格（{sd.PRICE_DATE}）：定妆照、关键帧每张约 ¥{b.IMAGE_PRICE:.2f}；"
          f"动态镜头（{sd.MODELS[sd.MODEL][0]}）480p 每秒约 ¥{sd.per_second('480p'):.2f}、"
          f"720p 每秒约 ¥{sd.per_second('720p'):.2f}；配音每分钟约 ¥{st.per_minute(st.CHEAP):.2f}–"
          f"¥{st.per_minute(st.BEST):.2f}；台词核对每段 ¥{b.ASR_PRICE:.2f}；"
          f"配乐 ¥{sm.PRICE:.2f}/次；合成 ¥0")
    print("  · 一集 1 分钟、一半镜头会动，大约 ¥15–25（check 会逐项报价）")
    print("结论：" + ("可以做短剧。" if ok else "先按上面的 ✗ 处理。"))
    return 0 if ok else 1


# ---------------------------------------------------------------- init

SETTING_TMPL = """# {title}

<!-- 剧集设定：每一集都会读。「- 名称：内容」一行一项。写完一集，在「各集梗概」里补这一集的摘要和结尾钩子。 -->

- 简介：（一两句话：谁、想要什么、遇到什么阻碍）
- 画风：{style}
- 比例：{ratio}
- 世界观：（时代、地点、规则，例如：现代都市，大集团内部）
- 配乐：（可选，配乐的风格，例如：紧张悬疑的都市配乐）

## 场景

<!-- 「- 场景 名字：描述」。剧本里「- 场景：名字」会带上这里的描述；场景/名字.jpg 存在时当参考图。 -->

- 场景 示例场景：（例如：雨夜，现代写字楼一楼大堂，落地玻璃窗外大雨，大理石地面反光）

## 各集梗概

- 第01集：（这一集讲什么；结尾钩子是什么）
"""

CHAR_TMPL = """# {name}

<!-- 角色设定：所有集共用。外貌、服装写具体（发型、颜色、配饰），定妆照和每个镜头都按这个画。
     不要写成某个真人、明星或别人作品里的角色。 -->

- 简称：（画面里怎么称呼这个人，例如：年轻女骑手）
- 外貌：（年龄、性别、脸型、发型发色、身材）
- 服装：（默认这一套穿什么）
- 声音：（声音给人的感觉，例如：年轻女声，清亮，说话干脆）
<!-- 多套造型：加一行「- 造型 名字：这一套穿什么」，剧本里写「{name}@名字」 -->
"""

SCRIPT_TMPL = """# 第01集：（这一集的标题）

<!-- 剧本格式见 references/剧本格式.md。每个镜头「## 镜头 N ｜动态」或「## 镜头 N ｜图片」开头：
     动态 = Seedance 生成会动、对口型的视频（贵，用在关键冲突、反转）；图片 = 关键帧 + 配音 + 缓慢推镜（便宜，用在过场、旁白）。
     台词写「- 角色名：台词」，旁白写「- 旁白：…」。念法和字幕不同时写「显示的字 => 念法」。 -->

## 镜头 1 ｜图片
- 场景：示例场景
- 出场：{name}
- 景别：中景
- 画面：（这一镜画什么、人物在做什么、表情）
- 旁白：（开场一句话交代处境）

## 镜头 2 ｜动态
- 场景：示例场景
- 出场：{name}
- 景别：近景
- 画面：（人物的动作和表情）
- {name}：（一句台词）
"""


def cmd_init(a) -> int:
    title = a.title.strip()
    style = a.style.replace(" ", "")
    if any(w in style.lower() for w in ds.REAL_WORDS):
        raise zm.UserError(f"本技能只做动画风格（Seedance 不接受真人图），画风选 {'、'.join(ds.STYLES)} 之一")
    ratio = "16:9" if a.ratio.replace("：", ":") == "16:9" else "9:16"
    root = Path(a.dir).expanduser().resolve() / zm.safe_name(title, 30)
    if (root / ds.SETTING).exists():
        print(f"剧集文件夹已经有了：{root}（不覆盖）")
        return 0
    role = "主角"
    (root / ds.CAST_DIR / role).mkdir(parents=True, exist_ok=True)
    (root / ds.SCENE_DIR).mkdir(exist_ok=True)
    (root / "第01集").mkdir(exist_ok=True)
    (root / ds.SETTING).write_text(SETTING_TMPL.format(title=title, style=style, ratio=ratio), encoding="utf-8")
    (root / ds.CAST_DIR / role / ds.CHAR_MD).write_text(CHAR_TMPL.format(name=role), encoding="utf-8")
    (root / "第01集" / ds.SCRIPT).write_text(SCRIPT_TMPL.format(name=role), encoding="utf-8")
    print(f"✓ 剧集文件夹：{root}")
    print(f"  {ds.SETTING}：简介、画风（{style}）、比例（{ratio}）、场景、各集梗概")
    print(f"  {ds.CAST_DIR}/{role}/{ds.CHAR_MD}：角色模板（改名就是改文件夹名；一个角色一个文件夹）")
    print(f"  第01集/{ds.SCRIPT}：剧本模板")
    print(f"  {ds.SCENE_DIR}/：可选，放场景参考图（名字和剧集设定里的场景一致）")
    print("下一步：和本人一起写剧集设定和角色，然后 cast 出定妆照。")
    return 0


# ---------------------------------------------------------------- cast

def cmd_cast(a) -> int:
    series = series_of(a)
    chars = series.characters()
    if not chars:
        raise zm.UserError(f"{ds.CAST_DIR}/ 里还没有角色：每个角色一个文件夹，里面写 {ds.CHAR_MD}")
    bad = series.style_bad()
    if bad:
        raise zm.UserError(bad)
    if a.role and a.role not in chars:
        raise zm.UserError(f"没有角色「{a.role}」，现有：{'、'.join(chars)}")
    if a.look and not a.role:
        raise zm.UserError("--look 要和 --role 一起用")
    if a.use:
        return cast_use(series, chars, a)
    targets = []
    for name, c in chars.items():
        if a.role and name != a.role:
            continue
        looks = [a.look] if a.look else [None, *c.looks]
        for look in looks:
            if look and look not in c.looks:
                raise zm.UserError(f"{name} 没有「{look}」这套造型：在 {ds.CHAR_MD} 里加一行「- 造型 {look}：…」")
            if not c.items.get("外貌"):
                print(f"  ✗ {name}：{ds.CHAR_MD} 里没写「外貌」，先写清楚再出定妆照")
                continue
            have = c.image(look)
            if have and not (a.retry and a.role):
                continue
            targets.append((c, look, have))
    if not targets:
        print("要出的定妆照都有了，没有调用、没有扣费。要重出某个角色：--role 名 [--look 造型] --retry。")
        return 0
    led = b.ledger(series)
    rows = led.rows()
    jobs = []
    for c, look, have in targets:
        prompt = b.cast_prompt(series, c, look)
        size = b.IMAGE_SIZE["9:16"]
        fp = sp.fingerprint(b.IMAGE_MODEL, prompt, size)
        r = b.last_timeout(rows, fp)
        if r and not a.retry:
            return b.timeout_stop(r, f"{c.name} 的定妆照")
        label = c.name + (f"@{look}" if look else "")
        jobs.append({"prompt": prompt, "refs": [], "size": size, "fp": fp, "out": c.image_target(look),
                     "label": label, "old": have})
    first = not any(c.image(None) for c in chars.values())
    if first and len(jobs) > 1 and not a.role:
        jobs = jobs[:1]
        print("第一次出定妆照：先出 1 张样张，本人看过画风满意再出其他角色。")
    hi = len(jobs) * b.IMAGE_PRICE
    for j in jobs:
        print(f"  · {j['label']}" + ("（重出，旧图改名保留）" if j["old"] else ""))
    print(f"报价：{len(jobs)} 张 × ¥{b.IMAGE_PRICE:.2f} = {sp.money(hi)}（{b.IMAGE_MODEL}，以实际扣费为准），一张约 1–2 分钟")
    key = b.need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        return b.not_confirmed(info)
    if not sp.check(hi, True, info):
        return 0
    for j in jobs:
        if j["old"]:
            j["old"].rename(zm.unique(j["old"].with_name(j["old"].stem + "-旧" + j["old"].suffix)))
    made, fails = di.run(jobs, key, led, series, b.STEP_CAST)
    b.report_spent(key, info, led, made > 0)
    if made:
        print("请本人打开定妆照看：长相、发型、服装是不是想要的。之后每个镜头都按它画，不满意现在就改"
              f"（改 {ds.CHAR_MD} 再 --retry，或 --use 本人自己画的图）。")
    return 1 if fails else 0


def cast_use(series: ds.Series, chars: dict, a) -> int:
    if not a.role:
        raise zm.UserError("--use 要和 --role 一起用：--role 名 --use 图片")
    src = Path(a.use).expanduser()
    if not src.is_file():
        raise zm.UserError(f"找不到图片：{a.use}")
    c = chars[a.role]
    out = c.image_target(a.look)
    try:
        from PIL import ImageOps
        im = ImageOps.exif_transpose(zv._open(src)).convert("RGB")
    except zv.ImageError as e:
        raise zm.UserError(str(e)) from None
    if min(im.size) < 512:
        raise zm.UserError(f"图片太小（{im.size[0]}×{im.size[1]}），短边至少 512 像素，人物才画得清楚")
    old = c.image(a.look)
    if old:
        old.rename(zm.unique(old.with_name(old.stem + "-旧" + old.suffix)))
    im.save(out, "JPEG", quality=92)
    print(f"✓ {a.role}" + (f"@{a.look}" if a.look else "") + f" 的定妆照：{out}（用本人提供的图，不花钱）")
    print("  注意：只能用动画风格、本人有权使用的图。真人照片（包括本人照片）和明星、别人作品里的角色都不行，"
          "动态镜头会被拒。")
    return 0


# ---------------------------------------------------------------- check（核对 + 报价）

def quote(series: ds.Series, ep_dir: Path, shots: list[ds.Shot], res: str) -> dict:
    """按剧本估每一项的钱：没做过的才算。"""
    s = b.load_settings(series)
    q = {"keys": [], "motion": [], "tts_chars": 0, "tts_cost": 0.0, "nov": [], "verify": 0, "sec": 0.0}
    jobs, q["nov"] = b.tts_jobs(series, ep_dir, shots, s)
    for j in jobs:
        if not j["path"].exists():
            q["tts_chars"] += len(j["line"].say)
            q["tts_cost"] += st.cost(j["model"], len(j["line"].say))
    for who in q["nov"]:
        n = sum(len(x.say) for sh in shots for x in (sh.lines if sh.kind == ds.STILL else sh.narration) if x.who == who)
        q["tts_chars"] += n
        q["tts_cost"] += st.cost(st.BEST, n)
    for sh in shots:
        if not b.key_path(ep_dir, sh.no).exists():
            q["keys"].append(sh.no)
        if sh.kind == ds.MOTION:
            sec = ds.motion_seconds(sh)
            q["sec"] += sec
            if not b.clip_path(ep_dir, sh.no).exists():
                q["motion"].append((sh.no, sec, sd.price_hi(sec, res)))
                if sh.talk:
                    q["verify"] += 1
        else:
            q["sec"] += ds.still_seconds(sh)
    q["total"] = (len(q["keys"]) * b.IMAGE_PRICE + sum(p for *_, p in q["motion"]) + q["tts_cost"]
                  + q["verify"] * b.ASR_PRICE)
    return q


def cmd_check(a) -> int:
    series = series_of(a)
    ep_dir = episode_of(a, series)
    title, shots = load(series, ep_dir)
    items = ds.check(series, shots)
    bad = ds.show_items(items)
    nm = sum(s.kind == ds.MOTION for s in shots)
    print(f"{ep_label(ep_dir, title)}：{len(shots)} 个镜头（动态 {nm}、图片 {len(shots) - nm}），"
          f"{sum(len(s.lines) for s in shots)} 句台词和旁白")
    for s in shots:
        who = "、".join(s.cast) or "空镜"
        sec = ds.motion_seconds(s) if s.kind == ds.MOTION else ds.still_seconds(s)
        first = s.lines[0].show[:14] if s.lines else s.action[:14]
        print(f"  {b.tag(s.no)} {s.kind} 约 {sec:.0f} 秒 ｜{who}｜{first}")
    q = quote(series, ep_dir, shots, a.res)
    print(f"预计成片约 {q['sec']:.0f} 秒（动态镜头按生成出来的实际片长，可能差几秒）")
    print(f"报价（{sd.PRICE_DATE} 价格，没做过的才算，以实际扣费为准）：")
    print(f"  关键帧 {len(q['keys'])} 张 × ¥{b.IMAGE_PRICE:.2f} = {sp.money(len(q['keys']) * b.IMAGE_PRICE)}")
    ms = sum(x[1] for x in q["motion"])
    print(f"  动态镜头 {len(q['motion'])} 段共 {ms} 秒（{a.res}）≈ {sp.money(sum(x[2] for x in q['motion']))}"
          + ("：" + "、".join(f"{b.tag(n)} {s_} 秒 ¥{p:.2f}" for n, s_, p in q["motion"]) if q["motion"] else ""))
    print(f"  配音 {q['tts_chars']} 字 ≈ {sp.money(q['tts_cost']) if q['tts_cost'] >= 0.01 else '不到 ¥0.01'}"
          + (f"（{'、'.join(q['nov'])} 还没选音色，按 MiniMax 高清估）" if q["nov"] else ""))
    if q["verify"]:
        print(f"  台词核对（可选）{q['verify']} 段 × ¥{b.ASR_PRICE:.2f} = {sp.money(q['verify'] * b.ASR_PRICE)}")
    print(f"  合计约 {sp.money(q['total'])}；配乐另算 ¥{sm.PRICE:.2f}（整部剧用一首也行，或用自己的音乐）")
    print("有 ✗，先改剧本。" if bad else "剧本可以开拍：keys 出关键帧。")
    return 1 if bad else 0


# ---------------------------------------------------------------- keys

def cmd_keys(a) -> int:
    series = series_of(a)
    ep_dir = episode_of(a, series)
    _, shots = load(series, ep_dir)
    todo_shots = pick(shots, a.shot)
    if blocked(series, shots, "出关键帧", todo_shots):
        return 1
    chars = series.characters()
    led = b.ledger(series)
    rows = led.rows()
    jobs, have = [], 0
    for sh in todo_shots:
        prompt, refs, fp = b.key_job(series, chars, sh)
        out = b.key_path(ep_dir, sh.no)
        if out.exists() and not a.retry:
            have += 1
            continue
        r = b.last_timeout(rows, fp)
        if r and not a.retry:
            return b.timeout_stop(r, f"{b.tag(sh.no)} 的关键帧")
        jobs.append({"prompt": prompt, "refs": refs, "size": b.IMAGE_SIZE[series.ratio], "fp": fp, "out": out,
                     "label": b.tag(sh.no), "old": out if out.exists() else None})
    stale = [sh.no for sh in todo_shots if b.key_path(ep_dir, sh.no).exists() and not a.retry
             and not b.ok_current(rows, b.STEP_KEY, b.rel(series, b.key_path(ep_dir, sh.no)),
                                  b.key_job(series, chars, sh)[2])]
    if have:
        print(f"已有 {have} 张关键帧，不重出（要重出某几张：--shot N --retry）。")
    if stale:
        print(f"  · {'、'.join(b.tag(n) for n in stale)} 的画面描述、出场或定妆照改过，关键帧还是旧的；"
              f"要按新的重出：--shot {' '.join(map(str, stale))} --retry")
    if not jobs:
        print("没有要出的关键帧，没有调用、没有扣费。下一步：voices 选音色，motion 做动态镜头。")
        return 0
    if not any(b.key_path(ep_dir, s.no).exists() for s in shots) and len(jobs) > 1 and not a.shot and not a.all:
        jobs = jobs[:1]
        print("这一集第一次出关键帧：先出 1 张样张，本人看过人物和画风对不对再出其余的（再跑一次同样的命令；"
              "确定一次出完加 --all）。")
    hi = len(jobs) * b.IMAGE_PRICE
    print(f"报价：{len(jobs)} 张 × ¥{b.IMAGE_PRICE:.2f} = {sp.money(hi)}（{b.IMAGE_MODEL}，以实际扣费为准）")
    key = b.need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        return b.not_confirmed(info)
    if not sp.check(hi, True, info):
        return 0
    for j in jobs:
        if j["old"]:
            j["old"].rename(zm.unique(j["old"].with_name(j["old"].stem + "-旧" + j["old"].suffix)))
    made, fails = di.run(jobs, key, led, series, b.STEP_KEY)
    b.report_spent(key, info, led, made > 0)
    if made:
        print("请本人逐张看：人物是不是同一个人、服装对不对、画面是不是剧本写的。不对的改「画面」再 --shot N --retry。")
        print("动态镜头以关键帧为画面生成，关键帧不对，动态镜头也会不对。")
    return 1 if fails else 0


# ---------------------------------------------------------------- voices

def parse_sets(items: list[str], names: set[str]) -> dict[str, tuple[str, str]]:
    out = {}
    for it in items or []:
        who, sep, spec = it.partition("=")
        who, spec = who.strip(), spec.strip()
        if not sep or not who or not spec:
            raise zm.UserError(f"--set 写成「角色=模型:音色」：{it}")
        if who not in names:
            raise zm.UserError(f"没有角色「{who}」（可以是 {'、'.join(sorted(names))}）")
        if st.is_mine(spec) or st.VOICE_ID.fullmatch(spec):
            raise zm.UserError("短剧角色只用系统音色（克隆的本人声音不用来给剧中角色配音）")
        try:
            out[who] = st.resolve(spec)
        except ValueError as e:
            raise zm.UserError(str(e)) from None
    return out


def sample_text(c: ds.Character | None, name: str, given: str | None) -> str:
    if given:
        return given.strip()
    if c and c.items.get("试音台词"):
        return c.items["试音台词"]
    return b.SAMPLE_LINE.format(name=name)


def cmd_voices(a) -> int:
    series = series_of(a)
    chars = series.characters()
    names = set(chars) | {ds.NARRATOR}
    s = b.load_settings(series)
    voices = s.setdefault("voices", {})
    led = b.ledger(series)
    if a.try_:
        return voices_try(series, led, a)
    sets = parse_sets(a.set, names)
    for who, (m, v) in sets.items():
        old = voices.get(who) or {}
        if (old.get("model"), old.get("voice")) != (m, v):
            voices[who] = {"model": m, "voice": v}
    if sets:
        b.save_settings(series, s)
    print("角色音色（之后所有集都用同一个；动态镜头带「声音样本」，让 Seedance 照着这个声音说话）：")
    todo = []
    for who in [*chars, ds.NARRATOR]:
        v = voices.get(who)
        c = chars.get(who)
        hint = f"（{c.items.get('声音')}）" if c and c.items.get("声音") else ""
        if not v:
            print(f"  · {who}{hint}：还没选 → --set {who}=模型:音色")
            continue
        line = f"  ✓ {who}：{st.describe(v['model'], v['voice'])}"
        if c:
            text = sample_text(c, who, None)
            fp = sp.fingerprint(v["model"], v["voice"], text)
            ok = c.sample().exists() and v.get("sample") == fp
            line += "，声音样本 " + ("已有" if ok else "要做")
            if not ok:
                todo.append((who, c, v, text, fp))
        print(line)
    if not sets and not todo:
        print("候选音色（先试听再选，--try 模型:音色 可写多次）：")
        for i, (m, v) in enumerate(st.SHORTLIST, 1):
            print(f"  {i}. {st.describe(m, v)} —— {m}:{v}")
        print("  更多音色见 references/镜头提示词.md 末尾的音色表。男女、年龄要和角色对上，主要角色之间声音区分开。")
        return 0
    if not todo:
        print("声音样本都有了，没有调用、没有扣费。")
        return 0
    hi = sum(st.cost(v["model"], len(t)) for _, _, v, t, _ in todo)
    print(f"报价：{len(todo)} 个声音样本（每个约 5 秒）合计约 {sp.money(hi) if hi >= 0.01 else '不到 ¥0.01'}"
          f"（{st.PRICE_DATE} 价格，以实际扣费为准）")
    key = b.need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        return b.not_confirmed(info)
    ff = sr.ffmpeg_exe()
    made = 0
    for who, c, v, text, fp in todo:
        cst = st.cost(v["model"], len(text))
        try:
            sec = st.to_wav(ff, st.synth(v["model"], v["voice"], text, key), c.sample())
        except sp.SpendError as e:
            led.add(b.STEP_SAMPLE, v["model"], 1, cst, e.status, "", fp, f"{who}｜{e}"[:200])
            print(f"  ✗ {who}：{e}")
            continue
        led.add(b.STEP_SAMPLE, v["model"], 1, cst, sp.OK, b.rel(series, c.sample()), fp, f"{who}：{v['voice']}")
        voices[who]["sample"] = fp
        made += 1
        print(f"  ✓ {who}：{c.sample()}（{sec:.1f} 秒）" + ("  ⚠ 不到 2 秒，加长试音台词" if sec < 2 else ""))
    b.save_settings(series, s)
    b.report_spent(key, info, led, made > 0)
    print("请本人逐个听声音样本：之后这个角色在所有集里都是这个声音。换音色：--set 角色=模型:音色 再 --confirm。")
    print("  · 换了音色以后，已经做好的动态镜头还是旧声音，要用新声音得 motion --shot N --retry 重做（收费）。")
    return 0 if made == len(todo) else 1


def voices_try(series: ds.Series, led: sp.Ledger, a) -> int:
    picks = []
    for spec in a.try_:
        try:
            picks.append(st.resolve(spec))
        except ValueError as e:
            raise zm.UserError(str(e)) from None
    text = (a.text or st.SAMPLE_TEXT).strip()
    folder = series.root / TRY_DIR
    todo = []
    for m, v in picks:
        f = folder / f"{zm.safe_name(st.VOICE_MODELS[m][0], 12)}-{v}.wav"
        fp = sp.fingerprint(m, v, text)
        if f.exists() and led.last(fp):
            print(f"  已有：{f}（{st.describe(m, v)}）")
        else:
            todo.append((m, v, f, fp))
    if not todo:
        print("要试听的都已经有了，没有调用、没有扣费。")
        return 0
    hi = sum(st.cost(m, len(text)) for m, *_ in todo)
    print(f"试听句子：{text}")
    print(f"报价：{len(todo)} 个音色合计约 {sp.money(hi) if hi >= 0.01 else '不到 ¥0.01'}（以实际扣费为准）")
    key = b.need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        return b.not_confirmed(info)
    folder.mkdir(exist_ok=True)
    ff = sr.ffmpeg_exe()
    made = 0
    for m, v, f, fp in todo:
        c = st.cost(m, len(text))
        try:
            st.to_wav(ff, st.synth(m, v, text, key), f)
        except sp.SpendError as e:
            led.add(b.STEP_SAMPLE, m, 1, c, e.status, "", fp, f"试听 {v}｜{e}"[:200])
            print(f"  ✗ {st.describe(m, v)}：{e}")
            continue
        led.add(b.STEP_SAMPLE, m, 1, c, sp.OK, b.rel(series, f), fp, f"试听 {v}")
        made += 1
        print(f"  ✓ {f}（{st.describe(m, v)}）")
    b.report_spent(key, info, led, made > 0)
    print("请本人听完给每个角色选一个：voices 剧 --set 角色=模型:音色 …")
    return 0 if made else 1


# ---------------------------------------------------------------- tts

def cmd_tts(a) -> int:
    series = series_of(a)
    ep_dir = episode_of(a, series)
    _, shots = load(series, ep_dir)
    if blocked(series, shots, "配音"):
        return 1
    led = b.ledger(series)
    jobs, nov = b.tts_jobs(series, ep_dir, shots)
    if nov:
        print(f"{'、'.join(nov)} 还没选音色：先 voices 剧 --set 角色=模型:音色（没有调用、没有扣费）。")
        return 1
    uniq = list({j["fp"]: j for j in jobs}.values())
    todo = [j for j in uniq if not j["path"].exists()]
    print(f"{ep_dir.name}：要配音 {len(uniq)} 句（图片镜头的台词和旁白、动态镜头的旁白）；已有 {len(uniq) - len(todo)} 句")
    if not todo:
        print("配音都有了，没有调用、没有扣费。")
        return 0
    rows = led.rows()
    for j in todo:
        r = b.last_timeout(rows, j["fp"])
        if r and not a.retry:
            return b.timeout_stop(r, f"「{j['line'].say[:16]}」的配音")
    hi = sum(st.cost(j["model"], len(j["line"].say)) for j in todo)
    print(f"报价：{sum(len(j['line'].say) for j in todo)} 字，合计约 {sp.money(hi) if hi >= 0.01 else '不到 ¥0.01'}"
          f"（{st.PRICE_DATE} 价格，以实际扣费为准）")
    key = b.need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        return b.not_confirmed(info)
    (ep_dir / b.TTS_DIR).mkdir(exist_ok=True)
    ff = sr.ffmpeg_exe()

    def one(j):
        try:
            return j, st.to_wav(ff, st.synth(j["model"], j["voice"], j["line"].say, key), j["path"]), None
        except sp.SpendError as e:
            return j, 0.0, e

    made, fails, timeouts = 0, 0, 0
    with ThreadPoolExecutor(max_workers=4) as ex:
        for j, sec, err in ex.map(one, todo):
            c = st.cost(j["model"], len(j["line"].say))
            note = f"{b.tag(j['shot'].no)} {j['line'].who}：{j['line'].say[:30]}"
            if err:
                led.add(b.STEP_TTS, j["model"], 1, c, err.status, "", j["fp"], f"{note}｜{err}"[:200])
                print(f"  ✗ {note}：{err}")
                fails += 1
                timeouts += err.status == sp.TIMEOUT
                continue
            led.add(b.STEP_TTS, j["model"], 1, c, sp.OK, b.rel(series, j["path"]), j["fp"], note)
            made += 1
            print(f"  ✓ {sec:4.1f} 秒  {note}", flush=True)
    b.report_spent(key, info, led, made > 0)
    if fails:
        print(f"有 {fails} 句没配好。" + ("超时的可能已经扣费，请本人看使用日志后决定是否 --retry。" if timeouts
                                      else "原命令再跑一次只补没配好的。"))
        return 1
    print("配音完成。")
    return 0


# ---------------------------------------------------------------- motion

def cmd_motion(a) -> int:
    series = series_of(a)
    ep_dir = episode_of(a, series)
    _, shots = load(series, ep_dir)
    picked = pick(shots, a.shot)
    chosen = [s for s in picked if s.kind == ds.MOTION]
    if a.shot and len(chosen) < len(picked):
        print(f"  · {'、'.join(b.tag(s.no) for s in picked if s.kind != ds.MOTION)} 是图片镜头，不做动态"
              "（要它动起来，把剧本里的「｜图片」改成「｜动态」）")
    if not chosen:
        print("没有要做的动态镜头，没有调用、没有扣费。")
        return 0
    if blocked(series, shots, "做动态镜头", chosen):
        return 1
    led = b.ledger(series)
    wait = b.pending(led, b.STEP_MOTION)
    if wait:
        print(f"有 {len(wait)} 段动态镜头已经提交、还没取回：先 resume 接着等（不会重新扣费），再做别的。")
        return 2
    chars = series.characters()
    rows = led.rows()
    jobs, have, stale, nokey, nosmp = [], 0, [], [], set()
    for sh in chosen:
        if not b.key_path(ep_dir, sh.no).exists():
            nokey.append(sh.no)
            continue
        j = b.motion_job(series, chars, ep_dir, sh, a.res)
        nosmp.update(j["no_sample"])
        if dm.clip_ok(j["clip"]) and not a.retry:
            have += 1
            if not b.ok_current(rows, b.STEP_MOTION, b.rel(series, j["clip"]), j["fp"]):
                stale.append(sh.no)
            continue
        r = b.last_timeout(rows, j["fp"])
        if r and not a.retry:
            return b.timeout_stop(r, f"{b.tag(sh.no)} 的动态镜头")
        jobs.append(j)
    if nokey:
        print(f"✗ {'、'.join(b.tag(n) for n in nokey)} 还没有关键帧：动态镜头以关键帧为画面，"
              f"先 keys --shot {' '.join(map(str, nokey))}（没有调用、没有扣费）。")
        return 1
    if nosmp and jobs:
        print(f"✗ {'、'.join(sorted(nosmp))} 还没有声音样本：不带样本，每个镜头里的声音会不一样。"
              "先 voices 选音色、做声音样本（没有调用、没有扣费）。")
        return 1
    if have:
        print(f"已有 {have} 段动态镜头，不重做（要重做某几段：--shot N --retry，收费）。")
    if stale:
        print(f"  · {'、'.join(b.tag(n) for n in stale)} 的关键帧、台词、声音样本或画面描述改过，动态镜头还是旧的；"
              f"要按新的重做：--shot {' '.join(map(str, stale))} --retry")
    if not jobs:
        print("没有要做的动态镜头，没有调用、没有扣费。下一步：verify 核对台词（可选），render 合成。")
        return 0
    if not any(dm.clip_ok(b.clip_path(ep_dir, s.no)) for s in shots) and len(jobs) > 1 and not a.shot and not a.all:
        jobs = jobs[:1]
        print("这一集第一次做动态镜头：先做 1 段样片，本人看过人物、口型、声音对不对再做其余的"
              "（再跑一次同样的命令；确定一次做完加 --all）。")
    hi = sum(sd.price_hi(j["seconds"], a.res) for j in jobs)
    print(f"报价（{sd.MODELS[sd.MODEL][0]}，{a.res}，{sd.PRICE_DATE} 价格，按偏高估，以实际扣费为准）：")
    for j in jobs:
        print(f"  {b.tag(j['shot'].no)} {j['seconds']} 秒 ≈ ¥{sd.price_hi(j['seconds'], a.res):.2f}")
    print(f"  合计约 {sp.money(hi)}；一段一般 2–4 分钟，同时做 {dm.WORKERS} 段。生成失败的不扣费。")
    key = b.need_key()
    info = sp.account(sp.BASE_URL, key)
    if info and info["balance"] < sd.HOLD_PER_TASK * min(len(jobs), dm.WORKERS):
        print(f"  ⚠ 平台对每段在跑的动态镜头先预扣约 ¥{sd.HOLD_PER_TASK:.0f}（做完按实际结算），"
              "余额不够时会提交失败（不扣费），可以先充值或一次少做几段（--shot N）")
    if not a.confirm:
        return b.not_confirmed(info)
    if not sp.check(hi, True, info):
        return 0
    for j in jobs:
        if j["clip"].exists():
            j["clip"].rename(zm.unique(j["clip"].with_name(j["clip"].stem + "-旧" + j["clip"].suffix)))
    count = dm.run(series, led, jobs, a.res, key)
    b.report_spent(key, info, led, count["成功"] > 0)
    print("结果：" + "，".join(f"{k} {v}" for k, v in count.items() if v))
    if count["成功"]:
        print("请本人逐段看：人物和关键帧是不是同一个人、口型和声音对不对、有没有多出来的话或怪声。"
              "不对的改剧本后 --shot N --retry（收费）。verify 可以把每段说的话转成文字和剧本对照。")
    if count["还在生成"] or count["下载失败"]:
        print("没取回的已经记账，稍后 resume 接着等 / 下载，不会重新扣费。")
        return 2
    return 1 if count["失败"] else 0


# ---------------------------------------------------------------- verify

VERIFY_FILE = "台词核对.json"


def asr(wav: Path, key: str) -> str:
    data = base64.b64encode(wav.read_bytes()).decode()
    d = sp._post("/chat/completions", {"model": b.ASR_MODEL, "messages": [{"role": "user", "content": [
        {"type": "input_audio", "input_audio": {"data": data, "format": "wav"}}]}]}, key, timeout=120)
    c = ((d.get("choices") or [{}])[0].get("message") or {}).get("content") or ""
    if isinstance(c, list):
        c = "".join(x.get("text", "") for x in c if isinstance(x, dict))
    return c.strip()


def compare(want: str, got: str) -> tuple[float, list[str]]:
    w, g = ds.clean(want), ds.clean(got)
    m = difflib.SequenceMatcher(None, w, g, autojunk=False)
    diffs = []
    for op, i1, i2, j1, j2 in m.get_opcodes():
        if op == "replace":
            diffs.append(f"剧本「{w[i1:i2]}」→ 听到「{g[j1:j2]}」")
        elif op == "delete":
            diffs.append(f"少了「{w[i1:i2]}」")
        elif op == "insert":
            diffs.append(f"多了「{g[j1:j2]}」")
    return m.ratio(), diffs


def cmd_verify(a) -> int:
    series = series_of(a)
    ep_dir = episode_of(a, series)
    _, shots = load(series, ep_dir)
    shots = [s for s in pick(shots, a.shot) if s.kind == ds.MOTION and s.talk and not s.mute]
    have = [s for s in shots if dm.clip_ok(b.clip_path(ep_dir, s.no))]
    if not have:
        print("没有做好的、带台词的动态镜头，没有可核对的。")
        return 0
    cache_f = ep_dir / VERIFY_FILE
    try:
        cache = json.loads(cache_f.read_text(encoding="utf-8")) if cache_f.exists() else {}
    except ValueError:
        cache = {}
    ids = {s.no: zv.image_id(str(b.clip_path(ep_dir, s.no))) for s in have}
    todo = [s for s in have if ids[s.no] not in cache]
    led = b.ledger(series)
    key, info = None, None
    if todo:
        hi = len(todo) * b.ASR_PRICE
        print(f"报价：转写 {len(todo)} 段 × ¥{b.ASR_PRICE:.2f} = {sp.money(hi)}（{b.ASR_MODEL}，以实际扣费为准）；"
              f"已经核对过的 {len(have) - len(todo)} 段不再收费")
        key = b.need_key()
        info = sp.account(sp.BASE_URL, key)
        if not a.confirm:
            return b.not_confirmed(info)
        ff = sr.ffmpeg_exe()

        def one(sh):
            with sr.work_tmp() as tmp:
                wav = tmp / "a.wav"
                dr.to_pcm(ff, b.clip_path(ep_dir, sh.no), wav, norm=False)
                try:
                    return sh, asr(wav, key), None
                except sp.SpendError as e:
                    return sh, "", e

        with ThreadPoolExecutor(max_workers=3) as ex:
            for sh, text, err in ex.map(one, todo):
                fp = sp.fingerprint(b.ASR_MODEL, ids[sh.no])
                if err:
                    led.add(b.STEP_VERIFY, b.ASR_MODEL, 1, b.ASR_PRICE, err.status, "", fp, f"{b.tag(sh.no)}｜{err}"[:200])
                    print(f"  ✗ {b.tag(sh.no)}：{err}")
                    continue
                led.add(b.STEP_VERIFY, b.ASR_MODEL, 1, b.ASR_PRICE, sp.OK, "", fp, b.tag(sh.no))
                cache[ids[sh.no]] = text
        cache_f.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
    bad = 0
    print("逐段对照（剧本 vs 转写；转写本身也会错，人名常被写成同音字，有出入的请本人听一遍）：")
    for sh in have:
        got = cache.get(ids[sh.no])
        if got is None:
            continue
        want = "".join(x.say for x in sh.talk)
        ratio, diffs = compare(want, got)
        if ratio >= 0.95 and not diffs:
            print(f"  ✓ {b.tag(sh.no)}：一字不差")
            continue
        mark = "✓" if ratio >= 0.9 else "⚠"
        bad += mark == "⚠"
        print(f"  {mark} {b.tag(sh.no)}：相似度 {ratio:.0%}；" + "；".join(diffs[:6]))
        print(f"      听到：{got[:80]}")
    if key:
        b.report_spent(key, info, led, bool(todo))
    if bad:
        print(f"{bad} 段出入较大：听一下，真说错了就 motion --shot N --retry 重做（收费）；"
              "只是转写写错了就不用管。")
        return 1
    print("台词核对完了。下一步：render 合成。")
    return 0


# ---------------------------------------------------------------- bgm

def cmd_bgm(a) -> int:
    series = series_of(a)
    led = b.ledger(series)
    s = b.load_settings(series)
    if a.use:
        p = Path(a.use).expanduser()
        p = p if p.is_absolute() else (series.root / a.use if (series.root / a.use).exists() else p.resolve())
        if not p.is_file() or p.suffix.lower() not in AUDIO_EXT:
            raise zm.UserError(f"找不到音乐文件：{a.use}")
        s["bgm"] = b.rel(series, p) if p.resolve().is_relative_to(series.root.resolve()) else str(p.resolve())
        b.save_settings(series, s)
        print(f"✓ 之后 render 默认用这首配乐：{p}（自己的音乐请确认有权使用）")
        return 0
    if b.pending(led, b.STEP_BGM):
        print("上次的配乐还在生成：resume 接着等（不会重新扣费）。")
        return 2
    prompt = (a.prompt or series.items.get("配乐") or DEFAULT_BGM).strip()
    fp = sp.fingerprint(sm.MODEL, prompt)
    last = led.last(fp)
    if last and last.get("状态") == sp.OK and not a.retry:
        print(f"这段描述已经生成过：{last.get('文件')}。要再生成一次加 --retry（收费）；换一首：bgm --use 文件。")
        return 0
    if last and last.get("状态") == sp.TIMEOUT and not a.retry:
        return b.timeout_stop(last, "配乐")
    print(f"配乐描述：{prompt}")
    print(f"报价：一次出 {sm.CLIPS} 首纯音乐 × ¥{sm.PRICE_PER_CLIP:.2f} = ¥{sm.PRICE:.2f}"
          f"（{sm.PRICE_DATE} 价格，以实际扣费为准），大约 1–3 分钟；整部剧可以共用")
    print("  · 有自己的音乐可以不花这笔钱：bgm --use 音乐文件（用自己有权使用的）")
    key = b.need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        return b.not_confirmed(info)
    if not sp.check(sm.PRICE, True, info):
        return 0
    try:
        tid = sm.submit(prompt, key)
    except sp.SpendError as e:
        led.add(b.STEP_BGM, sm.MODEL, 1, sm.PRICE, e.status, "", fp, str(e)[:200])
        print(f"✗ 提交{e.status}：{e}")
        return 1
    led.add(b.STEP_BGM, sm.MODEL, 1, sm.PRICE, zv.SUBMITTED, "", fp,
            json.dumps({"task": tid, "prompt": prompt}, ensure_ascii=False))
    print("  已提交（已记账；中途断了运行 resume 接着等，不会重新扣费）")
    return finish_bgm(series, led, b.pending(led, b.STEP_BGM)[-1], key, info)


def finish_bgm(series: ds.Series, led: sp.Ledger, row: dict, key: str, info: dict | None) -> int:
    tid = row["_note"]["task"]
    print(f"等配乐生成（每 10 秒查一次，最多等 {WAIT_BGM // 60} 分钟）…", flush=True)
    try:
        t = sm.wait(tid, key, WAIT_BGM)
    except sp.SpendError as e:
        print(f"✗ {e}")
        return 1
    if any(b.parse_note(r.get("说明", "")).get("task") == tid and r.get("状态") != zv.SUBMITTED
           for r in b.task_rows(led, b.STEP_BGM)):
        print("这个任务已经有结果了（别的窗口记过），见 costs.csv。")
        return 0
    if t.get("status") == "FAILURE":
        led.add(b.STEP_BGM, sm.MODEL, 1, float(row.get("单价") or 0), sp.FAILED, "", row["指纹"],
                json.dumps({"task": tid, "reason": str(t.get("fail_reason"))[:200]}, ensure_ascii=False))
        print(f"✗ 生成失败：{t.get('fail_reason') or '没有给出原因'}。失败的一般会退回预扣费用，请到使用日志核对。")
        return 1
    clips = sm.clips_of(t)
    if not clips:
        print("还没生成完。任务已记账，过一两分钟运行 resume 接着等，不会重新扣费。")
        return 2
    folder = series.root / MUSIC_DIR
    folder.mkdir(exist_ok=True)
    files = []
    print("生成好了，下载中（音乐文件有时下得慢，几分钟都正常，别关窗口）…", flush=True)
    for i, c in enumerate(clips, 1):
        f = zm.unique(folder / f"配乐-{dt.datetime.now():%m%d}-{i}.mp3")
        try:
            zv.download(c["audio_url"], f)
        except OSError as e:
            print(f"✗ 第 {i} 首{e}。运行 resume 再下载（不扣费）")
            continue
        files.append(f)
        print(f"  ✓ {f}（{c.get('title') or ''}）")
    if len(files) < len(clips):  # 记了成功就续不了，没下全的这次不算
        for f in files:
            f.unlink(missing_ok=True)
        return 1
    led.add(b.STEP_BGM, sm.MODEL, 1, float(row.get("单价") or 0), sp.OK,
            ";".join(b.rel(series, f) for f in files), row["指纹"], json.dumps({"task": tid}, ensure_ascii=False))
    s = b.load_settings(series)
    s["bgm"] = b.rel(series, files[0])
    b.save_settings(series, s)
    if info is not None:
        b.report_spent(key, info, led, True)
    print(f"请本人两首都听一下；默认用第 1 首。换第 2 首：bgm --use \"{files[-1]}\"。")
    return 0


# ---------------------------------------------------------------- render

def find_bgm(series: ds.Series, given: str | None) -> Path | None:
    if given in ("无", "none", "no"):
        return None
    v = given or b.load_settings(series).get("bgm")
    if not v:
        return None
    p = Path(v).expanduser()
    p = p if p.is_absolute() else series.root / v
    if not p.is_file():
        if given:
            raise zm.UserError(f"找不到配乐文件：{given}")
        print(f"  ⚠ 设置里的配乐 {v} 找不到了，这次不加配乐")
        return None
    return p


def ep_label(ep_dir: Path, title: str) -> str:
    rest = title[len(ep_dir.name):].lstrip("：: ") if title.startswith(ep_dir.name) else title
    return f"{ep_dir.name}「{rest}」" if rest else ep_dir.name


def out_path(ep_dir: Path, title: str) -> Path:
    tail = title.split("：")[-1].strip() if "：" in title else ""
    name = ep_dir.name + (f"-{zm.safe_name(tail, 20)}" if tail else "")
    return ep_dir / b.OUT_DIR / f"{name}.mp4"


def cmd_render(a) -> int:
    series = series_of(a)
    ep_dir = episode_of(a, series)
    title, shots = load(series, ep_dir)
    if blocked(series, shots, "合成"):
        return 1
    s = b.load_settings(series)
    missing, tts = dc.plan(series, ep_dir, shots, s)
    if missing:
        print("还缺这些，补齐再合成（合成本身不花钱）：")
        for m in missing:
            print(f"  ✗ {m}")
        return 1
    bgm = find_bgm(series, a.bgm)
    out = out_path(ep_dir, title)
    out.parent.mkdir(exist_ok=True)
    print(f"合成 {ep_dir.name}（{len(shots)} 个镜头，{'1080p' if a.hd else '720p'}，"
          f"{'配乐 ' + bgm.name if bgm else '不加配乐'}）…", flush=True)
    try:
        r = dc.build(series, ep_dir, title, shots, tts, a.hd, bgm, out, say=lambda m: print(m, flush=True))
    except dr.RenderError as e:
        raise zm.UserError(str(e)) from None
    for w in r["warns"]:
        print(f"  ⚠ {w}")
    rendered = s.setdefault("rendered", {})
    rendered[ep_dir.name] = {"file": b.rel(series, out), "bgm": b.rel(series, bgm) if bgm and
                             bgm.resolve().is_relative_to(series.root.resolve()) else (str(bgm) if bgm else ""),
                             "seconds": round(r["total"], 1), "at": f"{dt.datetime.now():%Y-%m-%d %H:%M}"}
    b.save_settings(series, s)
    print(f"✓ 成片：{out}（{r['total']:.1f} 秒，{r['cues']} 条字幕；左上角有「AI 生成内容」标识）")
    print(f"  字幕文件：{out.with_name('字幕.srt')}；封面截帧：{out.with_suffix('.jpg')}")
    print("请本人完整看一遍：字幕和声音对得上、人物前后是同一个人、没有怪声。之后 checklist 写发布说明。")
    return 0


# ---------------------------------------------------------------- resume / status / checklist

def cmd_resume(a) -> int:
    series = series_of(a)
    led = b.ledger(series)
    motion = b.pending(led, b.STEP_MOTION)
    music = b.pending(led, b.STEP_BGM)
    if not motion and not music:
        print("没有还在生成的任务。")
        return 0
    key = b.need_key()
    code = 0
    if motion:
        count = dm.resume(series, led, key)
        print("动态镜头：" + "，".join(f"{k} {v}" for k, v in count.items() if v))
        if count["还在生成"] or count["下载失败"]:
            code = 2
        elif count["失败"]:
            code = 1
    for r in music:
        print(f"配乐任务（{r['时间']} 提交）")
        code = max(code, finish_bgm(series, led, r, key, None))
    return code


def amount(r: dict) -> float:
    try:
        return float(r.get("金额") or 0)
    except ValueError:
        return 0.0


def cmd_status(a) -> int:
    series = series_of(a)
    s = b.load_settings(series)
    chars = series.characters()
    voices = s.get("voices") or {}
    print(f"剧集：{series.title}（{series.style}，{series.ratio}）  {series.root}")
    for name, c in chars.items():
        looks = [None, *c.looks]
        imgs = sum(c.image(lk) is not None for lk in looks)
        v = voices.get(name)
        print(f"  {'✓' if imgs and v and c.sample().exists() else '·'} {name}：定妆照 {imgs}/{len(looks)}，"
              + (f"音色 {st.describe(v['model'], v['voice'])}，声音样本{'有' if c.sample().exists() else '没有'}"
                 if v else "还没选音色"))
    if ds.NARRATOR in voices:
        print(f"  ✓ 旁白：{st.describe(voices[ds.NARRATOR]['model'], voices[ds.NARRATOR]['voice'])}")
    print(f"  · 配乐：{s.get('bgm') or '没有（可选）'}")
    eps = [series.episode_dir(a.ep)] if a.ep else series.episodes()
    for ep_dir in eps:
        if not (ep_dir / ds.SCRIPT).exists():
            print(f"  {ep_dir.name}：还没有剧本")
            continue
        title, shots = load(series, ep_dir)
        mot = [x for x in shots if x.kind == ds.MOTION]
        keys = sum(b.key_path(ep_dir, x.no).exists() for x in shots)
        clips = sum(dm.clip_ok(b.clip_path(ep_dir, x.no)) for x in mot)
        jobs, _ = b.tts_jobs(series, ep_dir, shots, s)
        tts = sum(j["path"].exists() for j in jobs)
        done = (s.get("rendered") or {}).get(ep_dir.name)
        print(f"  {ep_label(ep_dir, title)}：关键帧 {keys}/{len(shots)}，动态镜头 {clips}/{len(mot)}，配音 {tts}/{len(jobs)}"
              + (f"，成片 {done['file']}（{done['seconds']} 秒）" if done and (series.root / done["file"]).exists()
                 else "，还没合成"))
    led = b.ledger(series)
    for step in (b.STEP_MOTION, b.STEP_BGM):
        n = len(b.pending(led, step))
        if n:
            print(f"  · {step}：{n} 个任务还在生成 → resume")
    rows = [r for r in led.rows() if r.get("技能") == b.SKILL]
    if rows:
        ok = sum(amount(r) for r in rows if r.get("状态") == sp.OK)
        to = sum(amount(r) for r in rows if r.get("状态") == sp.TIMEOUT)
        by: dict[str, float] = {}
        for r in rows:
            if r.get("状态") == sp.OK:
                by[r["步骤"]] = by.get(r["步骤"], 0) + amount(r)
        print(f"  记账合计 {sp.money(ok)}（" + "、".join(f"{k} {sp.money(v)}" for k, v in by.items()) + "）"
              + (f"；另有超时可能已扣 {sp.money(to)}" if to else "") + f"，明细 {led.path}")
    return 0


def cmd_checklist(a) -> int:
    series = series_of(a)
    ep_dir = episode_of(a, series)
    title, shots = load(series, ep_dir)
    done = (b.load_settings(series).get("rendered") or {}).get(ep_dir.name)
    if not done or not (series.root / done["file"]).exists():
        raise zm.UserError(f"{ep_dir.name} 还没有成片，先 render")
    out = series.root / done["file"]
    led = b.ledger(series)
    made = {f for r in led.rows() if r.get("状态") == sp.OK for f in (r.get("文件") or "").split(";") if f}
    bgm = done.get("bgm") or ""
    ai = ["人物和画面是 AI 生成的（定妆照、关键帧）",
          "会动的镜头是 AI 生成的视频，人物的声音也是 AI 生成的",
          "旁白和部分台词是 AI 合成的配音"]
    if bgm and bgm in made:
        ai.append("配乐是 AI 生成的")
    lines = [x.show for sh in shots for x in sh.lines]
    intro = "".join(lines[:2])[:60]
    md = [f"# 发布说明：{series.title} {ep_label(ep_dir, title)}", "",
          "视频是本机合成的，发不发、发哪里由本人决定；这里只是建议。", "",
          "## 文件", "",
          f"- 成片：{b.rel(series, out)}（{done['seconds']} 秒，{series.ratio}）",
          f"- 字幕：{b.rel(series, out.with_name('字幕.srt'))}（视频里已经烧了字幕，平台要单独上传时才用）",
          f"- 封面：{b.rel(series, out.with_suffix('.jpg'))} 是自动截的一帧，建议换成一张人物表情最强的关键帧，加上剧名", "",
          "## 标题和简介（可改）", "",
          f"- 标题：{series.title}｜{title}" if title else f"- 标题：{series.title}",
          f"- 简介：{intro}…", "",
          "## AI 生成内容声明（必须）", ""]
    md += [f"- {x}。" for x in ai]
    md += ["- 成片左上角已经有「AI 生成内容」标识，不要裁掉。",
           "- 发布时勾选「内容由 AI 生成」（抖音、视频号、小红书、快手都有，在发布页的声明 / 标签里），简介里也写一句。", "",
           "## 发之前", "",
           "- [ ] 完整看一遍：人物前后是同一个人，字幕和声音对得上，没有念错的字、多出来的话和怪声",
           "- [ ] 剧情里没有真实人物、真实品牌、真实机构的名字，没有影射具体的人",
           "- [ ] 没有暴力血腥、低俗擦边、违法内容；涉及医疗、法律、投资的情节不当成真实建议",
           "- [ ] 不冒充真人：角色是虚构的动画人物，不要说成真人真事"]
    if bgm and bgm not in made:
        md.append("- [ ] 配乐有权使用（自己的音乐要确认版权）")
    md += ["- [ ] 多集连载：标题里带集数，简介里写上一集 / 下一集", ""]
    f = out.with_name("发布说明.md")
    f.write_text("\n".join(md), encoding="utf-8")
    print(f"✓ 发布说明：{f}")
    print("  提醒：短剧全是 AI 生成的，发布时一定要按平台要求勾选「AI 生成内容」。")
    return 0


# ---------------------------------------------------------------- 入口

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="drama.py", description="AI 动画短剧：多集连续、角色复用")
    sub = p.add_subparsers(dest="command", required=True)

    def cmd(name: str, help_: str, ep: bool = False, spend: bool = False) -> argparse.ArgumentParser:
        q = sub.add_parser(name, help=help_)
        q.add_argument("series", help="剧集文件夹（或它里面的任意文件）")
        if ep:
            q.add_argument("ep", nargs="?", help="第几集：1、01 或 第01集（在集文件夹里运行可以不写）")
        if spend:
            q.add_argument("--confirm", action="store_true", help="本人同意报价后才加")
            q.add_argument("--retry", action="store_true", help="重做已有的 / 上次超时的（本人确认后）")
        return q

    sub.add_parser("doctor", help="检查环境、密钥、余额、价格")
    q = sub.add_parser("init", help="建剧集文件夹和模板")
    q.add_argument("title", help="剧名")
    q.add_argument("--style", default="国漫", help=f"画风：{'、'.join(ds.STYLES)}（默认国漫）")
    q.add_argument("--ratio", default="9:16", help="9:16（默认）或 16:9")
    q.add_argument("--dir", default=".", help="放在哪个文件夹下（默认当前文件夹）")
    q = cmd("cast", "定妆照（收费）；--use 用自己的图", spend=True)
    q.add_argument("--role", help="只做这个角色")
    q.add_argument("--look", help="这个角色的某套造型（角色.md 里的「造型 名称」）")
    q.add_argument("--use", help="用本人提供的图当定妆照（不花钱；不能是真人照片）")
    q = cmd("check", "核对剧本、估时长和费用（不花钱）", ep=True)
    q.add_argument("--res", default="480p", choices=sd.RESOLUTIONS, help="动态镜头清晰度，默认 480p")
    q = cmd("keys", "关键帧（收费）", ep=True, spend=True)
    q.add_argument("--shot", type=int, nargs="+", help="只出这几个镜头")
    q.add_argument("--all", action="store_true", help="第一次也一次出完，不先出样张")
    q = cmd("voices", "选音色、做声音样本（收费，几分钱）")
    q.add_argument("--set", action="append", help="角色=模型:音色，可写多次")
    q.add_argument("--try", dest="try_", action="append", help="试听 模型:音色，可写多次")
    q.add_argument("--text", help="试听用的句子")
    q.add_argument("--confirm", action="store_true")
    cmd("tts", "配音（收费）", ep=True, spend=True)
    q = cmd("motion", "动态镜头（Seedance，收费）", ep=True, spend=True)
    q.add_argument("--shot", type=int, nargs="+", help="只做这几个镜头")
    q.add_argument("--all", action="store_true", help="第一次也一次做完，不先做样片")
    q.add_argument("--res", default="480p", choices=sd.RESOLUTIONS, help="清晰度，默认 480p（720p 贵一倍多）")
    q = cmd("verify", "转写动态镜头的声音、和剧本对照（收费，几毛钱）", ep=True)
    q.add_argument("--shot", type=int, nargs="+")
    q.add_argument("--confirm", action="store_true")
    q = cmd("bgm", "配乐（收费）或用自己的音乐", spend=True)
    q.add_argument("--prompt", help="想要什么样的配乐")
    q.add_argument("--use", help="用自己的音乐文件（不花钱）")
    q = cmd("render", "合成成片（本机，不花钱）", ep=True)
    q.add_argument("--hd", action="store_true", help="出 1080p（默认 720p）")
    q.add_argument("--bgm", help="这次用的配乐文件；写「无」不加")
    cmd("resume", "接着等没完成的动态镜头 / 配乐")
    cmd("status", "做到哪一步、花了多少", ep=True)
    cmd("checklist", "写发布说明", ep=True)
    return p


def lock_dir(a) -> Path | None:
    """加了 --confirm 的收费命令锁住剧集文件夹；resume 也锁（会取回、记账）。"""
    if a.command not in ("resume",) and not getattr(a, "confirm", False):
        return None
    if not getattr(a, "series", None):
        return None
    return series_of(a).root


@contextmanager
def single_run(folder: Path | None):
    """同一部剧同时只跑一个收费命令，免得重复提交、重复扣费。系统文件锁，进程退出自动释放。"""
    if folder is None:
        yield
        return
    f = open(folder / ".short-drama.lock", "a+b")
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
        raise zm.UserError("这部剧上一个收费命令还在运行。等它结束、看完它的输出再决定要不要再跑；"
                           "这次没有调用、没有扣费。") from None
    try:
        yield
    finally:
        f.close()


def main(argv: list[str] | None = None) -> int:
    b.setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "init": cmd_init, "cast": cmd_cast, "check": cmd_check, "keys": cmd_keys,
          "voices": cmd_voices, "tts": cmd_tts, "motion": cmd_motion, "verify": cmd_verify, "bgm": cmd_bgm,
          "render": cmd_render, "resume": cmd_resume, "status": cmd_status, "checklist": cmd_checklist}[a.command]
    try:
        with single_run(lock_dir(a)):
            return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\n已中断。已提交的动态镜头 / 配乐记在 costs.csv，运行 resume 接着等，不会重复扣费。", file=sys.stderr)
        return 130


if __name__ == "__main__":
    sys.exit(main())
