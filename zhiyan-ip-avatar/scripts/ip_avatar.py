#!/usr/bin/env python3
"""zhiyan-ip-avatar：用本人照片做卡通形象（头像 + 表情动作图），定稿写进 IP档案/visual.json。

子命令：
  doctor            检查密钥、余额、IP 档案、照片
  new               建 IP档案/形象/ 和 形象.md
  check             核对 形象.md 和照片，不花钱
  make              出卡通头像（收费）：不加 --confirm 只报价；第一次只出 1 张样张
  pick 编号         定稿：写进 visual.json 的 avatar（头像）和 character（别的技能 AI 出图时的参考图）
  pose              用定稿出表情动作图（收费），风格和长相跟定稿一致
  sheet             把定稿和表情动作图拼成一张「形象一览.png」
  status            做到哪一步、花了多少
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import shutil
import sys
import time
from contextlib import contextmanager
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_media as zm  # noqa: E402
import zy_spend as sp  # noqa: E402
import zy_video as zv  # noqa: E402

SKILL = "zhiyan-ip-avatar"
DIR = "形象"
SPEC = "形象.md"
PHOTOS, DRAFTS, POSES = "照片", "草稿", "表情"
EXTRA_DIR = "多给的"  # 表情动作图上游多给的（请求 1 张返回了几张，按张扣了费），放子文件夹，不进形象一览
FINAL, AVATAR, FINAL_INFO, SHEET = "定稿.jpg", "头像.jpg", "定稿.json", "形象一览.png"
MODEL = "seedream-5.0"  # 带参考图只验证过它
HEAD_SIZE, POSE_SIZE = "2048x2048", "1728x2304"
MAX_PHOTOS = 3
GOOD_SHORT_SIDE = 600

STYLES = {
    "扁平插画": "扁平插画风格，干净的色块和细描边，柔和配色",
    "日系动画": "日系动画风格，清爽的赛璐璐上色，眼睛稍大但不夸张",
    "3D卡通": "3D 卡通渲染风格，像动画电影里的角色，造型圆润，光照柔和",
    "水彩手绘": "水彩手绘插画风格，颜色柔和晕染，有纸张质感",
    "线描": "黑色线描插画风格，线条简洁流畅，只用少量点缀色",
    "Q版": "Q 版卡通风格，大头小身体（约 2 头身），圆润可爱",
}
DEFAULT_STYLE = "扁平插画"
NO_TEXT = "画面里不要出现任何文字、字母、数字、logo、水印，不画工牌、校徽、单位标志"
NOT_PHOTO = "这是卡通插画，不是照片，不要写实"
REALISTIC = re.compile(r"写实|真人|照片风|照片级|摄影|realistic|photo", re.I)
CELEB = re.compile(r"明星|演员|网红|爱豆|偶像|歌手")

SPEC_TEXT = """# 我的形象

<!--
本人确认：照片必须是本人自己的（不是明星、家人、孩子、同事、网图）。Codex 先问本人，本人说「是」之后才填，不能替本人填。
风格：扁平插画 / 日系动画 / 3D卡通 / 水彩手绘 / 线描 / Q版，选一个。不出写实、照片风格。
外貌：用照片时可以不写，只写照片里看不出来、但想画上的（比如「平时戴眼镜」）；不用照片（make --no-photo）就要写全：性别、大概年龄、发型、眼镜、脸型、常穿的衣服。
不画：工牌、校徽、单位标志程序默认不画；还有别的不想画的写在这里。
动作：一行一个「名字：动作」，写清楚画到哪（半身到腰部）、手在哪、什么表情；名字就是表情图的文件名。
-->

## 本人确认

- 照片是本人：【待填写】

## 风格

- 风格：扁平插画
- 补充：

## 外貌

-

## 不画

-

## 动作

- 讲解：半身画到腰部，抬起一只手、食指指向画面左上方，像在指着旁边的标题讲解，自信地微笑
- 看电脑：半身，坐在书桌前看笔记本电脑，身体侧向四分之三，表情专注
- 点赞：半身画到腰部，右手在胸前竖起大拇指，开心地笑
"""


# ---------------------------------------------------------------- 文件和档案

def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def home(a) -> tuple[Path, Path]:
    ws = zm.find_workspace(a.workspace)
    zm.remember_workspace(ws)
    return ws, zm.profile_dir(ws) / DIR


def need_spec(d: Path) -> str:
    f = d / SPEC
    if not f.exists():
        raise zm.UserError(f"还没有 {f}。先运行 new")
    return f.read_text(encoding="utf-8")


def field(block: str | None, label: str) -> str:
    m = re.search(rf"^\s*[-*+]\s*{label}\s*[：:]\s*(.*)$", block or "", re.M)
    v = m.group(1).strip() if m else ""
    return "" if zm.placeholders(v) else v


def items(block: str | None) -> list[str]:
    return [x for x in zm.bullet_items(block) if x and not zm.placeholders(x)]


def norm_style(s: str) -> str:
    k = re.sub(r"\s+", "", s).replace("q版", "Q版").replace("3d", "3D")
    return k if k in STYLES else ""


def parse_spec(md: str) -> dict:
    secs = zm.sections(zm.strip_comments(md))
    sty = zm.find_section(secs, "风格")
    poses = []
    for it in items(zm.find_section(secs, "动作")):
        name, sep, how = re.split(r"([：:])", it, maxsplit=1) if re.search(r"[：:]", it) else (it, "", "")
        poses.append((zm.safe_name(name.strip(), 12), how.strip()))
    return {
        "consent": field(zm.find_section(secs, "本人确认"), "照片是本人"),
        "style_raw": field(sty, "风格"), "style": norm_style(field(sty, "风格")),
        "extra": field(sty, "补充"),
        "looks": items(zm.find_section(secs, "外貌")),
        "avoid": items(zm.find_section(secs, "不画")),
        "poses": poses,
    }


def consent_ok(v: str) -> bool:
    return bool(v) and "是" in v and not re.search(r"不是|否|不确定|别人|朋友|家人", v)


def photos(d: Path) -> list[Path]:
    p = d / PHOTOS
    return sorted(f for f in p.iterdir() if f.is_file() and f.suffix.lower() in zv.IMAGE_EXT) if p.is_dir() else []


def real_name(ws: Path) -> str:
    f = zm.profile_dir(ws) / "profile.md"
    if not f.exists():
        return ""
    m = re.search(r"是否实名[：:]\s*(.+)", zm.strip_comments(f.read_text(encoding="utf-8")))
    return m.group(1).strip() if m and not zm.placeholders(m.group(1)) else ""


def anonymous(ws: Path) -> bool:
    return bool(re.search(r"不实名|匿名", real_name(ws)))


def review(ws: Path, d: Path, spec: dict, no_photo: bool) -> list[tuple[str, str]]:
    """[(✗/⚠/·, 说明)]。"""
    out = []
    if not spec["style"]:
        what = f"「{spec['style_raw']}」不在可选里" if spec["style_raw"] else "没写"
        out.append(("✗", f"风格{what}。可选：{'、'.join(STYLES)}"))
    text = " ".join([spec["style_raw"], spec["extra"], *spec["looks"]])
    if REALISTIC.search(text):
        out.append(("✗", f"写了「{REALISTIC.search(text).group(0)}」：这个技能只出卡通、插画风格，不出写实和照片风格（免得被当成真人照片）"))
    if CELEB.search(text):
        out.append(("✗", f"外貌里写了「{CELEB.search(text).group(0)}」：不要照着明星、网红画，只画本人"))
    if no_photo:
        if not spec["looks"]:
            out.append(("✗", "不用照片时要在「外貌」写全：性别、大概年龄、发型、眼镜、脸型、常穿的衣服"))
        return out
    if not consent_ok(spec["consent"]):
        out.append(("✗", "「照片是本人」还没确认。问本人照片是不是本人自己的，本人说是之后照原话填；"
                          "不是本人的照片不做（明星、家人、孩子、同事、网图都不行）"))
    ps = photos(d)
    if not ps:
        out.append(("✗", f"{d / PHOTOS} 里还没有照片：放 1～3 张本人清楚的正脸或半身照（jpg、png、heic 都行）"))
    for p in ps[:MAX_PHOTOS]:
        try:
            _, info = zv.prepare_image(str(p))
        except zv.ImageError as e:
            out.append(("✗", str(e)))
            continue
        if min(info["orig"]) < GOOD_SHORT_SIDE:
            out.append(("⚠", f"{p.name} 只有 {info['orig'][0]}×{info['orig'][1]}，脸可能不够清楚；最好用原图（短边 {GOOD_SHORT_SIDE} 像素以上）"))
    if len(ps) > MAX_PHOTOS:
        out.append(("⚠", f"照片有 {len(ps)} 张，只用前 {MAX_PHOTOS} 张：{'、'.join(p.name for p in ps[:MAX_PHOTOS])}"))
    if anonymous(ws):
        out.append(("⚠", "IP 档案写的是不实名：照着照片画得太像，熟人还是能认出来。可以改用 Q版、线描这类简化的风格，"
                          "或者不用照片、只写外貌（make --no-photo）"))
    return out


def show(rs: list[tuple[str, str]]) -> bool:
    for m, t in rs:
        print(f"  {m} {t}")
    return not any(m == "✗" for m, _ in rs)


def head_prompt(spec: dict, no_photo: bool) -> str:
    style = STYLES[spec["style"]]
    looks = "；".join(spec["looks"])
    if no_photo:
        who = f"画一个卡通人物形象：{looks}"
    else:
        who = "把参考照片里的这个人画成卡通形象：保留发型、刘海、眼镜、脸型、明显的痣和衣服颜色，让熟人一眼认得出"
        if looks:
            who += f"；另外：{looks}"
    parts = [style, who]
    if spec["extra"]:
        parts.append(spec["extra"])
    avoid = f"，也不画{'、'.join(spec['avoid'])}" if spec["avoid"] else ""
    parts += [NOT_PHOTO, "胸像，正面，微笑，人物居中，头顶和两边留出一些空白（头像会被裁成圆形），纯色浅色背景", NO_TEXT + avoid]
    return "。".join(parts) + "。"


def pose_prompt(style: str, how: str, avoid: list[str]) -> str:
    extra = f"，也不画{'、'.join(avoid)}" if avoid else ""
    return (f"参考图是一个卡通形象。画同一个角色：长相、发型、眼镜、衣服、画风、配色都和参考图一致。{STYLES.get(style, '')}。"
            f"动作：{how}。人物和手完整画在画面里，不要裁掉；纯色浅色背景。{NOT_PHOTO}。{NO_TEXT}{extra}。")


# ---------------------------------------------------------------- 出图（收费）

def next_file(folder: Path, stem: str, ext: str) -> Path:
    k = 1
    while any((folder / f"{stem}-{k:02d}{e}").exists() for e in (".jpg", ".png", ".webp")):
        k += 1
    return folder / f"{stem}-{k:02d}{ext}"


def quote(jobs: list[dict], a) -> tuple[float, str, dict | None] | None:
    """报价；没加 --confirm 时到此为止（返回 None）。"""
    unit, src = sp.unit_price(MODEL)
    if unit is None:
        raise zm.UserError(f"查不到 {MODEL} 的价格，稍后再试")
    eta = "约 1 分钟"
    print(f"报价：{len(jobs)} 张 × {sp.money(unit)}（{MODEL}，{src}）= {sp.money(unit * len(jobs))}，每张{eta}")
    key = sp.resolve_key()
    if not key:
        raise zm.UserError("没找到 Hopkit 密钥：在 Hopkit 控制台建一个，按技能说明配置好再来")
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        if info:
            where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
            print(f"  {where}约 {sp.money(info['balance'])}")
        print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return None
    if not sp.check(unit * len(jobs), True, info):
        return None
    return unit, key, info


def blocked_by_timeout(led: sp.Ledger, jobs: list[dict], retry: bool) -> bool:
    for j in jobs:
        last = led.last(j["fp"])
        if last and last["状态"] == sp.TIMEOUT and not retry:
            print(f"✗ {j['label']}上次{last['状态']}（{last['时间']}）。上游可能已经扣费，不会自动重来。")
            print("请本人到 Hopkit 控制台的「使用日志」看那次有没有扣费；确认要重新生成，原命令加 --retry。")
            return True
    return False


def run_jobs(jobs: list[dict], d: Path, led: sp.Ledger, step: str, unit: float, key: str, info) -> list[dict]:
    """一张一张出；524 先核对这期间的扣费，确认没扣才自动重试一次。返回成功的 job（带 out）。"""
    done = []
    for j in jobs:
        for attempt in (1, 2):
            print(f"生成{j['label']}…", flush=True)
            before = sp.account(sp.BASE_URL, key) if attempt == 1 else None
            t = time.monotonic()
            try:
                data, *more = sp.generate_images(MODEL, j["prompt"], j["size"], key, refs=j["refs"])
            except sp.SpendError as e:
                if "（524）" in str(e) and attempt == 1 and before:
                    time.sleep(6)  # 平台记账有几秒延迟
                    now = sp.account(sp.BASE_URL, key)
                    if now and now["key_used"] - before["key_used"] < 0.5 * unit:
                        print("  · 模型服务繁忙（524），核对过没有扣费，自动重试一次", flush=True)
                        continue
                    e = sp.SpendError(f"{e}；核对不了是否扣费", sp.TIMEOUT)
                led.add(step, MODEL, 1, unit, e.status, "", j["fp"], f"{j['label']}｜{e}"[:200])
                print(f"✗ {j['label']}{e.status}：{e}")
                if e.status == sp.TIMEOUT:
                    print("上游可能已经扣费，不自动重来。请本人到 Hopkit 控制台「使用日志」看看；要重来加 --retry。")
                return done
            out = j["dest"](sp.image_ext(data))
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_bytes(data)
            rel = out.relative_to(d).as_posix()
            led.add(step, MODEL, 1, unit, sp.OK, rel, j["fp"], j["label"])
            print(f"  ✓ {rel}（{time.monotonic() - t:.0f} 秒）", flush=True)
            extras = sp.keep_extras(more, j["extra_dest"], led, step, MODEL, unit, j["fp"], d, j["label"])
            done.append(dict(j, out=out, extras=extras))
            break
    return done


def report_spend(led: sp.Ledger, key: str, info, made: int, unit: float) -> None:
    used = sp.spent(sp.BASE_URL, key, info, expect=bool(made))
    if used is not None:
        mine = unit * made
        note = "" if used - mine < 0.005 else (
            f"；这期间同一个密钥上的其他用量（比如 Codex 本身的对话）也算在里面，出图本身按标价是 {sp.money(mine)}")
        print(f"这次实际扣费 {sp.money(used)}（按平台记账{note}）。")
    ok, to = led.total()
    print(f"形象累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "") + f"，明细在 {led.path}。")


def cmd_make(a) -> int:
    ws, d = home(a)
    spec = parse_spec(need_spec(d))
    if a.style:
        spec["style_raw"], spec["style"] = a.style, norm_style(a.style)
    print(f"形象文件夹：{d}")
    if not show(review(ws, d, spec, a.no_photo)):
        print("先按上面的 ✗ 改好，没有调用、没有扣费。")
        return 2
    if a.n > sp.MAX_PER_RUN:
        raise zm.UserError(f"一次最多 {sp.MAX_PER_RUN} 张；要更多先看看这几张")
    refs, ids = [], []
    if not a.no_photo:
        for p in photos(d)[:MAX_PHOTOS]:
            refs.append(zv.prepare_image(str(p))[0])
            ids.append(zv.image_id(str(p)))
        print(f"参考照片：{'、'.join(p.name for p in photos(d)[:MAX_PHOTOS])}（会发给模型服务用来生成，不另存）")
    else:
        print("不用照片：只按「外貌」描述画")
    prompt = head_prompt(spec, a.no_photo)
    led = sp.Ledger(d, SKILL)
    fps = [sp.fingerprint(MODEL, prompt, HEAD_SIZE, *ids, str(i)) for i in range(1, a.n + 1)]
    have = {i: led.done_files(fp, d) for i, fp in enumerate(fps, 1)}
    sample = not have[1]
    want = [1] if sample else [i for i in range(1, a.n + 1) if not have[i]]
    print(f"风格：{spec['style']}")
    for i, fs in have.items():
        if fs:
            print(f"  第 {i} 张已有：{fs[-1].relative_to(d).as_posix()}（不再生成、不再扣费）")
    if not want:
        print("要的几张都已经有了，没有调用、没有扣费。")
        return 0
    if sample and a.n > 1:
        print(f"这个风格和描述还没出过图：先出 1 张样张，本人看过满意，再用 --n {a.n} 出备选。")
    jobs = [{"label": f"第 {i} 张", "fp": fps[i - 1], "prompt": prompt, "size": HEAD_SIZE, "refs": refs,
             "dest": lambda ext: next_file(d / DRAFTS, "形象", ext),
             "extra_dest": lambda k, ext: next_file(d / DRAFTS, "形象", ext)} for i in want]
    if blocked_by_timeout(led, jobs, a.retry):
        return 3
    q = quote(jobs, a)
    if not q:
        return 0
    unit, key, info = q
    done = run_jobs(jobs, d, led, f"头像·{spec['style']}", unit, key, info)
    report_spend(led, key, info, len(done) + sum(len(x["extras"]) for x in done), unit)
    if done:
        print("请用看图工具打开给本人看：像不像本人、有没有多出文字或奇怪的东西。")
        n = re.search(r"-(\d+)\.", done[0]["out"].name).group(1)
        print(f"本人满意就定稿：pick {int(n)}。" + ("想多几张备选，原命令加 --n 2～4 --confirm；" if sample else "")
              + "不像的地方写进 形象.md 的「外貌」或「补充」再出（描述变了会重新从样张开始）。")
        more = [re.search(r"-(\d+)\.", f.name).group(1) for x in done for f in x["extras"]]
        if more:
            print(f"上游这次多给了 {len(more)} 张（已扣费），也放进了草稿，满意也可以 pick "
                  + " 或 ".join(str(int(k)) for k in more) + "。")
    return 0 if len(done) == len(jobs) else 1


def current_final(d: Path) -> dict | None:
    try:
        info = json.loads((d / FINAL_INFO).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return info if (d / FINAL).exists() else None


def pose_fp(d: Path, style: str, name: str, how: str, avoid: list[str]) -> str:
    return sp.fingerprint(MODEL, pose_prompt(style, how, avoid), POSE_SIZE, zv.image_id(str(d / FINAL)), name)


def cmd_pose(a) -> int:
    ws, d = home(a)
    spec = parse_spec(need_spec(d))
    fin = current_final(d)
    if not fin:
        raise zm.UserError("还没有定稿：先 make 出头像，本人挑定后 pick")
    poses = spec["poses"]
    if a.only:
        want_names = [zm.safe_name(x.strip(), 12) for x in re.split(r"[,，、]", a.only) if x.strip()]
        miss = [x for x in want_names if x not in dict(poses)]
        if miss:
            raise zm.UserError(f"形象.md「动作」里没有：{'、'.join(miss)}。现有：{'、'.join(n for n, _ in poses)}")
        poses = [p for p in poses if p[0] in want_names]
    bad = [n for n, how in poses if not how]
    if bad:
        raise zm.UserError(f"动作要写成「名字：动作」，这几条没写动作：{'、'.join(bad)}")
    if not poses:
        raise zm.UserError("形象.md「动作」里还没有动作：一行一个「名字：动作」")
    text = " ".join(h for _, h in poses)
    if REALISTIC.search(text):
        raise zm.UserError(f"动作里写了「{REALISTIC.search(text).group(0)}」：只出卡通、插画风格")
    led = sp.Ledger(d, SKILL)
    style = fin.get("style", "")
    ref = sp.file_data_uri(d / FINAL)
    print(f"定稿：{FINAL}（{style}，来自 {fin.get('from', '')}）")
    todo, any_done = [], False
    for name, how in poses:
        fp = pose_fp(d, style, name, how, spec["avoid"])
        fs = led.done_files(fp, d)
        if fs:
            any_done = True
            print(f"  {name}：已有 {fs[-1].relative_to(d).as_posix()}（不再生成、不再扣费）")
        else:
            todo.append((name, how, fp))
    if not any_done:
        made_before = [p for p in spec["poses"] if led.done_files(pose_fp(d, style, p[0], p[1], spec["avoid"]), d)]
        any_done = bool(made_before)
    if not todo:
        print("要的动作都已经有了，没有调用、没有扣费。")
        return 0
    if not any_done and len(todo) > 1:
        print(f"这个定稿还没出过动作图：先出 1 张样张（{todo[0][0]}），本人看过画风、长相都一致，再原命令出剩下的。")
        todo = todo[:1]
    if len(todo) > sp.MAX_PER_RUN:
        print(f"一次最多 {sp.MAX_PER_RUN} 张，这次先出：{'、'.join(t[0] for t in todo[:sp.MAX_PER_RUN])}")
        todo = todo[:sp.MAX_PER_RUN]

    def dest(name):
        def f(ext):
            out = d / POSES / f"{name}{ext}"
            for e in (".jpg", ".png", ".webp"):  # 旧定稿画的同名图留着，改名
                old = d / POSES / f"{name}{e}"
                if old.exists():
                    old.rename(zm.unique(d / POSES / f"{name}-旧{e}"))
            return out
        return f

    jobs = [{"label": f"「{n}」", "fp": fp, "prompt": pose_prompt(style, how, spec["avoid"]), "size": POSE_SIZE,
             "refs": [ref], "dest": dest(n),
             "extra_dest": (lambda n: lambda k, ext: zm.unique(d / POSES / EXTRA_DIR / f"{n}{ext}"))(n)}
            for n, how, fp in todo]
    if blocked_by_timeout(led, jobs, a.retry):
        return 3
    q = quote(jobs, a)
    if not q:
        return 0
    unit, key, info = q
    done = run_jobs(jobs, d, led, "表情动作", unit, key, info)
    report_spend(led, key, info, len(done) + sum(len(x["extras"]) for x in done), unit)
    if any(x["extras"] for x in done):
        print(f"上游多给的图（已扣费）放在 {POSES}/{EXTRA_DIR}/，不进形象一览；本人更喜欢哪张，就拿它替换 {POSES}/ 里的同名图。")
    if done:
        print("请用看图工具打开给本人看：长相、衣服、画风和定稿一不一致，手有没有画坏。"
              "动作不对就改 形象.md 里那一条再 pose（只重出改过的）。都出好后 sheet 拼一张形象一览。")
    return 0 if len(done) == len(jobs) else 1


# ---------------------------------------------------------------- 不花钱的命令

def cmd_new(a) -> int:
    ws, d = home(a)
    (d / PHOTOS).mkdir(parents=True, exist_ok=True)
    f = d / SPEC
    if f.exists():
        print(f"已有 {f}，没有覆盖。")
    else:
        f.write_text(SPEC_TEXT, encoding="utf-8")
        print(f"✓ 建好 {f}")
    print(f"请本人把 1～3 张自己清楚的正脸或半身照放进：{d / PHOTOS}")
    print("  光线好、不戴口罩墨镜、脸不要太小；不要别人的照片。照片只在出图时发给模型服务，不另存。")
    if anonymous(ws):
        print("  · IP 档案写的是不实名：可以不放照片，只在 形象.md 写外貌，出图时加 --no-photo。")
    print("然后填 形象.md（本人确认、风格），运行 check。")
    return 0


def cmd_check(a) -> int:
    ws, d = home(a)
    spec = parse_spec(need_spec(d))
    print(f"形象文件夹：{d}")
    ok = show(review(ws, d, spec, a.no_photo))
    print(f"  · 风格：{spec['style'] or '（没写对）'}；动作 {len(spec['poses'])} 个：{'、'.join(n for n, _ in spec['poses']) or '没有'}")
    print("结论：" + ("可以 make 报价。" if ok else "先按 ✗ 改好。"))
    return 0 if ok else 2


def resolve_draft(d: Path, arg: str) -> Path:
    if re.fullmatch(r"\d{1,3}", arg.strip()):
        for e in (".jpg", ".png", ".webp"):
            p = d / DRAFTS / f"形象-{int(arg):02d}{e}"
            if p.exists():
                return p
        raise zm.UserError(f"{d / DRAFTS} 里没有第 {int(arg)} 张")
    p = Path(arg).expanduser()
    p = p if p.is_absolute() else (d / p if (d / p).exists() else Path.cwd() / p)
    if not p.is_file():
        raise zm.UserError(f"找不到 {arg}")
    if p.resolve().parent != (d / DRAFTS).resolve():
        raise zm.UserError("定稿只能从 make 出的草稿里挑（IP档案/形象/草稿/），不收别处的图")
    return p


def style_of(led: sp.Ledger, rel: str) -> str:
    for r in reversed(led.rows()):
        if r.get("文件") == rel and r.get("步骤", "").startswith("头像·"):
            return r["步骤"].split("·", 1)[1]
    return ""


def cmd_pick(a) -> int:
    from PIL import Image
    ws, d = home(a)
    src = resolve_draft(d, a.draft)
    rel = src.relative_to(d).as_posix()
    style = style_of(sp.Ledger(d, SKILL), rel) or parse_spec(need_spec(d))["style"]
    old = current_final(d)
    im = Image.open(src).convert("RGB")
    im.save(d / FINAL, "JPEG", quality=92)
    side = min(im.size)
    sq = im.crop(((im.width - side) // 2, (im.height - side) // 2, (im.width + side) // 2, (im.height + side) // 2))
    sq.resize((1024, 1024), Image.LANCZOS).save(d / AVATAR, "JPEG", quality=90)
    (d / FINAL_INFO).write_text(json.dumps({"from": rel, "style": style, "time": dt.datetime.now().strftime("%Y-%m-%d %H:%M")},
                                           ensure_ascii=False, indent=2), encoding="utf-8")
    vf = zm.profile_dir(ws) / "visual.json"
    vis = {}
    if vf.exists():
        try:
            vis = json.loads(vf.read_text(encoding="utf-8"))
        except ValueError as e:
            raise zm.UserError(f"{vf} 格式不对（{e}），先改好再 pick；定稿图已经存好了") from None
    prev = vis.get("avatar") or ""
    vis["avatar"] = f"{DIR}/{AVATAR}"
    vis["character"] = f"{DIR}/{FINAL}"
    vf.write_text(json.dumps(vis, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"✓ 定稿：{rel}（{style}）→ {DIR}/{FINAL}，头像 {DIR}/{AVATAR}（1024×1024）")
    print(f"✓ 写进 {vf.name}：avatar（封面卡片、定位卡、海报署名的头像）、character（AI 背景图带上形象时的参考图）")
    if prev and prev != vis["avatar"]:
        print(f"  原来的头像是 {prev}，文件没动。")
    if old and old.get("from") != rel and any((d / POSES).glob("*.*")):
        print("  ⚠ 表情图是按原来的定稿画的；要统一就重新 pose（花钱，先报价），旧图会改名成「-旧」留着。")
    print("下一步：pose 报价出表情动作图；头像发到平台时会被裁成圆形，先看一眼 头像.jpg。")
    return 0


def current_poses(d: Path) -> list[Path]:
    return sorted(p for p in (d / POSES).glob("*.*") if p.suffix.lower() in (".jpg", ".png", ".webp") and "-旧" not in p.stem) \
        if (d / POSES).is_dir() else []


def cmd_sheet(a) -> int:
    from PIL import Image
    _, d = home(a)
    if not current_final(d):
        raise zm.UserError("还没有定稿：先 make、pick")
    order = [n for n, _ in parse_spec(need_spec(d))["poses"]] if (d / SPEC).exists() else []
    tiles = [d / FINAL] + sorted(current_poses(d), key=lambda p: (order.index(p.stem) if p.stem in order else len(order), p.stem))
    h, pad = 720, 32
    ims = []
    for p in tiles:
        im = Image.open(p).convert("RGB")
        ims.append(im.resize((round(im.width * h / im.height), h), Image.LANCZOS))
    W = sum(i.width for i in ims) + pad * (len(ims) + 1)
    sheet = Image.new("RGB", (W, h + pad * 2), (255, 255, 255))
    x = pad
    for im in ims:
        sheet.paste(im, (x, pad))
        x += im.width + pad
    sheet.save(d / SHEET)
    print(f"✓ {d / SHEET}：从左到右 {'、'.join(p.stem for p in tiles)}")
    print("这张就是风格参考图：给本人看，也可以发给设计师、剪辑师，让别的图按它画。")
    return 0


def cmd_status(a) -> int:
    ws, d = home(a)
    print(f"形象文件夹：{d}")
    if not (d / SPEC).exists():
        print("  还没开始：运行 new")
        return 0
    spec = parse_spec(need_spec(d))
    print(f"  照片 {len(photos(d))} 张；本人确认：{spec['consent'] or '没填'}；风格：{spec['style'] or '没写对'}")
    drafts = sorted((d / DRAFTS).glob("形象-*.*")) if (d / DRAFTS).is_dir() else []
    print(f"  草稿 {len(drafts)} 张" + (f"：{'、'.join(p.name for p in drafts)}" if drafts else ""))
    fin = current_final(d)
    if fin:
        print(f"  定稿：{fin['from']}（{fin.get('style', '')}，{fin.get('time', '')}）")
        try:
            vis = json.loads((zm.profile_dir(ws) / "visual.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            vis = {}
        mark = "✓" if vis.get("avatar") == f"{DIR}/{AVATAR}" and vis.get("character") == f"{DIR}/{FINAL}" else "⚠"
        print(f"  {mark} visual.json：avatar = {vis.get('avatar') or '（空）'}，character = {vis.get('character') or '（空）'}")
        led = sp.Ledger(d, SKILL)
        for name, how in spec["poses"]:
            fs = led.done_files(pose_fp(d, fin.get("style", ""), name, how, spec["avoid"]), d) if how else []
            print(f"    {'✓' if fs else '·'} 动作「{name}」" + ("" if fs else "：还没出（或描述改过）"))
    else:
        print("  定稿：还没有（make 后 pick）")
    ok, to = sp.Ledger(d, SKILL).total()
    print(f"  累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else ""))
    return 0


def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    try:
        import PIL  # noqa: F401
        print("  ✓ 图片处理可用")
    except ImportError:
        ok = False
        print("  ✗ 缺少 Pillow：请用技能说明里的命令运行（会自动准备环境）")
    key = sp.resolve_key()
    if key:
        print(f"  ✓ Hopkit 密钥已配置（取自{sp.KEY_FROM}）")
        info = sp.account(sp.BASE_URL, key)
        if info:
            where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
            print(f"  ✓ {where}约 {sp.money(info['balance'])}")
        else:
            print("  · 查不到余额：可能是网络不通。出图要联网，Codex 沙箱不让联网时请对 make、pose 申请提权")
    else:
        ok = False
        print("  ✗ 没找到 Hopkit 密钥（出图要用）")
    try:
        ws, d = home(a)
    except zm.UserError as e:
        print(f"  ✗ {e}")
        return 1
    print(f"  ✓ IP 档案：{zm.profile_dir(ws)}；是否实名：{real_name(ws) or '没写'}")
    if (d / SPEC).exists():
        fin = current_final(d)
        print(f"  ✓ {DIR}/{SPEC} 已有；照片 {len(photos(d))} 张；定稿：{fin['from'] if fin else '还没有'}")
    else:
        print(f"  · 还没有 {DIR}/：运行 new")
    unit, src = sp.unit_price(MODEL)
    print(f"  · 价格：每张约 {sp.money(unit or 0.4)}（{MODEL}，{src}）；头像样张 1 张 + 表情动作 3 张约 {sp.money((unit or 0.4) * 4)}；拼图、定稿 ¥0")
    print("结论：" + ("可以开始。" if ok else "先按上面的 ✗ 处理。"))
    return 0 if ok else 1


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="ip_avatar.py", description="IP 卡通形象")
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--workspace", help="放 IP档案 的文件夹")
    sub = p.add_subparsers(dest="command", required=True)
    for name, help_ in (("doctor", "检查环境"), ("new", "建 形象/ 和 形象.md"), ("sheet", "拼形象一览"), ("status", "进度和花费")):
        sub.add_parser(name, help=help_, parents=[common])
    s = sub.add_parser("check", help="核对 形象.md 和照片", parents=[common])
    s.add_argument("--no-photo", action="store_true", help="不用照片，只按外貌描述")
    s = sub.add_parser("make", help="出卡通头像（收费）", parents=[common])
    s.add_argument("--style", help=f"{' / '.join(STYLES)}，默认按 形象.md")
    s.add_argument("--n", type=int, default=1, help="要几张（第一次只出 1 张样张）")
    s.add_argument("--no-photo", action="store_true", help="不用照片，只按外貌描述")
    s.add_argument("--confirm", action="store_true", help="本人同意报价后加上")
    s.add_argument("--retry", action="store_true", help="上次超时、本人看过使用日志后，确认要重新生成")
    s = sub.add_parser("pick", help="定稿，写进 visual.json", parents=[common])
    s.add_argument("draft", help="草稿编号（3）或文件（草稿/形象-03.jpg）")
    s = sub.add_parser("pose", help="出表情动作图（收费）", parents=[common])
    s.add_argument("--only", help="只出这几个动作，逗号分隔")
    s.add_argument("--confirm", action="store_true", help="本人同意报价后加上")
    s.add_argument("--retry", action="store_true", help="上次超时、本人看过使用日志后，确认要重新生成")
    return p


@contextmanager
def single_run(a):
    """make / pose（加了 --confirm）和 pick 同时只跑一个：上一个还没出完图时再跑会重复出图、重复扣费，
    或者 pose 画到一半换了定稿。系统文件锁，进程退出（包括被中断）自动释放。"""
    if not (a.command == "pick" or (a.command in ("make", "pose") and a.confirm)):
        yield
        return
    _, d = home(a)
    d.mkdir(parents=True, exist_ok=True)
    f = open(d / ".ip-avatar.lock", "a+b")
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
        raise zm.UserError("上一个 make / pose / pick 还在运行（每张图要 1～2 分钟）。等它结束、看完它的输出再决定要不要再跑；"
                           "这次没有调用、没有扣费。") from None
    try:
        yield
    finally:
        f.close()


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "new": cmd_new, "check": cmd_check, "make": cmd_make, "pick": cmd_pick,
          "pose": cmd_pose, "sheet": cmd_sheet, "status": cmd_status}[a.command]
    try:
        with single_run(a):
            return fn(a)
    except (zm.UserError, zv.ImageError, sp.SpendError) as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
