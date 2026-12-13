"""会议纪要：录音转写或整理文字记录 → Codex 写纪要草稿（每条标出处）→ 核对后生成 Word。

  doctor      检查运行环境和 Hopkit 密钥
  transcribe  录音转成带编号的原文（先报时长和费用；超过 ¥10 或余额不够时要加 --confirm 才转写）
  prepare     把已有的文字记录（.txt / .md / .docx / .srt）整理成带编号的原文
  build       核对纪要草稿（出处、数字日期时间、负责人、截止时间），没有必须改的问题时生成 Word
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_privacy as zp  # noqa: E402

from mm_source import SOURCE_NAME, SourceDoc, Unit, UserError, fmt_ts, read_source, write_source  # noqa: E402
from mm_check import ASK, FAIL, PLACEHOLDER, TAG, WARN, Finding, check, parse_draft  # noqa: E402

DRAFT = "纪要草稿.md"
PROGRESS = "转写进度.json"
CHECKLIST = "核对清单.md"
TEXT_EXT = {".txt", ".md", ".markdown", ".docx", ".srt", ".vtt"}

SKELETON = """# 会议纪要：【待填写会议名称】

> 写法见技能里的 references/draft_format.md。每条句末标出处，如 [T3]；本人补充的标 [本人]。以 > 开头的提示行不会进 Word。

会议时间：【待填写】
会议地点：【待填写】
主持人：【待填写】
参会人员：【待填写】
记录人：【待填写】

## 议题与讨论

> 每个议题一个「### 议题名」，下面每条一两句：谁提出了什么、讨论出什么。

## 决议事项

> 只写会上明确拍板的结论；没拍板的放到「待确认事项」。

## 待办任务

> 一行一件：- 任务｜负责人：张三｜截止：10月17日 [T5]。会上没说的写【待指定】【待确定】。

## 下次会议

> 会上说了下次会议的时间地点就写；没说写「- 无」。

## 待确认事项

> 会上没定下来、要会后确认的事；没有写「- 无」。
"""


def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while True:
        p = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not p.exists():
            return p
        i += 1


def _write_skeleton(out: Path) -> bool:
    p = out / DRAFT
    if p.exists():
        return False
    p.write_text(SKELETON, encoding="utf-8")
    return True


def _money(x: float) -> str:
    return f"¥{x:.2f}"


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, pkg, use in (("docx", "python-docx", "读 Word 记录、生成 Word"),
                          ("imageio_ffmpeg", "imageio-ffmpeg", "读录音、切段（自带，不用另装 ffmpeg）"),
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

    from mm_audio import BASE_URL, MODEL, UA, ffmpeg_exe, resolve_key
    audio_ok = True
    try:
        ffmpeg_exe()
        print("  ✓ 音频工具可用")
    except UserError as e:
        audio_ok = False
        print(f"  ✗ {e}")
    try:
        key, where = resolve_key()
        print(f"  ✓ 找到 Hopkit 密钥（来自 {where}）")
    except UserError as e:
        key = None
        audio_ok = False
        print(f"  ✗ {e}")
    if key:
        import requests
        try:
            r = requests.get(f"{BASE_URL}/models", timeout=20, headers={"Authorization": f"Bearer {key}", "User-Agent": UA})
            if r.status_code == 401:
                audio_ok = False
                print("  ✗ 密钥无效（401）。请检查 Codex / Claude Code / OpenCode 接入的是不是 Hopkit 的密钥")
            elif r.status_code == 200:
                ids = {m.get("id") for m in (r.json().get("data") or [])}
                if MODEL in ids:
                    print(f"  ✓ 密钥有效，可以用转写模型 {MODEL}")
                else:
                    audio_ok = False
                    print(f"  ✗ 密钥有效，但用不了转写模型 {MODEL}。请联系 Hopkit 客服开通")
            else:
                print(f"  ⚠ 检查密钥时服务返回 HTTP {r.status_code}，转写时再看")
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠ 连不上 Hopkit（{type(e).__name__}），请检查网络")
    print("检查密钥只查询可用模型，不扣费。")
    print("结论：录音转写" + ("可用" if audio_ok else "暂不可用，见上面的 ✗") + "；整理文字记录、核对、生成 Word 可用。")
    return 0


# ---------------------------------------------------------------- transcribe

def _audio_files(args: list[str]) -> list[Path]:
    from mm_audio import AUDIO_EXT
    files: list[Path] = []
    for s in args:
        p = Path(s).expanduser().resolve()
        if not p.exists():
            raise UserError(f"找不到「{s}」。请告诉 Codex 录音文件的准确位置")
        if p.is_dir():
            got = sorted(f for f in p.iterdir() if f.suffix.lower() in AUDIO_EXT and not f.name.startswith("."))
            if not got:
                raise UserError(f"文件夹「{p.name}」里没有录音文件（支持 {'、'.join(sorted(AUDIO_EXT))}）")
            files += got
        elif p.suffix.lower() in AUDIO_EXT:
            files.append(p)
        elif p.suffix.lower() in TEXT_EXT:
            raise UserError(f"「{p.name}」是文字记录，不用转写。请用 prepare 整理文字记录")
        else:
            raise UserError(f"「{p.name}」不是支持的录音格式（支持 {'、'.join(sorted(AUDIO_EXT))}）。"
                            "可以先用手机或剪映导出成 mp3 / m4a")
    return list(dict.fromkeys(files))


def _out_for_audio(files: list[Path], given: str | None) -> Path:
    if given:
        return Path(given).expanduser().resolve()
    base = files[0].parent / f"会议纪要_{files[0].stem}"
    if not base.exists() or (base / PROGRESS).exists() or (base / SOURCE_NAME).exists() or not any(base.iterdir()):
        return base
    return unique(base)


def cmd_transcribe(a) -> int:
    import json
    import math
    from mm_audio import BASE_URL, MODEL, PRICE, RECHECK_MODEL, RECHECK_PRICE, file_md5, probe, resolve_key, segments, transcribe
    import zhiyan_cost
    files = _audio_files(a.files)
    out = _out_for_audio(files, a.out)
    if (out / SOURCE_NAME).exists():
        print(f"这份录音已经转写过：{out / SOURCE_NAME}")
        print("没有重新转写，也没有扣费。要重新转写，请先把结果文件夹里的 原文.md 删掉或改名。")
        print(f"下一步：Codex 读 原文.md，照它写 {DRAFT}，再运行 build。")
        return 0
    key, where = resolve_key()

    done = {}
    if (out / PROGRESS).exists():
        try:
            done = json.loads((out / PROGRESS).read_text(encoding="utf-8"))
        except ValueError:
            done = {}
    total = 0.0
    n_all = n_left = 0
    for f in files:
        dur = probe(f)
        total += dur
        md5 = file_md5(f)
        segs = segments(dur)
        left = sum(f"{md5}:{int(s)}" not in done for s, _ in segs)
        n_all += len(segs)
        n_left += left
        print(f"  {f.name}：{fmt_ts(dur)}，{len(segs)} 段" + (f"（已转好 {len(segs) - left} 段）" if left < len(segs) else ""))
    print(f"共 {len(files)} 个录音，{fmt_ts(total)}，按 2 分钟一段切成 {n_all} 段，还要转写 {n_left} 段。")
    est = n_left * PRICE
    cap = math.ceil(n_left * 0.3) if n_left else 0   # 可疑段一般每小时 0～3 段，按三成封顶报
    cost = est + cap * RECHECK_PRICE
    print(f"预计费用：转写约 {_money(est)}（{MODEL}，约 ¥0.005 / 分钟）；结果可疑的段落换 {RECHECK_MODEL} 重转，"
          f"每段 {_money(RECHECK_PRICE)}，最多按 {cap} 段算（≤ {_money(cap * RECHECK_PRICE)}）。合计最多 {_money(cost)}，从 Hopkit 余额扣。")
    print("录音会上传到 Hopkit 转写服务；录音里如有不便外传的内容，请先剪掉再转写。")
    before = zhiyan_cost.account(BASE_URL, key) if n_left else None
    if n_left and not zhiyan_cost.check(cost, a.confirm, before):
        return 0

    out.mkdir(parents=True, exist_ok=True)
    print(f"开始转写（密钥来自 {where}），每段约 10～30 秒：")
    segs = transcribe(files, out / PROGRESS, key)
    used = zhiyan_cost.spent(BASE_URL, key, before)
    multi = len(files) > 1
    units = []
    for i, s in enumerate(segs, 1):
        text = re.sub(r"\s*\n+\s*", " ", s["text"]).strip()
        units.append(Unit(f"T{i}", f"{fmt_ts(s['start'])}–{fmt_ts(s['end'])}", text,
                          s["file"].name if multi else "", s["flag"]))
    doc = SourceDoc("原文（录音转写）", units)
    write_source(out / SOURCE_NAME, doc,
                 "录音转写结果，每段约 2 分钟，方括号里是出处编号和录音里的时间。转写可能把人名、术语听错，"
                 "发现错了可以直接改文字，但不要改方括号里的编号。")
    made = _write_skeleton(out)
    flagged = [u for u in units if u.flag]
    chars = sum(len(u.text) for u in units)
    print(f"转写完成：{len(units)} 段（T1–T{len(units)}），共 {chars} 字。"
          + (f"本次花费 {_money(used)}（这个密钥的余额变化，同时间用同一密钥的其他对话也算在内）。" if used is not None else ""))
    for u in flagged:
        print(f"  ⚠ {u.id}（{u.span}）：{u.flag}")
    print(f"结果文件夹：{out}")
    print(f"  {SOURCE_NAME}：带编号的转写原文，有听错的可以直接改")
    print(f"  {DRAFT}：纪要草稿骨架" + ("" if made else "（已存在，没有覆盖）"))
    print(f"  {PROGRESS}：转写进度，留着可以避免重复扣费")
    print("下一步：Codex 读原文，问清会议名称、参会人和拿不准的地方，再按原文写草稿，每条标出处，然后运行 build。")
    return 0


# ---------------------------------------------------------------- prepare

def _read_text(p: Path) -> str:
    raw = p.read_bytes()
    for enc in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise UserError(f"「{p.name}」的文字编码认不出来。请用记事本另存为 UTF-8 后再试")


def _docx_paras(p: Path) -> list[str]:
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    try:
        doc = Document(str(p))
    except Exception as e:  # noqa: BLE001
        raise UserError(f"「{p.name}」打不开（{type(e).__name__}），可能正在 Word / WPS 里打开着，或不是 .docx 文件")
    out = []
    for el in doc.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            out.append(Paragraph(el, doc).text.strip())
        elif tag == "tbl":
            for row in Table(el, doc).rows:
                cells = list(dict.fromkeys(c.text.strip() for c in row.cells if c.text.strip()))
                if cells:
                    out.append(" ｜ ".join(cells))
            out.append("")
    return out


def _lines(p: Path) -> list[str]:
    ext = p.suffix.lower()
    if ext == ".docx":
        return _docx_paras(p)
    if ext == ".doc":
        raise UserError(f"「{p.name}」是旧版 .doc，请在 Word / WPS 里另存为 .docx 再试")
    lines = [ln.strip() for ln in _read_text(p).splitlines()]
    if ext in (".srt", ".vtt"):
        return [s for s in lines if not (s.isdigit() or "-->" in s or s.upper().startswith("WEBVTT"))]
    return lines


def _chunks(lines: list[str], lo: int = 80, hi: int = 400) -> list[str]:
    """按空行分块，再把太短的行拼起来、太长的按句号拆开，每段大约 80～400 字。"""
    paras: list[str] = []
    for ln in lines:
        if len(ln) <= hi:
            paras.append(ln)
            continue
        piece = ""
        for sent in re.split(r"(?<=[。！？!?；;])", ln):
            if piece and len(piece) + len(sent) > hi:
                paras.append(piece)
                piece = ""
            piece += sent
        if piece:
            paras.append(piece)
    out, cur = [], ""
    for p in paras:
        if not p:
            if len(cur) >= lo // 2:
                out.append(cur)
                cur = ""
            continue
        if cur and len(cur) + len(p) > hi:
            out.append(cur)
            cur = ""
        cur = f"{cur}\n{p}" if cur else p
        if len(cur) >= lo:
            out.append(cur)
            cur = ""
    if cur:
        out.append(cur)
    return out


def cmd_prepare(a) -> int:
    files = []
    for s in a.files:
        p = Path(s).expanduser().resolve()
        if not p.exists():
            raise UserError(f"找不到「{s}」。请告诉 Codex 会议记录文件的准确位置")
        if p.is_dir():
            raise UserError(f"「{p.name}」是文件夹，请给出具体的记录文件")
        if p.suffix.lower() not in TEXT_EXT | {".doc"}:
            raise UserError(f"「{p.name}」不是支持的文字记录（支持 .txt .md .docx .srt .vtt）。录音请用 transcribe")
        files.append(p)
    zp.require(a, files)
    units: list[Unit] = []
    multi = len(files) > 1
    for p in files:
        for c in _chunks(_lines(p)):
            units.append(Unit(f"R{len(units) + 1}", "", c, p.name if multi else ""))
    if not units:
        raise UserError("记录里没有读出文字。是不是空文件，或文字都在图片里？图片里的内容请先复制成文字")
    out = Path(a.out).expanduser().resolve() if a.out else files[0].parent / f"会议纪要_{files[0].stem}"
    if out.exists() and any(out.iterdir()):
        out = unique(out)
    out.mkdir(parents=True, exist_ok=True)
    write_source(out / SOURCE_NAME, SourceDoc("原文（会议记录）", units),
                 "由会议记录整理而来，方括号里是出处编号。原记录有错可以直接改文字，但不要改方括号里的编号。")
    _write_skeleton(out)
    print(f"已整理：{'、'.join(p.name for p in files)} → {len(units)} 段（R1–R{len(units)}），原文件没有改动。")
    print(f"结果文件夹：{out}")
    print(f"  {SOURCE_NAME}：带编号的原文")
    print(f"  {DRAFT}：纪要草稿骨架")
    print("下一步：Codex 读原文，问清会议名称、参会人和拿不准的地方，再按原文写草稿，每条标出处，然后运行 build。")
    return 0


# ---------------------------------------------------------------- build

def _cell(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").replace("|", "｜")).strip() or "—"


def _cites(it) -> str:
    return "、".join(it.ids + (["本人"] if it.self_said else [])) or "无"


def render_checklist(F: list[Finding], detail: list[dict], d, src: SourceDoc, draft: Path, docx: str | None) -> str:
    fails = [f for f in F if f.level == FAIL]
    if fails:
        verdict = f"**结论：不能交**——有 {len(fails)} 处必须改，没有生成 Word。按下表「怎么改」改好草稿后重新生成。"
    else:
        verdict = f"**结论：可以交**——已生成 {docx}。" + ("发出前请看下表的「建议改」和「需人工确认」。" if F else "")
    L = ["# 会议纪要核对清单", "", verdict, "",
         f"- 草稿：{draft}",
         f"- 原文：{SOURCE_NAME}（{src.units[0].id}–{src.units[-1].id}，共 {len(src.units)} 段）",
         f"- 核对了 {sum(not i.is_none for i in d.items)} 条、{len(detail)} 处数字日期时间", "",
         "## 要处理的问题", ""]
    if F:
        L += ["| 级别 | 问题 | 位置 | 说明 | 怎么改 |", "|---|---|---|---|---|"]
        order = {FAIL: 0, WARN: 1, ASK: 2}
        for f in sorted(F, key=lambda f: order[f.level]):
            L.append(f"| {f.level} | {_cell(f.kind)} | {_cell(f.where)} | {_cell(f.what)} | {_cell(f.fix)} |")
    else:
        L.append("没有发现问题。")
    L += ["", "## 决议事项", ""]
    dec = [i for i in d.items if i.section == "决议事项" and not i.is_none]
    L += [f"{n}. {TAG.sub('', i.text).strip()}（出处 {_cites(i)}）" for n, i in enumerate(dec, 1)] or ["无。"]
    L += ["", "## 待办任务", ""]
    tasks = [i for i in d.items if i.section == "待办任务" and not i.is_none]
    if tasks:
        L += ["| 序号 | 任务 | 负责人 | 截止 | 出处 |", "|---|---|---|---|---|"]
        for n, i in enumerate(tasks, 1):
            L.append(f"| {n} | {_cell(i.task)} | {_cell(i.owner or '没写')} | {_cell(i.due or '没写')} | {_cites(i)} |")
    else:
        L.append("无。")
    L += ["", "## 数字、日期、时间核对明细", ""]
    if detail:
        L += ["| 位置 | 类型 | 内容 | 出处 | 结论 |", "|---|---|---|---|---|"]
        L += [f"| {_cell(x['位置'])} | {x['类型']} | {_cell(x['内容'])} | {_cell(x['出处'])} | {_cell(x['结论'])} |"
              for x in detail]
    else:
        L.append("草稿里没有需要核对的数字、日期、时间。")
    L += ["", "程序只核对「每条有出处」「数字日期时间、负责人在出处里找得到」，不证明出处选得对、话说得准确，"
          "请对照 会议纪要_带出处.md 再看一遍。", ""]
    return "\n".join(L)


def render_sourced(text: str, d, src: SourceDoc) -> str:
    body = [ln for ln in text.splitlines() if not ln.lstrip().startswith(">")]
    units = src.by_id()
    keys = list(units)
    cited = sorted({i for it in d.items for i in it.ids if i in units}, key=keys.index)
    L = body + ["", "---", "", "## 附：所引原文", ""]
    for i in cited:
        u = units[i]
        L += [f"**[{u.id}{' ' + u.span if u.span else ''}]**" + (f"（{u.group}）" if u.group else ""),
              "", u.text or "（这一段没有文字）", ""]
    return "\n".join(L)


def cmd_build(a) -> int:
    dp = Path(a.draft).expanduser().resolve()
    if dp.is_dir():
        dp = dp / DRAFT
    if not dp.exists():
        raise UserError(f"找不到草稿「{dp}」。请告诉 Codex 草稿放在哪里")
    if dp.suffix.lower() not in (".md", ".txt", ".markdown"):
        raise UserError(f"草稿要是 .md 文本文件，「{dp.name}」不是")
    src = read_source(dp.parent / SOURCE_NAME)
    text = dp.read_text(encoding="utf-8-sig")
    d = parse_draft(dp)
    F, detail = check(d, src)
    fails = [f for f in F if f.level == FAIL]
    docx = None
    if not fails:
        from mm_docx import build_docx
        docx = unique(dp.parent / "会议纪要.docx")
        build_docx(d, docx)
        (dp.parent / "会议纪要_带出处.md").write_text(render_sourced(text, d, src), encoding="utf-8")
    cl = dp.parent / CHECKLIST
    cl.write_text(render_checklist(F, detail, d, src, dp, docx.name if docx else None), encoding="utf-8")
    nw = sum(f.level == WARN for f in F)
    na = sum(f.level == ASK for f in F)
    print(f"核对了 {len(d.items)} 条、{len(detail)} 处数字日期时间：✗ 必须改 {len(fails)}，⚠ 建议改 {nw}，需人工确认 {na}")
    for f in fails[:8]:
        print(f"  ✗ {f.where}：{f.what}")
    if len(fails) > 8:
        print(f"  …… 还有 {len(fails) - 8} 处，见核对清单")
    print(f"核对清单：{cl}")
    if fails:
        print("结果：有必须改的问题，没有生成 Word。请按核对清单改好草稿，再重新生成。")
        return 3
    left = sum(len(PLACEHOLDER.findall(i.text)) for i in d.items) + sum(len(PLACEHOLDER.findall(v)) for _, v in d.header)
    print(f"已生成：{docx}")
    print(f"        {dp.parent / '会议纪要_带出处.md'}")
    print("结果：可以交付。" + (f"Word 里还有 {left} 处黄色【待…】要补。" if left else "")
          + ("发出前请看核对清单里的「建议改」和「需人工确认」。" if nw or na else ""))
    return 0


def main(argv=None) -> int:
    sys.stdout.reconfigure(line_buffering=True)
    ap =argparse.ArgumentParser(prog="meeting_minutes.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境和密钥")
    t = sub.add_parser("transcribe", help="录音转写成带编号的原文")
    t.add_argument("files", nargs="+", help="录音文件（可以多个，按给出的顺序），或放录音的文件夹")
    t.add_argument("--confirm", action="store_true", help="费用超过 ¥10 或余额可能不够时，用户同意后加上")
    t.add_argument("--out", help="结果文件夹，默认在录音旁边新建「会议纪要_录音名」")
    p = sub.add_parser("prepare", help="整理文字记录")
    p.add_argument("files", nargs="+", help="会议记录文件（.txt / .md / .docx / .srt / .vtt）")
    p.add_argument("--out", help="结果文件夹，默认在记录旁边新建「会议纪要_文件名」")
    zp.add_args(p)
    b = sub.add_parser("build", help="核对草稿，生成 Word")
    b.add_argument("draft", help="结果文件夹里的 纪要草稿.md")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "transcribe": cmd_transcribe, "prepare": cmd_prepare, "build": cmd_build}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法读写「{name or err.filename}」。这个文件可能正在 Word / WPS 里打开着，关掉后再试一次。", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
