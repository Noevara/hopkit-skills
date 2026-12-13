"""扫描件转 Word：图片逐张发给 Hopkit 识别文字，整理成可编辑的 Word。

  doctor     检查运行环境和 Hopkit 密钥（只查询，不扣费）
  recognize  识别图片生成 Word。先报张数和费用；超过 ¥10 或余额不够时要加 --confirm 才识别
  preview    只识别第一张，在终端显示文字
"""

from __future__ import annotations

import argparse
import base64
import hashlib
import io
import json
import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

import zhiyan_cost

BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
MODEL = os.environ.get("ZHIYAN_OCR_MODEL", "gpt-5.6-terra")
UA = "zhiyan-ocr-word/2.0"
PRICE_LO, PRICE_HI = 0.01, 0.03  # 每张大约费用（元），实测 A4 一页约 ¥0.01
IMG_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}
MAX_SIDE = 2048
WORKERS = 3
PROGRESS = "识别进度.json"
UNSURE = "〔?〕"

PROMPT = f"""识别这张图片里的全部文字，逐字照录。要求：
1. 不改写、不润色、不补全、不纠正原文的错别字，不要加任何解释或说明，只输出识别出的内容。
2. 标题前加 #（一级 #、二级 ##）；同一段落因为排版换行的，合并成一段；段落之间空一行。
3. 表格用 Markdown 表格输出，第一行是表头；合并单元格的内容写在第一个格里，其余格留空。
4. 看不清、拿不准的字用 {UNSURE} 代替，不要猜。
5. 图中没有文字时只输出：（无文字）"""


class UserError(Exception):
    pass


# ---------------------------------------------------------------- 密钥与接口

def resolve_key() -> tuple[str, str]:
    for env in ("ZHIYAN_API_KEY", "OPENAI_API_KEY"):
        if os.environ.get(env):
            return os.environ[env].strip(), f"环境变量 {env}"
    p = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex") / "auth.json"
    if p.exists():
        try:
            k = json.loads(p.read_text(encoding="utf-8")).get("OPENAI_API_KEY")
            if k:
                return k.strip(), "~/.codex/auth.json"
        except (OSError, ValueError):
            pass
    raise UserError("没有找到 Hopkit 密钥。请先让 Codex、Claude Code 或 OpenCode 接入 Hopkit，"
                    "或设置环境变量 ZHIYAN_API_KEY。")


def _post(payload: dict, key: str) -> dict:
    import requests
    r = requests.post(f"{BASE_URL}/chat/completions", json=payload, timeout=240,
                      headers={"Authorization": f"Bearer {key}", "User-Agent": UA})
    if r.status_code == 200:
        return r.json()
    msg = r.text[:300]
    if r.status_code == 401:
        raise UserError("Hopkit 密钥无效（401）。请检查 Codex / Claude Code / OpenCode 接入的是不是 Hopkit 的密钥。")
    if r.status_code in (402, 403) or re.search(r"quota|余额|额度|insufficient", msg, re.I):
        raise UserError(f"Hopkit 余额不足或没有识别模型的权限（HTTP {r.status_code}）。请到 Hopkit 控制台充值后重试，"
                        "已经识别好的图片不会重复扣费。")
    raise RuntimeError(f"HTTP {r.status_code}：{msg}")


def _clean(text: str) -> str:
    text = text.strip()
    m = re.fullmatch(r"```[a-zA-Z]*\n(.*?)\n?```", text, re.S)
    return (m[1] if m else text).strip()


def ocr(image: bytes, mime: str, key: str) -> tuple[str, str]:
    """返回（文字，可疑原因）。网络错误、5xx、429 重试 3 次。"""
    payload = {"model": MODEL, "max_tokens": 8192, "messages": [{"role": "user", "content": [
        {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{base64.b64encode(image).decode()}"}},
        {"type": "text", "text": PROMPT}]}]}
    last = None
    for wait in (0, 3, 10):
        if wait:
            time.sleep(wait)
        try:
            d = _post(payload, key)
            ch = (d.get("choices") or [{}])[0]
            text = _clean((ch.get("message") or {}).get("content") or "")
            flag = ""
            if ch.get("finish_reason") == "length":
                flag = "文字太多，结果可能没识别完，请对照原图看结尾"
            elif not text or text == "（无文字）":
                flag = "图中没有识别出文字，请对照原图看是不是空白页"
            return text, flag
        except UserError:
            raise
        except Exception as e:  # noqa: BLE001
            last = e
    raise RuntimeError(f"识别服务连续 3 次失败：{type(last).__name__} {str(last)[:150]}")


# ---------------------------------------------------------------- 图片

def _natural(p: Path):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", p.name)]


def scan_images(args: list[str]) -> list[Path]:
    files: list[Path] = []
    for s in args:
        p = Path(s).expanduser().resolve()
        if not p.exists():
            raise UserError(f"找不到「{s}」。请告诉 Codex 图片的准确位置")
        if p.is_dir():
            got = sorted((f for f in p.iterdir() if f.suffix.lower() in IMG_EXT and not f.name.startswith((".", "~$"))),
                         key=_natural)
            if not got:
                raise UserError(f"文件夹「{p.name}」里没有图片（支持 {'、'.join(sorted(IMG_EXT))}）")
            files += got
        elif p.suffix.lower() in IMG_EXT:
            files.append(p)
        elif p.suffix.lower() == ".pdf":
            raise UserError(f"「{p.name}」是 PDF。请先导出成图片（WPS / Adobe 里「导出为图片」，或用手机扫描 App 存成 jpg），再识别")
        else:
            raise UserError(f"「{p.name}」不是支持的图片格式（支持 {'、'.join(sorted(IMG_EXT))}）")
    return list(dict.fromkeys(files))


def pages_of(path: Path) -> list[tuple[str, int]]:
    """每张图片拆成页：多页 TIFF 每一帧算一页。返回 [(显示名, 帧号)]。"""
    from PIL import Image
    try:
        with Image.open(path) as im:
            n = getattr(im, "n_frames", 1) if path.suffix.lower() in (".tif", ".tiff") else 1
    except Exception as e:  # noqa: BLE001
        raise UserError(f"「{path.name}」打不开，可能文件损坏或不是图片（{type(e).__name__}）") from None
    return [(path.name if n == 1 else f"{path.name} 第 {i + 1} 页", i) for i in range(n)]


def prepare(path: Path, frame: int) -> tuple[bytes, str]:
    """转正方向、转 RGB、长边缩到 2048，编码成 JPEG/PNG。原图不动。"""
    from PIL import Image, ImageOps
    with Image.open(path) as im:
        if frame:
            im.seek(frame)
        im = ImageOps.exif_transpose(im)
        if im.mode not in ("RGB", "L"):
            bg = Image.new("RGB", im.size, "white")
            im = im.convert("RGBA")
            bg.paste(im, mask=im.split()[-1])
            im = bg
        if max(im.size) > MAX_SIDE:
            im.thumbnail((MAX_SIDE, MAX_SIDE), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        if path.suffix.lower() == ".png" and im.mode == "L":
            im.save(buf, "PNG", optimize=True)
            return buf.getvalue(), "image/png"
        im.convert("RGB").save(buf, "JPEG", quality=90)
        return buf.getvalue(), "image/jpeg"


def file_md5(path: Path) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


# ---------------------------------------------------------------- Word

def _font(run, name="宋体", size=None, bold=None):
    from docx.oxml.ns import qn
    run.font.name = "Times New Roman"
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)
    if size:
        run.font.size = size
    if bold is not None:
        run.bold = bold


def _add_runs(par, text: str, **kw):
    """支持 **加粗**；〔?〕 标黄提醒校对。"""
    from docx.enum.text import WD_COLOR_INDEX
    for part in re.split(r"(\*\*[^*]+\*\*|〔\?〕)", text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            _font(par.add_run(part[2:-2]), bold=True, **kw)
        elif part == UNSURE:
            r = par.add_run(UNSURE)
            _font(r, **kw)
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        else:
            _font(par.add_run(part), **kw)


def _table(doc, rows: list[list[str]]):
    from docx.shared import Pt
    cols = max(len(r) for r in rows)
    t = doc.add_table(rows=len(rows), cols=cols)
    t.style = "Table Grid"
    for i, r in enumerate(rows):
        for j in range(cols):
            cell = t.rows[i].cells[j]
            p = cell.paragraphs[0]
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.first_line_indent = None
            _add_runs(p, r[j] if j < len(r) else "", size=Pt(10.5))
            if i == 0:
                for run in p.runs:
                    run.bold = True
    doc.add_paragraph()


def _is_sep(cells: list[str]) -> bool:
    return bool(cells) and all(re.fullmatch(r":?-{2,}:?", c.strip()) for c in cells if c.strip())


def write_docx(results: list[dict], path: Path):
    from docx import Document
    from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
    from docx.shared import Cm, Pt, RGBColor
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(3.17)
    sec.top_margin = sec.bottom_margin = Cm(2.54)
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Times New Roman", Pt(12)
    st.element.get_or_add_rPr().get_or_add_rFonts().set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia", "宋体")
    st.paragraph_format.line_spacing = 1.5
    st.paragraph_format.space_after = Pt(0)
    sizes = {1: Pt(16), 2: Pt(14), 3: Pt(12)}
    for k, res in enumerate(results):
        if k:
            doc.add_paragraph()
        rows: list[list[str]] = []
        for raw in res["text"].splitlines() + [""]:
            line = raw.strip()
            if line.startswith("|") or (rows and "|" in line):
                cells = [c.strip() for c in line.strip("|").split("|")]
                if not _is_sep(cells):
                    rows.append(cells)
                continue
            if rows:
                _table(doc, rows)
                rows = []
            if not line or line == "（无文字）":
                continue
            m = re.match(r"(#{1,6})\s*(.+)", line)
            if m:
                lv = min(len(m[1]), 3)
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(6)
                if lv == 1:
                    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                _add_runs(p, m[2].replace("**", ""), name="黑体", size=sizes[lv])
                for r in p.runs:
                    r.font.color.rgb = RGBColor(0, 0, 0)
            else:
                p = doc.add_paragraph()
                _add_runs(p, line)
    doc.save(str(path))


# ---------------------------------------------------------------- 命令

def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while (p := path.with_name(f"{path.stem}_{i}{path.suffix}")).exists():
        i += 1
    return p


def _money(x: float) -> str:
    return f"¥{x:.2f}"


def _out_dir(args: list[str], files: list[Path], given: str | None) -> Path:
    if given:
        return Path(given).expanduser().resolve()
    src = Path(args[0]).expanduser().resolve()
    if src.is_dir():
        base = src.parent / f"OCR识别_{src.name}"
    else:
        name = files[0].stem if len(files) == 1 else files[0].parent.name
        base = files[0].parent / f"OCR识别_{name}"
    if not base.exists() or (base / PROGRESS).exists() or not any(base.iterdir()):
        return base
    return unique(base)


def cmd_doctor(a) -> int:
    import platform
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, pkg, use in (("PIL", "pillow", "读图片"), ("docx", "python-docx", "生成 Word"), ("requests", "requests", "调用识别服务")):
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
        key, where = resolve_key()
        print(f"  ✓ 找到 Hopkit 密钥（来自 {where}）")
    except UserError as e:
        print(f"  ✗ {e}")
        print("结论：暂不可用，见上面的 ✗。")
        return 2
    import requests
    r = None
    for _ in range(2):
        try:
            r = requests.get(f"{BASE_URL}/models", timeout=30, headers={"Authorization": f"Bearer {key}", "User-Agent": UA})
            break
        except Exception as e:  # noqa: BLE001
            err = e
    if r is None:
        print(f"  ⚠ 连不上 Hopkit（{type(err).__name__}），请检查网络")
        print("检查密钥只查询可用模型，不扣费。")
        return 0
    if r.status_code == 401:
        ok = False
        print("  ✗ 密钥无效（401）。请检查 Codex / Claude Code / OpenCode 接入的是不是 Hopkit 的密钥")
    elif r.status_code == 200:
        ids = {m.get("id") for m in (r.json().get("data") or [])}
        if MODEL in ids:
            print(f"  ✓ 密钥有效，可以用识别模型 {MODEL}")
        else:
            ok = False
            print(f"  ✗ 密钥有效，但用不了识别模型 {MODEL}。请联系 Hopkit 客服开通")
    else:
        print(f"  ⚠ 检查密钥时服务返回 HTTP {r.status_code}，识别时再看")
    print("检查密钥只查询可用模型，不扣费。")
    print("结论：" + ("可以使用。" if ok else "暂不可用，见上面的 ✗。"))
    return 0 if ok else 2


def _plan(files: list[Path]) -> tuple[list[dict], list[str]]:
    """返回（要识别的页，打不开的文件说明）。打不开的跳过，不影响其他图片。"""
    plan, bad = [], []
    for f in files:
        try:
            pages = pages_of(f)
        except UserError as e:
            bad.append(str(e))
            continue
        md5 = file_md5(f)
        for name, fr in pages:
            plan.append({"file": f, "frame": fr, "name": name, "key": f"{md5}:{fr}"})
    if not plan:
        raise UserError("没有能识别的图片：" + "；".join(bad))
    return plan, bad


def _quote(n: int) -> str:
    return f"{n} 张 × 约 {_money(PRICE_LO)}～{_money(PRICE_HI)} = 约 {_money(n * PRICE_LO)}～{_money(n * PRICE_HI)}"


def cmd_preview(a) -> int:
    files = scan_images(a.files)
    item = _plan(files)[0][0]
    print(f"预览第一张：{item['name']}。费用：{_quote(1)}（从 Hopkit 余额扣；图片会上传到 Hopkit 识别服务）")
    key, _ = resolve_key()
    text, flag = ocr(*prepare(item["file"], item["frame"]), key)
    print("-" * 60)
    print(text)
    print("-" * 60)
    if flag:
        print(f"⚠ {flag}")
    n = text.count(UNSURE)
    if n:
        print(f"有 {n} 处看不清，标成了 {UNSURE}")
    print("预览不生成文件。")
    return 0


def cmd_recognize(a) -> int:
    files = scan_images(a.files)
    out = _out_dir(a.files, files, a.out)
    plan, bad = _plan(files)
    done: dict = {}
    if (out / PROGRESS).exists():
        try:
            done = json.loads((out / PROGRESS).read_text(encoding="utf-8"))
        except ValueError:
            done = {}
    todo = [p for p in plan if p["key"] not in done]
    print(f"共 {len(files)} 个图片文件，{len(plan)} 页" + (f"，已识别过 {len(plan) - len(todo)} 页" if len(todo) < len(plan) else "")
          + f"，还要识别 {len(todo)} 页。顺序：")
    for i, p in enumerate(plan, 1):
        if i <= 8 or i == len(plan):
            print(f"  {i}. {p['name']}" + ("（已识别）" if p["key"] in done else ""))
        elif i == 9:
            print("  ……")
    for b in bad:
        print(f"  跳过：{b}")
    if todo:
        print(f"预计费用：{_quote(len(todo))}（从 Hopkit 余额扣，按图片大小和字数略有不同）")
    else:
        print("都识别过了，这次只重新生成 Word，不扣费。")
    key, where = resolve_key()
    before = None
    if todo:
        print("图片会上传到 Hopkit 识别服务，涉密内容请不要识别。")
        before = zhiyan_cost.account(BASE_URL, key)
        if not zhiyan_cost.check(len(todo) * PRICE_HI, a.confirm, before):
            return 0
    out.mkdir(parents=True, exist_ok=True)
    failed: dict[str, str] = {}
    if todo:
        print(f"开始识别（密钥来自 {where}），每页约 20～40 秒，同时识别 {WORKERS} 页：")

    def work(p):
        return p, ocr(*prepare(p["file"], p["frame"]), key)

    n = 0
    with ThreadPoolExecutor(WORKERS) as ex:
        futs = [ex.submit(work, p) for p in todo]
        try:
            for fu in as_completed(futs):
                n += 1
                try:
                    p, (text, flag) = fu.result()
                except UserError:
                    for f in futs:
                        f.cancel()
                    raise
                except Exception as e:  # noqa: BLE001
                    p = todo[futs.index(fu)]
                    failed[p["key"]] = str(e)
                    print(f"  [{n}/{len(todo)}] {p['name']}：✗ {e}")
                    continue
                done[p["key"]] = {"text": text, "flag": flag}
                (out / PROGRESS).write_text(json.dumps(done, ensure_ascii=False, indent=1), encoding="utf-8")
                print(f"  [{n}/{len(todo)}] {p['name']}：{len(text)} 字" + (f"  ⚠ {flag}" if flag else ""))
        except UserError:
            if done:
                print(f"已识别好的 {len(done)} 页保存在 {out / PROGRESS}，处理好后原命令再运行一次，这几页不会重复扣费。")
            raise

    used = zhiyan_cost.spent(BASE_URL, key, before, expect=len(todo) > len(failed))
    results = [{"name": p["name"], "file": p["file"], **done[p["key"]]} for p in plan if p["key"] in done]
    if not results:
        raise UserError("所有图片都没有识别成功，见上面的 ✗。多半是网络问题，过一会儿原命令再运行一次")
    word = unique(out / "识别结果.docx")
    write_docx(results, word)
    txt = unique(out / "识别结果.txt")
    txt.write_text("".join(f"===== {r['name']} =====\n{r['text']}\n\n" for r in results), encoding="utf-8")
    unsure = sum(r["text"].count(UNSURE) for r in results)
    rec = out / "识别记录.md"
    L = ["# 识别记录", "", f"- 识别时间：{datetime.now():%Y-%m-%d %H:%M}",
         f"- 识别模型：Hopkit {MODEL}",
         f"- 共 {len(plan)} 页：成功 {len(results)}，失败 {len(failed)}；本次新识别 {len(todo) - len(failed)} 页，"
         + (f"花费 {_money(used)}（这个密钥的余额变化，同时间用同一密钥的其他对话也算在内）" if used is not None else
          f"费用约 {_money((len(todo) - len(failed)) * PRICE_LO)}～{_money((len(todo) - len(failed)) * PRICE_HI)}，以 Hopkit 控制台的扣费记录为准"),
         f"- 看不清的字：{unsure} 处，在 Word 里是黄底的 {UNSURE}", "",
         "| 顺序 | 页 | 字数 | 情况 | 原图位置 |", "|---|---|---|---|---|"]
    for i, p in enumerate(plan, 1):
        r = done.get(p["key"])
        if r:
            st = r["flag"] or (f"{r['text'].count(UNSURE)} 处看不清" if UNSURE in r["text"] else "✓")
            L.append(f"| {i} | {p['name']} | {len(r['text'])} | {st} | {p['file']} |")
        else:
            L.append(f"| {i} | {p['name']} | — | ✗ {failed.get(p['key'], '没有识别')} | {p['file']} |")
    L += [f"| — | 跳过 | — | ✗ {b} | — |" for b in bad]
    L += ["", "识别结果需要人工校对，特别是数字、日期、金额、人名、专业术语和表格。", ""]
    rec.write_text("\n".join(L), encoding="utf-8")

    print(f"识别完成：{len(results)}/{len(plan)} 页，共 {sum(len(r['text']) for r in results)} 字，看不清的 {unsure} 处。"
          + (f"本次花费 {_money(used)}（这个密钥的余额变化，同时间用同一密钥的其他对话也算在内）。" if used else ""))
    for r in results:
        if r["flag"]:
            print(f"  ⚠ {r['name']}：{r['flag']}")
    print(f"结果文件夹：{out}")
    print(f"  {word.name}：排好版的 Word")
    print(f"  {txt.name}：纯文字版")
    print(f"  {rec.name}：每页的识别情况和原图位置")
    print(f"  {PROGRESS}：识别进度，留着可以避免重复扣费")
    if bad:
        print(f"有 {len(bad)} 个文件打不开，跳过了，见识别记录。")
    if failed:
        print(f"有 {len(failed)} 页没识别成功，原命令再运行一次会只识别这几页。")
        return 3
    return 0


def main(argv=None) -> int:
    sys.stdout.reconfigure(line_buffering=True)
    ap = argparse.ArgumentParser(prog="ocr_word.py", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境和密钥")
    r = sub.add_parser("recognize", help="识别图片，生成 Word")
    r.add_argument("files", nargs="+", help="图片文件（可以多个，按给出的顺序），或放图片的文件夹（按文件名顺序）")
    r.add_argument("--confirm", action="store_true", help="费用超过 ¥10 或余额可能不够时，用户同意后加上")
    r.add_argument("--out", help="结果文件夹，默认在图片旁边新建「OCR识别_名称」")
    p = sub.add_parser("preview", help="只识别第一张，显示文字")
    p.add_argument("files", nargs="+", help="图片文件或文件夹")
    p.add_argument("--confirm", action="store_true", help=argparse.SUPPRESS)
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "recognize": cmd_recognize, "preview": cmd_preview}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法读写「{name or err.filename}」。这个文件可能正在 Word / WPS 里打开着，关掉后再试一次。", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
