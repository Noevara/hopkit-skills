"""外文文献对照翻译：保留原排版，把外文论文 PDF 翻成中文版和中英对照版。

  doctor     检查运行环境、Hopkit 密钥，准备版面模型和字体（只查询，不扣费）
  translate  翻译论文。先报页数、字数和费用；超过 ¥10 或余额不够时要加 --confirm 才翻译

版面分析和排版由开源项目 BabelDOC（AGPL-3.0）完成，在本机运行；翻译调用 Hopkit。
"""

from __future__ import annotations

import argparse
import asyncio
import csv
import json
import logging
import os
import re
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path

import zhiyan_cost
import zy_privacy as zp
from zy_tmp import make_tmp

BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
DEFAULT_MODEL = "gpt-5.6-terra"
MODEL = os.environ.get("ZHIYAN_TRANSLATE_MODEL", DEFAULT_MODEL)
UA = "zhiyan-paper-translate/1.0"
# 实测（terra）：每千字符 ¥0.007～0.012，提取术语再多约 25%
PRICE_K_LO, PRICE_K_HI, TERMS_FACTOR = 0.007, 0.015, 1.3
QPS = 6
NOTICE = "译文由 AI 生成，仅限个人阅读、学习使用，不得传播或发表；引用请以原文为准。"

STAGES = {
    "Parse PDF and Create Intermediate Representation": "读取 PDF",
    "DetectScannedFile": "检查是不是扫描件",
    "Parse Page Layout": "分析版面",
    "Parse Table": "分析表格",
    "Parse Paragraphs": "识别段落",
    "Parse Formulas and Styles": "识别公式和格式",
    "Automatic Term Extraction": "提取术语",
    "Translate Paragraphs": "翻译段落",
    "Typesetting": "排版",
    "Add Fonts": "嵌入字体",
    "Generate drawing instructions": "生成页面",
    "Subset font": "压缩字体",
    "Save PDF": "保存 PDF",
}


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


DIRECT = False  # 系统代理连不上 Hopkit 时改成直连


def _get(path: str, key: str):
    """先按系统网络设置（含代理）连，连不上再试直连；记住能用的方式，翻译时沿用。"""
    global DIRECT
    import requests
    last = None
    for wait, direct in ((0, DIRECT), (0, not DIRECT), (3, DIRECT), (3, not DIRECT)):
        time.sleep(wait)
        s = requests.Session()
        s.trust_env = not direct
        try:
            r = s.get(f"{BASE_URL}{path}", timeout=20, headers={"Authorization": f"Bearer {key}", "User-Agent": UA})
            DIRECT = direct
            return r
        except Exception as e:  # noqa: BLE001
            last = e
    raise RuntimeError(f"连不上 Hopkit（{type(last).__name__}），请检查网络")


def check_key(key: str) -> None:
    """查可用模型，不扣费。密钥无效或令牌额度用完时网关都返回 401。"""
    r = _get("/models", key)
    if r.status_code == 401:
        raise UserError("Hopkit 拒绝了这个密钥（401）：密钥无效，或者余额 / 令牌额度已经用完。"
                        "请到 Hopkit 控制台查看余额，或检查 Codex / Claude Code / OpenCode 接入的是不是 Hopkit 的密钥。")
    if r.status_code != 200:
        raise RuntimeError(f"检查密钥时服务返回 HTTP {r.status_code}")
    ids = {m.get("id") for m in (r.json().get("data") or [])}
    if MODEL not in ids:
        raise UserError(f"密钥有效，但用不了翻译模型 {MODEL}。请联系 Hopkit 客服开通")


# ---------------------------------------------------------------- PDF

def parse_pages(spec: str | None, n: int) -> list[int]:
    if not spec:
        return list(range(1, n + 1))
    s = spec.replace("，", ",").replace("～", "-").replace("~", "-").replace(" ", "")
    if not re.fullmatch(r"(\d*-?\d*)(,\d*-?\d*)*", s) or not re.search(r"\d", s):
        raise UserError(f"页码「{spec}」写法不对。例：1-5 或 1,3,8-10")
    pages: set[int] = set()
    for part in s.split(","):
        if "-" in part:
            a, b = part.split("-")
            pages.update(range(int(a or 1), min(int(b) if b else n, n) + 1))
        elif part:
            pages.add(int(part))
    pages = {p for p in pages if 1 <= p <= n}
    if not pages:
        raise UserError(f"页码「{spec}」超出范围，这篇 PDF 一共 {n} 页")
    return sorted(pages)


def pages_text(pages: list[int]) -> str:
    out, start = [], None
    for p in pages + [None]:
        if start is None:
            start = prev = p
        elif p == prev + 1:
            prev = p
        else:
            out.append(f"{start}" if start == prev else f"{start}-{prev}")
            start = prev = p
    return ",".join(out)


def inspect_pdf(path: Path, spec: str | None) -> dict:
    import pymupdf
    if path.suffix.lower() != ".pdf":
        raise UserError(f"「{path.name}」不是 PDF。只能翻译 PDF 文件")
    try:
        doc = pymupdf.open(path)
    except Exception as e:  # noqa: BLE001
        raise UserError(f"「{path.name}」打不开，可能文件损坏（{type(e).__name__}）") from None
    with doc:
        if doc.needs_pass:
            raise UserError(f"「{path.name}」有打开密码。请先用 PDF 阅读器去掉密码另存一份再翻译")
        producer = (doc.metadata or {}).get("producer") or ""
        if "BabelDOC" in producer and "Translation_generated_by_AI" in producer:
            raise UserError(f"「{path.name}」是翻译生成的 PDF，不能再翻译。请给原文 PDF")
        n = doc.page_count
        if n == 0:
            raise UserError(f"「{path.name}」里没有页面，可能下载不完整。请重新下载")
        pages = parse_pages(spec, n)
        chars = [len(doc[p - 1].get_text()) for p in pages]
    total = sum(chars)
    empty = sum(1 for c in chars if c < 50)
    if total < 100 * len(pages) and empty > len(pages) / 2:
        raise UserError(f"「{path.name}」基本没有文字层，像是扫描件或图片 PDF，没法直接翻译，也没有扣费。"
                        "可以先用「扫描件转 Word」（zhiyan-ocr-word）识别文字，再让 Codex 翻译")
    return {"pages": n, "selected": pages, "chars": total, "empty": empty}


def quote(chars: int, terms: bool) -> tuple[float, float]:
    f = TERMS_FACTOR if terms else 1
    return max(0.01, chars / 1000 * PRICE_K_LO * f), max(0.02, chars / 1000 * PRICE_K_HI * f)


def load_glossary(path: str, tmp: Path):
    """读用户的术语表（两列：原文,译文），转成 BabelDOC 要的格式。"""
    from babeldoc.glossary import Glossary
    p = Path(path).expanduser().resolve()
    if not p.is_file():
        raise UserError(f"找不到术语表「{path}」")
    raw = p.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise UserError(f"术语表「{p.name}」编码不认识，请另存为 UTF-8 的 CSV")
    rows = [r for r in csv.reader(text.splitlines()) if len(r) >= 2 and r[0].strip() and r[1].strip()]
    if rows and rows[0][0].strip().lower() in ("source", "原文", "英文", "术语", "term"):
        rows = rows[1:]
    if not rows:
        raise UserError(f"术语表「{p.name}」是空的。格式：每行「原文,译文」，例如 attention,注意力")
    out = tmp / "glossary.csv"
    with out.open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["source", "target"])
        w.writerows([r[0].strip(), r[1].strip()] for r in rows)
    return Glossary.from_csv(out, "zh"), len(rows)


# ---------------------------------------------------------------- 翻译

class Watch(logging.Handler):
    """数一数出错和退回纯文字翻译的段落；遇到密钥 / 余额问题立刻停下，免得白跑。"""

    def __init__(self, logfile: Path):
        super().__init__(logging.WARNING)
        self.errors = 0
        self.fallback = 0
        self.auth = ""
        self.config = None
        self.file = logfile.open("w", encoding="utf-8")

    def emit(self, record):
        msg = record.getMessage()
        try:
            self.file.write(f"{record.levelname} {record.name}: {msg[:600]}\n")
        except Exception:  # noqa: BLE001
            pass
        if "Fallback to simple translation" in msg:
            self.fallback += 1
        if "Error translating paragraph" in msg:
            self.errors += 1
            if not self.auth and re.search(r"Error code: (401|402|403)|Invalid token|quota|余额|额度", msg, re.I):
                self.auth = msg
                if self.config is not None:
                    self.config.cancel_translation()


def quiet_logging(watch: Watch):
    logging.basicConfig(level=logging.INFO, handlers=[watch], force=True)
    for name in ("httpx", "httpcore", "openai", "http11", "peewee", "pdfminer"):
        lg = logging.getLogger(name)
        lg.setLevel(logging.CRITICAL)
        lg.propagate = False


def warmup():
    from babeldoc.assets import assets
    t = time.time()
    assets.warmup()
    return time.time() - t


def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while (p := path.with_name(f"{path.stem}_{i}{path.suffix}")).exists():
        i += 1
    return p


def run_babeldoc(a, src: Path, info: dict, key: str, tmp: Path, watch: Watch):
    import babeldoc.format.pdf.high_level as hl
    from babeldoc.babeldoc_exception.BabelDOCException import (ExtractTextError, InputFileGeneratedByBabelDOCError,
                                                               ScannedPDFError)
    from babeldoc.docvision.doclayout import DocLayoutModel
    from babeldoc.format.pdf.translation_config import TranslationConfig, WatermarkOutputMode
    from babeldoc.translator.translator import OpenAITranslator, set_translate_rate_limiter

    hl.init()
    glossaries = []
    if a.glossary:
        g, n = load_glossary(a.glossary, tmp)
        glossaries.append(g)
        print(f"术语表：{n} 条")
    translator = OpenAITranslator(lang_in=a.lang, lang_out="zh", model=MODEL, base_url=BASE_URL, api_key=key)
    import httpx
    translator.client = translator.client.with_options(
        default_headers={"User-Agent": UA}, max_retries=4, timeout=180,
        http_client=httpx.Client(trust_env=not DIRECT, timeout=180,
                                 limits=httpx.Limits(max_connections=None, max_keepalive_connections=None)))
    set_translate_rate_limiter(QPS)
    layout = DocLayoutModel.load_onnx()
    selected = info["selected"]
    config = TranslationConfig(
        input_file=str(src), font=None,
        pages=None if len(selected) == info["pages"] else pages_text(selected),
        output_dir=str(tmp / "out"), translator=translator, term_extraction_translator=translator,
        lang_in=a.lang, lang_out="zh", qps=QPS, pool_max_workers=QPS, doc_layout_model=layout,
        watermark_output_mode=WatermarkOutputMode.NoWatermark, auto_extract_glossary=a.terms,
        save_auto_extracted_glossary=a.terms, use_alternating_pages_dual=a.alternate,
        only_include_translated_page=len(selected) < info["pages"], glossaries=glossaries,
        working_dir=str(tmp / "work"), use_rich_pbar=False, report_interval=1.0)
    getattr(layout, "init_font_mapper", lambda _c: None)(config)
    watch.config = config

    async def go():
        shown, step = "", -1
        async for ev in hl.async_translate(config):
            t = ev["type"]
            if t in ("progress_start", "progress_update"):
                name = STAGES.get(ev["stage"].split(" (")[0], ev["stage"])
                if name != shown:
                    shown, step = name, -1
                    print(f"  {name}……")
                total = ev.get("stage_total") or 0
                if name in ("翻译段落", "提取术语") and total > 1:
                    k = int(ev.get("stage_current", 0) * 10 / total)
                    if k > step:
                        step = k
                        print(f"    {ev.get('stage_current', 0)}/{total} 段（{k * 10}%）")
            elif t == "finish":
                return ev["translate_result"]
            elif t == "error":
                return ev["error"]
        return None

    t0 = time.time()
    res = asyncio.run(go())
    if watch.auth:
        sys.unraisablehook = lambda _u: None  # 取消后 BabelDOC 线程池回收时会打印 CancelledError 栈，无用
        raise UserError("Hopkit 中途拒绝了请求：余额 / 令牌额度用完了，或者密钥失效。"
                        "已经翻好的段落存在本机缓存里，到 Hopkit 控制台充值后，原命令再运行一次，这些段落不会重复扣费。")
    if not hasattr(res, "mono_pdf_path"):
        err = res
        if isinstance(err, ScannedPDFError):
            raise UserError("这是扫描件（页面是图片），没法直接翻译。可以先用「扫描件转 Word」（zhiyan-ocr-word）识别文字")
        if isinstance(err, InputFileGeneratedByBabelDOCError):
            raise UserError("这是翻译生成的 PDF，不能再翻译。请给原文 PDF")
        if isinstance(err, ExtractTextError):
            raise UserError("这个 PDF 抽不出正常文字（可能是扫描件，或用了特殊字体编码）。"
                            "可以先用「扫描件转 Word」（zhiyan-ocr-word）识别文字")
        raise RuntimeError(f"翻译中断（{getattr(err, '__name__', None) or type(err).__name__}：{str(err)[:200]}）")
    return res, translator, time.time() - t0


def cmd_translate(a) -> int:
    src = Path(a.pdf).expanduser().resolve()
    if not src.is_file():
        raise UserError(f"找不到「{a.pdf}」。请告诉 Codex 论文 PDF 的准确位置")
    zp.require(a, [src], mode="marks")
    info = inspect_pdf(src, a.pages)
    sel = info["selected"]
    lo, hi = quote(info["chars"], a.terms)
    out = Path(a.out).expanduser().resolve() if a.out else src.parent / f"翻译_{src.stem}"
    print(f"「{src.name}」共 {info['pages']} 页" + (f"，这次翻第 {pages_text(sel)} 页（{len(sel)} 页）" if len(sel) < info["pages"] else "")
          + f"，约 {info['chars']:,} 个字符。")
    if info["empty"]:
        print(f"  其中 {info['empty']} 页几乎没有文字（图片页、空白页或扫描页），这些页不翻译")
    lo_m, hi_m = max(1, len(sel) // 5), max(2, len(sel) // 3)
    if a.terms:
        lo_m, hi_m = lo_m + 2, hi_m + 5
    print(f"预计费用：约 ¥{lo:.2f}～¥{hi:.2f}（从 Hopkit 余额扣；模型 {MODEL}"
          + ("，含提取术语" if a.terms else "") + f"）；用时约 {lo_m}～{hi_m} 分钟。")
    if MODEL != DEFAULT_MODEL:
        print(f"  注意：费用按默认模型 {DEFAULT_MODEL} 估算，换成 {MODEL} 可能贵好几倍")
    print("论文文字会发到 Hopkit 翻译。")
    key, where = resolve_key()
    before = zhiyan_cost.account(BASE_URL, key)
    if not zhiyan_cost.check(hi, a.confirm, before):
        return 0

    check_key(key)
    print("准备版面模型和字体（第一次约 340 MB、要几分钟，以后几秒）……")
    try:
        warmup()
    except SystemExit:
        raise UserError("版面模型和字体下载失败，多半是网络问题。过一会儿原命令再运行一次") from None
    out.mkdir(parents=True, exist_ok=True)
    tmp = make_tmp("zhiyan-pt-")
    watch = Watch(tmp / "log.txt")
    quiet_logging(watch)
    print(f"开始翻译（密钥来自 {where}，模型 {MODEL}）：")
    try:
        res, tr, secs = run_babeldoc(a, src, info, key, tmp, watch)
        moved = {}
        for label, p in (("中文", res.mono_pdf_path), ("对照", res.dual_pdf_path)):
            if p and Path(p).exists():
                dst = unique(out / f"{src.stem}_{label}.pdf")
                shutil.move(str(p), dst)
                moved[label] = dst
        gl = None
        if a.terms and res.auto_extracted_glossary_path and Path(res.auto_extracted_glossary_path).exists():
            gl = unique(out / "自动提取的术语.csv")
            shutil.move(str(res.auto_extracted_glossary_path), gl)
        if not moved:
            raise RuntimeError("没有生成译文 PDF")
        logcopy = None
        if watch.errors:
            watch.file.flush()
            logcopy = unique(out / "翻译日志.txt")
            shutil.copy(tmp / "log.txt", logcopy)
    finally:
        watch.file.close()
        logging.getLogger().removeHandler(watch)
        shutil.rmtree(tmp, ignore_errors=True)

    pt, ct = tr.prompt_token_count.value, tr.completion_token_count.value
    cost = zhiyan_cost.spent(BASE_URL, key, before, expect=bool(pt))
    if cost is not None and pt and cost <= 0:
        cost = None
    cost_s = f"¥{cost:.2f}（这个密钥的余额变化，同时间用同一密钥的其他对话也算在内）" if cost is not None else "以 Hopkit 控制台的扣费记录为准"

    rec = unique(out / "翻译记录.md")
    L = ["# 翻译记录", "", f"- 原文：{src}", f"- 翻译时间：{datetime.now():%Y-%m-%d %H:%M}，用时 {secs / 60:.1f} 分钟",
         f"- 页数：共 {info['pages']} 页，翻译第 {pages_text(sel)} 页", f"- 模型：Hopkit {MODEL}",
         f"- 用量：输入 {pt:,} tokens，输出 {ct:,} tokens", f"- 费用：{cost_s}"]
    if a.glossary:
        L.append(f"- 术语表：{a.glossary}")
    L += ["", "## 生成的文件", ""]
    if "中文" in moved:
        L.append(f"- `{moved['中文'].name}`：中文版，版式和原文一样")
    if "对照" in moved:
        L.append(f"- `{moved['对照'].name}`：对照版，" + ("原文页和中文页交替" if a.alternate else "左边原文、右边中文"))
    if gl:
        L.append(f"- `{gl.name}`：自动提取的术语和译法，可以改好后用 --glossary 再翻一次")
    L += ["", "## 需要留意", ""]
    if watch.errors:
        L.append(f"- ⚠ 有 {watch.errors} 段翻译失败，保留了原文（详情见 `{logcopy.name}`）。原命令再运行一次会补翻这几段，已翻好的不重复扣费")
    if watch.fallback:
        L.append(f"- {watch.fallback} 段格式太复杂，改成了纯文字翻译：内容在，个别粗体、斜体、上下标可能丢失")
    L += ["- 表格里的文字、图片里的文字不翻译，保留原文",
          "- 公式、参考文献保留原样；人名、机构名可能被译成中文，引用时以原文为准",
          "- 专业术语、数字、单位请对照原文核对", "", f"> {NOTICE}", ""]
    rec.write_text("\n".join(L), encoding="utf-8")

    print(f"翻译完成：{len(sel)} 页，用时 {secs / 60:.1f} 分钟，费用 {cost_s}。")
    print(f"结果文件夹：{out}")
    for label, p in moved.items():
        print(f"  {p.name}：{'中文版（原版式）' if label == '中文' else '中英对照版'}")
    if gl:
        print(f"  {gl.name}：自动提取的术语")
    print(f"  {rec.name}：页数、费用和需要留意的地方")
    if watch.fallback:
        print(f"  {watch.fallback} 段改成了纯文字翻译（个别粗斜体可能丢失）")
    print(NOTICE)
    if watch.errors:
        print(f"⚠ 有 {watch.errors} 段翻译失败，保留了原文。原命令再运行一次会补翻，已翻好的不重复扣费。")
        return 3
    return 0


def cmd_doctor(a) -> int:
    import platform
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()} {platform.machine()}）")
    ok = True
    for mod, pkg, use in (("babeldoc", "BabelDOC", "版面分析和排版"), ("pymupdf", "PyMuPDF", "读写 PDF"),
                          ("openai", "openai", "调用翻译服务"), ("requests", "requests", "查询密钥")):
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
        check_key(key)
        print(f"  ✓ 密钥有效，可以用翻译模型 {MODEL}")
        info = zhiyan_cost.account(BASE_URL, key)
        if info is not None:
            print(f"  ✓ {'这个密钥剩余额度' if info['scope'] == 'key' else '账户余额'}约 ¥{info['balance']:.2f}")
    except UserError as e:
        ok = False
        print(f"  ✗ {e}")
    except RuntimeError as e:
        print(f"  ⚠ {e}，翻译时再看")
    print("  准备版面模型和字体（第一次约 340 MB、要几分钟，以后几秒）……")
    logging.basicConfig(level=logging.ERROR)
    try:
        secs = warmup()
        print(f"  ✓ 版面模型和字体已就绪（{secs:.0f} 秒）")
    except (Exception, SystemExit) as e:  # noqa: BLE001
        ok = False
        print(f"  ✗ 版面模型和字体下载失败（{type(e).__name__}），多半是网络问题，过一会儿再试")
    print("检查只查询，不扣费。")
    print("结论：" + ("可以使用。" if ok else "暂不可用，见上面的 ✗。"))
    return 0 if ok else 2


def main(argv=None) -> int:
    sys.stdout.reconfigure(line_buffering=True)
    ap = argparse.ArgumentParser(prog="paper_translate.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查环境、密钥，准备模型和字体")
    t = sub.add_parser("translate", help="翻译论文 PDF")
    t.add_argument("pdf", help="论文 PDF")
    t.add_argument("--confirm", action="store_true", help="费用超过 ¥10 或余额可能不够时，用户同意后加上")
    t.add_argument("--pages", help="只翻某几页，如 1-5 或 1,3,8-10")
    t.add_argument("--terms", action="store_true", help="先自动提取术语，全文译法统一（多花约 25%%）")
    t.add_argument("--glossary", help="自己的术语表 CSV，每行「原文,译文」")
    t.add_argument("--alternate", action="store_true", help="对照版改成原文页、中文页交替（默认左右并排）")
    t.add_argument("--lang", default="en", help="原文语言，默认 en（英文）；如 de、fr、ja、ru")
    t.add_argument("--out", help="结果文件夹，默认在 PDF 旁边新建「翻译_论文名」")
    zp.add_args(t, full=False)
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "translate": cmd_translate}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法读写「{name or err.filename}」。这个文件可能正在 PDF 阅读器里打开着，关掉后再试一次。", file=sys.stderr)
        return 2
    except RuntimeError as err:
        print(f"出错了：{err}。过一会儿原命令再运行一次，已翻好的段落不会重复扣费。", file=sys.stderr)
        return 3


if __name__ == "__main__":
    sys.exit(main())
