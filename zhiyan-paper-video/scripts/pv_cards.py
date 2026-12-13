"""片头卡、片尾卡：题目、作者、期刊、DOI、出处说明（Pillow 本机画，不花钱）。"""
from __future__ import annotations

import os
import platform
import re
from pathlib import Path

INK, SUB, ACCENT, BG = "#1B2430", "#5A6675", "#0F7C82", "#FFFFFF"
CARDS = {"片头", "片尾"}


def font_files() -> tuple[tuple[str, int], tuple[str, int]]:
    """(常规, 粗体) 的 (字体文件, ttc 序号)。"""
    sysname = platform.system()
    if sysname == "Darwin":
        f = "/System/Library/Fonts/Hiragino Sans GB.ttc"
        if Path(f).exists():
            return (f, 0), (f, 2)
        f = "/System/Library/Fonts/STHeiti Medium.ttc"
        return (f, 1), (f, 1)
    if sysname == "Windows":
        d = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        for reg, bold in (("msyh.ttc", "msyhbd.ttc"), ("msyh.ttf", "msyhbd.ttf"), ("simhei.ttf", "simhei.ttf")):
            if (d / reg).exists():
                return (str(d / reg), 0), (str(d / bold if (d / bold).exists() else d / reg), 0)
        return ("arial.ttf", 0), ("arialbd.ttf", 0)
    for f in ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc"):
        if Path(f).exists():
            return (f, 2), (f.replace("Regular", "Bold"), 2)
    return ("DejaVuSans.ttf", 0), ("DejaVuSans-Bold.ttf", 0)


def _font(spec, size):
    from PIL import ImageFont
    try:
        return ImageFont.truetype(spec[0], size, index=spec[1])
    except OSError:
        return ImageFont.load_default()


# 冬青黑体缺这些字形，会画成方框
GLYPH = str.maketrans({"−": "-", "‑": "-", "‒": "-", "∼": "~", "∙": "·", "⁻": "-", "¹": "1", "²": "2", "³": "3",
                       "₂": "2", "₃": "3"})


def _wrap(draw, text: str, font, width: int, max_lines: int) -> list[str]:
    """按像素宽度折行：英文单词、数字不拆开，中文按字折。"""
    text = text.translate(GLYPH)
    # 括号里的短语（如「(10 authors)」）整体不拆
    tokens = re.findall(r"\([^()\s]+(?: [^()\s]+)?\)|[A-Za-z0-9][A-Za-z0-9.,;:()'’/&+%-]*|\s+|.", text)
    lines, cur = [], ""
    for tk in tokens:
        t = cur + tk
        if draw.textlength(t.rstrip(), font=font) <= width or not cur.strip():
            cur = t
        else:
            lines.append(cur.rstrip())
            cur = tk.lstrip()
    if cur.strip():
        lines.append(cur.rstrip())
    # 末行只剩一两个汉字（加标点）时，从上一行挪字下来
    while len(lines) >= 2 and len(re.findall(r"[㐀-鿿]", lines[-1])) < 3 and len(lines[-1]) < 5 \
            and re.search(r"[㐀-鿿]$", lines[-2]) and len(lines[-2]) > 4:
        lines[-2], lines[-1] = lines[-2][:-1], lines[-2][-1] + lines[-1]
    if len(lines) > max_lines:
        lines = lines[:max_lines]
        while lines[-1] and draw.textlength(lines[-1] + "…", font=font) > width:
            lines[-1] = lines[-1][:-1]
        lines[-1] = lines[-1].rstrip() + "…"
    return lines


def authors_text(au: list[str], lang: str) -> str:
    if not au:
        return ""
    if len(au) <= 3:
        return ", ".join(au)
    return ", ".join(au[:3]) + (f" 等 {len(au)} 位作者" if lang == "zh" else f" et al. ({len(au)} authors)")


def journal_text(meta: dict) -> str:
    j = meta.get("期刊") or ""
    bits = [j] if j else []
    if meta.get("卷"):
        bits.append(f"{meta['卷']}" + (f", {meta['页码']}" if meta.get("页码") else ""))
    if meta.get("年"):
        bits.append(f"({meta['年']})")
    return " ".join(bits)


def card(kind: str, meta: dict, size: tuple[int, int], out: Path, *, video_title: str = "", lang: str = "zh",
         note: str = "") -> Path:
    from PIL import Image, ImageDraw
    W, H = size
    reg, bold = font_files()
    im = Image.new("RGB", (W, H), BG)
    d = ImageDraw.Draw(im)
    s = min(W / 1080, H / 1100)  # 竖屏卡片区 1080×1290、横屏 1680×790 用同一套比例
    pad = round(80 * s)
    x, w = pad, W - pad * 2
    label = ("论文速读" if kind == "片头" else "参考文献") if lang == "zh" else ("Paper in brief" if kind == "片头" else "Reference")
    # 先排版量高度，再整体垂直居中（略偏上）
    blocks = [(label, _font(bold, round(40 * s)), ACCENT, round(50 * s), 1)]
    if kind == "片头":
        if video_title and video_title != meta.get("题目"):
            blocks += [(video_title, _font(bold, round(68 * s)), INK, round(36 * s), 3),
                       (meta.get("题目", ""), _font(reg, round(38 * s)), SUB, round(40 * s), 4)]
        else:
            blocks.append((meta.get("题目", ""), _font(bold, round(60 * s)), INK, round(44 * s), 5))
        blocks.append(("—", None, ACCENT, round(40 * s), 0))
        blocks += [(authors_text(meta.get("作者") or [], lang), _font(reg, round(34 * s)), INK, round(16 * s), 3),
                   (journal_text(meta), _font(bold, round(36 * s)), INK, round(16 * s), 2)]
        if meta.get("DOI"):
            blocks.append((f"DOI: {meta['DOI']}", _font(reg, round(30 * s)), SUB, 0, 2))
    else:
        from pv_paper import citation
        blocks.append((citation(meta, lang), _font(reg, round(36 * s)), INK, round(40 * s), 8))
        if note:
            blocks.append((note, _font(reg, round(30 * s)), SUB, round(20 * s), 3))
        blocks.append(("视频由论文内容整理，配音为 AI 合成；以原文为准" if lang == "zh"
                       else "Summarised from the paper; AI-generated voice. Please refer to the original.",
                       _font(reg, round(30 * s)), SUB, 0, 3))
    laid, total = [], 0
    for text, font, fill, gap, n in blocks:
        if font is None:
            laid.append((None, None, fill, gap))
            total += gap
            continue
        lines = _wrap(d, text, font, w, n) if text else []
        if not lines:
            continue
        laid.append((lines, font, fill, gap))
        total += len(lines) * round(font.size * 1.32) + gap
    y = max(round(40 * s), round((H - total) * 0.42))
    for lines, font, fill, gap in laid:
        if lines is None:
            d.line((x, y, x + round(120 * s), y), fill=fill, width=max(2, round(5 * s)))
        else:
            for ln in lines:
                d.text((x, y), ln, font=font, fill=fill)
                y += round(font.size * 1.32)
        y += gap
    im.save(out)
    return out
