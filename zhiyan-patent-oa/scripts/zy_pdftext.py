"""本机读文字版 PDF：按字的位置拼行（不上传）。

  pdf_pages(路径, col_gap=1.5) → 每页一段文字；同一行里隔得远（超过 col_gap 个字高）的两段之间放一个制表符，方便按列拆
  PdfError                      有密码、打不开时抛出，消息可以直接给用户看

只依赖 pypdfium2。和报销发票里读数电票的办法一样：文字层的存储顺序常常和版面不同，按坐标把同一高度的字拼成一行、从左到右排。
"""
from __future__ import annotations

from pathlib import Path


class PdfError(Exception):
    pass


def layout_text(tp, col_gap: float | None = None) -> str:
    try:
        n = tp.count_chars()
    except Exception:  # noqa: BLE001
        return ""
    chars = []
    for i in range(n):
        c = tp.get_text_range(i, 1)
        if not c or c.isspace():
            continue
        try:   # 用字体的框（loose），不用字形的框：小数点、「一」的字形框又扁又偏，会被拆到别的行
            l, b, r, t = tp.get_charbox(i, loose=True)
        except TypeError:
            l, b, r, t = tp.get_charbox(i)
        except Exception:  # noqa: BLE001
            continue
        h = t - b
        if h <= 0:
            continue
        chars.append(((b + t) / 2, l, r, h, c))
    if not chars:
        return ""
    chars.sort(key=lambda x: -x[0])
    lines: list[list] = []
    for ch in chars:
        cy, h = ch[0], ch[3]
        for ln in lines:      # 中心高度差不到字高一半的算同一行
            if abs(ln[0] - cy) < max(min(ln[1], h) * 0.5, 1.0):
                ln[2].append(ch)
                break
        else:
            lines.append([cy, h, [ch]])
    lines.sort(key=lambda ln: -ln[0])
    out = []
    for _, _, cs in lines:
        cs.sort(key=lambda x: x[1])
        s, last_r = "", None
        for _, l, r, h, c in cs:
            if last_r is not None:
                gap = l - last_r
                if col_gap is not None and gap > h * col_gap:
                    s += "\t"
                elif gap > h * 0.35:
                    s += " "
            s += c
            last_r = r
        out.append(s)
    return "\n".join(out)


def pdf_pages(path: Path, col_gap: float | None = 1.5) -> list[str]:
    import pypdfium2 as pdfium
    try:
        doc = pdfium.PdfDocument(str(path))
    except Exception as e:  # noqa: BLE001
        msg = str(e).lower()
        if "password" in msg or "encrypt" in msg:
            raise PdfError("PDF 有密码，请先去掉密码再给我") from None
        raise PdfError(f"PDF 打不开，可能文件损坏（{type(e).__name__}）") from None
    out = []
    try:
        for i in range(len(doc)):
            page = doc[i]
            tp = page.get_textpage()
            out.append(layout_text(tp, col_gap) or tp.get_text_range() or "")
            tp.close()
            page.close()
    finally:
        doc.close()
    return out
