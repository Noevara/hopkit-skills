"""用 LibreOffice 把申请书转成 PDF 统计页数（没装 LibreOffice 时返回 None，由清单标「需人工确认」）。"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
from pathlib import Path

from zy_tmp import work_tmp


def find_soffice() -> str | None:
    env = os.environ.get("ZHIYAN_SOFFICE")
    if env and Path(env).exists():
        return env
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in ("/Applications/LibreOffice.app/Contents/MacOS/soffice",
              r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/usr/bin/soffice", "/opt/libreoffice/program/soffice"):
        if Path(p).exists():
            return p
    return None


def pdf_pages(pdf: Path) -> int | None:
    data = pdf.read_bytes()
    counts = [int(x) for x in re.findall(rb"/Type\s*/Pages\b[^>]*?/Count\s+(\d+)", data)]
    counts += [int(x) for x in re.findall(rb"/Count\s+(\d+)[^>]*?/Type\s*/Pages\b", data)]
    if counts:
        return max(counts)
    n = len(re.findall(rb"/Type\s*/Page(?!s)\b", data))
    return n or None


def convert(docx: Path, dest: Path | None) -> tuple[int | None, Path | None, str]:
    """返回（页数, 保存的 PDF, 说明）。"""
    soffice = find_soffice()
    if not soffice:
        return None, None, "本机没有找到 LibreOffice，页数没有自动统计"
    with work_tmp() as tmp:
        src = tmp / "in.docx"
        shutil.copyfile(docx, src)  # 复制一份再转换，原文件不动
        try:
            r = subprocess.run([soffice, "--headless", f"-env:UserInstallation={Path(tmp, 'profile').as_uri()}",
                                "--convert-to", "pdf", "--outdir", tmp, str(src)],
                               capture_output=True, text=True, timeout=240)
        except (subprocess.TimeoutExpired, OSError) as e:
            return None, None, f"LibreOffice 转 PDF 没有成功（{type(e).__name__}），页数没有自动统计"
        made = tmp / "in.pdf"
        if r.returncode != 0 or not made.exists():
            return None, None, "LibreOffice 转 PDF 没有成功，页数没有自动统计"
        n = pdf_pages(made)
        saved = None
        if dest is not None:
            shutil.copyfile(made, dest)
            saved = dest
        return n, saved, "LibreOffice 转 PDF 统计"
