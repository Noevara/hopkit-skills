"""临时目录。Windows 上 Python 3.12.4 起 tempfile.mkdtemp / TemporaryDirectory 建的目录只给本人账户访问，
Codex 沙箱的受限令牌进不去（往里写文件就报拒绝访问），所以用普通 mkdir 建，权限跟着系统临时目录走。"""
from __future__ import annotations

import contextlib
import shutil
import tempfile
import uuid
from pathlib import Path


def make_tmp(prefix: str = "zy-") -> Path:
    """建一个空的临时目录，用完自己删。"""
    base = Path(tempfile.gettempdir())
    while True:
        d = base / f"{prefix}{uuid.uuid4().hex[:10]}"
        try:
            d.mkdir()
            return d
        except FileExistsError:
            continue


@contextlib.contextmanager
def work_tmp(prefix: str = "zy-"):
    """with work_tmp() as tmp: … 结束时连同里面的文件一起删掉。"""
    d = make_tmp(prefix)
    try:
        yield d
    finally:
        shutil.rmtree(d, ignore_errors=True)
