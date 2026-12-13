"""本机字体检查：扫描系统字体目录，读出字体文件里的字体名，判断公文常用字体装没装。"""
from __future__ import annotations

import os
import struct
import sys
from pathlib import Path

# 公文用到的字体：显示名 → 字体文件里可能出现的名称（中文名、英文名）
FONT_ALIASES = {
    "方正小标宋简体": ["方正小标宋简体", "方正小标宋_GBK", "方正小标宋", "FZXiaoBiaoSong-B05S", "FZXiaoBiaoSong-B05",
                 "FZXiaoBiaoSong-B05S-GBK", "FZXBSJW--GB1-0"],
    "仿宋_GB2312": ["仿宋_GB2312", "FangSong_GB2312"],
    "楷体_GB2312": ["楷体_GB2312", "KaiTi_GB2312"],
    "黑体": ["黑体", "SimHei"],
    "仿宋": ["仿宋", "FangSong"],
    "楷体": ["楷体", "KaiTi"],
    "宋体": ["宋体", "SimSun"],
    "Times New Roman": ["Times New Roman"],
}

# 缺字体时的替代方案
FALLBACK = {
    "方正小标宋简体": "宋体（加粗）",
    "仿宋_GB2312": "仿宋",
    "楷体_GB2312": "楷体",
    "黑体": "（Windows 自带；Mac 装 Office 后会带上）",
    "仿宋": "华文仿宋",
    "楷体": "华文楷体",
    "宋体": "华文宋体",
}


def font_dirs():
    home = Path.home()
    if sys.platform == "darwin":
        return [Path("/System/Library/Fonts"), Path("/System/Library/Fonts/Supplemental"), Path("/Library/Fonts"),
                home / "Library/Fonts",
                Path("/Applications/Microsoft Word.app/Contents/Resources/DFonts"),
                Path("/Applications/wpsoffice.app/Contents/Resources/office6/fonts")]
    if os.name == "nt":
        win = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        local = Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts"
        return [win, local]
    return [Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), home / ".fonts", home / ".local/share/fonts"]


def _names_from_table(data, off):
    """解析 name 表，返回字体族名和全名。"""
    out = set()
    try:
        _fmt, count, str_off = struct.unpack(">HHH", data[off:off + 6])
        base = off + str_off
        for i in range(count):
            pid, eid, lid, nid, ln, so = struct.unpack(">HHHHHH", data[off + 6 + i * 12: off + 18 + i * 12])
            if nid not in (1, 4, 16):
                continue
            raw = data[base + so: base + so + ln]
            if pid in (0, 3):
                s = raw.decode("utf-16-be", "ignore")
            elif pid == 1:
                s = raw.decode("gb2312" if eid == 25 else "mac_roman", "ignore")
            else:
                continue
            s = s.strip("\x00 ").strip()
            if s:
                out.add(s)
    except struct.error:
        pass
    return out


def _font_names(path: Path):
    try:
        with open(path, "rb") as f:
            head = f.read(12)
            if len(head) < 12:
                return set()
            f.seek(0)
            data = f.read()
    except OSError:
        return set()
    offsets = [0]
    if data[:4] == b"ttcf":
        n = struct.unpack(">I", data[8:12])[0]
        offsets = list(struct.unpack(f">{n}I", data[12:12 + 4 * n]))
    names = set()
    for o in offsets:
        try:
            num = struct.unpack(">H", data[o + 4:o + 6])[0]
        except struct.error:
            continue
        for i in range(num):
            rec = data[o + 12 + i * 16: o + 28 + i * 16]
            if len(rec) < 16:
                break
            tag, _cs, toff, _ln = struct.unpack(">4sIII", rec)
            if tag == b"name":
                names |= _names_from_table(data, toff)
    return names


def scan():
    """返回 {字体名: 文件路径}。"""
    found = {}
    for d in font_dirs():
        if not d.exists():
            continue
        for root, _dirs, files in os.walk(d):
            for fn in files:
                if not fn.lower().endswith((".ttf", ".ttc", ".otf")):
                    continue
                p = Path(root) / fn
                for n in _font_names(p):
                    found.setdefault(n, str(p))
    return found


_CACHE = {}


def installed(name: str):
    """某字体是否已安装：返回文件路径或 None。"""
    if "all" not in _CACHE:
        _CACHE["all"] = scan()
    allf = _CACHE["all"]
    for alias in FONT_ALIASES.get(name, [name]):
        if alias in allf:
            return allf[alias]
    return None


def location_note(path):
    if not path:
        return ""
    if "Microsoft Word.app" in path:
        return "Office 自带（Word/WPS 可用，其他软件可能看不到）"
    if "wpsoffice" in path:
        return "WPS 自带"
    return "系统已安装"
