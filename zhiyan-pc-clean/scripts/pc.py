"""电脑清理·C盘清理：看 C 盘（Mac 是磁盘）被什么占满了——微信 QQ 缓存、下载文件夹、临时文件、旧安装包、大文件、重复文件，
逐项说能不能删、在哪删、怎么删。只列出来，不删任何东西。
不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import glob
import hashlib
import re
import heapq
import os
import platform
import shutil
import stat as st
import sys
import time
from datetime import datetime
from pathlib import Path

import pc_rules as R
import hk_route as hk

WIN_SKIP_ATTR = 0x1000 | 0x40000 | 0x400000   # 离线、云盘占位（OneDrive 没下到本机的）：不占本机空间
REPARSE = 0x400
GB = 1024 ** 3
MB = 1024 ** 2


# ---------- 大小 ----------
def human(n):
    if n >= GB:
        return f"{n / GB:.1f} GB"
    if n >= MB:
        return f"{n / MB:.0f} MB" if n >= 10 * MB else f"{n / MB:.1f} MB"
    return f"{n / 1024:.0f} KB"


def file_bytes(s):
    """文件实际占本机多少空间"""
    attrs = getattr(s, "st_file_attributes", 0)
    if attrs & WIN_SKIP_ATTR:
        return 0
    blocks = getattr(s, "st_blocks", None)
    if blocks is not None and os.name != "nt":
        return blocks * 512
    return s.st_size


class Walker:
    """遍历文件夹，带总时间上限；没权限的、链接、云盘占位都跳过"""

    def __init__(self, seconds):
        self.deadline = time.time() + seconds
        self.timeout = False
        self.denied = 0

    def left(self):
        if time.time() > self.deadline:
            self.timeout = True
        return not self.timeout

    def entries(self, root, skip=()):
        """逐个给出 (路径, stat)，只给文件"""
        stack = [root]
        n = 0
        while stack:
            d = stack.pop()
            try:
                it = os.scandir(d)
            except OSError:
                self.denied += 1
                continue
            with it:
                for e in it:
                    n += 1
                    if n % 2000 == 0 and not self.left():
                        return
                    try:
                        if e.is_symlink():
                            continue
                        if e.is_dir(follow_symlinks=False):
                            s = e.stat(follow_symlinks=False)
                            if getattr(s, "st_file_attributes", 0) & REPARSE:
                                continue
                            if skip and e.path in skip:
                                continue
                            stack.append(e.path)
                        else:
                            yield e.path, e.stat(follow_symlinks=False)
                    except OSError:
                        self.denied += 1

    def size(self, path):
        """一个文件或文件夹占多少；返回 (字节, 文件数, 能不能看)"""
        try:
            s = os.stat(path, follow_symlinks=False)
        except OSError:
            return 0, 0, os.path.exists(path) is False
        if getattr(s, "st_file_attributes", 0) & REPARSE:
            return 0, 0, True        # 链接、junction（比如 Application Data）：指向别处，不算
        if not st.S_ISDIR(s.st_mode):
            return file_bytes(s), 1, True
        try:
            os.scandir(path).close()
        except OSError:
            return 0, 0, False
        total = cnt = 0
        for _, s in self.entries(path):
            total += file_bytes(s)
            cnt += 1
        return total, cnt, True


# ---------- 本机文件夹 ----------
def detect_os(a):
    if getattr(a, "os", None):
        return a.os
    s = platform.system()
    return {"Windows": "win", "Darwin": "mac"}.get(s, "linux")


def places(osn, home):
    h = Path(home).expanduser()
    if osn == "win":
        local = Path(os.environ["LOCALAPPDATA"]) if os.environ.get("LOCALAPPDATA") and h == Path.home() \
            else h / "AppData" / "Local"
        roam = Path(os.environ["APPDATA"]) if os.environ.get("APPDATA") and h == Path.home() else h / "AppData" / "Roaming"
        drive = Path(h.anchor) if h == Path.home() and h.anchor else h.parent.parent
        sysd = Path(os.environ["SystemRoot"]) if os.environ.get("SystemRoot") and h == Path.home() else drive / "Windows"
        v = {"home": h, "docs": win_docs(h), "dl": win_downloads(h), "local": local, "roam": roam, "sys": sysd,
             "drive": drive}
    elif osn == "mac":
        v = {"home": h, "docs": h / "Documents", "dl": h / "Downloads", "lib": h / "Library",
             "cont": h / "Library" / "Containers", "grp": h / "Library" / "Group Containers"}
    else:
        v = {"home": h, "docs": h / "Documents", "dl": h / "Downloads"}
    return v


def win_docs(h):
    """「文档」可能被挪到别的盘：看注册表里的位置"""
    if os.name == "nt" and h == Path.home():
        try:
            import winreg
            k = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                               r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders")
            v = os.path.expandvars(winreg.QueryValueEx(k, "Personal")[0])
            if v and Path(v).is_dir():
                return Path(v)
        except OSError:
            pass
    return h / "Documents"


def win_downloads(h):
    if os.name == "nt" and h == Path.home():
        try:
            import winreg
            k = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                               r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders")
            v = os.path.expandvars(winreg.QueryValueEx(k, "{374DE290-123F-4565-9164-39C4925E467B}")[0])
            if v and Path(v).is_dir():
                return Path(v)
        except OSError:
            pass
    return h / "Downloads"


def wechat_old_root(v):
    """旧版微信改过保存位置的：位置写在 config/3ebffe94.ini 里"""
    ini = v["roam"] / "Tencent" / "WeChat" / "All Users" / "config" / "3ebffe94.ini"
    try:
        t = ini.read_text("utf-8", errors="ignore").strip()
    except OSError:
        return None
    if t and t != "MyDocument:" and Path(t).is_dir():
        return Path(t)
    return None


def expand(tpl, v):
    pat = tpl.format(**{k: glob.escape(str(x)) for k, x in v.items()})
    return [p for p in glob.glob(pat) if os.path.exists(p)]


def disk_lines(osn, home):
    out = []
    roots = []
    if osn == "win" and os.name == "nt":
        roots = [f"{c}:\\" for c in "CDEFGHIJ" if os.path.exists(f"{c}:\\")]
    else:
        roots = [str(Path(home).expanduser().anchor or "/")]
        if osn == "mac" and os.path.isdir("/System/Volumes/Data"):
            roots = ["/System/Volumes/Data"]
    warn = False
    for r in roots:
        try:
            u = shutil.disk_usage(r)
        except OSError:
            continue
        pct = u.free / u.total * 100 if u.total else 0
        bad = pct < R.LOW_FREE_PCT or u.free < R.LOW_FREE_GB * GB
        name = f"{r[0]} 盘" if osn == "win" and os.name == "nt" else "磁盘"
        out.append(f"{name}：共 {human(u.total)}，已用 {human(u.used)}（{100 - pct:.0f}%），剩 {human(u.free)}"
                   + ("  △ 剩得不多了" if bad else ""))
        warn = warn or (bad and (r.upper().startswith("C") or osn != "win"))
    return out, warn


# ---------- 扫一遍 ----------
def app_name(name):
    low = name.lower()
    for k, v in R.APP_NAMES:
        if k in low:
            return v
    return name


def is_link(e):
    try:
        return e.is_symlink() or bool(getattr(e.stat(follow_symlinks=False), "st_file_attributes", 0) & REPARSE)
    except OSError:
        return True


def is_under(p, q):
    """p 在 q 里面（不含相等）"""
    p, q = os.path.normcase(os.path.abspath(p)), os.path.normcase(os.path.abspath(q))
    return p != q and p.startswith(q.rstrip(os.sep) + os.sep)


def elsewhere(osn, p, v):
    """Windows 上不在 C 盘（系统盘）的位置：返回「在 D 盘」之类，在 C 盘返回空"""
    if osn != "win":
        return ""
    d = os.path.splitdrive(str(p))[0]
    sysd = os.path.splitdrive(str(v["drive"]))[0]
    if not d or not sysd or d.upper() == sysd.upper():
        return ""
    if d.startswith(("\\\\", "//")):
        return "在网络位置 / 共享文件夹"
    return f"在 {d[0].upper()} 盘"


def scan_spots(osn, v, w, min_bytes):
    rules = {"win": R.WIN, "mac": R.MAC}.get(osn, R.LINUX)
    items = []
    for name, level, tpls, how in rules:
        paths = []
        for t in tpls:
            try:
                paths += expand(t, v)
            except KeyError:
                continue
        if osn == "win" and name.startswith("微信") and wechat_old_root(v):
            root = wechat_old_root(v)
            sub = {"微信缓存": ["FileStorage/Cache"], "微信聊天里的文件、图片、视频": [
                "FileStorage/File", "FileStorage/Image", "FileStorage/Video", "FileStorage/MsgAttach"]}.get(name, [])
            for s in sub:
                paths += glob.glob(glob.escape(str(root / "WeChat Files")) + "/*/" + s)
        paths = list(dict.fromkeys(os.path.normpath(p) for p in paths))
        if paths:
            items.append({"name": name, "level": level, "paths": paths, "how": how,
                          "away": elsewhere(osn, paths[0], v)})
    claimed = [p for x in items for p in x["paths"]]
    for tpl, _ in R.GENERIC.get(osn, []):
        try:
            bases = expand(tpl, v)
        except KeyError:
            continue
        for b in bases:
            try:
                kids = [e.path for e in os.scandir(b) if e.is_dir(follow_symlinks=False) and not is_link(e)]
            except OSError:
                continue
            for k in kids:
                nk = os.path.normcase(os.path.normpath(k))
                if any(os.path.normcase(c) == nk or is_under(k, c) for c in claimed):
                    continue
                nm = app_name(os.path.basename(k))
                items.append({"name": nm, "level": R.LOOK, "paths": [os.path.normpath(k)],
                              "how": R.APP_HOW.get(nm, R.GENERIC_HOW), "generic": True})
    # 量大小
    sizes = {}
    for x in items:
        tot = cnt = 0
        ok = True
        for p in x["paths"]:
            if p not in sizes:
                sizes[p] = w.size(p)
            b, c, seen = sizes[p]
            tot += b
            cnt += c
            ok = ok and seen
        x["raw"], x["files"], x["seen"] = tot, cnt, ok
    # 套在别的项目里面的，从外面那个扣掉，免得算两遍
    allp = [(p, sizes[p][0]) for x in items for p in x["paths"]]
    for x in items:
        inner = [(p, b) for p, b in allp if any(is_under(p, q) for q in x["paths"])]
        top = [(p, b) for p, b in inner if not any(is_under(p, q) for q, _ in inner)]
        x["bytes"] = max(0, x["raw"] - sum(b for _, b in top))
        if top and x.get("generic"):
            x["name"] += "（其余）"
    # 同名的软件（多个文件夹）合并
    merged = {}
    for x in items:
        key = (x["name"], x["level"], x["how"])
        if key in merged:
            m = merged[key]
            m["paths"] += x["paths"]
            m["bytes"] += x["bytes"]
            m["seen"] = m["seen"] and x["seen"]
        else:
            merged[key] = dict(x)
    out = [x for x in merged.values() if x["bytes"] >= min_bytes or (not x["seen"] and x["level"] != R.KEEP)]
    out.sort(key=lambda x: (-x["bytes"]))
    return out


def old_files(folder, days, w):
    """下载文件夹里的安装包、压缩包，按多久没动排"""
    now = time.time()
    inst, arch = [], []
    for p, s in w.entries(folder):
        ext = os.path.splitext(p)[1].lower()
        age = (now - s.st_mtime) / 86400
        if age < days:
            continue
        if ext in R.INSTALLER:
            inst.append((p, file_bytes(s), age))
        elif ext in R.ARCHIVE or p.lower().endswith(".tar.gz"):
            arch.append((p, file_bytes(s), age))
    return sorted(inst, key=lambda x: -x[1]), sorted(arch, key=lambda x: -x[1])


def kind_of(p):
    low = p.lower()
    if low.endswith(".exe") and not is_setup(p):
        return "程序"
    for exts, name in R.KIND:
        if low.endswith(exts):
            return name
    return ""


def is_setup(p):
    """.exe 是安装包还是装好的程序：放在下载文件夹里、名字像安装包的才算安装包"""
    low = p.lower().replace("\\", "/")
    name = os.path.basename(low)
    return bool(re.search(R.SETUP_NAME, name)) or "/downloads/" in low or "/下载/" in low


def big_files(root, min_bytes, top, w, skip=()):
    heap = []
    for p, s in w.entries(root, skip=skip):
        b = file_bytes(s)
        if b >= min_bytes:
            item = (b, p, s.st_mtime)
            if len(heap) < top:
                heapq.heappush(heap, item)
            elif b > heap[0][0]:
                heapq.heapreplace(heap, item)
    return sorted(heap, reverse=True)


def dup_files(root, min_bytes, w):
    by_size = {}
    for p, s in w.entries(root):
        if s.st_size >= min_bytes and file_bytes(s) > 0:
            by_size.setdefault(s.st_size, []).append((p, s.st_mtime))
    groups = []
    for size, fs in by_size.items():
        if len(fs) < 2:
            continue
        by_head = {}
        for p, mt in fs:
            h = digest(p, 65536)
            if h:
                by_head.setdefault(h, []).append((p, mt))
        for fs2 in by_head.values():
            if len(fs2) < 2:
                continue
            by_all = {}
            for p, mt in fs2:
                h = digest(p) if size > 65536 else digest(p, 65536)
                if h:
                    by_all.setdefault(h, []).append((p, mt))
            for g in by_all.values():
                if len(g) >= 2:
                    groups.append((size, sorted(g, key=lambda x: (copy_mark(x[0]), x[1]))))
        if not w.left():
            break
    groups.sort(key=lambda g: -g[0] * (len(g[1]) - 1))
    return groups


def copy_mark(p):
    """名字里带 (1)、副本、- 副本 的排后面"""
    n = os.path.basename(p)
    return 1 if re.search(r"\(\d+\)|（\d+）|副本|copy|_\d+\.\w+$", n, re.I) else 0


def digest(p, limit=None):
    h = hashlib.sha1()
    try:
        with open(p, "rb") as f:
            if limit:
                h.update(f.read(limit))
            else:
                for chunk in iter(lambda: f.read(1 << 20), b""):
                    h.update(chunk)
    except OSError:
        return None
    return h.hexdigest()


def short(p, home, n=90):
    s = str(p)
    hs = str(home)
    if os.name != "nt" and s.startswith(hs):
        s = "~" + s[len(hs):]
    return s if len(s) <= n else "…" + s[-(n - 1):]


def date_of(t):
    return datetime.fromtimestamp(t).strftime("%Y-%m-%d")


def age_text(days):
    if days >= 365:
        return f"{days / 365:.1f} 年没动"
    if days >= 30:
        return f"{days / 30:.0f} 个月没动"
    return f"{days:.0f} 天没动"


# ---------- 存清单 ----------
def save_xlsx(path, sheets):
    """sheets: [(表名, 表头, 行)]"""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
    except ImportError:
        return None
    wb = Workbook()
    wb.remove(wb.active)
    fills = {R.OK: "E2F0D9", R.LOOK: "FFF2CC", R.KEEP: "F8CBAD"}
    for title, head, rows in sheets:
        ws = wb.create_sheet(title)
        ws.append(head)
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in rows:
            ws.append(list(r))
            lv = r[0] if r else None
            if lv in fills:
                ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=fills[lv])
        for i, h in enumerate(head, 1):
            width = max([len(str(h))] + [len(str(r[i - 1])) for r in rows if len(r) >= i] + [4])
            ws.column_dimensions[ws.cell(1, i).column_letter].width = min(70, width * 1.6 + 2)
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=True)
        ws.freeze_panes = "A2"
    out = hk.new_path(path)
    wb.save(str(out))
    return out


def out_file(a, stem):
    base = Path(a.out).expanduser() if getattr(a, "out", None) else Path.cwd()
    if base.suffix.lower() == ".xlsx":
        return base
    return base / f"{stem}-{datetime.now():%Y%m%d}.xlsx"


def tail_note(w):
    msg = []
    if w.timeout:
        msg.append("△ 超过时间上限，没扫完，上面的数是「至少这么多」；要扫全加 --time 600")
    if w.denied:
        msg.append(f"有 {w.denied} 个文件夹没权限看，跳过了" + ("（Mac 要看全：系统设置 → 隐私与安全性 → 完全磁盘访问权限，"
                                                      "把终端或你用的软件打开）" if platform.system() == "Darwin" else ""))
    return msg


# ---------- 命令 ----------
def cmd_scan(a):
    osn = detect_os(a)
    home = Path(a.home).expanduser() if a.home else Path.home()
    if not home.is_dir():
        raise hk.UserError(f"找不到文件夹：{a.home}")
    v = places(osn, home)
    w = Walker(a.time)
    name = {"win": "Windows", "mac": "Mac", "linux": "Linux"}[osn]
    print(f"电脑：{name}；用户文件夹：{home}")
    lines, low = disk_lines(osn, home)
    for x in lines:
        print("  " + x)
    print("\n正在看各处占了多少（只看不删）……", flush=True)
    items = scan_spots(osn, v, w, int(a.min_mb * MB))
    sums = {R.OK: 0, R.LOOK: 0}
    rows = []
    print(f"\n占空间的地方（{a.min_mb:g} MB 以上，从大到小）：")
    if not items:
        print("  没有发现大的")
    for x in items[:a.top]:
        size = human(x["bytes"]) if x["seen"] else "没权限看"
        more = f" 等 {len(x['paths'])} 处" if len(x["paths"]) > 1 else ""
        away = f"（{x['away']}，不占 C 盘）" if x.get("away") else ""
        print(f"  {x['level']:<4}  {x['name']}  {size}{away}")
        print(f"        位置：{short(x['paths'][0], home)}{more}")
        print(f"        怎么删：{x['how']}")
    for x in items:
        if x["level"] in sums and not x.get("away"):
            sums[x["level"]] += x["bytes"]
        rows.append((x["level"], x["name"] + (f"（{x['away']}）" if x.get("away") else ""), round(x["bytes"] / MB, 1) if x["seen"] else "没权限看",
                     "\n".join(x["paths"]), x["how"]))
    print(f"\n合计：「可删」{human(sums[R.OK])}，「先看再删」{human(sums[R.LOOK])}"
          + ("（不算不在 C 盘的）" if any(x.get("away") for x in items) else ""))
    inst, arch = old_files(v["dl"], a.days, w) if v["dl"].is_dir() else ([], [])
    old_rows = []
    if inst or arch:
        print(f"\n下载文件夹里放了 {a.days} 天以上的：安装包 {len(inst)} 个 {human(sum(x[1] for x in inst))}，"
              f"压缩包 {len(arch)} 个 {human(sum(x[1] for x in arch))}（old 命令看明细）")
        for kind, lst in (("安装包", inst), ("压缩包", arch)):
            for p, b, age in lst:
                old_rows.append((R.OK if kind == "安装包" else R.LOOK, kind, round(b / MB, 1), age_text(age), p))
    for m in tail_note(w):
        print(m)
    sheets = [("占空间的地方", ["级别", "项目", "大小(MB)", "位置", "怎么删"], rows)]
    if old_rows:
        sheets.append(("下载里的旧安装包", ["级别", "类型", "大小(MB)", "多久没动", "位置"], old_rows))
    f = save_xlsx(out_file(a, "电脑清理清单"), sheets)
    if f:
        print(f"\n清单存到：{f}")
    print("\n本技能只列出来，不删任何东西；删之前看清楚「怎么删」，优先用软件自己的清理功能。")
    if low:
        print("建议先清「可删」的；还不够，再用 big 命令找大文件、top 命令看哪个文件夹最大。")
    return 0


def cmd_top(a):
    root = Path(a.path).expanduser() if a.path else Path.home()
    if not root.is_dir():
        raise hk.UserError(f"找不到文件夹：{a.path}")
    w = Walker(a.time)
    home = Path.home()
    print(f"{root} 里面每个文件夹占多少（只看不删）……", flush=True)
    rows = []
    loose = 0
    try:
        kids = list(os.scandir(root))
    except OSError:
        raise hk.UserError(f"没权限看：{root}")
    for e in kids:
        try:
            if e.is_symlink():
                continue
            if e.is_dir(follow_symlinks=False):
                b, n, ok = w.size(e.path)
                rows.append((b, e.name, n, ok))
            else:
                loose += file_bytes(e.stat(follow_symlinks=False))
        except OSError:
            w.denied += 1
    rows.sort(reverse=True)
    total = sum(r[0] for r in rows) + loose
    print(f"一共 {human(total)}：")
    for b, name, n, ok in rows[:a.top]:
        if b < a.min_mb * MB:
            break
        pct = b / total * 100 if total else 0
        print(f"  {human(b):>9}  {pct:4.0f}%  {name}" + ("" if ok else "（没权限看）") + f"  {n} 个文件")
    if loose >= a.min_mb * MB:
        print(f"  {human(loose):>9}  直接放在这一层的文件")
    for m in tail_note(w):
        print(m)
    if rows:
        print(f"\n再往里看最大的那个：top --path \"{root / rows[0][1]}\"")
    return 0


def cmd_big(a):
    root = Path(a.path).expanduser() if a.path else Path.home()
    if not root.exists():
        raise hk.UserError(f"找不到：{a.path}")
    w = Walker(a.time)
    skip = set()
    if os.name == "nt" and len(str(root)) <= 3:
        skip = {str(root / d) for d in R.SKIP_DIRS_WIN}
    elif str(root) == "/":
        skip = set(R.SKIP_DIRS_MAC)
    print(f"在 {root} 里找 {a.min_mb:g} MB 以上的文件（只看不删）……", flush=True)
    res = big_files(str(root), int(a.min_mb * MB), a.top, w, skip)
    home = Path.home()
    rows = []
    if not res:
        print("没有找到")
    for b, p, mt in res:
        k = kind_of(p)
        print(f"  {human(b):>9}  {date_of(mt)}  {k + '  ' if k else ''}{short(p, home)}")
        rows.append((human(b), round(b / MB, 1), date_of(mt), k, p))
    if res:
        print(f"\n合计 {human(sum(x[0] for x in res))}。看是不是还要：视频、安装包、压缩包、旧备份最常见；"
              "要留的可以挪到别的盘或网盘，别删自己拿不准的。")
    for m in tail_note(w):
        print(m)
    if rows and not a.no_save:
        f = save_xlsx(out_file(a, "大文件清单"), [("大文件", ["大小", "大小(MB)", "修改日期", "类型", "位置"], rows)])
        if f:
            print(f"清单存到：{f}")
    return 0


def cmd_dup(a):
    root = Path(a.path).expanduser() if a.path else places(detect_os(a), Path.home())["dl"]
    if not root.is_dir():
        raise hk.UserError(f"找不到文件夹：{root}")
    w = Walker(a.time)
    home = Path.home()
    print(f"在 {root} 里找内容一模一样的文件（{a.min_mb:g} MB 以上，只看不删）……", flush=True)
    groups = dup_files(str(root), int(a.min_mb * MB), w)
    if not groups:
        print("没有找到重复的")
    waste = 0
    rows = []
    for i, (size, fs) in enumerate(groups, 1):
        waste += size * (len(fs) - 1)
        if i <= a.top:
            print(f"  第 {i} 组：{len(fs)} 份，每份 {human(size)}")
            for j, (p, mt) in enumerate(fs):
                print(f"     {'留着' if j == 0 else '重复'}  {date_of(mt)}  {short(p, home)}")
        for j, (p, mt) in enumerate(fs):
            rows.append((i, "建议留这份" if j == 0 else "重复", round(size / MB, 2), date_of(mt), p))
    if groups:
        print(f"\n{len(groups)} 组重复，删掉多余的能空出 {human(waste)}。"
              "内容逐字节比对过，一模一样；「留着」只是建议（名字里没有 (1)、副本 的那份），留哪份你自己定。")
    for m in tail_note(w):
        print(m)
    if rows and not a.no_save:
        f = save_xlsx(out_file(a, "重复文件清单"), [("重复文件", ["组", "建议", "大小(MB)", "修改日期", "位置"], rows)])
        if f:
            print(f"清单存到：{f}")
    return 0


def cmd_old(a):
    root = Path(a.path).expanduser() if a.path else places(detect_os(a), Path.home())["dl"]
    if not root.is_dir():
        raise hk.UserError(f"找不到文件夹：{root}")
    w = Walker(a.time)
    home = Path.home()
    inst, arch = old_files(str(root), a.days, w)
    print(f"{root} 里放了 {a.days} 天以上的安装包、压缩包（只看不删）：")
    for kind, lst, tip in (("安装包", inst, "软件装好了安装包就没用了，可删；以后要重装再去官网下"),
                           ("压缩包 / 光盘镜像", arch, "解压过、内容已经存好的可删；拿不准先打开看看")):
        if not lst:
            continue
        print(f"\n{kind} {len(lst)} 个，共 {human(sum(x[1] for x in lst))}（{tip}）：")
        for p, b, age in lst[:a.top]:
            print(f"  {human(b):>9}  {age_text(age)}  {short(p, home)}")
        if len(lst) > a.top:
            print(f"  ……还有 {len(lst) - a.top} 个，见清单")
    if not inst and not arch:
        print("没有")
    for m in tail_note(w):
        print(m)
    rows = [(R.OK, "安装包", round(b / MB, 1), age_text(g), p) for p, b, g in inst] + \
           [(R.LOOK, "压缩包", round(b / MB, 1), age_text(g), p) for p, b, g in arch]
    if rows and not a.no_save:
        f = save_xlsx(out_file(a, "旧安装包清单"), [("旧安装包", ["级别", "类型", "大小(MB)", "多久没动", "位置"], rows)])
        if f:
            print(f"清单存到：{f}")
    return 0


def cmd_sample(a):
    """一台假的 Windows 电脑（几十 MB），用来试命令"""
    base = Path(a.out or "示例电脑").expanduser() / "C盘"
    home = base / "Users" / "xiaolin"
    old = time.time() - 200 * 86400
    files = [  # (相对 C 盘的路径, 大小 MB, 是不是旧的, 内容种子)
        ("Users/xiaolin/AppData/Local/Temp/tmp3F2A.tmp", 4, False, 1),
        ("Users/xiaolin/AppData/Local/Temp/setup_log.txt", 1, False, 2),
        ("Users/xiaolin/Documents/xwechat_files/wxid_demo/cache/2026-11/img.dat", 6, False, 3),
        ("Users/xiaolin/Documents/xwechat_files/wxid_demo/msg/file/2026-10/季度报告.pdf", 3, False, 4),
        ("Users/xiaolin/Documents/xwechat_files/wxid_demo/msg/video/2026-09/年会.mp4", 8, False, 5),
        ("Users/xiaolin/Documents/Tencent Files/123456/FileRecv/资料包.zip", 2, False, 6),
        ("Users/xiaolin/AppData/Local/Google/Chrome/User Data/Default/Cache/Cache_Data/data_1", 3, False, 7),
        ("Users/xiaolin/AppData/Local/JianyingPro/User Data/Cache/effect.bin", 2, False, 8),
        ("Users/xiaolin/AppData/Roaming/DingTalk/cache/a.dat", 2, False, 9),
        ("Users/xiaolin/Downloads/WeChatSetup.exe", 3, True, 10),
        ("Users/xiaolin/Downloads/WPS_Setup.exe", 2, True, 11),
        ("Users/xiaolin/Downloads/课件.zip", 2, True, 12),
        ("Users/xiaolin/Downloads/合同.pdf", 1.5, False, 13),
        ("Users/xiaolin/Downloads/合同 (1).pdf", 1.5, False, 13),
        ("Users/xiaolin/Desktop/合同-最终版.pdf", 1.5, False, 13),
        ("Users/xiaolin/Videos/旅行vlog.mp4", 12, False, 14),
        ("Windows/SoftwareDistribution/Download/kb5031455.cab", 4, True, 15),
        ("Windows/Temp/cbs.log", 1, False, 16),
        ("$Recycle.Bin/S-1-5-21/$R1.docx", 2, False, 17),
        ("hiberfil.sys", 6, False, 18),
    ]
    for rel, mb, is_old, seed in files:
        f = base / rel
        f.parent.mkdir(parents=True, exist_ok=True)
        n = int(mb * MB)
        chunk = hashlib.sha256(str(seed).encode()).digest() * 2048   # 64 KB，不同种子内容不同
        with open(f, "wb") as fh:
            while n > 0:
                fh.write(chunk[:min(n, len(chunk))])
                n -= len(chunk)
        if is_old:
            os.utime(f, (old, old))
    print(f"示例电脑：{base}（假的 Windows C 盘，{len(files)} 个文件，约 70 MB；试完整个文件夹删掉就行）")
    q = lambda p: f'"{p}"'
    print(f"先看：scan --os win --home {q(home)} --min-mb 1")
    print(f"大文件：big --path {q(home)} --min-mb 5")
    print(f"重复文件：dup --path {q(home)} --min-mb 1")
    print(f"旧安装包：old --path {q(home / 'Downloads')}")
    return 0


def doctor():
    osn = {"Windows": "win", "Darwin": "mac"}.get(platform.system(), "linux")
    print(f"Python {platform.python_version()}，{platform.system()} {platform.release()}")
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}（存 Excel 清单）")
    except ImportError:
        print("× 没有 openpyxl：清单存不了 Excel，屏幕上照样列")
    lines, _ = disk_lines(osn, Path.home())
    for x in lines:
        print(x)
    if osn == "mac":
        try:
            os.listdir(Path.home() / "Library" / "Mail")
            print("完全磁盘访问权限：有（各处都能看）")
        except OSError:
            print("△ 没有完全磁盘访问权限：微信、邮件、手机备份等文件夹可能看不到大小；"
                  "要看全，在「系统设置 → 隐私与安全性 → 完全磁盘访问权限」里打开终端或你用的软件")
    print("这个技能只看不删，不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def add_common(c, path=True):
    if path:
        c.add_argument("--path", help="看哪个文件夹（默认见各命令）")
    c.add_argument("--top", type=int, default=20, help="最多列几个")
    c.add_argument("--time", type=int, default=180, help="最多扫几秒（默认 180）")
    c.add_argument("--os", choices=["win", "mac", "linux"], help="按哪种电脑的文件夹看（试示例电脑时写 win）")


def main(argv=None):
    p = argparse.ArgumentParser(prog="pc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("scan", help="看 C 盘 / 磁盘被什么占了，逐项说能不能删、怎么删")
    add_common(c, path=False)
    c.add_argument("--home", help="用户文件夹（默认当前用户）")
    c.add_argument("--min-mb", type=float, default=50, help="多大以上才列（MB，默认 50）")
    c.add_argument("--days", type=int, default=30, help="下载文件夹里多少天没动的安装包算旧的")
    c.add_argument("--out", help="清单存到哪（文件夹或 .xlsx）")
    c = s.add_parser("top", help="一个文件夹里每个子文件夹占多少")
    add_common(c)
    c.add_argument("--min-mb", type=float, default=1)
    c = s.add_parser("big", help="找大文件")
    add_common(c)
    c.add_argument("--min-mb", type=float, default=500, help="多大以上（MB，默认 500）")
    c.add_argument("--out")
    c.add_argument("--no-save", action="store_true", help="不存 Excel 清单")
    c = s.add_parser("dup", help="找内容一模一样的重复文件（默认看下载文件夹）")
    add_common(c)
    c.add_argument("--min-mb", type=float, default=1, help="多大以上（MB，默认 1）")
    c.add_argument("--out")
    c.add_argument("--no-save", action="store_true")
    c = s.add_parser("old", help="下载文件夹里的旧安装包、压缩包")
    add_common(c)
    c.add_argument("--days", type=int, default=30, help="多少天没动算旧的（默认 30）")
    c.add_argument("--out")
    c.add_argument("--no-save", action="store_true")
    c = s.add_parser("sample", help="出一台假的 Windows 电脑文件夹来试")
    c.add_argument("--out")
    return hk.run(p, {"scan": cmd_scan, "top": cmd_top, "big": cmd_big, "dup": cmd_dup, "old": cmd_old,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
