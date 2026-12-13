"""个人文件管家：整理文件夹、照片按日期归档、批量改名、PDF 合并 / 拆分 / 压缩 / 转图片。

只移动或新建文件，不删除、不覆盖；整理和改名都是先出方案（plan），用户同意后 apply，apply 会写撤销清单，undo 原样挪回。

  scan 文件夹                                   概况：各类文件多少、占多大、重复文件、大文件
  plan 文件夹 [--by type|month|type-month] [--photos] [--recursive] [--rules 规则.json] [--dest 目标文件夹]
  rename 文件夹 --pattern "{date}_{n:03}" [--ext jpg,png] [--sort name|date|mtime] [--start 1]
  apply 整理方案.json                           按方案挪，写「撤销清单_时间.json」
  undo 撤销清单_….json                          挪回原处
  pdf merge a.pdf b.pdf -o 合并.pdf
  pdf split a.pdf [--pages "1-3,5"]             不写 --pages 就每页一个文件
  pdf compress a.pdf [--quality 60] [--max-px 2000]
  pdf images a.pdf [--dpi 150]
  pdf from-images 1.jpg 2.jpg -o 合并.pdf
  doctor
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import os
import re
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402

TYPES = {
    "文档": "doc docx odt rtf txt md pages wps",
    "表格": "xls xlsx xlsm csv numbers et",
    "演示": "ppt pptx key dps",
    "PDF": "pdf",
    "图片": "jpg jpeg png gif webp heic heif bmp tif tiff svg raw cr2 cr3 nef arw dng",
    "视频": "mp4 mov avi mkv wmv flv m4v webm 3gp",
    "音频": "mp3 wav m4a aac flac ogg amr wma",
    "压缩包": "zip rar 7z tar gz tgz bz2 xz",
    "安装包": "dmg pkg exe msi apk ipa deb rpm appimage",
    "电子书": "epub mobi azw3",
    "代码": "py js ts html htm css json xml ipynb sh bat ps1 java c cpp h go r sql yaml yml",
}
EXT2TYPE = {e: t for t, es in TYPES.items() for e in es.split()}
PHOTO_EXT = set(TYPES["图片"].split()) | set(TYPES["视频"].split())
PARTIAL = {".crdownload", ".part", ".download", ".tmp", ".partial"}
SKIP_NAMES = {"desktop.ini", "thumbs.db", ".ds_store", "icon\r"}
OUR_FILES = re.compile(r"^(?:整理方案|改名方案|撤销清单|文件夹概况)[^/\\]*\.(?:json|md)$")


def _bad_root(p: Path) -> str | None:
    p = p.resolve()
    home = Path.home().resolve()
    if p == home or p == Path(p.anchor):
        return "不能整理整个用户目录或磁盘根目录，请指定一个具体的文件夹（如 下载、桌面）"
    s = str(p).lower().replace("\\", "/").rstrip("/") + "/"
    if re.match(r"[a-z]:/", s):
        s = s[2:]
    for bad in ("/system/", "/library/", "/applications/", "/usr/", "/bin/", "/sbin/", "/etc/", "/opt/", "/private/etc/",
                "/private/var/db/", "/private/var/root/", "/windows/", "/program files/", "/program files (x86)/",
                "/programdata/"):
        if s.startswith(bad):
            return "这是系统或程序目录，不能整理"
    if "/appdata/" in s:
        return "这是系统或程序目录，不能整理"
    if (home / "Library").resolve() in p.parents:
        return "这是系统或程序目录，不能整理"
    return None


def _mask_name(name: str) -> str:
    out = name
    for f in sorted(zp.detect(name), key=lambda f: -f.start):
        if f.tier != "suspect":
            out = out[:f.start] + zp.mask(f.value, f.kind) + out[f.end:]
    return out


def _files(root: Path, recursive: bool):
    it = root.rglob("*") if recursive else root.iterdir()
    for p in sorted(it):
        rel = p.relative_to(root)
        if any(part.startswith(".") for part in rel.parts):
            continue
        if any(part.endswith((".app", ".photoslibrary", ".bundle")) for part in rel.parts):
            continue
        if p.is_symlink() or not p.is_file():
            continue
        if p.name.lower() in SKIP_NAMES or p.suffix.lower() in PARTIAL or p.name.startswith("~$") or OUR_FILES.match(p.name):
            continue
        yield p


def _kind(p: Path) -> str:
    return EXT2TYPE.get(p.suffix.lower().lstrip("."), "其他")


def _size(n: float) -> str:
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024 or u == "GB":
            return f"{n:.0f} {u}" if u == "B" else f"{n:.1f} {u}"
        n /= 1024


def _hash(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def duplicates(files) -> list[list[Path]]:
    by_size: dict[int, list[Path]] = {}
    for p in files:
        by_size.setdefault(p.stat().st_size, []).append(p)
    groups = []
    for size, ps in by_size.items():
        if len(ps) < 2 or size == 0:
            continue
        by_hash: dict[str, list[Path]] = {}
        for p in ps:
            by_hash.setdefault(_hash(p), []).append(p)
        groups += [g for g in by_hash.values() if len(g) > 1]
    return groups


def photo_date(p: Path) -> tuple[dt.datetime, str]:
    if p.suffix.lower() in {".jpg", ".jpeg", ".tif", ".tiff", ".png", ".webp", ".heic", ".heif"}:
        try:
            from PIL import Image
            with Image.open(p) as im:
                ex = im.getexif()
                raw = ex.get_ifd(0x8769).get(36867) or ex.get(306)
            if raw:
                return dt.datetime.strptime(str(raw).strip()[:19], "%Y:%m:%d %H:%M:%S"), "拍摄时间"
        except Exception:  # noqa: BLE001
            pass
    st = p.stat()
    t = getattr(st, "st_birthtime", None) or st.st_mtime
    return dt.datetime.fromtimestamp(min(t, st.st_mtime)), "修改时间"


def _free(dst: Path, taken: set) -> Path:
    if not dst.exists() and str(dst) not in taken:
        return dst
    for i in range(2, 10000):
        c = dst.with_name(f"{dst.stem} ({i}){dst.suffix}")
        if not c.exists() and str(c) not in taken:
            return c
    raise SystemExit(f"同名文件太多：{dst.name}")


def _stamp() -> str:
    return dt.datetime.now().strftime("%Y%m%d-%H%M%S")

# ---------------------------------------------------------------- scan / plan / rename


def cmd_scan(root: Path, recursive: bool) -> int:
    files = list(_files(root, recursive))
    by: dict[str, list] = {}
    for p in files:
        by.setdefault(_kind(p), []).append(p)
    total = sum(p.stat().st_size for p in files)
    lines = [f"# 文件夹概况：{root.name}", "", f"共 {len(files)} 个文件，{_size(total)}（{'含子文件夹' if recursive else '只看第一层'}，隐藏文件不算）", "",
             "| 类型 | 个数 | 大小 |", "|---|---|---|"]
    for k, ps in sorted(by.items(), key=lambda kv: -len(kv[1])):
        lines.append(f"| {k} | {len(ps)} | {_size(sum(p.stat().st_size for p in ps))} |")
    big = sorted(files, key=lambda p: -p.stat().st_size)[:10]
    lines += ["", "**最大的 10 个文件**", ""] + [f"- {_mask_name(p.name)}（{_size(p.stat().st_size)}）" for p in big]
    dups = duplicates(files)
    if dups:
        waste = sum(g[0].stat().st_size * (len(g) - 1) for g in dups)
        lines += ["", f"**内容完全相同的文件 {len(dups)} 组，多占 {_size(waste)}**（本工具不删除，需要的话自己删）", ""]
        lines += ["- " + " ＝ ".join(_mask_name(str(p.relative_to(root))) for p in g) for g in dups[:30]]
    old = [p for p in files if dt.datetime.fromtimestamp(p.stat().st_mtime) < dt.datetime.now() - dt.timedelta(days=365)]
    if old:
        lines += ["", f"一年没动过的文件 {len(old)} 个，{_size(sum(p.stat().st_size for p in old))}。"]
    others = [p for p in by.get("其他", [])]
    if others:
        lines += ["", "**认不出类型的文件**", ""] + [f"- {_mask_name(p.name)}" for p in others[:50]]
    out = root / "文件夹概况.md"
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n".join(lines))
    print(f"\n已写：{out}")
    return 0


def _load_rules(path: str | None) -> list[dict]:
    if not path:
        return []
    data = json.loads(Path(path).expanduser().read_text(encoding="utf-8-sig"))
    rules = data.get("rules", data) if isinstance(data, dict) else data
    for r in rules:
        if not r.get("to") or not (r.get("contains") or r.get("ext")):
            raise SystemExit("规则每条要有 to，以及 contains（文件名里的词）或 ext（扩展名）")
        if Path(r["to"]).is_absolute() or ".." in Path(r["to"]).parts:
            raise SystemExit(f"规则的 to 只能写子文件夹名：{r['to']}")
    return rules


def _target(p: Path, by: str, photos: bool, rules) -> tuple[str, str]:
    name = p.name.lower()
    for r in rules:
        words = r.get("contains") or []
        words = [words] if isinstance(words, str) else words
        exts = r.get("ext") or []
        exts = [exts] if isinstance(exts, str) else exts
        if (words and any(w.lower() in name for w in words)) or (exts and p.suffix.lower().lstrip(".") in [e.lower().lstrip(".") for e in exts]):
            return r["to"], "规则"
    if photos:
        d, how = photo_date(p)
        return f"{d:%Y}/{d:%Y-%m}", how
    k = _kind(p)
    if by == "type":
        return k, "类型"
    d = dt.datetime.fromtimestamp(p.stat().st_mtime)
    return (f"{d:%Y-%m}", "修改月份") if by == "month" else (f"{k}/{d:%Y-%m}", "类型+月份")


def write_plan(root: Path, moves: list[dict], kind: str, note: str) -> Path:
    stamp = _stamp()
    name = "整理方案" if kind == "move" else "改名方案"
    pj = root / f"{name}_{stamp}.json"
    pj.write_text(json.dumps({"kind": kind, "root": str(root), "created": stamp, "moves": moves}, ensure_ascii=False, indent=1), encoding="utf-8")
    groups: dict[str, int] = {}
    for m in moves:
        groups[str(Path(m["to"]).parent.relative_to(root)) if kind == "move" else "改名"] = groups.get(
            str(Path(m["to"]).parent.relative_to(root)) if kind == "move" else "改名", 0) + 1
    md = [f"# {name}：{root.name}", "", note, "", f"一共 {len(moves)} 个文件。**还没有动任何文件**，确认后运行 apply。", ""]
    if kind == "move":
        md += ["| 放到 | 个数 |", "|---|---|"] + [f"| {g} | {n} |" for g, n in sorted(groups.items())] + [""]
    md += ["| 原来 | 之后 | 依据 |", "|---|---|---|"]
    md += [f"| {_mask_name(str(Path(m['from']).relative_to(root)))} | {_mask_name(str(Path(m['to']).relative_to(root)))} | {m.get('why', '')} |"
           for m in moves[:300]]
    if len(moves) > 300:
        md.append(f"| …… 还有 {len(moves) - 300} 个，见 json | | |")
    pm = pj.with_suffix(".md")
    pm.write_text("\n".join(md) + "\n", encoding="utf-8")
    print("\n".join(md[:6 + len(groups) + 3]))
    print(f"\n方案：{pm}\n     {pj}")
    return pj


def cmd_plan(root: Path, by: str, photos: bool, recursive: bool, rules_path, dest) -> int:
    rules = _load_rules(rules_path)
    base = Path(dest).expanduser().resolve() if dest else root
    if dest and _bad_root(base):
        print(_bad_root(base))
        return 1
    moves, taken = [], set()
    for p in _files(root, recursive):
        if photos and p.suffix.lower().lstrip(".") not in PHOTO_EXT:
            continue
        sub, why = _target(p, by, photos, rules)
        dst = base / sub / p.name
        if dst.parent == p.parent:
            continue
        dst = _free(dst, taken)
        taken.add(str(dst))
        st = p.stat()
        moves.append({"from": str(p), "to": str(dst), "size": st.st_size, "mtime": st.st_mtime, "why": why})
    if not moves:
        print("没有需要挪的文件。")
        return 0
    note = "照片和视频按拍摄时间归到 年/年-月；读不到拍摄时间的按文件时间（依据一栏会写）。" if photos else \
        {"type": "按文件类型分到子文件夹。", "month": "按修改月份分到子文件夹。", "type-month": "先按类型、再按修改月份分。"}[by]
    write_plan(base if dest else root, moves, "move", note)
    return 0


def cmd_rename(root: Path, pattern: str, exts, sort: str, start: int, recursive: bool) -> int:
    files = [p for p in _files(root, recursive) if not exts or p.suffix.lower().lstrip(".") in exts]
    if not files:
        print("没有符合条件的文件。")
        return 0
    if sort == "date":
        files.sort(key=lambda p: photo_date(p)[0])
    elif sort == "mtime":
        files.sort(key=lambda p: p.stat().st_mtime)
    else:
        files.sort(key=lambda p: [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", p.name)])
    wanted = []
    for i, p in enumerate(files, start):
        d, how = photo_date(p)
        try:
            stem = pattern.format(n=i, date=f"{d:%Y%m%d}", datetime=f"{d:%Y%m%d_%H%M%S}", name=p.stem, folder=p.parent.name)
        except (KeyError, ValueError, IndexError) as e:
            raise SystemExit(f"--pattern 写法不对（{e}）。可用：{{n}} {{n:03}} {{date}} {{datetime}} {{name}} {{folder}}")
        stem = re.sub(r'[\\/:*?"<>|\r\n]', "_", stem).strip(" .")
        if not stem:
            raise SystemExit("--pattern 生成的名字是空的。")
        want = p.with_name(stem + p.suffix.lower())
        if want.name.lower() != p.name.lower():
            wanted.append((p, want, how))
    leaving = {str(p).lower() for p, _, _ in wanted}
    moves, taken = [], set()
    for p, want, how in wanted:
        dst = want
        for k in range(2, 10000):
            s = str(dst).lower()
            if s not in taken and (not dst.exists() or s in leaving):
                break
            dst = want.with_name(f"{want.stem} ({k}){want.suffix}")
        taken.add(str(dst).lower())
        st = p.stat()
        moves.append({"from": str(p), "to": str(dst), "size": st.st_size, "mtime": st.st_mtime,
                      "why": how if "{date" in pattern else ""})
    if not moves:
        print("名字都已经是这个格式，不用改。")
        return 0
    write_plan(root, moves, "rename", f"按「{pattern}」改名，排序：{ {'name': '文件名', 'date': '拍摄/文件时间', 'mtime': '修改时间'}[sort] }。")
    return 0

# ---------------------------------------------------------------- apply / undo


def cmd_apply(plan_path: Path) -> int:
    plan = json.loads(plan_path.read_text(encoding="utf-8-sig"))
    root = Path(plan["root"])
    stamp = _stamp()
    undo_path = root / f"撤销清单_{stamp}.json"
    log = {"plan": str(plan_path), "moves": [], "created_dirs": []}
    skipped = []

    def move(src: Path, dst: Path) -> bool:
        parent, missing = dst.parent, []
        while not parent.exists():
            missing.append(parent)
            parent = parent.parent
        for d in reversed(missing):
            d.mkdir()
            log["created_dirs"].append(str(d))
        try:
            os.replace(src, dst) if src.anchor == dst.anchor else shutil.move(str(src), str(dst))
        except OSError as e:
            skipped.append((src, f"挪不动（{e.strerror or e}），可能正被别的程序打开"))
            return False
        log["moves"].append({"from": str(src), "to": str(dst)})
        undo_path.write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding="utf-8")
        return True

    todo = []
    for m in plan["moves"]:
        src = Path(m["from"])
        if not src.exists():
            skipped.append((src, "原文件不在了"))
            continue
        st = src.stat()
        if st.st_size != m["size"] or abs(st.st_mtime - m["mtime"]) > 2:
            skipped.append((src, "出方案之后文件改过，没挪"))
            continue
        todo.append((src, Path(m["to"])))
    if plan.get("kind") == "rename":
        staged = []
        for i, (src, dst) in enumerate(todo):
            tmp = src.with_name(f".改名中_{stamp}_{i}{src.suffix}")
            if move(src, tmp):
                staged.append((tmp, dst))
        todo = staged
    done = 0
    taken: set = set()
    for src, dst in todo:
        if dst.exists():
            dst = _free(dst, taken)
        taken.add(str(dst))
        done += move(src, dst)
    print(f"已挪 {done} 个，跳过 {len(skipped)} 个。")
    for p, why in skipped[:30]:
        print(f"- {_mask_name(p.name)}：{why}")
    if done:
        print(f"撤销清单：{undo_path}（想恢复原样运行 undo）")
    return 0 if not skipped else 3


def cmd_undo(undo_path: Path) -> int:
    log = json.loads(undo_path.read_text(encoding="utf-8-sig"))
    back, skipped = 0, []
    for m in reversed(log["moves"]):
        src, dst = Path(m["to"]), Path(m["from"])
        if not src.exists():
            skipped.append((src, "文件已经不在整理后的位置"))
            continue
        if dst.exists():
            skipped.append((src, "原位置已经有同名文件，没挪回"))
            continue
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(src), str(dst))
        back += not dst.name.startswith(".改名中_")
    removed = 0
    for d in sorted(log.get("created_dirs", []), key=len, reverse=True):
        p = Path(d)
        try:
            if p.exists() and not any(p.iterdir()):
                p.rmdir()
                removed += 1
        except OSError:
            pass
    print(f"已挪回 {back} 个，跳过 {len(skipped)} 个；收回了整理时新建的空文件夹 {removed} 个。")
    for p, why in skipped[:30]:
        print(f"- {_mask_name(p.name)}：{why}")
    if back:
        undo_path.rename(undo_path.with_name(undo_path.stem + "_已撤销.json"))
    return 0 if not skipped else 3

# ---------------------------------------------------------------- PDF


def _out(p: Path, suffix: str, ext: str = ".pdf") -> Path:
    return _free(p.with_name(f"{p.stem}_{suffix}{ext}"), set())


def _reader(p: Path):
    from pypdf import PdfReader
    r = PdfReader(str(p))
    if r.is_encrypted:
        try:
            if not r.decrypt(""):
                raise SystemExit(f"「{p.name}」设了打开密码，请先用 PDF 阅读器去掉密码再处理。")
        except Exception:  # noqa: BLE001
            raise SystemExit(f"「{p.name}」设了打开密码，请先用 PDF 阅读器去掉密码再处理。") from None
    return r


def _pages(spec: str, n: int) -> list[int]:
    out = []
    for part in re.split(r"[,，、\s]+", spec.strip()):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)(?:[-~－到](\d+|end|末))?", part)
        if not m:
            raise SystemExit(f"页码写法不对：{part}（例：1-3,5,8-end）")
        a = int(m[1])
        b = n if m[2] in ("end", "末") else int(m[2] or a)
        if not (1 <= a <= b <= n):
            raise SystemExit(f"页码超出范围：{part}（这份 PDF 有 {n} 页）")
        out.extend(range(a, b + 1))
    return out


def cmd_pdf(a) -> int:
    from pypdf import PdfWriter
    if a.op == "merge":
        files = [Path(f).expanduser() for f in a.files]
        if len(files) < 2:
            raise SystemExit("合并至少要两个 PDF。")
        out = _free(Path(a.out).expanduser() if a.out else files[0].with_name("合并.pdf"), set())
        w = PdfWriter()
        for f in files:
            w.append(_reader(f))
        with open(out, "wb") as fh:
            w.write(fh)
        print(f"已合并 {len(files)} 个文件，共 {len(w.pages)} 页：{out}")
        return 0
    if a.op == "split":
        src = Path(a.files[0]).expanduser()
        r = _reader(src)
        n = len(r.pages)
        if a.pages:
            pages = _pages(a.pages, n)
            out = _out(src, f"第{a.pages.replace(',', '_')}页")
            w = PdfWriter()
            for i in pages:
                w.add_page(r.pages[i - 1])
            with open(out, "wb") as fh:
                w.write(fh)
            print(f"已取出 {len(pages)} 页：{out}")
        else:
            d = _free(src.with_name(f"{src.stem}_拆分"), set())
            d.mkdir()
            for i in range(n):
                w = PdfWriter()
                w.add_page(r.pages[i])
                with open(d / f"{src.stem}_第{i + 1:0{len(str(n))}d}页.pdf", "wb") as fh:
                    w.write(fh)
            print(f"已拆成 {n} 个文件：{d}")
        return 0
    if a.op == "compress":
        src = Path(a.files[0]).expanduser()
        from PIL import Image
        w = PdfWriter(clone_from=_reader(src))
        done = fail = 0
        for page in w.pages:
            for img in page.images:
                try:
                    im = img.image
                    if max(im.size) > a.max_px:
                        im.thumbnail((a.max_px, a.max_px), Image.LANCZOS)
                    if im.mode not in ("RGB", "L"):
                        im = im.convert("RGB")
                    img.replace(im, quality=a.quality)
                    done += 1
                except Exception:  # noqa: BLE001
                    fail += 1
            page.compress_content_streams()
        w.compress_identical_objects()
        out = _out(src, "压缩")
        tmp = out.with_suffix(".pdf.tmp")
        with open(tmp, "wb") as fh:
            w.write(fh)
        before, after = src.stat().st_size, tmp.stat().st_size
        if after >= before * 0.97:
            tmp.unlink()
            print(f"压不下来（{_size(before)} → {_size(after)}），没有生成新文件。这份 PDF 可能本来就是压缩过的，或者主要是文字。")
            return 0
        tmp.rename(out)
        print(f"{_size(before)} → {_size(after)}（图片 {done} 张重新压缩，质量 {a.quality}，最长边 ≤ {a.max_px} 像素"
              f"{f'；{fail} 张格式特殊没动' if fail else ''}）：{out}")
        print("原文件没动。请打开新文件看一眼清晰度，不够就把 --quality 调高（如 75）再压一次。")
        return 0
    if a.op == "images":
        import pypdfium2 as pdfium
        src = Path(a.files[0]).expanduser()
        try:
            pdf = pdfium.PdfDocument(str(src))
        except pdfium.PdfiumError:
            raise SystemExit(f"打不开「{src.name}」（可能设了密码或文件损坏）。") from None
        d = _free(src.with_name(f"{src.stem}_图片"), set())
        d.mkdir()
        n = len(pdf)
        for i in range(n):
            pdf[i].render(scale=a.dpi / 72).to_pil().convert("RGB").save(d / f"{src.stem}_第{i + 1:0{len(str(n))}d}页.{a.fmt}",
                                                                         quality=90)
        print(f"已转成 {n} 张图片（{a.dpi} dpi）：{d}")
        return 0
    if a.op == "from-images":
        from PIL import Image, ImageOps
        files = [Path(f).expanduser() for f in a.files]
        ims = []
        for f in files:
            im = Image.open(f)
            ims.append(ImageOps.exif_transpose(im).convert("RGB"))
        out = _free(Path(a.out).expanduser() if a.out else files[0].with_name("图片合并.pdf"), set())
        ims[0].save(out, save_all=True, append_images=ims[1:], resolution=150)
        pages = len(_reader(out).pages)
        print(f"已把 {len(ims)} 张图片合成 PDF，已核对共 {pages} 页：{out}")
        print("顺序：" + " → ".join(f.name for f in files))
        return 0
    return 1

# ---------------------------------------------------------------- 命令行


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="file_butler.py")
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("scan")
    s.add_argument("folder")
    s.add_argument("--recursive", action="store_true")
    p = sub.add_parser("plan")
    p.add_argument("folder")
    p.add_argument("--by", default="type", choices=["type", "month", "type-month"])
    p.add_argument("--photos", action="store_true")
    p.add_argument("--recursive", action="store_true")
    p.add_argument("--rules")
    p.add_argument("--dest")
    r = sub.add_parser("rename")
    r.add_argument("folder")
    r.add_argument("--pattern", required=True)
    r.add_argument("--ext", default="")
    r.add_argument("--sort", default="name", choices=["name", "date", "mtime"])
    r.add_argument("--start", type=int, default=1)
    r.add_argument("--recursive", action="store_true")
    ap_ = sub.add_parser("apply")
    ap_.add_argument("plan")
    u = sub.add_parser("undo")
    u.add_argument("log")
    pdf = sub.add_parser("pdf")
    pdf.add_argument("op", choices=["merge", "split", "compress", "images", "from-images"])
    pdf.add_argument("files", nargs="+")
    pdf.add_argument("-o", "--out")
    pdf.add_argument("--pages")
    pdf.add_argument("--quality", type=int, default=60)
    pdf.add_argument("--max-px", type=int, default=2000)
    pdf.add_argument("--dpi", type=int, default=150)
    pdf.add_argument("--fmt", default="png", choices=["png", "jpg"])
    sub.add_parser("doctor")
    a = ap.parse_args(argv)

    if a.cmd == "doctor":
        for mod in ("pypdf", "pypdfium2", "PIL"):
            try:
                __import__(mod)
                print(f"{mod}：可用")
            except ImportError:
                print(f"{mod}：没装")
        return 0
    if a.cmd == "pdf":
        return cmd_pdf(a)
    if a.cmd in ("apply", "undo"):
        f = Path(getattr(a, "plan", None) or a.log).expanduser()
        if not f.exists():
            print(f"找不到：{f.name}")
            return 1
        return cmd_apply(f) if a.cmd == "apply" else cmd_undo(f)
    root = Path(a.folder).expanduser().resolve()
    if not root.is_dir():
        print(f"找不到文件夹：{root}")
        return 1
    bad = _bad_root(root)
    if bad:
        print(bad)
        return 1
    if a.cmd == "scan":
        return cmd_scan(root, a.recursive)
    if a.cmd == "plan":
        return cmd_plan(root, a.by, a.photos, a.recursive or a.photos, a.rules, a.dest)
    if a.cmd == "rename":
        exts = {e.strip().lower().lstrip(".") for e in a.ext.split(",") if e.strip()}
        return cmd_rename(root, a.pattern, exts, a.sort, a.start, a.recursive)
    return 1


if __name__ == "__main__":
    sys.exit(main())
