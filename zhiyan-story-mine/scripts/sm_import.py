"""import：读旧文（公众号另存的网页、md、txt、docx、朋友圈和口述整理），拆篇、去重，存副本。本机，不花钱。"""
from __future__ import annotations

import hashlib
import html
import re
from pathlib import Path

import sm_common as cm
import zy_media as zm

DATE_IN_NAME = re.compile(r"(?<!\d)((?:19|20)\d{2})[-_.年]?(\d{1,2})[-_.月]?(\d{1,2})日?(?!\d)")
DATE_LINE = re.compile(r"^\s*(?:#+\s*)?((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?(?:\s+\d{1,2}:\d{2})?\s*$")
SEP = re.compile(r"\n\s*(?:-{3,}|={3,}|\*{3,})\s*\n")
TOO_LONG = 30000
SKIP_NAMES = re.compile(r"cookie|session|token|auth|login|二维码|qrcode", re.I)


def _date(y, m, d) -> str:
    try:
        return f"{int(y):04d}-{int(m):02d}-{int(d):02d}" if 1 <= int(m) <= 12 and 1 <= int(d) <= 31 else ""
    except ValueError:
        return ""


def html_meta(p: Path) -> tuple[str, str]:
    """另存的网页：<title> 或 <h1> 当标题，正文前「2024-06-01 13:13」当日期。"""
    s = zm.read_text_file(p)[:20000]
    t = re.search(r"<title[^>]*>(.*?)</title>", s, re.S | re.I) or re.search(r"<h1[^>]*>(.*?)</h1>", s, re.S | re.I)
    title = html.unescape(re.sub(r"<[^>]+>|\s+", " ", t.group(1))).strip() if t else ""
    m = re.search(r"((?:19|20)\d{2})-(\d{1,2})-(\d{1,2})\s+\d{1,2}:\d{2}", s)
    m2 = re.search(r'var\s+ct\s*=\s*"(\d{10})"', s)
    date = _date(*m.groups()) if m else ""
    if not date and m2:
        import datetime as dt
        date = dt.datetime.fromtimestamp(int(m2.group(1)), cm.CST).date().isoformat()
    return title, date


def name_meta(p: Path) -> tuple[str, str]:
    m = DATE_IN_NAME.search(p.stem)
    date = _date(*m.groups()) if m else ""
    title = p.stem
    if m:
        title = (p.stem[:m.start()] + p.stem[m.end():])
    title = re.sub(r"__[0-9a-f]{8,}$", "", title)  # 公众号导出工具加的哈希
    title = re.sub(r"^[\s_\-—.、]+|[\s_\-—.、]+$", "", title.replace("__", " "))
    title = re.sub(r"^(?:\d{1,3}[-_.、]+|0\d{0,2}\s+)(?=\D)", "", title).strip()  # 文件名前的排序号「01-」
    return title, date


def split_text(text: str) -> list[tuple[str, str]]:
    """一个文件里有几篇：用 --- 隔开，或者每篇前面单独一行日期（朋友圈、日记的整理稿）。返回 [(日期, 文字)]。"""
    text = text.replace("\r\n", "\n")
    parts = [p.strip() for p in SEP.split("\n" + text + "\n") if p.strip()]
    if len(parts) > 1:
        out = []
        for p in parts:
            lines = p.splitlines()
            m = DATE_LINE.match(lines[0]) if lines else None
            out.append((_date(*m.groups()), "\n".join(lines[1:]).strip()) if m else ("", p))
        return out
    lines = text.splitlines()
    heads = [i for i, ln in enumerate(lines) if DATE_LINE.match(ln)]
    if len(heads) >= 2:
        out = []
        pre = "\n".join(lines[:heads[0]]).strip()
        if zm.char_count(pre) >= 20:
            out.append(("", pre))
        for k, i in enumerate(heads):
            j = heads[k + 1] if k + 1 < len(heads) else len(lines)
            out.append((_date(*DATE_LINE.match(lines[i]).groups()), "\n".join(lines[i + 1:j]).strip()))
        return out
    return [("", text.strip())]


def first_line_title(text: str) -> tuple[str, str]:
    """md 第一行是 # 标题就拿来当标题，正文去掉这一行。"""
    lines = text.strip().splitlines()
    if lines and re.match(r"^#\s+\S", lines[0]):
        return lines[0].lstrip("# ").strip(), "\n".join(lines[1:]).strip()
    return "", text


def guess_title(body: str) -> str:
    first = next((s for s in zm.sentences(body) if zm.char_count(s) >= 4), "")
    first = re.sub(r"[。！？!?；;，,…].*$", "", first)
    return (first[:20] + "…") if len(first) > 20 else first


def fingerprints(text: str) -> tuple[str, str]:
    c = zm.canon(text)
    return hashlib.md5(c[:400].encode()).hexdigest(), c[len(c) // 2: len(c) // 2 + 60]


def run(ws: Path, paths: list[str], kind: str, min_chars: int) -> int:
    md = cm.mine_dir(ws)
    tdir = md / cm.TEXT_DIR
    tdir.mkdir(parents=True, exist_ok=True)
    if not paths:
        old = zm.profile_dir(ws) / "旧文"
        if not old.is_dir() or not any(old.glob("*.md")):
            raise zm.UserError("没给旧文的位置，IP档案/旧文 里也没有：写上旧文所在的文件夹或文件")
        paths = [str(old)]
        kind = kind or "旧文"
    files, skipped = zm.collect_files(paths)
    files = [f for f in files if not any(part.startswith("_") for part in f.parent.parts[-3:])
             and not SKIP_NAMES.search(f.name) and tdir not in f.parents
             and not (f.name == "分析.md" and f.parent.name == "旧文")]  # ip-profile 写的旧文分析，不是旧文

    items = cm.corpus(ws)
    seen_md5 = {it.get("md5") for it in items}
    seen_title = {zm.canon(it["title"])[:30] for it in items if zm.canon(it["title"])}
    big = "\x00".join(zm.canon(cm.text_of(ws, it)) for it in items if (tdir / it["file"]).exists())
    n = max([int(it["id"][1:]) for it in items if re.fullmatch(r"S\d+", it["id"])] + [0])
    made, dup, short, long_ = [], 0, 0, []

    for f in files:
        try:
            raw = zm.read_doc(f)
        except zm.UserError as e:
            skipped.append((f, str(e)))
            continue
        if f.suffix.lower() in zm.HTML_EXT:
            t, d = html_meta(f)
            nt, nd = name_meta(f)
            pieces = [(d or nd, (t or nt), raw)]
        else:
            nt, nd = name_meta(f)
            parts = split_text(re.sub(r"<!--.*?-->", "", raw, flags=re.S))
            pieces = []
            for d, body in parts:
                t, body = first_line_title(body)
                if len(parts) == 1:
                    t = t or nt
                pieces.append((d or (nd if len(parts) == 1 else ""), t, body))
        for date, title, body in pieces:
            # 公众号网页正文第一行常常就是标题，去掉免得重复
            lines = body.strip().splitlines()
            if title and lines and zm.canon(lines[0]) == zm.canon(title):
                body = "\n".join(lines[1:]).strip()
            chars = zm.char_count(body)
            if chars < min_chars:
                short += 1
                continue
            if chars > TOO_LONG and len(pieces) == 1:
                long_.append(f)
                continue
            # 猜出来的标题（开头一句）不拿来去重：朋友圈好几条开头常常一样
            tkey = zm.canon(re.sub(r"^\s*[A-Za-z]?\d+[.、．]\s*", "", title))[:30] if title else ""
            title = title or guess_title(body)
            h, mid = fingerprints(body)
            if h in seen_md5 or (len(tkey) >= 6 and tkey in seen_title) or (len(mid) >= 40 and mid in big):
                dup += 1
                continue
            seen_md5.add(h)
            if len(tkey) >= 6:
                seen_title.add(tkey)
            big += "\x00" + zm.canon(body)
            n += 1
            code = f"S{n:04d}"
            name = f"{code}-{zm.safe_name(title, 20)}.md"
            src = str(f.name)
            (tdir / name).write_text(
                f"<!-- {code}｜{date or '日期不详'}｜{kind or '文章'}｜来自 {src}。本人的原文副本，不要改 -->\n"
                f"# {title}\n\n{body}\n", encoding="utf-8")
            rec = {"id": code, "title": title, "date": date, "kind": kind or "文章", "src": src,
                   "file": name, "chars": chars, "md5": h}
            cm.append_jsonl(md / cm.CORPUS, rec)
            made.append(rec)

    zm.remember_workspace(ws)
    total = len(items) + len(made)
    print(f"导入 {len(made)} 篇到 {tdir}（情节库现在共 {total} 篇）")
    for r in made[:8]:
        print(f"  {r['id']} {r['date'] or '日期不详'} {r['title']}（{r['chars']} 字）")
    if len(made) > 8:
        print(f"  ……另 {len(made) - 8} 篇")
    if dup:
        print(f"  · 重复的 {dup} 篇跳过（同一篇导出过多次、标题一样，或者已经导入过）")
    if short:
        print(f"  · 不到 {min_chars} 字的 {short} 段跳过（朋友圈、短动态可以加 --min 80）")
    for f in long_:
        print(f"  · {f.name} 超过 {TOO_LONG} 字，像是很多篇合在一个文件里，没导入：每篇之间用一行 --- 隔开，或者每篇前面单独一行日期")
    for f, why in skipped[:10]:
        print(f"  · 没读：{f.name}：{why}")
    if len(skipped) > 10:
        print(f"  · 另有 {len(skipped) - 10} 个文件没读（图片、表格等）")
    if not made and not items:
        raise zm.UserError("一篇也没导入：看上面的原因")
    pending = sum(1 for it in cm.corpus(ws) if it["id"] not in cm.grades(ws))
    print(f"下一步：grade 给 {pending} 篇没定级的打分（先报价，不加 --confirm 不花钱）。")
    return 0
