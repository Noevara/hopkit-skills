"""读论文：编号段落、题录（题目、作者、期刊、DOI、许可）、把每张图裁出来。"""
from __future__ import annotations

import json
import re
import shutil
import urllib.error
import urllib.request
from pathlib import Path

import mr_read as mr

PAPER_DIR = "paper"
FIG_DIR = "figures"
META = "meta.json"
UNITS = "units.json"
PARAS = "段落.md"
SUFFIX = {".pdf", ".docx"}

END_HEAD = re.compile(r"^\s*(?:\d+\.?\s*)?(?:references?|bibliography|literature cited|参考文献|致\s*谢|acknowledge?ments?"
                      r"|author contributions?|competing interests?|declaration of competing|funding|作者贡献|利益冲突)\b", re.I)
NOISE = re.compile(r"^(?:accepted|received|published|revised|check for updates|open access|article|correspondence"
                   r"|收稿日期|修回日期|接受日期|基金项目|作者简介|通信作者|通讯作者|引用格式|中图分类号|文献标志码|文章编号)\b", re.I)
AFFIL = re.compile(r"universit|institut|department|laborator|school of|college|chair for|faculty|@|大学(?!生)|研究所|研究院|学院|实验室|研究中心", re.I)
# 跨栏、跨页被切开的后半段：小写字母或标点开头，且前一段没有以句号结尾
CONT = re.compile(r"^[a-z.,;:)]")
END_SENT = re.compile(r"[.!?。！？]\s*\d*\s*$")
DOI = re.compile(r"\b(10\.\d{4,9}/[^\s\"<>，。；]+)", re.I)
CC = re.compile(r"creativecommons\.org/licenses/([a-z-]+)/(\d\.\d)|Creative\s+Commons\s+(?:licen[cs]e\s*\(?)?"
                r"(Attribution(?:[-‐ ]Non[-‐ ]?Commercial)?(?:[-‐ ]No[-‐ ]?Deriv(?:atives|s))?(?:[-‐ ]Share[-‐ ]?Alike)?)"
                r"\s*(\d\.\d)?|\bCC[-\s]?(BY(?:-NC)?(?:-ND)?(?:-SA)?)\s*(\d\.\d)?", re.I)
# PDF 属性里的作者常是排版电脑的账户名，不是论文作者
PLACEHOLDER = re.compile(r"^(?:administrator|admin|user|owner|author|unknown|微软用户|作者|用户|\w+-pc)$", re.I)


class PaperError(Exception):
    pass


# ---------------------------------------------------------------- 段落

def cjk(s: str) -> int:
    return len(re.findall(r"[㐀-鿿]", s))


def is_body(u: dict, docx: bool = False) -> bool:
    t = u["文本"].strip()
    if NOISE.match(t):
        return False
    size = cjk(t) * 2 + len(re.findall(r"[A-Za-z]", t))
    if size < (20 if docx else 40 if cjk(t) > 5 else 60):
        return False
    hits = len(AFFIL.findall(t))
    if (u.get("页") or 1) <= 2 and hits and (hits >= 3 or len(t) < 400 and not re.search(r"\.\s+[A-Z]|。\s*[一-鿿]", t[:-1])):
        return False  # 作者单位
    return True


def number_units(units: list[dict], docx: bool = False) -> tuple[list[dict], list[dict]]:
    """返回 (可引用的段落 [P1…] 和图注 [图1…], 核对数字用的全部原文单元)。参考文献及之后的不算。"""
    keep, pool, figs = [], [], {}
    for u in units:
        t = u["文本"].strip()
        if u["类别"] == "标题" and END_HEAD.match(t) and len(keep) > 3:
            break
        pool.append(u)
        if u["类别"] in ("图注", "表注"):
            cap = mr.caption_of(t)
            if cap and not cap[1].startswith("S"):
                tag = ("图" if cap[0] == "图" else "表") + cap[1]
                if tag not in figs:
                    figs[tag] = {"标签": tag, "文本": t, "页": u.get("页"), "章节": u.get("章节", "")}
            continue
        if u["类别"] == "正文" and " | " not in t and is_body(u, docx):
            if keep and CONT.match(t) and not END_SENT.search(keep[-1]["文本"]):
                keep[-1]["文本"] += ("" if t[0] in ".,;:)" else " ") + t
                continue
            keep.append({"标签": f"P{len(keep) + 1}", "文本": t, "页": u.get("页"), "章节": u.get("章节", "")})
    return keep + list(figs.values()), pool


# ---------------------------------------------------------------- 题录

def clean_doi(s: str) -> str:
    return s.rstrip(".,;)]}>").rstrip()


def license_of(text: str) -> str:
    """CC BY / CC BY-NC / CC BY-NC-ND …；找不到返回空。"""
    for m in CC.finditer(text):
        if m[1]:
            code, ver = m[1].upper(), m[2]
        elif m[3]:
            w = m[3].lower()
            code = "BY" + ("-NC" if "non" in w else "") + ("-ND" if "deriv" in w else "") + ("-SA" if "share" in w else "")
            ver = m[4] or ""
        else:
            code, ver = m[5].upper(), m[6] or ""
        if code.startswith("BY"):
            return f"CC {code}" + (f" {ver}" if ver else "")
    return ""


CR_UA = "zhiyan-paper-video/1.0 (https://hopkit.ai)"


def curl_get(url: str, timeout: int) -> bytes | None:
    """Windows 没预装 Crossref 证书链的根证书（Amazon Root CA 1），Python 校验失败；
    系统自带的 curl 用 Windows 证书库，会自动补上。没有 curl 或也失败时返回 None。"""
    import subprocess
    exe = shutil.which("curl")
    if not exe:
        return None
    try:
        r = subprocess.run([exe, "-sfL", "--max-time", str(timeout), "-A", CR_UA, url], capture_output=True,
                           timeout=timeout + 5)
    except (OSError, subprocess.SubprocessError):
        return None
    return r.stdout if r.returncode == 0 and r.stdout else None


def crossref(doi: str, timeout: int = 8) -> dict:
    url = f"https://api.crossref.org/works/{doi}"
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": CR_UA}), timeout=timeout) as r:
            raw = r.read()
    except urllib.error.HTTPError:
        raise
    except (urllib.error.URLError, OSError):
        raw = curl_get(url, timeout)
        if raw is None:
            raise
    m = json.loads(raw.decode("utf-8"))["message"]
    authors = [" ".join(x for x in (a.get("given"), a.get("family")) if x) or a.get("name", "") for a in m.get("author", [])]
    issued = (m.get("issued") or {}).get("date-parts") or [[None]]
    lic = ""
    for x in m.get("license") or []:
        lic = license_of(x.get("URL", "")) or lic
    return {"题目": (m.get("title") or [""])[0], "作者": [a for a in authors if a],
            "期刊": (m.get("container-title") or [""])[0], "期刊简称": (m.get("short-container-title") or [""])[0],
            "年": issued[0][0], "卷": m.get("volume", ""), "期": m.get("issue", ""),
            "页码": m.get("article-number") or m.get("page", ""), "许可": lic}


def pdf_meta(path: Path) -> tuple[dict, str]:
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(path.read_bytes())
    md = doc.get_metadata_dict()
    head = "\n".join(doc[i].get_textpage().get_text_range() for i in range(min(2, len(doc))))
    tail = "\n".join(doc[i].get_textpage().get_text_range() for i in range(max(0, len(doc) - 3), len(doc)))
    doc.close()
    return md, head + "\n" + tail


def meta_of(src: Path, units: list[dict], title: str, online: bool, say=print) -> dict:
    meta = {"题目": title, "作者": [], "期刊": "", "期刊简称": "", "年": None, "卷": "", "期": "", "页码": "",
            "DOI": "", "许可": "", "来源": src.name, "题录来源": "论文文件"}
    text = "\n".join(u["文本"] for u in units[:30] + units[-40:])
    if src.suffix.lower() == ".pdf":
        md, raw = pdf_meta(src)
        text = raw + "\n" + text
        subj = md.get("Subject") or ""
        m = re.match(r"\s*([^,;]{3,80}),\s*doi:\s*(10\.\S+)", subj, re.I)
        if m:
            meta["期刊"], meta["DOI"] = m[1].strip(), clean_doi(m[2])
        if md.get("Author") and len(md["Author"]) < 200:
            meta["作者"] = [a.strip() for a in re.split(r"[;,，、]| and ", md["Author"])
                          if a.strip() and not PLACEHOLDER.match(a.strip())]
        y = re.search(r"(?:©|\(c\)|Copyright)\s*(?:The Author\(s\)\s*)?((?:19|20)\d\d)", raw, re.I) or \
            re.match(r"D:((?:19|20)\d\d)", md.get("CreationDate") or "")
        if y:
            meta["年"] = int(y[1])
    if not meta["DOI"]:
        m = DOI.search(text)
        if m:
            meta["DOI"] = clean_doi(m[1])
    meta["许可"] = license_of(text)
    if meta["DOI"] and online:
        try:
            cr = crossref(meta["DOI"])
            for k, v in cr.items():
                if v and (k != "题目" or not meta["题目"] or len(meta["题目"]) < 10):
                    meta[k] = v
            meta["题录来源"] = "Crossref"
            say(f"  ✓ 按 DOI 从 Crossref 查到题录（{len(cr['作者'])} 位作者）")
        except Exception as e:  # noqa: BLE001
            say(f"  · Crossref 没查到（{type(e).__name__}），题录从论文文件里读，请核对 {PAPER_DIR}/{META}")
    return meta


def license_note(meta: dict, own: bool, lang: str = "zh") -> dict:
    """图表能不能用、片尾怎么署名、发布说明怎么提醒。片尾跟视频的语言走，提醒是给本人看的，用中文。"""
    lic = meta.get("许可") or ""
    nc, nd = "-NC" in lic, "-ND" in lic
    en = lang == "en"
    if lic and not nd:
        return {"可转载": True, "片尾": f"Figures from the paper ({lic}), cropped" if en else f"图表来自原论文（{lic}），已裁剪",
                "提醒": f"论文按 {lic} 开放获取，图表可以用，片尾和简介已写明出处" + (
                    "；NC 表示不能商用，带货、广告视频不要用" if nc else "")}
    if lic and nd:
        return {"可转载": False, "片尾": f"Figures from the paper ({lic})" if en else f"图表来自原论文（{lic}）",
                "提醒": f"{lic} 不允许改编：裁剪、放大局部可能算改编，转发前请确认授权，或只用整张原图"}
    who = "这是本人的论文，但" if own else ""
    return {"可转载": False, "片尾": "Figures © the original publisher" if en else "图表版权归原论文出版方所有",
            "提醒": f"{who}没有读到开放许可（CC BY 等）：图表版权属于出版社，转发前请确认授权（看出版协议或期刊的作者权利说明）"}


def citation(meta: dict, lang: str = "zh") -> str:
    au = meta.get("作者") or []
    if not au:
        who = "作者待核对" if lang == "zh" else "Authors"
    elif len(au) == 1:
        who = au[0]
    elif len(au) == 2:
        who = f"{au[0]} & {au[1]}"
    else:
        who = f"{au[0]} et al."
    parts = [f"{who} ({meta['年']})" if meta.get("年") else who, meta.get("题目", "")]
    j = meta.get("期刊简称") or meta.get("期刊") or ""
    if j:
        vol = j + (f" {meta['卷']}" if meta.get("卷") else "") + (f", {meta['页码']}" if meta.get("页码") else "")
        parts.append(vol)
    s = ". ".join(p.strip().rstrip(".") for p in parts if p) + "."
    if meta.get("DOI"):
        s += f" https://doi.org/{meta['DOI']}"
    return s


# ---------------------------------------------------------------- 读入

def work_dir(paper: Path, out: str | None) -> Path:
    return Path(out).expanduser().resolve() if out else paper.parent / f"{paper.stem[:40]}-视频"


def read(paper: Path, wd: Path, online: bool, say=print) -> dict:
    if paper.suffix.lower() not in SUFFIX:
        raise PaperError(f"只支持 PDF 和 Word（.docx）：{paper.name}")
    pd = wd / PAPER_DIR
    pd.mkdir(parents=True, exist_ok=True)
    dst = pd / ("原文" + paper.suffix.lower())
    if paper.resolve() != dst.resolve():
        shutil.copy2(paper, dst)
    try:
        units, title, info = mr.read_manuscript(dst)
    except mr.UserError as e:
        raise PaperError(str(e)) from None
    refs, pool = number_units(units, dst.suffix.lower() == ".docx")
    meta = meta_of(dst, units, title, online, say)
    meta["来源"] = paper.name
    (pd / META).write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    data = {"段落": refs, "原文": [{"文本": u["文本"], "页": u.get("页")} for u in pool],
            "图页": info.get("图页", []), "总页数": info.get("总页数")}
    (pd / UNITS).write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    md = [f"# {meta['题目']}", "", "<!-- 写稿时每句末尾标出处：[P12] 是第 12 段，[图2] 是图 2 的图注。数字只能用这里有的。 -->", ""]
    sec = None
    for r in refs:
        if r["标签"].startswith("P") and r["章节"] != sec:
            sec = r["章节"]
            md += [f"## {sec or '（开头）'}", ""]
        if r["标签"] == next((x["标签"] for x in refs if not x["标签"].startswith("P")), None):
            md += ["## 图注", ""]
        md += [f"[{r['标签']}]（第 {r['页']} 页）{r['文本']}" if r.get("页") else f"[{r['标签']}] {r['文本']}", ""]
    (pd / PARAS).write_text("\n".join(md), encoding="utf-8")
    return {"meta": meta, "refs": refs, "info": info, "units": units}


def load_meta(wd: Path) -> dict:
    f = wd / PAPER_DIR / META
    if not f.exists():
        raise PaperError("还没读论文：先运行 read 论文文件")
    try:
        return json.loads(f.read_text(encoding="utf-8"))
    except ValueError as e:
        raise PaperError(f"{PAPER_DIR}/{META} 改坏了（{e}），改回合法的 JSON，或重新 read") from None


def load_units(wd: Path) -> dict:
    f = wd / PAPER_DIR / UNITS
    if not f.exists():
        raise PaperError("还没读论文：先运行 read 论文文件")
    return json.loads(f.read_text(encoding="utf-8"))


def source_file(wd: Path) -> Path:
    for s in (".pdf", ".docx"):
        if (wd / PAPER_DIR / f"原文{s}").exists():
            return wd / PAPER_DIR / f"原文{s}"
    raise PaperError("paper/ 里没有原文，重新 read")
