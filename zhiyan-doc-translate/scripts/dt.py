"""Word / PPT 翻译（保留排版）：把文档按段拆成几份待翻译的文字，翻好后按原来的字体、加粗、颜色、链接、表格、图片位置填回去，
出译文 Word / PPT 或上下对照稿；核对漏段、没翻的段、数字和专有名词对不对得上、格式标记丢没丢、术语表用没用上、PPT 译文变长会不会溢出。
本机运行，免费，不联网；翻译由你自己的 AI 来做。"""
from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from pathlib import Path

import hk_route as hk
import dt_ooxml as ox

LANGS = {
    "英文": ("英文", "latin"), "英语": ("英文", "latin"), "english": ("英文", "latin"), "en": ("英文", "latin"),
    "中文": ("中文", "han"), "简体中文": ("中文", "han"), "汉语": ("中文", "han"), "zh": ("中文", "han"), "chinese": ("中文", "han"),
    "繁体中文": ("繁体中文", "han"), "繁体": ("繁体中文", "han"),
    "日文": ("日文", "ja"), "日语": ("日文", "ja"), "ja": ("日文", "ja"), "japanese": ("日文", "ja"),
    "韩文": ("韩文", "ko"), "韩语": ("韩文", "ko"), "ko": ("韩文", "ko"), "korean": ("韩文", "ko"),
    "法文": ("法文", "latin"), "法语": ("法文", "latin"), "fr": ("法文", "latin"),
    "德文": ("德文", "latin"), "德语": ("德文", "latin"), "de": ("德文", "latin"),
    "西班牙文": ("西班牙文", "latin"), "西班牙语": ("西班牙文", "latin"), "es": ("西班牙文", "latin"),
    "葡萄牙文": ("葡萄牙文", "latin"), "葡萄牙语": ("葡萄牙文", "latin"), "pt": ("葡萄牙文", "latin"),
    "意大利文": ("意大利文", "latin"), "意大利语": ("意大利文", "latin"), "it": ("意大利文", "latin"),
    "越南文": ("越南文", "latin"), "越南语": ("越南文", "latin"), "vi": ("越南文", "latin"),
    "印尼文": ("印尼文", "latin"), "印尼语": ("印尼文", "latin"), "id": ("印尼文", "latin"),
    "俄文": ("俄文", "cyr"), "俄语": ("俄文", "cyr"), "ru": ("俄文", "cyr"),
    "泰文": ("泰文", "thai"), "泰语": ("泰文", "thai"), "th": ("泰文", "thai"),
    "阿拉伯文": ("阿拉伯文", "arab"), "阿拉伯语": ("阿拉伯文", "arab"), "ar": ("阿拉伯文", "arab"),
}
SCRIPT = {
    "latin": re.compile(r"[A-Za-zÀ-ɏ]"), "han": re.compile(r"[㐀-鿿]"), "ja": re.compile(r"[぀-ヿ]"),
    "ko": re.compile(r"[가-힯]"), "cyr": re.compile(r"[Ѐ-ӿ]"), "thai": re.compile(r"[฀-๿]"),
    "arab": re.compile(r"[؀-ۿ]"),
}
MARK = re.compile(r"^\s*\[(P\d{4,5})(?:[ \t][^\]]*)?\]\s*(.*)$")
NUM = re.compile(r"(?<![A-Za-z\d.])\d+(?:[.,:]\d+)*")
WAN = re.compile(r"\d+(?:\.\d+)?\s*(?:万|亿|千|百)")
TERM = re.compile(r"(?<![A-Za-z0-9])[A-Za-z][A-Za-z0-9]*(?:[-+.][A-Za-z0-9]+)*(?![A-Za-z0-9])")
MONTHS = re.compile(r"(?i)\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b|janvier|février|mars|avril|mai|juin|juillet|"
                    r"août|septembre|octobre|novembre|décembre|januar|februar|märz|juni|juli|oktober|dezember|enero|febrero|marzo|"
                    r"abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre")
CODE = re.compile(r"[(){}\[\]=;<>\\$@#]|://|\w_\w|^\s{2,}")
INFO = "_info.json"
AREA_NOTE = {
    "正文": "正文（含表格）", "页眉页脚": "页眉页脚", "脚注尾注": "脚注尾注", "文本框": "文本框", "SmartArt": "SmartArt 图形",
    "图表": "图表标题和坐标轴", "幻灯片": "幻灯片（含表格）", "备注": "演讲者备注",
}


def lang_of(s):
    if not s:
        return None
    k = s.strip().lower()
    if k in LANGS:
        return LANGS[k]
    for name, v in LANGS.items():
        if len(name) >= 2 and name in k:
            return v
    raise hk.UserError(f"不认识「{s}」：写 英文、中文、日文、韩文、法文、德文、西班牙文、葡萄牙文、意大利文、俄文、越南文、泰文、阿拉伯文")


def need_doc(path):
    f = Path(path).expanduser()
    suf = f.suffix.lower()
    if suf in (".doc", ".ppt", ".wps", ".dps"):
        raise hk.UserError(f"{f.name} 是老格式：在 Word / PowerPoint / WPS 里另存为 .docx / .pptx 再给")
    if suf == ".pdf":
        raise hk.UserError("PDF 不能直接按排版翻：先用 hopkit-pdf-tools 转成 Word（扫描件先转文字），再拿 Word 来翻")
    if suf in (".xlsx", ".xls", ".csv"):
        raise hk.UserError("Excel 不在这个技能里：表格内容复制出来让 AI 翻，或者转成 Word 表格")
    f = hk.need_file(path, ".docx", ".docm", ".dotx", ".pptx", ".pptm", ".potx")
    return f


def open_doc(f, notes=True):
    try:
        return ox.Doc(f, notes=notes)
    except Exception as e:  # noqa: BLE001  坏文件、加密文件
        if "zip" in str(e).lower() or "encrypted" in str(e).lower() or type(e).__name__ in ("BadZipFile", "XMLSyntaxError"):
            raise hk.UserError(f"{f.name} 打不开：文件坏了或者加了密码。在 Word / PowerPoint 里打开、去掉密码后另存一份再给") from e
        raise


def one_line(s):
    return (s or "").replace("\r", "").replace("\n", "{br}")


def show(issues, indent="  ", limit=None):
    shown = issues if limit is None else issues[:limit]
    for lv, msg, tip in shown:
        print(f"{indent}{lv} {msg}" + (f"：{tip}" if tip else ""))
    if limit is not None and len(issues) > limit:
        print(f"{indent}……还有 {len(issues) - limit} 条，见核对表")


# ---------------------------------------------------------------- 术语表

def read_glossary(path):
    if not path:
        return []
    f = hk.need_file(path, ".csv", ".txt", ".md", ".xlsx", ".tsv")
    rows = []
    if f.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        wb = load_workbook(f, read_only=True, data_only=True)
        rows = [[("" if c is None else str(c)).strip() for c in r[:2]] for r in wb.worksheets[0].iter_rows(values_only=True)]
        wb.close()
    elif f.suffix.lower() in (".csv", ".tsv"):
        text = hk.read_text(f)
        rows = [[c.strip() for c in r[:2]] for r in csv.reader(text.splitlines(), delimiter="\t" if f.suffix.lower() == ".tsv" else ",")]
    else:
        for ln in hk.read_text(f).splitlines():
            ln = ln.strip().strip("|")
            if not ln or ln.startswith("#") or re.fullmatch(r"[\s|:\-]+", ln):
                continue
            parts = re.split(r"\s*(?:=>|->|=|\t|\||,|，|：)\s*", ln, maxsplit=1)
            rows.append([p.strip() for p in parts])
    out = []
    for r in rows:
        if len(r) < 2 or not r[0] or not r[1]:
            continue
        if r[0] in ("原文", "术语", "source", "Source", "中文", "英文") and len(out) == 0:
            continue
        out.append((r[0], r[1]))
    if not out:
        raise hk.UserError(f"{f.name} 里没读到术语：一行一对，写成「原文,译文」或者两列表格")
    return out


def has_term(text, term):
    if re.search(r"[A-Za-z]", term):
        return re.search(r"(?<![A-Za-z])" + re.escape(term) + r"(?![A-Za-z])", text, re.I) is not None
    return term in text


# ---------------------------------------------------------------- 拆

def batch_name(i, kind="原文"):
    return f"{kind}-{i:02d}.txt"


def cmd_split(a):
    f = need_doc(a.file)
    to = lang_of(a.to) if a.to else None
    doc = open_doc(f, notes=not a.no_notes)
    if not doc.order:
        raise hk.UserError(f"{f.name} 里没找到要翻的文字（图片里的字、扫描件翻不了）")
    gl = read_glossary(a.glossary)
    out = Path(a.out).expanduser() if a.out else f.with_name(f.stem + "-翻译")
    if out.exists():
        old = load_info(out, quiet=True)
        if old and old.get("finger") != doc.finger:
            out = hk.new_path(out)
        elif old and any(out.glob("译文*.txt")):
            print(f"  提醒 {out.name} 里已经有译文文件，原文那几份重新写，译文的不动\n")
    out.mkdir(parents=True, exist_ok=True)
    for old in out.glob("原文-*.txt"):
        old.unlink()
    batches, cur, size = [], [], 0
    for sid, src, area, part in doc.order:
        n = len(ox.plain(src))
        if cur and size + n > a.chars:
            batches.append(cur)
            cur, size = [], 0
        cur.append((sid, src, area, part))
        size += n
    if cur:
        batches.append(cur)
    lang = to[0] if to else "（目标语言）"
    for i, b in enumerate(batches, 1):
        used = [(s, t) for s, t in gl if any(has_term(ox.plain(src), s) for _, src, _, _ in b)]
        head = [f"# {f.name} 待翻译 第 {i}/{len(batches)} 份，翻成{lang}。",
                "# 规则：",
                "# 1. 每段开头一行 [P0001 …]，译文照样先写这一行（方括号里的编号不能改），下一行写译文，一段写一行。",
                "# 2. {1}…{/1} 是加粗、颜色、链接这类格式：把对应的译文包进去，编号不变；{#1} 是图片、公式、页码、脚注编号，原样放到译文里合适的位置。",
                "# 3. {br} 是换行、{tab} 是制表符，原样保留；不要合并、拆分、跳过段落；人名、代码、网址、型号原样抄。",
                f"# 4. 译文写到同一个文件夹的 {batch_name(i, '译文')}，开头这几行 # 不用抄。"]
        if used:
            head.append("# 术语（必须这样译）：" + "；".join(f"{s} = {t}" for s, t in used))
        body = [f"[{sid} {area}]\n{one_line(src)}" for sid, src, area, _ in b]
        (out / batch_name(i)).write_text("\n".join(head) + "\n\n" + "\n\n".join(body) + "\n", encoding="utf-8")
    info = {"file": f.name, "finger": doc.finger, "kind": doc.kind, "to": to[0] if to else None, "notes": not a.no_notes,
            "segments": len(doc.order), "batches": len(batches), "glossary": str(Path(a.glossary).expanduser().resolve()) if a.glossary else None}
    (out / INFO).write_text(json.dumps(info, ensure_ascii=False, indent=1), encoding="utf-8")
    chars = sum(len(ox.plain(s)) for _, s, _, _ in doc.order)
    paras = sum(1 for p in doc.paras if p.src is not None)
    print(f"【{f.name}】{paras} 段要翻（去掉重复的 {len(doc.order)} 段），约 {chars:,} 字符，拆成 {len(batches)} 份")
    for ar, c in doc.area_count().items():
        print(f"  {AREA_NOTE.get(ar, ar)}：{c} 段")
    tips = []
    if doc.changes:
        tips.append(("提醒", f"有 {doc.changes} 处修订（修订模式改过的地方）", "按「接受修订」后的文字翻，删掉的字不进译文；最好先在 Word 里接受或拒绝全部修订再翻"))
    if doc.has_toc:
        tips.append(("提醒", "有自动目录", "填回去以后在 Word 里点目录 →「更新域」→「更新整个目录」，目录才会变成译文"))
    if doc.fields:
        tips.append(("提醒", f"有 {doc.fields} 个域（页码、交叉引用、日期这类）", "域里的字不翻，在译文里显示成 {#n}，原样留着就行"))
    if doc.pics:
        tips.append(("提醒", f"有 {doc.pics} 张图片", "图片里的字翻不了，要改的话另外处理"))
    if doc.kind == "docx":
        tips.append(("提醒", "批注、图表里的数据表（分类名、系列名）不翻", "要翻的话在 Word 里改"))
    if gl:
        tips.append(("提醒", f"术语表 {len(gl)} 条", "每份开头列出这一份用到的术语"))
    show(tips)
    print(f"\n待翻译：{out}/原文-01.txt" + (f" … 原文-{len(batches):02d}.txt" if len(batches) > 1 else ""))
    print("一份一份翻，译文写成同一个文件夹里的 译文-01.txt、译文-02.txt……；翻完先 check，再 fill。")
    return 0


# ---------------------------------------------------------------- 读译文

def load_info(folder, quiet=False):
    p = Path(folder) / INFO
    if not p.is_file():
        if quiet:
            return None
        raise hk.UserError(f"{folder} 里没有 {INFO}：先用 split 拆一遍，译文放在拆出来的那个文件夹里")
    return json.loads(p.read_text(encoding="utf-8"))


def norm_tokens(s):
    s = re.sub(r"[｛{]\s*([/／#＃]?)\s*(\d+)\s*[｝}]", lambda m: "{" + m[1].replace("／", "/").replace("＃", "#") + m[2] + "}", s)
    s = re.sub(r"[｛{]\s*(br|BR|Br|tab|TAB|Tab)\s*[｝}]", lambda m: "{" + m[1].lower() + "}", s)
    return s


def parse_tr(files, joiner):
    """返回 ({id: 译文}, 重复的 id)"""
    out, dup = {}, []
    for f in files:
        cur, buf = None, []

        def flush():
            if cur is None:
                return
            lines = [x.strip() for x in buf if x.strip() and not x.strip().startswith("```")]
            text = norm_tokens(joiner.join(lines)).strip()
            if cur in out:
                dup.append(cur)
            out[cur] = text

        for ln in hk.read_text(f).splitlines():
            m = MARK.match(ln)
            if m:
                flush()
                cur, buf = m[1], [m[2]] if m[2] else []
                continue
            if cur is not None:
                buf.append(ln)
        flush()
    return out, dup


def tr_files(folder, tr):
    if tr:
        return [hk.need_file(x, ".txt", ".md") for x in tr]
    fs = sorted(set(Path(folder).glob("译文*.txt")) | set(Path(folder).glob("译文*.md")), key=lambda p: ox._nat(p.name))
    if not fs:
        raise hk.UserError(f"{folder} 里没有译文文件：翻好的写成 译文-01.txt、译文-02.txt……（和 原文-01.txt 一一对应）")
    return fs


def setup(a):
    f = need_doc(a.file)
    folder = Path(a.dir).expanduser() if a.dir else f.with_name(f.stem + "-翻译")
    info = load_info(folder)
    doc = open_doc(f, notes=info.get("notes", True))
    to = lang_of(a.to) if getattr(a, "to", None) else (lang_of(info["to"]) if info.get("to") else None)
    files = tr_files(folder, getattr(a, "tr", None))
    joiner = "" if to and to[1] in ("han", "ja") else " "
    trans, dup = parse_tr(files, joiner)
    gpath = getattr(a, "glossary", None) or info.get("glossary")
    gl = read_glossary(gpath) if gpath and Path(gpath).expanduser().is_file() else []
    return f, folder, info, doc, to, files, trans, dup, gl


# ---------------------------------------------------------------- 核对

def script_of(text):
    counts = {k: len(r.findall(text)) for k, r in SCRIPT.items()}
    return max(counts, key=counts.get) if any(counts.values()) else None


def check_seg(src, tr, to, gl):
    iss = []
    ps, pt = ox.plain(src), ox.plain(tr)
    if not pt.strip():
        return [("✘", "译文是空的", "")]
    sl = len(ox.LETTER.findall(ps))
    src_script = script_of(ps)
    if to:
        tgt = to[1]
        hit = SCRIPT[tgt].findall(pt) if tgt != "ja" else SCRIPT["ja"].findall(pt) + SCRIPT["han"].findall(pt)
        if src_script != tgt and not (tgt == "ja" and src_script == "han") and sl >= 2:
            if not hit and TERM.sub("", ps).strip() and pt.strip() == ps.strip():
                if CODE.search(ps):
                    iss.append(("提醒", "和原文一样", "代码、命令、网址不用翻；是正文的话要翻"))
                else:
                    iss.append(("✘", "和原文一模一样，没翻", ""))
            elif not hit and src_script not in ("latin",) and sl >= 4:
                iss.append(("✘", f"译文里没有{to[0]}", "像是没翻"))
            elif src_script and src_script != tgt and tgt in ("latin", "cyr", "ko", "thai", "arab") and src_script in ("han", "ja", "ko"):
                left = len(SCRIPT[src_script].findall(pt))
                if left >= 2 and left > 0.15 * max(1, len(hit)):
                    bits = "".join(dict.fromkeys(re.findall(SCRIPT[src_script].pattern + "+", pt)))[:20]
                    iss.append(("提醒", f"还有没翻的字：{bits}", ""))
    elif pt.strip() == ps.strip() and sl >= 6:
        iss.append(("提醒", "和原文一模一样", "是不是没翻"))
    # 格式标记
    for kind, pat, say in (("{n}", r"\{(\d+)\}", "格式（加粗、颜色、链接）"), ("{/n}", r"\{/(\d+)\}", None), ("{#n}", r"\{#(\d+)\}", "图片、页码、脚注编号")):
        a_, b_ = sorted(set(re.findall(pat, src))), set(re.findall(pat, tr))
        lost = [x for x in a_ if x not in b_]
        if lost and say:
            tip = "这几处会放到段尾" if kind == "{#n}" else "对应的词会变成普通格式"
            iss.append(("提醒", f"{say} 标记 " + "、".join(kind.replace("n", x) for x in lost) + " 丢了", tip))
    opens, closes = re.findall(r"\{(\d+)\}", tr), re.findall(r"\{/(\d+)\}", tr)
    if sorted(opens) != sorted(closes) and set(opens) <= set(re.findall(r"\{(\d+)\}", src)):
        iss.append(("提醒", "{n} 和 {/n} 没配对", "后面的字会一直用那个格式"))
    # 数字
    ns = [x.replace(",", "") for x in NUM.findall(TERM.sub(" ", ps))]
    nt = set(x.replace(",", "") for x in NUM.findall(TERM.sub(" ", pt)))
    nt |= {x.split(".")[0] for x in nt}
    has_month = bool(MONTHS.search(pt))
    miss = []
    for x in dict.fromkeys(ns):
        if x in nt or x.lstrip("0") in nt:
            continue
        if has_month and x.isdigit() and 1 <= int(x) <= 12:
            continue
        if re.search(re.escape(x) + r"\s*(?:万|亿)", ps):
            continue
        miss.append(x)
    if miss:
        iss.append(("提醒", "数字对不上：原文有 " + "、".join(miss[:6]) + "，译文里没找到", "核对是不是漏了、写错了；换了写法（中文数字、单位换算）就不用管"))
    if WAN.search(ps) and to and to[1] == "latin":
        iss.append(("提醒", "原文有「万、亿」", "换成 thousand / million / billion 时核对一下位数"))
    # 专有名词、型号（原文是中日韩文时，夹在里面的英文词一般原样保留）
    if src_script in ("han", "ja", "ko") and (not to or to[1] != src_script):
        terms = [t for t in dict.fromkeys(TERM.findall(ps)) if len(t) >= 2 and (re.search(r"[A-Z0-9]", t))]
        lost = [t for t in terms if t.lower() not in pt.lower()]
        if lost:
            iss.append(("提醒", "原文里的 " + "、".join(lost[:6]) + " 译文里没有", "专有名词、型号、缩写一般原样保留"))
    elif src_script == "latin" and to and to[1] != "latin":
        terms = [t for t in dict.fromkeys(TERM.findall(ps)) if re.search(r"\d", t) or re.search(r"[a-z][A-Z]", t) or (t.isupper() and len(t) >= 3)]
        lost = [t for t in terms if t.lower() not in pt.lower()]
        if lost:
            iss.append(("提醒", "原文里的 " + "、".join(lost[:6]) + " 译文里没有", "缩写、型号译成中文时确认没译错"))
    # 长度
    ws, wt = ox.vis_width(src), ox.vis_width(tr)
    if ws >= 40 and wt < ws * 0.3:
        iss.append(("提醒", f"译文比原文短很多（{wt}/{ws}）", "可能漏了半句"))
    # 术语
    for s, t in gl:
        if has_term(ps, s) and not has_term(pt, t):
            iss.append(("提醒", f"术语「{s}」没按「{t}」译", ""))
    return iss


def run_check(doc, to, trans, dup, gl, quiet=False):
    rows, miss, extra = [], [], []
    ids = {sid for sid, *_ in doc.order}
    for sid, src, area, part in doc.order:
        tr = trans.get(sid)
        if tr is None:
            miss.append(sid)
            rows.append((sid, area, src, "", [("✘", "没有译文", "填回去时保留原文")]))
            continue
        rows.append((sid, area, src, tr, check_seg(src, tr, to, gl)))
    extra = [k for k in trans if k not in ids]
    head = []
    if miss:
        head.append(("✘", f"{len(miss)} 段没有译文：" + "、".join(miss[:8]) + ("……" if len(miss) > 8 else ""), "补上再 fill；不补的段落保留原文"))
    if extra:
        head.append(("提醒", "译文里有原文没有的编号：" + "、".join(extra[:8]), "编号写错了，这几段不会填进去"))
    if dup:
        head.append(("提醒", "这几段写了两次：" + "、".join(dict.fromkeys(dup)), "用的是后面那次"))
    return rows, head


def cmd_check(a):
    f, folder, info, doc, to, files, trans, dup, gl = setup(a)
    if info.get("finger") != doc.finger:
        raise hk.UserError(f"{f.name} 拆过以后改过了，段落编号对不上：重新 split（已经翻好的段落让 AI 照旧文件抄过去）")
    rows, head = run_check(doc, to, trans, dup, gl)
    bad = [r for r in rows if any(x[0] == "✘" for x in r[4]) and r[3]]
    warn = [r for r in rows if r[4] and r[3]]
    done = sum(1 for r in rows if r[3])
    print(f"【{f.name}】→ {to[0] if to else '（没写目标语言）'}　{len(doc.order)} 段，有译文 {done} 段（{len(files)} 个译文文件）")
    if not to:
        print("  提醒 没写目标语言：加 --to 英文，才能查出没翻的段")
    show(head)
    items = []
    for sid, area, src, tr, iss in warn:
        for lv, msg, tip in iss:
            items.append((lv, f"{sid}（{area}）{msg}", tip))
    items.sort(key=lambda x: x[0] != "✘")
    show(items, limit=a.limit)
    out = hk.new_path(folder / "核对.xlsx")
    write_check(out, rows)
    nbad = sum(1 for h in head if h[0] == "✘") + len(bad)
    print(f"\n核对表：{out}（逐段原文、译文、问题）")
    print(f"{sum(1 for x in items if x[0] == '✘') + sum(1 for x in head if x[0] == '✘')} 个要改，"
          f"{sum(1 for x in items if x[0] != '✘') + sum(1 for x in head if x[0] != '✘')} 个提醒。改完再 check，没问题就 fill。")
    return 1 if nbad else 0


def write_check(out, rows):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "逐段核对"
    ws.append(["编号", "位置", "原文", "译文", "问题"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
    red, yel = PatternFill("solid", fgColor="F8CBAD"), PatternFill("solid", fgColor="FFF2CC")
    for sid, area, src, tr, iss in rows:
        ws.append([sid, area, src, tr, "；".join(m + (f"（{t}）" if t else "") for _, m, t in iss)])
        if iss:
            fill = red if any(x[0] == "✘" for x in iss) else yel
            ws.cell(ws.max_row, 5).fill = fill
    for c_, wd in zip("ABCDE", (8, 10, 50, 50, 40)):
        ws.column_dimensions[c_].width = wd
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


# ---------------------------------------------------------------- 填

def cmd_fill(a):
    f, folder, info, doc, to, files, trans, dup, gl = setup(a)
    if info.get("finger") != doc.finger:
        raise hk.UserError(f"{f.name} 拆过以后改过了，段落编号对不上：用拆的时候那一版文件，或者重新 split")
    rows, head = run_check(doc, to, trans, dup, gl)
    empty = {sid for sid, _, _, tr, iss in rows if tr and any(m == "译文是空的" for _, m, _ in iss)}
    use = {k: v for k, v in trans.items() if k not in empty}
    if a.bilingual and doc.kind != "docx":
        raise hk.UserError("上下对照只做 Word；PPT 的对照版建议原文、译文各出一份")
    tag = "对照" if a.bilingual else (to[0] if to else "译文")
    out = hk.new_path(Path(a.out).expanduser().with_suffix(f.suffix) if a.out else f.with_name(f"{f.stem}-{tag}{f.suffix}"))
    done, miss, moved, width = doc.fill(use, out, a.font, a.bilingual)
    print(f"【{f.name}】→ {out.name}")
    print(f"  填了 {done} 段" + (f"，{miss} 段没有译文、保留原文" if miss else "") + (f"（其中 {len(empty)} 段译文是空的）" if empty else ""))
    nbad = sum(1 for r in rows if r[3] and any(x[0] == "✘" for x in r[4]))
    if nbad:
        print(f"  ✘ {nbad} 段像是没翻好：先 check 看核对表")
    if moved:
        print(f"  提醒 {moved} 处图片、页码、脚注编号的标记译文里没有，放到了段尾：打开看一下位置")
    if a.bilingual:
        print("  上下对照：每段原文（灰色）在上，译文在下；原文段不进目录、不带编号")
    if doc.kind == "pptx":
        long = []
        for part, ws, wt in sorted(width, key=lambda x: ox._nat(x[0])):
            m = re.search(r"slide(\d+)\.xml$", part)
            if m and ws >= 20 and wt > ws * 1.25:
                long.append((int(m[1]), wt / ws))
        if long:
            print("  提醒 这几页译文比原文长不少，看看文字框有没有溢出（缩字号或者让文字框自动缩放）：")
            print("    " + "、".join(f"第 {n} 页 +{(r - 1) * 100:.0f}%" for n, r in long[:20]))
            print("    （页码是文件里的顺序；调过幻灯片顺序的，以 PowerPoint 里看到的为准）")
    if doc.has_toc:
        print("  提醒 有自动目录：在 Word 里点目录 →「更新域」→「更新整个目录」")
    if to and to[1] in ("han", "ja", "ko") and not a.font:
        print("  提醒 翻成中日韩文后字体沿用原来的西文字体设置，显示不对的话加 --font 宋体（或微软雅黑等）再出一次")
    print(f"\n译文：{out}")
    print("打开通读一遍：版式、换行、表格宽度在 Word / PowerPoint 里看最准。")
    return 1 if nbad or miss else 0


def cmd_stats(a):
    f = need_doc(a.file)
    doc = open_doc(f, notes=not a.no_notes)
    chars = sum(len(ox.plain(s)) for _, s, _, _ in doc.order)
    allc = sum(len(ox.plain(p.src)) for p in doc.paras if p.src is not None)
    words = sum(len(re.findall(r"[A-Za-zÀ-ɏ]+(?:'[A-Za-z]+)?", ox.plain(s))) for _, s, _, _ in doc.order)
    cjk = sum(len(ox.CJK.findall(ox.plain(s))) for _, s, _, _ in doc.order)
    print(f"【{f.name}】")
    print(f"  要翻 {sum(1 for p in doc.paras if p.src is not None)} 段，去掉重复 {len(doc.order)} 段")
    print(f"  {allc:,} 字符（去重后 {chars:,}）；中日韩文字 {cjk:,} 个，西文单词 {words:,} 个")
    for ar, c in doc.area_count().items():
        print(f"  {AREA_NOTE.get(ar, ar)}：{c} 段")
    if doc.changes:
        print(f"  修订 {doc.changes} 处")
    if doc.pics:
        print(f"  图片 {doc.pics} 张（图里的字不翻）")
    print(f"按每份 3000 字符拆，大约 {max(1, -(-chars // 3000))} 份。")
    return 0


def doctor():
    import lxml
    import openpyxl
    print(f"Python {sys.version.split()[0]}，lxml {lxml.__version__}，openpyxl {openpyxl.__version__}")
    print("能读 .docx .docm .dotx .pptx .pptm .potx；.doc / .ppt 先另存为新格式，PDF 先转 Word。")
    print("这个技能不联网、不用 Key，翻译由你用的 AI 来做。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="dt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("split", help="拆成几份待翻译的文字")
    c.add_argument("file")
    c.add_argument("--to", help="翻成什么：英文、中文、日文……")
    c.add_argument("--chars", type=int, default=3000, help="每份多少字符（默认 3000）")
    c.add_argument("--glossary", help="术语表：csv / xlsx / txt，一行「原文,译文」")
    c.add_argument("--no-notes", action="store_true", help="PPT 不翻演讲者备注")
    c.add_argument("--out", help="放到哪个文件夹（默认 文件名-翻译）")
    for name, hp in (("check", "核对译文"), ("fill", "填回去，出译文 Word / PPT")):
        c = s.add_parser(name, help=hp)
        c.add_argument("file")
        c.add_argument("--dir", help="拆出来的文件夹（默认 文件名-翻译）")
        c.add_argument("--tr", nargs="+", help="指定译文文件（默认文件夹里的 译文*.txt）")
        c.add_argument("--to", help="目标语言（split 时写过就不用写）")
        c.add_argument("--glossary", help="术语表")
        if name == "check":
            c.add_argument("--limit", type=int, default=40, help="屏幕上最多列几条")
        else:
            c.add_argument("--font", help="译文统一用这个字体：Times New Roman、宋体……")
            c.add_argument("--bilingual", action="store_true", help="Word 上下对照：原文（灰色）在上、译文在下")
            c.add_argument("--out")
    c = s.add_parser("stats", help="数一数要翻多少字")
    c.add_argument("file")
    c.add_argument("--no-notes", action="store_true")
    return hk.run(p, {"split": cmd_split, "check": cmd_check, "fill": cmd_fill, "stats": cmd_stats}, argv)


if __name__ == "__main__":
    sys.exit(main())
