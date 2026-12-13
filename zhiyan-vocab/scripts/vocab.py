"""背单词·单词本：本机把单词表拆成每天的新词，按艾宾浩斯排复习（第 1、2、4、7、15 天），
出计划表（Excel）、能双面打印的单词卡片、默写纸和答案（Word）。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import platform
import random
import re
import sys
from pathlib import Path

import hk_route as hk

KINDS = (".txt", ".md", ".csv", ".xlsx", ".docx")
REVIEW = (1, 2, 4, 7, 15)          # 学完第几天复习（学的当天算第 0 天）
POS = r"(?:n|v|vt|vi|adj|adv|prep|conj|pron|num|art|int|aux|abbr|phr|a|ad)\."
IPA = re.compile(r"\s*\[[^\]]*\]|\s*/[^/\s][^/]*/")  # 音标去掉
CJK = re.compile(r"[　-〿㐀-鿿＀-￯]")
MAX_WORDS = 20000


# ---------------------------------------------------------------- 读单词表

def split_line(s):
    """一行 → (单词, 释义)。认 tab、逗号、两个以上空格、词性（v. adj.）、第一个中文字前面断开"""
    s = re.sub(r"^\s*(?:\d+[.、)\s]\s*|[-*•]\s+)", "", s.strip())
    if not s or s.startswith("#"):
        return None
    for sep in ("\t", "｜", "|"):
        if sep in s:
            a, b = s.split(sep, 1)
            return a.strip(), b.strip(" \t|｜")
    s = IPA.sub(" ", s).strip()
    m = re.match(r"^(.+?)\s+(" + POS + r".*)$", s)
    if m and not CJK.search(m[1]):
        return m[1].strip(" ,，"), m[2].strip()
    m = CJK.search(s)
    if m and m.start() > 0:
        a, b = s[:m.start()], s[m.start():]
        a = re.sub(r"\s*[,，:：=]\s*$", "", a.rstrip())
        b = b.lstrip("，,：:＝= 　")
        if a:
            return a, b.strip()
    m = re.match(r"^(.+?)\s*[,，:：=]\s*(.+)$", s)
    if m and not CJK.search(m[1]):
        return m[1].strip(), m[2].strip()
    m = re.match(r"^(.+?)\s{2,}(.+)$", s)
    if m:
        return m[1].strip(), m[2].strip()
    return s, ""


HEAD_W = ("单词", "英文", "词汇", "word", "english", "vocabulary", "term")
HEAD_M = ("词性", "释义", "中文", "意思", "词义", "解释", "meaning", "chinese", "definition", "pos")


def table(raw):
    """表格（Excel、csv）：第一行是表头就按表头认单词列、词性列和释义列，例句之类的列不要；没表头取前两列"""
    raw = [[("" if x is None else str(x).strip()) for x in r] for r in raw]
    raw = [r for r in raw if any(r)]
    if not raw:
        return []
    h = [x.lower() for x in raw[0]]
    wc = next((i for i, x in enumerate(h) if x in HEAD_W), None)
    if wc is not None:
        mc = [i for i, x in enumerate(h) if i != wc and any(k == x or (len(k) > 1 and k in x) for k in HEAD_M)]
        body = raw[1:]
    else:
        mc, body = None, raw
    rows = []
    for r in body:
        if wc is not None:
            w = r[wc] if wc < len(r) else ""
            m = " ".join(r[i] for i in mc if i < len(r) and r[i]) if mc else ""
            rows.append((w, m) if m or not w else split_line(w))
            continue
        cells = [x for x in r if x]
        rows.append((cells[0], cells[1]) if len(cells) > 1 else split_line(cells[0]))
    return rows


def load(p):
    f = hk.need_file(p, *KINDS)
    if f.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        ws = load_workbook(f, read_only=True, data_only=True).active
        rows = table(ws.iter_rows(values_only=True))
    elif f.suffix.lower() == ".csv":
        rows = table(csv.reader(hk.read_text(f).splitlines()))
    else:
        rows = []
        for line in hk.read_text(f).splitlines():
            if line.strip().startswith("|") and re.fullmatch(r"\|[\s:|-]+\|?", line.strip()):
                continue
            if line.strip().startswith("|"):
                cells = [x.strip() for x in line.strip().strip("|").split("|") if x.strip()]
                rows.append((cells[0], " ".join(cells[1:])) if cells else None)
            else:
                rows.append(split_line(line))
    out, seen = [], set()
    for r in rows:
        if not r or not r[0]:
            continue
        w, m = r[0].strip(), r[1].strip()
        if w.lower() in HEAD_W:
            continue
        k = w.lower()
        if k in seen:
            continue
        seen.add(k)
        out.append((w, m))
    if not out:
        raise hk.UserError("没读出单词。一行一个：abandon v. 放弃 / abandon\t放弃 / abandon,放弃；Excel 第一列单词、第二列释义")
    if len(out) > MAX_WORDS:
        raise hk.UserError(f"一次最多 {MAX_WORDS} 个单词")
    return f, out


def out_dir(f, a):
    d = Path(a.out).expanduser() if getattr(a, "out", None) else f.parent
    d.mkdir(parents=True, exist_ok=True)
    return d


def stem(f):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", re.sub(r"_背单词计划(_\d+)?$", "", f.stem))[:30]


# ---------------------------------------------------------------- 计划

def date_of(s):
    if not s or s in ("今天", "today"):
        return dt.date.today()
    if s in ("明天", "tomorrow"):
        return dt.date.today() + dt.timedelta(days=1)
    m = re.fullmatch(r"(?:(\d{4})[-/.年])?(\d{1,2})[-/.月](\d{1,2})日?", s.strip())
    if not m:
        raise hk.UserError(f"日期写成 2026-12-01 或 12-01：{s}")
    try:
        return dt.date(int(m[1] or dt.date.today().year), int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"没有这一天：{s}") from None


def schedule(n_lists, rest):
    """第 i 天学第 i 个新单元（休息日不学新的）；复习按学完后的第 1、2、4、7、15 天。返回 [(第几天, 新单元, [复习单元])]"""
    days, d, k = {}, 0, 0
    learn = {}
    while k < n_lists:
        if rest and (d + 1) % rest == 0:  # 每 rest 天停一天新词，只复习
            d += 1
            continue
        learn[d] = k
        k += 1
        d += 1
    last = max(learn) + max(REVIEW)
    for day in range(last + 1):
        rev = [u for dd, u in learn.items() for r in REVIEW if dd + r == day]
        if day in learn or rev:
            days[day] = (learn.get(day), sorted(rev))
    return sorted((k, v[0], v[1]) for k, v in days.items())


def cmd_plan(a):
    f, words = load(a.words)
    if not 5 <= a.per_day <= 500:
        raise hk.UserError("--per-day 每天新词 5～500 个")
    if a.shuffle:
        random.Random(a.seed).shuffle(words)
    lists = [words[i:i + a.per_day] for i in range(0, len(words), a.per_day)]
    start = date_of(a.start)
    plan = schedule(len(lists), a.rest)
    end = start + dt.timedelta(days=plan[-1][0])
    if a.exam:
        exam = date_of(a.exam)
        if exam <= start:
            raise hk.UserError("考试日期要在开始日期后面")
        if end > exam:
            left = (exam - start).days
            reach = [r for r in REVIEW if r < left]
            msg = f"⚠ 按每天 {a.per_day} 个，最后一轮复习要到 {end}，晚于考试（{exam}）。"
            if reach:
                need = min(500, -(-len(words) // (left - reach[-1])))
                full = "五轮复习都能在考前做完" if reach[-1] == max(REVIEW) else f"考前能复习到学完后第 {reach[-1]} 天那一轮"
                msg += f"每天新词 {need} 个左右（--per-day {need}），{full}"
            else:
                msg += "离考试太近，来不及按艾宾浩斯复习，建议先背最常考的那部分词"
            print(msg)
    d = out_dir(f, a)
    base = stem(f)
    xlsx = hk.new_path(d / f"{base}_背单词计划.xlsx")
    write_plan_xlsx(xlsx, lists, plan, start)
    meta = hk.new_path(d / f"{base}_背单词计划.json")
    meta.write_text(json.dumps({"start": str(start), "per_day": a.per_day, "rest": a.rest, "lists": lists},
                               ensure_ascii=False, indent=1), encoding="utf-8")
    ics = hk.new_path(d / f"{base}_背单词日历.ics")
    write_ics(ics, plan, start, len(lists))
    no_mean = sum(1 for _, m in words if not m)
    print(f"{len(words)} 个单词，每天 {a.per_day} 个新词，拆成 {len(lists)} 个单元（List 1～{len(lists)}）")
    print(f"从 {start} 开始，{start + dt.timedelta(days=max(k for k, u, _ in plan if u is not None))} 学完新词，"
          f"{end} 最后一次复习；每个单元学完后第 {'、'.join(map(str, REVIEW))} 天复习")
    peak = max(len(r) for _, _, r in plan)
    print(f"最忙的一天：1 个新单元 + {peak} 个复习单元（约 {(peak + 1) * a.per_day} 个词）")
    if no_mean:
        print(f"⚠ 有 {no_mean} 个单词没有释义：卡片和默写纸的中文那面会空着。可以把释义补进单词表再做")
    print(f"写好了：\n  {xlsx}\n  {ics}（导入手机日历，每天早上提醒）\n  {meta}（today 命令用）")
    print(f"下一步：cards 做卡片、test --list 1 出默写纸；每天 today {meta.name} 看今天学什么")
    return 0


def write_plan_xlsx(p, lists, plan, start):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "每日计划"
    ws.append(["日期", "星期", "第几天", "新学", "复习", "今天大约几个词", "完成打勾"])
    wk = "一二三四五六日"
    for day, new, rev in plan:
        t = start + dt.timedelta(days=day)
        n = (len(lists[new]) if new is not None else 0) + sum(len(lists[r]) for r in rev)
        ws.append([t.strftime("%Y-%m-%d"), "周" + wk[t.weekday()], day + 1, f"List {new + 1}" if new is not None else "（只复习）",
                   "、".join(f"List {r + 1}" for r in rev), n, ""])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
    for col, w in zip("ABCDEFG", (12, 6, 7, 12, 40, 14, 10)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    w2 = wb.create_sheet("单词表")
    w2.append(["单元", "序号", "单词", "释义", "不熟（打勾）"])
    for i, ls in enumerate(lists):
        for j, (w, m) in enumerate(ls, 1):
            w2.append([f"List {i + 1}", j, w, m, ""])
    for c in w2[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
    for col, w in zip("ABCDE", (8, 6, 22, 50, 12)):
        w2.column_dimensions[col].width = w
    for r in w2.iter_rows(min_row=2):
        r[3].alignment = Alignment(wrap_text=True, vertical="top")
    w2.freeze_panes = "A2"
    wb.save(p)


def write_ics(p, plan, start, n):
    stamp = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    out = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//vocab//CN", "CALSCALE:GREGORIAN"]
    for day, new, rev in plan:
        t = start + dt.timedelta(days=day)
        what = ([f"新学 List {new + 1}"] if new is not None else []) + ([f"复习 {'、'.join(f'List {r + 1}' for r in rev)}"] if rev else [])
        out += ["BEGIN:VEVENT", f"UID:vocab-{t:%Y%m%d}-{day}-{n}@local", f"DTSTAMP:{stamp}",
                f"DTSTART:{t:%Y%m%d}T080000", f"DTEND:{t:%Y%m%d}T083000",
                "SUMMARY:背单词：" + "；".join(what), "BEGIN:VALARM", "TRIGGER:PT0M", "ACTION:DISPLAY",
                "DESCRIPTION:背单词", "END:VALARM", "END:VEVENT"]
    out.append("END:VCALENDAR")
    p.write_text("\r\n".join(out) + "\r\n", encoding="utf-8")


def cmd_today(a):
    f = hk.need_file(a.plan, ".json")
    try:
        m = json.loads(f.read_text(encoding="utf-8"))
        start, lists = date_of(m["start"]), m["lists"]
    except (ValueError, KeyError):
        raise hk.UserError("这不是 plan 做的计划文件（…_背单词计划.json）") from None
    day = (date_of(a.date) - start).days
    plan = {d: (u, r) for d, u, r in schedule(len(lists), m.get("rest", 0))}
    if day < 0:
        print(f"计划从 {start} 开始，还有 {-day} 天")
        return 0
    if day not in plan:
        last = max(plan)
        print(f"今天（第 {day + 1} 天）没有安排。" + ("整个计划已经完成了。" if day > last else "休息一下。"))
        return 0
    new, rev = plan[day]
    print(f"{date_of(a.date)}，计划第 {day + 1} 天：")
    if new is not None:
        print(f"新学 List {new + 1}（{len(lists[new])} 个）：" + "、".join(w for w, _ in lists[new][:60]))
    for r in rev:
        print(f"复习 List {r + 1}（{len(lists[r])} 个）：" + "、".join(w for w, _ in lists[r][:60]))
    units = ([new + 1] if new is not None else []) + [r + 1 for r in rev]
    print(f"出默写纸：test {f.name} --list {','.join(map(str, units))}")
    return 0


# ---------------------------------------------------------------- Word：卡片、默写纸

def doc_base(title):
    from docx import Document
    from docx.enum.section import WD_ORIENT  # noqa: F401
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(1.5)
    s.top_margin = s.bottom_margin = Cm(1.5)
    st = d.styles["Normal"]
    st.font.name = "Arial"
    st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    if title:
        h = d.add_paragraph()
        r = h.add_run(title)
        r.bold = True
        r.font.size = Pt(15)
    return d


def cell_text(c, text, size, bold=False, center=True):
    from docx.enum.table import WD_ALIGN_VERTICAL
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)


def borders(t, dash=True):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tbl = t._tbl
    pr = tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "dashed" if dash else "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "999999")
        b.append(e)
    pr.append(b)


def row_height(row, cm):
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    from docx.shared import Cm
    row.height = Cm(cm)
    row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY


def pick_lists(words, spec, per):
    if not spec:
        return words, "全部"
    lists = [words[i:i + per] for i in range(0, len(words), per)]
    idx = []
    for part in re.split(r"[,，\s]+", str(spec).strip()):
        m = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
        if not m:
            raise hk.UserError("--list 写成 1、1-3、1,4,6")
        idx += range(int(m[1]), int(m[2] or m[1]) + 1)
    idx = [i for i in dict.fromkeys(idx) if 1 <= i <= len(lists)]
    if not idx:
        raise hk.UserError(f"按每单元 {per} 个只有 {len(lists)} 个单元")
    return [w for i in idx for w in lists[i - 1]], "List " + ",".join(map(str, idx))


def source(a):
    """单词表文件或 plan 的 json 都行；json 里自带每单元多少个"""
    p = Path(a.words).expanduser()
    if p.suffix.lower() == ".json":
        f = hk.need_file(p, ".json")
        m = json.loads(f.read_text(encoding="utf-8"))
        words = [tuple(x) for ls in m["lists"] for x in ls]
        return f, words, m["per_day"]
    f, words = load(p)
    return f, words, a.per


def cmd_cards(a):
    f, words, per = source(a)
    words, which = pick_lists(words, a.list, per)
    cols, rows = 3, 6
    n = cols * rows
    d = doc_base("")
    from docx.enum.text import WD_BREAK  # noqa: F401
    pages = [words[i:i + n] for i in range(0, len(words), n)]
    for pi, page in enumerate(pages):
        for side in (0, 1):
            t = d.add_table(rows=rows, cols=cols)
            borders(t)
            for r in range(rows):
                row_height(t.rows[r], 4.3)
                for c in range(cols):
                    # 背面左右反过来：长边翻转双面打印时正反对得上
                    k = r * cols + (c if side == 0 else cols - 1 - c)
                    if k >= len(page):
                        continue
                    w, m = page[k]
                    if side == 0:
                        cell_text(t.cell(r, c), w, 20 if len(w) <= 14 else 14, bold=True)
                    else:
                        cell_text(t.cell(r, c), m or "（没有释义）", 13 if len(m) <= 24 else 11 if len(m) <= 48 else 9)
            if not (pi == len(pages) - 1 and side == 1):
                d.add_page_break()
    out = hk.new_path(out_dir(f, a) / f"{stem(f)}_单词卡片_{safe(which)}.docx")
    d.save(out)
    print(f"写好了：{out}")
    print(f"{len(words)} 个词，{len(pages)} 张 A4（每张 {n} 个，正面单词、背面释义）。")
    print("打印：选「双面打印、长边翻转」，正反面就对上了；打印机不能双面的，先印单数页、纸翻过来再印双数页。沿虚线剪开。")
    return 0


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s,]+', "_", s)[:20]


def cmd_test(a):
    f, words, per = source(a)
    words, which = pick_lists(words, a.list, per)
    rnd = random.Random(a.seed)
    if not a.keep_order:
        words = words[:]
        rnd.shuffle(words)
    if a.n:
        words = words[:a.n]
    no_mean = [w for w, m in words if not m]
    if a.mode != "en2zh" and no_mean:
        if len(no_mean) == len(words):
            raise hk.UserError("单词表里都没有释义，出不了看中文写英文的题。用 --mode en2zh")
        words = [x for x in words if x[1]]
        print(f"⚠ {len(no_mean)} 个词没有释义（如 {no_mean[0]}），这次不出")
    items = []
    for w, m in words:
        mode = a.mode if a.mode != "mix" else rnd.choice(("en2zh", "zh2en"))
        items.append((mode, w, m))
    title = f"单词默写　{which}　共 {len(items)} 个"
    d = doc_base(title)
    p = d.add_paragraph("姓名：____________　日期：____________　得分：______ / " + str(len(items)))
    hint = {"en2zh": "看英文写中文意思", "zh2en": "看中文写英文单词", "mix": "看英文写中文，看中文写英文"}[a.mode]
    d.add_paragraph(hint)
    half = -(-len(items) // 2)
    t = d.add_table(rows=half, cols=4)
    borders(t, dash=False)
    for i, (mode, w, m) in enumerate(items):
        r, c = i % half, (i // half) * 2
        row_height(t.rows[r], 0.9)
        q = w if mode == "en2zh" else short(m)
        cell_text(t.cell(r, c), f"{i + 1}. {q}", 10.5, center=False)
    for row in t.rows:
        for k, cm in enumerate((5.0, 4.0, 5.0, 4.0)):
            from docx.shared import Cm
            row.cells[k].width = Cm(cm)
    d.add_page_break()
    d.add_paragraph().add_run("答案").bold = True
    t = d.add_table(rows=len(items), cols=3)
    borders(t, dash=False)
    for i, (mode, w, m) in enumerate(items):
        cell_text(t.cell(i, 0), str(i + 1), 9)
        cell_text(t.cell(i, 1), w, 10.5, center=False)
        cell_text(t.cell(i, 2), m, 9.5, center=False)
    out = hk.new_path(out_dir(f, a) / f"{stem(f)}_默写_{safe(which)}.docx")
    d.save(out)
    print(f"写好了：{out}（{len(items)} 题，{hint}；最后一页是答案）")
    print("错的词记下来，下次 test 时单独多默几遍；--seed 换个数字换一套顺序。")
    return 0


def short(m):
    """释义太长的只留前两个意思，题目放得下"""
    parts = re.split(r"[；;]", m)
    s = "；".join(parts[:2])
    return s[:28] + ("…" if len(s) > 28 else "")


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import docx  # noqa: F401
    import openpyxl  # noqa: F401
    print("Word、Excel 组件：有")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="vocab.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("plan", help="排背单词计划（Excel + 手机日历）")
    c.add_argument("words"); c.add_argument("--per-day", type=int, default=30); c.add_argument("--start")
    c.add_argument("--exam"); c.add_argument("--rest", type=int, default=0); c.add_argument("--shuffle", action="store_true")
    c.add_argument("--seed", type=int, default=1); c.add_argument("--out")
    c = s.add_parser("today", help="今天学什么、复习什么")
    c.add_argument("plan"); c.add_argument("--date")
    c = s.add_parser("cards", help="双面打印的单词卡片（Word）")
    c.add_argument("words"); c.add_argument("--list"); c.add_argument("--per", type=int, default=30); c.add_argument("--out")
    c = s.add_parser("test", help="默写纸 + 答案（Word）")
    c.add_argument("words"); c.add_argument("--list"); c.add_argument("--per", type=int, default=30)
    c.add_argument("--mode", default="en2zh", choices=("en2zh", "zh2en", "mix")); c.add_argument("--n", type=int)
    c.add_argument("--keep-order", action="store_true"); c.add_argument("--seed", type=int, default=1); c.add_argument("--out")
    return hk.run(p, {"plan": cmd_plan, "today": cmd_today, "cards": cmd_cards, "test": cmd_test}, argv)


if __name__ == "__main__":
    sys.exit(main())
