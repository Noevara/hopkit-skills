"""图片转表格：拍的、截的表格（成绩单、报价单、库存表、流水、手写登记表）识别成 Excel，可以另出 Word 表格（要 Key）；
电子版 PDF 里的表格直接抽成 Excel（本机免费）；改好的 Excel 再核对合计、可疑数字（本机免费）。

核对：表里有「合计/总计/小计」行或列的，逐列重新加一遍，对不上标橙色；看不清的格标黄；
数字里混了字母 O、l，全角数字这类标出来。
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import json
import re
import sys
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
from pathlib import Path

import hk_paid as pay
import hk_route as hk

OUT = "图片转表格"
MODEL = "qwen3.8-omni-flash"
UNIT = 0.01                   # ¥/张，按 2026-12 Hopkit 标价估（实测一张约 ¥0.005，格子多的会多些）
PROMPT_V = "t1"
IMG = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff")
TOTAL = re.compile(r"^\s*(合\s*计|总\s*计|小\s*计|共\s*计|总\s*额|总\s*数|合\s*计\s*金\s*额|total|subtotal|sum)\s*[:：]?\s*$", re.I)
NUM = re.compile(r"^[-+−]?[¥$￥€]?\s*(\d{1,3}(,\d{3})+|\d+)(\.\d+)?\s*(%|元|万元|万|个|件|人|次|kg|g|t|m|km|h)?$", re.I)
ODD = re.compile(r"^(?=.*\d)[\d,.\s%¥$]*[OoIlSB][\d,.\s%¥$]*$")
TOTAL_COL = re.compile(r"^\s*(总\s*分|总\s*成\s*绩|总\s*数|合\s*计.*|.*合\s*计|总\s*计|小\s*计)\s*$")
FULL = re.compile(r"[０-９，．％]")
YELLOW, ORANGE, RED = "FFF2A8", "FFC98A", "FFB3B3"

PROMPT = """把图片里的表格原样抄成 JSON，只输出 JSON，格式：
{"tables": [{"title": "表名，没有就空", "header": 表头占几行, "rows": [["第1行第1格", "第1行第2格"], ["第2行第1格", "第2行第2格"]], "unsure": [[行, 列]], "notes": "表格下面的备注、单位、制表人，没有就空"}]}
规则：
1. 一行一个数组，同一张表每一行的格数一样多。合并单元格：内容写在左上那一格，被合并的其余格写 ""，不要漏格、不要错位。
2. 原样抄：数字、小数点、负号、千分位逗号、百分号、单位、日期写法、编号前面的 0 都照图，不要计算、不要补全、不要翻译、不要改写，空格就写 ""。
3. 看不清、拿不准的字写成最可能的样子，同时把这一格的 [行, 列]（从 0 数，表头也算行）放进 unsure。
4. 手写的也抄。打勾写 √，打叉写 ×。
5. 图里有几张表就给几张；没有表格线、只是对齐的文字（流水、清单）也按列分开抄成表。"""


# ---------------------------------------------------------------- 通用

def need(mod: str, what: str):
    try:
        return __import__(mod)
    except ImportError:
        raise hk.UserError(f"缺少 {mod}（{what}要用），先运行 doctor") from None


def out_root(a) -> Path:
    return Path(getattr(a, "out", None) or OUT).expanduser()


def open_image(p: Path):
    need("PIL", "读图片")
    from PIL import Image, ImageOps
    try:
        return ImageOps.exif_transpose(Image.open(p)).convert("RGB")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{p.name} 打不开：{e}（苹果的 HEIC 先另存成 JPG）") from None


def pdf_pages(p: Path, pages: str = "", dpi: int = 200):
    """扫描版 PDF 一页一张图"""
    need("pypdfium2", "读 PDF")
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(p))
    want = page_list(pages, len(doc))
    out = []
    for i in want:
        out.append((i + 1, doc[i].render(scale=dpi / 72).to_pil().convert("RGB")))
    return out


def page_list(spec: str, n: int) -> list[int]:
    if not spec:
        return list(range(n))
    out = []
    for part in spec.replace("，", ",").split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            out += range(int(a) - 1, min(n, int(b)))
        else:
            out.append(int(part) - 1)
    out = [i for i in out if 0 <= i < n]
    if not out:
        raise hk.UserError(f"--pages 写的页不在 1～{n} 里")
    return out


def chunks(im) -> list[tuple[int, int]]:
    """长截图按最空的行切成几段（每段高不超过宽的 1.6 倍）"""
    w, h = im.size
    if h <= w * 2.2:
        return [(0, h)]
    small = im.convert("L").resize((min(200, w), max(1, h * min(200, w) // w)))
    sw, sh = small.size
    px = small.load()
    scale = h / sh

    def busy(y):
        row = [px[x, y] for x in range(sw)]
        m = sum(row) / sw
        return sum((v - m) ** 2 for v in row) / sw
    out, top, step = [], 0, int(w * 1.6)
    while h - top > w * 2.0:
        target = top + step
        lo, hi = int((target - w * 0.3) / scale), int(target / scale)
        best = min(range(max(1, lo), min(sh - 1, hi)), key=busy)
        cut = int(best * scale)
        out.append((top, cut))
        top = cut
    out.append((top, h))
    return out


def jpeg(im) -> bytes:
    im = im.copy()
    im.thumbnail((2000, 2000))
    buf = BytesIO()
    im.save(buf, "JPEG", quality=90)
    return buf.getvalue()


# ---------------------------------------------------------------- 表格整理和核对

def clean_table(t: dict, drop_empty: bool = True) -> dict:
    rows = [[("" if c is None else str(c)).strip() for c in (r if isinstance(r, list) else [r])] for r in t.get("rows") or []]
    rows = [r for r in rows if any(r)]
    w = max((len(r) for r in rows), default=0)
    rows = [r + [""] * (w - len(r)) for r in rows]
    # 整列都空的去掉
    keep = [j for j in range(w) if not drop_empty or any(r[j] for r in rows)]
    rows = [[r[j] for j in keep] for r in rows]
    pos = {j: k for k, j in enumerate(keep)}
    unsure = []
    for u in t.get("unsure") or []:
        try:
            i, j = int(u[0]), int(u[1])
        except (TypeError, ValueError, IndexError):
            continue
        if j in pos and 0 <= i < len(rows):
            unsure.append((i, pos[j]))
    try:
        header = max(0, min(int(t.get("header", 1)), 3, len(rows)))
    except (TypeError, ValueError):
        header = 1
    return {"title": str(t.get("title") or "").strip(), "header": header, "rows": rows, "unsure": unsure,
            "notes": str(t.get("notes") or "").strip()}


def num_of(s: str):
    """格子里的数；不是数返回 None。编号（前面有 0）、电话、身份证不算数"""
    t = s.replace("，", ",").replace("−", "-").strip()
    if not t or not NUM.match(t):
        return None
    core = re.sub(r"[^\d.\-]", "", t)
    digits = core.replace("-", "").replace(".", "")
    if (len(digits) > 1 and digits.startswith("0") and not core.lstrip("-").startswith("0.")) or len(digits) > 14 \
            or (re.fullmatch(r"\d{11,}", t)):              # 手机号、身份证号、卡号：不当数
        return None
    try:
        v = float(core)
    except ValueError:
        return None
    return v / 100 if t.endswith("%") else v


def check_table(t: dict) -> list[tuple[int, int, str, str]]:
    """返回 [(行, 列, 颜色, 说明)]"""
    rows, h = t["rows"], t["header"]
    issues = [(i, j, YELLOW, "看不清，请对照原图") for i, j in t["unsure"]]
    for i, r in enumerate(rows):
        for j, c in enumerate(r):
            if ODD.match(c):
                issues.append((i, j, RED, f"「{c}」里像是把数字认成了字母"))
            elif FULL.search(c):
                issues.append((i, j, YELLOW, f"「{c}」有全角数字或符号"))
    if not rows:
        return issues
    w = len(rows[0])
    # 合计行：上面到表头（或上一个合计行）之间逐列加
    start = h
    for i in range(h, len(rows)):
        label = next((c for c in rows[i] if c), "")
        if not TOTAL.match(label):
            continue
        for j in range(w):
            v = num_of(rows[i][j])
            if v is None:
                continue
            vals = [num_of(rows[k][j]) for k in range(start, i)]
            vals = [x for x in vals if x is not None]
            if len(vals) < 2:
                continue
            s = sum(vals)
            if abs(s - v) > max(0.011, abs(v) * 1e-6):
                issues.append((i, j, ORANGE, f"{label}写的是 {rows[i][j]}，上面 {len(vals)} 格加起来是 {fmt(s)}"))
        start = i + 1
    # 合计列：表头叫合计、总分的，左边的数逐行加。左边哪几列算进去先试一试，大半行对得上才查，免得把单价、编号也加进去
    if h:
        heads = [" ".join(rows[k][j] for k in range(h)).strip() for j in range(w)]
        body = range(h, len(rows))
        numeric = [j for j in range(w) if sum(num_of(rows[i][j]) is not None for i in body) > len(body) / 2]
        for j, name in enumerate(heads):
            last = re.sub(r"[（(].*?[)）]", "", name.split()[-1] if name.split() else "")
            if not (TOTAL.match(last) or TOTAL_COL.match(last)):
                continue
            left = [k for k in numeric if k < j]
            best, best_ok = None, 0
            for cols in (left, left[1:], left[-2:], left[-3:]):
                if len(cols) < 2:
                    continue
                ok = 0
                for i in body:
                    v, vals = num_of(rows[i][j]), [num_of(rows[i][k]) for k in cols]
                    if v is not None and None not in vals and abs(sum(vals) - v) <= max(0.011, abs(v) * 1e-6):
                        ok += 1
                if ok > best_ok:
                    best, best_ok = cols, ok
            if not best or best_ok < (len(body) + 1) // 2:
                continue
            for i in body:
                v = num_of(rows[i][j])
                vals = [num_of(rows[i][k]) for k in best]
                if v is None or None in vals:
                    continue
                s = sum(vals)
                if abs(s - v) > max(0.011, abs(v) * 1e-6):
                    issues.append((i, j, ORANGE, f"这一行{'、'.join(heads[k] for k in best)}加起来是 {fmt(s)}，{name}写的是 {rows[i][j]}"))
    return issues


def fmt(x: float) -> str:
    return f"{x:,.2f}".rstrip("0").rstrip(".") if x != int(x) else f"{int(x):,}"


def cell_value(s: str, as_text: bool):
    if as_text:
        return s, None
    v = num_of(s)
    if v is None:
        return s, None
    if s.strip().endswith("%"):
        return v, "0.00%" if "." in s else "0%"
    if re.search(r"[^\d.,\-+\s]", s):         # 带单位、货币符号的保留原样
        return s, None
    dec = len(s.split(".")[1]) if "." in s else 0
    return (int(v) if dec == 0 and v == int(v) else v), ("#,##0" if "," in s else "0") + ("." + "0" * dec if dec else "")


def sheet_name(base: str, used: set) -> str:
    base = re.sub(r"[\[\]:*?/\\]", "_", base)[:28] or "表"
    name, i = base, 2
    while name in used:
        name = f"{base[:26]}_{i}"
        i += 1
    used.add(name)
    return name


def write_xlsx(tables: list[dict], path: Path, as_text: bool) -> tuple[Path, list[str]]:
    need("openpyxl", "出 Excel")
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin", color="999999")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    used: set = set()
    report = []
    for t in tables:
        ws = wb.create_sheet(sheet_name(t["name"], used))
        r0 = 1
        if t["title"]:
            ws.cell(1, 1, t["title"]).font = Font(bold=True, size=13)
            r0 = 3
        issues = check_table(t)
        marks = {(i, j): (c, why) for i, j, c, why in issues}
        for i, row in enumerate(t["rows"]):
            for j, s in enumerate(row):
                v, nf = cell_value(s, as_text or i < t["header"])
                c = ws.cell(r0 + i, j + 1, v)
                c.border = box
                c.alignment = Alignment(wrap_text=True, vertical="center")
                if nf:
                    c.number_format = nf
                elif isinstance(v, str):
                    c.number_format = "@"
                if i < t["header"]:
                    c.font = Font(bold=True)
                    c.fill = PatternFill("solid", fgColor="E8EEF7")
                if (i, j) in marks:
                    col, why = marks[(i, j)]
                    c.fill = PatternFill("solid", fgColor=col)
                    c.comment = Comment(why, "核对")
        end = r0 + len(t["rows"])
        if t["notes"]:
            ws.cell(end + 1, 1, t["notes"]).font = Font(italic=True, color="666666")
        for j in range(len(t["rows"][0]) if t["rows"] else 0):
            w = max((sum(2 if ord(ch) > 127 else 1 for ch in r[j]) for r in t["rows"]), default=4)
            ws.column_dimensions[get_column_letter(j + 1)].width = min(40, max(6, w + 2))
        if t["header"]:
            ws.freeze_panes = ws.cell(r0 + t["header"], 1)
        for i, j, col, why in sorted(issues):
            report.append((ws.title, f"{get_column_letter(j + 1)}{r0 + i}", "看不清" if col == YELLOW and "看不清" in why
                           else "合计对不上" if col == ORANGE else "可疑", why))
    if report:
        ws = wb.create_sheet("核对", 0)
        ws.append(["表", "格子", "问题", "说明"])
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in report:
            ws.append(list(r))
        for col, w in zip("ABCD", (16, 8, 10, 70)):
            ws.column_dimensions[col].width = w
    path = hk.new_path(path)
    wb.save(path)
    return path, [f"{a}!{b} {c}：{d}" for a, b, c, d in report]


def write_docx(tables: list[dict], path: Path) -> Path:
    need("docx", "出 Word")
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "宋体"
    st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    if max((len(t["rows"][0]) for t in tables if t["rows"]), default=0) > 7:
        s = doc.sections[0]
        s.orientation, s.page_width, s.page_height = WD_ORIENT.LANDSCAPE, s.page_height, s.page_width
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(1.8)
    for k, t in enumerate(tables):
        if not t["rows"]:
            continue
        if k:
            doc.add_paragraph()
        if t["title"]:
            p = doc.add_paragraph()
            p.add_run(t["title"]).bold = True
        tb = doc.add_table(rows=len(t["rows"]), cols=len(t["rows"][0]))
        tb.style = "Table Grid"
        for i, row in enumerate(t["rows"]):
            for j, s in enumerate(row):
                cell = tb.cell(i, j)
                cell.text = s
                if i < t["header"]:
                    for r in cell.paragraphs[0].runs:
                        r.bold = True
        if t["notes"]:
            doc.add_paragraph(t["notes"])
    path = hk.new_path(path)
    doc.save(path)
    return path


def merge_same(tables: list[dict]) -> list[dict]:
    """表头一样的几张表（多页扫描）接成一张，加「来源」列"""
    out: list[dict] = []
    for t in tables:
        if not t["rows"]:
            continue
        head = t["rows"][:t["header"]]
        hit = next((o for o in out if t["header"] and o["header"] == t["header"]
                    and [r[:-1] for r in o["rows"][:o["header"]]] == head), None)
        if hit is None and out and t["header"] == 0 and len(t["rows"][0]) == len(out[-1]["rows"][0]) - 1:
            hit = out[-1]                       # 后面几页没表头、列数一样：接到上一张
            head = []
        if hit is None:
            t = dict(t, rows=[r + (["来源"] if i == 0 else [""] if i < t["header"] else [t["name"]])
                              for i, r in enumerate(t["rows"])], parts=1)
            out.append(t)
            continue
        hit["parts"] += 1
        n0 = len(hit["rows"])
        body = t["rows"][len(head):]
        hit["rows"] += [r + [t["name"]] for r in body]
        hit["unsure"] += [(i - len(head) + n0, j) for i, j in t["unsure"] if i >= len(head)]
        hit["notes"] = "；".join(x for x in (hit["notes"], t["notes"]) if x)
    for o in out:
        if o.pop("parts") > 1:
            o["name"] += "起"
    return out


def finish_tables(tables: list[dict], root: Path, stem: str, a) -> int:
    tables = [t for t in tables if t["rows"]]
    if not tables:
        raise hk.UserError("没找到表格")
    if a.merge:
        tables = merge_same(tables)
    x, report = write_xlsx(tables, root / f"{stem}.xlsx", a.text)
    print(f"\nExcel：{x}（{len(tables)} 张表，" + "、".join(f"{t['name']} {len(t['rows'])} 行×{len(t['rows'][0])} 列" for t in tables[:6])
          + ("……" if len(tables) > 6 else "") + "）")
    if a.word:
        print(f"Word：{write_docx(tables, root / f'{stem}.docx')}")
    if report:
        print(f"要核对的 {len(report)} 处（Excel 第一张「核对」表里也有，格子标了颜色、带批注）：")
        for r in report[:20]:
            print(f"  {r}")
        if len(report) > 20:
            print(f"  …… 一共 {len(report)} 处")
    else:
        print("没发现看不清的格、对不上的合计。")
    return 0


# ---------------------------------------------------------------- 要 Key：识别图片表格

def cache_file(root: Path, data: bytes, part: str) -> Path:
    h = hashlib.sha1(data + f"|{part}|{MODEL}|{PROMPT_V}".encode()).hexdigest()[:16]
    return root / ".识别缓存" / f"{h}.json"


def cmd_scan(a):
    root = out_root(a)
    plan = []          # (名字, [(bytes, 提示补充, 缓存)])
    for x in a.files:
        p = Path(x).expanduser()
        files = sorted(f for f in p.iterdir() if f.suffix.lower() in IMG + (".pdf",)) if p.is_dir() else [hk.need_file(x, *IMG, ".pdf")]
        for f in files:
            if f.suffix.lower() == ".pdf":
                for no, im in pdf_pages(f, a.pages):
                    plan.append((f"{f.stem}_第{no}页", [jpeg(im)]))
            else:
                im = open_image(f)
                ps = chunks(im)
                plan.append((f.stem, [jpeg(im.crop((0, t, im.width, b))) for t, b in ps]))
    if not plan:
        raise hk.UserError("没有图片或 PDF")
    def first_of(name):
        """长截图第一段识别出的第一张表的表头，给后面几段做提示"""
        cf = cache_file(root, plan_parts[name][0], seg_note(plan_parts[name], 0, None))
        if not cf.exists():
            return None
        try:
            t = clean_table(((json.loads(cf.read_text(encoding="utf-8")).get("tables") or [{}])[0]), drop_empty=False)
        except (ValueError, AttributeError, IndexError):
            return None
        return t["rows"][:max(1, t["header"])][-1] if t["rows"] else None

    def seg_note(parts, k, head):
        if len(parts) == 1:
            return ""
        if k == 0:
            return f"\n这是一张长截图切开的第 1/{len(parts)} 段，表头在这一段。"
        cols = f"表头是：{' | '.join(head)}（{len(head)} 列）。每行都按这 {len(head)} 列抄，这一列空着也写 \"\"。" if head else ""
        return f"\n这是一张长截图切开的第 {k + 1}/{len(parts)} 段，表头在前面的段里，这一段只抄表身，header 写 0。{cols}"

    plan_parts = {name: parts for name, parts in plan}

    def jobs_of(stage):
        out = []
        for name, parts in plan:
            for k, data in enumerate(parts):
                if (k == 0) != (stage == 0):
                    continue
                extra = seg_note(parts, k, first_of(name) if k else None)
                out.append((name, k, data, extra, cache_file(root, data, extra)))
        return out

    jobs0 = jobs_of(0)
    n_todo = sum(not j[4].exists() for j in jobs0) + sum(not j[4].exists() for j in jobs_of(1))
    n_all = sum(len(parts) for _, parts in plan)
    n_long = sum(1 for _, parts in plan if len(parts) > 1)
    if not n_todo:
        print("这些都识别过（有缓存），不用再调接口，不扣费。")
    elif not pay.quote(f"识别 {len(plan)} 张图（页）里的表格，出 Excel" + (f"（{n_long} 张长截图切成几段，共 {n_all} 段）" if n_long else ""),
                       n_todo * UNIT, f"{n_todo} 张图片（压缩到长边 2000 像素）", a.yes,
                       note=f"按用量计费，按每张约 ¥{UNIT:.2f} 估，格子特别多的表会多一点；同一张图再做不再收钱"):
        return 0
    key = before = None
    cache_of = {}
    if n_todo:
        key, before = pay.begin(n_todo * UNIT)
        done = [0]

        def one(job):
            _, _, data, extra, cf = job
            if cf.exists():
                return
            part = {"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + base64.b64encode(data).decode()}}
            txt, fin = pay.chat(MODEL, [{"type": "text", "text": PROMPT + extra}, part], key, max_tokens=8000, temperature=0)
            try:
                raw = pay.json_from(txt)
            except ValueError:
                raise hk.UserError("模型这次没按格式回（表太大可以把图裁成两半），重跑同一条命令再试，已识别好的不再收钱") from None
            if fin == "length":
                print("  ⚠ 有一张表太长，后面可能没抄完：把图裁成上下两半再识别", flush=True)
            cf.parent.mkdir(parents=True, exist_ok=True)
            cf.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")
            done[0] += 1
            print(f"  识别好 {done[0]}/{n_todo}", flush=True)
        try:
            with ThreadPoolExecutor(3) as ex:
                list(ex.map(one, jobs0))
                list(ex.map(one, jobs_of(1)))
        except hk.UserError as e:
            raise hk.UserError(f"{e}。已经识别好的存着了，重跑同一条命令只补没做的") from None
    for j in jobs0 + jobs_of(1):
        cache_of[(j[0], j[1])] = j[4]
    tables = []
    for name, parts in plan:
        got: list[dict] = []
        for k in range(len(parts)):
            raw = json.loads(cache_of[(name, k)].read_text(encoding="utf-8"))
            ts = [clean_table(t, drop_empty=len(parts) == 1) for t in (raw.get("tables") if isinstance(raw, dict) else raw) or []
                  if isinstance(t, dict)]
            for t in ts:
                if k and got and t["rows"] and len(t["rows"][0]) == len(got[-1]["rows"][0]):
                    skip = t["header"] if t["rows"][:t["header"]] == got[-1]["rows"][:got[-1]["header"]] else 0
                    n0 = len(got[-1]["rows"]) - skip
                    got[-1]["rows"] += t["rows"][skip:]
                    got[-1]["unsure"] += [(i + n0, j) for i, j in t["unsure"] if i >= skip]
                else:
                    got.append(t)
        if len(parts) > 1:
            got = [clean_table(t) for t in got]       # 接好了再去掉整列空的
        for i, t in enumerate(got):
            t["name"] = name if len(got) == 1 else f"{name}_{i + 1}"
        tables += got
        print(f"{name}：{len(got)} 张表")
    stem = plan[0][0] if len(plan) == 1 else f"{plan[0][0]}等{len(plan)}张"
    finish_tables(tables, root, stem, a)
    print("识别会有认错的字，尤其是手写、反光、斜拍的；金额、数量这类要用的数，请对照原图再看一遍。")
    if key:
        pay.finish(key, before)
    return 0


# ---------------------------------------------------------------- 本机：电子版 PDF、核对

def cmd_pdf(a):
    need("pdfplumber", "读 PDF")
    import pdfplumber
    f = hk.need_file(a.pdf, ".pdf")
    tables, empty = [], []
    with pdfplumber.open(str(f)) as pdf:
        for i in page_list(a.pages, len(pdf.pages)):
            page = pdf.pages[i]
            words = page.extract_words()
            if not words:
                empty.append(i + 1)
                continue
            found = page.extract_tables() or []
            if not found and a.loose:
                found = page.extract_tables({"vertical_strategy": "text", "horizontal_strategy": "text"}) or []
            for k, rows in enumerate(found):
                t = clean_table({"rows": [[(c or "").replace("\n", " ") for c in r] for r in rows], "header": 1})
                if len(t["rows"]) >= 2 and len(t["rows"][0]) >= 2:
                    t["name"] = f"第{i + 1}页" + (f"_{k + 1}" if len(found) > 1 else "")
                    tables.append(t)
    if empty:
        print(f"第 {'、'.join(map(str, empty[:20]))} 页没有文字层（是扫描或拍照的），要用 scan 识别（要 Key）：scan {f.name} --pages {','.join(map(str, empty[:20]))}")
    if not tables:
        if empty:
            return 1
        raise hk.UserError("没找到画了格子线的表；没有格子线、只是对齐的表，加 --loose 再试")
    print(f"从 {f.name} 抽出 {len(tables)} 张表")
    return finish_tables(tables, out_root(a), f.stem, a)


def cmd_check(a):
    need("openpyxl", "读 Excel")
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    f = hk.need_file(a.xlsx, ".xlsx")
    wb = load_workbook(f, data_only=True)
    n = 0
    for ws in wb.worksheets:
        if ws.title == "核对":
            continue
        raw = [(r[0].row, ["" if c.value is None else (fmt(c.value) if isinstance(c.value, float) else str(c.value)) for c in r])
               for r in ws.iter_rows() if r]
        raw = [(no, r) for no, r in raw if any(x.strip() for x in r)]
        if not raw:
            continue
        hdr = next((i for i, (_, r) in enumerate(raw) if sum(1 for x in r if x) >= 2), 0)
        raw = raw[hdr:]
        w = max(len(r) for _, r in raw)
        t = {"title": "", "header": 1, "unsure": [], "notes": "", "rows": [r + [""] * (w - len(r)) for _, r in raw]}
        for i, j, col, why in sorted(check_table(t)):
            n += 1
            print(f"  {ws.title}!{get_column_letter(j + 1)}{raw[i][0]}：{why}")
    print(f"{f.name}：" + (f"{n} 处要看" if n else "合计都对得上，没发现可疑的数字"))
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for mod, why in (("PIL", "读图片"), ("openpyxl", "出 Excel"), ("docx", "出 Word"), ("pdfplumber", "电子版 PDF 抽表"),
                     ("pypdfium2", "扫描版 PDF 转图")):
        try:
            __import__(mod)
            print(f"  {mod}：有（{why}）")
        except ImportError:
            print(f"  {mod}：没有（{why}用不了）")
    print("Key：" + ("已配置" if pay.get_key() else "还没配（只有识别图片表格这一步要）"))
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ts.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def outs(c):
        c.add_argument("--merge", action="store_true", help="表头一样的几张表（多页）接成一张")
        c.add_argument("--word", action="store_true", help="另出 Word 表格")
        c.add_argument("--text", action="store_true", help="全部按文字存，不转成数字")
        c.add_argument("--pages", default="", help="PDF 只做这几页，如 1-3,5")
        c.add_argument("--out", help=f"放在哪个文件夹（默认「{OUT}」）")

    c = s.add_parser("scan", help="识别图片、扫描件里的表格（要 Key）")
    c.add_argument("files", nargs="+")
    c.add_argument("--yes", action="store_true")
    outs(c)
    c = s.add_parser("pdf", help="电子版 PDF 里的表格抽成 Excel（本机）")
    c.add_argument("pdf")
    c.add_argument("--loose", action="store_true", help="没有格子线的表也试着抽")
    outs(c)
    c = s.add_parser("check", help="核对 Excel 里的合计、可疑数字（本机）")
    c.add_argument("xlsx")
    return hk.run(p, {"scan": cmd_scan, "pdf": cmd_pdf, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
