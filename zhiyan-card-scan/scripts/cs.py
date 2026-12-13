"""名片识别：拍的名片（一张图一张或几张、正反面）识别成联系人 Excel 和通讯录文件 .vcf（要 Key）；
Excel 名单转 .vcf、手机导出的 .vcf 转 Excel、核对手机号位数和邮箱、去重合并（本机免费）。
"""
from __future__ import annotations

import argparse
import base64
import csv
import hashlib
import json
import quopri
import re
import sys
from concurrent.futures import ThreadPoolExecutor
from datetime import date
from io import BytesIO
from pathlib import Path

import hk_paid as pay
import hk_route as hk

OUT = "名片识别"
MODEL = "qwen3.8-omni-flash"
UNIT = 0.01                   # ¥/张，按 2026-12 Hopkit 标价估
PROMPT_V = "c2"
IMG = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff")
YELLOW, ORANGE = "FFF2A8", "FFC98A"

# 表格的列：(列名, 字段, 别名)
COLS = [
    ("姓名", "name", ["姓名", "名字", "联系人", "name", "full name"]),
    ("英文名", "name_en", ["英文名", "english name"]),
    ("公司", "company", ["公司", "单位", "公司名称", "单位名称", "工作单位", "company", "organization", "org"]),
    ("部门", "dept", ["部门", "department", "dept"]),
    ("职务", "title", ["职务", "职位", "职称", "头衔", "title", "job title", "position"]),
    ("手机", "mobile", ["手机", "手机号", "手机号码", "移动电话", "mobile", "cell", "电话1"]),
    ("电话", "tel", ["电话", "座机", "办公电话", "固定电话", "联系电话", "tel", "phone", "telephone", "电话2"]),
    ("传真", "fax", ["传真", "fax"]),
    ("邮箱", "email", ["邮箱", "电子邮箱", "邮件", "email", "e-mail", "mail"]),
    ("网址", "web", ["网址", "网站", "主页", "web", "website", "url"]),
    ("地址", "address", ["地址", "公司地址", "办公地址", "address"]),
    ("微信", "wechat", ["微信", "微信号", "wechat"]),
    ("QQ", "qq", ["qq", "qq号"]),
    ("备注", "note", ["备注", "其他", "note", "notes", "remark"]),
]
FIELDS = [c[1] for c in COLS]
MULTI = ("mobile", "tel", "fax", "email")
COMPOUND = ("欧阳", "司马", "诸葛", "上官", "东方", "皇甫", "尉迟", "公孙", "慕容", "长孙", "宇文", "司徒", "令狐",
            "夏侯", "轩辕", "端木", "南宫", "独孤", "西门", "百里", "呼延", "澹台", "申屠", "太史", "万俟", "闻人")
MAIL_TYPO = {"qq.con": "qq.com", "qq.cm": "qq.com", "qq.co": "qq.com", "163.con": "163.com", "163.cm": "163.com",
             "126.con": "126.com", "126.cm": "126.com", "gmial.com": "gmail.com", "gmai.com": "gmail.com",
             "gamil.com": "gmail.com", "gmail.con": "gmail.com", "hotmial.com": "hotmail.com", "hotmail.con": "hotmail.com",
             "outlook.con": "outlook.com", "sina.con": "sina.com", "foxmail.con": "foxmail.com", "yeah.con": "yeah.net",
             "139.con": "139.com", "sohu.con": "sohu.com", "aliyun.con": "aliyun.com"}

PROMPT = """图片里是名片（可能一张，也可能几张摆在一起；可能是正面或背面，可能中英文双语）。把每张名片上的信息原样抄成 JSON，只输出 JSON：
{"cards": [{"name": "中文姓名", "name_en": "英文名", "company": "公司全称", "dept": "部门", "title": "职务（几个用 / 隔开）",
"mobile": ["手机"], "tel": ["座机、400 电话，带区号和分机"], "fax": ["传真"], "email": ["邮箱"], "web": "网址",
"address": "地址（中文地址优先，没有中文就抄英文）", "wechat": "微信号", "qq": "QQ 号", "note": "其他有用的（业务范围、第二个地址等，简短）",
"side": "front 或 back", "unsure": ["看不清、拿不准的字段名"]}]}
规则：
1. 只抄名片上印的，没有的写 "" 或 []，不要编、不要补全、不要翻译。
2. 号码、邮箱照抄，哪怕看着像印错了也不要改；号码可以保留 +86、区号的横线和分机，不要改位数；看不清的数字也写上最可能的，并把字段名放进 unsure。
3. 一张名片中文面、英文面是同一个人的，算一张；图里只有背面（只有英文或只有公司介绍）也照抄成一张，side 写 back。
4. 二维码、logo、广告语不用抄。"""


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


def jpeg(im) -> bytes:
    im = im.copy()
    im.thumbnail((1800, 1800))
    buf = BytesIO()
    im.save(buf, "JPEG", quality=90)
    return buf.getvalue()


def as_list(v) -> list[str]:
    if v is None:
        return []
    if isinstance(v, (list, tuple)):
        items = [str(x) for x in v]
    else:
        items = re.split(r"\s*[；;/、,，\n]\s*|\s{2,}", str(v))
    out = []
    for x in items:
        x = x.strip().strip("：:").strip()
        if x and x not in out:
            out.append(x)
    return out


def blank() -> dict:
    return {f: ([] if f in MULTI else "") for f in FIELDS} | {"src": "", "unsure": []}


def norm_card(raw: dict, src: str) -> dict:
    c = blank()
    for f in FIELDS:
        v = raw.get(f)
        c[f] = as_list(v) if f in MULTI else ("" if v is None else str(v).strip())
    sort_phones(c)
    c["email"] = [e.replace(" ", "") for e in c["email"]]
    c["src"] = src
    c["unsure"] = [u for u in (raw.get("unsure") or []) if u in FIELDS]
    c["side"] = str(raw.get("side") or "")
    return c


def digits(p: str) -> str:
    d = re.sub(r"[^\d+]", "", re.split(r"转|ext|分机|x(?=\d)", p, flags=re.I)[0])
    d = re.sub(r"^(\+86|0086)", "", d)
    return d.lstrip("+")


def is_mobile(p: str) -> bool:
    return bool(re.fullmatch(r"1\d{10}", digits(p)))


def sort_phones(c: dict) -> None:
    """座机写进手机里、手机写进电话里的挪过来；手机位数错了的留在手机里，好提示"""
    landline = lambda p: digits(p).startswith(("0", "400", "800")) or 0 < len(digits(p)) <= 8  # noqa: E731
    mob = [p for p in c["mobile"] if not landline(p)] + [p for p in c["tel"] if is_mobile(p)]
    tel = [p for p in c["mobile"] if landline(p)] + [p for p in c["tel"] if not is_mobile(p)]
    c["mobile"], c["tel"] = list(dict.fromkeys(mob)), list(dict.fromkeys(tel))


def split_name(name: str) -> tuple[str, str]:
    name = name.strip()
    if not name:
        return "", ""
    if re.search(r"[一-鿿]", name) and " " not in name:
        if len(name) >= 3 and name[:2] in COMPOUND:
            return name[:2], name[2:]
        return name[:1], name[1:]
    parts = name.split()
    return (parts[-1], " ".join(parts[:-1])) if len(parts) > 1 else (name, "")


# ---------------------------------------------------------------- 核对、去重

def check_card(c: dict) -> list[tuple[str, str]]:
    """返回 [(字段, 说明)]"""
    out = []
    if not c["name"] and not c["name_en"]:
        out.append(("name", "没有姓名"))
    for p in c["mobile"]:
        d = digits(p)
        if re.match(r"\s*(\+|00)(?!86)", p):          # 外国号码不按 11 位查
            continue
        if len(d) != 11:
            out.append(("mobile", f"手机 {p} 是 {len(d)} 位，应该是 11 位"))
        elif not re.match(r"1[3-9]", d):
            out.append(("mobile", f"手机 {p} 开头不像手机号"))
    for p in c["tel"] + c["fax"]:
        d = digits(p)
        if re.match(r"\s*(\+|00)(?!86)", p):
            continue
        f = "fax" if p in c["fax"] else "tel"
        if d.startswith(("400", "800")):
            if len(d) != 10:
                out.append((f, f"{p} 是 {len(d)} 位，400/800 电话应该是 10 位"))
        elif d.startswith("0"):
            if not 10 <= len(d) <= 12:
                out.append((f, f"{p} 带区号 {len(d)} 位，一般是 10～12 位，看看是不是少抄、多抄了"))
        elif len(d) not in (7, 8) and not (len(d) > 8 and not d.startswith(("1", "0"))):
            out.append((f, f"{p} 位数不像电话（{len(d)} 位）"))
    for e in c["email"]:
        dom = e.rsplit("@", 1)[-1].lower()
        if not re.fullmatch(r"[\w.+\-]+@[\w\-]+(\.[\w\-]+)+", e, re.A):
            out.append(("email", f"邮箱 {e} 格式不对"))
        elif dom in MAIL_TYPO:
            out.append(("email", f"邮箱 {e} 可能是 {e.rsplit('@', 1)[0]}@{MAIL_TYPO[dom]}"))
        elif re.search(r"\.(con|cm|comm|cmo|ocm)$", dom):
            out.append(("email", f"邮箱 {e} 结尾可能写错了"))
    return out


def keys_of(c: dict) -> set:
    ks = {("m", digits(p)) for p in c["mobile"] if len(digits(p)) >= 7}
    ks |= {("e", e.lower()) for e in c["email"]}
    return ks


def merge_into(a: dict, b: dict, newer: bool = True) -> None:
    """b 并进 a：空的补上，号码、邮箱合在一起。公司、职务不一样的：newer（同一个人的新名片）以后面的为准，旧的写进备注；
    不是 newer（同一张名片的反面）保留正面的，反面的写进备注"""
    for f in FIELDS:
        if f in MULTI:
            for x in b[f]:
                if all(digits(x) != digits(y) if f != "email" else x.lower() != y.lower() for y in a[f]):
                    a[f].append(x)
        elif b[f] and not a[f]:
            a[f] = b[f]
        elif b[f] and a[f] != b[f]:
            if f in ("company", "title", "dept", "address") and newer:
                old = a[f]
                a[f] = b[f]
                a["note"] = "；".join(x for x in (a["note"], f"以前：{old}") if x)
            elif f in ("company", "title", "dept", "address", "web", "name_en"):
                label = dict((c[1], c[0]) for c in COLS)[f]
                a["note"] = "；".join(x for x in (a["note"], f"{label}（另一面）：{b[f]}") if x)
            elif f == "note":
                a["note"] = "；".join(x for x in (a["note"], b["note"]) if x)
    a["src"] = "、".join(x for x in dict.fromkeys((a["src"] + "、" + b["src"]).split("、")) if x)
    a["unsure"] = list(dict.fromkeys(a["unsure"] + b["unsure"]))


def dedupe(cards: list[dict]) -> tuple[list[dict], list[str]]:
    """同名、同手机号或同邮箱的算一个人；名字不一样但号码一样的不合，只提示"""
    out: list[dict] = []
    notes = []
    for c in cards:
        hit = None
        for o in out:
            same_key = keys_of(c) & keys_of(o)
            same_name = (c["name"] or c["name_en"]) and (c["name"], c["name_en"]) == (o["name"], o["name_en"])
            if same_key and same_name or (same_name and not keys_of(c)) or (same_key and not (c["name"] or c["name_en"])):
                hit = o
                break
            if same_key and not same_name:
                notes.append(f"{o['name'] or o['name_en']} 和 {c['name'] or c['name_en']} 号码或邮箱一样，没合并，请看是不是同一个人")
        if hit:
            merge_into(hit, c)
            notes.append(f"{hit['name'] or hit['name_en']} 有几条（{hit['src']}），合成一条")
        else:
            out.append(c)
    return out, notes


# ---------------------------------------------------------------- 输出

def esc(s: str) -> str:
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def vcard(c: dict) -> str:
    name = c["name"] or c["name_en"] or (c["company"] and f"{c['company']}联系人") or "未命名"
    fam, given = split_name(c["name"] or c["name_en"])
    out = ["BEGIN:VCARD", "VERSION:3.0", f"N:{esc(fam)};{esc(given)};;;", f"FN:{esc(name)}"]
    if c["name"] and c["name_en"]:
        out.append("NICKNAME:" + esc(c["name_en"]))
    if c["company"]:
        out.append("ORG:" + esc(c["company"]) + (";" + esc(c["dept"]) if c["dept"] else ""))
    if c["title"]:
        out.append("TITLE:" + esc(c["title"]))
    def num(p):        # 分机写成逗号（拨号时停一下再拨分机）
        return re.sub(r"\s*(转|分机|ext\.?|x(?=\d))\s*", ",", p, flags=re.I).replace(" ", "")
    for p in c["mobile"]:
        out.append("TEL;TYPE=CELL:" + num(p))
    for p in c["tel"]:
        out.append("TEL;TYPE=WORK,VOICE:" + num(p))
    for p in c["fax"]:
        out.append("TEL;TYPE=WORK,FAX:" + num(p))
    for e in c["email"]:
        out.append("EMAIL;TYPE=INTERNET,WORK:" + e)
    if c["web"]:
        out.append("URL:" + (c["web"] if re.match(r"https?://", c["web"]) else "http://" + c["web"]))
    if c["address"]:
        out.append(f"ADR;TYPE=WORK:;;{esc(c['address'])};;;;")
    note = "；".join(x for x in (c["wechat"] and f"微信 {c['wechat']}", c["qq"] and f"QQ {c['qq']}", c["note"]) if x)
    if note:
        out.append("NOTE:" + esc(note))
    out.append("END:VCARD")
    return "\r\n".join(out) + "\r\n"


def write_vcf(cards: list[dict], path: Path) -> Path:
    path = hk.new_path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("".join(vcard(c) for c in cards), encoding="utf-8", newline="")
    return path


def write_xlsx(cards: list[dict], path: Path, extra_notes: list[str]) -> tuple[Path, list[str]]:
    need("openpyxl", "出 Excel")
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "联系人"
    heads = [c[0] for c in COLS] + ["来源", "要核对"]
    ws.append(heads)
    thin = Side(style="thin", color="BBBBBB")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E8EEF7")
    report = []
    for i, card in enumerate(cards, 2):
        issues = check_card(card)
        bad = {}
        for f, why in issues:
            bad.setdefault(f, []).append(why)
        row = [("；".join(card[f]) if f in MULTI else card[f]) for f in FIELDS] + [card["src"]]
        why_all = [w for ws_ in bad.values() for w in ws_] + [f"{dict((c[1], c[0]) for c in COLS)[u]}看不清" for u in card["unsure"]]
        row.append("；".join(why_all))
        ws.append(row)
        for j, f in enumerate(FIELDS, 1):
            cell = ws.cell(i, j)
            cell.number_format = "@"
            if f in bad:
                cell.fill = PatternFill("solid", fgColor=ORANGE)
                cell.comment = Comment("；".join(bad[f]), "核对")
            elif f in card["unsure"]:
                cell.fill = PatternFill("solid", fgColor=YELLOW)
                cell.comment = Comment("看不清，请对照名片", "核对")
        for j in range(1, len(heads) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
        if why_all:
            report.append(f"{card['name'] or card['name_en'] or '（没名字）'}：" + "；".join(why_all))
    widths = {"姓名": 10, "英文名": 14, "公司": 28, "部门": 12, "职务": 14, "手机": 15, "电话": 18, "传真": 15,
              "邮箱": 26, "网址": 20, "地址": 36, "微信": 14, "QQ": 12, "备注": 24, "来源": 14, "要核对": 36}
    for j, h in enumerate(heads, 1):
        ws.column_dimensions[get_column_letter(j)].width = widths.get(h, 12)
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    # 空的列藏起来，表看着清爽
    for j, f in enumerate(FIELDS, 1):
        if not any(card[f] for card in cards) and f not in ("name", "company", "title", "mobile", "email"):
            ws.column_dimensions[get_column_letter(j)].hidden = True
    if extra_notes:
        ws2 = wb.create_sheet("合并说明")
        for n in extra_notes:
            ws2.append([n])
        ws2.column_dimensions["A"].width = 90
    path = hk.new_path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path, report


def finish(cards: list[dict], root: Path, stem: str, a, notes: list[str] | None = None) -> int:
    notes = list(notes or [])
    if not getattr(a, "keep_dup", False):
        cards, more = dedupe(cards)
        notes += more
    if not cards:
        raise hk.UserError("没有联系人")
    x, report = write_xlsx(cards, root / f"{stem}.xlsx", notes)
    v = write_vcf(cards, root / f"{stem}.vcf")
    print(f"\n{len(cards)} 个联系人")
    print(f"Excel：{x}")
    print(f"通讯录文件：{v}（手机打开导入，见 SKILL.md）")
    if getattr(a, "each", False):
        folder = root / f"{stem}_每人一个"
        for c in cards:
            nm = re.sub(r'[\\/:*?<>|"]', "_", c["name"] or c["name_en"] or "未命名")
            write_vcf([c], folder / f"{nm}.vcf")
        print(f"每人一个 .vcf：{folder}")
    for n in notes:
        print(f"  · {n}")
    if report:
        print(f"要核对的 {len(report)} 人（Excel 里标了颜色、带批注，最后一列也写了）：")
        for r in report[:30]:
            print(f"  {r}")
        if len(report) > 30:
            print(f"  …… 一共 {len(report)} 人")
    else:
        print("手机号位数、邮箱写法都没发现问题。")
    return 0


# ---------------------------------------------------------------- 要 Key：识别名片照片

def cache_file(root: Path, data: bytes) -> Path:
    h = hashlib.sha1(data + f"|{MODEL}|{PROMPT_V}".encode()).hexdigest()[:16]
    return root / ".识别缓存" / f"{h}.json"


def cmd_scan(a):
    root = out_root(a)
    files: list[Path] = []
    for x in a.files:
        p = Path(x).expanduser()
        if p.is_dir():
            files += sorted(f for f in p.iterdir() if f.suffix.lower() in IMG)
        else:
            files.append(hk.need_file(x, *IMG))
    if not files:
        raise hk.UserError("没有图片")
    if a.pair and len(files) % 2:
        raise hk.UserError(f"--pair 要一张正面一张背面成对，现在是 {len(files)} 张（单数）")
    jobs = [(f, jpeg(open_image(f))) for f in files]
    jobs = [(f, d, cache_file(root, d)) for f, d in jobs]
    todo = [j for j in jobs if not j[2].exists()]
    if not todo:
        print("这些都识别过（有缓存），不用再调接口，不扣费。")
    elif not pay.quote(f"识别 {len(files)} 张名片照片，出联系人 Excel 和通讯录文件", len(todo) * UNIT,
                       f"{len(todo)} 张图片（压缩到长边 1800 像素）", a.yes,
                       note=f"按用量计费，按每张约 ¥{UNIT:.2f} 估；一张图里摆几张名片也按一张图算；同一张图再做不再收钱"):
        return 0
    key = before = None
    if todo:
        key, before = pay.begin(len(todo) * UNIT)
        done = [0]

        def one(job):
            f, data, cf = job
            part = {"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + base64.b64encode(data).decode()}}
            txt, _ = pay.chat(MODEL, [{"type": "text", "text": PROMPT}, part], key, max_tokens=3000, temperature=0)
            try:
                raw = pay.json_from(txt)
            except ValueError:
                raise hk.UserError(f"{f.name} 模型这次没按格式回，重跑同一条命令再试，已识别好的不再收钱") from None
            cf.parent.mkdir(parents=True, exist_ok=True)
            cf.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")
            done[0] += 1
            print(f"  识别好 {done[0]}/{len(todo)}", flush=True)
        try:
            with ThreadPoolExecutor(4) as ex:
                list(ex.map(one, todo))
        except hk.UserError as e:
            raise hk.UserError(f"{e}。已经识别好的存着了，重跑同一条命令只补没做的") from None
    per_file: list[list[dict]] = []
    for f, _, cf in jobs:
        raw = json.loads(cf.read_text(encoding="utf-8"))
        items = raw.get("cards") if isinstance(raw, dict) else raw
        cards = [norm_card(r, f.name) for r in (items or []) if isinstance(r, dict)]
        cards = [c for c in cards if any(c[k] for k in FIELDS)]
        if not cards:
            print(f"  ⚠ {f.name} 里没认出名片（太糊、反光、太小？）")
        per_file.append(cards)
    cards: list[dict] = []
    notes = []
    if a.pair:
        for k in range(0, len(per_file), 2):
            front, back = per_file[k], per_file[k + 1]
            if len(front) == 1 and len(back) == 1:
                merge_into(front[0], back[0], newer=False)
                cards.append(front[0])
            else:
                notes.append(f"{jobs[k][0].name} 和 {jobs[k + 1][0].name} 不是各一张名片，没按正反面合")
                cards += front + back
    else:
        for cs in per_file:
            cards += cs
        backs = [c for c in cards if c.get("side") == "back" or not (c["mobile"] or c["tel"] or c["email"])]
        if backs and len(cards) > 1:
            notes.append(f"{'、'.join(c['src'] for c in backs)} 像是名片背面（没有电话、邮箱）；正反面分开拍的，"
                         "文件按「正、反、正、反」排好加 --pair 重跑，会合成一个人（不再收钱）")
    n_img = len(files)
    print(f"{n_img} 张图认出 {len(cards)} 张名片")
    stem = a.name or f"名片_{date.today():%Y%m%d}"
    finish(cards, root, stem, a, notes)
    print("识别会有认错的数字，标了颜色的一定对照名片看；没标的也建议打一个电话、发一条消息确认。")
    if key:
        pay.finish(key, before)
    return 0


# ---------------------------------------------------------------- 本机：Excel ↔ vcf、核对

def read_table(p: Path) -> list[dict]:
    """Excel / CSV 名单 → 联系人；第一行（或前几行里列名最多的一行）是列名"""
    if p.suffix.lower() == ".csv":
        text = hk.read_text(p)
        rows = list(csv.reader(text.splitlines()))
    else:
        need("openpyxl", "读 Excel")
        from openpyxl import load_workbook
        ws = load_workbook(p, data_only=True, read_only=True).worksheets[0]
        rows = [["" if v is None else str(v) for v in r] for r in ws.iter_rows(values_only=True)]
    rows = [[x.strip() for x in r] for r in rows if any(str(x).strip() for x in r)]
    alias = {}
    for _, f, names in COLS:
        for n in names:
            alias[n.lower().replace(" ", "")] = f

    def colmap(r):
        m = {}
        for j, h in enumerate(r):
            f = alias.get(h.lower().replace(" ", "").replace("：", "").replace(":", ""))
            if f and f not in m.values():
                m[j] = f
        return m
    best = max(range(min(5, len(rows))), key=lambda i: len(colmap(rows[i])), default=None)
    if best is None or "name" not in colmap(rows[best]).values():
        raise hk.UserError(f"{p.name} 里没找到「姓名」这一列：第一行写上 姓名、手机、公司、职务、邮箱 这些列名")
    m = colmap(rows[best])
    skip = {j for j, h in enumerate(rows[best]) if h.strip().lower() in ("序号", "编号", "no", "no.", "#", "序")}
    unknown = [h for j, h in enumerate(rows[best]) if h and j not in m and j not in skip]
    if unknown:
        print(f"这些列不认识，写进备注：{'、'.join(unknown[:8])}")
    out = []
    for k, r in enumerate(rows[best + 1:], best + 2):
        c = blank()
        extra = []
        for j, v in enumerate(r):
            v = v.strip()
            if not v:
                continue
            if v.endswith(".0") and v[:-2].isdigit():
                v = v[:-2]
            f = m.get(j)
            if j in skip:
                continue
            if f is None:
                if j < len(rows[best]) and rows[best][j]:
                    extra.append(f"{rows[best][j]} {v}")
            elif f in MULTI:
                c[f] += [x for x in as_list(v) if x not in c[f]]
            else:
                c[f] = v
        if extra:
            c["note"] = "；".join(x for x in [c["note"]] + extra if x)
        sort_phones(c)
        c["src"] = f"{p.name} 第{k}行"
        if any(c[f] for f in FIELDS):
            out.append(c)
    return out


def unfold(text: str) -> list[str]:
    """vcf 折行接回去；quoted-printable 的软换行（行尾 =）也接上"""
    lines: list[str] = []
    for raw in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if raw[:1] in (" ", "\t") and lines:
            lines[-1] += raw[1:]
        elif lines and lines[-1].endswith("=") and "QUOTED-PRINTABLE" in lines[-1].split(":", 1)[0].upper():
            lines[-1] = lines[-1][:-1] + raw
        else:
            lines.append(raw)
    return lines


def vval(params: str, value: str) -> str:
    up = params.upper()
    if "QUOTED-PRINTABLE" in up:
        cs = (re.search(r"CHARSET=([\w\-]+)", up) or [None, "UTF-8"])[1]
        value = quopri.decodestring(value.encode("ascii", "ignore")).decode(cs, "replace")
    elif "ENCODING=B" in up or "BASE64" in up:
        return ""
    return value.replace("\\n", "\n").replace("\\N", "\n").replace("\\,", ",").replace("\\;", ";").replace("\\\\", "\\")


def read_vcf(p: Path) -> list[dict]:
    text = hk.read_text(p)
    out: list[dict] = []
    c = None
    for line in unfold(text):
        if ":" not in line:
            continue
        head, value = line.split(":", 1)
        parts = head.split(";")
        prop = parts[0].split(".")[-1].upper()
        params = ";".join(parts[1:])
        if prop == "BEGIN":
            c = blank()
            c["src"] = f"{p.name} 第{len(out) + 1}个"
            continue
        if c is None:
            continue
        if prop == "END":
            sort_phones(c)
            out.append(c)
            c = None
            continue
        if prop in ("N", "ORG", "ADR"):
            vals = [vval(params, x) for x in re.split(r"(?<!\\);", value)]
        else:
            vals = [vval(params, value)]
        v = vals[0].strip()
        P = params.upper()
        if prop == "FN":
            c["name"] = v
        elif prop == "N" and not c["name"]:
            fam, given = (vals + ["", ""])[:2]
            c["name"] = (fam + given) if re.search(r"[一-鿿]", fam + given) else " ".join(x for x in (given, fam) if x)
        elif prop == "ORG":
            c["company"] = vals[0].strip()
            c["dept"] = " ".join(x.strip() for x in vals[1:] if x.strip())
        elif prop == "TITLE":
            c["title"] = v
        elif prop == "TEL" and v:
            (c["fax"] if "FAX" in P else c["mobile"] if "CELL" in P else c["tel"]).append(v)
        elif prop == "EMAIL" and v:
            c["email"].append(v)
        elif prop == "URL":
            c["web"] = v
        elif prop == "ADR":
            v7 = [x.strip() for x in (vals + [""] * 7)[:7]]      # 信箱;附加;街道;城市;省;邮编;国家
            if re.search(r"[一-鿿]", "".join(v7)):
                c["address"] = "".join([v7[6] if v7[6] not in ("中国", "China", "CN") else "", v7[4], v7[3], v7[2], v7[1], v7[0]])
            else:
                c["address"] = ", ".join(x for x in (v7[0], v7[1], v7[2], v7[3], " ".join(y for y in (v7[4], v7[5]) if y), v7[6]) if x)
        elif prop == "NOTE":
            c["note"] = v
        elif prop == "NICKNAME" and re.fullmatch(r"[A-Za-z .\-']+", v):
            c["name_en"] = v
    return out


def load_any(x: str) -> list[dict]:
    p = hk.need_file(x, ".xlsx", ".csv", ".vcf")
    return read_vcf(p) if p.suffix.lower() == ".vcf" else read_table(p)


def cmd_convert(a):
    """vcf：名单 → 通讯录；excel：通讯录 → Excel。两样都出，只是文件名不同"""
    cards = []
    for x in a.files:
        got = load_any(x)
        print(f"{Path(x).name}：{len(got)} 人")
        cards += got
    tail = "_通讯录" if a.cmd == "vcf" else "_联系人"
    stem = a.name or (Path(a.files[0]).stem + ("_合并" if len(a.files) > 1 else "") + tail)
    return finish(cards, out_root(a), stem, a)


def cmd_check(a):
    cards = []
    for x in a.files:
        cards += load_any(x)
    n = 0
    for c in cards:
        for _, why in check_card(c):
            n += 1
            print(f"  {c['src']} {c['name'] or c['name_en'] or '（没名字）'}：{why}")
    _, notes = dedupe([dict(c, mobile=list(c["mobile"]), email=list(c["email"])) for c in cards])
    for s in notes:
        print(f"  · {s}")
    print(f"{len(cards)} 人：" + (f"{n} 处要看" if n else "手机号位数、邮箱写法没发现问题") + (f"，{len(notes)} 处重复" if notes else ""))
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for mod, why in (("PIL", "读图片"), ("openpyxl", "读写 Excel")):
        try:
            __import__(mod)
            print(f"  {mod}：有（{why}）")
        except ImportError:
            print(f"  {mod}：没有（{why}用不了）")
    print("Key：" + ("已配置" if pay.get_key() else "还没配（只有识别名片照片这一步要）"))
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cs.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def outs(c):
        c.add_argument("--name", help="出的文件叫什么（不写按日期或原文件名）")
        c.add_argument("--keep-dup", action="store_true", help="重复的人不合并")
        c.add_argument("--each", action="store_true", help="另外每人出一个 .vcf")
        c.add_argument("--out", help=f"放在哪个文件夹（默认「{OUT}」）")

    c = s.add_parser("scan", help="识别名片照片（要 Key）")
    c.add_argument("files", nargs="+")
    c.add_argument("--pair", action="store_true", help="按顺序每两张是同一张名片的正面、背面")
    c.add_argument("--yes", action="store_true")
    outs(c)
    c = s.add_parser("vcf", help="Excel/CSV 名单 → 通讯录 .vcf（本机）")
    c.add_argument("files", nargs="+")
    outs(c)
    c = s.add_parser("excel", help="手机导出的 .vcf → Excel（本机）")
    c.add_argument("files", nargs="+")
    outs(c)
    c = s.add_parser("check", help="核对手机号、邮箱，找重复（本机）")
    c.add_argument("files", nargs="+")
    return hk.run(p, {"scan": cmd_scan, "vcf": cmd_convert, "excel": cmd_convert, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
