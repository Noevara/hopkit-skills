"""看病前准备：把化验单、检查报告、家里量的血压血糖、在吃的药整理好，出一页带给医生的纸。只整理，不判断。

  new 妈妈 --born 1962 --sex 女 [--allergy 青霉素] [--known 高血压] [--dir .]
        建 看病准备/妈妈/人.json（只存称呼、出生年、性别、过敏、医生说过的病；不存姓名、证件号、病历号、医院）
  read 看病准备/妈妈 报告文件或文件夹… [--date 2026-05-12] [--confirm] [--no-ocr]
        文字版 PDF、xlsx、csv 在本机读；照片和扫描页要上传识别，先停下（退出码 4），用户同意后加 --confirm
        → 指标.json、读到的报告.md（个人信息都不写进来）
  add 看病准备/妈妈 [--date …] --item 空腹血糖 --value 6.4 [--unit mmol/L] [--ref 3.9-6.1]   手动记一项
        家里量的：--bp 145/92 [--pulse 78]、--glucose 7.2 --when 空腹|餐后2小时|睡前|随机、--temp 37.2、--weight 62.5 [--time 07:30]
        也可以 --from 家测.json 一次记多条；--remove 2026-11-01 删那天手动和家里记的
  timeline 看病准备/妈妈     指标时间线.md、指标时间线.xlsx、趋势图.png
  meds 看病准备/妈妈 --add 药名 [--each 1片] [--times 早,晚] [--meal 饭后] [--start …] [--until …]
        或 --from 用药.json；--stop 药名 [--date]、--remove 药名 → 用药清单.md、.xlsx、.docx、吃药提醒.ics
  visit 看病准备/妈妈 [--dept 心血管内科] [--since 2026-01-01] [--say "…"] [--questions 问医生的问题.md]
        就诊一页纸.md、就诊一页纸.docx
  doctor                    查依赖（不扣费）
退出码 0 完成，2 有要用户决定或改的，3 有照片识别失败（原命令再跑只补失败的），4 照片要上传识别、先问用户（没上传、没扣费），1 出错。
超没超出只按每份报告自己写的参考范围；AI 只读 .md，写给用户的话用 zy_life.py check --domain medical --source 读到的报告.md 核对。
"""
from __future__ import annotations

import argparse
import csv
import datetime as _dt
import hashlib
import io
import json
import os
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import health_core as hc  # noqa: E402

UserError = hc.UserError
ROOT = "看病准备"
PERSON_JSON, REC_JSON, MEDS_JSON = "人.json", "指标.json", "在吃的药.json"
READ_MD, TL_MD, TL_XLSX, TREND_PNG = "读到的报告.md", "指标时间线.md", "指标时间线.xlsx", "趋势图.png"
MEDS_MD, MEDS_XLSX, MEDS_DOCX, MEDS_ICS = "用药清单.md", "用药清单.xlsx", "用药清单.docx", "吃药提醒.ics"
VISIT_MD, VISIT_DOCX, PROGRESS = "就诊一页纸.md", "就诊一页纸.docx", "识别进度.json"
OWN = {PERSON_JSON, REC_JSON, MEDS_JSON, READ_MD, TL_MD, TL_XLSX, TREND_PNG, MEDS_MD, MEDS_XLSX, MEDS_DOCX, MEDS_ICS,
       VISIT_MD, VISIT_DOCX, PROGRESS, "问医生的问题.md"}
HOME = ("血压", "脉搏", "血糖", "体温", "体重")
WHEN = ("空腹", "早餐前", "餐前", "餐后1小时", "餐后2小时", "睡前", "随机", "夜间")
CRIT = "报告上标了危急值：请尽快联系开单的医生，或直接去医院。"
CRIT_RX = re.compile(r"危急")

LAB_PROMPT = """这是化验单或检查报告的照片 / 扫描件。只输出一个 JSON 对象，不要输出别的文字，不要加代码块：
{"报告日期": "YYYY-MM-DD，用采样或检验日期，没有就空着", "报告类型": "比如 血常规、肝功能、超声检查",
 "指标": [{"项目": "照抄项目名", "结果": "照抄", "单位": "照抄", "参考范围": "照抄", "提示": "报告上印的 ↑ 或 ↓，没有就空着"}],
 "结论": "检查结论、超声提示、诊断意见、印象这一段照抄原文，没有就空着", "危急值": false}
照抄，看不清的写【看不清】，不要猜，不要解释，不要判断高低。「危急值」只在报告上印着危急值时写 true。
不要写姓名、性别、年龄、病历号、门诊号、住院号、条码、医院、科室、医生、电话这类信息。
如果图片里不是化验单或检查报告，只输出 {"不是报告": true}。"""
HINT = ("照片会上传到识别服务；拍之前请遮住或裁掉姓名、病历号、条码。"
        "不想上传可以加 --no-ocr，只读本机能读的文字版 PDF 和表格。")


def disclaimer() -> str:
    import zy_life
    return zy_life.disclaimer("medical")


_DATE = re.compile(r"(20\d\d|19\d\d)\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})")


def pdate(v, what: str) -> _dt.date:
    m = _DATE.search(str(v or ""))
    if not m:
        raise UserError(f"{what}「{v}」看不懂，写成 2026-11-20 这样")
    try:
        return _dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise UserError(f"{what}「{v}」不是有效日期") from None


def today_of(a) -> _dt.date:
    t = getattr(a, "today", None)
    if t and os.environ.get("ZY_HEALTH_TEST") != "1":
        raise UserError("不用写 --today：日期按这台电脑的今天算，去掉 --today 再跑")
    return pdate(t, "--today") if t else _dt.date.today()


def read_json(path, what: str):
    p = Path(path).expanduser()
    if not p.is_file():
        raise UserError(f"找不到{what}：{p}")
    try:
        return json.loads(p.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise UserError(f"{p.name} 不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列附近：{e.msg}）") from None


def write_json(p: Path, data) -> None:
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")


def _table(head, rows) -> list[str]:
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    out += ["| " + " | ".join(str(x).replace("|", "／").replace("\n", " ") for x in r) + " |" for r in rows]
    return out


def person_dir(s: str) -> Path:
    p = Path(s).expanduser()
    if p.is_file() and p.name == PERSON_JSON:
        p = p.parent
    if not (p / PERSON_JSON).is_file():
        if (p / ROOT).is_dir():
            ps = [d.name for d in (p / ROOT).iterdir() if (d / PERSON_JSON).is_file()]
            if ps:
                raise UserError(f"{p} 下面没有 {PERSON_JSON}；要写到这个人的文件夹，例如 {ROOT}/{ps[0]}")
        raise UserError(f"找不到 {p / PERSON_JSON}：先用 new 建文件夹")
    return p


def load_person(folder: Path) -> dict:
    d = read_json(folder / PERSON_JSON, PERSON_JSON)
    d.setdefault("name", folder.name)
    return d


def load_recs(folder: Path) -> dict:
    p = folder / REC_JSON
    d = read_json(p, REC_JSON) if p.exists() else {}
    if not isinstance(d, dict):
        raise UserError(f"{p} 是本工具自己的记录，被改成了别的内容；把它挪走后重新 read、add（要导入的记录存成别的名字，例如 家测.json）")
    for k in ("records", "files"):
        d.setdefault(k, [])
    return d


def save_recs(folder: Path, d: dict) -> None:
    d["note"] = ("指标：报告上读到的（src 报告）、手动记的（手动）、家里量的（家测）。结果、单位、参考范围照报告原样；"
                 "超没超出只按每份报告自己的参考范围算。个人信息（姓名、病历号、医院、条码）不写进来。")
    d["records"] = sorted(d["records"], key=lambda r: (r["date"], r.get("time") or ""))      # 同一天的保持报告上的顺序
    d["files"] = sorted(d["files"], key=lambda f: (f.get("date") or "", f["label"]))
    write_json(folder / REC_JSON, {"note": d["note"], "files": d["files"], "records": d["records"]})

# ---------------------------------------------------------------- new

_KIN = re.compile(r"妈|爸|母|父|爷|奶|姥|外公|外婆|公公|婆婆|哥|姐|弟|妹|叔|姨|舅|姑|伯|自己|本人|我|老伴|爱人|老公|老婆|孩子|儿子|女儿|宝")


def _sex(s: str) -> str:
    s = (s or "").strip().lower()
    if s in ("男", "男性", "m", "male"):
        return "男"
    if s in ("女", "女性", "f", "female"):
        return "女"
    raise UserError(f"性别「{s}」看不懂：写「男」或「女」")


def _list(s) -> list[str]:
    if not s:
        return []
    items = s if isinstance(s, list) else re.split(r"[,，、;；]+", str(s))
    out = [x.strip() for x in items if str(x).strip()]
    for x in out:
        if re.search(r"\d{6,}", x):
            raise UserError(f"「{x}」里有一长串数字，像是病历号、证件号：这里不存这些，去掉再写")
    return out


def cmd_new(a) -> int:
    import zy_privacy as zp
    name = a.name.strip()
    if not name or re.search(r"[\\/:*?\"<>|]", name):
        raise UserError("称呼不能为空，也不能有 \\ / : * ? \" < > |")
    if not _KIN.search(name) and re.fullmatch(rf"[{zp._SURNAMES}][一-鿿]{{1,2}}", name):
        raise UserError(f"「{name}」像是真名：这里只存称呼，换成 妈妈、爸爸、自己 这样")
    today = today_of(a)
    try:
        born = int(re.sub(r"\D", "", str(a.born))[:4])
    except ValueError:
        raise UserError(f"出生年「{a.born}」看不懂，写 1962 这样") from None
    if not 1900 <= born <= today.year:
        raise UserError(f"出生年「{a.born}」不对")
    folder = Path(a.dir).expanduser() / ROOT / name
    d = {"name": name, "born": born, "sex": _sex(a.sex), "allergy": _list(a.allergy), "known": _list(a.known),
         "note": "只存称呼、出生年、性别、过敏、医生说过的病（照病历抄）。"}
    old = (folder / PERSON_JSON).exists()
    write_json(folder / PERSON_JSON, d)
    print(f"{'更新了' if old else '建好了'} {folder / PERSON_JSON}：{name}，{born} 年出生，{d['sex']}"
          + (f"，过敏：{'、'.join(d['allergy'])}" if d["allergy"] else "，没写过敏")
          + (f"，医生说过的病：{'、'.join(d['known'])}" if d["known"] else ""))
    print("下一步：read 读报告，add 记家里量的，meds 记在吃的药。")
    return 0

# ---------------------------------------------------------------- read


def _rec_from_row(r: hc.Row, date: _dt.date, label: str, fid: str, mk) -> dict | None:
    it = r.item
    name = it["name"] if it else hc.mask_med(mk, r.name)
    if not it and (hc.PII_LABEL.search(r.name) or "〔" in name):
        return None
    return {"date": date.isoformat(), "item": name, "raw": r.name if it and hc.nkey(r.name) != hc.nkey(name) else "",
            "value": r.value, "unit": hc.fix_unit(r.unit) if r.unit else "", "ref": r.ref, "flag": r.flag,
            "group": it["group"] if it else "", "src": "报告", "file": label, "fid": fid, "critical": r.critical}


def _clean_ocr(d, lib: hc.Lib, mk):
    if not isinstance(d, dict) or d.get("不是报告"):
        return d
    keep = []
    for x in d.get("指标") or []:
        if not isinstance(x, dict):
            continue
        name = str(x.get("项目") or "")
        if lib.lookup(name) or not hc.PII_LABEL.search(name):
            keep.append({k: hc.mask_med(mk, str(x.get(k) or "")) if k == "项目" and not lib.lookup(name) else x.get(k)
                         for k in ("项目", "结果", "单位", "参考范围", "提示")})
    return {"报告日期": d.get("报告日期"), "报告类型": d.get("报告类型"), "指标": keep,
            "结论": hc.mask_med(mk, str(d.get("结论") or "")), "危急值": d.get("危急值") is True}


def _ocr_page(d: dict, lib: hc.Lib, mk) -> hc.Page | None:
    if not isinstance(d, dict) or d.get("不是报告"):
        return None
    pg = hc.Page()
    m = _DATE.search(str(d.get("报告日期") or ""))
    if m:
        try:
            pg.date = _dt.date(int(m[1]), int(m[2]), int(m[3]))
        except ValueError:
            pass
    for x in d.get("指标") or []:
        if not isinstance(x, dict):
            continue
        name, val = str(x.get("项目") or "").strip(), str(x.get("结果") or "").strip()
        if not name or not val or "看不清" in val:
            pg.skipped += 1
            continue
        line = " ".join(str(x.get(k) or "") for k in ("项目", "结果", "提示", "单位", "参考范围"))
        rows = hc.parse_line(line, lib)
        if rows:
            pg.rows.append(rows[0])
        else:
            pg.rows.append(hc.Row(name, lib.lookup(name), hc._pre(val).split()[0], hc.fix_unit(str(x.get("单位") or "")),
                                  hc._pre(str(x.get("参考范围") or "")).replace(" ", ""),
                                  hc._ARROW.get(hc.nkey(str(x.get("提示") or "")), "")))
    conc = str(d.get("结论") or "").strip()
    if conc:
        pg.conclusions.append(("结论", hc.mask_med(mk, conc)))
    t = str(d.get("报告类型") or "")
    for rx, nm in hc._EXAM:
        if re.search(rx, t):
            pg.exam = nm
    pg.critical = d.get("危急值") is True
    groups: dict[str, int] = {}
    for r in pg.rows:
        if len(r.cands) == 1:
            groups[r.cands[0]["group"]] = groups.get(r.cands[0]["group"], 0) + 1
    hc._resolve(pg.rows, groups)
    return pg


_COLS = {"date": ("日期", "报告日期", "检查日期", "date"), "item": ("项目", "指标", "名称", "item"),
         "value": ("结果", "数值", "值", "value"), "unit": ("单位", "unit"), "ref": ("参考范围", "参考值", "参考区间", "ref"),
         "flag": ("提示", "箭头", "flag")}


def _table_rows(path: Path) -> list[list[str]]:
    if path.suffix.lower() == ".csv":
        raw = path.read_bytes()
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise UserError(f"{path.name} 的编码认不出，另存为 UTF-8 的 csv 再给我")
        return [r for r in csv.reader(io.StringIO(text))]
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = []
    for row in wb.worksheets[0].iter_rows(values_only=True):
        out.append(["" if v is None else (v.date().isoformat() if isinstance(v, _dt.datetime) else
                                          v.isoformat() if isinstance(v, _dt.date) else str(v)) for v in row])
    return out


def _read_table(path: Path, lib: hc.Lib, mk, label: str, fid: str, date_arg) -> tuple[list[dict], int, str]:
    rows = _table_rows(path)
    hi = next((i for i, r in enumerate(rows[:10]) if any(c.strip() in _COLS["item"] for c in r)), None)
    if hi is None:
        return [], 0, "表格第一行要有「日期、项目、结果、单位、参考范围」这几列（见 references/记录怎么写.md）"
    head = [c.strip() for c in rows[hi]]
    col = {k: next((j for j, h in enumerate(head) if h in names), None) for k, names in _COLS.items()}
    if col["item"] is None or col["value"] is None or (col["date"] is None and not date_arg):
        return [], 0, "表格要有「项目」「结果」两列，还要有「日期」列（或者 read 时加 --date）"
    recs, bad = [], 0

    def g(r, k):
        j = col[k]
        return str(r[j]).strip() if j is not None and j < len(r) and r[j] is not None else ""
    for r in rows[hi + 1:]:
        if not any(str(c).strip() for c in r):
            continue
        name, val = g(r, "item"), hc._pre(g(r, "value")).replace(" ", "")
        try:
            d = date_arg or pdate(g(r, "date"), "日期")
        except UserError:
            d = None
        val = re.sub(r"([↑↓])$", "", val)
        if not name or not val or not d or hc.PII_LABEL.search(name) and not lib.lookup(name):
            bad += 1
            continue
        cands = lib.lookup(name)
        row = hc.Row(name, cands, val, g(r, "unit"), hc._pre(g(r, "ref")).replace(" ", ""),
                     hc._ARROW.get(hc.nkey(g(r, "flag")), "") or ("↑" if "↑" in g(r, "value") else "↓" if "↓" in g(r, "value") else ""))
        hc._resolve([row], {})
        rec = _rec_from_row(row, d, label, fid, mk)
        if rec:
            recs.append(rec)
        else:
            bad += 1
    return recs, bad, ""


def _md5(p: Path) -> str:
    h = hashlib.md5()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def collect(paths, folder: Path) -> list[Path]:
    """报告放在这个人的文件夹里（比如 看病准备/妈妈/报告/）也能读；脚本自己写的文件跳过。"""
    o = folder.resolve()
    files: list[Path] = []
    for p in paths:
        P = Path(p).expanduser()
        if P.is_dir():
            files += sorted(x for x in P.rglob("*") if x.is_file() and not x.name.startswith((".", "~$"))
                            and not (x.name in OWN and x.resolve().parent == o))
        elif P.is_file():
            files.append(P)
        else:
            raise UserError(f"找不到：{P.name}")
    files = list(dict.fromkeys(files))
    if not files:
        raise UserError("没有要读的文件：把化验单、检查报告放进一个文件夹再给我")
    return files


def cmd_read(a) -> int:
    import zy_life as zl
    import zy_pdftext
    import zy_qread as qr
    folder = person_dir(a.folder)
    lib = hc.Lib()
    mk = zl.Masker()
    date_arg = pdate(a.date, "--date") if a.date else None
    files = collect(a.paths, folder)
    store = load_recs(folder)
    known = {f["fid"]: f["label"] for f in store["files"]}
    nxt = 1 + max([int(re.sub(r"\D", "", f["label"]) or 0) for f in store["files"]] or [0])
    work, plan, skipped = [], [], []          # work: (路径, 显示名, fid, 标签, [(页号, Page 或 None)])
    for p in files:
        ext = p.suffix.lower()
        shown = qr.fname(mk, p.name)
        fid = _md5(p)[:12]
        label = known.get(fid) or f"第 {nxt} 份"
        if fid not in known:
            known[fid] = label
            nxt += 1
        if ext in qr.NO_EXT:
            skipped.append((shown, qr.NO_EXT[ext]))
            continue
        if ext == ".pdf":
            try:
                pages = zy_pdftext.pdf_pages(p)
            except zy_pdftext.PdfError as e:
                skipped.append((shown, str(e)))
                continue
            entry = []
            for i, text in enumerate(pages):
                pg = hc.parse_page(text, lib, mk)
                if pg.rows or pg.conclusions:
                    entry.append((i, pg))
                elif qr.meaningful(text) < 30 or re.search(r"参考|结果|检验|报告|检查", text):
                    key = f"{fid}-{i}"
                    plan.append({"key": key, "src": p, "page": i})
                    entry.append((i, key))
            work.append((p, shown, fid, label, entry, "pdf"))
        elif ext in qr.IMG_EXT:
            key = f"{fid}-0"
            plan.append({"key": key, "src": p, "page": 0})
            work.append((p, shown, fid, label, [(0, key)], "img"))
        elif ext in (".xlsx", ".csv"):
            work.append((p, shown, fid, label, [], "table"))
        elif ext in (".txt", ".md"):
            pg = hc.parse_page(zl_text(p), lib, mk)
            work.append((p, shown, fid, label, [(0, pg)], "txt"))
        else:
            skipped.append((shown, "不是能读的格式：化验单请给 PDF、照片（jpg、png）、xlsx 或 csv"))
    done, failed, status = qr.run_ocr(plan, folder, a.confirm, a.no_ocr, progress=PROGRESS, prompt=LAB_PROMPT, hint=HINT,
                                      ask_first=True)
    if status == "stop":
        print("不想上传的话，原命令加 --no-ocr，只读本机能读的。")
        return 4
    if done:      # 识别进度里只留认得的指标和打码后的结论，不留识别服务可能多写的个人信息
        done = {k: _clean_ocr(v, lib, mk) for k, v in done.items()}
        (folder / PROGRESS).write_text(json.dumps(done, ensure_ascii=False, indent=1), encoding="utf-8")
    fail_keys = {p["key"]: why for p, why in failed}
    new_recs, new_files, crit_now = [], [], False
    for p, shown, fid, label, entry, kind in work:
        recs, conc, skip, crit, dates, exams = [], [], 0, False, [], []
        notes = []
        if kind == "table":
            recs, skip, why = _read_table(p, lib, mk, label, fid, date_arg)
            if why:
                skipped.append((shown, why))
                continue
        for i, pg in entry:
            if isinstance(pg, str):
                if pg in fail_keys:
                    notes.append((f"第 {i + 1} 页" if kind == "pdf" else "") + fail_keys[pg])
                    continue
                pg = _ocr_page(done.get(pg), lib, mk)
                if pg is None:
                    notes.append((f"第 {i + 1} 页" if kind == "pdf" else "") + "不是化验单或检查报告，没写进来")
                    continue
            d = date_arg or pg.date or (dates[-1] if dates else None)
            if not d:
                notes.append(f"第 {i + 1} 页没认出报告日期，没写进来：read 时加 --date 2026-05-12 再读一次")
                continue
            dates.append(d)
            if pg.exam:
                exams.append(pg.exam)
            for r in pg.rows:
                rec = _rec_from_row(r, d, label, fid, mk)
                if rec:
                    recs.append(rec)
                else:
                    skip += 1
            conc += [{"date": d.isoformat(), "title": pg.exam or "检查结论", "head": h, "text": t} for h, t in pg.conclusions]
            skip += pg.skipped
            crit = crit or pg.critical
        if not recs and not conc:
            skipped.append((shown, "；".join(notes) or "没认出指标和检查结论"))
            continue
        groups: dict[str, int] = {}
        for r in recs:
            if r["group"]:
                groups[r["group"]] = groups.get(r["group"], 0) + 1
        kind_s = "、".join(sorted(groups, key=lambda g: -groups[g])[:4]) or ("、".join(dict.fromkeys(exams)) or "检查报告")
        all_d = sorted({r["date"] for r in recs} | {c["date"] for c in conc})
        new_files.append({"fid": fid, "label": label, "name": shown, "date": all_d[0], "kind": kind_s, "critical": crit,
                          "skipped": skip, "conclusions": conc, "notes": notes})
        new_recs += recs
        crit_now = crit_now or crit
    fids = {f["fid"] for f in new_files}
    store["files"] = [f for f in store["files"] if f["fid"] not in fids] + new_files
    store["records"] = [r for r in store["records"] if r.get("fid") not in fids]
    dup = []
    have = {(r["date"], r["item"], r["value"], r.get("unit", "")) for r in store["records"] if r["src"] == "报告"}
    for r in new_recs:
        k = (r["date"], r["item"], r["value"], r.get("unit", ""))
        if k in have:
            continue
        other = [x for x in store["records"] if x["src"] == "报告" and x["date"] == r["date"] and x["item"] == r["item"]]
        if other:
            dup.append(f"{r['date']} 的{r['item']}有两个结果（{other[0]['file']} {other[0]['value']}，{r['file']} {r['value']}），请核对")
        have.add(k)
        store["records"].append(r)
    save_recs(folder, store)
    write_read_md(folder, store, skipped)
    if crit_now or any(f["critical"] for f in store["files"]):
        print("⚠ " + CRIT)
    for f in new_files:
        n = sum(1 for r in new_recs if r["fid"] == f["fid"])
        print(f"✓ {f['label']}（{f['name']}）：{f['date']}，{f['kind']}，{n} 项"
              + (f"，{len(f['conclusions'])} 段检查结论" if f["conclusions"] else "")
              + (f"；{f['skipped']} 行没认出，没写进来" if f["skipped"] else ""))
        for x in f["notes"]:
            print(f"  ⚠ {x}")
    for s, why in skipped:
        print(f"✗ 没读：{s}：{why}")
    for x in dup:
        print(f"⚠ {x}")
    print(f"写好了 {folder / READ_MD}（姓名、病历号、医院、条码都没写进来）。下一步：timeline 出时间线。")
    if failed and not a.no_ocr:
        return 3
    return 2 if skipped or dup or failed else 0


def zl_text(p: Path) -> str:
    raw = p.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace")


def _val(r: dict) -> str:
    v = str(r.get("value") or "")
    return v if hc._NUM.match(v) else f"「{v}」"


def write_read_md(folder: Path, store: dict, skipped) -> None:
    who = load_person(folder)["name"]
    L = [f"# {who}读到的报告", ""]
    if any(f["critical"] for f in store["files"]):
        L += [f"**⚠ {CRIT}**", ""]
    L += ["只抄了指标、报告日期和检查结论；姓名、病历号、医院、条码、医生这些都没写进来。结果、单位、参考范围、箭头照报告原样。", ""]
    for f in store["files"]:
        L += [f"## {f['label']}：{f['date']}，{f['kind']}", "", f"文件：{f['name']}" + ("（报告上标了危急值）" if f["critical"] else ""), ""]
        recs = [r for r in store["records"] if r.get("fid") == f["fid"]]
        if recs:
            L += _table(["日期", "项目", "报告上的写法", "结果", "箭头", "单位", "参考范围", "危急值"],
                        [[r["date"], r["item"], r.get("raw") or "", _val(r), r.get("flag") or "", r.get("unit") or "",
                          r.get("ref") or "", "标了" if r.get("critical") else ""] for r in recs]) + [""]
        for c in f["conclusions"]:
            L += [f"{c['title']}（{c['date']}）{c['head']}：", "", "「" + c["text"].replace("\n", " ") + "」", ""]
        if f["skipped"]:
            L += [f"另有 {f['skipped']} 行没认出（个人信息、表头、落款这类），没写进来。", ""]
        for x in f.get("notes") or []:
            L += [f"⚠ {x}", ""]
    if skipped:
        L += ["## 没读的", ""] + [f"- {s}：{why}" for s, why in skipped] + [""]
    L += ["---", disclaimer()]
    (folder / READ_MD).write_text("\n".join(L) + "\n", encoding="utf-8")

# ---------------------------------------------------------------- add


def _f(v, what: str, lo: float, hi: float) -> float:
    try:
        x = float(re.sub(r"[^\d.]", "", str(v)))
    except ValueError:
        raise UserError(f"{what}「{v}」看不懂，写数字") from None
    if not lo <= x <= hi:
        raise UserError(f"{what} {v} 看起来记错了，核对后再记")
    return x


def _g(x: float) -> str:
    return f"{x:g}"


def home_records(e: dict, date: _dt.date) -> list[dict]:
    """一条家里量的（或手动记的）→ 记录。e 的键：bp pulse glucose when temp weight time，或 item value unit ref flag。"""
    base = {"date": date.isoformat(), "time": "", "src": "家测"}
    t = str(e.get("time") or "").strip()
    if t:
        if not re.fullmatch(r"\d{1,2}:\d{2}", t):
            raise UserError(f"时间「{t}」看不懂，写 07:30 这样")
        h, mi = map(int, t.split(":"))
        if h > 23 or mi > 59:
            raise UserError(f"时间「{t}」不对")
        base["time"] = f"{h:02d}:{mi:02d}"
    out = []
    if e.get("bp"):
        m = re.fullmatch(r"\s*(\d{2,3})\s*[/／]\s*(\d{2,3})\s*", str(e["bp"]))
        if not m:
            raise UserError(f"血压「{e['bp']}」看不懂，写 145/92 这样（高压/低压）")
        s, d = _f(m[1], "收缩压（高压）", 50, 280), _f(m[2], "舒张压（低压）", 25, 180)
        if d >= s:
            raise UserError(f"血压 {e['bp']}：低压比高压还大，核对后再记")
        r = dict(base, item="血压", value=f"{_g(s)}/{_g(d)}", sys=s, dia=d, unit="mmHg")
        if e.get("pulse"):
            r["pulse"] = _f(e["pulse"], "脉搏", 25, 240)
        out.append(r)
    elif e.get("pulse"):
        p = _f(e["pulse"], "脉搏", 25, 240)
        out.append(dict(base, item="脉搏", value=_g(p), num=p, unit="次/分"))
    if e.get("glucose"):
        g = _f(e["glucose"], "血糖", 0.5, 1000)
        if g > 40:
            raise UserError(f"血糖 {e['glucose']} 比 40 还大，可能是 mg/dL 的血糖仪：这里按 mmol/L 记，请用户看血糖仪的单位设置，不要自己换算")
        w = str(e.get("when") or "").strip()
        if w and w not in WHEN:
            raise UserError(f"血糖是什么时候量的「{w}」看不懂：写 {'、'.join(WHEN)} 之一")
        out.append(dict(base, item="血糖", value=_g(g), num=g, unit="mmol/L", when=w or "没写"))
    if e.get("temp"):
        x = _f(e["temp"], "体温", 33, 43)
        out.append(dict(base, item="体温", value=_g(x), num=x, unit="℃"))
    if e.get("weight"):
        w = str(e["weight"])
        x = _f(w, "体重", 10, 500) / (2 if "斤" in w else 1)
        if not 15 <= x <= 250:
            raise UserError(f"体重 {w} 看起来记错了，核对后再记")
        out.append(dict(base, item="体重", value=_g(round(x, 1)), num=round(x, 1), unit="kg"))
    if e.get("item"):
        if not e.get("value"):
            raise UserError(f"「{e['item']}」没写结果（--value）")
        lib = hc.Lib()
        c = lib.lookup(str(e["item"]))
        val = hc._pre(str(e["value"])).replace(" ", "")
        row = hc.Row(str(e["item"]), c, re.sub(r"[↑↓]$", "", val), hc.fix_unit(str(e.get("unit") or "")),
                     hc._pre(str(e.get("ref") or "")).replace(" ", ""),
                     hc._ARROW.get(hc.nkey(str(e.get("flag") or "")), "") or ("↑" if val.endswith("↑") else "↓" if val.endswith("↓") else ""))
        hc._resolve([row], {})
        it = row.item
        if hc.PII_LABEL.search(row.name) and not it:
            raise UserError(f"「{row.name}」不像化验项目，这里不记个人信息")
        out.append({"date": date.isoformat(), "time": base["time"], "item": it["name"] if it else row.name, "raw": "",
                    "value": row.value, "unit": row.unit, "ref": row.ref, "flag": row.flag, "group": it["group"] if it else "",
                    "src": "手动", "file": "手动记的", "fid": "", "critical": False})
    if not out:
        raise UserError("没有要记的：写 --bp、--glucose、--temp、--weight，或 --item 和 --value")
    return out


def _key(r: dict) -> tuple:
    return (r["date"], r.get("time") or "", r["item"], r.get("when") or "", r["src"])


def cmd_add(a) -> int:
    folder = person_dir(a.folder)
    today = today_of(a)
    store = load_recs(folder)
    if a.remove:
        d = pdate(a.remove, "--remove").isoformat()
        before = len(store["records"])
        store["records"] = [r for r in store["records"] if not (r["date"] == d and r["src"] in ("家测", "手动"))]
        n = before - len(store["records"])
        save_recs(folder, store)
        left = sum(1 for r in store["records"] if r["date"] == d)
        print(f"删了 {d} 手动记的和家里量的 {n} 条" + (f"；那天报告上读到的 {left} 项没动（要删就从文件夹里拿走报告再 read）" if left else ""))
        return 0
    entries = []
    if a.from_:
        data = read_json(a.from_, "要记的文件")
        data = data.get("records") if isinstance(data, dict) else data
        if not isinstance(data, list):
            raise UserError("--from 的文件要是一个列表，每条一个 {…}（见 references/记录怎么写.md）")
        for k, e in enumerate(data, 1):
            if not isinstance(e, dict):
                raise UserError(f"第 {k} 条不是 {{…}}")
            entries.append((k, e))
    else:
        entries.append((0, {"bp": a.bp, "pulse": a.pulse, "glucose": a.glucose, "when": a.when, "temp": a.temp, "weight": a.weight,
                            "time": a.time, "item": a.item, "value": a.value, "unit": a.unit, "ref": a.ref, "flag": a.flag,
                            "date": a.date}))
    new, errs, future = [], [], 0
    for k, e in entries:
        try:
            d = pdate(e.get("date") or e.get("日期"), "日期") if (e.get("date") or e.get("日期")) else today
            if d > today:
                future += 1
                continue
            new += home_records(e, d)
        except UserError as ex:
            if not k:
                raise
            errs.append(f"第 {k} 条：{ex}")
    idx = {_key(r): i for i, r in enumerate(store["records"])}
    added = upd = 0
    for r in new:
        if _key(r) in idx:
            store["records"][idx[_key(r)]] = r
            upd += 1
        else:
            idx[_key(r)] = len(store["records"])
            store["records"].append(r)
            added += 1
    save_recs(folder, store)
    print(f"记了 {added} 条" + (f"，更新了 {upd} 条（同一天同一时间的）" if upd else "") + f"：{folder / REC_JSON}")
    if future:
        print(f"⚠ 有 {future} 条日期在今天以后，没记")
    for x in errs:
        print(f"✗ {x}")
    print("家里量的只记数字，不说高不高。下一步：timeline。")
    return 1 if errs and not new else (2 if errs or future else 0)

# ---------------------------------------------------------------- timeline


def _report_recs(store: dict) -> dict[str, list[dict]]:
    by: dict[str, list[dict]] = {}
    for r in store["records"]:
        if r["src"] in ("报告", "手动"):
            by.setdefault(r["item"], []).append(r)
    for v in by.values():
        v.sort(key=lambda r: r["date"])
    return by


def item_view(recs: list[dict]) -> list[dict]:
    """每次：状态、和上次比；最后一次加上连续几次。"""
    out, prev, states = [], None, []
    for r in recs:
        st = hc.state(r)
        states.append(st)
        out.append({**r, "state": st, "cmp": hc.compare(prev, r), "streak": hc.streak(states)})
        prev = r
    return out


def _group_order(lib: hc.Lib) -> dict[str, int]:
    order: dict[str, int] = {}
    for i in lib.items:
        order.setdefault(i["group"], len(order))
    return order


def _span(xs) -> str:
    return _g(min(xs)) if min(xs) == max(xs) else f"{_g(min(xs))}～{_g(max(xs))}"


def home_summary(store: dict, since: _dt.date | None = None) -> list[str]:
    L = []
    recs = [r for r in store["records"] if r["src"] == "家测" and (not since or r["date"] >= since.isoformat())]
    if not recs:
        return L
    bp = [r for r in recs if r["item"] == "血压"]
    if bp:
        s, d = [r["sys"] for r in bp], [r["dia"] for r in bp]
        pl = [r["pulse"] for r in bp if r.get("pulse")]
        L.append(f"- 血压：{bp[0]['date']} 到 {bp[-1]['date']} 量了 {len(bp)} 次；高压 {_span(s)}，"
                 f"低压 {_span(d)} mmHg" + (f"；脉搏 {_span(pl)} 次/分" if pl else ""))
    for item, unit in (("血糖", "mmol/L"), ("体温", "℃"), ("体重", "kg"), ("脉搏", "次/分")):
        rs = [r for r in recs if r["item"] == item]
        if not rs:
            continue
        if item == "血糖":
            for w in dict.fromkeys(r.get("when") or "没写" for r in rs):
                xs = [r["num"] for r in rs if (r.get("when") or "没写") == w]
                L.append(f"- 血糖（{w}）：量了 {len(xs)} 次，{_span(xs)} {unit}")
        elif item == "体重":
            L.append(f"- 体重：{rs[0]['date']} {rs[0]['value']} kg" + (f" → {rs[-1]['date']} {rs[-1]['value']} kg" if len(rs) > 1 else ""))
        else:
            xs = [r["num"] for r in rs]
            L.append(f"- {item}：量了 {len(xs)} 次，{_span(xs)} {unit}")
    return L


def _what(lib: hc.Lib, name: str) -> str:
    it = lib.item(name)
    return it["what"] if it else "这项请问医生。"


def dept_lines(lib: hc.Lib, flagged: list[dict]) -> list[str]:
    L = [lib.ask_first]
    by: dict[str, list[str]] = {}
    for r in flagged:
        if r.get("group"):
            by.setdefault(r["group"], []).append(r["item"])
    for g, items in by.items():
        ds = lib.depts.get(g) or []
        names = "、".join(dict.fromkeys(items))
        g_s = g if names == g else f"{g}（{names}）"
        if g in lib.dept_note:
            L.append(f"- {g_s}：{lib.dept_note[g]}")
        elif ds:
            L.append(f"- {g_s}：可以挂{'或'.join(ds)}")
    other = [r["item"] for r in flagged if not r.get("group")]
    if other:
        L.append(f"- {'、'.join(dict.fromkeys(other))}：项目库里没有，挂哪个科请问导诊台")
    L.append("具体挂哪个科以医院导诊台为准；急的直接去急诊。")
    return L


def cmd_timeline(a) -> int:
    folder = person_dir(a.folder)
    who = load_person(folder)["name"]
    store = load_recs(folder)
    lib = hc.Lib()
    by = _report_recs(store)
    home = [r for r in store["records"] if r["src"] == "家测"]
    if not by and not home and not any(f["conclusions"] for f in store["files"]):
        raise UserError("还没有记录：先 read 读报告，或 add 记家里量的")
    order = _group_order(lib)
    views = {k: item_view(v) for k, v in by.items()}
    keys = sorted(views, key=lambda k: (order.get(views[k][-1].get("group") or "", 99), k))
    flagged = [views[k][-1] for k in keys if hc.out_of_range(views[k][-1]["state"])]
    L = [f"# {who}的指标时间线", ""]
    if any(f["critical"] for f in store["files"]):
        L += [f"**⚠ {CRIT}**", ""]
    L += ["超没超出只按每份报告自己写的参考范围（各家医院的参考范围不一样）；家里量的只列数字。"
          "要不要紧、要不要复查、为什么会这样，都请问医生。", ""]
    L += ["## 最近一次超出报告参考范围的", ""]
    if flagged:
        L += _table(["项目", "日期", "结果", "单位", "报告的参考范围", "和报告的参考范围比", "和上次比", "连续"],
                    [[r["item"], r["date"], _val(r) + (f" {r['flag']}" if r.get("flag") else ""), r.get("unit") or "", r.get("ref") or "",
                      r["state"], r["cmp"], r["streak"]] for r in flagged]) + [""]
        L += ["### 这几项是什么", ""] + [f"- **{r['item']}**：{_what(lib, r['item'])}" for r in flagged] + [""]
        L += ["### 可以挂哪个科（参考）", ""] + dept_lines(lib, flagged) + [""]
    else:
        L += ["最近一次的结果都没有超出报告的参考范围（报告上没写参考范围的除外，见下表）。" if keys else
              "还没有读报告（只有家里量的）。有化验单、检查报告的，用 read 读进来。", ""]
    if keys:
        L += ["## 全部指标", ""]
        rows = []
        for k in keys:
            for r in views[k]:
                rows.append([r["item"], r["date"], _val(r) + (f" {r['flag']}" if r.get("flag") else ""), r.get("unit") or "",
                             r.get("ref") or "", r["state"], r["cmp"], r.get("file") or ""])
        L += _table(["项目", "日期", "结果", "单位", "报告的参考范围", "和报告的参考范围比", "和上次比", "出处"], rows) + [""]
    concs = [(f, c) for f in store["files"] for c in f["conclusions"]]
    if concs:
        L += ["## 检查结论（照报告原文抄，不解释）", ""]
        for f, c in sorted(concs, key=lambda x: x[1]["date"]):
            L += [f"- {c['date']} {c['title']}（{f['label']}）：「{c['text'].replace(chr(10), ' ')}」"]
        L += [""]
    hs = home_summary(store)
    if hs:
        L += ["## 家里量的（只列数字）", ""] + hs + [""]
        L += _table(["日期", "时间", "项目", "结果", "单位", "什么时候量的"],
                    [[r["date"], r.get("time") or "", r["item"], r["value"] + (f"，脉搏 {_g(r['pulse'])}" if r.get("pulse") else ""),
                      r.get("unit") or "", r.get("when") or ""] for r in home]) + [""]
    L += ["---", disclaimer()]
    (folder / TL_MD).write_text("\n".join(L) + "\n", encoding="utf-8")
    _tl_xlsx(folder / TL_XLSX, who, keys, views, home, concs)
    panels = trend_panels(lib, keys, views, home)
    import health_media as hm
    n = hm.trend_png(panels, folder / TREND_PNG)
    if not n and (folder / TREND_PNG).exists():
        (folder / TREND_PNG).unlink()
    if any(f["critical"] for f in store["files"]):
        print("⚠ " + CRIT)
    print(f"{len(keys)} 项指标，最近一次超出报告参考范围的 {len(flagged)} 项" +
          (f"：{'、'.join(r['item'] for r in flagged)}" if flagged else "") + (f"；家里量的 {len(home)} 条" if home else ""))
    print(f"写好了 {folder / TL_MD}、{TL_XLSX}" + (f"、{TREND_PNG}（{n} 张小图）" if n else "（有 2 次以上的才画趋势图，这次没有）"))
    print(f"下一步：AI 读 {TL_MD}；要问医生的问题写成 问医生的问题.md，用 zy_life.py check --domain medical --source {READ_MD} 核对后，"
          "visit --questions 放进一页纸。")
    return 0


def _en(lib: hc.Lib, name: str, i: int) -> str:
    it = lib.item(name)
    if it:
        for a in it["aliases"]:
            if re.fullmatch(r"[A-Za-z0-9\-%#()+.]+", a):
                return a
    return f"Item {i}"


def trend_panels(lib: hc.Lib, keys, views, home) -> list[dict]:
    panels = []
    for i, k in enumerate(keys, 1):
        v = views[k]
        last = v[-1]
        pts = [(_dt.date.fromisoformat(r["date"]), float(r["value"])) for r in v
               if r.get("unit") == last.get("unit") and hc._NUM.match(str(r["value"])) and not hc._NUM.match(str(r["value"]))[1]]
        if len(pts) < 2:
            continue
        lo, hi = hc.parse_ref(last.get("ref") or "")
        unit = last.get("unit") or ""
        panels.append({"title": f"{k}（{unit}）　浅绿：最近一份报告的参考范围" if (lo is not None or hi is not None) else f"{k}（{unit}）",
                       "title_en": f"{_en(lib, k, i)} ({unit})", "series": [(k, pts)], "band": (lo, hi),
                       "flag": hc.out_of_range(last["state"])})
    panels.sort(key=lambda p: not p["flag"])
    panels = panels[:8]
    bp = [r for r in home if r["item"] == "血压"]

    def dt(r):
        return _dt.date.fromisoformat(r["date"])
    if len(bp) >= 2:
        panels.append({"title": "家里量的血压（mmHg）", "title_en": "Home blood pressure (mmHg)", "names_en": ["SYS", "DIA"],
                       "series": [("高压", [(dt(r), r["sys"]) for r in bp]), ("低压", [(dt(r), r["dia"]) for r in bp])], "band": None})
    gl = [r for r in home if r["item"] == "血糖"]
    if len(gl) >= 2:
        ws = list(dict.fromkeys(r.get("when") or "没写" for r in gl))[:4]
        panels.append({"title": "家里量的血糖（mmol/L）", "title_en": "Home glucose (mmol/L)", "names_en": [f"#{j + 1}" for j in range(4)],
                       "series": [(w, [(dt(r), r["num"]) for r in gl if (r.get("when") or "没写") == w]) for w in ws], "band": None})
    for item, unit, en in (("体温", "℃", "Temperature (C)"), ("体重", "kg", "Weight (kg)")):
        rs = [r for r in home if r["item"] == item]
        if len(rs) >= 2:
            panels.append({"title": f"家里量的{item}（{unit}）", "title_en": en, "series": [(item, [(dt(r), r["num"]) for r in rs])], "band": None})
    return panels


def _tl_xlsx(out: Path, who: str, keys, views, home, concs) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "指标"
    dates = sorted({r["date"] for k in keys for r in views[k]})
    s.append(["项目", "单位（最近一次）", "报告的参考范围（最近一次）"] + dates)
    hi_fill, lo_fill, q_fill = PatternFill("solid", fgColor="FADBD8"), PatternFill("solid", fgColor="D6EAF8"), PatternFill("solid", fgColor="FCF3CF")
    for k in keys:
        v = views[k]
        by_d = {}
        for r in v:
            by_d.setdefault(r["date"], r)
        s.append([k, v[-1].get("unit") or "", v[-1].get("ref") or ""] +
                 [(by_d[d]["value"] + (f" {by_d[d]['flag']}" if by_d[d].get("flag") else "")) if d in by_d else "" for d in dates])
        row = s.max_row
        for j, d in enumerate(dates, 4):
            if d in by_d:
                st = by_d[d]["state"]
                if st == hc.HIGH:
                    s.cell(row, j).fill = hi_fill
                elif st == hc.LOW:
                    s.cell(row, j).fill = lo_fill
                elif hc.out_of_range(st):
                    s.cell(row, j).fill = q_fill
    for c in s[1]:
        c.font = Font(bold=True)
    s.column_dimensions["A"].width = 22
    s.column_dimensions["B"].width = 14
    s.column_dimensions["C"].width = 20
    s.freeze_panes = "D2"
    h = wb.create_sheet("家里量的")
    h.append(["日期", "时间", "项目", "结果", "单位", "脉搏", "什么时候量的"])
    for r in home:
        h.append([r["date"], r.get("time") or "", r["item"], r["value"], r.get("unit") or "", r.get("pulse") or "", r.get("when") or ""])
    c = wb.create_sheet("检查结论")
    c.append(["日期", "检查", "出处", "结论（照报告原文）"])
    for f, x in concs:
        c.append([x["date"], x["title"], f["label"], x["text"]])
        c.cell(c.max_row, 4).alignment = Alignment(wrap_text=True)
    c.column_dimensions["D"].width = 90
    n = wb.create_sheet("说明")
    for line in ("红色：高于这份报告自己写的参考范围；蓝色：低于；黄色：和报告的参考结果不同，或报告标了箭头但没写参考范围。",
                 "参考范围一律用每份报告自己写的；各家医院不一样，不同报告之间的参考范围不同的不直接比。",
                 "家里量的只记数字，不标高低。", "要不要紧、要不要复查、为什么会这样，请问医生。", disclaimer()):
        n.append([line])
    n.column_dimensions["A"].width = 110
    wb.save(out)

# ---------------------------------------------------------------- meds


def load_meds(folder: Path) -> list[dict]:
    p = folder / MEDS_JSON
    if not p.exists():
        return []
    d = read_json(p, MEDS_JSON)
    if not isinstance(d, dict) or not isinstance(d.get("meds"), list):
        raise UserError(f"{p} 是本工具自己的记录，被改成了别的内容；把它挪走后重新 meds（要导入的药存成别的名字，例如 用药.json）")
    return d["meds"]


def save_meds(folder: Path, meds: list[dict]) -> None:
    write_json(folder / MEDS_JSON, {"note": "在吃的药：药名、每次多少、什么时候、饭前饭后、开始和停药日期，都照药盒或医嘱抄。本工具不算药量、不改。",
                                    "meds": meds})


_MED_KEYS = {"name": ("name", "药名", "药"), "each": ("each", "每次", "用量", "一次"), "times": ("times", "时间", "什么时候", "次数"),
             "meal": ("meal", "饭前饭后"), "start": ("start", "开始", "开始日期"), "until": ("until", "停", "停药", "停药日期", "吃到"),
             "note": ("note", "备注")}


def _med(e: dict, today: _dt.date) -> dict:
    g = {k: next((e[x] for x in names if e.get(x) not in (None, "")), None) for k, names in _MED_KEYS.items()}
    name = str(g["name"] or "").strip()
    if not name:
        raise UserError("没写药名")
    meal = str(g["meal"] or "").strip()
    if meal and meal not in hc.MEALS:
        raise UserError(f"「{name}」饭前饭后「{meal}」看不懂：写 {'、'.join(hc.MEALS)} 之一")
    times = g["times"]
    times = hc.parse_times("、".join(times) if isinstance(times, list) else times)
    start = pdate(g["start"], f"「{name}」开始日期").isoformat() if g["start"] else ""
    until = pdate(g["until"], f"「{name}」停药日期").isoformat() if g["until"] else ""
    if start and until and until < start:
        raise UserError(f"「{name}」停药日期比开始日期还早")
    each = str(g["each"] or "").strip()
    return {"name": name, "each": each, "times": times, "meal": meal, "start": start, "until": until, "note": str(g["note"] or "").strip()}


def dup_warnings(meds: list[dict]) -> list[str]:
    out = []
    for i, a in enumerate(meds):
        for b in meds[i + 1:]:
            if hc.same_drug(a["name"], b["name"]):
                out.append(f"「{a['name']}」和「{b['name']}」看起来是同一种药记了两条，请核对是不是重复（早晚用量不同的可以不管）")
    return out


def cmd_meds(a) -> int:
    folder = person_dir(a.folder)
    who = load_person(folder)["name"]
    today = today_of(a)
    meds = load_meds(folder)
    changed = []
    if a.remove:
        n = len(meds)
        meds = [m for m in meds if m["name"] != a.remove.strip()]
        if len(meds) == n:
            raise UserError(f"清单里没有「{a.remove}」：药名要和清单里写的一样")
        changed.append(f"删了「{a.remove}」")
    if a.stop:
        d = pdate(a.date, "--date") if a.date else today
        hit = [m for m in meds if m["name"] == a.stop.strip()]
        if not hit:
            raise UserError(f"清单里没有「{a.stop}」：药名要和清单里写的一样")
        for m in hit:
            m["until"] = d.isoformat()
        changed.append(f"「{a.stop}」记成 {d} 停了（照医生说的记，本工具不建议停药）")
    entries = []
    if a.from_:
        data = read_json(a.from_, "用药文件")
        data = data.get("meds") if isinstance(data, dict) else data
        if not isinstance(data, list):
            raise UserError("--from 的文件要是一个列表，每种药一个 {…}（见 references/记录怎么写.md）")
        entries = [e for e in data if isinstance(e, dict)]
    if a.add:
        entries.append({"name": a.add, "each": a.each, "times": a.times, "meal": a.meal, "start": a.start, "until": a.until, "note": a.note})
    if entries:
        new = [_med(e, today) for e in entries]
        names_in = [m["name"] for m in new]
        for m in new:
            old = [i for i, x in enumerate(meds) if x["name"] == m["name"]]
            if old and names_in.count(m["name"]) == 1:
                meds[old[0]] = m
                changed.append(f"更新了「{m['name']}」")
            else:
                meds.append(m)
                changed.append(f"加了「{m['name']}」")
    if not meds:
        raise UserError("还没有药：用 --add 药名 --each 1片 --times 早,晚 --meal 饭后，或 --from 用药.json")
    save_meds(folder, meds)
    active = [m for m in meds if not m.get("until") or m["until"] >= today.isoformat()]
    stopped = [m for m in meds if m not in active]
    dups = dup_warnings(active)
    import health_media as hm
    L = [f"# {who}的用药清单", "", f"整理日期 {today}。药名、每次多少、什么时候吃都照药盒或医嘱抄；本清单不算药量，不查药和药之间的影响，"
         "不建议停药、换药。有疑问问医生或药师。", ""]
    for x in dups:
        L += [f"⚠ {x}", ""]
    L += ["## 现在吃的", ""]
    L += _table(["药名", "每次", "什么时候", "饭前饭后", "开始", "停药日", "备注"],
                [[m["name"], hm._each(m), hm._when(m), m.get("meal") or "", m.get("start") or "", m.get("until") or "", m.get("note") or ""]
                 for m in active]) + [""]
    if stopped:
        L += ["## 停了的", ""] + _table(["药名", "每次", "停药日"], [[m["name"], hm._each(m), m["until"]] for m in stopped]) + [""]
    L += ["---", disclaimer()]
    (folder / MEDS_MD).write_text("\n".join(L) + "\n", encoding="utf-8")
    import openpyxl
    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "用药清单"
    s.append(["药名", "每次", "什么时候", "饭前饭后", "开始", "停药日", "备注"])
    for m in active + stopped:
        s.append([m["name"], hm._each(m), hm._when(m), m.get("meal") or "", m.get("start") or "", m.get("until") or "", m.get("note") or ""])
    s.append([])
    s.append(["照药盒或医嘱抄；本表不算药量，不建议停药、换药，有疑问问医生或药师。"])
    for col, w in zip("ABCDEFG", (24, 22, 22, 10, 12, 12, 24)):
        s.column_dimensions[col].width = w
    wb.save(folder / MEDS_XLSX)
    start = pdate(a.week, "--week") if a.week else today
    hm.meds_docx(active, folder / MEDS_DOCX, who, start)
    n = hm.meds_ics(active, folder / MEDS_ICS, who, today)
    for x in changed:
        print(x)
    print(f"现在吃的 {len(active)} 种" + (f"，停了的 {len(stopped)} 种" if stopped else "") + f"；吃药提醒 {n} 个（每天重复，到停药日为止）")
    for m in active:
        if not m.get("each") or not m.get("times"):
            print(f"⚠ 「{m['name']}」没写{'每次多少' if not m.get('each') else '什么时候吃'}：标了「照医嘱或药盒，问医生或药师」，不替用户填")
    for x in dups:
        print(f"⚠ {x}")
    print(f"写好了 {folder / MEDS_MD}、{MEDS_XLSX}、{MEDS_DOCX}（一周打勾表）、{MEDS_ICS}（手机日历导入）")
    return 2 if dups else 0

# ---------------------------------------------------------------- visit


_SHORT = {hc.HIGH: "高于", hc.LOW: "低于", hc.IN: "在范围内", hc.QDIFF: "和参考结果不同", hc.QSAME: "和参考结果一样"}


def cmd_visit(a) -> int:
    import zy_life as zl
    folder = person_dir(a.folder)
    per = load_person(folder)
    today = today_of(a)
    store = load_recs(folder)
    lib = hc.Lib()
    qs = []
    if a.questions:
        qp = Path(a.questions).expanduser()
        if not qp.is_file():
            raise UserError(f"找不到问题文件：{qp}")
        qtext = zl_text(qp)
        src = (folder / READ_MD).read_text(encoding="utf-8") if (folder / READ_MD).exists() else ""
        issues = zl.check_text(qtext, ["medical"], source=src)
        if issues:
            print(f"✗ {qp.name} 没过核对，先改：")
            for i in issues:
                print(f"  第 {i.line} 行「{i.snippet}」：{i.why}。{i.fix}")
            return 2
        for ln in qtext.splitlines():
            m = re.match(r"^\s*(?:\d+[.、)]|[-*•])\s*(.+)$", ln)
            if m and not any(s in m[1] for s in zl.DISCLAIMER.values()):
                qs.append(m[1].strip())
    by = _report_recs(store)
    last_d = max([r["date"] for v in by.values() for r in v] or [today.isoformat()])
    since = pdate(a.since, "--since") if a.since else _dt.date.fromisoformat(last_d) - _dt.timedelta(365)
    views = {k: item_view(v) for k, v in by.items()}
    order = _group_order(lib)
    flagged = []          # (最近一次, 这段时间的几次)
    for k, v in views.items():
        recent = [r for r in v if r["date"] >= since.isoformat()]
        if recent and any(hc.out_of_range(r["state"]) for r in recent):
            flagged.append((recent[-1], recent))
    flagged.sort(key=lambda x: (order.get(x[0].get("group") or "", 99), x[0]["item"]))
    age = today.year - int(per["born"])
    L = [f"# 带给医生的一页纸" + (f"（{a.dept}）" if a.dept else ""), "",
         f"**基本情况**：{per['sex']}，{age} 岁（{per['born']} 年出生）；过敏：{'、'.join(per.get('allergy') or []) or '没写'}；"
         f"医生说过的病：{'、'.join(per.get('known') or []) or '没写'}", ""]
    if any(f["critical"] for f in store["files"]):
        L += [f"**⚠ {CRIT}**", ""]
    if a.say:
        L += ["## 这次想说的", "", a.say.strip(), ""]
    if flagged:
        L += [f"## {since} 以来超出报告参考范围的指标", ""]
        L += _table(["项目", "单位", "报告的参考范围（最近一次）", "这段时间的结果", "最近一次和报告的参考范围比"],
                    [[r["item"], r.get("unit") or "", r.get("ref") or "",
                      "；".join(f"{x['date']} {_val(x)}{x.get('flag') or ''}" + (f" {x['unit']}" if x.get("unit") != r.get("unit") else "")
                               for x in rs[-4:]),
                      _SHORT.get(r["state"], r["state"]) + (f"，{r['streak'].replace('报告的参考范围', '')}" if r["streak"] else "")]
                     for r, rs in flagged[:12]]) + [""]
        if len(flagged) > 12:
            L += [f"还有 {len(flagged) - 12} 项见 {TL_MD}。", ""]
    hs = home_summary(store, today - _dt.timedelta(14))
    if hs:
        L += ["## 家里量的（近 2 周）", ""] + hs + [""]
    concs = sorted([(f, c) for f in store["files"] for c in f["conclusions"] if c["date"] >= since.isoformat()],
                   key=lambda x: x[1]["date"], reverse=True)
    if concs:
        L += ["## 检查结论（报告原文）", ""]
        for f, c in concs[:3]:
            L += [f"- {c['date']} {c['title']}：「{c['text'].replace(chr(10), ' ')}」"]
        if len(concs) > 3:
            L += [f"- 还有 {len(concs) - 3} 份见 {TL_MD}"]
        L += [""]
    meds = [m for m in load_meds(folder) if not m.get("until") or m["until"] >= today.isoformat()]
    if meds:
        import health_media as hm
        L += ["## 现在吃的药（照药盒或医嘱抄）", ""]
        L += [f"- {m['name']}：{m.get('each') or '用量没写'}，{hm._when(m) if m.get('times') else '时间没写'}"
              + (f"，{m['meal']}" if m.get("meal") else "") for m in meds[:10]] + [""]
    if qs:
        L += ["## 想问医生的", ""] + [f"{i}. {q}" for i, q in enumerate(qs[:8], 1)] + [""]
    L += [f">> 整理日期 {today}。指标和检查结论照报告抄，用药照药盒或医嘱抄；以医生的判断为准。"]
    md = "\n".join(L) + "\n"
    (folder / VISIT_MD).write_text(md, encoding="utf-8")
    import health_media as hm
    import zy_docx
    zy_docx.md_to_docx(md, folder / VISIT_DOCX, "resume")
    hm.compact_docx(folder / VISIT_DOCX)
    print(f"写好了 {folder / VISIT_MD}、{VISIT_DOCX}：超出参考范围的 {len(flagged)} 项" + (f"，检查结论 {len(concs)} 段" if concs else "")
          + (f"，在吃的药 {len(meds)} 种" if meds else "") + (f"，问题 {len(qs)} 个" if qs else "，没放问题（写好问医生的问题.md 后加 --questions）"))
    if len(qs) > 8:
        print(f"⚠ 问题有 {len(qs)} 个，一页纸只放前 8 个：挑最想问的放前面")
    print("打印一页 A4 带去就诊；要改哪里就改源头（read、add、meds）再跑 visit。")
    return 0

# ---------------------------------------------------------------- doctor、入口


def cmd_doctor(_a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, why in (("pypdfium2", "读文字版 PDF"), ("openpyxl", "Excel 表"), ("docx", "Word"), ("PIL", "趋势图、照片")):
        try:
            m = __import__(mod)
            print(f"  ✓ {mod} {getattr(m, '__version__', '')}（{why}）")
        except ImportError:
            ok = False
            print(f"  ✗ 缺 {mod}（{why}）：重新运行一次 <运行> 会自动安装 requirements.txt 里的包")
    import health_media as hm
    print("  ✓ 趋势图有中文字体" if hm._cjk_font(20) else "  ⚠ 没找到中文字体：趋势图上的标题改用英文，其他照常")
    try:
        print(f"  ✓ indicators.json（{len(hc.Lib().items)} 项）")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"  ✗ indicators.json 读不了（{type(e).__name__}）")
    print("读文字版 PDF、表格、出时间线、用药表、一页纸都在本机做，不扣费；只有照片和扫描页要上传识别（先问用户，约 ¥0.01～¥0.03 一张）。")
    print("全部就绪" if ok else "有缺的，见上面的 ✗")
    return 0 if ok else 1


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="看病前准备", formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("new", help="建这个人的文件夹")
    p.add_argument("name", help="称呼：妈妈、爸爸、自己")
    p.add_argument("--born", required=True, help="出生年，例如 1962")
    p.add_argument("--sex", required=True)
    p.add_argument("--allergy", help="过敏的药或东西，逗号分隔")
    p.add_argument("--known", help="医生说过的病（照病历抄），逗号分隔")
    p.add_argument("--dir", default=".")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("read", help="读化验单、检查报告")
    p.add_argument("folder")
    p.add_argument("paths", nargs="+")
    p.add_argument("--date", help="报告上没认出日期时用这个")
    p.add_argument("--confirm", action="store_true", help="用户同意上传照片识别、同意费用后再加")
    p.add_argument("--no-ocr", action="store_true", help="照片和扫描页不识别")
    p = sub.add_parser("add", help="手动记一项，或记家里量的")
    p.add_argument("folder")
    p.add_argument("--date")
    p.add_argument("--time", help="几点量的，07:30")
    p.add_argument("--item")
    p.add_argument("--value")
    p.add_argument("--unit")
    p.add_argument("--ref", help="报告上写的参考范围")
    p.add_argument("--flag", help="报告上印的 ↑ 或 ↓")
    p.add_argument("--bp", help="血压 高压/低压，145/92")
    p.add_argument("--pulse")
    p.add_argument("--glucose", help="血糖，mmol/L")
    p.add_argument("--when", help="血糖什么时候量的：" + "、".join(WHEN))
    p.add_argument("--temp", help="体温，℃")
    p.add_argument("--weight", help="体重，kg（写 120斤 也行）")
    p.add_argument("--from", dest="from_", help="一次记多条：JSON 列表")
    p.add_argument("--remove", help="删掉这一天手动记的和家里量的")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("timeline", help="指标时间线和趋势图")
    p.add_argument("folder")
    p = sub.add_parser("meds", help="用药清单和吃药提醒")
    p.add_argument("folder")
    p.add_argument("--add", help="药名，照药盒写")
    p.add_argument("--each", help="每次多少，照药盒或医嘱写，例如 1片")
    p.add_argument("--times", help="什么时候吃：早,晚 或 一天2次 或 08:00,20:00")
    p.add_argument("--meal", help="、".join(hc.MEALS))
    p.add_argument("--start")
    p.add_argument("--until", help="医生说吃到哪天")
    p.add_argument("--note")
    p.add_argument("--from", dest="from_", help="一次记多种：JSON 列表")
    p.add_argument("--stop", help="医生让停的药：记停药日（默认今天，或 --date）")
    p.add_argument("--date")
    p.add_argument("--remove", help="记错了，从清单里删掉")
    p.add_argument("--week", help="打勾表从哪天开始，默认今天")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("visit", help="带给医生的一页纸")
    p.add_argument("folder")
    p.add_argument("--dept", help="挂的科")
    p.add_argument("--since", help="列这天以来的指标，默认最近一份报告往前一年")
    p.add_argument("--say", help="这次想跟医生说的：用户自己的话，照抄")
    p.add_argument("--questions", help="问医生的问题.md（先过 check）")
    p.add_argument("--today", help=argparse.SUPPRESS)
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    try:
        return {"new": cmd_new, "read": cmd_read, "add": cmd_add, "timeline": cmd_timeline, "meds": cmd_meds, "visit": cmd_visit,
                "doctor": cmd_doctor}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 1
    except Exception as e:  # noqa: BLE001
        import zy_qread as qr
        if isinstance(e, qr.ReadError):
            print(f"✗ {e}")
            return 1
        raise


if __name__ == "__main__":
    sys.exit(main())
