"""旧文挖掘各命令共用的位置、读写和本人标记。"""
from __future__ import annotations

import datetime as dt
import json
import re
import shutil
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402

MINE_DIR = "情节库"
TEXT_DIR = "原文"
CORPUS = "corpus.jsonl"
GRADES = "grades.jsonl"
XLSX = "情节库.xlsx"
HTML = "情节库.html"
SERIES_DIR = "连载"
OUTLINE = "提纲.json"
BAK_DIR = "备份"
CST = dt.timezone(dt.timedelta(hours=8))
GRADES_OK = ("A", "B", "C")
DROP = "不用"
RISK = re.compile(r"跳楼|轻生|自杀|自残|割腕|猝死|抑郁症|抑郁|病危|去世|过世|离世|流产|癌")


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def now() -> dt.datetime:
    return dt.datetime.now(CST)


def mine_dir(ws: Path) -> Path:
    return ws / MINE_DIR


def openpyxl():
    try:
        import openpyxl as ox
    except ImportError:
        raise zm.UserError("缺少 openpyxl：请用 SKILL.md 里写的 zhiyan_env.mjs run 命令运行（会自动装好）") from None
    return ox


def read_jsonl(p: Path) -> list[dict]:
    if not p.exists():
        return []
    out = []
    for ln in p.read_text(encoding="utf-8").splitlines():
        ln = ln.strip()
        if not ln:
            continue
        try:
            out.append(json.loads(ln))
        except ValueError:
            continue  # 上次写到一半断掉的行
    return out


def append_jsonl(p: Path, rec: dict) -> None:
    with p.open("a", encoding="utf-8") as f:
        f.write(json.dumps(rec, ensure_ascii=False) + "\n")


def write_jsonl(p: Path, recs: list[dict]) -> None:
    tmp = p.with_suffix(".part")
    tmp.write_text("".join(json.dumps(r, ensure_ascii=False) + "\n" for r in recs), encoding="utf-8")
    tmp.replace(p)


def corpus(ws: Path) -> list[dict]:
    return read_jsonl(mine_dir(ws) / CORPUS)


def text_of(ws: Path, item: dict) -> str:
    p = mine_dir(ws) / TEXT_DIR / item["file"]
    if not p.exists():
        raise zm.UserError(f"原文副本不见了：{p}。重新 import 一次原来的文件夹")
    t = p.read_text(encoding="utf-8")
    return t.split("-->", 1)[1].lstrip() if t.startswith("<!--") else t


def grades(ws: Path) -> dict[str, dict]:
    """每篇最后一次成功的定级。"""
    out = {}
    for r in read_jsonl(mine_dir(ws) / GRADES):
        if r.get("id") and r.get("grade") in GRADES_OK:
            out[r["id"]] = r
    return out


def profile_text(ws: Path) -> str:
    p = zm.profile_dir(ws) / "profile.md"
    return zm.strip_comments(p.read_text(encoding="utf-8")) if p.exists() else ""


def core_views(ws: Path) -> list[str]:
    sec = zm.find_section(zm.sections(profile_text(ws)), "核心观点")
    return [v for v in zm.bullet_items(sec) if "待填写" not in v]


def directions(ws: Path) -> list[str]:
    sec = zm.find_section(zm.sections(profile_text(ws)), "内容方向")
    out = []
    for it in zm.label_items(sec, "主要写"):
        out += [x.strip().strip("「」“”\"") for x in re.split(r"[、，,；;]", it) if x.strip().strip("「」“”\"")]
    return list(dict.fromkeys(out))


def limit_terms(ws: Path) -> list[str]:
    terms = []
    for it in ck.profile_limits(zm.profile_dir(ws)):
        for t in re.split(r"[、，,；;/]|以及|和", it):
            t = re.sub(r"^(如|比如|例如)", "", t.strip().strip("「」“”\"'"))
            if len(zm.canon(t)) >= 3 and "待填写" not in t:
                terms.append(t)
    return list(dict.fromkeys(terms))


def marks(ws: Path) -> dict[str, dict]:
    """本人在 情节库.xlsx 里改的「本人定级」「本人备注」：编号 → {定级, 备注}。没有表或打不开就当没改。"""
    p = mine_dir(ws) / XLSX
    if not p.exists():
        return {}
    try:
        ox = openpyxl()
        wb = ox.load_workbook(p, read_only=True)
    except Exception:  # noqa: BLE001  正在 Excel 里开着也能读；读不了就当没改
        return {}
    out = {}
    try:
        sh = wb["情节库"]
        rows = sh.iter_rows(values_only=True)
        head = [str(x or "").strip() for x in next(rows, [])]
        ix = {k: head.index(k) for k in ("编号", "本人定级", "本人备注") if k in head}
        if "编号" not in ix:
            return {}
        for r in rows:
            code = str(r[ix["编号"]] or "").strip()
            if not code:
                continue
            g = str(r[ix["本人定级"]] or "").strip().upper() if "本人定级" in ix else ""
            g = DROP if g in (DROP, "不要", "删", "删除", "X") else g
            note = str(r[ix["本人备注"]] or "").strip() if "本人备注" in ix else ""
            if g or note:
                out[code] = {"定级": g if g in GRADES_OK + (DROP,) else "", "备注": note}
    except (KeyError, StopIteration):
        return {}
    finally:
        wb.close()
    return out


def effective(rec: dict, mk: dict[str, dict]) -> str:
    m = mk.get(rec["id"]) or {}
    return m.get("定级") or rec["grade"]


def backup(p: Path, keep: int = 10) -> None:
    if not p.exists():
        return
    bak = p.parent / BAK_DIR
    bak.mkdir(exist_ok=True)
    shutil.copy2(p, bak / f"{p.stem}-{now().strftime('%Y%m%d-%H%M%S')}{p.suffix}")
    for old in sorted(bak.glob(f"{p.stem}-*{p.suffix}"))[:-keep]:
        old.unlink(missing_ok=True)
