"""质性编码：访谈稿或问卷开放题 → 逐段编码（引文带段号 / 行号）→ 逐条核对 → 编码表、编码手册、主题归纳。

  extract  读访谈稿（文件夹）或问卷（xlsx / csv），按段 / 行编号，检查个人信息，生成空白编码文件
  find     按关键词在原文里找段落 / 回答
  check    核对：引文是否逐字在标注的段、编码是否都在编码手册里、问卷是否每条都编了
  build    生成质性编码表.xlsx、主题归纳.md
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import qc_report as report  # noqa: E402
import zy_privacy as zp  # noqa: E402
from qc_check import (PENDING, check_batch, check_doc, load_codebook, load_json,  # noqa: E402
                      unused_codes)
from qc_read import (UserError, guess_text_column, label_speakers, letter, md5_of, pick_column,  # noqa: E402
                     pii_scan, read_paragraphs, read_table, scan_folder)
from quote_check import canon  # noqa: E402

SETTINGS = "设置.json"
CODEBOOK = "编码手册.json"
TODO = "进度.md"
PRIVACY = "隐私检查.md"
BATCH = 150


def _cmd(*parts):
    sk = str(HERE.parent)
    tail = " ".join(f'"{p}"' for p in parts)
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/qual_coding.py" {tail}'


def nkey(x: str):
    m = re.match(r"([^\d]*)(\d+)", x)
    return (m.group(1), int(m.group(2))) if m else (x, 0)


def blank_codebook(question: str) -> dict:
    return {
        "研究问题": question,
        "主题": [],
        "编码": [],
    }


# ---------- 结果目录 ----------

class Workspace:
    def __init__(self, out: Path):
        self.out = out
        self.cache = out / ".cache"
        self.code_dir = out / "编码"
        path = out / SETTINGS
        if path.exists():
            d, err = load_json(path)
            if d is None:
                raise UserError(f"{path} {err}")
            self.settings = d
        else:
            self.settings = {}

    @classmethod
    def open(cls, out: str) -> "Workspace":
        p = Path(out).expanduser().resolve()
        if not (p / SETTINGS).exists():
            raise UserError(f"{p} 不是质性编码的结果目录（里面没有 {SETTINGS}）。请先运行 extract：\n  {_cmd('extract', '<访谈稿文件夹或问卷文件>')}")
        return cls(p)

    @property
    def mode(self) -> str:
        return self.settings.get("模式", "访谈")

    def save(self):
        self.settings["更新时间"] = time.strftime("%Y-%m-%d %H:%M:%S")
        (self.out / SETTINGS).write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")

    def codebook(self):
        return load_codebook(self.out / CODEBOOK)

    # 访谈
    def docs(self) -> list[dict]:
        return sorted([d for d in self.settings.get("文档", []) if d.get("状态") == "正常"], key=lambda d: nkey(d["编号"]))

    def doc(self, did: str) -> dict:
        for d in self.docs():
            if d["编号"] == did.upper():
                return d
        raise UserError(f"没有编号为 {did} 的访谈稿。现有：{'、'.join(d['编号'] for d in self.docs())}")

    def units(self, did: str) -> list[dict]:
        return json.loads((self.cache / "units" / f"{did}.json").read_text(encoding="utf-8"))["units"]

    # 问卷
    def survey(self) -> dict:
        return json.loads((self.cache / "survey.json").read_text(encoding="utf-8"))


# ---------- extract ----------

def cmd_extract(a):
    src = Path(a.source).expanduser().resolve()
    if not src.exists():
        raise UserError(f"找不到：{src}")
    zp.require(a, [src])
    if src.is_dir():
        return extract_interviews(a, src)
    if src.suffix.lower() in (".xlsx", ".xlsm", ".csv", ".xls"):
        return extract_survey(a, src)
    if src.suffix.lower() in (".docx", ".txt", ".md"):
        raise UserError("访谈稿请放进一个文件夹（一个受访者一个文件），extract 后面写文件夹路径")
    raise UserError(f"不支持 {src.suffix} 文件。访谈稿写文件夹路径；问卷写 .xlsx 或 .csv 文件路径")


def _open_ws(a, default: Path, mode: str, src: Path) -> Workspace:
    out = Path(a.out).expanduser().resolve() if a.out else default
    out.mkdir(parents=True, exist_ok=True)
    ws = Workspace(out)
    s = ws.settings
    if s.get("来源") and Path(s["来源"]) != src:
        raise UserError(f"这个结果目录对应的是另一份材料：{s['来源']}。请用 --out 换一个结果目录")
    s["模式"], s["来源"] = mode, str(src)
    s.setdefault("创建时间", time.strftime("%Y-%m-%d %H:%M:%S"))
    if a.question:
        s["研究问题"] = a.question.strip()
    s.setdefault("研究问题", "")
    cbp = out / CODEBOOK
    if not cbp.exists():
        cbp.write_text(json.dumps(blank_codebook(s["研究问题"]), ensure_ascii=False, indent=2), encoding="utf-8")
    elif a.question:
        d, _ = load_json(cbp)
        if d is not None and not str(d.get("研究问题", "")).strip():
            d["研究问题"] = s["研究问题"]
            cbp.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding="utf-8")
    ws.code_dir.mkdir(exist_ok=True)
    (ws.cache / "units").mkdir(parents=True, exist_ok=True)
    return ws


def extract_interviews(a, folder: Path):
    ws = _open_ws(a, folder.parent / f"质性编码_{folder.name}", "访谈", folder)
    s = ws.settings
    if a.interviewer:
        s["访谈者标签"] = [x for x in re.split(r"[,，、\s]+", a.interviewer) if x]
    iv = set(s.get("访谈者标签", []))
    files, others = scan_folder(folder, [ws.out])
    if not files:
        raise UserError(f"{folder} 里没有访谈稿（.docx、.txt、.md）" + (
            "（" + "；".join(f"{r}：{w}" for r, w in others[:5]) + "）" if others else ""))
    known = s.setdefault("文档", [])
    by_rel = {d["文件"]: d for d in known}
    by_md5 = {d["md5"]: d for d in known}
    used = {d["编号"] for d in known}
    problems = [{"文件": r, "原因": w} for r, w in others]
    present, changed, privacy = set(), [], []
    seq = 1
    for f in files:
        rel = str(f.relative_to(folder))
        md5 = md5_of(f)
        d = by_rel.get(rel) or by_md5.get(md5)
        if d is None:
            stem = f.stem.strip().upper()
            did = stem if re.fullmatch(r"[A-Z]{0,3}\d{1,4}", stem) and stem not in used else ""
            while not did:
                cand = f"S{seq:02d}"
                seq += 1
                did = cand if cand not in used else ""
            used.add(did)
            d = {"编号": did, "文件": rel, "md5": md5}
            known.append(d)
        elif d["md5"] != md5 and ws.code_dir.joinpath(f"{d['编号']}.json").exists():
            changed.append(d["编号"])
        try:
            paras = read_paragraphs(f)
        except UserError as e:
            problems.append({"文件": rel, "原因": str(e)})
            d["状态"] = "读不了"
            continue
        if not paras:
            problems.append({"文件": rel, "原因": "文件是空的"})
            d["状态"] = "读不了"
            continue
        units, labels = label_speakers(paras, iv)
        d.update({"文件": rel, "md5": md5, "状态": "正常", "段数": len(units), "说话人": labels,
                  "受访者发言": sum(1 for u in units if u["角色"] == "受访者"),
                  "访谈者": sorted({u["说话人"] for u in units if u["角色"] == "访谈者"})})
        present.add(d["编号"])
        (ws.cache / "units" / f"{d['编号']}.json").write_text(
            json.dumps({"md5": md5, "units": units}, ensure_ascii=False), encoding="utf-8")
        cp = ws.code_dir / f"{d['编号']}.json"
        if not cp.exists():
            cp.write_text(json.dumps({"编号": d["编号"], "文件": rel, "片段": []}, ensure_ascii=False, indent=2),
                          encoding="utf-8")
        for u in units:
            for kind, hit in pii_scan(u["文本"]):
                privacy.append({"位置": f"{d['编号']} 第 {u['段']} 段", "类型": kind, "内容": hit})
        if rel != Path(rel).name or not re.fullmatch(r"[A-Za-z]{0,3}\d{1,4}", f.stem):
            for kind, hit in pii_scan(f.stem):
                privacy.append({"位置": f"文件名 {rel}", "类型": kind, "内容": hit})
    for d in known:
        if d["编号"] not in present and d.get("状态") == "正常":
            d["状态"] = "文件不在了"
    s["未处理"] = problems
    s["隐私提醒"] = privacy
    ws.save()
    write_privacy(ws, privacy)
    write_raw_interviews(ws)
    write_progress(ws)

    docs = ws.docs()
    nseg = sum(d["受访者发言"] for d in docs)
    print(f"结果目录：{ws.out}")
    print(f"访谈稿 {len(docs)} 份，共 {sum(d['段数'] for d in docs)} 段，其中受访者发言 {nseg} 段")
    no_iv = [d["编号"] for d in docs if d["说话人"] and not d["访谈者"]]
    no_label = [d["编号"] for d in docs if not d["说话人"]]
    labels = sorted({x for d in docs for x in d["访谈者"]})
    if labels:
        print(f"认作访谈者的说话人：{'、'.join(labels)}（这些人说的话不参与编码）")
    if no_iv:
        print(f"注意：{'、'.join(no_iv)} 认出了说话人（{'、'.join(sorted({x for d in docs if d['编号'] in no_iv for x in d['说话人']}))}），"
              f"但没认出哪位是访谈者。如果访谈者另有称呼，请加 --interviewer \"称呼\" 重新运行 extract")
    if no_label:
        print(f"注意：{'、'.join(no_label)} 没有「访谈者：」「受访者：」这样的说话人标记，全部段落都当作受访者的话。"
              f"如果其中有访谈者的提问，编码时注意别把提问当成受访者的观点")
    if changed:
        print(f"注意：{'、'.join(changed)} 的内容变了，段号已重新编排。请运行 check 核对原有编码")
    if problems:
        print(f"没有处理的文件 {len(problems)} 个：")
        for p in problems:
            print(f"  - {p['文件']}：{p['原因']}")
    _print_privacy(ws, privacy)
    if not s["研究问题"]:
        print("\n还没有填研究问题。请先问清用户的研究问题，再用 --question 重新运行 extract。")
    print(f"\n下一步：读「原文/编号.md」，先拟编码手册（{CODEBOOK}），再逐份填写「编码/编号.json」，每填完几份运行一次 check：")
    print(f"  {_cmd('check', ws.out)}")


def write_raw_interviews(ws: Workspace):
    d_raw = ws.out / "原文"
    d_raw.mkdir(exist_ok=True)
    for d in ws.docs():
        units = ws.units(d["编号"])
        lines = [f"# {d['编号']}（{d['文件']}）", "",
                 f"共 {len(units)} 段。【第 n 段｜说话人】是段号和说话人。只给受访者的话编码；访谈者的提问只用来理解上下文。",
                 "编码时「原文」要从下面逐字复制（可以只取一段中连续的一部分），「段」写对应的段号。", "", "---", ""]
        for u in units:
            tag = u["说话人"] or ("无说话人" if d["说话人"] else "")
            role = ("（不编码）" if tag == "访谈者" else "（访谈者，不编码）") if u["角色"] == "访谈者" else ""
            lines.append(f"【第 {u['段']} 段" + (f"｜{tag}{role}" if tag else "") + f"】{u['文本']}")
            lines.append("")
        (d_raw / f"{d['编号']}.md").write_text("\n".join(lines), encoding="utf-8")


def write_privacy(ws: Workspace, hits: list[dict]):
    p = ws.out / PRIVACY
    if not hits:
        p.write_text("# 隐私检查\n\n没有发现手机号、邮箱、身份证号、「X 老师」、学校或医院名称等常见个人信息。\n"
                     "程序只能认出这几类，人名、地名、具体事件等请自己再通读确认。\n", encoding="utf-8")
        return
    rows = ["# 隐私检查", "",
            f"发现 {len(hits)} 处可能的个人信息。请逐条确认：是真实信息的，在原文件里替换掉（如「王老师」→「A 老师」，"
            "「北京大学」→「某高校」），保存后重新运行 extract；不是的，可以忽略。", "",
            "程序只能认出手机号、邮箱、身份证号、「X 老师」、学校或医院名称等几类，人名、地名、具体事件等请自己再通读确认。", "",
            "| 位置 | 类型 | 内容 |", "|---|---|---|"]
    rows += [f"| {h['位置']} | {h['类型']} | {h['内容']} |" for h in hits]
    p.write_text("\n".join(rows) + "\n", encoding="utf-8")


def _print_privacy(ws: Workspace, hits: list[dict]):
    if not hits:
        print("\n隐私检查：没有发现常见的个人信息（程序只认得几类，请用户自己再确认一遍是否已脱敏）")
        return
    print(f"\n隐私检查：发现 {len(hits)} 处可能的个人信息（完整列表见 {ws.out / PRIVACY}）：")
    for h in hits[:15]:
        print(f"  - {h['位置']}｜{h['类型']}：{h['内容']}")
    if len(hits) > 15:
        print(f"  ……另有 {len(hits) - 15} 处")
    print("请先把这些告诉用户，确认是否需要脱敏。需要的，用户改好原文件后重新运行 extract；用户确认不需要再继续编码。")


def extract_survey(a, path: Path):
    ws = _open_ws(a, path.parent / f"质性编码_{path.stem}", "问卷", path)
    s = ws.settings
    head, rows = read_table(path, a.sheet)
    col = pick_column(head, rows, a.column, "开放题列")
    if col < 0:
        cands = guess_text_column(head, rows)
        if len(cands) != 1:
            raise UserError("请用 --column 指定开放题是哪一列（写列名或列字母）。表头有：\n" + "\n".join(
                f"  {letter(i)} 列「{h}」" + ("　← 像是文字回答" if i in cands else "") for i, h in enumerate(head)))
        col = cands[0]
    gcol = pick_column(head, rows, a.group, "分组列") if a.group else -1
    icol = pick_column(head, rows, a.id, "编号列") if a.id else next(
        (i for i, h in enumerate(head) if re.search(r"编号|序号|^id$|ID", h) and i != col), -1)
    md5 = md5_of(path)
    sv = s.get("问卷") or {}
    if sv and (sv.get("md5") != md5 or sv.get("列") != col) and any(
            (load_json(p)[0] or {}).get("编码") and any((load_json(p)[0] or {}).get("编码", {}).values())
            for p in ws.code_dir.glob("*.json")):
        raise UserError("问卷文件或开放题列变了，已有的编码对不上了。请用 --out 换一个新的结果目录重新开始")

    def cell(r, j):
        return str(r[j]).strip() if 0 <= j < len(r) and r[j] is not None else ""

    data, blank = [], 0
    for rn, r in rows:
        t = cell(r, col)
        if not t:
            blank += 1
            continue
        data.append({"行": rn, "编号": cell(r, icol), "分组": cell(r, gcol), "文本": t})
    if not data:
        raise UserError(f"「{head[col]}」这一列没有回答")
    first: dict[str, int] = {}
    same: dict[int, list[int]] = {}
    for x in data:
        k = canon(x["文本"]) or x["文本"]
        if k in first:
            x["同"] = first[k]
            same[first[k]].append(x["行"])
        else:
            first[k] = x["行"]
            same[x["行"]] = []
    uniq = [x for x in data if "同" not in x]
    size = a.batch or BATCH
    batches = [{"批次": f"批{i // size + 1:02d}", "行": [x["行"] for x in uniq[i:i + size]]}
               for i in range(0, len(uniq), size)]
    (ws.cache / "survey.json").write_text(json.dumps({"md5": md5, "rows": data}, ensure_ascii=False), encoding="utf-8")
    s["问卷"] = {"文件": path.name, "工作表": a.sheet or "", "列": col, "列名": head[col],
                "分组列": head[gcol] if gcol >= 0 else "", "编号列": head[icol] if icol >= 0 else "",
                "md5": md5, "回答": len(data), "空白": blank, "不重复": len(uniq), "批次": batches}
    privacy = [{"位置": f"第 {x['行']} 行", "类型": k, "内容": h} for x in uniq for k, h in pii_scan(x["文本"])]
    s["隐私提醒"] = privacy
    s["未处理"] = []
    ws.save()

    d_raw = ws.out / "原文"
    d_raw.mkdir(exist_ok=True)
    by_row = {x["行"]: x for x in data}
    for b in batches:
        lines = [f"# {b['批次']}（{len(b['行'])} 条不重复的回答）", "",
                 f"开放题：{head[col]}", "",
                 "【第 n 行】是 Excel 里的行号。和前面完全相同的回答只列一次，注明了另有哪几行，编码会自动套用到这些行。",
                 f"在「编码/{b['批次']}.json」里给每一行填编码。", "", "---", ""]
        for rn in b["行"]:
            x = by_row[rn]
            dup = same.get(rn) or []
            extra = f"｜另有 {len(dup)} 条相同：第 {'、'.join(map(str, dup[:8]))}{'等' if len(dup) > 8 else ''} 行" if dup else ""
            grp = f"｜{x['分组']}" if x["分组"] else ""
            lines.append(f"【第 {rn} 行{grp}{extra}】{x['文本']}")
        (d_raw / f"{b['批次']}.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
        cp = ws.code_dir / f"{b['批次']}.json"
        if not cp.exists():
            cp.write_text(json.dumps({"批次": b["批次"], "编码": {str(r): [] for r in b["行"]}},
                                     ensure_ascii=False, indent=1), encoding="utf-8")
    write_privacy(ws, privacy)
    write_progress(ws)
    print(f"结果目录：{ws.out}")
    print(f"开放题：{letter(col)} 列「{head[col]}」；回答 {len(data)} 条（空白 {blank} 条已跳过），"
          f"去掉完全相同的后 {len(uniq)} 条，分成 {len(batches)} 批")
    if gcol >= 0:
        print(f"分组列：「{head[gcol]}」（主题会按这一列交叉统计）")
    _print_privacy(ws, privacy)
    if not s["研究问题"]:
        print("\n还没有填研究问题。请先问清用户想从这道开放题里了解什么，再用 --question 重新运行 extract。")
    print(f"\n下一步：先读一两批「原文/批xx.md」拟编码手册（{CODEBOOK}），再逐批填写「编码/批xx.json」，每填完一批运行一次 check：")
    print(f"  {_cmd('check', ws.out)}")


def write_progress(ws: Workspace, results: dict | None = None):
    rows = ["# 编码进度", "", f"研究问题：{ws.settings.get('研究问题') or '（未填写）'}", ""]
    if ws.mode == "访谈":
        rows += ["| 编号 | 文件 | 段数 | 受访者发言 | 编码状态 |", "|---|---|---|---|---|"]
        for d in ws.docs():
            st = results[d["编号"]].summary() if results and d["编号"] in results else "未核对"
            rows.append(f"| {d['编号']} | {d['文件']} | {d['段数']} | {d['受访者发言']} | {st} |")
    else:
        rows += ["| 批次 | 行数 | 编码状态 |", "|---|---|---|"]
        for b in ws.settings["问卷"]["批次"]:
            st = results[b["批次"]].summary() if results and b["批次"] in results else "未核对"
            rows.append(f"| {b['批次']} | {len(b['行'])} | {st} |")
    (ws.out / TODO).write_text("\n".join(rows) + "\n", encoding="utf-8")


# ---------- find ----------

def cmd_find(a):
    ws = Workspace.open(a.out)
    words = [w.lower() for w in a.words]
    hits = 0
    if ws.mode == "访谈":
        targets = ws.docs() if a.id.lower() == "all" else [ws.doc(a.id)]
        for d in targets:
            for u in ws.units(d["编号"]):
                if all(w in u["文本"].lower() for w in words):
                    role = "｜访谈者" if u["角色"] == "访谈者" else ""
                    print(f"【{d['编号']} 第 {u['段']} 段{role}】{u['文本'][:400]}")
                    hits += 1
                    if hits >= 60:
                        print("\n结果太多，请多加一个关键词缩小范围")
                        return
    else:
        words = [w.lower() for w in [a.id] + a.words] if a.id.lower() != "all" else words
        for x in ws.survey()["rows"]:
            if "同" in x:
                continue
            if all(w in x["文本"].lower() for w in words):
                print(f"【第 {x['行']} 行】{x['文本'][:300]}")
                hits += 1
                if hits >= 80:
                    print("\n结果太多，请多加一个关键词缩小范围")
                    return
    if not hits:
        print("没有同时包含这些词的段落。可以换个说法或减少关键词")
    else:
        print(f"\n共 {hits} 处")


# ---------- check / build ----------

def run_checks(ws: Workspace, only: list[str] | None = None):
    cb = ws.codebook()
    results = {}
    if ws.mode == "访谈":
        for d in ws.docs():
            if only and d["编号"] not in only:
                continue
            coding, err = load_json(ws.code_dir / f"{d['编号']}.json")
            results[d["编号"]] = check_doc(d["编号"], coding, err, ws.units(d["编号"]), cb)
        used = {c for r in results.values() for sg in r.segs for c in sg.codes}
    else:
        for b in ws.settings["问卷"]["批次"]:
            if only and b["批次"] not in only:
                continue
            coding, err = load_json(ws.code_dir / f"{b['批次']}.json")
            results[b["批次"]] = check_batch(b["批次"], coding, err, b["行"], cb)
        used = {c for r in results.values() for rc in r.rows.values() for c in rc.codes}
    if not only and any(r.filled for r in results.values()):
        for c in unused_codes(cb, used):
            cb.warnings.append(f"编码「{c}」在编码手册里，但一次都没用到。确实用不上就删掉")
    return cb, results


def cmd_check(a):
    ws = Workspace.open(a.out)
    only = [x.upper() if ws.mode == "访谈" else x for x in a.ids] if a.ids else None
    cb, results = run_checks(ws, only)
    if not only:
        write_progress(ws, results)
    if not cb.codes:
        print(f"编码手册还是空的。请先读几份材料，在 {CODEBOOK} 里拟出初版编码（每个编码写名称和定义），再开始逐份编码。")
    if cb.errors or cb.warnings:
        print(f"\n编码手册：")
        for e in cb.errors:
            print(f"  要改：{e}")
        for w in cb.warnings:
            print(f"  提醒：{w}")
    unit = "份" if ws.mode == "访谈" else "批"
    for k in sorted(results, key=nkey):
        r = results[k]
        if not r.filled or (r.ok and not r.warnings):
            continue
        print(f"\n{k}：{r.summary()}")
        for e in r.errors:
            print(f"  要改：{e}")
        for w in r.warnings:
            print(f"  提醒：{w}")
    filled = [k for k, r in results.items() if r.filled]
    blank = [k for k, r in results.items() if not r.filled]
    bad = [k for k in filled if not results[k].ok]
    pend = sum(1 for r in results.values() for x in (r.segs if ws.mode == "访谈" else r.rows.values()) if x.pending)
    if ws.mode == "访谈":
        n = sum(len(r.segs) for r in results.values())
        print(f"\n核对了 {len(filled)} 份访谈稿、{n} 个编码片段：{len(filled) - len(bad)} 份通过，{len(bad)} 份要改"
              + (f"，待人工确认 {pend} 处" if pend else "") + (f"；还有 {len(blank)} 份没编：{'、'.join(blank)}" if blank else ""))
    else:
        n = sum(len(r.rows) for r in results.values())
        print(f"\n核对了 {len(filled)} 批、{n} 条回答：{len(filled) - len(bad)} 批通过，{len(bad)} 批要改"
              + (f"，待人工确认 {pend} 条" if pend else "") + (f"；还有 {len(blank)} 批没编：{'、'.join(blank)}" if blank else ""))
    if not cb.errors and results and all(r.ok for r in results.values()):
        if not cb.themes:
            print(f"全部{unit}都编好了。下一步：把编码归纳成主题，写进 {CODEBOOK} 的「主题」，并给每个编码填上「主题」，再运行 check。")
        else:
            print(f"全部通过，可以生成结果：\n  {_cmd('build', ws.out)}")


def cmd_build(a):
    ws = Workspace.open(a.out)
    cb, results = run_checks(ws)
    if not any(r.filled for r in results.values()):
        raise UserError("还没有编码。请先填写「编码」文件夹里的 JSON")
    if cb.errors:
        raise UserError("编码手册还有要改的地方，先运行 check 按提示改好：\n  " + "\n  ".join(cb.errors))
    if ws.mode == "访谈":
        units = {d["编号"]: ws.units(d["编号"]) for d in ws.docs()}
        data = report.interview_data(ws.settings, ws.docs(), units, cb, results)
    else:
        data = report.survey_data(ws.settings, ws.survey()["rows"], cb, results)
    spot = report.spot_sample(data, ws.settings.get("创建时间", ""), ws.settings.get("抽查", []))
    ws.settings["抽查"] = spot
    ws.save()
    path = report.write_excel(ws.out, ws.settings, cb, data, spot)
    md = report.summary_md(ws.settings, cb, data, spot)
    (ws.out / report.SUMMARY).write_text(md, encoding="utf-8")
    write_progress(ws, results)
    print(md)
    print(f"已生成：\n  {path}\n  {ws.out / report.SUMMARY}")


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="qual_coding.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("extract", help="读材料，按段 / 行编号，检查个人信息，生成空白编码文件")
    e.add_argument("source", help="访谈稿文件夹（一个受访者一个文件），或问卷 .xlsx / .csv 文件")
    e.add_argument("--out", help="结果目录，默认在材料旁边新建「质性编码_名称」")
    e.add_argument("--question", help="研究问题")
    e.add_argument("--interviewer", help="访谈者在稿子里的称呼，多个用逗号隔开（默认能认出 访谈者、采访者、主持人、问、Q 等）")
    e.add_argument("--column", help="问卷：开放题所在的列（列名或列字母）")
    e.add_argument("--group", help="问卷：按哪一列分组统计（如 年级）")
    e.add_argument("--id", help="问卷：编号列（默认自动找「编号」「序号」）")
    e.add_argument("--sheet", help="问卷：工作表名，默认第一个")
    e.add_argument("--batch", type=int, help=f"问卷：每批多少条，默认 {BATCH}")
    zp.add_args(e)
    f = sub.add_parser("find", help="按关键词找段落或回答")
    f.add_argument("out", help="结果目录")
    f.add_argument("id", help="访谈稿编号，如 P03；all 表示全部（问卷直接写关键词）")
    f.add_argument("words", nargs="*", help="关键词，多个词表示同时包含")
    c = sub.add_parser("check", help="核对编码")
    c.add_argument("out", help="结果目录")
    c.add_argument("ids", nargs="*", help="只核对这几份 / 这几批，如 P01 P02 或 批01")
    b = sub.add_parser("build", help="生成质性编码表.xlsx、主题归纳.md")
    b.add_argument("out", help="结果目录")
    a = ap.parse_args(argv)
    try:
        {"extract": cmd_extract, "find": cmd_find, "check": cmd_check, "build": cmd_build}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法写入 {err.filename}。" + ("如果这个文件正在 Excel / WPS 里打开，请先关掉再运行。" if name.endswith(".xlsx") else ""),
              file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
