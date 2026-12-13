"""写结果：结果.xlsx（结果、汇总、拆分、删掉的行、匹配不上的行）、拆分出的文件、本次用的处理方案、处理记录.md。"""
from __future__ import annotations

import copy
import datetime as dt
import json
import os
import re
import shutil
import unicodedata
from pathlib import Path

from cells import display, id_text, is_blank, short
from steps import where

SRC_COLS = ("来源文件", "来源工作表", "原行号")
_BAD_SHEET = re.compile(r"[\[\]:*?/\\]")
_BAD_FILE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def _illegal():
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    return ILLEGAL_CHARACTERS_RE


def to_cell(v, is_id):
    """写进 Excel 的值：标识列一律写成文字；去掉 Excel 不允许的控制字符；空字符串写成空格子。"""
    if v is None:
        return None
    if is_id and not isinstance(v, str):
        v = id_text(v)
    if isinstance(v, str):
        v = _illegal().sub("", v)
        if v == "":
            return None
    return v


def unique_name(name, used, limit=31):
    base = _BAD_SHEET.sub("_", str(name)).strip("'") or "表"
    base = base[:limit]
    n, k = base, 2
    while n.lower() in used:
        suf = f"({k})"
        n, k = base[:limit - len(suf)] + suf, k + 1
    used.add(n.lower())
    return n


def _width(v):
    s = display(v)
    return sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in s.split("\n")[0])


def put_sheet(ws, header, rows, id_cols=(), fmt=None, bold_last=False):
    """rows：值的列表的列表。返回写了多少行数据。"""
    from openpyxl.styles import Font
    fmt = fmt or {}
    dfmt = fmt.get("日期格式") or "yyyy-mm-dd"
    nfmt = fmt.get("数字格式") or {}
    ids = {j for j, c in enumerate(header) if c in id_cols}
    for j, c in enumerate(header, 1):
        ws.cell(1, j, c)
    widths = [_width(c) for c in header]
    for i, vals in enumerate(rows, 2):
        if all(is_blank(v) for v in vals):
            ws.cell(i, 1).number_format = "@"    # 整行都空也要占住这一行，核对时按实际行数数
        for j, v in enumerate(vals):
            v = to_cell(v, j in ids)
            if v is None:
                if j in ids:
                    ws.cell(i, j + 1).number_format = "@"
                continue
            c = ws.cell(i, j + 1)
            c.value = v
            if isinstance(v, str) and v.startswith("="):
                c.data_type = "s"            # 以 = 开头的文字不能变成公式
            if j in ids:
                c.number_format = "@"
            elif isinstance(v, dt.datetime):
                c.number_format = dfmt + (" hh:mm:ss" if (v.hour, v.minute, v.second) != (0, 0, 0) else "")
            elif isinstance(v, dt.date):
                c.number_format = dfmt
            elif isinstance(v, (int, float)) and not isinstance(v, bool) and header[j] in nfmt:
                c.number_format = nfmt[header[j]]
            if i < 400:
                widths[j] = max(widths[j], _width(v))
    if fmt.get("表头加粗", True):
        for j in range(1, len(header) + 1):
            ws.cell(1, j).font = Font(bold=True)
        if bold_last and rows:
            for j in range(1, len(header) + 1):
                ws.cell(len(rows) + 1, j).font = Font(bold=True)
    if fmt.get("冻结首行", True):
        ws.freeze_panes = "A2"
    if fmt.get("筛选按钮", True) and header and rows:
        from openpyxl.utils import get_column_letter
        ws.auto_filter.ref = f"A1:{get_column_letter(len(header))}{len(rows) + 1}"
    if fmt.get("列宽自适应", True):
        from openpyxl.utils import get_column_letter
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = min(max(w + 2, 6), 60)
    return len(rows)


def row_map(ctx):
    m = {}
    for t in list(ctx.sources.values()) + list(ctx.tables.values()):
        for r in t.rows:
            m[r.rid] = r
    for rid, rec in ctx.removed.items():
        m[rid] = rec["row"]
    return m


def src_names(columns):
    out = []
    for n in SRC_COLS:
        x = n
        while x in columns:
            x += "（批处理）"
        out.append(x)
    return out


def src_vals(r):
    return [r.file, r.sheet or "", r.rowno]


# ---------------------------------------------------------------- 结果.xlsx

def write_result(ctx, od: Path):
    from openpyxl import Workbook
    out = ctx.plan.get("输出") or {}
    add_src = out.get("加来源列", True)
    fmt = ctx.fmt
    rm = row_map(ctx)
    T = ctx.tables[ctx.main]
    wb = Workbook()
    used = set()
    W = {"path": od / "结果.xlsx", "sheets": {}, "files": [], "main": None, "src_cols": None}

    def sheet(name):
        n = unique_name(name, used)
        ws = wb.create_sheet(n) if wb.worksheets and wb.worksheets[0].title != "Sheet" else wb.active
        ws.title = n
        return n, ws

    # 结果
    sc = src_names(T.columns) if add_src else []
    header = list(T.columns) + sc
    n, ws = sheet("结果")
    put_sheet(ws, header, [[r.vals.get(c) for c in T.columns] + (src_vals(r) if add_src else []) for r in T.rows],
              ctx.id_cols, fmt)
    W["main"] = n
    W["src_cols"] = sc or None
    W["sheets"][n] = {"kind": "main", "rids": [r.rid for r in T.rows], "header": header, "table": T.name}

    # 透视汇总
    for p in ctx.pivots:
        n, ws = sheet(p["name"])
        nf = fmt.get("数字格式") or {}
        per = ["0.00" if how == "平均" else nf.get(c) for (c, how, _) in p["vals"]]
        k = len(p["rows"])
        hf = {}
        for j, h in enumerate(p["header"][k:]):
            f = per[j % len(per)]
            if f:
                hf[h] = f
        pf = dict(fmt, **{"数字格式": hf})
        put_sheet(ws, p["header"], p["data"], (), pf, bold_last=True)
        ws.auto_filter.ref = None
        W["sheets"][n] = {"kind": "pivot", "no": p["no"], "header": p["header"], "rows": len(p["data"])}

    # 拆分
    for s in ctx.splits:
        st = ctx.tables.get(s["table"]) or T
        sh = list(st.columns) + (src_names(st.columns) if add_src else [])
        if s["mode"] == "文件":
            from openpyxl import Workbook as WB
            folder = od / "拆分结果" if len(ctx.splits) == 1 else od / f"拆分结果_按{_BAD_FILE.sub('_', s['col'])}"
            folder.mkdir(parents=True, exist_ok=True)
            fused = set()
            for label, rids in s["parts"]:
                fn = _BAD_FILE.sub("_", label).strip(" .") or "空"
                fn = fn[:80]
                base, k = fn, 2
                while fn.lower() in fused:
                    fn, k = f"{base}_{k}", k + 1
                fused.add(fn.lower())
                wb2 = WB()
                ws2 = wb2.active
                ws2.title = unique_name(label, set())
                put_sheet(ws2, sh, [[rm[x].vals.get(c) for c in st.columns] + (src_vals(rm[x]) if add_src else [])
                                    for x in rids], ctx.id_cols, fmt)
                p = folder / f"{fn}.xlsx"
                wb2.save(p)
                W["files"].append({"no": s["no"], "label": label, "path": p, "rids": rids, "header": sh})
        else:
            for label, rids in s["parts"]:
                n, ws = sheet(label)
                put_sheet(ws, sh, [[rm[x].vals.get(c) for c in st.columns] + (src_vals(rm[x]) if add_src else [])
                                   for x in rids], ctx.id_cols, fmt)
                W["sheets"][n] = {"kind": "split", "no": s["no"], "label": label, "rids": rids, "header": sh}

    # 匹配不上、一对多、查找表里没用上的
    for m in ctx.matches:
        tag = "" if len(ctx.matches) == 1 else f"（{m['lookup']}）"
        mt = ctx.tables.get(m["table"]) or T
        base_cols = [c for c in mt.columns if c not in m["names"].values() and c != m["status"]]
        if m["unmatched"]:
            n, ws = sheet("匹配不上的" + tag)
            h = base_cols + src_names(base_cols) + ["原因"]
            put_sheet(ws, h, [[r.vals.get(c) for c in base_cols] + src_vals(r) + [r.vals.get(m["status"])]
                              for r in m["unmatched"]], ctx.id_cols, fmt)
            W["sheets"][n] = {"kind": "unmatched", "no": m["no"], "rids": [r.rid for r in m["unmatched"]], "header": h}
        if m["multi"]:
            n, ws = sheet("一对多的" + tag)
            h = [m["key"], "所在位置", "查找表里有几条", "查找表里的位置"] + [f"{c}（各条）" for c in m["bring"]]
            rows = []
            for r, hits in m["multi"]:
                rows.append([r.vals.get(m["key"]), where(r), len(hits), "；".join(where(x) for x in hits)]
                            + ["／".join(display(x.vals.get(c)) for x in hits) for c in m["bring"]])
            put_sheet(ws, h, rows, ctx.id_cols, fmt)
            W["sheets"][n] = {"kind": "multi", "no": m["no"], "rids": [r.rid for r, _ in m["multi"]], "header": h}
        if m["spare"]:
            lt = ctx.tables.get(m["lookup"])
            lc = list(lt.columns) if lt else list(m["spare"][0].vals)
            n, ws = sheet("查找表里没用上的" + tag)
            h = lc + src_names(lc)
            put_sheet(ws, h, [[r.vals.get(c) for c in lc] + src_vals(r) for r in m["spare"]], ctx.id_cols, fmt)
            W["sheets"][n] = {"kind": "spare", "no": m["no"], "rids": [r.rid for r in m["spare"]], "header": h}

    # 删掉的行
    by_sheet = {}
    for rid, rec in ctx.removed.items():
        by_sheet.setdefault(rec["sheet"], []).append(rec)
    for label in ("被删除的空白行", "被删除的重复行", "被筛掉的行"):
        recs = by_sheet.pop(label, [])
        if recs:
            _removed_sheet(sheet, label, recs, ctx, fmt, W)
    for label, recs in by_sheet.items():
        _removed_sheet(sheet, label, recs, ctx, fmt, W)

    W["path"] = od / "结果.xlsx"
    wb.save(W["path"])
    return W


def _removed_sheet(sheet, label, recs, ctx, fmt, W):
    cols = []
    for rec in recs:
        for c in rec["columns"]:
            if c not in cols:
                cols.append(c)
    n, ws = sheet(label)
    h = cols + src_names(cols) + ["删除原因", "在第几步删的"]
    put_sheet(ws, h, [[rec["row"].vals.get(c) for c in cols] + src_vals(rec["row"]) + [rec["reason"], rec["step"]]
                      for rec in recs], ctx.id_cols, fmt)
    W["sheets"][n] = {"kind": "removed", "label": label, "rids": [rec["row"].rid for rec in recs], "header": h}


# ---------------------------------------------------------------- 方案副本、原文件副本

def save_plan_copy(ctx, od: Path):
    from inspector import rel_path
    from xlio import md5
    plan = copy.deepcopy(ctx.plan)
    for d in plan.get("输入") or []:
        f = (ctx.plan_dir / d["文件"]).resolve()
        d["文件"] = rel_path(f, od)
        d["_指纹"] = md5(f)
    out = plan.get("输出") or {}
    if out.get("文件夹"):
        out["文件夹"] = rel_path((ctx.plan_dir / out["文件夹"]).resolve(), od)
    plan["_本次运行"] = (f"{dt.datetime.now():%Y-%m-%d %H:%M} 按这份方案处理，结果在同一个文件夹里。"
                     "照这份方案再运行一次，会得到同样的结果（放在新的文件夹里）")
    p = od / "处理方案.json"
    p.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
    return p


def copy_originals(ctx, od: Path):
    folder = od / "原文件副本"
    folder.mkdir(exist_ok=True)
    for f in ctx.input_files:
        shutil.copy2(f, folder / f.name)
    return folder


# ---------------------------------------------------------------- 处理记录.md

def _md(s):
    return str(s).replace("|", "／").replace("\n", " ")


def write_record(path: Path, ctx, W, checks, ok, result_name, plan_copy):
    rm = row_map(ctx)
    L = []
    if ok:
        L.append("# 核对全部通过，结果可以使用")
    else:
        L.append("# 核对未通过，结果不能用")
        L.append("")
        L.append(f"> 下面「一、核对结论」里标 ✗ 的项目没有对上。结果文件已改名为「{result_name}」，请不要使用、不要转发。"
                 "把这份处理记录交给 Codex 查原因，改好后重新处理。")
    L.append("")
    L.append("## 处理记录")
    L.append("")
    L.append(f"- 处理时间：{dt.datetime.now():%Y-%m-%d %H:%M}")
    ins = []
    for name, t in ctx.sources.items():
        ins.append(f"{t.file.name}" + (f"／{t.sheet}" if t.sheet else "") + f"（表头在第 {t.header_row} 行，"
                   f"读到 {len(_orig_rows(ctx, name))} 行数据）")
    L.append(f"- 输入：{'；'.join(ins)}")
    L.append(f"- 结果：「{result_name}」" + (f"，另有拆分出的 {len(W['files'])} 个文件在「{W['files'][0]['path'].parent.name}」文件夹里"
                                          if W["files"] else ""))
    L.append(f"- 本次用的处理方案：「{plan_copy.name}」（和结果放在一起）")
    oc = [c for c in checks if c["name"] == "原文件没有改动"]
    L.append("- 原文件：本次没能核对" if not oc else "- 原文件：没有任何改动" if oc[0]["ok"] else "- 原文件：⚠ 处理前后不一致，见核对结论")
    L.append("")
    L.append("## 一、核对结论")
    L.append("")
    L.append("| 核对项 | 结果 | 说明 |")
    L.append("|---|---|---|")
    for c in checks:
        L.append(f"| {_md(c['name'])} | {'✓ 通过' if c['ok'] else '✗ 没对上'} | {_md(c['summary'])} |")
    bad = [c for c in checks if not c["ok"]]
    for c in bad:
        L.append("")
        L.append(f"**✗ {c['name']}**：")
        for p in c["problems"][:20]:
            L.append(f"- {p}")
        if len(c["problems"]) > 20:
            L.append(f"- ……共 {len(c['problems'])} 处")
    L.append("")
    L.append("## 二、每一步做了什么")
    for E in ctx.ledger:
        L.append("")
        L.append(f"### 第 {E['no']} 步：{E['type']}")
        L.append("")
        L.append(E.get("desc") or "")
        if E["in"] is not None and E["type"] != "格式统一":
            L.append("")
            L.append(f"- 行数：处理前 {len(E['in'])} 行 → 处理后 {len(E['out'] or [])} 行"
                     + (f"（删掉 {len(E['removed'])} 行）" if E["removed"] else "（没有删行）"))
        if E["removed"]:
            sh = ctx.removed[E["removed"][0][0]]["sheet"] if E["removed"][0][0] in ctx.removed else ""
            L.append(f"- 删掉的行都放在结果文件的「{sh}」工作表里，可以逐行查看：")
            for rid, why in E["removed"][:10]:
                L.append(f"  - {where(rm[rid])}：{why}")
            if len(E["removed"]) > 10:
                L.append(f"  - ……共 {len(E['removed'])} 行")
        for kind, mods in (E.get("mods") or {}).items():
            if not mods:
                continue
            shown = [m for m in mods if display(m[2]) != display(m[3])] if kind == "日期统一" else mods
            same_n = len(mods) - len(shown)
            extra = f"（其中 {same_n} 处原来就是日期，只统一了显示格式）" if same_n else ""
            L.append(f"- {kind}：{len(mods)} 处{extra}" + ("，例如" if shown else ""))
            for rid, c, old, new in shown[:5]:
                L.append(f"  - {where(rm[rid])}「{c}」：{_change(kind, old, new)}")
        if E["type"] == "匹配" and E.get("match"):
            m = E["match"]
            L.append(f"- 匹配成功 {m['ok']} 行，匹配不上 {m['unmatched']} 行，一对多 {m['multi']} 行；"
                     "匹配不上和一对多的行在结果里照样保留，带过来的列留空，并单独列在对应的工作表里")
        for n in E.get("notes") or []:
            L.append(f"- 留意：{n}")
    L.append("")
    L.append("## 三、结果文件里有什么")
    L.append("")
    L.append(f"「{result_name}」里的工作表：")
    L.append("")
    kind_txt = {"main": "处理后的完整结果", "pivot": "透视汇总（最后一行是总计）", "split": "拆分出的一部分",
                "unmatched": "匹配不上的行（结果里也有，带过来的列是空的）", "multi": "查找表里有多条、内容不同的行",
                "spare": "查找表里没被用上的行", "removed": "被删掉的行（附删除原因）"}
    for n, s in W["sheets"].items():
        cnt = len(s["rids"]) if "rids" in s else s.get("rows", 0)
        L.append(f"- 「{n}」：{kind_txt[s['kind']]}，{cnt} 行")
    if W["files"]:
        L.append("")
        L.append(f"拆分出的文件（在「{W['files'][0]['path'].parent.name}」文件夹里）：")
        for f in W["files"]:
            L.append(f"- 「{f['path'].name}」：{len(f['rids'])} 行")
    if W.get("src_cols"):
        L.append("")
        L.append(f"结果最后几列「{'、'.join(W['src_cols'])}」写的是每一行来自哪个文件、哪个工作表、原来的第几行，可以据此回原表核对。")
    L.append("")
    L.append("## 四、需要留意")
    L.append("")
    tips = list(ctx.notes)
    if ctx.id_cols & set(ctx.tables[ctx.main].columns):
        tips.append(f"{'、'.join(c for c in ctx.tables[ctx.main].columns if c in ctx.id_cols)} 按文本保存（单元格左上角可能有绿色小三角，"
                    "这是正常的，表示「以文本形式存储的数字」，不要点「转换为数字」，否则开头的 0 会丢、长号码会变成科学计数法）")
    tips.append("没有猜测或补填任何空着的格子；原表里空着的，结果里也空着（合并单元格拆开向下填充的除外，见上面的记录）")
    for t in tips:
        L.append(f"- {t}")
    L.append("")
    L.append("## 五、想改了再处理一次")
    L.append("")
    L.append("把要改的地方直接告诉 Codex，例如「去重时保留最后一条」「按学院拆成单独的文件」「金额保留两位小数」。"
             "Codex 会改好处理方案再处理一次。每次的结果都放在新的文件夹里，不会覆盖这一次的结果；原文件始终不会被改动。")
    L.append("")
    path.write_text("\n".join(L), encoding="utf-8")
    return path


def _change(kind, old, new):
    if kind == "文本转成数字":
        return f"文字「{short(old, 40, False)}」→ 数字 {display(new)}"
    if kind == "标识列转成文本":
        return f"数字 {display(old)} → 文本「{short(new, 40, False)}」"
    return f"「{short(old, 40, False)}」→「{short(new, 40, False)}」"


def _orig_rows(ctx, name):
    return ctx.orig_rids.get(name, [])
