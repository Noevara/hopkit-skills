"""心理学实验数据分析。

  inspect <数据文件或文件夹> [--sheet 名称] [--out 目录]   生成「数据概览.md」和「分析方案_草稿.json」
  run <分析方案.json> [--out 目录]                         按分析方案清洗反应时、做方差分析 / t 检验，生成 Word 报告
  power --design 设计 (--es 效应量 | --np2 偏η²) [...]      样本量估算（G*Power 3.1 的算法），或给定样本量求检验力
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import math
import os
import platform
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_privacy as zp  # noqa: E402

from trials import UserError, code_of, key, missing, read_many, read_table, to_num  # noqa: E402

DATA_SUF = (".csv", ".xlsx", ".xlsm", ".tsv", ".txt", ".dat")
SUBJ_NAMES = ("participant", "subject", "subj", "sub", "subject_id", "participant_id", "subjectid", "run_id",
              "sid", "pid", "id", "被试", "被试编号", "被试号", "编号")
RT_HINTS = ("反应时", "response_time", "reaction_time", "responsetime", "reactiontime")
ACC_NAMES = ("acc", "accuracy", "correct", "corr", "正确", "正误", "正确率", "是否正确")
NOT_COND = ("rt", "acc", "corr", "resp", "keys", "key", "onset", "time", "duration", "started", "stopped", "date",
            "frame", "this", "random", "seed", "expname", "psychopyversion", "session", "trial", "clock", "版本")


# ======================================================================
# 读数据
# ======================================================================

def collect(path: Path) -> list[Path]:
    """数据可以是一个文件，也可以是一个文件夹（一个被试一个文件）。"""
    if not path.exists():
        raise UserError(f"找不到数据：{path}")
    if path.is_file():
        return [path]
    files = [p for p in sorted(path.iterdir())
             if p.is_file() and p.suffix.lower() in DATA_SUF and not p.name.startswith(("~$", "."))]
    tab = [p for p in files if p.suffix.lower() in (".csv", ".xlsx", ".xlsm", ".tsv")]
    files = tab or files       # 有表格文件时，同目录的 .txt 多半是说明，不当数据
    if not files:
        raise UserError(f"文件夹 {path.name} 里没有 .csv / .xlsx 数据文件")
    return files


def load(path: Path, sheet=None) -> tuple[pd.DataFrame, list[Path]]:
    files = collect(path)
    if len(files) == 1:
        return read_table(files[0], sheet), files
    return read_many(files, sheet), files


def _md5(paths: list[Path]) -> str:
    h = hashlib.md5()
    for p in paths:
        with open(p, "rb") as fh:
            for chunk in iter(lambda: fh.read(1 << 20), b""):
                h.update(chunk)
    return h.hexdigest()


def _cell(v) -> str:
    return str(v).replace("|", "／").replace("\n", " ")


# ======================================================================
# inspect
# ======================================================================

def _num_share(s: pd.Series) -> float:
    v = [x for x in s if not missing(x)]
    if not v:
        return 0.0
    return sum(1 for x in v if to_num(x) is not None) / len(v)


def _nums(s: pd.Series) -> pd.Series:
    return pd.Series([to_num(x) for x in s], index=s.index, dtype=object).map(lambda x: np.nan if x is None else x).astype(float)


def _low(c: str) -> str:
    return c.lower().replace(" ", "")


def guess_subject(df: pd.DataFrame, many: bool) -> str | None:
    for nm in SUBJ_NAMES:
        for c in df.columns:
            if _low(c) == nm and df[c].map(missing).mean() < 0.5:
                return c
    for c in df.columns:
        lc = _low(c)
        if any(lc.startswith(nm) for nm in ("participant", "subject", "被试")) and df[c].map(missing).mean() < 0.5:
            return c
    return "来源文件" if many else None


def guess_rt(df: pd.DataFrame) -> list[str]:
    out = []
    for c in df.columns:
        lc = _low(c)
        if lc == "rt" or lc.endswith((".rt", "_rt")) or any(h in lc for h in RT_HINTS):
            if _num_share(df[c]) >= 0.95 and _nums(df[c]).notna().sum() > 0:
                out.append(c)
    return sorted(out, key=lambda c: -_nums(df[c]).gt(0).sum())


def guess_acc(df: pd.DataFrame) -> list[str]:
    out = []
    for c in df.columns:
        lc = _low(c)
        if lc in ACC_NAMES or lc.endswith((".acc", ".corr", "_acc", "_corr", "_correct")):
            vals = {key(v).lower() for v in df[c] if not missing(v)}
            if vals and vals <= {"0", "1", "true", "false", "correct", "incorrect", "正确", "错误"}:
                out.append(c)
    return sorted(out, key=lambda c: -df[c].map(lambda v: not missing(v)).sum())


def guess_conditions(df, subj, skip) -> tuple[list, list]:
    """2–8 个取值的列：同一个被试身上出现多个取值的是被试内条件，每人只有一个取值的是被试间分组。"""
    within, between = [], []
    if subj is None:
        return within, between
    for c in df.columns:
        if c in skip or c == subj:
            continue
        lc = _low(c)
        if any(h in lc for h in NOT_COND) and not any(h in lc for h in ("cond", "条件", "type", "类型", "group", "组")):
            continue
        vals = df[c].map(key)
        ok = vals != ""
        if ok.mean() < 0.5:
            continue
        lv = vals[ok].value_counts()
        if not 2 <= len(lv) <= 8 or lv.min() < 2:
            continue
        per = vals[ok].groupby(df.loc[ok, subj]).nunique()
        item = (c, [(v, int(n)) for v, n in lv.sort_index().items()])
        if (per > 1).mean() > 0.8:
            within.append(item)
        elif (per == 1).all() and df[subj].nunique() >= 4:
            between.append(item)
    return within, between


def _side_docs(folder: Path, data_files: list[Path]) -> list[tuple[str, str]]:
    docs = []
    for p in sorted(folder.iterdir()):
        if p in data_files or p.name.startswith(("~$", ".")) or p.suffix.lower() not in (".docx", ".txt", ".md"):
            continue
        try:
            if p.suffix.lower() == ".docx":
                from docx import Document
                d = Document(str(p))
                text = "\n".join(x.text for x in d.paragraphs if x.text.strip())
            else:
                text = p.read_text(encoding="utf-8", errors="replace")
        except Exception as e:  # 读不了的附件不影响概览
            text = f"（读取失败：{e}）"
        docs.append((p.name, text[:8000]))
    return docs


def inspect(args):
    data = Path(args.data).expanduser().resolve()
    files = collect(data)
    zp.require(args, files)
    df, files = load(data, args.sheet)
    many = len(files) > 1
    out = Path(args.out).expanduser().resolve() if args.out else data.parent / f"实验分析_{data.stem if data.is_file() else data.name}"
    out.mkdir(parents=True, exist_ok=True)
    md = [f"# 数据概览：{data.name}", "",
          f"- 数据：{data}" + (f"（文件夹，{len(files)} 个文件，已合并，多了一列「来源文件」）" if many else ""),
          f"- 行数：{len(df)}；列数：{df.shape[1]}",
          f"- 生成时间：{dt.datetime.now():%Y-%m-%d %H:%M}", ""]

    md += ["## 一、全部列", "", "| 编号 | 列名 | 数字占比 | 空值 | 不同取值 | 常见取值（行数） |", "|---|---|---|---|---|---|"]
    for i, c in enumerate(df.columns):
        vals = df[c].map(key)
        vc = vals[vals != ""].value_counts()
        top = "；".join(f"{_cell(v)[:24]}（{n}）" for v, n in vc.head(4).items())
        md.append(f"| {code_of(i)} | {_cell(c)} | {_num_share(df[c]) * 100:.0f}% | {int((vals == '').sum())} | {len(vc)} | {top} |")

    subj = guess_subject(df, many)
    rts, accs = guess_rt(df), guess_acc(df)
    fmt = "trial" if subj and df[subj].map(key).duplicated().any() else "wide"
    md += ["", "## 二、自动识别（请核对）", "",
           f"- 被试编号列：{subj or '没认出来，请在分析方案里写 subject'}",
           f"- 数据格式：{'每行一个试次（trial）' if fmt == 'trial' else '每行一个被试（wide）'}",
           f"- 疑似反应时列：{'、'.join(rts) or '没有'}",
           f"- 疑似正确与否列：{'、'.join(accs) or '没有'}", ""]

    draft_within, draft_between, drop = {}, {}, []
    rt_col = rts[0] if rts else None
    acc_col = accs[0] if accs else None
    if fmt == "trial" and subj:
        sid = df[subj].map(key)
        md += ["## 三、被试与试次", ""]
        cnt = sid[sid != ""].value_counts()
        md.append(f"- 被试 {len(cnt)} 名；每人行数：最少 {cnt.min()}，中位数 {int(cnt.median())}，最多 {cnt.max()}")
        if cnt.min() < 0.8 * cnt.median():
            few = "、".join(f"{s}（{n}）" for s, n in cnt[cnt < 0.8 * cnt.median()].head(10).items())
            md.append(f"- 行数明显偏少的被试：{few}（可能没做完实验）")
        # 练习、填充
        for c in df.columns:
            vals = df[c].map(key)
            hit = sorted({v for v in vals.unique() if re.search(r"prac|练习|practice|train|filler|填充|warm", v, re.I)})
            if hit and len(vals.unique()) <= 30:
                md.append(f"- 「{c}」里有疑似练习 / 填充试次的取值：{'、'.join(hit)}（{int(vals.isin(hit).sum())} 行），通常用 trials.drop 去掉")
                if not drop:
                    drop.append({"column": c, "values": hit})
        md.append("")
        rest = df
        for r in drop:
            rest = rest[~rest[r["column"]].map(key).isin(r["values"])]
        w, b = guess_conditions(rest, subj, set(rts + accs + ["来源文件"] + [r["column"] for r in drop]))
        formal = rest
        for c, _ in w[:2]:
            formal = formal[formal[c].map(key) != ""]
        note = []
        if drop:
            note.append("疑似练习试次")
        if len(formal) < len(rest):
            note.append(f"条件列为空的 {len(rest) - len(formal)} 行（指导语、注视点等）")
        scope = f"以下按正式试次统计：已去掉{'、'.join(note)}，共 {len(formal)} 个试次。" if note else ""
        if rt_col:
            rt = _nums(formal[rt_col])
            med = float(rt[rt > 0].median()) if (rt > 0).any() else 0
            unit = "s" if 0 < med < 20 else "ms"
            ms = rt * (1000 if unit == "s" else 1)
            v = ms[ms > 0]
            md += ["## 四、反应时分布", ""] + ([scope] if scope else []) + [f"- 列「{rt_col}」：中位数 {med:.3f}，判断单位是{'秒（分析时自动换算成毫秒）' if unit == 's' else '毫秒'}"]
            if len(v):
                q = v.quantile([0.01, 0.05, 0.25, 0.5, 0.75, 0.95, 0.99])
                md.append(f"- 换算成毫秒：最短 {v.min():.0f}；1% {q[0.01]:.0f}；5% {q[0.05]:.0f}；四分位 {q[0.25]:.0f}–{q[0.75]:.0f}；"
                          f"中位数 {q[0.5]:.0f}；95% {q[0.95]:.0f}；99% {q[0.99]:.0f}；最长 {v.max():.0f}")
                md.append("- 短于 " + "；".join(f"{t} ms 的 {int((v < t).sum())} 个" for t in (100, 150, 200, 250, 300)))
                md.append("- 长于 " + "；".join(f"{t} ms 的 {int((v > t).sum())} 个" for t in (1000, 1500, 2000, 3000, 5000)))
            md.append(f"- 没有反应（空值或 0）的试次 {int((ms.isna() | (ms <= 0)).sum())} 个")
            md.append("")
        if acc_col:
            sid = formal[subj].map(key)
            acc = formal[acc_col].map(lambda x: 1.0 if key(x).lower() in ("1", "true", "correct", "正确") else
                                  0.0 if key(x).lower() in ("0", "false", "incorrect", "错误") else np.nan)
            pa = acc.groupby(sid).mean().dropna()
            if len(pa):
                md += ["## 五、正确率", ""] + ([scope] if scope else []) + [f"- 「{acc_col}」：总正确率 {acc.mean() * 100:.1f}%；"
                       f"每名被试最低 {pa.min() * 100:.1f}%，中位数 {pa.median() * 100:.1f}%"]
                low = pa[pa < 0.8].sort_values()
                if len(low):
                    md.append("- 正确率低于 80% 的被试：" + "、".join(f"{s}（{a * 100:.1f}%）" for s, a in low.head(15).items()))
                md.append("")
        md += ["## 六、可能的实验条件", ""]
        if drop:
            md.append("（下面的行数已去掉疑似练习试次）")
        if not w and not b:
            md.append("- 没有认出条件列，请对照实验程序手动写 within / between。")
        for c, lv in w:
            md.append(f"- 被试内？「{c}」：" + "、".join(f"{v}（{n}）" for v, n in lv))
        for c, lv in b:
            md.append(f"- 被试间？「{c}」：" + "、".join(f"{v}（{n}）" for v, n in lv) + "（每名被试只有一个取值）")
        md.append("- 上面只是按取值个数猜的。正确答案（CRESP）、按键、刺激文件名等列也可能被列出来，要对照实验设计挑出真正的自变量。")
        md.append("")
        for c, lv in w[:2]:
            draft_within[c] = {"column": c, "levels": [v for v, _ in lv]}
        for c, lv in b[:1]:
            draft_between[c] = {"column": c, "levels": [v for v, _ in lv]}

    docs = _side_docs(data.parent if data.is_file() else data, files)
    md += ["## 七、同目录的说明文件", ""]
    if docs:
        for name, text in docs:
            md += [f"### {name}", "", "```text", text, "```", ""]
    else:
        md.append("没有 .docx / .txt / .md 说明文件。实验设计、条件编码、剔除标准、研究假设请向用户确认。")

    rel = os.path.relpath(data, out)
    if fmt == "trial":
        draft = {
            "_说明": "根据数据自动生成的草稿，必须对照实验设计修改：因素名称、水平顺序、练习试次、剔除标准、研究假设。以 _ 开头的字段只是提示，运行时忽略。",
            "title": f"{data.stem if data.is_file() else data.name} 实验数据分析报告",
            "data": rel, **({"sheet": args.sheet} if args.sheet else {}),
            "style": "中文期刊", "format": "trial",
            "subject": subj or "（被试编号列）",
            **({"rt": rt_col} if rt_col else {}),
            **({"accuracy": acc_col} if acc_col else {}),
            "trials": {"drop": drop},
            "within": draft_within or {"（因素名）": {"column": "（条件列）", "levels": ["水平1", "水平2"]}},
            "between": draft_between,
            "cleaning": {
                "_提示": "剔除标准必须在看结果之前定好（最好与预注册或同领域文献一致），并写进方法部分。下面是常见做法，按任务调整。",
                "drop_errors": True, "rt_min": 200, "rt_max": None, "sd": 3, "sd_by": "cell",
                "min_accuracy": None, "max_trial_loss": None, "stat": "mean",
            },
            "exclude_subjects": [],
            "analyses": [{"type": "anova", "dv": "rt"}] + ([{"type": "anova", "dv": "acc"}] if acc_col else []),
        }
        if not rt_col:
            draft["analyses"] = [{"type": "anova", "dv": "acc"}]
    else:
        numc = [c for c in df.columns if c != subj and _num_share(df[c]) >= 0.95]
        draft = {
            "_说明": "每行一个被试的条件均值。cells 按被试内条件的顺序列出各列（第一个因素变化最慢），对照数据概览修改。",
            "title": f"{data.stem} 实验数据分析报告", "data": rel, **({"sheet": args.sheet} if args.sheet else {}),
            "style": "中文期刊", "format": "wide", "subject": subj or "（被试编号列）",
            "within": {"（因素名）": {"levels": ["水平1", "水平2"]}},
            "between": {},
            "cells": {"rt": numc[:2] or ["（条件1的列）", "（条件2的列）"]},
            "analyses": [{"type": "anova", "dv": "rt"}],
        }
    (out / "数据概览.md").write_text("\n".join(md) + "\n", encoding="utf-8")
    dpath = out / "分析方案_草稿.json"
    dpath.write_text(json.dumps(draft, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"已读取 {data.name}：{len(df)} 行，{df.shape[1]} 列" + (f"（{len(files)} 个文件）" if many else ""))
    print(f"被试编号列：{subj or '未识别'}；格式：{fmt}；反应时列：{rt_col or '无'}；正确与否列：{acc_col or '无'}")
    print(f"数据概览：{out / '数据概览.md'}")
    print(f"分析方案草稿：{dpath}")


# ======================================================================
# run
# ======================================================================

TOP_KEYS = {"title", "data", "sheet", "style", "format", "subject", "rt", "rt_unit", "accuracy", "means", "units", "trials",
            "within", "between", "cells", "cleaning", "dvs", "exclude_subjects", "analyses"}
ANALYSIS_KEYS = {
    "anova": {"dv", "within", "between", "at", "sphericity", "posthoc", "transform", "plot", "hypothesis"},
    "ttest": {"dv", "factor", "a", "b", "at", "tails", "expect", "hypothesis"},
}


def _check_keys(d: dict, allowed: set, where: str):
    if not isinstance(d, dict):
        raise UserError(f"{where} 应该是 {{…}} 形式")
    bad = [k for k in d if not str(k).startswith("_") and k not in allowed]
    if bad:
        raise UserError(f"{where} 里有不认识的字段：{'、'.join(bad)}。可用字段：{'、'.join(sorted(allowed)) or '（无）'}")


def validate(spec: dict):
    _check_keys(spec, TOP_KEYS, "分析方案")
    if not spec.get("data"):
        raise UserError("分析方案里要写 data（数据文件或文件夹的路径，可以写相对分析方案文件的路径）")
    style = spec.get("style", "中文期刊")
    if style not in ("中文期刊", "APA"):
        raise UserError(f"style 只能是「中文期刊」或「APA」，现在是「{style}」")
    for k in ("within", "between", "cleaning", "trials", "cells", "means", "units"):
        if spec.get(k) is not None and not isinstance(spec[k], dict):
            raise UserError(f"{k} 应该写成 {{…}} 形式")
    an = spec.get("analyses") or []
    if not isinstance(an, list) or not an:
        raise UserError("analyses 要写成列表，至少一项，如 [{\"type\": \"anova\", \"dv\": \"rt\"}]")
    for i, a in enumerate(an):
        t = a.get("type") if isinstance(a, dict) else None
        if t not in ANALYSIS_KEYS:
            raise UserError(f"analyses 第 {i + 1} 项的 type「{t}」不认识。可用：{'、'.join(ANALYSIS_KEYS)}")
        _check_keys(a, ANALYSIS_KEYS[t] | {"type"}, f"analyses 第 {i + 1} 项（{t}）")


def _unique(path: Path) -> Path:
    if not path.exists():
        return path
    k = 2
    while True:
        p = path.with_name(f"{path.stem}_{k}{path.suffix}")
        if not p.exists():
            return p
        k += 1


def _command(spec_path: Path) -> str:
    home = str(Path.home())
    # 引号里的 ~ 不会展开，用 $HOME（bash、zsh、PowerShell 都认）
    sk = str(HERE.parent).replace(home, "$HOME")
    sp = str(spec_path).replace(home, "$HOME")
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/psych_exp.py" run "{sp}"'


def run(args):
    import exp_analyses as an
    from report import Report
    from trials import build

    spec_path = Path(args.spec).expanduser().resolve()
    if not spec_path.exists():
        raise UserError(f"找不到分析方案文件：{spec_path}")
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        raise UserError(f"分析方案不是合法的 JSON：第 {e.lineno} 行第 {e.colno} 列附近（{e.msg}）。常见原因是漏了逗号、多了逗号或引号不配对")
    validate(spec)
    data = (spec_path.parent / spec["data"]).resolve()
    df, files = load(data, spec.get("sheet"))
    out = Path(args.out).expanduser().resolve() if args.out else spec_path.parent
    out.mkdir(parents=True, exist_ok=True)
    style = spec.get("style", "中文期刊")

    d = build(df, spec)
    rep = Report(style)
    today = dt.date.today().isoformat()
    rep.title(spec.get("title") or "实验数据分析报告", f"纳入分析的被试 «N» = {len(d.ids)}　　生成日期 {today}　　格式：{style}")
    ctx = an.Ctx(d, rep, spec, out, today)
    an.cleaning(ctx)
    an.describe(ctx)
    for i, a in enumerate(spec["analyses"]):
        try:
            an.RUNNERS[a["type"]](ctx, a, i + 1)
        except UserError:
            raise
        except ValueError as e:
            raise UserError(f"analyses 第 {i + 1} 项（{a['type']}）：{e}") from e
        ctx.tf = None
    an.sensitivity(ctx)
    an.hypotheses(ctx)
    command = _command(spec_path)
    an.appendix(ctx, command)

    docx_p = _unique(out / f"分析报告_{today}.docx")
    xlsx_p = _unique(out / f"清洗后数据_{today}.xlsx")
    log_p = _unique(out / f"分析记录_{today}.md")
    rep.save(docx_p)

    subs = d.subjects.copy()
    with pd.ExcelWriter(xlsx_p) as w:
        ok = subs[subs["剔除原因"] == ""]["被试"]
        bcols = [b.name for b in d.between]
        for dv, t in d.wide.items():
            sheet = f"{d.dv_label.get(dv, dv)}_条件均值"[:31]
            t2 = t.loc[list(ok)].copy()
            t2.insert(0, "被试", t2.index)
            for b in reversed(bcols):
                t2.insert(1, b, t2["被试"].map(subs.set_index("被试")[b]))
            t2.to_excel(w, sheet_name=sheet, index=False)
        subs.to_excel(w, sheet_name="被试汇总", index=False)
        if d.trials is not None:
            if len(d.trials) < 1_000_000:
                d.trials.to_excel(w, sheet_name="试次数据（含剔除原因）", index=False)
            else:
                pd.DataFrame({"说明": ["试次超过 100 万行，Excel 放不下，没有导出"]}).to_excel(w, sheet_name="试次数据（含剔除原因）", index=False)

    import scipy
    head = [f"# 分析记录 {dt.datetime.now():%Y-%m-%d %H:%M}", "",
            f"- 分析方案：{spec_path}（md5 {_md5([spec_path])}）",
            f"- 数据：{data}（{len(files)} 个文件，md5 {_md5(files)}）" + (f"，工作表 {spec['sheet']}" if spec.get("sheet") else ""),
            f"- 报告：{docx_p.name}；清洗后数据：{xlsx_p.name}" + (f"；图：{'、'.join(p.name for p in ctx.figs)}" if ctx.figs else ""),
            f"- 格式：{style}",
            f"- 环境：Python {platform.python_version()}，numpy {np.__version__}，pandas {pd.__version__}，scipy {scipy.__version__}",
            f"- 复跑命令：`{command}`", "",
            "以下是全部计算结果（比报告保留更多小数位），所有做过的检验都在这里，不论是否显著。"]
    log_p.write_text("\n".join(head + ctx.md) + "\n", encoding="utf-8")

    hist = out / "运行历史.md"
    if not hist.exists():
        hist.write_text("# 运行历史\n\n| 时间 | 报告 | 纳入被试 | 分析内容 |\n|---|---|---|---|\n", encoding="utf-8")
    with open(hist, "a", encoding="utf-8") as fh:
        fh.write(f"| {dt.datetime.now():%Y-%m-%d %H:%M} | {docx_p.name} | {len(d.ids)} | {'、'.join(ctx.done)} |\n")

    n_all = len(d.subjects)
    print(f"被试 {n_all} 名，剔除 {n_all - len(d.ids)} 名，纳入 {len(d.ids)} 名")
    for x in d.log:
        print(f"  - {x}")
    for s in d.trial_steps:
        print(f"  - 试次剔除｜{s['rule']}：{s['n']} 个（{s['pct']:.2f}%）")
    for s in d.subject_steps:
        if s["n"]:
            print(f"  - 被试剔除｜{s['rule']}：{s['n']} 名")
    print("完成的分析：" + "、".join(ctx.done))
    if ctx.hyps:
        print("假设检验：" + "；".join(f"{h[0] or h[1]} {h[2]}" for h in ctx.hyps))
    flags = [c for c in ctx.checks if not c[3].startswith(("满足", "无明显", "方差齐", "按设定"))]
    if flags:
        print("前提检查有提示：")
        for c in flags:
            print(f"  - {an.plain(c[0])}｜{an.plain(c[1])}：{an.plain(c[3])}")
    print(f"报告：{docx_p}")
    print(f"清洗后数据：{xlsx_p}")
    print(f"分析记录：{log_p}")
    for p in ctx.figs:
        print(f"图：{p}")


# ======================================================================
# power
# ======================================================================

def _fmt_n(r: dict, design: str, groups: int) -> str:
    if design == "independent":
        return f"总样本量 {r['n']} 人（两组各 {r['n1']}、{r['n2']} 人）"
    if design in ("oneway", "rm_between", "rm_interaction") or (design == "rm_within" and groups > 1):
        return f"总样本量 {r['n']} 人（{groups} 组，每组 {math.ceil(r['n'] / groups)} 人）"
    return f"样本量 {r['n']} 人"


def _txt(s: str) -> str:
    return s.replace("«", "").replace("»", "").replace("_{z}", "z")


def power(args):
    import stats_rm as S

    design = args.design
    if design not in S.DESIGNS:
        raise UserError(f"--design 只能是：{'；'.join(f'{k}（{v}）' for k, v in S.DESIGNS.items())}")
    if (args.es is None) == (args.np2 is None):
        raise UserError("--es（d / dz / f）和 --np2（偏 η²）二选一，必须写一个")
    spss = False
    if args.np2 is not None:
        if design in ("paired", "independent"):
            raise UserError("t 检验的效应量用 --es 写 d（独立样本）或 dz（配对），不用 --np2")
        if not 0 < args.np2 < 1:
            raise UserError("--np2 要在 0 和 1 之间")
        es = math.sqrt(args.np2 / (1 - args.np2))
        spss = design != "oneway"
        es_txt = f"偏 η² = {args.np2:g}（«f» = {es:.3f}）"
    else:
        es = args.es
        if es <= 0:
            raise UserError("--es 要大于 0")
        es_txt = {"paired": f"«d_{{z}}» = {es:g}", "independent": f"«d» = {es:g}"}.get(design, f"«f» = {es:g}")
    groups = args.groups if args.groups is not None else (1 if design in ("paired", "rm_within") else 2)
    if design == "rm_within" and groups < 1 or design in ("oneway", "rm_between", "rm_interaction") and groups < 2:
        raise UserError("--groups 是被试间的组数，方差分析至少 2 组（纯被试内设计写 1）")
    if design.startswith("rm_") and args.measures < 2:
        raise UserError("--measures 是被试内因素的水平数，至少 2")
    if not 0 < args.eps <= 1:
        raise UserError("--eps 在 1/(水平数−1) 到 1 之间，不确定就写 1")
    if not -1 < args.corr < 1:
        raise UserError("--corr 是重复测量之间的相关，在 −1 和 1 之间，常用 0.5")
    if args.tails not in (1, 2):
        raise UserError("--tails 只能是 1 或 2")
    kw = dict(alpha=args.alpha, tails=args.tails, ratio=args.ratio, groups=groups, measures=args.measures,
              corr=args.corr, eps=args.eps, spss=spss)
    lines, md = [], []
    name = S.DESIGNS[design]
    base = f"{name}，{_txt(es_txt)}，α = {args.alpha:g}" + \
        ("，单侧" if args.tails == 1 and design in ("paired", "independent") else "")
    if design.startswith("rm_"):
        base += f"，被试内水平数 {args.measures}"
        if design != "rm_within" or groups > 1:
            base += f"，组数 {groups}"
        if not spss:
            base += f"，重复测量间相关 {args.corr:g}"
        if args.eps < 1:
            base += f"，非球形校正 ε = {args.eps:g}"
    elif design == "oneway":
        base += f"，组数 {groups}"
    elif design == "independent" and args.ratio != 1:
        base += f"，两组人数比 1 : {args.ratio:g}"
    lines.append("条件：" + base)
    if args.n:
        r = S.power_at(design, args.n, es, **kw)
        mn = S.sensitivity(design, args.n, power=args.power, **kw)
        lines.append(f"N = {args.n} 时的检验力：{r['power']:.3f}")
        lines.append(f"N = {args.n} 时以 {args.power:.0%} 检验力能检测到的最小效应量："
                     + (f"偏 η² = {mn ** 2 / (1 + mn ** 2):.4f}（f = {mn:.4f}）" if args.np2 is not None else f"{mn:.4f}"))
    rows = []
    for pw in sorted({args.power, 0.80, 0.90, 0.95}):
        r = S.sample_size(design, es, power=pw, **kw)
        rows.append((pw, r))
    main = next(r for pw, r in rows if pw == args.power)
    lines.append(f"达到 {args.power:.0%} 检验力需要：{_fmt_n(main, design, groups)}（实际检验力 {main['power']:.3f}）")
    lines.append("其他检验力：" + "；".join(f"{pw:.0%} → {r['n']} 人" for pw, r in rows if pw != args.power))
    # 方法部分写法
    soft = "按 G*Power 3.1（Faul et al., 2007）的算法"
    if design in ("paired", "independent"):
        crit = f"效应量 {es_txt}"
    elif args.np2 is not None:
        crit = f"效应量取偏 η² = {args.np2:g}（按 SPSS 的偏 η² 换算，«f» = {es:.3f}）"
    else:
        crit = f"效应量 «f» = {es:g}，重复测量之间的相关取 {args.corr:g}" if design.startswith("rm_") else f"效应量 «f» = {es:g}"
    write = (f"样本量{soft}估算：{name}，{crit}，α = {args.alpha:g}"
             + ("（单侧）" if args.tails == 1 and design in ("paired", "independent") else "")
             + f"，检验力 1 − β = {args.power:g}，计算得到所需{_fmt_n(main, design, groups)}。"
             + "考虑到可能的数据剔除，建议在此基础上多招募 10%–20% 的被试。")
    lines.append("方法部分可以这样写：" + _txt(write))
    if args.np2 is not None and design.startswith("rm_"):
        lines.append("说明：偏 η² 来自以往研究的 SPSS 结果时，已经包含了重复测量之间的相关，所以不再需要 --corr（相当于 G*Power 里选 \"as in SPSS\"）。")
    if args.np2 is not None and args.np2 > 0.14:
        lines.append("提醒：以往研究报告的效应量往往偏大（发表偏差），按它估算的样本量可能不够，可以考虑取更保守的值。")
    print("\n".join(lines))
    if args.out:
        o = Path(args.out).expanduser().resolve()
        o.mkdir(parents=True, exist_ok=True)
        p = _unique(o / f"样本量估算_{dt.date.today().isoformat()}.md")
        md = ["# 样本量估算", "", *[f"- {x}" for x in lines], "",
              "| 检验力 | 所需样本量 | 实际检验力 |", "|---|---|---|"]
        md += [f"| {pw:.0%} | {_fmt_n(r, design, groups)} | {r['power']:.4f} |" for pw, r in rows]
        p.write_text("\n".join(md) + "\n", encoding="utf-8")
        print(f"已保存：{p}")


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="心理学实验数据分析")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("inspect", help="查看数据，生成数据概览和分析方案草稿")
    p.add_argument("data")
    p.add_argument("--sheet")
    p.add_argument("--out")
    zp.add_args(p)
    p = sub.add_parser("run", help="按分析方案生成报告")
    p.add_argument("spec")
    p.add_argument("--out")
    p = sub.add_parser("power", help="样本量估算 / 检验力")
    p.add_argument("--design", required=True)
    p.add_argument("--es", type=float, help="效应量：配对 dz、独立样本 d、方差分析 f")
    p.add_argument("--np2", type=float, help="偏 η²（以往研究 SPSS 结果里的 Partial Eta Squared）")
    p.add_argument("--power", type=float, default=0.80)
    p.add_argument("--alpha", type=float, default=0.05)
    p.add_argument("--tails", type=int, default=2)
    p.add_argument("--ratio", type=float, default=1.0, help="独立样本两组人数比 n2/n1")
    p.add_argument("--groups", type=int)
    p.add_argument("--measures", type=int, default=2)
    p.add_argument("--corr", type=float, default=0.5)
    p.add_argument("--eps", type=float, default=1.0)
    p.add_argument("--n", type=int, help="给定总样本量，计算检验力和可检测的最小效应量")
    p.add_argument("--out")
    args = ap.parse_args()
    try:
        {"inspect": inspect, "run": run, "power": power}[args.cmd](args)
    except UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        sys.exit(2)


if __name__ == "__main__":
    main()
