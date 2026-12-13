"""问卷与统计分析。

  inspect <数据文件> [--sheet 名称] [--out 目录]   生成「数据概览.md」和「分析方案_草稿.json」
  run <分析方案.json> [--out 目录]                 按分析方案清洗数据、做统计，生成 Word 报告
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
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

from loader import (UserError, clean_values, code_of, detect_levels, is_meta, numeric_share,  # noqa: E402
                    parse_seconds, question_no, read_table, to_score)

TIME_HINTS = ("所用时间", "答题时长", "作答时长", "填写时长")
ATTN_HINTS = ("注意力", "检测题", "请选择", "请选", "此题请")
OPEN_HINTS = ("建议", "意见", "还有什么", "请说明", "请填写", "请简要", "其他想法")


# ======================================================================
# inspect
# ======================================================================

def _md5(path: Path) -> str:
    h = hashlib.md5()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _cell(v) -> str:
    return str(v).replace("|", "／").replace("\n", " ")


def _kind(col: str, s: pd.Series) -> str:
    vals = clean_values(s).dropna()
    if is_meta(col):
        return "元信息"
    if not len(vals):
        return "全部为空"
    lv = detect_levels(s)
    if lv:
        return f"量表题（{len(lv)} 点：{lv[0]}…{lv[-1]}）"
    if any(h in col for h in OPEN_HINTS) or len(vals) < 0.7 * len(s):
        return "填空 / 选答（不作为分组变量）"
    nu = vals.astype(str).nunique()
    if numeric_share(s) >= 0.95:
        return "数字（可能是数字计分的量表题或编码）" if nu <= 7 else "数值"
    if nu <= 10:
        return "单选 / 分类"
    return "文本"


def _item_text(col: str) -> str:
    t = re.sub(r"^(?:第)?\d+(?:题)?[、.．\s:：-]*", "", col)
    m = re.fullmatch(r"[(（](.*)[)）]", t)
    return m.group(1) if m else t


def _short(col: str) -> str:
    t = re.sub(r"^(?:第)?\d+(?:题)?[、.．\s:：-]*", "", col).strip()
    t = re.sub(r"[：:？?]+$", "", t)
    t = re.sub(r"[（(]\s*(?:单选|多选|必填)[^)）]*[)）]", "", t)
    for p in ("您目前的", "您现在的", "您所在的", "您目前", "您的", "你的", "您"):
        if t.startswith(p):
            t = t[len(p):]
            break
    return t or col


def _groups(df: pd.DataFrame):
    """按题号把矩阵量表的子题归在一起。"""
    by: dict[str, list[str]] = {}
    for c in df.columns:
        q = question_no(c)
        if q and not is_meta(c):
            by.setdefault(q, []).append(c)
    out = []
    for q, cols in by.items():
        if len(cols) < 2:
            continue
        scorable = [c for c in cols if detect_levels(df[c]) or numeric_share(df[c]) >= 0.95]
        if len(scorable) == len(cols):
            out.append((q, cols))
    return out


def _attention(col: str):
    t = _item_text(col)
    if not any(h in t for h in ATTN_HINTS):
        return None
    m = re.search(r"[“\"「『‘']([^”\"」』’']+)[”\"」』’']", t)
    return m.group(1) if m else ""


def _item_rest(df: pd.DataFrame, cols: list[str]) -> dict[str, float]:
    lv = {tuple(x) for x in (detect_levels(df[c]) for c in cols) if x}
    levels = list(lv.pop()) if len(lv) == 1 else None
    try:
        S = pd.DataFrame({c: to_score(df[c], levels, c) for c in cols}).dropna()
    except UserError:
        return {}
    out = {}
    if len(S) < 10:
        return out
    for c in cols:
        rest = S.drop(columns=c).sum(axis=1)
        if S[c].std() > 0 and rest.std() > 0:
            out[c] = float(np.corrcoef(S[c], rest)[0, 1])
    return out


def _side_docs(folder: Path, data_file: Path) -> list[tuple[str, str]]:
    docs = []
    for p in sorted(folder.iterdir()):
        if p == data_file or p.name.startswith(("~$", ".")) or p.suffix.lower() not in (".docx", ".txt", ".md"):
            continue
        try:
            if p.suffix.lower() == ".docx":
                from docx import Document
                d = Document(str(p))
                lines = [x.text for x in d.paragraphs if x.text.strip()]
                for t in d.tables:
                    for r in t.rows:
                        cells = []
                        for c in r.cells:
                            if not cells or c.text != cells[-1]:
                                cells.append(c.text)
                        lines.append(" | ".join(cells))
                text = "\n".join(lines)
            else:
                text = p.read_text(encoding="utf-8", errors="replace")
        except Exception as e:  # 读不了的附件不影响概览
            text = f"（读取失败：{e}）"
        docs.append((p.name, text[:12000]))
    return docs


def inspect(args):
    data = Path(args.data).expanduser().resolve()
    if data.exists():
        zp.require(args, [data])
    df = read_table(data, args.sheet)
    out = Path(args.out).expanduser().resolve() if args.out else data.parent / f"统计分析_{data.stem}"
    out.mkdir(parents=True, exist_ok=True)
    md = [f"# 数据概览：{data.name}", "",
          f"- 文件：{data}",
          f"- 行数（问卷份数）：{len(df)}；列数：{df.shape[1]}",
          f"- 生成时间：{dt.datetime.now():%Y-%m-%d %H:%M}", ""]
    if data.suffix.lower() in (".xlsx", ".xlsm"):
        sheets = pd.ExcelFile(data).sheet_names
        if len(sheets) > 1:
            md.append(f"- 工作表：{'、'.join(sheets)}（当前读取：{args.sheet or sheets[0]}）")
            md.append("")

    md += ["## 一、全部列", "", "| 编号 | 列名 | 类型 | 缺失 | 不同取值 | 常见取值（份数） |", "|---|---|---|---|---|---|"]
    kinds = {}
    for i, c in enumerate(df.columns):
        s = clean_values(df[c])
        k = _kind(c, df[c])
        kinds[c] = k
        vc = s.dropna().astype(str).value_counts()
        top = "；".join(f"{_cell(v)[:20]}（{n}）" for v, n in vc.head(4).items())
        md.append(f"| {code_of(i)} | {_cell(c)} | {k} | {int(s.isna().sum())} | {s.dropna().astype(str).nunique()} | {top} |")

    groups = _groups(df)
    in_group = {c for _, cols in groups for c in cols}
    md += ["", "## 二、矩阵量表题（按题号归组）", ""]
    attn_list, scales = [], []
    if not groups:
        md.append("没有发现成组的量表题。如果量表题是分开的单题，请在分析方案里手动列出 items。")
    for q, cols in groups:
        attn = {c: _attention(c) for c in cols}
        items = [c for c in cols if attn[c] is None]
        ir = _item_rest(df, items)
        lv = detect_levels(df[items[0]])
        md += [f"### 第 {q} 题（{len(cols)} 个子题）", "",
               f"- 选项：{' / '.join(lv) if lv else '数字计分（请确认是几点量表）'}", "",
               "| 编号 | 子题 | 与其余子题总分的相关 | 提示 |", "|---|---|---|---|"]
        rev = []
        for c in cols:
            tip = ""
            if attn[c] is not None:
                tip = "疑似注意力检测题" + (f"，要求选「{attn[c]}」" if attn[c] else "")
                attn_list.append({"item": code_of(df.columns.get_loc(c)), "expect": attn[c] or "（请填写正确选项）"})
            elif c in ir and ir[c] < 0:
                tip = "相关为负，疑似反向题，请对照题项说明确认"
                rev.append(code_of(df.columns.get_loc(c)))
            r = f"{ir[c]:.3f}" if c in ir else "—"
            md.append(f"| {code_of(df.columns.get_loc(c))} | {_cell(_item_text(c))} | {r} | {tip} |")
        md.append("")
        scales.append({"name": f"量表{q}", "code": f"S{q}",
                       "items": [code_of(df.columns.get_loc(c)) for c in items],
                       "_题目": [_item_text(c) for c in items],
                       "reverse": rev,
                       **({} if lv else {"points": None})})

    md += ["## 三、作答时间", ""]
    tcol = next((c for c in df.columns if any(h in c for h in TIME_HINTS)), None)
    if tcol:
        secs = df[tcol].map(parse_seconds).dropna()
        if len(secs):
            q = secs.quantile([0.05, 0.25, 0.5, 0.75])
            md.append(f"- 列：{tcol}（{code_of(df.columns.get_loc(tcol))}），可读出 {len(secs)} 份")
            md.append(f"- 最短 {secs.min():.0f} 秒；5% 分位 {q[0.05]:.0f} 秒；中位数 {q[0.5]:.0f} 秒；"
                      f"四分位 {q[0.25]:.0f}–{q[0.75]:.0f} 秒；最长 {secs.max():.0f} 秒")
            md.append("- 少于 " + "；".join(f"{t} 秒的 {int((secs < t).sum())} 份" for t in (30, 60, 90, 120, 180)))
        else:
            md.append(f"- 列「{tcol}」里读不出时间。")
    else:
        md.append("- 没有找到作答时间列。")

    var_cols = [c for c in df.columns if c not in in_group and kinds[c].startswith(("单选", "数值", "数字"))]
    md += ["", "## 四、可能的人口学 / 分组变量", ""]
    variables, used = {}, set()
    for c in var_cols:
        nm = _short(c)
        base, k = nm, 2
        while nm in used:
            nm, k = f"{base}{k}", k + 1
        used.add(nm)
        variables[nm] = code_of(df.columns.get_loc(c))
        vals = clean_values(df[c]).dropna().astype(str).value_counts()
        md.append(f"- {code_of(df.columns.get_loc(c))} {c} → 暂定简称「{nm}」；取值：" + "、".join(f"{v}（{n}）" for v, n in vals.head(8).items()))
    if not var_cols:
        md.append("- 没有识别到。")

    docs = _side_docs(data.parent, data)
    md += ["", "## 五、同目录的说明文件", ""]
    if docs:
        for name, text in docs:
            md += [f"### {name}", "", "```text", text, "```", ""]
    else:
        md.append("同目录下没有 .docx / .txt / .md 说明文件。量表来源、反向题、研究假设请向用户确认。")

    idc = next((c for c in df.columns if c in ("序号", "编号", "答卷编号", "ID", "id")), None)
    draft = {
        "_说明": "这是根据数据自动生成的草稿，必须对照题项说明修改：量表名称、简称、反向题、剔除规则、研究假设。以 _ 开头的字段只是提示，运行时忽略。",
        "title": f"{data.stem} 统计分析报告",
        "data": os.path.relpath(data, out),
        **({"sheet": args.sheet} if args.sheet else {}),
        "style": "中文期刊",
        **({"id": idc} if idc else {}),
        "variables": variables,
        "categories": {},
        "scales": scales,
        "screening": {
            "_提示": "剔除规则必须在看结果之前定好，并写进论文方法部分。min_seconds 参考上面的作答时间分布和题量来定。",
            "min_seconds": None,
            **({"time_column": tcol} if tcol else {}),
            "attention": attn_list,
            "straightline": True,
            "duplicates": True,
            "exclude": [],
        },
        "_analyses_提示": "按研究假设补充 ttest / anova / chisq / regression / mediation / chain_mediation / moderation / moderated_mediation；自编量表可加 item_analysis，要报 CR、AVE、区分效度的加 cfa。写法见 references/spec_format.md",
        "analyses": [{"type": "reliability"}, {"type": "efa"}, {"type": "cmb"}, {"type": "describe_corr"}],
    }
    (out / "数据概览.md").write_text("\n".join(md) + "\n", encoding="utf-8")
    dpath = out / "分析方案_草稿.json"
    dpath.write_text(json.dumps(draft, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"已读取 {data.name}：{len(df)} 份问卷，{df.shape[1]} 列")
    print(f"矩阵量表 {len(groups)} 组；疑似注意力检测题 {len(attn_list)} 道；"
          f"疑似反向题 {sum(len(s['reverse']) for s in scales)} 道；说明文件 {len(docs)} 个")
    print(f"数据概览：{out / '数据概览.md'}")
    print(f"分析方案草稿：{dpath}")


# ======================================================================
# run
# ======================================================================

TOP_KEYS = {"title", "data", "sheet", "style", "id", "variables", "categories", "scales", "screening", "analyses"}
SCALE_KEYS = {"name", "code", "items", "reverse", "points", "levels", "score"}
SCREEN_KEYS = {"min_seconds", "time_column", "attention", "straightline", "duplicates", "exclude"}
ANALYSIS_KEYS = {
    "sample": {"vars"},
    "reliability": {"scales"},
    "efa": {"scales", "n_factors"},
    "cmb": set(),
    "describe_corr": {"vars", "method"},
    "ttest": {"group", "groups", "dv", "hypothesis"},
    "anova": {"group", "groups", "dv", "hypothesis"},
    "chisq": {"row", "col", "focus", "hypothesis"},
    "regression": {"dv", "steps", "hypothesis"},
    "mediation": {"x", "m", "y", "covariates", "boot", "seed", "standardize", "hypothesis"},
    "moderation": {"x", "w", "y", "covariates", "hypothesis"},
    "item_analysis": {"scales"},
    "cfa": {"scales", "factors", "compare"},
    "chain_mediation": {"x", "m", "y", "covariates", "boot", "seed", "standardize", "hypothesis"},
    "moderated_mediation": {"x", "m", "w", "y", "model", "covariates", "boot", "seed", "hypothesis"},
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
        raise UserError("分析方案里要写 data（数据文件路径，可以写相对分析方案文件的路径）")
    style = spec.get("style", "中文期刊")
    if style not in ("中文期刊", "APA"):
        raise UserError(f"style 只能是「中文期刊」或「APA」，现在是「{style}」")
    for i, s in enumerate(spec.get("scales") or []):
        _check_keys(s, SCALE_KEYS, f"scales 第 {i + 1} 个量表")
        if s.get("score", "mean") not in ("mean", "sum"):
            raise UserError("量表的 score 只能是 mean（平均分）或 sum（总分）")
    _check_keys(spec.get("screening") or {}, SCREEN_KEYS, "screening")
    if not isinstance(spec.get("variables") or {}, dict):
        raise UserError("variables 应该写成 {\"简称\": \"列名或 V 编号\"}")
    an = spec.get("analyses") or []
    if not isinstance(an, list):
        raise UserError("analyses 应该是列表 […]")
    for i, a in enumerate(an):
        t = a.get("type") if isinstance(a, dict) else None
        if t not in ANALYSIS_KEYS:
            raise UserError(f"analyses 第 {i + 1} 项的 type「{t}」不认识。可用：{'、'.join(ANALYSIS_KEYS)}")
        _check_keys(a, ANALYSIS_KEYS[t] | {"type"}, f"analyses 第 {i + 1} 项（{t}）")
        if t == "describe_corr" and a.get("method", "pearson") not in ("pearson", "spearman"):
            raise UserError(f"analyses 第 {i + 1} 项（describe_corr）的 method 只能是 pearson 或 spearman")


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
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/survey_stats.py" run "{sp}"'


def run(args):
    import analyses as an
    from clean import build
    from report import Report

    spec_path = Path(args.spec).expanduser().resolve()
    if not spec_path.exists():
        raise UserError(f"找不到分析方案文件：{spec_path}")
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        raise UserError(f"分析方案不是合法的 JSON：第 {e.lineno} 行第 {e.colno} 列附近（{e.msg}）。常见原因是漏了逗号、多了逗号或引号不配对")
    validate(spec)
    data = (spec_path.parent / spec["data"]).resolve()
    df = read_table(data, spec.get("sheet"))
    out = Path(args.out).expanduser().resolve() if args.out else spec_path.parent
    out.mkdir(parents=True, exist_ok=True)
    style = spec.get("style", "中文期刊")

    cl = build(df, spec)
    if len(cl.data) < 10:
        raise UserError(f"剔除后只剩 {len(cl.data)} 份有效问卷，无法分析。请检查剔除规则（尤其是 attention 的 expect 和 min_seconds）")
    rep = Report(style)
    today = dt.date.today().isoformat()
    rep.title(spec.get("title") or "问卷数据统计分析报告",
              f"有效样本 «N» = {len(cl.data)}　　生成日期 {today}　　格式：{style}")
    ctx = an.Ctx(cl, rep, spec)
    items = spec.get("analyses") or []
    an.cleaning(ctx)
    samples = [a for a in items if a["type"] == "sample"]
    for a in samples or [{"type": "sample"}]:
        an.sample(ctx, a)
    for i, a in enumerate(items):
        if a["type"] == "sample":
            continue
        try:
            an.RUNNERS[a["type"]](ctx, a)
        except UserError as e:
            raise UserError(f"analyses 第 {i + 1} 项（{a['type']}）：{e}") from e
    an.hypotheses(ctx)
    command = _command(spec_path)
    an.appendix(ctx, command)

    stamp = today
    docx_p = _unique(out / f"分析报告_{stamp}.docx")
    xlsx_p = _unique(out / f"清洗后数据_{stamp}.xlsx")
    log_p = _unique(out / f"分析记录_{stamp}.md")
    rep.save(docx_p)

    mapping = []
    for k, c in cl.variables.items():
        mapping.append([k, c, "分类变量" if k in cl.categories else "数值变量"])
    for s in cl.scales:
        for c, nm in zip(s.items, s.item_names):
            mapping.append([nm, c, f"{s.name}题项" + ("（已反向计分）" if c in s.reverse else "")])
        mapping.append([s.name, f"{s.item_names[0]}–{s.item_names[-1]} 的{'平均分' if s.score == 'mean' else '总分'}", "量表得分"])
    with pd.ExcelWriter(xlsx_p) as w:
        cl.data.to_excel(w, sheet_name="有效数据", index=False)
        cl.excluded.to_excel(w, sheet_name="剔除记录", index=False)
        pd.DataFrame(mapping, columns=["变量", "来源", "说明"]).to_excel(w, sheet_name="变量对照", index=False)

    import scipy
    head = [f"# 分析记录 {dt.datetime.now():%Y-%m-%d %H:%M}", "",
            f"- 分析方案：{spec_path}（md5 {_md5(spec_path)}）",
            f"- 数据文件：{data}（md5 {_md5(data)}）" + (f"，工作表 {spec['sheet']}" if spec.get("sheet") else ""),
            f"- 报告：{docx_p.name}；清洗后数据：{xlsx_p.name}",
            f"- 格式：{style}",
            f"- 环境：Python {platform.python_version()}，numpy {np.__version__}，pandas {pd.__version__}，scipy {scipy.__version__}",
            f"- 复跑命令：`{command}`", "",
            "以下是全部计算结果（比报告保留更多小数位），所有做过的检验都在这里，不论是否显著。"]
    log_p.write_text("\n".join(head + ctx.md) + "\n", encoding="utf-8")

    hist = out / "运行历史.md"
    if not hist.exists():
        hist.write_text("# 运行历史\n\n| 时间 | 报告 | 有效样本 | 分析内容 |\n|---|---|---|---|\n", encoding="utf-8")
    with open(hist, "a", encoding="utf-8") as fh:
        fh.write(f"| {dt.datetime.now():%Y-%m-%d %H:%M} | {docx_p.name} | {len(cl.data)} | {'、'.join(ctx.done)} |\n")

    n_raw = len(cl.raw)
    print(f"原始问卷 {n_raw} 份，剔除 {n_raw - len(cl.data)} 份，有效 {len(cl.data)} 份")
    for r in cl.rules:
        print(f"  - {r['rule']}：符合 {r['hits']} 份，实际剔除 {r['removed']} 份")
    for x in cl.log:
        print(f"  - {x}")
    print("完成的分析：" + "、".join(ctx.done))
    if ctx.hyps:
        print("假设检验：" + "；".join(f"{h[0] or h[1]} {h[2]}" for h in ctx.hyps))
    flags = [c for c in ctx.checks if any(k in c[3] for k in ("不齐", "偏离正态", "存在异方差", "存在共线性", "改用 Fisher", "可能不准确"))]
    if flags:
        print("前提检查有提示：")
        for c in flags:
            print(f"  - {c[0]}｜{c[1]}：{c[3]}")
    print(f"报告：{docx_p}")
    print(f"清洗后数据：{xlsx_p}")
    print(f"分析记录：{log_p}")


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="问卷与统计分析")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("inspect", help="查看数据，生成数据概览和分析方案草稿")
    p.add_argument("data")
    p.add_argument("--sheet")
    p.add_argument("--out")
    zp.add_args(p)
    p = sub.add_parser("run", help="按分析方案生成报告")
    p.add_argument("spec")
    p.add_argument("--out")
    args = ap.parse_args()
    try:
        inspect(args) if args.cmd == "inspect" else run(args)
    except UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        sys.exit(2)


if __name__ == "__main__":
    main()
