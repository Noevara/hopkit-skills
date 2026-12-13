"""按处理方案逐步执行：合并、清洗、去重、匹配、筛选、透视汇总、拆分、格式统一。每一步都记账，供核对用。"""
from __future__ import annotations

import difflib
import re
from collections import defaultdict
from pathlib import Path

from cells import (UserError, as_number, date_style, display, has_fullwidth, id_text, is_blank, lost_precision,
                   norm_key, text_number, to_halfwidth)

STEP_KEYS = {
    "合并": {"表", "结果表", "列名对应"},
    "清洗": {"表", "删除空白行", "去首尾空格", "全角转半角", "向下填充合并单元格", "转成数字", "统一日期", "补齐前导0",
           "标识列转文本"},
    "去重": {"表", "按列", "保留"},
    "匹配": {"表", "查找表", "按列", "查找表的列", "带过来的列"},
    "筛选": {"表", "条件", "满足"},
    "透视汇总": {"表", "行", "列", "值", "结果表"},
    "拆分": {"表", "按列", "拆成"},
    "格式统一": {"表头加粗", "冻结首行", "列宽自适应", "筛选按钮", "日期格式", "数字格式"},
}
TOP_KEYS = {"说明", "输入", "标识列", "步骤", "输出"}
INPUT_KEYS = {"名称", "文件", "工作表", "表头行"}
OUTPUT_KEYS = {"文件夹", "加来源列", "复制原文件", "主表"}
AGG = {"求和": "求和", "合计": "求和", "计数": "计数", "个数": "计数", "平均": "平均", "平均值": "平均",
       "最大": "最大", "最大值": "最大", "最小": "最小", "最小值": "最小"}
OPS = ("等于", "不等于", "包含", "不包含", "大于", "大于等于", "小于", "小于等于", "为空", "不为空", "属于", "不属于")
BLANK_LABEL = "（空白）"


class Ctx:
    def __init__(self, plan, plan_dir: Path):
        self.plan = plan
        self.plan_dir = plan_dir
        self.sources = {}         # 输入表名 → Table（读进来时的样子）
        self.tables = {}          # 当前可用的表
        self.consumed = {}        # 已合并掉的表 → 合并成的表
        self.main = None
        self.ledger = []
        self.removed = {}         # rid → {row, step, reason, table, columns, sheet, dup_of}
        self.pivots = []
        self.splits = []
        self.matches = []
        self.dedups = []
        self.cleans = []
        self.id_cols = set(plan.get("标识列") or [])
        self.fmt = {}
        self.notes = []           # 需要用户留意的事
        self.input_files = []
        self.orig_rids = {}


# ---------------------------------------------------------------- 方案校验

def _keys(d, allowed, where):
    if not isinstance(d, dict):
        raise UserError(f"{where}应该写成 {{…}} 的形式。")
    bad = [k for k in d if not str(k).startswith("_") and k not in allowed]
    if bad:
        raise UserError(f"{where}里有不认识的字段：{'、'.join(bad)}。能用的字段是：{'、'.join(sorted(allowed))}。"
                        "以 _ 开头的字段是备注，可以随便写。")


def validate(plan):
    _keys(plan, TOP_KEYS, "处理方案")
    ins = plan.get("输入")
    if not isinstance(ins, list) or not ins:
        raise UserError("处理方案里的「输入」是空的，至少要写一个要处理的表格文件。")
    names = set()
    for i, d in enumerate(ins, 1):
        _keys(d, INPUT_KEYS, f"「输入」第 {i} 项")
        if not d.get("文件"):
            raise UserError(f"「输入」第 {i} 项没写「文件」。")
        n = d.get("名称") or Path(d["文件"]).stem
        if n in names:
            raise UserError(f"「输入」里有两个表都叫「{n}」，请给它们起不同的「名称」。")
        names.add(n)
        hr = d.get("表头行")
        if hr is not None and (not isinstance(hr, int) or hr < 1):
            raise UserError(f"「输入」第 {i} 项的「表头行」要写成 1、2、3 这样的行号。")
    if not isinstance(plan.get("标识列", []), list):
        raise UserError("「标识列」要写成列表，例如 [\"学号\", \"身份证号\"]。")
    steps = plan.get("步骤") or []
    if not isinstance(steps, list):
        raise UserError("「步骤」要写成列表 […]。")
    for i, st in enumerate(steps, 1):
        t = st.get("类型") if isinstance(st, dict) else None
        if t not in STEP_KEYS:
            near = difflib.get_close_matches(str(t), list(STEP_KEYS), n=1, cutoff=0.3)
            raise UserError(f"第 {i} 步的「类型」写的是「{t}」，不认识。能用的有：{'、'.join(STEP_KEYS)}"
                            + (f"（是不是「{near[0]}」？）" if near else "") + "。")
        _keys(st, STEP_KEYS[t] | {"类型"}, f"第 {i} 步（{t}）")
    _keys(plan.get("输出") or {}, OUTPUT_KEYS, "「输出」")


# ---------------------------------------------------------------- 小工具

def table(ctx, st, i, key="表"):
    name = st.get(key) or (ctx.main if key == "表" else None)
    if not name:
        raise UserError(f"第 {i} 步没写「{key}」。")
    if name in ctx.consumed:
        raise UserError(f"第 {i} 步要处理「{name}」，但它已经合并进「{ctx.consumed[name]}」了，请改成「{ctx.consumed[name]}」。")
    if name not in ctx.tables:
        near = difflib.get_close_matches(name, list(ctx.tables), n=3, cutoff=0.3)
        raise UserError(f"第 {i} 步要处理的表「{name}」不存在。现在有的表：{'、'.join(ctx.tables)}"
                        + (f"（最接近的是「{near[0]}」）" if near else "") + "。")
    return ctx.tables[name]


def column(t, ref, i, what="列"):
    if not isinstance(ref, str) or not ref.strip():
        raise UserError(f"第 {i} 步的{what}要写列名。")
    if ref in t.columns:
        return ref
    near = difflib.get_close_matches(ref, t.columns, n=3, cutoff=0.3)
    raise UserError(f"第 {i} 步：表「{t.name}」里没有「{ref}」这一列。"
                    + (f"最接近的是：{'、'.join(near)}。" if near else f"现有的列：{'、'.join(t.columns[:20])}。"))


def as_list(v):
    if v is None:
        return []
    return v if isinstance(v, list) else [v]


def entry(i, typ, t):
    return {"no": i, "type": typ, "table": t.name, "in": [r.rid for r in t.rows], "out": None, "removed": [],
            "mods": defaultdict(list), "notes": [], "desc": ""}


def remove(ctx, E, t, row, reason, sheet, dup_of=None):
    ctx.removed[row.rid] = {"row": row, "step": E["no"], "reason": reason, "table": t.name,
                            "columns": list(t.columns), "sheet": sheet, "dup_of": dup_of}
    E["removed"].append((row.rid, reason))


def where(row):
    return f"{row.file}{'／' + row.sheet if row.sheet else ''} 第 {row.rowno} 行"


# ---------------------------------------------------------------- 读入

def load_inputs(ctx):
    from xlio import md5, read_sheets, to_table
    cache = {}
    first = None
    for i, d in enumerate(ctx.plan["输入"], 1):
        f = (ctx.plan_dir / d["文件"]).resolve()
        name = d.get("名称") or f.stem
        if f not in cache:
            cache[f] = read_sheets(f)
            ctx.input_files.append(f)
        shs = cache[f]
        if d.get("工作表"):
            sh = next((s for s in shs if s.name == d["工作表"]), None)
            if sh is None:
                raise UserError(f"「{f.name}」里没有工作表「{d['工作表']}」。现有的工作表：{'、'.join(s.name for s in shs)}。")
        else:
            sh = shs[0]
        t = to_table(sh, name, d.get("表头行"))
        fp = d.get("_指纹")
        if fp and fp != md5(f):
            ctx.notes.append(f"「{f.name}」在体检之后被改过，本次按改过以后的内容处理。最好重新体检一次，看看列名和问题有没有变。")
        ctx.sources[name] = t
        ctx.tables[name] = t
        ctx.orig_rids[name] = [r.rid for r in t.rows]
        first = first or name
    out = ctx.plan.get("输出") or {}
    ctx.main = out.get("主表") or first
    if out.get("主表") and out["主表"] not in ctx.tables:
        ctx.main_pending = out["主表"]


# ---------------------------------------------------------------- 合并

def do_merge(ctx, st, i):
    names = as_list(st.get("表"))
    if len(names) < 2:
        raise UserError(f"第 {i} 步（合并）的「表」至少要写两张表。")
    ts = [table(ctx, {"表": n}, i) for n in names]
    mp = st.get("列名对应") or {}
    if not isinstance(mp, dict):
        raise UserError(f"第 {i} 步（合并）的「列名对应」要写成 {{\"原列名\": \"合并后的列名\"}}。")
    allc = {c for t in ts for c in t.columns}
    for k in mp:
        if k not in allc:
            near = difflib.get_close_matches(k, list(allc), n=2, cutoff=0.4)
            raise UserError(f"第 {i} 步（合并）：「列名对应」里的「{k}」在这几张表里都没有"
                            + (f"（最接近的是「{near[0]}」）" if near else "") + "。")
    res = st.get("结果表") or "合并结果"
    if res in ctx.tables and res not in names:
        raise UserError(f"第 {i} 步（合并）：已经有一张表叫「{res}」，请给「结果表」换个名字。")
    E = {"no": i, "type": "合并", "table": res, "in": [r.rid for t in ts for r in t.rows], "removed": [],
         "mods": defaultdict(list), "notes": [], "sources": names}
    cols, rows = [], []
    for t in ts:
        seen = {}
        for c in t.columns:
            m = mp.get(c, c)
            if m in seen:
                raise UserError(f"第 {i} 步（合并）：表「{t.name}」里的「{seen[m]}」和「{c}」都对应到了「{m}」，一张表里两列不能合成一列。")
            seen[m] = c
            if m not in cols:
                cols.append(m)
        for r in t.rows:
            r.vals = {mp.get(c, c): v for c, v in r.vals.items()}
            r.cmap = {mp.get(c, c): o for c, o in r.cmap.items()}
            rows.append(r)
    from xlio import Table
    nt = Table(res, cols, rows, origins=set().union(*(t.origins for t in ts)))
    for t in ts:
        del ctx.tables[t.name]
        ctx.consumed[t.name] = res
    ctx.tables[res] = nt
    ctx.main = res
    E["out"] = [r.rid for r in rows]
    renamed = [f"「{k}」→「{v}」" for k, v in mp.items()]
    E["desc"] = (f"把 {'、'.join('「' + n + '」' for n in names)} 共 {len(ts)} 张表按列名上下拼成「{res}」，共 {len(cols)} 列"
                 + (f"；列名对应：{'，'.join(renamed)}" if renamed else ""))
    only = [c for c in cols if sum(any(mp.get(x, x) == c for x in t.columns) for t in ts) < len(ts)]
    if only:
        E["notes"].append(f"这些列只在部分表里有，其他表的行这几列留空：{'、'.join(only)}")
    return E


# ---------------------------------------------------------------- 清洗

def do_clean(ctx, st, i):
    t = table(ctx, st, i)
    E = entry(i, "清洗", t)
    ids = [c for c in t.columns if c in ctx.id_cols]
    fill = [column(t, c, i) for c in as_list(st.get("向下填充合并单元格"))]
    tonum = [column(t, c, i) for c in as_list(st.get("转成数字"))]
    dates = [column(t, c, i) for c in as_list(st.get("统一日期"))]
    pad = st.get("补齐前导0") or {}
    if not isinstance(pad, dict):
        raise UserError(f"第 {i} 步（清洗）的「补齐前导0」要写成 {{\"学号\": 10}}，意思是学号补足 10 位。")
    for c, L in pad.items():
        column(t, c, i)
        if not isinstance(L, int) or not 2 <= L <= 30:
            raise UserError(f"第 {i} 步（清洗）：「补齐前导0」里「{c}」的位数要写成整数，如 10。")
    for c in tonum:
        if c in ctx.id_cols:
            raise UserError(f"第 {i} 步（清洗）：「{c}」是标识列（学号、身份证号、手机号一类），不能转成数字，否则会丢掉开头的 0 或变成科学计数法。"
                            "请把它从「转成数字」里删掉。")
    for c in fill:
        if any(isinstance(as_number(r.vals.get(c)), (int, float)) and not isinstance(r.vals.get(c), str)
               for r in t.rows if not is_blank(r.vals.get(c))):
            raise UserError(f"第 {i} 步（清洗）：「{c}」是数字列，合并单元格向下填充会让同一个数重复出现、合计变大，不能这样填。"
                            "请把它从「向下填充合并单元格」里删掉，到原表里核实每一行应该是多少。")
    strip = st.get("去首尾空格", True)
    half = st.get("全角转半角", True)
    id_text_on = st.get("标识列转文本", True)
    descs = []

    def mod(kind, r, c, old, new):
        E["mods"][kind].append((r.rid, c, old, new))
        r.vals[c] = new

    keep = []
    if st.get("删除空白行", True):
        for r in t.rows:
            if all(is_blank(v) for v in r.vals.values()) and not r.mfill:
                remove(ctx, E, t, r, "完全空白行", "被删除的空白行")
            else:
                keep.append(r)
        t.rows = keep
        descs.append("删除完全空白的行")
    for r in t.rows:
        for c in fill:
            o = r.cmap.get(c)
            if o in r.mfill and is_blank(r.vals.get(c)) and not is_blank(r.mfill[o]):
                mod("向下填充合并单元格", r, c, r.vals.get(c), r.mfill[o])
        for c in t.columns:
            v = r.vals.get(c)
            if isinstance(v, str):
                if strip and v != v.strip():
                    mod("去首尾空格", r, c, v, v.strip())
                    v = r.vals[c]
                if half and has_fullwidth(v):
                    mod("全角转半角", r, c, v, to_halfwidth(v))
            elif half and isinstance(v, str):
                pass
        for c in ids:
            v = r.vals.get(c)
            if id_text_on and v is not None and not isinstance(v, str):
                mod("标识列转成文本", r, c, v, id_text(v))
            v = r.vals.get(c)
            if lost_precision(r.raw.get(r.cmap.get(c))):
                E["notes"].append(f"{where(r)}「{c}」是「{display(r.raw.get(r.cmap.get(c)))}」，号码的后几位在原表里就已经丢了，"
                                  "原样保留，需要回原始来源补正")
            if c in pad and isinstance(v, str) and v.isdigit() and len(v) < pad[c]:
                mod("补齐前导0", r, c, v, v.zfill(pad[c]))
        for c in tonum:
            v = r.vals.get(c)
            if isinstance(v, str) and not is_blank(v):
                n = text_number(v)
                if n is None:
                    E["notes"].append(f"{where(r)}「{c}」是「{v}」，不是数字，原样保留")
                else:
                    mod("文本转成数字", r, c, v, n)
        for c in dates:
            v = r.vals.get(c)
            if is_blank(v):
                continue
            stl, d = date_style(v, True)
            if d is None:
                E["notes"].append(f"{where(r)}「{c}」是「{display(v)}」，认不出是哪一天，原样保留")
            elif d != v or type(d) is not type(v):
                mod("日期统一", r, c, v, d)
    for k, label in (("去首尾空格", "去掉首尾空格"), ("全角转半角", "全角转半角")):
        if st.get(k, True):
            descs.append(label)
    if fill:
        descs.append(f"拆开合并单元格并向下填充（{'、'.join(fill)}）")
    if ids and id_text_on:
        descs.append(f"标识列保持文本（{'、'.join(ids)}）")
    if pad:
        descs.append("补齐前导 0（" + "、".join(f"{c} 补足 {L} 位" for c, L in pad.items()) + "）")
    if tonum:
        descs.append(f"文字转成数字（{'、'.join(tonum)}）")
    if dates:
        descs.append(f"日期统一成 YYYY-MM-DD（{'、'.join(dates)}）")
    E["desc"] = f"清洗「{t.name}」：" + "；".join(descs)
    E["out"] = [r.rid for r in t.rows]
    ctx.cleans.append({"no": i, "table": t.name, "fill": fill, "tonum": tonum, "dates": dates, "pad": dict(pad),
                       "strip": strip, "half": half, "idtext": id_text_on})
    return E


# ---------------------------------------------------------------- 去重

def do_dedup(ctx, st, i):
    t = table(ctx, st, i)
    cols = [column(t, c, i) for c in as_list(st.get("按列"))]
    if not cols:
        raise UserError(f"第 {i} 步（去重）要写「按列」：按哪几列判断是重复的，例如 [\"学号\"]。")
    keep = st.get("保留", "第一条")
    if keep not in ("第一条", "最后一条"):
        raise UserError(f"第 {i} 步（去重）的「保留」只能是「第一条」或「最后一条」。")
    E = entry(i, "去重", t)
    seen, kept, blank = {}, [], 0
    order = t.rows if keep == "第一条" else list(reversed(t.rows))
    drop = {}
    for r in order:
        k = tuple(norm_key(r.vals.get(c)) for c in cols)
        if any(x is None for x in k):
            blank += 1
            continue
        if k in seen:
            drop[r.rid] = seen[k]
        else:
            seen[k] = r
    for r in t.rows:
        if r.rid in drop:
            o = drop[r.rid]
            remove(ctx, E, t, r, f"与 {where(o)} 重复（{'、'.join(cols)} 相同，保留{keep}）", "被删除的重复行", o.rid)
        else:
            kept.append(r)
    t.rows = kept
    E["out"] = [r.rid for r in kept]
    E["desc"] = f"在「{t.name}」里按「{'、'.join(cols)}」去重，相同的只保留{keep}"
    if blank:
        E["notes"].append(f"有 {blank} 行的「{'、'.join(cols)}」是空的，没法判断是否重复，全部保留")
    ctx.dedups.append({"no": i, "table": t.name, "cols": cols, "keep": keep})
    ctx.main = t.name
    return E


# ---------------------------------------------------------------- 匹配

def do_match(ctx, st, i):
    t = table(ctx, st, i)
    lk = table(ctx, st, i, "查找表")
    if lk is t:
        raise UserError(f"第 {i} 步（匹配）：「查找表」不能和「表」是同一张。")
    key = column(t, st.get("按列"), i, "「按列」")
    lkey = column(lk, st.get("查找表的列") or key, i, "「查找表的列」")
    bring = [column(lk, c, i, "「带过来的列」") for c in as_list(st.get("带过来的列"))]
    if not bring:
        raise UserError(f"第 {i} 步（匹配）要写「带过来的列」：从查找表里把哪些列带过来。")
    E = entry(i, "匹配", t)
    index = defaultdict(list)
    for r in lk.rows:
        k = norm_key(r.vals.get(lkey))
        if k:
            index[k].append(r)
    names = {}
    for c in bring:
        n = c if c not in t.columns else f"{c}（{lk.name}）"
        names[c] = n
    status_col = "匹配情况" if "匹配情况" not in t.columns else f"匹配情况（{lk.name}）"
    t.columns += [names[c] for c in bring] + [status_col]
    unmatched, multi, used, nmatch, blank = [], [], set(), 0, 0
    for r in t.rows:
        k = norm_key(r.vals.get(key))
        hits = index.get(k, []) if k else []
        for c in bring:
            r.vals[names[c]] = None
        if not k:
            r.vals[status_col] = f"「{key}」为空，没有匹配"
            blank += 1
            unmatched.append(r)
        elif not hits:
            r.vals[status_col] = "匹配不上"
            unmatched.append(r)
        elif len(hits) > 1 and len({tuple(display(h.vals.get(c)) for c in bring) for h in hits}) > 1:
            r.vals[status_col] = f"查找表里有 {len(hits)} 条，内容不同，没有带入"
            multi.append((r, hits))
            used.update(h.rid for h in hits)
        else:
            for c in bring:
                r.vals[names[c]] = hits[0].vals.get(c)
            r.vals[status_col] = "匹配成功" if len(hits) == 1 else f"匹配成功（查找表里有 {len(hits)} 条相同的）"
            nmatch += 1
            used.update(h.rid for h in hits)
    spare = [r for r in lk.rows if r.rid not in used and norm_key(r.vals.get(lkey))]
    E["out"] = [r.rid for r in t.rows]
    E["desc"] = (f"按「{key}」到「{lk.name}」的「{lkey}」里查找，带过来 {'、'.join(bring)}；"
                 f"匹配成功 {nmatch} 行，匹配不上 {len(unmatched)} 行，一对多 {len(multi)} 行")
    E["match"] = {"ok": nmatch, "unmatched": len(unmatched), "multi": len(multi), "spare": len(spare)}
    if spare:
        E["notes"].append(f"「{lk.name}」里有 {len(spare)} 行在「{t.name}」里找不到对应（见「查找表里没用上的」工作表）")
    ctx.matches.append({"no": i, "table": t.name, "lookup": lk.name, "key": key, "lkey": lkey, "bring": bring,
                        "names": names, "status": status_col, "unmatched": unmatched, "multi": multi, "spare": spare})
    ctx.main = t.name
    return E


# ---------------------------------------------------------------- 筛选

def _cmp_val(v):
    n = as_number(v)
    if n is not None:
        return ("n", n)
    st, d = date_style(v, True) if not isinstance(v, (int, float)) else (None, None)
    if d is not None:
        import datetime as _dt
        return ("d", d if isinstance(d, _dt.datetime) else _dt.datetime.combine(d, _dt.time()))
    return None


def cond_ok(row, c, op, val):
    v = row.vals.get(c)
    if op == "为空":
        return is_blank(v)
    if op == "不为空":
        return not is_blank(v)
    if op in ("属于", "不属于"):
        hit = norm_key(v) in {norm_key(x) for x in as_list(val)}
        return hit if op == "属于" else not hit
    if op in ("包含", "不包含"):
        hit = not is_blank(v) and to_halfwidth(str(val)) in to_halfwidth(display(v))
        return hit if op == "包含" else not hit
    if op in ("等于", "不等于"):
        a, b = _cmp_val(v), _cmp_val(val)
        same = (a == b) if (a and b and a[0] == b[0]) else (norm_key(v) == norm_key(val))
        return same if op == "等于" else not same
    a, b = _cmp_val(v), _cmp_val(val)
    if not a or not b or a[0] != b[0]:
        return False
    return {"大于": a[1] > b[1], "大于等于": a[1] >= b[1], "小于": a[1] < b[1], "小于等于": a[1] <= b[1]}[op]


def do_filter(ctx, st, i):
    t = table(ctx, st, i)
    conds = st.get("条件")
    if isinstance(conds, dict):
        conds = [conds]
    if not conds:
        raise UserError(f"第 {i} 步（筛选）要写「条件」，例如 [{{\"列\": \"学院\", \"是\": \"等于\", \"值\": \"文学院\"}}]。")
    parsed = []
    for c in conds:
        if not isinstance(c, dict):
            raise UserError(f"第 {i} 步（筛选）的每个条件要写成 {{\"列\": …, \"是\": …, \"值\": …}}。")
        col = column(t, c.get("列"), i)
        op = c.get("是", "等于")
        if op not in OPS:
            raise UserError(f"第 {i} 步（筛选）：条件里的「是」写的是「{op}」，只能是：{'、'.join(OPS)}。")
        if op not in ("为空", "不为空") and "值" not in c:
            raise UserError(f"第 {i} 步（筛选）：条件「{col} {op}」少了「值」。")
        parsed.append((col, op, c.get("值")))
    mode = st.get("满足", "全部")
    if mode not in ("全部", "任一"):
        raise UserError(f"第 {i} 步（筛选）的「满足」只能是「全部」（所有条件都满足才保留）或「任一」（满足一个就保留）。")
    E = entry(i, "筛选", t)
    text = (" 并且 " if mode == "全部" else " 或者 ").join(
        f"{c} {op}" + ("" if op in ("为空", "不为空") else f" {'、'.join(map(str, as_list(v)))}") for c, op, v in parsed)
    kept = []
    for r in t.rows:
        res = [cond_ok(r, *p) for p in parsed]
        if (all(res) if mode == "全部" else any(res)):
            kept.append(r)
        else:
            remove(ctx, E, t, r, f"不满足条件：{text}", "被筛掉的行")
    t.rows = kept
    E["out"] = [r.rid for r in kept]
    E["desc"] = f"在「{t.name}」里只保留满足「{text}」的行"
    ctx.main = t.name
    return E


# ---------------------------------------------------------------- 透视汇总

def group_label(v):
    return BLANK_LABEL if is_blank(v) else display(norm_key(v) if isinstance(v, str) else v)


def _sort_key(s):
    return [(0, int(x), "") if x.isdigit() else (1, 0, x) for x in re.split(r"(\d+)", s) if x] if s != BLANK_LABEL \
        else [(2, 0, "")]


def aggregate(how, vals):
    nums = [as_number(v) for v in vals if not is_blank(v)]
    nums = [x for x in nums if x is not None]
    if how == "计数":
        return sum(not is_blank(v) for v in vals)
    if not nums:
        return None
    if how == "求和":
        s = sum(nums)
        return round(s, 10) if isinstance(s, float) else s
    if how == "平均":
        return sum(nums) / len(nums)
    return max(nums) if how == "最大" else min(nums)


def do_pivot(ctx, st, i):
    t = table(ctx, st, i)
    rf = [column(t, c, i, "「行」") for c in as_list(st.get("行"))]
    cf = st.get("列")
    cf = column(t, cf, i, "「列」") if cf else None
    specs = st.get("值")
    if isinstance(specs, dict):
        specs = [specs]
    if not rf:
        raise UserError(f"第 {i} 步（透视汇总）要写「行」：按哪一列分组，例如 [\"学院\"]。")
    if not specs:
        raise UserError(f"第 {i} 步（透视汇总）要写「值」，例如 [{{\"列\": \"金额\", \"方式\": \"求和\"}}]。")
    vs = []
    for s in specs:
        if not isinstance(s, dict):
            raise UserError(f"第 {i} 步（透视汇总）的「值」每一项要写成 {{\"列\": …, \"方式\": …}}。")
        how = AGG.get(s.get("方式", "求和"))
        if not how:
            raise UserError(f"第 {i} 步（透视汇总）：「方式」写的是「{s.get('方式')}」，只能是 求和、计数、平均、最大、最小。")
        c = column(t, s["列"], i, "「值」") if s.get("列") else None
        if c is None and how != "计数":
            raise UserError(f"第 {i} 步（透视汇总）：「{how}」要写对哪一列{how}。")
        vs.append((c, how, s.get("名称") or (f"{c}{how}" if c else "行数")))
    E = entry(i, "透视汇总", t)
    groups = defaultdict(list)
    for r in t.rows:
        groups[tuple(group_label(r.vals.get(c)) for c in rf)].append(r)
    gkeys = sorted(groups, key=lambda k: [_sort_key(x) for x in k])
    cvals = sorted({group_label(r.vals.get(cf)) for r in t.rows}, key=_sort_key) if cf else [None]
    multi_v = len(vs) > 1

    def head(cv, name):
        if cv is None:
            return name
        return f"{cv}｜{name}" if multi_v else cv

    header = list(rf) + [head(cv, n) for cv in cvals for (_, _, n) in vs]
    if cf:
        header += [f"总计｜{n}" if multi_v else "总计" for (_, _, n) in vs]

    def cell(rows, c, how):
        return aggregate(how, [r.vals.get(c) for r in rows] if c else [1] * len(rows))

    data = []
    for k in gkeys:
        rows = groups[k]
        line = list(k)
        for cv in cvals:
            sub = rows if cv is None else [r for r in rows if group_label(r.vals.get(cf)) == cv]
            line += [cell(sub, c, how) if sub else (0 if how == "计数" else None) for c, how, _ in vs]
        if cf:
            line += [cell(rows, c, how) for c, how, _ in vs]
        data.append(line)
    total = ["总计"] + [""] * (len(rf) - 1)
    for cv in cvals:
        sub = t.rows if cv is None else [r for r in t.rows if group_label(r.vals.get(cf)) == cv]
        total += [cell(sub, c, how) for c, how, _ in vs]
    if cf:
        total += [cell(t.rows, c, how) for c, how, _ in vs]
    data.append(total)
    for c, how, n in vs:
        if c and how != "计数":
            bad = [r for r in t.rows if not is_blank(r.vals.get(c)) and as_number(r.vals.get(c)) is None]
            if bad:
                E["notes"].append(f"「{c}」有 {len(bad)} 个值不是数字（如 {where(bad[0])}「{display(bad[0].vals.get(c))}」），"
                                  f"{how}时没有算进去")
    name = st.get("结果表") or f"按{'、'.join(rf)}汇总"
    E["out"] = E["in"]
    E["desc"] = (f"对「{t.name}」做透视汇总：按「{'、'.join(rf)}」分组" + (f"、按「{cf}」分列" if cf else "")
                 + "，" + "、".join(f"{c or '行'}{how}" for c, how, _ in vs) + f"，结果放在工作表「{name}」")
    ctx.pivots.append({"no": i, "table": t.name, "rows": rf, "col": cf, "vals": vs, "header": header, "data": data,
                       "name": name, "cvals": cvals})
    return E


# ---------------------------------------------------------------- 拆分

_BAD_SHEET = re.compile(r"[\[\]:*?/\\]")
_BAD_FILE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def do_split(ctx, st, i):
    t = table(ctx, st, i)
    c = column(t, st.get("按列"), i, "「按列」")
    mode = st.get("拆成", "工作表")
    if mode not in ("工作表", "文件"):
        raise UserError(f"第 {i} 步（拆分）的「拆成」只能是「工作表」或「文件」。")
    E = entry(i, "拆分", t)
    parts = defaultdict(list)
    for r in t.rows:
        parts[group_label(r.vals.get(c))].append(r)
    keys = sorted(parts, key=_sort_key)
    E["out"] = E["in"]
    E["desc"] = f"把「{t.name}」按「{c}」拆成 {len(keys)} 个{mode}：" + "、".join(f"{k}（{len(parts[k])} 行）" for k in keys)
    ctx.splits.append({"no": i, "table": t.name, "col": c, "mode": mode,
                       "parts": [(k, [r.rid for r in parts[k]]) for k in keys]})
    return E


def do_format(ctx, st, i):
    ctx.fmt.update({k: v for k, v in st.items() if k != "类型" and not k.startswith("_")})
    E = {"no": i, "type": "格式统一", "table": "", "in": None, "out": None, "removed": [], "mods": {}, "notes": [],
         "desc": "统一格式：" + "、".join(k for k, v in st.items() if v and k not in ("类型",) and not k.startswith("_"))}
    return E


STEPS = {"合并": do_merge, "清洗": do_clean, "去重": do_dedup, "匹配": do_match, "筛选": do_filter,
         "透视汇总": do_pivot, "拆分": do_split, "格式统一": do_format}


def run_steps(ctx):
    for i, st in enumerate(ctx.plan.get("步骤") or [], 1):
        E = STEPS[st["类型"]](ctx, st, i)
        ctx.ledger.append(E)
    pend = getattr(ctx, "main_pending", None)
    if pend:
        if pend not in ctx.tables:
            raise UserError(f"「输出」里的「主表」写的是「{pend}」，但处理完以后没有这张表。现在有：{'、'.join(ctx.tables)}。")
        ctx.main = pend
    if ctx.main in ctx.consumed:
        ctx.main = ctx.consumed[ctx.main]
