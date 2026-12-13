"""核对：处理完以后，重新读原文件和写出来的结果文件，逐项独立对账。任何一项对不上，结果就不能用。

核对不看处理时记下的「改了什么」，而是从原文件出发，按处理方案重新推一遍每一格应该是什么，再和结果文件里实际写的比。
"""
from __future__ import annotations

import datetime as dt
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path

from cells import (as_number, date_style, display, has_fullwidth, id_text, is_blank, lost_precision, norm_key, short,
                   text_number, to_halfwidth)
from steps import as_list, group_label
from writer import to_cell

INF = 10 ** 9


def new_check(name):
    return {"name": name, "ok": True, "summary": "", "problems": []}


def fail(c, msg):
    c["ok"] = False
    c["problems"].append(msg)


def same(a, b):
    if is_blank(a) and is_blank(b):
        return True
    if is_blank(a) or is_blank(b):
        return False
    if isinstance(a, bool) or isinstance(b, bool):
        return type(a) is type(b) and a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-9 * max(1.0, abs(a), abs(b))
    if isinstance(a, (dt.date, dt.datetime)) and isinstance(b, (dt.date, dt.datetime)):
        def norm(x):
            return x if isinstance(x, dt.datetime) else dt.datetime.combine(x, dt.time())
        return norm(a) == norm(b)
    if isinstance(a, str) and isinstance(b, str):
        return a == b
    return False


def dec(x):
    return Decimal(repr(x)) if isinstance(x, float) else Decimal(x)


def num_text(x):
    if x is None:
        return "（空）"
    x = x.normalize() if isinstance(x, Decimal) else x
    s = f"{x:,f}" if isinstance(x, Decimal) else f"{x:,}"
    return s


# ---------------------------------------------------------------- 从原文件重新推算

class Model:
    def __init__(self, ctx):
        from xlio import read_sheets, to_table
        self.ctx = ctx
        plan = ctx.plan
        self.id_cols = set(plan.get("标识列") or [])
        self.fresh, self.rows = {}, {}
        cache = {}
        for d in plan["输入"]:
            f = (ctx.plan_dir / d["文件"]).resolve()
            name = d.get("名称") or f.stem
            if f not in cache:
                cache[f] = read_sheets(f)
            shs = cache[f]
            sh = next(s for s in shs if s.name == d["工作表"]) if d.get("工作表") else shs[0]
            t = to_table(sh, name, d.get("表头行"))
            self.fresh[name] = t
            for r in t.rows:
                self.rows[r.rid] = (name, r)
        steps = plan.get("步骤") or []
        self.merges = [(i, set(as_list(st.get("表"))), st.get("结果表") or "合并结果", st.get("列名对应") or {})
                       for i, st in enumerate(steps, 1) if st["类型"] == "合并"]
        tab_of = {E["no"]: E["table"] for E in ctx.ledger}
        self.cleans = [(i, st, tab_of.get(i)) for i, st in enumerate(steps, 1) if st["类型"] == "清洗"]
        self._oc = {}

    def table_at(self, src, k):
        cur = src
        for no, ts, res, _ in self.merges:
            if no >= k:
                break
            if cur in ts:
                cur = res
        return cur

    def name_at(self, src, col, k):
        cur = src
        for no, ts, res, mp in self.merges:
            if no >= k:
                break
            if cur in ts:
                col, cur = mp.get(col, col), res
        return col

    def orig_col(self, src, name, k):
        key = (src, name, k)
        if key not in self._oc:
            self._oc[key] = next((o for o in self.fresh[src].columns if self.name_at(src, o, k) == name), None)
        return self._oc[key]

    def has(self, rid, name, k=INF):
        src = self.rows[rid][0]
        return self.orig_col(src, name, k) is not None

    def raw(self, rid, name, k=INF):
        src, row = self.rows[rid]
        o = self.orig_col(src, name, k)
        return None if o is None else row.raw.get(o)

    def expected(self, rid, name, k=INF):
        """原文件里这一格，按处理方案做到第 k 步之前，应该是什么。"""
        src, row = self.rows[rid]
        o = self.orig_col(src, name, k)
        if o is None:
            return None
        v = row.raw.get(o)
        for no, st, tname in self.cleans:
            if no >= k:
                break
            if self.table_at(src, no) != tname:
                continue
            cn = self.name_at(src, o, no)
            pad = st.get("补齐前导0") or {}
            if cn in as_list(st.get("向下填充合并单元格")) and is_blank(v) and o in row.mfill and not is_blank(row.mfill[o]):
                v = row.mfill[o]
            if isinstance(v, str):
                if st.get("去首尾空格", True):
                    v = v.strip()
                if st.get("全角转半角", True) and has_fullwidth(v):
                    v = to_halfwidth(v)
            if cn in self.id_cols:
                if st.get("标识列转文本", True) and v is not None and not isinstance(v, str):
                    v = id_text(v)
                if cn in pad and isinstance(v, str) and v.isdigit() and len(v) < pad[cn]:
                    v = v.zfill(pad[cn])
            if cn in as_list(st.get("转成数字")) and isinstance(v, str) and not is_blank(v):
                n = text_number(v)
                if n is not None:
                    v = n
            if cn in as_list(st.get("统一日期")) and not is_blank(v):
                _, d = date_style(v, True)
                if d is not None:
                    v = d
        return v

    def filled(self, name):
        return any(name in [self.name_at(s, o, INF) for s in self.fresh for o in self.fresh[s].columns
                            if self.name_at(s, o, no) in as_list(st.get("向下填充合并单元格"))]
                   for no, st, _ in self.cleans)

    def where(self, rid):
        src, r = self.rows[rid]
        return f"「{r.file}」" + (f"／{r.sheet}" if r.sheet else "") + f" 第 {r.rowno} 行"


def read_sheet(ws, n_expected=None):
    """读回一个工作表。写的时候整行都空的行也留了一个带格式的空格子，所以这里读到几行就是几行，不补。"""
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []
    header = [h for h in rows[0]]
    data = [list(r) + [None] * (len(header) - len(r)) for r in rows[1:]]
    return header, data


# ---------------------------------------------------------------- 各项核对

def verify(ctx, W, hashes_before):
    from openpyxl import load_workbook
    from xlio import md5
    M = Model(ctx)
    checks = []
    rm = {}
    for t in list(ctx.sources.values()) + list(ctx.tables.values()):
        for r in t.rows:
            rm[r.rid] = r
    for rid, rec in ctx.removed.items():
        rm[rid] = rec["row"]

    # 1 原文件
    c = new_check("原文件没有改动")
    for f, h in hashes_before.items():
        if not f.exists():
            fail(c, f"「{f.name}」处理后找不到了")
        elif md5(f) != h:
            fail(c, f"「{f.name}」处理前后内容不一样（指纹变了）")
    c["summary"] = f"{len(hashes_before)} 个原文件处理前后逐字节一致" if c["ok"] else "有原文件被改动"
    checks.append(c)

    # 2 结果文件能打开
    c = new_check("结果文件能正常打开")
    wb = None
    try:
        wb = load_workbook(W["path"], data_only=True)
    except Exception as e:  # noqa: BLE001
        fail(c, f"「{W['path'].name}」打不开（{type(e).__name__}）")
    sheets = {}
    if wb is not None:
        for n, s in W["sheets"].items():
            if n not in wb.sheetnames:
                fail(c, f"工作表「{n}」没有写进去")
                continue
            want = len(s["rids"]) if "rids" in s else s["rows"]
            hdr, data = read_sheet(wb[n], want)
            sheets[n] = (hdr, data)
            if list(hdr) != list(s["header"]):
                fail(c, f"工作表「{n}」的表头和应写的不一致")
            if len(data) != want:
                fail(c, f"工作表「{n}」应有 {want} 行数据，实际 {len(data)} 行")
    files = []
    for f in W["files"]:
        try:
            w2 = load_workbook(f["path"], data_only=True)
            hdr, data = read_sheet(w2.worksheets[0], len(f["rids"]))
            files.append((f, hdr, data))
            if len(data) != len(f["rids"]):
                fail(c, f"「{f['path'].name}」应有 {len(f['rids'])} 行数据，实际 {len(data)} 行")
        except Exception as e:  # noqa: BLE001
            fail(c, f"「{f['path'].name}」打不开（{type(e).__name__}）")
    c["summary"] = (f"{len(W['sheets'])} 个工作表" + (f"、{len(W['files'])} 个拆分文件" if W["files"] else "")
                    + "都能重新打开，行数和表头都对") if c["ok"] else "结果文件有问题"
    checks.append(c)

    # 3 每一步行数守恒
    c = new_check("每一步行数对得上")
    n_steps = 0
    for E in ctx.ledger:
        if E.get("in") is None:
            continue
        n_steps += 1
        ins, outs, rem = E["in"], E["out"] or [], [x for x, _ in E["removed"]]
        dup_out = [x for x, k in Counter(outs).items() if k > 1]
        if dup_out:
            fail(c, f"第 {E['no']} 步（{E['type']}）处理后有 {len(dup_out)} 行重复出现，如 {M.where(dup_out[0]) if dup_out[0] in M.rows else dup_out[0]}")
        if len(ins) != len(outs) + len(rem):
            fail(c, f"第 {E['no']} 步（{E['type']}）：处理前 {len(ins)} 行，处理后 {len(outs)} 行 + 删掉 {len(rem)} 行 = "
                    f"{len(outs) + len(rem)} 行，对不上")
        lost = set(ins) - set(outs) - set(rem)
        extra = (set(outs) | set(rem)) - set(ins)
        for x in list(lost)[:5]:
            fail(c, f"第 {E['no']} 步（{E['type']}）：{M.where(x) if x in M.rows else x} 不见了，既没保留也没记成删除")
        for x in list(extra)[:5]:
            fail(c, f"第 {E['no']} 步（{E['type']}）：多出来一行 {M.where(x) if x in M.rows else x}")
        both = set(outs) & set(rem)
        for x in list(both)[:5]:
            fail(c, f"第 {E['no']} 步（{E['type']}）：{M.where(x) if x in M.rows else x} 既保留了又记成删除")
    c["summary"] = f"{n_steps} 个步骤，每一步 处理前行数 = 处理后行数 + 删掉的行数" if c["ok"] else "有步骤的行数对不上"
    checks.append(c)

    # 4 追溯
    main_name = W["main"]
    mhdr, mdata = sheets.get(main_name, ([], []))
    mrids = W["sheets"][main_name]["rids"] if main_name in W["sheets"] else []
    if len(mdata) < len(mrids):     # 行数不够在上面已经记了不通过；补空行只是为了后面逐项核对时不出错
        mdata = mdata + [[None] * len(mhdr) for _ in range(len(mrids) - len(mdata))]
    col_ix = {h: j for j, h in enumerate(mhdr)}
    lineage = [s for s in M.fresh if M.table_at(s, INF) == ctx.main]
    src_rids = [r.rid for s in lineage for r in M.fresh[s].rows]
    removed_l = [rid for rid in ctx.removed if M.rows.get(rid, (None,))[0] in lineage]
    c = new_check("每一行都能追溯到原表")
    cnt = Counter(mrids)
    for x, k in cnt.items():
        if k > 1:
            fail(c, f"{M.where(x) if x in M.rows else x} 在结果里出现了 {k} 次")
    S, R = set(mrids), set(removed_l)
    for x in [r for r in src_rids if r not in S and r not in R][:10]:
        fail(c, f"{M.where(x)} 既不在结果里，也不在「被删除」的记录里——这一行丢了")
    for x in [r for r in S if r not in M.rows][:10]:
        fail(c, f"结果里有一行在原表里找不到出处（{x}）")
    for x in S & R:
        fail(c, f"{M.where(x)} 既在结果里，又记成了删除")
    sc = W.get("src_cols")
    if sc and mdata:
        jf, js, jr = (col_ix.get(n) for n in sc)
        for i, rid in enumerate(mrids):
            if rid not in M.rows or i >= len(mdata):
                continue
            r = M.rows[rid][1]
            got = (mdata[i][jf], mdata[i][js] or "", mdata[i][jr])
            if (got[0], got[1], got[2]) != (r.file, r.sheet or "", r.rowno):
                fail(c, f"结果第 {i + 2} 行的来源写的是「{got[0]} {got[1]} 第 {got[2]} 行」，实际应是 {M.where(rid)}")
    # 删掉的行都写进了「被删除…」工作表，且每行只出现一次
    rem_written = Counter()
    for n, s in W["sheets"].items():
        if s["kind"] == "removed":
            rem_written.update(s["rids"])
    for rid in ctx.removed:
        if rem_written[rid] != 1:
            fail(c, f"{M.where(rid) if rid in M.rows else rid} 被删除了，但在「被删除」的工作表里出现了 {rem_written[rid]} 次")
    for rid in rem_written:
        if rid not in ctx.removed:
            fail(c, f"{M.where(rid) if rid in M.rows else rid} 写在「被删除」的工作表里，但它并没有被删除")
    c["summary"] = (f"原表 {len(src_rids)} 行 = 结果 {len(S)} 行 + 删掉 {len(R)} 行，每一行都标明了来自哪个文件第几行"
                    if c["ok"] else "有行丢失或来路不明")
    checks.append(c)

    # 5 逐格核对、6 标识列
    brought = set()
    for m in ctx.matches:
        brought |= set(m["names"].values()) | {m["status"]}
    data_cols = [h for h in ctx.tables[ctx.main].columns if h not in brought]
    c = new_check("逐格核对（原表来的每一格）")
    ci = new_check("标识列逐字一致")
    ids = [h for h in data_cols if h in M.id_cols]
    n_cells, n_id, n_pad, n_lost = 0, 0, 0, 0
    for i, rid in enumerate(mrids):
        if rid not in M.rows or i >= len(mdata):
            continue
        for h in data_cols:
            j = col_ix.get(h)
            if j is None:
                continue
            got = mdata[i][j]
            want = to_cell(M.expected(rid, h), h in M.id_cols)
            n_cells += 1
            if h in M.id_cols:
                n_id += 1
                rv = M.raw(rid, h)
                if lost_precision(rv):
                    n_lost += 1
                if isinstance(want, str) and isinstance(rv, str) and len(want) > len(to_halfwidth(rv).strip()):
                    n_pad += 1
                elif isinstance(want, str) and isinstance(rv, (int, float)) and len(want) > len(id_text(rv)):
                    n_pad += 1
                if got is not None and not isinstance(got, str):
                    fail(ci, f"{M.where(rid)}「{h}」在结果里存成了数字（{display(got)}），应该是文本「{want}」")
                elif not same(got, want):
                    fail(ci, f"{M.where(rid)}「{h}」：结果里是「{display(got)}」，按原表应为「{display(want)}」")
            elif not same(got, want):
                fail(c, f"{M.where(rid)}「{h}」：结果里是「{short(got, 40, False)}」，按原表应为「{short(want, 40, False)}」")
    c["summary"] = (f"{len(mrids)} 行 × {len(data_cols)} 列，共 {n_cells} 格，和原表按处理方案推算的结果完全一致"
                    if c["ok"] else f"有 {len(c['problems'])} 格对不上")
    checks.append(c)
    if ids:
        ci["summary"] = (f"{'、'.join(ids)} 共 {n_id} 格，全部以文本保存，和原表逐字一致"
                         + (f"（其中 {n_pad} 个按方案补了前导 0）" if n_pad else "")
                         + (f"；{n_lost} 个在原表里就已丢失后几位，原样保留" if n_lost else "")) if ci["ok"] else \
            f"有 {len(ci['problems'])} 个号码对不上"
        checks.append(ci)

    # 7 数字列合计
    c = new_check("数字列合计")
    parts = []
    lin_rows = [rid for rid in src_rids]
    for h in data_cols:
        if h in M.id_cols or any(x in h for x in ("日期", "时间", "生日", "出生", "序号", "年级", "年份")):
            continue
        vals = [M.raw(rid, h) for rid in lin_rows if M.has(rid, h)]
        ne = [v for v in vals if not is_blank(v)]
        nums = [as_number(v) for v in ne]
        if not ne or sum(x is not None for x in nums) < max(1, 0.5 * len(ne)) or M.filled(h):
            continue

        def tot(rids, f):
            s = Decimal(0)
            for rid in rids:
                x = as_number(f(rid))
                if x is not None:
                    s += dec(x)
            return s
        orig = tot(lin_rows, lambda r: M.raw(r, h))
        kept_want = tot([r for r in mrids if r in M.rows], lambda r: M.raw(r, h))
        gone = tot([r for r in removed_l], lambda r: M.raw(r, h))
        j = col_ix.get(h)
        written = Decimal(0)
        for i in range(len(mrids)):
            x = as_number(mdata[i][j]) if j is not None and i < len(mdata) else None
            if x is not None:
                written += dec(x)
        if abs(written - kept_want) > Decimal("1e-6"):
            fail(c, f"「{h}」：结果里合计 {num_text(written)}，按原表这些行应为 {num_text(kept_want)}")
        if abs(orig - kept_want - gone) > Decimal("1e-6"):
            fail(c, f"「{h}」：原表合计 {num_text(orig)}，不等于 结果 {num_text(kept_want)} + 删掉的行 {num_text(gone)}")
        parts.append(f"「{h}」原表 {num_text(orig)} = 结果 {num_text(written)}"
                     + (f" + 删掉的行 {num_text(gone)}" if gone else ""))
    if parts:
        c["summary"] = "；".join(parts) if c["ok"] else "有数字列合计对不上"
        checks.append(c)

    # 8 去重
    for E in [e for e in ctx.ledger if e["type"] == "去重"]:
        st = ctx.plan["步骤"][E["no"] - 1]
        cols = as_list(st.get("按列"))
        keep = st.get("保留", "第一条")
        c = new_check(f"第 {E['no']} 步去重")

        def key(rid):
            out = []
            for h in cols:
                v = M.expected(rid, h, E["no"]) if rid in M.rows and M.has(rid, h, E["no"]) else rm[rid].vals.get(h)
                out.append(norm_key(v))
            return tuple(out)
        seen, want_drop = {}, {}
        order = E["in"] if keep == "第一条" else list(reversed(E["in"]))
        for rid in order:
            k = key(rid)
            if any(x is None for x in k):
                continue
            if k in seen:
                want_drop[rid] = seen[k]
            else:
                seen[k] = rid
        got_drop = {x for x, _ in E["removed"]}
        for x in set(want_drop) - got_drop:
            fail(c, f"{M.where(x)} 和 {M.where(want_drop[x])} 的「{'、'.join(cols)}」相同，应该删掉却保留了")
        for x in got_drop - set(want_drop):
            fail(c, f"{M.where(x)} 被当成重复删掉了，但按「{'、'.join(cols)}」它并不重复")
        for x in got_drop & set(want_drop):
            if ctx.removed.get(x, {}).get("dup_of") != want_drop[x]:
                fail(c, f"{M.where(x)} 的删除记录里写的「和哪一行重复」不对，应是 {M.where(want_drop[x])}")
        if E["table"] == ctx.main and mdata:
            ks = Counter()
            for i, rid in enumerate(mrids):
                k = tuple(norm_key(mdata[i][col_ix[h]]) if h in col_ix else None for h in cols)
                if all(x is not None for x in k):
                    ks[k] += 1
            for k, n in ks.items():
                if n > 1:
                    fail(c, f"结果里「{'、'.join(cols)}」为「{'、'.join(k)}」的仍有 {n} 行")
        c["summary"] = (f"按「{'、'.join(cols)}」重新判断一遍：应删 {len(want_drop)} 行，实际删 {len(got_drop)} 行，"
                        f"逐行一致；结果里没有重复") if c["ok"] else "去重结果对不上"
        checks.append(c)

    # 9 匹配
    for m in ctx.matches:
        k = m["no"]
        E = next(e for e in ctx.ledger if e["no"] == k)
        c = new_check(f"第 {k} 步匹配")
        lsrc = [s for s in M.fresh if M.table_at(s, k) == m["lookup"]]
        lrows = [r.rid for s in lsrc for r in M.fresh[s].rows
                 if not (r.rid in ctx.removed and ctx.removed[r.rid]["step"] < k)]
        index = defaultdict(list)
        for lr in lrows:
            kk = norm_key(M.expected(lr, m["lkey"], k))
            if kk:
                index[kk].append(lr)
        cats = Counter()
        pos = {rid: i for i, rid in enumerate(mrids)} if m["table"] == ctx.main else {}
        for rid in E["in"]:
            v = M.expected(rid, m["key"], k) if rid in M.rows and M.has(rid, m["key"], k) else rm[rid].vals.get(m["key"])
            kk = norm_key(v)
            hits = index.get(kk, []) if kk else []
            want = {}
            if not kk:
                cat = "blank"
            elif not hits:
                cat = "none"
            elif len({tuple(display(to_cell(M.expected(h, b, k), False)) for b in m["bring"]) for h in hits}) > 1:
                cat = "multi"
            else:
                cat = "ok"
                want = {m["names"][b]: to_cell(M.expected(hits[0], b, k), m["names"][b] in M.id_cols) for b in m["bring"]}
            cats[cat] += 1
            if rid not in pos:
                continue
            row = mdata[pos[rid]]
            stv = str(row[col_ix[m["status"]]] or "")
            got_cat = ("ok" if stv.startswith("匹配成功") else "none" if stv == "匹配不上" else
                       "multi" if stv.startswith("查找表里有") else "blank" if stv.startswith("「") else "?")
            if got_cat != cat:
                txt = {"ok": "匹配成功", "none": "匹配不上", "multi": "一对多", "blank": "关键列为空", "?": f"「{stv}」"}
                fail(c, f"{M.where(rid)}：结果里写的是{txt[got_cat]}，重新查一遍应是{txt[cat]}")
                continue
            for b in m["bring"]:
                n = m["names"][b]
                got = row[col_ix[n]]
                w = want.get(n)
                if not same(got, w):
                    fail(c, f"{M.where(rid)}「{n}」：结果里是「{short(got, 30, False)}」，查找表里对应的是「{short(w, 30, False)}」")
        n_un = sum(len(s["rids"]) for s in W["sheets"].values() if s["kind"] == "unmatched" and s["no"] == k)
        n_mu = sum(len(s["rids"]) for s in W["sheets"].values() if s["kind"] == "multi" and s["no"] == k)
        if n_un != cats["none"] + cats["blank"]:
            fail(c, f"「匹配不上的」工作表有 {n_un} 行，重新查一遍应有 {cats['none'] + cats['blank']} 行")
        if n_mu != cats["multi"]:
            fail(c, f"「一对多的」工作表有 {n_mu} 行，重新查一遍应有 {cats['multi']} 行")
        tot = sum(cats.values())
        c["summary"] = (f"重新查一遍：{tot} 行 = 匹配成功 {cats['ok']} + 匹配不上 {cats['none'] + cats['blank']} + 一对多 {cats['multi']}，"
                        "带过来的值和查找表逐格一致") if c["ok"] else "匹配结果对不上"
        checks.append(c)

    # 筛选：删掉的每一行都不满足条件，留下的每一行都满足
    from types import SimpleNamespace
    from steps import cond_ok
    for E in [e for e in ctx.ledger if e["type"] == "筛选"]:
        k = E["no"]
        st = ctx.plan["步骤"][k - 1]
        conds = st.get("条件")
        conds = [conds] if isinstance(conds, dict) else conds
        parsed = [(x.get("列"), x.get("是", "等于"), x.get("值")) for x in conds]
        mode = st.get("满足", "全部")
        c = new_check(f"第 {k} 步筛选")
        pos = {rid: i for i, rid in enumerate(mrids)} if E["table"] == ctx.main else {}

        def fval(rid, h):
            if h in brought:
                return mdata[pos[rid]][col_ix[h]] if rid in pos and h in col_ix else rm[rid].vals.get(h)
            if rid in M.rows and M.has(rid, h, k):
                return M.expected(rid, h, k)
            return rm[rid].vals.get(h)

        def passes(rid):
            row = SimpleNamespace(vals={h: fval(rid, h) for h, _, _ in parsed})
            res = [cond_ok(row, h, op, v) for h, op, v in parsed]
            return all(res) if mode == "全部" else any(res)
        got_drop = {x for x, _ in E["removed"]}
        n_bad = 0
        for rid in E["in"]:
            ok_ = passes(rid)
            if ok_ and rid in got_drop:
                n_bad += 1
                fail(c, f"{M.where(rid) if rid in M.rows else rid} 满足筛选条件，却被筛掉了")
            elif not ok_ and rid not in got_drop:
                n_bad += 1
                fail(c, f"{M.where(rid) if rid in M.rows else rid} 不满足筛选条件，却留下了")
        c["summary"] = (f"按条件重新判断 {len(E['in'])} 行：留下 {len(E['in']) - len(got_drop)} 行都满足，"
                        f"筛掉 {len(got_drop)} 行都不满足") if c["ok"] else "筛选结果对不上"
        checks.append(c)

    # 10 透视汇总
    for p in ctx.pivots:
        c = new_check(f"第 {p['no']} 步透视汇总")
        E = next(e for e in ctx.ledger if e["no"] == p["no"])
        pos = {rid: i for i, rid in enumerate(mrids)} if p["table"] == ctx.main else {}

        def val(rid, h):
            if rid in pos and h in col_ix:
                return mdata[pos[rid]][col_ix[h]]
            return rm[rid].vals.get(h)
        rows = E["in"]
        want = _pivot(rows, p, val)
        pname = next((n for n, s in W["sheets"].items() if s["kind"] == "pivot" and s["no"] == p["no"]), None)
        hdr, data = sheets.get(pname, ([], []))
        if list(hdr) != list(want[0]):
            fail(c, "汇总表的表头不对")
        else:
            got_map = {tuple("" if x is None else str(x) for x in r[:len(p["rows"])]): r for r in data}
            for wr in want[1]:
                kk = tuple("" if x is None else str(x) for x in wr[:len(p["rows"])])
                gr = got_map.get(kk)
                if gr is None:
                    fail(c, f"汇总表里少了「{'、'.join(x for x in kk if x)}」这一行")
                    continue
                for j in range(len(p["rows"]), len(hdr)):
                    a = gr[j]
                    b = wr[j]
                    b = float(b) if isinstance(b, Decimal) else b
                    if not same(a, b):
                        fail(c, f"汇总表「{'、'.join(x for x in kk if x)}」行「{hdr[j]}」：写的是 {display(a)}，重新算是 {display(b)}")
            if len(data) != len(want[1]):
                fail(c, f"汇总表应有 {len(want[1])} 行（含总计），实际 {len(data)} 行")
        detail = []
        for (col, how, name) in p["vals"]:
            if how in ("求和", "计数") and not p["col"]:
                j = hdr.index(name) if name in hdr else None
                tot_written = data[-1][j] if (j is not None and data) else None
                if how == "求和":
                    s = sum((dec(as_number(val(r, col))) for r in rows if as_number(val(r, col)) is not None), Decimal(0))
                else:
                    s = Decimal(sum(not is_blank(val(r, col)) for r in rows) if col else len(rows))
                if tot_written is None or abs(dec(tot_written) - s) > Decimal("1e-6"):
                    fail(c, f"「{name}」总计写的是 {display(tot_written)}，明细合计是 {num_text(s)}")
                detail.append(f"「{name}」总计 {num_text(s)} = 明细合计")
        c["summary"] = ("按明细重新汇总一遍，每一格都一致" + (f"；{'；'.join(detail)}" if detail else "")) if c["ok"] \
            else "汇总结果对不上"
        checks.append(c)

    # 11 拆分
    for s in ctx.splits:
        c = new_check(f"第 {s['no']} 步拆分")
        E = next(e for e in ctx.ledger if e["no"] == s["no"])
        allr = Counter(x for _, rids in s["parts"] for x in rids)
        for x, n in allr.items():
            if n > 1:
                fail(c, f"{M.where(x) if x in M.rows else x} 被分到了 {n} 份里")
        miss = set(E["in"]) - set(allr)
        for x in list(miss)[:10]:
            fail(c, f"{M.where(x) if x in M.rows else x} 没有分到任何一份里")
        pos = {rid: i for i, rid in enumerate(mrids)} if s["table"] == ctx.main else {}
        for label, rids in s["parts"]:
            for x in rids:
                v = mdata[pos[x]][col_ix[s["col"]]] if x in pos else rm[x].vals.get(s["col"])
                if group_label(v) != label:
                    fail(c, f"{M.where(x) if x in M.rows else x} 的「{s['col']}」是「{display(v)}」，却分到了「{label}」里")
        written = [(f["label"], f["rids"]) for f in W["files"] if f["no"] == s["no"]] + \
                  [(x["label"], x["rids"]) for x in W["sheets"].values() if x["kind"] == "split" and x["no"] == s["no"]]
        if sorted((lb, len(r)) for lb, r in written) != sorted((lb, len(r)) for lb, r in s["parts"]):
            fail(c, "拆出来写进文件的份数或每份行数，和应拆的不一致")
        c["summary"] = (f"{len(E['in'])} 行分成 {len(s['parts'])} 份，每行恰好在一份里，各份行数相加 = {sum(allr.values())}"
                        if c["ok"] else "拆分结果对不上")
        checks.append(c)
    return checks


def _pivot(rows, p, val):
    """独立重算透视表：返回 (表头, 数据行)。"""
    rf, cf, vs = p["rows"], p["col"], p["vals"]

    def agg(how, col, rs):
        if how == "计数":
            return sum(not is_blank(val(r, col)) for r in rs) if col else len(rs)
        xs = [as_number(val(r, col)) for r in rs]
        xs = [dec(x) for x in xs if x is not None]
        if not xs:
            return None
        if how == "求和":
            return sum(xs, Decimal(0))
        if how == "平均":
            return sum(xs, Decimal(0)) / len(xs)
        return max(xs) if how == "最大" else min(xs)
    groups = defaultdict(list)
    for r in rows:
        groups[tuple(group_label(val(r, c)) for c in rf)].append(r)
    cvals = sorted({group_label(val(r, cf)) for r in rows}) if cf else [None]
    cvals = p["cvals"] if cf and set(p["cvals"]) == set(cvals) else cvals
    header = list(p["header"])
    data = []
    keys = sorted(groups)
    for k in keys + [None]:
        rs = groups[k] if k is not None else rows
        line = list(k) if k is not None else ["总计"] + [None] * (len(rf) - 1)
        for cv in cvals:
            sub = rs if cv is None else [r for r in rs if group_label(val(r, cf)) == cv]
            line += [agg(how, c, sub) if sub or k is None else (0 if how == "计数" else None) for c, how, _ in vs]
        if cf:
            line += [agg(how, c, rs) for c, how, _ in vs]
        data.append(line)
    return header, data
