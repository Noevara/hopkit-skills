"""调研报告、问卷统计：读问卷星 / 腾讯问卷等导出的 Excel / CSV，自动认单选、多选、打分（量表）、矩阵、数值、开放题，
剔除乱答的答卷，出频数表、图、交叉分析（卡方），写成 Word 调研报告和 Excel 汇总。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

import hk_route as hk
import rr_chart as C
import rr_data as D
import rr_stats as S

DEMO = re.compile(r"性别|年龄|年级|学历|文化程度|职业|职务|收入|月薪|地区|城市|省份|所在地|部门|岗位|工龄|司龄|身份|专业|"
                  r"婚姻|子女|户籍|居住|单位性质|行业|学校类型|班级|年资|教龄")
PHONE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)|(?<!\d)\d{17}[\dXx](?!\d)|[\w.+-]+@[\w-]+\.[\w.]+")
KIND_CN = {"single": "单选", "scale": "打分", "multi": "多选", "matrix": "矩阵打分", "number": "数值", "text": "开放题"}


def load(a):
    sv = D.load(a.file, a.sheet, a.header)
    drop = {}
    if not a.keep_all:
        drop = D.quality(sv, a.min_sec)
        sv.keep = [r for r in range(len(sv.rows)) if r not in drop]
        if len(sv.keep) < 3:
            raise hk.UserError("剔除后答卷不到 3 份，加 --keep-all 先不剔除，看看数据")
    return sv, drop


def show_vars(sv):
    print(f"{sv.path.name}：{len(sv.rows)} 份答卷，认出 {len(sv.qs)} 道题")
    for k, q in enumerate(sv.qs, 1):
        extra = ""
        if q.kind in ("single", "scale", "multi"):
            extra = "：" + "、".join(q.options[:8]) + ("…" if len(q.options) > 8 else "")
        elif q.kind == "matrix":
            extra = f"：{len(q.items)} 个小题（{'、'.join(q.items[:4])}{'…' if len(q.items) > 4 else ''}），满分 {q.top:g}"
        print(f"  Q{k}【{KIND_CN[q.kind]}】{q.title}{extra}")
    if sv.meta:
        print("没算进题目的列（时间、IP、来源等）：" + "、".join(sv.names[i] for i in sv.meta))
    if sv.private:
        print("个人信息列（不统计、不写进报告）：" + "、".join(sv.names[i] for i in sv.private))


def cmd_vars(a):
    a.keep_all = True
    sv, _ = load(a)
    show_vars(sv)
    print("题型认错了：--as 'Q5=多选' 'Q8=开放题' 这样改（单选、打分、多选、数值、开放题）。")
    return 0


def cmd_check(a):
    a.keep_all = True
    sv, _ = load(a)
    bad = D.quality(sv, a.min_sec)
    print(f"{len(sv.rows)} 份答卷，建议剔除 {len(bad)} 份，剩 {len(sv.rows) - len(bad)} 份")
    for r, why in list(bad.items())[:30]:
        print(f"  第 {r + 1} 份（Excel 第 {r + 2} 行）：{'；'.join(why)}")
    if len(bad) > 30:
        print(f"  ……还有 {len(bad) - 30} 份，报告的 Excel 里「剔除的答卷」有全部")
    ips = D.dup_ip(sv)
    if ips:
        print("同一个 IP 答了 3 份以上（可能是同一个人刷的，也可能是同一个单位、学校的网络，自己判断）：")
        for ip, c in sorted(ips.items(), key=lambda x: -x[1])[:10]:
            print(f"  {ip[:3]}***：{c} 份")
    print("剔除规则：用时少于中位数的三分之一（至少 15 秒，--min-sec 改）、6 道以上打分题全选同一个、一半以上的题没答。"
          "report 默认按这个剔除，--keep-all 不剔除。")
    return 0


def apply_as(sv, specs):
    for sp in specs or []:
        m = re.match(r"^\s*(.+?)\s*=\s*(单选|打分|多选|数值|开放题|开放|填空)\s*$", sp)
        if not m:
            raise hk.UserError(f"--as 写成「Q5=多选」：{sp}")
        q = sv.find(m[1])
        kind = {"单选": "single", "打分": "scale", "多选": "multi", "数值": "number", "开放题": "text", "开放": "text",
                "填空": "text"}[m[2]]
        if len(q.cols) > 1 and kind != q.kind:
            raise hk.UserError(f"「{q.title}」是好几列合起来的，不能改成{m[2]}")
        nq = D.single_question(sv, q.cols[0])
        if kind == "multi" and nq.kind != "multi":
            sv.names[q.cols[0]] += "（多选）"
            nq = D.single_question(sv, q.cols[0])
        elif kind == "scale" and nq.kind not in ("scale",):
            raise hk.UserError(f"「{q.title}」的选项认不出分数（要是 1～5 的数字，或者 非常满意…非常不满意 这类）")
        elif kind != nq.kind:
            nq = D.Q(q.title, kind, q.cols, q.raw)
            if kind == "single":
                vals = [D.text(v) for v in q.raw if not D.is_missing(v)]
                cnt = Counter(vals)
                nq.options = D.order_options(list(cnt), cnt)
        nq.title = q.title
        sv.qs[sv.qs.index(q)] = nq


def mask(t):
    return PHONE.sub("***", t)


# ---------- 报告 ----------
class Rep:
    def __init__(self, title, theme):
        from docx import Document
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        self.qn, self.Pt, self.RGB, self.AL = qn, Pt, RGBColor, WD_ALIGN_PARAGRAPH
        d = self.d = Document()
        st = d.styles["Normal"]
        st.font.name = "Times New Roman"
        st.font.size = Pt(10.5)
        st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
        st.paragraph_format.line_spacing = 1.5
        for lv in (1, 2, 3):
            hs = d.styles[f"Heading {lv}"]
            hs.font.color.rgb = RGBColor(0x1a, 0x1a, 0x1a)
            hs.font.size = Pt({1: 15, 2: 13, 3: 11}[lv])
            hs.font.name = "Times New Roman"
            hs.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
        for s in d.sections:
            s.left_margin = s.right_margin = Pt(72)
        p = d.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(18)
        r.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
        self.tn = self.fn = 0
        self.theme = theme

    def h(self, t, lv=1):
        self.d.add_heading(t, lv)

    def p(self, t, bold_lead=None):
        para = self.d.add_paragraph()
        if bold_lead:
            para.add_run(bold_lead).bold = True
        para.add_run(t)
        para.paragraph_format.first_line_indent = self.Pt(21) if not bold_lead else None
        return para

    def bullet(self, t):
        self.d.add_paragraph(t, style="List Bullet")

    def table(self, title, head, rows, note=None):
        self.tn += 1
        cap = self.d.add_paragraph()
        cap.alignment = self.AL.CENTER
        r = cap.add_run(f"表 {self.tn}  {title}")
        r.bold = True
        r.font.size = self.Pt(10)
        t = self.d.add_table(rows=len(rows) + 1, cols=len(head))
        t.alignment = 1
        for i, row in enumerate([head] + rows):
            for j, v in enumerate(row):
                c = t.cell(i, j)
                c.text = ""
                run = c.paragraphs[0].add_run(str(v))
                run.font.size = self.Pt(9.5)
                run.bold = i == 0
                c.paragraphs[0].paragraph_format.line_spacing = 1.15
                c.paragraphs[0].alignment = self.AL.LEFT if j == 0 else self.AL.CENTER
        self._three_line(t, len(rows) + 1)
        if note:
            n = self.d.add_paragraph()
            rr = n.add_run("注：" + note)
            rr.font.size = self.Pt(9)
            rr.font.color.rgb = self.RGB(0x55, 0x55, 0x55)
        return self.tn

    def _three_line(self, t, nrows):
        from docx.oxml import OxmlElement
        qn = self.qn
        tblPr = t._tbl.tblPr
        bd = OxmlElement("w:tblBorders")
        for side in ("top", "bottom", "left", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{side}")
            if side in ("top", "bottom"):
                e.set(qn("w:val"), "single")
                e.set(qn("w:sz"), "12")
            else:
                e.set(qn("w:val"), "nil")
            bd.append(e)
        tblPr.append(bd)
        for c in t.rows[0].cells:
            tcPr = c._tc.get_or_add_tcPr()
            b = OxmlElement("w:tcBorders")
            e = OxmlElement("w:bottom")
            e.set(qn("w:val"), "single")
            e.set(qn("w:sz"), "6")
            b.append(e)
            tcPr.append(b)

    def fig(self, path, title):
        from docx.shared import Cm
        self.fn += 1
        self.d.add_picture(str(path), width=Cm(14.5))
        self.d.paragraphs[-1].alignment = self.AL.CENTER
        cap = self.d.add_paragraph()
        cap.alignment = self.AL.CENTER
        r = cap.add_run(f"图 {self.fn}  {title}")
        r.font.size = self.Pt(9.5)

    def save(self, path):
        self.d.save(path)


def short(t, n=24):
    t = re.sub(r"^(您|你)(的|们的)?(?=\S{2})", "", t)
    return t if len(t) <= n else t[:n - 1] + "…"


def describe_single(q, fr, n):
    top = max(fr, key=lambda x: x[1])
    s = f"有效回答 {n} 人，选「{D.strip_opt(top[0])}」的最多，{top[1]} 人（{S.f1(top[2])}）"
    rest = sorted(fr, key=lambda x: -x[1])
    if len(rest) >= 2:
        s += f"；其次是「{D.strip_opt(rest[1][0])}」（{S.f1(rest[1][2])}）"
    return s + "。"


def nums_in(s):
    return set(re.findall(r"\d+(?:\.\d+)?", s))


def cmd_report(a):
    sv, drop = load(a)
    apply_as(sv, a.as_)
    rows = S.kept(sv)
    n = len(rows)
    title = a.title or re.sub(r"[_-]?(\d{6,}|数据|原始数据|答卷数据|导出)$", "", sv.path.stem) + "调研报告"
    out_dir = Path(a.out or sv.path.parent).expanduser()
    docx_p = hk.new_path(out_dir / f"{sv.path.stem}-调研报告.docx")
    xlsx_p = hk.new_path(out_dir / f"{sv.path.stem}-问卷统计.xlsx")
    fig_dir = hk.new_path(out_dir / f"{sv.path.stem}-图")
    fig_dir.mkdir(parents=True)
    rep = Rep(title, a.theme)
    facts = set()
    sheets = {"各题统计": [["题号", "题目", "题型", "选项 / 小题", "人数", "占比", "均值", "标准差"]]}

    def keep(*xs):
        for x in xs:
            facts.add(f"{x:.1f}" if isinstance(x, float) else str(x))

    # 一、概况
    rep.h("一、调查概况")
    tr = D.time_range(sv)
    s = f"本次调查共收回问卷 {len(sv.rows)} 份"
    if drop:
        s += f"，剔除乱答、没答完的 {len(drop)} 份，有效问卷 {n} 份，有效率 {S.f1(S.pct(n, len(sv.rows)))}"
    else:
        s += "，全部计入统计"
    s += f"。问卷共 {len(sv.qs)} 题"
    if tr:
        s += f"，答卷时间 {tr[0]} 至 {tr[1]}" if tr[0] != tr[1] else f"，答卷时间 {tr[0]}"
    rep.p(s + "。")
    keep(len(sv.rows), len(drop), n, S.pct(n, len(sv.rows)))
    if drop:
        def reason(w):
            return "用时太短" if w.startswith("用时") else "打分题全选同一项" if "全选" in w else "一半以上的题没答"
        why = Counter(reason(w) for v in drop.values() for w in v)
        rep.p("剔除原因：" + "；".join(f"{k} {c} 份" for k, c in why.most_common()) +
              ("（一份可能有几个原因）。" if sum(why.values()) > len(drop) else "。"))
    demo = [q for q in sv.qs if q.kind in ("single", "scale", "number") and DEMO.search(q.title)]
    if a.demo:
        demo = [sv.find(x) for x in re.split(r"[,，、]", a.demo) if x.strip()]
    body = [q for q in sv.qs if q not in demo]

    # 二、样本构成
    if demo:
        rep.h("二、样本构成")
        trs, parts = [], []
        for q in demo:
            if q.kind == "number":
                st = S.numbers(q, rows)
                if st:
                    trs.append([short(q.title, 14), f"平均 {st['mean']:.1f}，中位数 {st['median']:g}", st["n"], "—"])
                    keep(st["mean"])
                continue
            fr, m = S.freq(q, rows)
            for k, (o, c, p) in enumerate(fr):
                trs.append([short(q.title, 14) if k == 0 else "", D.strip_opt(o), c, S.f1(p)])
                keep(c, p)
            top = max(fr, key=lambda x: x[1])
            parts.append(f"{short(q.title, 10)}以「{D.strip_opt(top[0])}」为主（{S.f1(top[2])}）")
        rep.p("样本中，" + "，".join(parts) + "。" if parts else "样本构成见下表。")
        rep.table("样本构成", ["项目", "类别", "人数", "占比"], trs, "占比按答了这一题的人数算。")
    sec = ["三", "四", "五", "六", "七"] if demo else ["二", "三", "四", "五", "六"]

    # 三、各题结果
    rep.h(f"{sec[0]}、各题结果")
    findings = []
    texts = []
    for k, q in enumerate(sv.qs, 1):
        qid = f"Q{k}"
        if q.kind == "text":
            texts.append((qid, q))
            continue
        if q in demo:
            fr, m = S.freq(q, rows) if q.kind != "number" else ([], 0)
            for o, c, p in fr:
                sheets["各题统计"].append([qid, q.title, KIND_CN[q.kind], o, c, round(p, 1), "", ""])
            continue
        rep.h(f"{qid} {q.title}", 2)
        fpath = fig_dir / f"{qid}.png"
        if q.kind in ("single",):
            fr, m = S.freq(q, rows)
            if not m:
                rep.p("没有人答这一题。")
                continue
            rep.p(describe_single(q, fr, m))
            rep.table(short(q.title, 30), ["选项", "人数", "占比"], [[D.strip_opt(o), c, S.f1(p)] for o, c, p in fr] +
                      [["合计", m, "100.0%"]])
            labels, vals = [D.strip_opt(o) for o, _, _ in fr], [p for _, _, p in fr]
            if len(fr) <= 5 and not a.no_pie:
                C.pie(fpath, f"{qid} {q.title}", labels, vals, a.theme)
            else:
                C.bar_h(fpath, f"{qid} {q.title}", labels, vals, a.theme)
            rep.fig(fpath, short(q.title, 30))
            keep(m, *[c for _, c, _ in fr], *[p for _, _, p in fr])
            top = max(fr, key=lambda x: x[1])
            findings.append(f"{short(q.title, 20)}：「{D.strip_opt(top[0])}」最多（{S.f1(top[2])}）")
            for o, c, p in fr:
                sheets["各题统计"].append([qid, q.title, "单选", o, c, round(p, 1), "", ""])
        elif q.kind == "scale":
            fr, m = S.freq(q, rows)
            xs = S.scale_scores(q, rows)
            if not m:
                rep.p("没有人答这一题。")
                continue
            mu, sd = S.mean_sd(xs)
            tb = S.top_box(q, xs)
            hi = "4、5 分" if q.top <= 5 else f"{q.top - 1:g} 分以上" if q.top <= 7 else f"{q.top - 2:g} 分以上"
            lab = "" if getattr(q, "numeric", False) else "（按 1～5 分算）"
            ns = S.nps(q, xs)
            rep.p(f"有效回答 {m} 人，平均 {mu:.2f} 分{lab}，满分 {q.top:g}；打 {hi}的占 {S.f1(tb)}。"
                  + describe_single(q, fr, m)[len(f"有效回答 {m} 人，"):]
                  + (f"净推荐值（NPS，打 9、10 分的比例减去打 0～6 分的比例）为 {ns:.1f}。" if ns is not None else ""))
            if ns is not None:
                keep(ns)
            rows_t = [[D.strip_opt(o), f"{q.scores[o]:g}" if o in q.scores else "—", c, S.f1(p)] for o, c, p in fr]
            rep.table(short(q.title, 30), ["选项", "分值", "人数", "占比"], rows_t + [["合计", "", m, "100.0%"]],
                      f"平均分 {mu:.2f}，标准差 {sd:.2f}。")
            levels = [D.strip_opt(o) for o, _, _ in fr if o in q.scores]
            dist = [p for o, _, p in fr if o in q.scores]
            C.stacked(fpath, f"{qid} {q.title}", [short(q.title, 16)], [dist], levels) if len(levels) <= 7 else \
                C.bar_h(fpath, f"{qid} {q.title}", [D.strip_opt(o) for o, _, _ in fr], [p for *_, p in fr], a.theme)
            rep.fig(fpath, short(q.title, 30))
            keep(m, mu, sd, tb, *[c for _, c, _ in fr], *[p for *_, p in fr])
            findings.append(f"{short(q.title, 20)}：平均 {mu:.2f} 分，打 {hi}的占 {S.f1(tb)}")
            for o, c, p in fr:
                sheets["各题统计"].append([qid, q.title, "打分", o, c, round(p, 1), round(mu, 2), round(sd, 2)])
        elif q.kind == "multi":
            fr, m, tot = S.multi(q, rows)
            if not m:
                rep.p("没有人答这一题。")
                continue
            rep.p(f"有效回答 {m} 人，平均每人选 {tot / m:.1f} 项。选得最多的是"
                  + "、".join(f"「{D.strip_opt(o)}」（{S.f1(p)}）" for o, c, p, _ in fr[:3]) + "。")
            rep.table(short(q.title, 30), ["选项", "人数", "占答题人数", "占选择次数"],
                      [[D.strip_opt(o), c, S.f1(p), S.f1(pp)] for o, c, p, pp in fr],
                      "多选题，「占答题人数」加起来会超过 100%。")
            C.bar_h(fpath, f"{qid} {q.title}（多选）", [D.strip_opt(o) for o, *_ in fr], [p for _, _, p, _ in fr], a.theme,
                    "占答题人数的比例")
            rep.fig(fpath, short(q.title, 30) + "（多选）")
            keep(m, *[c for _, c, _, _ in fr], *[p for _, _, p, _ in fr], *[pp for *_, pp in fr], tot / m)
            findings.append(f"{short(q.title, 20)}：选得最多的是「{D.strip_opt(fr[0][0])}」（{S.f1(fr[0][2])}）")
            for o, c, p, pp in fr:
                sheets["各题统计"].append([qid, q.title, "多选", o, c, round(p, 1), "", ""])
        elif q.kind == "matrix":
            res = S.matrix(q, rows)
            lab = S.matrix_labels(q, rows)
            lv = sorted({x for *_, dist in res for x in dist})
            levels = [lab.get(x, f"{x:g} 分") for x in lv]
            hi = "4、5 分" if q.top <= 5 else f"{q.top - 1:g} 分以上" if q.top <= 7 else f"{q.top - 2:g} 分以上"
            best = max(res, key=lambda x: x[2] or 0)
            worst = min(res, key=lambda x: x[2] if x[2] is not None else 99)
            rep.p(f"共 {len(res)} 个小题，满分 {q.top:g}。平均分最高的是「{best[0]}」（{best[2]:.2f}），"
                  f"最低的是「{worst[0]}」（{worst[2]:.2f}）。")
            rep.table(short(q.title, 30), ["小题", "人数", "平均分", "标准差", f"打 {hi}"],
                      [[it, nn, f"{mu:.2f}", f"{sd:.2f}", S.f1(tb)] for it, nn, mu, sd, tb, _ in res if mu is not None])
            dists = [[S.pct(dist.get(x, 0), nn) for x in lv] for _, nn, _, _, _, dist in res]
            if len(lv) <= 7:
                C.stacked(fpath, f"{qid} {q.title}", [it for it, *_ in res], dists, levels)
            else:
                C.means(fpath, f"{qid} {q.title}", [it for it, *_ in res], [mu or 0 for _, _, mu, *_ in res], a.theme, q.top)
            rep.fig(fpath, short(q.title, 30))
            for it, nn, mu, sd, tb, _ in res:
                if mu is not None:
                    keep(nn, mu, sd, tb)
                    sheets["各题统计"].append([qid, q.title, "矩阵打分", it, nn, round(tb, 1), round(mu, 2), round(sd, 2)])
            findings.append(f"{short(q.title, 20)}：「{best[0]}」得分最高（{best[2]:.2f}），「{worst[0]}」最低（{worst[2]:.2f}）")
        elif q.kind == "number":
            st = S.numbers(q, rows)
            if not st:
                continue
            rep.p(f"有效回答 {st['n']} 人，平均 {st['mean']:.2f}，中位数 {st['median']:g}，最小 {st['min']:g}，最大 {st['max']:g}。")
            rep.table(short(q.title, 30), ["人数", "平均", "标准差", "最小", "四分之一", "中位数", "四分之三", "最大"],
                      [[st["n"], f"{st['mean']:.2f}", f"{st['sd']:.2f}", f"{st['min']:g}", f"{st['q1']:g}",
                        f"{st['median']:g}", f"{st['q3']:g}", f"{st['max']:g}"]])
            C.hist(fpath, f"{qid} {q.title}", st["xs"], a.theme)
            rep.fig(fpath, short(q.title, 30))
            keep(st["n"], st["mean"], st["sd"], st["median"], st["min"], st["max"])
            sheets["各题统计"].append([qid, q.title, "数值", "", st["n"], "", round(st["mean"], 2), round(st["sd"], 2)])

    # 交叉分析
    si = 1
    if a.by:
        rep.h(f"{sec[si]}、交叉分析")
        si += 1
        sheets["交叉分析"] = [["分组题", "题目", "选项 / 小题", "各组的占比（%）或平均分，组名见每段第一行"]]
        for bref in a.by:
            qb = sv.find(bref)
            if qb.kind not in ("single", "scale"):
                raise hk.UserError(f"按「{qb.title}」分组不行：分组要用单选题（性别、年级、部门这类）")
            targets = [sv.find(t) for t in a.cross] if a.cross else \
                [q for q in sv.qs if q is not qb and q not in demo and q.kind in ("single", "scale", "multi", "matrix")]
            rep.h(f"按「{qb.title}」分组", 2)
            sig = []
            for q in targets:
                if q.kind == "matrix":
                    trs = []
                    gl = S.by_group_scores(q, qb, rows, q.cols[0])
                    sheets["交叉分析"].append([qb.title, q.title, "（平均分）"] + [D.strip_opt(k) for k in gl])
                    for c, it in zip(q.cols, q.items):
                        g = S.by_group_scores(q, qb, rows, c)
                        av = S.anova_scale(list(g.values()))
                        trs.append([it] + [f"{sum(v) / len(v):.2f}" for v in g.values()] +
                                   ([f"{av[0]:.2f}", S.pv(av[1]).replace("p ", "").replace("= ", "")] if av else ["—", "—"]))
                        sheets["交叉分析"].append([qb.title, q.title, it] + [round(sum(v) / len(v), 2) for v in g.values()])
                        if av and av[1] < .05:
                            sig.append(f"「{it}」的平均分不同组之间有差别（{S.pv(av[1])}）")
                        for v in g.values():
                            keep(sum(v) / len(v))
                    rep.table(f"{short(q.title, 20)} × {short(qb.title, 10)}（平均分）", ["小题"] + [D.strip_opt(k) for k in g] + ["F", "p"],
                              trs, "单因素方差分析，p < 0.05 表示不同组的平均分有差别。")
                    continue
                order, cols, tab, ncol = S.crosstab(q, qb, rows)
                if len(cols) < 2 or not order:
                    continue
                pcts = [[S.pct(tab[o][c], ncol[c]) for c in cols] for o in order]
                note = "每列按这一组答了这题的人数算占比" + ("；多选题每列加起来会超过 100%" if q.kind == "multi" else "")
                if q.kind in ("single", "scale"):
                    cs = S.chisq(order, cols, tab)
                    if cs:
                        x2, df, p, v, small = cs
                        note += f"。卡方检验 χ² = {x2:.2f}，df = {df}，{S.pv(p)}，Cramér V = {v:.2f}"
                        if small > .2:
                            note += f"（{S.f1(small * 100)} 的格子期望人数不到 5，结果仅供参考，可以把人少的选项合并）"
                        if p < .05:
                            big = max(range(len(order)), key=lambda i: max(pcts[i]) - min(pcts[i]))
                            hi_c = cols[max(range(len(cols)), key=lambda j: pcts[big][j])]
                            lo_c = cols[min(range(len(cols)), key=lambda j: pcts[big][j])]
                            sig.append(f"{short(q.title, 16)}：不同{short(qb.title, 6)}之间有差别（{S.pv(p)}），"
                                       f"选「{D.strip_opt(order[big])}」的{D.strip_opt(hi_c)} {S.f1(max(pcts[big]))}、"
                                       f"{D.strip_opt(lo_c)} {S.f1(min(pcts[big]))}")
                    if q.kind == "scale":
                        g = S.by_group_scores(q, qb, rows)
                        av = S.anova_scale(list(g.values()))
                        note += "。平均分：" + "，".join(f"{D.strip_opt(k)} {sum(v) / len(v):.2f}" for k, v in g.items())
                        for v in g.values():
                            keep(sum(v) / len(v))
                        if av:
                            note += f"（方差分析 F = {av[0]:.2f}，{S.pv(av[1])}）"
                sheets["交叉分析"].append([qb.title, q.title, "（占比 %）"] + [D.strip_opt(c) for c in cols])
                rows_t = [[D.strip_opt(o)] + [f"{tab[o][c]}（{S.f1(pcts[i][j])}）" for j, c in enumerate(cols)]
                          for i, o in enumerate(order)]
                rows_t.append(["答题人数"] + [ncol[c] for c in cols])
                rep.table(f"{short(q.title, 20)} × {short(qb.title, 10)}", ["选项"] + [D.strip_opt(c) for c in cols], rows_t, note)
                for i, o in enumerate(order):
                    keep(*pcts[i], *[tab[o][c] for c in cols])
                    sheets["交叉分析"].append([qb.title, q.title, o] + [round(x, 1) for x in pcts[i]])
                if len(order) <= 8 and len(cols) <= 6:
                    fpath = fig_dir / f"交叉-{sv.qs.index(qb) + 1}-{sv.qs.index(q) + 1}.png"
                    C.grouped(fpath, f"{short(q.title, 22)}（按{short(qb.title, 8)}）", [D.strip_opt(o) for o in order],
                              [D.strip_opt(c) for c in cols], pcts, a.theme)
                    rep.fig(fpath, f"{short(q.title, 20)} × {short(qb.title, 10)}")
            if sig:
                rep.p("有差别的（p < 0.05）：", None)
                for s in sig:
                    rep.bullet(s)
                    findings.append(s)
            else:
                rep.p(f"按「{qb.title}」分组，各题的选择没有明显差别（p 都不小于 0.05）。")

    # 开放题
    if texts:
        rep.h(f"{sec[si]}、开放题")
        si += 1
        sheets["开放题原文"] = [["题号", "题目", "回答"]]
        for qid, q in texts:
            ts = [mask(t) for t in S.texts(q, rows)]
            ts_valid = [t for t in ts if not re.fullmatch(r"(无|没有|暂无|没|无意见|没有意见|不知道|/|\.+|。+|好|很好|挺好|0)", t)]
            rep.h(f"{qid} {q.title}", 2)
            kw = S.keywords(ts_valid)
            rep.p(f"共 {len(ts)} 人填写，去掉「无」「没有」这类后 {len(ts_valid)} 条。"
                  + ("出现较多的词：" + "、".join(f"{w}（{c}）" for w, c in kw) + "。" if kw else ""))
            keep(len(ts), len(ts_valid), *[c for _, c in kw])
            same = Counter(ts_valid)
            for t, c in sorted(same.items(), key=lambda x: (-x[1], -len(x[0])))[:a.quotes]:
                rep.bullet(short(t, 120) + (f"（{c} 人这样写）" if c > 1 else ""))
            for t in ts:
                sheets["开放题原文"].append([qid, q.title, t])

    # 结论
    if a.notes:
        rep.h(f"{sec[si]}、结论与建议")
        si += 1
        note = hk.read_text(hk.need_file(a.notes, ".md", ".txt"))
        extra = []
        for line in note.splitlines():
            t = line.strip()
            if not t:
                continue
            for x in re.findall(r"\d+(?:\.\d+)?(?=\s*%|\s*分|\s*人|\s*份)", t):
                if x not in facts and f"{float(x):.1f}" not in facts and x not in nums_in(" ".join(findings)):
                    extra.append(x)
            if t.startswith("#"):
                rep.h(t.lstrip("#").strip(), 2 if t.startswith("##") else 2)
            elif re.match(r"^[-*·]\s+", t):
                rep.bullet(re.sub(r"^[-*·]\s+", "", t).replace("**", ""))
            else:
                rep.p(t.replace("**", ""))
    else:
        extra = None
        rep.h(f"{sec[si]}、主要发现")
        si += 1
        for f in findings[:12]:
            rep.bullet(f)
    rep.h("说明", 2)
    rep.p("占比按答了这一题的人数算；多选题的占比加起来会超过 100%。打分题「非常不满意…非常满意」这类按 1～5 分算。"
          "交叉分析的卡方检验、方差分析 p < 0.05 表示不同组之间的差别不太可能只是碰巧；样本少或者不是随机抽样时，结论只代表答卷的人。")
    if sv.private:
        rep.p("姓名、手机号这类个人信息没有统计，也没有写进报告。")
    rep.save(docx_p)

    # Excel
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook()
    wb.remove(wb.active)
    if drop:
        sheets["剔除的答卷"] = [["第几份", "Excel 行号", "原因"]] + [[r + 1, r + 2, "；".join(w)] for r, w in drop.items()]
    for name, data in sheets.items():
        ws = wb.create_sheet(name)
        for r in data:
            ws.append(r)
        for c in ws[1]:
            c.font = Font(bold=True)
        ws.column_dimensions["B"].width = 36
        ws.column_dimensions["D"].width = 24
        ws.freeze_panes = "A2"
    wb.save(xlsx_p)

    print(f"已出：{docx_p}")
    print(f"      {xlsx_p}")
    print(f"      {fig_dir}（{len(list(fig_dir.glob('*.png')))} 张图，PNG）")
    print(f"有效问卷 {n} 份（收回 {len(sv.rows)}，剔除 {len(drop)}）；{len(sv.qs)} 题：" +
          "、".join(f"{KIND_CN[k]} {sum(q.kind == k for q in sv.qs)}" for k in KIND_CN if any(q.kind == k for q in sv.qs)))
    if a.by:
        print("交叉分析里 p < 0.05 的：" + (f"{sum('p ' in f or 'p <' in f for f in findings)} 处" if findings else "没有"))
    if extra:
        print("提示：结论里这些数字在统计结果里没找到，核对一下：" + "、".join(dict.fromkeys(extra)))
    if C.font_name() is None:
        print("提示：没找到中文字体，图里的中文可能显示成方框。")
    return 0


def doctor():
    import docx  # noqa: F401
    import matplotlib
    import openpyxl
    import scipy
    print(f"Python {sys.version.split()[0]}，matplotlib {matplotlib.__version__}，scipy {scipy.__version__}，openpyxl {openpyxl.__version__}")
    print("图里的中文字体：" + (C.font_name() or "没找到（图里的中文可能显示成方框，不影响统计）"))
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="rr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("file")
        c.add_argument("--sheet")
        c.add_argument("--header", type=int, default=1, help="题目在第几行（前面有说明行时用）")
        c.add_argument("--min-sec", type=float, help="用时少于几秒算乱答")
    c = s.add_parser("vars", help="看认出了哪些题、什么题型")
    common(c)
    c = s.add_parser("check", help="查乱答、没答完、同一 IP 多份")
    common(c)
    c = s.add_parser("report", help="出 Word 调研报告 + Excel 汇总 + 图")
    common(c)
    c.add_argument("--title")
    c.add_argument("--by", nargs="+", help="按哪几题分组做交叉分析（性别、年级、部门…）")
    c.add_argument("--cross", nargs="+", help="交叉分析只做这几题（默认全部）")
    c.add_argument("--demo", help="哪几题算样本构成，逗号隔开（默认按题目里的 性别、年龄、学历… 认）")
    c.add_argument("--as", dest="as_", nargs="+", help="改题型：'Q5=多选'")
    c.add_argument("--notes", help="结论与建议（md），放在报告最后")
    c.add_argument("--quotes", type=int, default=8, help="开放题摘几条原话")
    c.add_argument("--theme", choices=tuple(C.THEMES), default="green")
    c.add_argument("--no-pie", action="store_true", help="单选题也用条形图")
    c.add_argument("--keep-all", action="store_true", help="不剔除答卷")
    c.add_argument("--out")
    return hk.run(p, {"vars": cmd_vars, "check": cmd_check, "report": cmd_report}, argv)


if __name__ == "__main__":
    sys.exit(main())
