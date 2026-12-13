"""build：情节库.xlsx（本人能改「本人定级」「本人备注」）和 情节库.html（按观点、主题筛）。本机，不花钱。"""
from __future__ import annotations

import html
import json
from pathlib import Path

import sm_common as cm
import zy_media as zm

COLS = [("编号", 8), ("等级", 6), ("本人定级", 9), ("本人备注", 22), ("标题", 30), ("日期", 11), ("主题", 12), ("观点", 8),
        ("这件事", 34), ("冲突", 34), ("转折", 34), ("开头一句", 24), ("金句（原文）", 36), ("人物", 14),
        ("要补的细节", 26), ("要核实", 22), ("慎用", 14), ("提醒", 30), ("字数", 7), ("来源", 24)]
HELP = {
    "等级": "A 有具体的事，能讲成故事；B 有真实经历但要补细节；C 观点方法类",
    "本人定级": "你觉得不对就改：填 A、B、C，或「不用」。程序以你填的为准，build 不会覆盖",
    "本人备注": "随便写，程序不改",
    "观点": "对应 IP 档案「核心观点」的第几条，V1 是第一条",
    "金句（原文）": "程序核对过，是原文里一字不差的句子",
    "慎用": "涉及轻生、重病、去世这类内容，公开前要想清楚；拍成短剧更要慎重",
    "提醒": "程序核对时发现的问题，如原句找不到、数字原文里没有",
}
FILL = {"A": "E8F5E9", "B": "FFF8E1"}


def rows(ws: Path) -> tuple[list[dict], dict[str, dict]]:
    items = {it["id"]: it for it in cm.corpus(ws)}
    gs = cm.grades(ws)
    mk = cm.marks(ws)
    views = cm.core_views(ws)
    out = []
    for code, it in items.items():
        r = gs.get(code)
        if not r:
            continue
        m = mk.get(code) or {}
        view = r.get("view", "")
        out.append({
            "编号": code, "等级": r["grade"], "本人定级": m.get("定级", ""), "本人备注": m.get("备注", ""),
            "标题": it["title"], "日期": it.get("date", ""), "主题": r.get("theme", ""), "观点": view,
            "这件事": r.get("event", ""), "冲突": r.get("conflict", ""), "转折": r.get("turn", ""),
            "开头一句": r.get("hook", ""), "金句（原文）": r.get("quote", ""), "人物": "、".join(r.get("people") or []),
            "要补的细节": r.get("missing", ""), "要核实": r.get("verify", ""),
            "慎用": "、".join(r.get("caution") or []),
            "提醒": "；".join((r.get("flags") or []) + ([f"碰到档案里不写的「{'、'.join(r['limits'])}」"] if r.get("limits") else [])
                           + ([f"隐私：{'、'.join(r['sensitive'])}"] if r.get("sensitive") else [])),
            "字数": it["chars"], "来源": it.get("src", ""),
            "_eff": m.get("定级") or r["grade"], "_beats": r.get("beats") or [],
            "_view_text": views[int(view[1:]) - 1] if view and view[1:].isdigit() and int(view[1:]) <= len(views) else "",
            "_cs": r.get("conflict_src", ""), "_ts": r.get("turn_src", ""), "_file": it["file"],
        })
    order = {"A": 0, "B": 1, "C": 2, cm.DROP: 3}
    out.sort(key=lambda x: (order.get(x["_eff"], 4), x["主题"], x["日期"] or "9999", x["编号"]))
    return out, mk


def write_xlsx(path: Path, data: list[dict]) -> None:
    ox = cm.openpyxl()
    from openpyxl.comments import Comment
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = ox.Workbook()
    sh = wb.active
    sh.title = "情节库"
    sh.append([c for c, _ in COLS])
    for i, (c, w) in enumerate(COLS, 1):
        cell = sh.cell(1, i)
        cell.font, cell.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1B5C95")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        sh.column_dimensions[get_column_letter(i)].width = w
        if c in HELP:
            cell.comment = Comment(HELP[c], "说明")
    for r in data:
        sh.append([r[c] for c, _ in COLS])
    wrap = Alignment(wrap_text=True, vertical="top")
    for row in sh.iter_rows(min_row=2):
        for c in row:
            c.alignment = wrap
    n = max(len(data) + 1, 2)
    last = get_column_letter(len(COLS))
    sh.auto_filter.ref = f"A1:{last}{n}"
    sh.freeze_panes = "F2"
    dv = DataValidation(type="list", formula1=f'"A,B,C,{cm.DROP}"', allow_blank=True)
    sh.add_data_validation(dv)
    dv.add(f"C2:C{max(n, 2000)}")
    for g, color in FILL.items():
        sh.conditional_formatting.add(f"A2:{last}{max(n, 2000)}", FormulaRule(
            formula=[f'IF($C2<>"",$C2,$B2)="{g}"'], fill=PatternFill("solid", fgColor=color, bgColor=color)))
    sh2 = wb.create_sheet("说明")
    sh2.column_dimensions["A"].width = 14
    sh2.column_dimensions["B"].width = 90
    lines = [("这份表", "从你的旧文里挑出来的真实经历。每次 build 会重新生成，但「本人定级」「本人备注」两列会保留。"),
             ("A / B / C", HELP["等级"]),
             ("核对", "金句、冲突原句、转折原句程序都和原文逐字对过；对不上的去掉了，并在「提醒」里写明。"
                     "「这件事」「冲突」「转折」是模型的概括，用之前看一眼原文。"),
             ("原文", "每篇的原文副本在 情节库/原文/，文件名以编号开头。"),
             ("慎用", HELP["慎用"]),
             ("下一步", "挑 4–6 件事排成一个小连载：在 Codex 里说「从情节库里排一个 5 篇的连载」。")]
    lines += [(k, HELP[k]) for k in ("本人定级", "观点")]
    for k, v in lines:
        sh2.append([k, v])
    for row in sh2.iter_rows():
        row[0].font = Font(bold=True)
        for c in row:
            c.alignment = wrap
    tmp = path.with_suffix(".part.xlsx")
    wb.save(tmp)
    try:
        tmp.replace(path)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise zm.UserError(f"{path.name} 写不进去：正在 Excel / WPS 里开着。关掉后重跑 build") from None


CSS = """body{font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif;margin:0;background:#f6f7f9;color:#222}
header{background:#1b5c95;color:#fff;padding:16px 24px}header h1{margin:0;font-size:20px}header p{margin:6px 0 0;opacity:.85;font-size:13px}
.bar{position:sticky;top:0;background:#fff;padding:10px 24px;border-bottom:1px solid #ddd;display:flex;gap:8px;flex-wrap:wrap;z-index:2}
.bar select,.bar input{padding:5px 8px;font-size:14px}.bar span{font-size:13px;color:#666;align-self:center}
main{padding:16px 24px;max-width:1200px}
.card{background:#fff;border-radius:8px;padding:14px 16px;margin:0 0 12px;box-shadow:0 1px 3px rgba(0,0,0,.08);border-left:5px solid #ccc}
.card.A{border-color:#2e7d32}.card.B{border-color:#f9a825}.card.C{border-color:#bbb}
.card h3{margin:0 0 6px;font-size:16px}.meta{font-size:12px;color:#777;margin-bottom:8px}
.tag{display:inline-block;background:#eef3f8;color:#1b5c95;border-radius:3px;padding:0 6px;margin-right:4px;font-size:12px}
.tag.warn{background:#fdecea;color:#c62828}.row{font-size:14px;margin:3px 0}.row b{color:#555;font-weight:600;margin-right:4px}
.quote{border-left:3px solid #ddd;padding-left:8px;color:#444;margin:6px 0;font-size:14px}
ol{margin:6px 0 0 18px;padding:0;font-size:14px}.flag{font-size:12px;color:#c62828;margin-top:6px}
.todo{color:#c77700}"""

JS = """const q=s=>document.querySelector(s),cards=[...document.querySelectorAll('.card')];
function f(){const g=q('#g').value,t=q('#t').value,v=q('#v').value,k=q('#k').value.trim();let n=0;
cards.forEach(c=>{const ok=(!g||c.dataset.g===g||(g==='AB'&&'AB'.includes(c.dataset.g)))&&(!t||c.dataset.t===t)&&(!v||c.dataset.v===v)&&(!k||c.innerText.includes(k));
c.style.display=ok?'':'none';if(ok)n++});q('#n').textContent=n+' 篇'}
['#g','#t','#v','#k'].forEach(s=>q(s).addEventListener('input',f));f();"""


def e(s) -> str:
    return html.escape(str(s or ""))


def write_html(path: Path, data: list[dict], ws: Path) -> None:
    views = cm.core_views(ws)
    themes = sorted({r["主题"] for r in data if r["主题"]})
    shown = [r for r in data if r["_eff"] != cm.DROP]
    by = {g: sum(1 for r in shown if r["_eff"] == g) for g in cm.GRADES_OK}
    cards = []
    for r in shown:
        g = r["_eff"]
        tags = [f'<span class="tag">{e(r["主题"])}</span>'] if r["主题"] else []
        if r["观点"]:
            tags.append(f'<span class="tag" title="{e(r["_view_text"])}">{e(r["观点"])}</span>')
        if r["慎用"]:
            tags.append(f'<span class="tag warn">慎用：{e(r["慎用"])}</span>')
        body = [f'<div class="row"><b>这件事</b>{e(r["这件事"])}</div>'] if r["这件事"] else []
        if g in ("A", "B"):
            for k in ("冲突", "转折", "开头一句", "人物"):
                if r[k]:
                    body.append(f'<div class="row"><b>{k}</b>{e(r[k])}</div>')
            for lab, s in (("冲突原句", r["_cs"]), ("转折原句", r["_ts"])):
                if s:
                    body.append(f'<div class="quote" title="{lab}">「{e(s)}」</div>')
            if r["_beats"]:
                lis = "".join(f"<li>{e(b).replace('【待补', '<span class=todo>【待补').replace('】', '】</span>')}</li>" for b in r["_beats"])
                body.append(f"<ol>{lis}</ol>")
            if r["要补的细节"]:
                body.append(f'<div class="row"><b>要补</b><span class="todo">{e(r["要补的细节"])}</span></div>')
        if r["金句（原文）"]:
            body.append(f'<div class="quote">「{e(r["金句（原文）"])}」</div>')
        if r["提醒"]:
            body.append(f'<div class="flag">{e(r["提醒"])}</div>')
        if r["本人备注"]:
            body.append(f'<div class="row"><b>本人备注</b>{e(r["本人备注"])}</div>')
        mark = f"（本人改为 {g}）" if r["本人定级"] and r["本人定级"] != r["等级"] else ""
        cards.append(f'<div class="card {g}" data-g="{g}" data-t="{e(r["主题"])}" data-v="{e(r["观点"])}">'
                     f'<h3>{e(r["编号"])} · {g}{mark} · {e(r["标题"])}</h3>'
                     f'<div class="meta">{e(r["日期"] or "日期不详")} · {r["字数"]} 字 · 原文/{e(r["_file"])}</div>'
                     f'<div>{"".join(tags)}</div>{"".join(body)}</div>')
    opt = lambda xs: "".join(f'<option value="{e(v)}">{e(t)}</option>' for v, t in xs)  # noqa: E731
    page = f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>情节库</title><style>{CSS}</style></head><body>
<header><h1>情节库</h1><p>共 {len(shown)} 篇：A {by['A']}、B {by['B']}、C {by['C']}。{cm.now().strftime('%Y-%m-%d %H:%M')} 生成。原句都和原文逐字对过；概括是模型写的，用之前看原文。</p></header>
<div class="bar"><select id="g">{opt([("AB", "A 和 B"), ("", "全部等级"), ("A", "只看 A"), ("B", "只看 B"), ("C", "只看 C")])}</select>
<select id="t">{opt([("", "全部主题")] + [(t, t) for t in themes])}</select>
<select id="v">{opt([("", "全部观点")] + [(f"V{i}", f"V{i} {v[:16]}") for i, v in enumerate(views, 1)])}</select>
<input id="k" placeholder="搜关键词"><span id="n"></span></div>
<main>{"".join(cards)}</main><script>{JS}</script></body></html>"""
    path.write_text(page, encoding="utf-8")


def run(ws: Path) -> int:
    md = cm.mine_dir(ws)
    if not cm.grades(ws):
        raise zm.UserError("还没有定级的旧文：先 import，再 grade")
    data, mk = rows(ws)
    xp = md / cm.XLSX
    cm.backup(xp)
    write_xlsx(xp, data)
    hp = md / cm.HTML
    write_html(hp, data, ws)
    by = {g: sum(1 for r in data if r["_eff"] == g) for g in cm.GRADES_OK + (cm.DROP,)}
    views = cm.core_views(ws)
    print(f"情节库：{xp}")
    print(f"网页：{hp}（浏览器打开，可以按等级、主题、观点筛）")
    print(f"  A {by['A']} 篇、B {by['B']} 篇、C {by['C']} 篇" + (f"、本人标了不用 {by[cm.DROP]} 篇" if by[cm.DROP] else ""))
    if mk:
        print(f"  · 保留了本人在表里改的定级和备注 {len(mk)} 条")
    for i, v in enumerate(views, 1):
        n = sum(1 for r in data if r["观点"] == f"V{i}" and r["_eff"] in ("A", "B"))
        print(f"  · V{i} {v[:24]}：A、B 共 {n} 篇")
    caution = sum(1 for r in data if r["慎用"] and r["_eff"] in ("A", "B"))
    if caution:
        print(f"  · {caution} 篇 A、B 涉及轻生、重病、去世这类内容，标了「慎用」")
    print("下一步：请本人看 A 和 B，不对的在 Excel「本人定级」里改；然后挑 4–6 件排连载（series）。")
    zm.remember_workspace(ws)
    return 0
