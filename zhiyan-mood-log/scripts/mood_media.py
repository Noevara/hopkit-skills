"""情绪记录：趋势图（Pillow）、Excel、Word、练习网页。全部本机生成。"""
from __future__ import annotations

import datetime as _dt
import html
import json
import math
import os
from pathlib import Path

import mood_core as mc


def _cjk_font(size: int):
    from PIL import ImageFont
    win = os.environ.get("WINDIR", r"C:\Windows")
    for f in ("/System/Library/Fonts/PingFang.ttc", "/System/Library/Fonts/STHeiti Medium.ttc",
              "/System/Library/Fonts/Hiragino Sans GB.ttc", "/Library/Fonts/Arial Unicode.ttf",
              os.path.join(win, "Fonts", "msyh.ttc"), os.path.join(win, "Fonts", "msyh.ttf"),
              os.path.join(win, "Fonts", "simhei.ttf"), os.path.join(win, "Fonts", "simsun.ttc"),
              "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
              "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"):
        try:
            if os.path.exists(f):
                return ImageFont.truetype(f, size)
        except OSError:
            continue
    return None


def _num_font(size: int):
    from PIL import ImageFont
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


# ---------------------------------------------------------------- 趋势图

def trend_png(d: dict, days: int, out: Path) -> bool:
    from PIL import Image, ImageDraw
    end = mc.today()
    start = end - _dt.timedelta(days=days - 1)
    daily = {k: v for k, v in mc.by_day(d["diary"]).items() if start <= k <= end}
    sleep: dict[_dt.date, float] = {}
    for e in d["diary"]:
        if "sleep_h" in e:
            sleep[_dt.date.fromisoformat(e["date"])] = e["sleep_h"]
    for r in d.get("sleep", []):
        sleep.setdefault(_dt.date.fromisoformat(r["date"]), r["sleep_min"] / 60)
    sleep = {k: v for k, v in sleep.items() if start <= k <= end}
    if not daily and not sleep:
        return False
    W = 1000
    panels = [p for p in ("mood", "sleep") if (p == "mood" and daily) or (p == "sleep" and sleep)]
    PH = 330
    im = Image.new("RGB", (W, PH * len(panels)), "white")
    dr = ImageDraw.Draw(im)
    cjk, num = _cjk_font(20), _num_font(15)
    span = (end - start).days or 1

    def X(dd):  # 两头各留 16 像素，柱子不出框
        return 86 + (dd - start).days / span * (W - 142)

    for i, kind in enumerate(panels):
        oy = i * PH
        T, B = oy + 56, oy + PH - 46
        ymax = 10 if kind == "mood" else max(10, math.ceil(max(sleep.values())))

        def Y(v):
            return B - v / ymax * (B - T)
        for t in (range(0, 11, 2) if kind == "mood" else range(0, ymax + 1, 2)):
            dr.line([(70, Y(t)), (W - 40, Y(t))], fill=(232, 232, 232))
            dr.text((62, Y(t)), str(t), fill=(90, 90, 90), font=num, anchor="rm")
        step = max(1, math.ceil(span / 6))
        for o in range(0, span + 1, step):
            dd = start + _dt.timedelta(days=o)
            dr.text((X(dd), B + 8), dd.strftime("%m-%d"), fill=(90, 90, 90), font=num, anchor="mt")
        dr.rectangle([70, T, W - 40, B], outline=(170, 170, 170))
        if kind == "mood":
            pts = sorted(daily.items())
            seg = []
            for k, v in pts:  # 断开没记的日子，不连线
                if seg and (k - seg[-1][0]).days > 1:
                    if len(seg) > 1:
                        dr.line([(X(a), Y(b)) for a, b in seg], fill=(46, 125, 50), width=2)
                    seg = []
                seg.append((k, v))
            if len(seg) > 1:
                dr.line([(X(a), Y(b)) for a, b in seg], fill=(46, 125, 50), width=2)
            for k, v in pts:
                dr.ellipse([X(k) - 4, Y(v) - 4, X(k) + 4, Y(v) + 4], fill=(46, 125, 50))
            # 7 天滑动平均（窗口里至少记了 3 天）
            ma = []
            for k, _ in pts:
                w = [v for kk, v in pts if 0 <= (k - kk).days < 7]
                if len(w) >= 3:
                    ma.append((k, sum(w) / len(w)))
            if len(ma) > 1:
                dr.line([(X(a), Y(b)) for a, b in ma], fill=(239, 108, 0), width=3)
            title = f"每天的情绪分（0 最糟，10 最好）　最近 {days} 天" if cjk else f"Daily mood (0-10), last {days} days"
            if len(ma) > 1:
                dr.line([(W - 250, oy + 34), (W - 228, oy + 34)], fill=(46, 125, 50), width=3)
                dr.text((W - 222, oy + 34), "每天" if cjk else "daily", fill=(60, 60, 60), font=cjk or num, anchor="lm")
                dr.line([(W - 160, oy + 34), (W - 138, oy + 34)], fill=(239, 108, 0), width=3)
                dr.text((W - 132, oy + 34), "7 天平均" if cjk else "7-day avg", fill=(60, 60, 60), font=cjk or num, anchor="lm")
        else:
            bw = max(3, min(22, (W - 142) / (span + 1) * 0.6))
            for k, v in sorted(sleep.items()):
                dr.rectangle([X(k) - bw / 2, Y(v), X(k) + bw / 2, B], fill=(92, 107, 192))
            title = f"睡着的时长（小时）　最近 {days} 天" if cjk else f"Sleep hours, last {days} days"
        dr.text((16, oy + 14), title, fill=(30, 30, 30), font=cjk or num)
    im.save(out)
    return True


# ---------------------------------------------------------------- Excel

def export_xlsx(d: dict, out: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    wb = Workbook()
    sheets = [
        ("情绪日记", ["日期", "时间", "情绪分(0-10)", "情绪和强度", "发生了什么", "睡了几小时", "标签", "备注"],
         [[e["date"], e.get("time", ""), e["mood"], mc.feels_text(e.get("feels", [])), e.get("event", ""),
           e.get("sleep_h", ""), "、".join(e.get("tags", [])), e.get("note", "")] for e in sorted(d["diary"], key=lambda e: (e["date"], e.get("time", "")))]),
        ("想法记录", ["日期", "时间", "当时发生了什么", "情绪和强度", "当时的想法", "支持的事实", "不支持的事实", "对朋友会说", "更全面的说法",
                    "之后的情绪", "思维误区", "接下来做什么"],
         [[t["date"], t.get("time", ""), t.get("situation", ""), mc.feels_text(t.get("feels", [])), t.get("thought", ""),
           t.get("evidence_for", ""), t.get("evidence_against", ""), t.get("friend", ""), t.get("balanced", ""),
           mc.feels_text(t.get("feels_after", [])), "、".join(t.get("traps", [])), t.get("action", "")] for t in sorted(d["thoughts"], key=lambda t: t["date"])]),
        ("睡眠", ["起床那天", "上床", "入睡用(分钟)", "醒来", "起床", "半夜醒着(分钟)", "在床上(分钟)", "睡着(分钟)", "睡眠效率%", "白天小睡(分钟)", "睡得怎么样(1-5)"],
         [[r["date"], r["bed"], r["latency_min"], r["wake"], r["up"], r["awake_min"], r["in_bed_min"], r["sleep_min"], r["efficiency"],
           r.get("nap_min", ""), r.get("quality", "")] for r in sorted(d["sleep"], key=lambda r: r["date"])]),
        ("自评量表", ["日期", "量表", "总分", "区间", "各题得分", "对生活的影响"],
         [[r["date"], mc.SCALES[r["scale"]]["name"], r["total"], f"{r['range']}（{r['band']}）", " ".join(map(str, r["answers"])),
           mc.DIFFICULTY[r["difficulty"]] if r.get("difficulty") is not None else ""] for r in sorted(d["scales"], key=lambda r: r["date"])]),
    ]
    wb.remove(wb.active)
    for name, head, rows in sheets:
        ws = wb.create_sheet(name)
        ws.append(head)
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in rows:
            ws.append(r)
        for i, h in enumerate(head, 1):
            col = ws.cell(1, i).column_letter
            long_ = any(k in h for k in ("发生", "想法", "事实", "说", "备注", "说法"))
            ws.column_dimensions[col].width = 34 if long_ else max(10, len(h) * 2 + 2)
            if long_:
                for c in ws[col][1:]:
                    c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.freeze_panes = "A2"
    tip = wb.create_sheet("说明")
    tip.append([mc.DISCLAIMER])
    tip.column_dimensions["A"].width = 110
    tip["A1"].alignment = Alignment(wrap_text=True)
    wb.save(out)


# ---------------------------------------------------------------- Word

def _doc():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(2)
        s.top_margin = s.bottom_margin = Cm(1.8)
    st_ = doc.styles["Normal"]
    st_.font.name = "Microsoft YaHei"
    st_.font.size = Pt(10.5)
    st_.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    return doc


def _table(doc, head, rows, widths=None):
    from docx.shared import Cm
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    for i, h in enumerate(head):
        t.rows[0].cells[i].text = h
        for r in t.rows[0].cells[i].paragraphs[0].runs:
            r.bold = True
    for row in rows:
        cs = t.add_row().cells
        for i, v in enumerate(row):
            cs[i].text = str(v)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    return t


def summary_docx(d: dict, days: int, png: Path | None, out: Path, with_notes: bool) -> None:
    from docx.shared import Cm
    doc = _doc()
    doc.add_heading("情绪记录摘要", level=1)
    doc.add_paragraph(f"整理日期：{mc.today().isoformat()}　范围：最近 {days} 天。以下内容由本人记录、电脑按记录汇总，仅供就诊时参考。")
    s = mc.diary_summary(d, days)
    if s["entries"]:
        doc.add_heading("情绪分（0 最糟，10 最好）", level=2)
        doc.add_paragraph(f"记了 {s['logged_days']} 天（{s['first']} 到 {s['last']}），每天平均 {mc.f1(s['mean'])} 分，"
                          f"最低 {mc.f1(s['lo'])}，最高 {mc.f1(s['hi'])}。最近 14 天里有 {s['low14']} 天在 3 分及以下。")
        if png and png.exists():
            doc.add_picture(str(png), width=Cm(16.5))
        _table(doc, ["周（从周一起）", "记了几天", "平均", "最低", "最高"],
               [[w.isoformat(), n, mc.f1(m), mc.f1(lo), mc.f1(hi)] for w, n, m, lo, hi in s["weeks"]])
        if s["feels"]:
            doc.add_paragraph("记得最多的情绪：" + "、".join(f"{k}（{n} 次）" for k, n, _ in s["feels"][:8]) + "。")
    ss = mc.sleep_summary(d.get("sleep", []), 14)
    if ss:
        doc.add_heading("睡眠（最近 14 天）", level=2)
        doc.add_paragraph(f"记了 {ss['nights']} 晚：平均在床上 {mc.hm(ss['in_bed'])}，睡着 {mc.hm(ss['sleep'])}，入睡用 {mc.hm(ss['latency'])}，"
                          f"半夜醒着 {mc.hm(ss['awake'])}，睡眠效率 {ss['eff']}%。入睡或半夜醒着超过 30 分钟的 {ss['hard']} 晚，"
                          f"睡着不到 6 小时的 {ss['short']} 晚。")
    if d.get("scales"):
        doc.add_heading("自评量表", level=2)
        _table(doc, ["日期", "量表", "总分", "区间", "各题得分"],
               [[r["date"], mc.SCALES[r["scale"]]["name"], r["total"], f"{r['range']}（{r['band']}）", " ".join(map(str, r["answers"]))]
                for r in sorted(d["scales"], key=lambda r: (r["date"], r["scale"]))])
        doc.add_paragraph(mc.NOT_DIAGNOSIS)
    if with_notes:
        es = sorted(mc.window(d["diary"], days), key=lambda e: (e["date"], e.get("time", "")))
        if es:
            doc.add_heading("每天的记录", level=2)
            _table(doc, ["日期", "情绪分", "情绪", "发生了什么"],
                   [[e["date"] + (" " + e["time"] if e.get("time") else ""), e["mood"], mc.feels_text(e.get("feels", [])),
                     "；".join(x for x in (e.get("event", ""), e.get("note", "")) if x)] for e in es], widths=[3, 1.6, 4, 8.4])
    doc.add_heading("想问医生的", level=2)
    for _ in range(3):
        doc.add_paragraph("□ ________________________________________________")
    p = doc.add_paragraph(mc.DISCLAIMER)
    p.runs[0].italic = True
    doc.save(out)


def thoughts_docx(rows: list[dict], out: Path, blank: int = 0) -> None:
    doc = _doc()
    doc.add_heading("想法记录" + ("（空白表）" if blank else ""), level=1)
    doc.add_paragraph("一件事让你情绪起伏时填一张。只写当时的事实和想法，不评判自己写得好不好。")
    for t in rows:
        doc.add_heading(t["date"] + (" " + t["time"] if t.get("time") else ""), level=2)
        _table(doc, ["", ""], [
            ["当时发生了什么", t.get("situation", "")], ["情绪和强度（0～100）", mc.feels_text(t.get("feels", []))],
            ["当时的想法", t.get("thought", "")], ["支持的事实", t.get("evidence_for", "")],
            ["不支持的事实", t.get("evidence_against", "")], ["如果是好朋友，我会对他说", t.get("friend", "")],
            ["更全面的说法", t.get("balanced", "")], ["现在的情绪和强度", mc.feels_text(t.get("feels_after", []))],
            ["自己勾的思维误区", "、".join(t.get("traps", []))], ["接下来做什么", t.get("action", "")]], widths=[4.5, 12.5])
    for i in range(blank):
        if i or rows:
            doc.add_page_break()
        doc.add_heading("日期：____年____月____日", level=2)
        _table(doc, ["", ""], [[q, "\n\n"] for _, q in mc.QUESTIONS] + [["接下来做什么", "\n\n"]], widths=[6, 11])
        doc.add_paragraph("思维误区清单（对照着勾，可以不勾）：" + "；".join(f"{k}：{v}" for k, v in mc.TRAPS.items()))
    doc.add_paragraph(mc.DISCLAIMER).runs[0].italic = True
    doc.save(out)


# ---------------------------------------------------------------- 练习网页

BREATH = {
    "4-6": {"name": "吸 4 秒、呼 6 秒", "steps": [("吸气", 4, "in"), ("呼气", 6, "out")],
            "intro": "用鼻子慢慢吸气，嘴巴像吹蜡烛一样慢慢呼气。呼气比吸气长一点，人会慢慢松下来。"},
    "box": {"name": "方块呼吸（4-4-4-4）", "steps": [("吸气", 4, "in"), ("屏住", 4, "hold"), ("呼气", 4, "out"), ("屏住", 4, "hold0")],
            "intro": "吸气、屏住、呼气、屏住，各 4 秒，像沿着一个方块的四条边走一圈。"},
    "4-7-8": {"name": "4-7-8 呼吸", "steps": [("吸气", 4, "in"), ("屏住", 7, "hold"), ("呼气", 8, "out")],
              "intro": "鼻子吸气 4 秒，屏住 7 秒，嘴巴呼气 8 秒。屏气时间长，刚开始做 4 轮就够，觉得憋就改用「吸 4 呼 6」。"},
}
BREATH_SAFE = "感到头晕、胸闷或憋气，就停下来，恢复平常的呼吸。开车、骑车、游泳时不要做。"

PMR = [("双手", "握紧拳头"), ("前臂和上臂", "弯起手臂，用力绷紧胳膊"), ("额头", "用力皱眉、抬眉"), ("眼睛和脸颊", "紧紧闭眼、皱起鼻子"),
       ("下巴和嘴", "咬紧牙、嘴角往后拉"), ("脖子和肩膀", "肩膀往上耸，靠近耳朵"), ("背", "两边肩胛骨往中间夹"),
       ("肚子", "收紧肚子"), ("大腿和臀部", "夹紧大腿和臀部"), ("小腿", "脚尖往回勾"), ("脚", "脚趾往下抓")]
PMR_SAFE = "有伤、疼痛或做过手术的部位跳过，绷紧到七八分就行，不要用力到疼。"

GROUND = ["看：说出你现在能看到的 5 样东西。", "摸：说出你现在能摸到的 4 样东西，感受一下它们的质地。",
          "听：说出你现在能听到的 3 种声音。", "闻：说出你能闻到的 2 种气味（闻不到就想两种你喜欢的气味）。",
          "尝：说出嘴里的 1 种味道，或者喝一口水。", "最后，慢慢吸一口气，再慢慢呼出来。看看你现在在哪里、今天是几号。"]

_PAGE = """<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{title}</title><style>
:root{{--c:#2e7d32}}*{{box-sizing:border-box}}body{{margin:0;font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif;background:#f4f7f4;color:#223;
display:flex;min-height:100vh;align-items:center;justify-content:center}}main{{max-width:560px;width:100%;padding:24px;text-align:center}}
h1{{font-size:22px;font-weight:600;margin:0 0 8px}}.intro{{color:#555;line-height:1.7;font-size:15px;margin:0 0 18px}}
.stage{{height:300px;display:flex;align-items:center;justify-content:center}}
.ball{{width:120px;height:120px;border-radius:50%;background:radial-gradient(circle at 40% 35%,#a5d6a7,var(--c));transform:scale(.6);opacity:.9}}
.word{{font-size:30px;font-weight:600;min-height:44px;margin:4px 0}}.count{{font-size:18px;color:#666;min-height:26px}}
.step{{font-size:21px;line-height:1.7;min-height:120px;display:flex;align-items:center;justify-content:center;padding:0 8px}}
button{{font-size:17px;padding:10px 26px;border-radius:24px;border:0;background:var(--c);color:#fff;margin:6px;cursor:pointer}}
button.alt{{background:#e0e0e0;color:#333}}.safe{{color:#8a5a00;font-size:13px;line-height:1.6;margin-top:18px}}
.foot{{color:#999;font-size:12px;margin-top:10px;line-height:1.6}}
@media (prefers-reduced-motion:reduce){{.ball{{transition:none!important}}}}
</style></head><body><main><h1>{title}</h1><p class="intro">{intro}</p>{body}
<div><button id="go">开始</button><button id="stop" class="alt">停止</button></div>
<p class="safe">{safe}</p><p class="foot">{foot}</p></main><script>
const P={data};
</script><script>{script}</script></body></html>"""

_BREATH_JS = """
const ball=document.querySelector('.ball'),word=document.querySelector('.word'),cnt=document.querySelector('.count');
let timer=null,left=0;
function stop(){clearTimeout(timer);timer=null;word.textContent='已停止';cnt.textContent='';ball.style.transition='transform 1s';ball.style.transform='scale(.6)';}
function run(){
  const end=Date.now()+P.minutes*60000;let i=0,round=0;
  function next(){
    if(Date.now()>=end&&i===0){word.textContent='做完了';cnt.textContent='一共 '+round+' 轮。慢慢睁开眼，感受一下现在的身体。';ball.style.transform='scale(.6)';timer=null;return;}
    const [w,s,k]=P.steps[i];word.textContent=w;ball.style.transition='transform '+s+'s ease-in-out';
    if(k==='in')ball.style.transform='scale(1.25)';else if(k==='out')ball.style.transform='scale(.6)';
    let n=s;cnt.textContent=n;
    const tick=()=>{n--;if(n>0){cnt.textContent=n;timer=setTimeout(tick,1000);}else{i=(i+1)%P.steps.length;if(i===0)round++;next();}};
    timer=setTimeout(tick,1000);
  }
  next();
}
document.getElementById('go').onclick=()=>{if(timer)return;run();};
document.getElementById('stop').onclick=stop;
"""

_STEPS_JS = """
const box=document.querySelector('.step'),cnt=document.querySelector('.count');let timer=null;
function stop(){clearTimeout(timer);timer=null;box.textContent='已停止';cnt.textContent='';}
function run(){
  let i=0;
  function show(){
    if(i>=P.steps.length){box.textContent='做完了。慢慢活动一下手脚，再睁开眼睛。';cnt.textContent='';timer=null;return;}
    const [t,s]=P.steps[i];box.textContent=t;
    if(!s){cnt.textContent='（准备好了点「下一步」）';timer=1;return;}
    let n=s;cnt.textContent=n+' 秒';
    const tick=()=>{n--;if(n>0){cnt.textContent=n+' 秒';timer=setTimeout(tick,1000);}else{i++;show();}};
    timer=setTimeout(tick,1000);
  }
  window._next=()=>{if(timer===1){i++;show();}};
  show();
}
document.getElementById('go').onclick=()=>{if(timer&&timer!==1)return;if(timer===1){window._next();return;}run();document.getElementById('go').textContent=P.manual?'下一步':'开始';};
document.getElementById('stop').onclick=()=>{stop();document.getElementById('go').textContent='开始';};
"""

FOOT = "这个页面不联网、不收集任何信息，可以存在手机或电脑上随时打开。它是放松练习，不能代替治疗；有轻生的念头请拨打心理援助热线 12356，有危险时拨打 110 或 120。"


def breath_html(pattern: str, minutes: float, out: Path, steps=None) -> str:
    if steps:
        spec = {"name": "自定节奏 " + "-".join(str(s) for _, s, _ in steps), "steps": steps,
                "intro": "按你设定的秒数吸气、屏住、呼气。"}
    else:
        spec = BREATH[pattern]
    per = sum(s for _, s, _ in spec["steps"])
    rounds = max(1, round(minutes * 60 / per))
    body = '<div class="stage"><div class="ball"></div></div><div class="word">准备好了就点「开始」</div><div class="count"></div>'
    intro = html.escape(spec["intro"] + f"每轮 {per} 秒，大约 {rounds} 轮、{minutes:g} 分钟。坐着或躺着，肩膀放松，跟着圆圈：变大时吸气，变小时呼气。")
    page = _PAGE.format(title=html.escape("呼吸练习：" + spec["name"]), intro=intro, body=body, safe=html.escape(BREATH_SAFE),
                        foot=html.escape(FOOT), data=json.dumps({"steps": spec["steps"], "minutes": minutes}, ensure_ascii=False),
                        script=_BREATH_JS)
    out.write_text(page, encoding="utf-8")
    return spec["name"]


def pmr_steps(tense: int = 5, relax: int = 20) -> list:
    st = [("找个舒服的姿势坐好或躺好，闭上眼睛，先自然地呼吸三次。", 10)]
    for part, how in PMR:
        st += [(f"{part}：{how}，保持住……", tense), (f"放松{part}，感受紧和松的不同。", relax)]
    st.append(("全身都放松下来了。再安静地呼吸一会儿。", 20))
    return st


def steps_html(kind: str, out: Path) -> str:
    if kind == "pmr":
        title, intro, safe, steps, manual = ("渐进式肌肉放松", "从手到脚，一共 11 组，每组先绷紧 5 秒、再放松 20 秒，大约 5 分钟。跟着页面上的字做。",
                                             PMR_SAFE, pmr_steps(), False)
    elif kind == "ground":
        title, intro, safe, steps, manual = ("5-4-3-2-1 回到当下", "心慌、脑子停不下来的时候，用五种感官把注意力拉回眼前。每一步做完点「下一步」。",
                                             "做的时候不用追求做对，慢慢来。", [(s, 0) for s in GROUND], True)
    else:
        raise mc.UserError(f"练习「{kind}」不认识，可选：breathe（呼吸）、pmr（肌肉放松）、ground（5-4-3-2-1 回到当下）")
    body = '<div class="step">准备好了就点「开始」</div><div class="count"></div>'
    page = _PAGE.format(title=html.escape(title), intro=html.escape(intro), body=body, safe=html.escape(safe), foot=html.escape(FOOT),
                        data=json.dumps({"steps": steps, "manual": manual}, ensure_ascii=False), script=_STEPS_JS)
    out.write_text(page, encoding="utf-8")
    return title
