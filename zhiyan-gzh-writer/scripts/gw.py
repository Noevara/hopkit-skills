"""公众号写作·公众号排版：核对标题和摘要字数、标题党、诱导分享关注、极限词、外链、本地图片、段落和小标题；把 Markdown 排成能直接粘进公众号编辑器的网页（点「复制正文」再粘贴），也可以出 Word。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
import gw_rules as R

SAMPLE = """标题：冬天手脚冰凉，先把这三件事做对
作者：小林
摘要：手脚冰凉多半和穿、动、吃有关。三件日常能做的小事，加一个什么时候该去看医生的判断方法。

每到冬天，办公室里总有人捧着热水杯不放手，脚底下还垫个暖脚宝。手脚冰凉很常见，大多数时候不是病，是日常习惯没跟上天气。

这篇说三件马上能做的事，最后说一下什么情况要去医院。

## 一、先穿对：脚踝和脖子别露

身体散热最快的是头颈和四肢末端。穿九分裤露脚踝、穿低领毛衣不戴围巾，热量就从这些地方跑掉了。

- 袜子选羊毛或加厚棉袜，袜口能盖住脚踝
- 出门戴围巾，围住脖子比多穿一件外套管用
- 鞋子别太紧，太紧了血液循环反而差

## 二、每坐一小时，起来动三分钟

久坐不动，腿部的血液回流变慢，脚自然就凉。设一个整点提醒，站起来做这几个动作：

1. 原地踮脚尖 30 次
2. 甩手、握拳再张开 20 次
3. 去接一杯温水，顺便走两圈

> 不用专门去健身房，关键是别连着坐太久。

## 三、早饭吃热的，别空着肚子

早上不吃饭，身体产热不够，一上午手都是凉的。一碗热粥、一个鸡蛋，比喝一大杯冰美式强得多。

![一碗热粥和一个鸡蛋](早餐.jpg)

## 什么时候要去看医生

如果手脚冰凉同时有下面这些情况，别自己扛，去医院查一查：

- 手指遇冷先变白、再变紫、再变红
- 一只脚明显比另一只凉，走路腿疼
- 总觉得累、怕冷，体重莫名其妙往上涨

以上是日常保暖的建议，不能代替医生的诊断。觉得有用的话，可以转给一到冬天就手脚冰凉的朋友。
"""


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load(f):
    p = hk.need_file(f, ".md", ".txt", ".docx", ".markdown")
    meta, body = R.parse(hk.read_text(p))
    if not body.strip():
        raise hk.UserError(f"{p.name} 没有正文")
    return p, meta, body


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path(".")
    d.mkdir(parents=True, exist_ok=True)
    f = hk.new_path(d / "公众号文章示例.md")
    f.write_text(SAMPLE, encoding="utf-8")
    print(f"示例：{f}")
    print("开头写「标题：」「作者：」「摘要：」，下面是正文：「## 」是小标题，「- 」是列表，「> 」是引用，「![图片说明](图片文件)」插图。")
    return 0


def cmd_check(a):
    nbad = nall = 0
    for f in a.files:
        p, meta, body = load(f)
        issues = R.check(meta, body)
        n = R.chars(R.plain(body))
        heads = len(re.findall(r"^#{2,4}\s+\S", body, flags=re.M))
        print(f"【{p.name}】标题 {R.chars(meta['标题'])} 字，摘要 {R.chars(meta['摘要'])} 字，正文 {n} 字（约 {max(1, round(n / 400))} 分钟读完），{heads} 个小标题")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。")
    print(f"标题最多 {R.TITLE_MAX} 字、摘要最多 {R.DIGEST_MAX} 字、正文最多 2 万字，按公众号后台常见的限制查；以后台当前提示为准。")
    return 1 if nbad else 0


def cmd_html(a):
    p, meta, body = load(a.file)
    if a.theme not in R.THEMES:
        raise hk.UserError(f"配色可选：{'、'.join(R.THEMES)}")
    issues = R.check(meta, body)
    article, local = R.to_html(body, a.theme, p.parent)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".html") if a.out else p.with_name(p.stem + "-公众号.html"))
    out.write_text(R.page(meta, article, issues), encoding="utf-8")
    print(f"排版好的网页：{out}")
    print("用浏览器打开，点「复制正文」，到公众号后台「新的创作 → 文章」的正文里粘贴；标题、作者、摘要另外填。")
    if local:
        print(f"有 {len(local)} 张本地图片（{'、'.join(Path(x).name for x in local[:5])}）粘贴不过去，网页里虚线框是位置，到编辑器里在那儿重新插图。")
    bad = [x for x in issues if x[0] == "✘"]
    if bad:
        print(f"\n还有 {len(bad)} 个要改的（check 看全部）：")
        show(bad)
    return 0


def cmd_docx(a):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    p, meta, body = load(a.file)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else p.with_name(p.stem + ".docx"))
    doc = Document()
    st = doc.styles["Normal"]
    st.font.size = Pt(11)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    doc.add_heading(meta["标题"] or p.stem, level=0)
    info = [f"{k}：{meta[k]}" for k in ("作者", "摘要") if meta[k]]
    for x in info:
        para = doc.add_paragraph(x)
        para.runs[0].font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    def runs(par, text):
        text = R.LINK.sub(lambda m: f"{m[1]}（{m[2]}）", text)
        for part in re.split(r"(\*\*.+?\*\*)", text):
            if part.startswith("**") and part.endswith("**") and len(part) > 4:
                par.add_run(part[2:-2]).bold = True
            elif part:
                par.add_run(part.replace("`", ""))
    for ln in body.splitlines():
        t = ln.strip()
        if not t or re.fullmatch(r"-{3,}|\*{3,}|```.*", t) or re.fullmatch(r"\|?\s*:?-{2,}.*", t):
            continue
        m = re.match(r"^(#{1,4})\s+(.+)$", t)
        if m:
            doc.add_heading(m[2], level=min(3, max(1, len(m[1]) - 1)))
            continue
        m = R.IMG.match(t)
        if m:
            src = (p.parent / m[2]) if not re.match(r"https?://", m[2]) else None
            if src and src.is_file() and src.suffix.lower() in (".png", ".jpg", ".jpeg", ".gif", ".bmp"):
                try:
                    from docx.shared import Cm
                    doc.add_picture(str(src), width=Cm(14))
                except Exception:
                    doc.add_paragraph(f"【图：{m[1] or Path(m[2]).name}】")
            else:
                doc.add_paragraph(f"【图：{m[1] or Path(m[2]).name}】")
            continue
        m = re.match(r"^([-*+])\s+(.+)$", t)
        if m:
            runs(doc.add_paragraph(style="List Bullet"), m[2])
            continue
        m = re.match(r"^\d+[.)、]\s+(.+)$", t)
        if m:
            runs(doc.add_paragraph(style="List Number"), m[1])
            continue
        if t.startswith(">"):
            par = doc.add_paragraph(style="Quote") if "Quote" in [s.name for s in doc.styles] else doc.add_paragraph()
            runs(par, t.lstrip("> "))
            continue
        if t.startswith("|"):
            doc.add_paragraph("　".join(x.strip() for x in t.strip("|").split("|")))
            continue
        runs(doc.add_paragraph(), t)
    doc.save(out)
    print(f"Word：{out}（给别人改稿、存档用；发公众号用 html 命令出的网页）")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '已装')}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="gw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="公众号文章示例")
    c.add_argument("--out", help="放到哪个文件夹")
    c = s.add_parser("check", help="核对文章")
    c.add_argument("files", nargs="+")
    c = s.add_parser("html", help="排成能粘进公众号的网页")
    c.add_argument("file")
    c.add_argument("--theme", default="青", help="配色：" + "、".join(R.THEMES))
    c.add_argument("--out")
    c = s.add_parser("docx", help="出 Word")
    c.add_argument("file")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "html": cmd_html, "docx": cmd_docx}, argv)


if __name__ == "__main__":
    sys.exit(main())
