"""PPT 生成·PPT 美化：把 md 大纲一键做成可编辑的 pptx（16:9，统一字体、配色、版式，封面 / 章节 / 要点 / 表格 / 配图 / 两栏 / 大数字）；
检查已有 PPT 的字体、字号、颜色是不是乱、哪页字太多、文字有没有出框；把已有 PPT 的字体统一成一种。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import sys
from collections import Counter
from pathlib import Path

import hk_route as hk
import pm_outline as PO

SAMPLE = """# 智慧食堂改进方案
后勤处 · 2026 年 12 月

## 背景与问题

### 同学们怎么看食堂
- **满意度 3.4 分**（满分 5 分），比去年低 0.3
- 意见最多的三件事：
  - 排队时间长，午饭高峰要 15 分钟以上
  - 菜品重复，一周换不了几样
  - 价格偏贵
> 数据来自 11 月的问卷，有效答卷 236 份

### 关键数字
**15 分钟** 午饭高峰平均排队
**62%** 的同学希望延长营业时间
**3.4** 满意度（满分 5 分）

## 改进方案

### 三项措施
| 措施 | 负责部门 | 完成时间 |
|---|---|---|
| 增开两个窗口 | 后勤处 | 2027 年 1 月 |
| 每周更新菜单 | 食堂 | 2027 年 2 月 |
| 晚餐延长到 20:00 | 食堂 | 2027 年 3 月 |

### 改进前后对比
:::
**现在**
- 6 个窗口
- 菜单一月一换
- 晚餐 18:30 结束
----
**改进后**
- 8 个窗口，高峰排队目标 8 分钟以内
- 菜单每周更新
- 晚餐延长到 20:00
:::

## 总结

### 下一步
- 12 月底前定方案，报学校审批
- 寒假施工，开学启用新窗口
- 每学期做一次满意度调查，看效果
"""


def theme_of(name):
    if name not in PO.THEMES:
        raise hk.UserError(f"没有「{name}」这个配色，有：{'、'.join(PO.THEMES)}")
    return PO.THEMES[name]


def font_of(name):
    if name in PO.FONTS:
        return PO.FONTS[name]
    return (name, name if all(ord(c) < 128 for c in name) else "Arial")


def cmd_make(a):
    f = hk.need_file(a.file, ".md", ".txt", ".markdown")
    slides = PO.parse(hk.read_text(f), f.parent)
    from pm_render import R
    r = R(theme_of(a.theme), font_of(a.font), a.foot or "")
    prs = r.build(slides, a.end)
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_suffix(".pptx"))
    prs.save(out)
    kinds = Counter(s.kind for s in slides)
    print(f"做好了：{out}")
    print(f"共 {len(prs.slides)} 页：封面 {kinds['cover']}、章节页 {kinds['section']}、内容页 {kinds['content']}"
          + ("、结束页 1" if a.end else "") + f"；配色 {a.theme}，字体 {a.font}")
    warn = PO.check_density(slides)
    if warn:
        print("\n建议改一改：")
        for w in warn:
            print("  - " + w)
    if any(s.notes for s in slides):
        print(f"\n> 开头的行放进了演讲者备注（{sum(bool(s.notes) for s in slides)} 页）")
    print("\n文字、表格都能在 PowerPoint / WPS 里直接改；换配色重新 make 加 --theme。")
    return 0


# ---------- 检查已有 PPT ----------
def walk(shapes):
    for sh in shapes:
        if sh.shape_type == 6:  # 组合
            yield from walk(sh.shapes)
        else:
            yield sh


def runs_of(sh):
    if sh.has_text_frame:
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                yield r
    if getattr(sh, "has_table", False) and sh.has_table:
        for row in sh.table.rows:
            for c in row.cells:
                for p in c.text_frame.paragraphs:
                    for r in p.runs:
                        yield r


def run_fonts(r):
    from pptx.oxml.ns import qn
    rpr = r._r.find(qn("a:rPr"))
    lat = r.font.name
    ea = None
    if rpr is not None:
        e = rpr.find(qn("a:ea"))
        if e is not None:
            ea = e.get("typeface")
    return lat, ea


def has_cjk(s):
    return any("一" <= ch <= "鿿" for ch in s)


def cmd_check(a):
    from pptx import Presentation
    from pptx.util import Emu
    f = hk.need_file(a.file, ".pptx")
    if f.suffix.lower() != ".pptx":
        raise hk.UserError("只认 .pptx；.ppt 请先用 PowerPoint 或 WPS 另存为 .pptx")
    prs = Presentation(str(f))
    W, H = prs.slide_width, prs.slide_height
    fonts, sizes, colors = Counter(), Counter(), Counter()
    issues = []
    for i, s in enumerate(prs.slides, 1):
        chars = 0
        for sh in walk(s.shapes):
            txt = sh.text_frame.text if sh.has_text_frame else ""
            if sh.is_placeholder and sh.has_text_frame and not txt.strip():
                issues.append(f"第 {i} 页有空的占位框（「单击此处添加…」放映时不显示，但编辑时碍事，删掉）")
            if sh.left is not None and sh.width and (sh.left < -Emu(10000) or sh.top < -Emu(10000) or
                                                     sh.left + sh.width > W + 10000 or sh.top + sh.height > H + 10000):
                issues.append(f"第 {i} 页「{(txt or sh.name)[:12]}」超出了页面边缘")
            sz_max = 0
            for r in runs_of(sh):
                if not any(ch.isalnum() for ch in r.text):
                    continue
                lat, ea = run_fonts(r)
                fn = ea if has_cjk(r.text) and ea else lat
                fonts[fn or "（跟随主题）"] += len(r.text)
                if r.font.size:
                    pt = round(r.font.size.pt)
                    sizes[pt] += len(r.text)
                    sz_max = max(sz_max, pt)
                    if pt < 12 and len(r.text) > 4:
                        issues.append(f"第 {i} 页「{r.text[:12]}」只有 {pt} 号字，投影看不清，建议至少 14 号")
                try:
                    if r.font.color and r.font.color.type is not None and r.font.color.rgb is not None:
                        colors[str(r.font.color.rgb)] += len(r.text)
                except AttributeError:
                    pass
            if sh.has_text_frame and txt.strip():
                chars += len(txt)
                pt = sz_max or 18
                cap = (sh.width / 12700 / pt) * (sh.height / 12700 / (pt * 1.25)) if sh.width and sh.height else 0
                if cap and len(txt.replace("\n", "")) + txt.count("\n") * (sh.width / 12700 / pt) * .5 > cap * 1.15 \
                        and not sh.text_frame.auto_size:
                    issues.append(f"第 {i} 页「{txt.strip()[:12]}」字多框小，可能出框（{len(txt)} 字，{pt} 号）")
        if chars > 300:
            issues.append(f"第 {i} 页有 {chars} 个字，字太多，建议精简或拆页")
    n = len(prs.slides)
    print(f"{f.name}：{n} 页，{W / 914400 * 2.54:.1f} × {H / 914400 * 2.54:.1f} 厘米"
          f"（{'16:9' if abs(W / H - 16 / 9) < .02 else '4:3' if abs(W / H - 4 / 3) < .02 else '其他比例'}）")
    tot = sum(fonts.values()) or 1
    print("\n用到的字体（按字数）：" + "、".join(f"{k} {v * 100 / tot:.0f}%" for k, v in fonts.most_common(8)))
    real = [k for k in fonts if k != "（跟随主题）"]
    if len(real) > 3:
        issues.insert(0, f"字体有 {len(real)} 种，太杂，建议统一成 1～2 种（fix --font 微软雅黑）")
    if sizes:
        print("字号（按字数）：" + "、".join(f"{k} 号 {v * 100 / sum(sizes.values()):.0f}%" for k, v in sizes.most_common(8)))
        main = [k for k, v in sizes.items() if v >= .03 * sum(sizes.values())]
        if len(main) > 8:
            issues.insert(0, f"常用字号有 {len(main)} 种，太杂，建议标题、正文、注释各一档")
    if colors:
        print("文字颜色（按字数）：" + "、".join(f"#{k} {v * 100 / sum(colors.values()):.0f}%" for k, v in colors.most_common(8)))
        if len(colors) > 5:
            issues.insert(0, f"文字颜色有 {len(colors)} 种，建议只用正文色 + 1 个强调色")
    seen, out = set(), []
    for x in issues:
        if x not in seen:
            seen.add(x)
            out.append(x)
    if out:
        print(f"\n要改的地方（{len(out)} 处）：")
        for x in out[:60]:
            print("  - " + x)
        if len(out) > 60:
            print(f"  …还有 {len(out) - 60} 处")
        return 1
    print("\n没发现明显问题。")
    return 0


def cmd_fix(a):
    from pptx import Presentation
    from pptx.oxml.ns import qn
    f = hk.need_file(a.file, ".pptx")
    prs = Presentation(str(f))
    ea, lat = font_of(a.font)
    n = 0

    def set_run(r):
        nonlocal n
        r.font.name = lat
        rpr = r._r.get_or_add_rPr()
        for tag in ("a:ea", "a:cs"):
            e = rpr.find(qn(tag))
            if e is None:
                e = rpr.makeelement(qn(tag), {})
                rpr.append(e)
            e.set("typeface", ea)
        n += 1
    for s in prs.slides:
        for sh in walk(s.shapes):
            for r in runs_of(sh):
                set_run(r)
    for m in prs.slide_masters:
        th = None
        for rel in m.part.rels.values():
            if rel.reltype.endswith("/theme"):
                th = rel.target_part
        if th is not None:
            from lxml import etree
            root = etree.fromstring(th.blob)
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            for fnt in root.iterfind(".//a:fontScheme/*", ns):
                for tag, val in (("a:latin", lat), ("a:ea", ea)):
                    e = fnt.find(tag, ns)
                    if e is not None:
                        e.set("typeface", val)
            th._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_name(f.stem + "-统一字体.pptx"))
    prs.save(out)
    print(f"改好了：{out}")
    print(f"{n} 段文字统一成 中文「{ea}」、英文数字「{lat}」，主题字体也改了（新加的文字框也是这个字体）。原文件没动。")
    print("字号、颜色没改；check 看看还有哪里要调。")
    return 0


def cmd_themes(a):
    print("配色（--theme）：")
    for k, v in PO.THEMES.items():
        print(f"  {k}：主色 #{v['main']}，强调 #{v['accent']}" + ("，深色底" if v["bg"] != "FFFFFF" else ""))
    print("\n字体（--font）：" + "、".join(PO.FONTS) + "；也可以写别的字体名，要电脑上装了")
    print("\n大纲写法：")
    print("  # 标题            封面（下一行不带 - 的文字是副标题）")
    print("  ## 章            章节页（有 ### 时）；没有 ### 时 ## 就是一页")
    print("  ### 页           内容页")
    print("  - 要点           缩进两格是下一级；**加粗** 开头会加粗")
    print("  **98%** 说明     大数字卡片（一页放 2～4 个）")
    print("  | 表 | 格 |       表格（第一行是表头）")
    print("  ![](图.png)      配图（和要点一起时图在右边）")
    print("  :::  ----  :::   两栏，---- 分开，每栏第一行 **小标题**")
    print("  > 备注           放进演讲者备注")
    return 0


def cmd_sample(a):
    out = hk.new_path(Path(a.out or "PPT大纲示例.md").expanduser())
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"示例大纲：{out}")
    print(f"改好后：python3 pm.py make {out.name} --theme 商务蓝")
    return 0


def doctor():
    import pptx
    import PIL
    print(f"Python {sys.version.split()[0]}，python-pptx {pptx.__version__}，Pillow {PIL.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pm.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("make", help="md 大纲生成可编辑 pptx")
    c.add_argument("file")
    c.add_argument("--theme", default="商务蓝")
    c.add_argument("--font", default="微软雅黑")
    c.add_argument("--foot", help="每页左下角的文字，比如单位名")
    c.add_argument("--end", help="结束页文字，比如「谢谢」")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查已有 pptx 的字体、字号、颜色、字数、出框")
    c.add_argument("file")
    c = s.add_parser("fix", help="把已有 pptx 的字体统一（另存一份）")
    c.add_argument("file")
    c.add_argument("--font", default="微软雅黑")
    c.add_argument("--out")
    s.add_parser("themes", help="配色、字体和大纲写法")
    c = s.add_parser("sample", help="出一份示例大纲")
    c.add_argument("--out")
    return hk.run(p, {"make": cmd_make, "check": cmd_check, "fix": cmd_fix, "themes": cmd_themes,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
