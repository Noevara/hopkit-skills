#!/usr/bin/env python3
"""Hopkit 科研示意图 —— 命令行入口。

用法：
  schematic.py presets                          列出期刊规格、配色和模板
  schematic.py check 作图方案.json              只校验，不出图
  schematic.py draw 作图方案.json [--out 目录] [--name 文件名]
  schematic.py template 模板名 [--out 作图方案.json]
  schematic.py render 绘图脚本.py                运行改过的绘图脚本

坐标系：毫米，原点在左上角，y 向下。
"""

import argparse
import json
import os
import re
import shutil
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import schematic_lib as lib
from zy_tmp import make_tmp


# ---------------------------------------------------------------- 模板

TEMPLATES = {
    "流程": {
        "title": "实验流程",
        "preset": "中文期刊",
        "height_mm": 48,
        "palette": "cool",
        "elements": [
            {"id": "s1", "type": "box", "xywh": [15, 6, 54, 9], "text": "样品制备", "role": "材料"},
            {"id": "s2", "type": "box", "xywh": [15, 18, 54, 9], "text": "表征测试", "role": "表征"},
            {"id": "s3", "type": "box", "xywh": [15, 30, 54, 9], "text": "数据分析", "role": "过程"},
            {"type": "arrow", "from": "s1", "to": "s2", "from_side": "bottom", "to_side": "top"},
            {"type": "arrow", "from": "s2", "to": "s3", "from_side": "bottom", "to_side": "top"},
        ],
    },
    "对比": {
        "title": "两组对比",
        "preset": "中文期刊",
        "height_mm": 50,
        "palette": "cool",
        "elements": [
            {"id": "g1", "type": "group", "bbox": [2, 14, 38, 32], "text": "实验组（150 ℃）", "edge": "#2A6FA8"},
            {"id": "a1", "type": "box", "xywh": [6, 21, 30, 9], "text": "前驱体", "role": "材料"},
            {"id": "a2", "type": "box", "xywh": [6, 34, 30, 9], "text": "薄膜", "role": "过程"},
            {"type": "arrow", "from": "a1", "to": "a2", "from_side": "bottom", "to_side": "top", "gap": 0.5},
            {"id": "g2", "type": "group", "bbox": [44, 14, 38, 32], "text": "对照组（250 ℃）", "edge": "#C0392B"},
            {"id": "b1", "type": "box", "xywh": [48, 21, 30, 9], "text": "前驱体", "role": "材料"},
            {"id": "b2", "type": "box", "xywh": [48, 34, 30, 9], "text": "薄膜", "role": "结果"},
            {"type": "arrow", "from": "b1", "to": "b2", "from_side": "bottom", "to_side": "top", "gap": 0.5},
        ],
    },
    "机理": {
        "title": "机理示意",
        "preset": "中文期刊",
        "height_mm": 56,
        "palette": "cool",
        "elements": [
            {"id": "c1", "type": "circle", "center": [15, 20], "r": 9, "text": "反应物", "role": "材料"},
            {"id": "c2", "type": "circle", "center": [42, 20], "r": 9, "text": "中间体", "role": "机理"},
            {"id": "c3", "type": "circle", "center": [69, 20], "r": 9, "text": "产物", "role": "结果"},
            {"type": "arrow", "from": "c1", "to": "c2", "curve": -0.25, "from_side": "topright", "to_side": "topleft"},
            {"type": "arrow", "from": "c2", "to": "c3", "curve": -0.25, "from_side": "topright", "to_side": "topleft"},
            {"type": "text", "xy": [28.5, 5], "text": "k1", "font_size": 7, "italic": True},
            {"type": "text", "xy": [55.5, 5], "text": "k2", "font_size": 7, "italic": True},
            {"type": "box", "xywh": [4, 38, 76, 12], "text": "决速步：中间体浓度决定整体反应速率", "role": "机理", "font_size": 7},
        ],
    },
    "装置": {
        "title": "实验装置",
        "preset": "中文期刊",
        "height_mm": 66,
        "palette": "cool",
        "elements": [
            {"id": "stage", "type": "box", "xywh": [5, 8, 62, 8], "text": "样品台", "role": "中性", "round": 0},
            {"id": "sample", "type": "box", "xywh": [25, 18, 22, 7], "text": "样品", "role": "材料", "font_size": 7},
            {"id": "lens", "type": "circle", "center": [36, 38], "r": 7, "text": "物镜", "role": "过程", "font_size": 7},
            {"id": "det", "type": "box", "xywh": [16, 52, 40, 8], "text": "探测器", "role": "表征", "font_size": 7},
            {"type": "arrow", "from": "sample", "to": "lens", "from_side": "bottom", "to_side": "top"},
            {"type": "arrow", "from": "lens", "to": "det", "from_side": "bottom", "to_side": "top"},
            {"type": "text", "xy": [78, 21.5], "text": "激光\n532 nm", "font_size": 6.5, "align": "right", "valign": "center"},
            {"type": "arrow", "points": [[70, 21.5], [48, 21.5]], "dashed": True, "color": "#C0392B", "arrow_style": "->"},
        ],
    },
    "论文插图": {
        "title": "论文插图占位",
        "preset": "nature",
        "layout": "double",
        "width_mm": 183,
        "height_mm": 70,
        "palette": "okabe-ito",
        "elements": [
            {"id": "pa", "type": "box", "xywh": [4, 4, 85, 56], "text": "（示意图）", "fill": "#F5F5F5", "edge": "#BFBFBF", "dashed": True, "font_size": 6.5},
            {"id": "pb", "type": "box", "xywh": [94, 4, 85, 56], "text": "（示意图）", "fill": "#F5F5F5", "edge": "#BFBFBF", "dashed": True, "font_size": 6.5},
            {"type": "text", "xy": [1, 8], "text": "a", "bold": True, "font_size": 7, "align": "left"},
            {"type": "text", "xy": [91, 8], "text": "b", "bold": True, "font_size": 7, "align": "left"},
        ],
    },
}


# ---------------------------------------------------------------- 子命令


def out_dir_for(spec_path, given):
    """图放哪。给了就用给的目录，没给就在方案旁边新建一个同名子目录。

    在输出目录里重画时方案叫「作图方案.json」，直接用当前目录，
    不然每重画一次就多套一层。
    """
    if given:
        os.makedirs(given, exist_ok=True)
        return given
    d = os.path.dirname(os.path.abspath(spec_path))
    name = os.path.splitext(os.path.basename(spec_path))[0]
    if name == "作图方案":
        return d
    target = os.path.join(d, f"示意图_{name}")
    os.makedirs(target, exist_ok=True)
    return target


def cmd_presets(args):
    from presets import PRESETS, PALETTES, ROLE_COLORS
    print("期刊规格（preset）")
    print(f"{'名称':<16}{'栏宽 mm':<12}{'默认/最小字号':<14}{'默认输出'}")
    print("-" * 68)
    for k, v in PRESETS.items():
        w = "/".join(str(x) for x in v["widths"].values())
        print(f"{k:<16}{w:<12}{v['size']:g} / {v['min_size']:g}      {'、'.join(v['formats'])}")
    print()
    print("配色（palette）")
    for k, v in PALETTES.items():
        print(f"  {k:<12}{' '.join(v)}")
    print()
    print("语义角色（元素里写 role 就能自动配色，不用记色号）")
    for k, v in ROLE_COLORS.items():
        print(f"  {k:<8}{v}")
    print()
    print("模板（template）")
    for k in TEMPLATES:
        print(f"  {k}")
    print()
    print("支持的图形元素：box 方框 / ellipse 椭圆 / circle 圆 / polygon 多边形 /")
    print("  line 连线 / arrow 箭头 / text 文字 / brace 花括号 / image 图片 / group 分组底框")


def cmd_check(args):
    spec = lib.load_spec(args.spec)
    _apply_defaults(spec)
    tmp = str(make_tmp("zhiyan_schematic_"))  # 不能写死 /tmp：Windows 上没有这个目录
    try:
        written, checks, stem, size, font = lib.render_spec(spec, tmp, base_dir=os.path.dirname(os.path.abspath(args.spec)), stem="_check_tmp")
    except lib.SpecError as e:
        print(f"错误：{e}")
        return 1
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    _report(checks, size, font)
    return 1 if checks["problems"] else 0


def cmd_draw(args):
    spec = lib.load_spec(args.spec)
    _apply_defaults(spec)
    out = out_dir_for(args.spec, args.out)
    base = os.path.dirname(os.path.abspath(args.spec))
    try:
        written, checks, stem, size, font = lib.render_spec(spec, out, base_dir=base, stem=args.name)
    except lib.SpecError as e:
        print(f"错误：{e}")
        return 1

    _report(checks, size, font)
    print()
    print(f"输出目录：{out}")
    for f in written:
        print(f"  {os.path.basename(f)}")
    script = _write_script(spec, out, stem)
    print(f"  {os.path.basename(script)}   ← 改里面的参数可以重画")
    _copy_spec(spec, out)
    _append_history(out, stem, checks)
    _write_record(out, spec, checks, stem, size, font)
    print()
    if checks["problems"]:
        print(f"有 {len(checks['problems'])} 个问题必须改，见上面的「问题」。")
        return 2
    print("已出图，检查通过。请看预览图确认排版。")
    return 0


def cmd_template(args):
    if args.name not in TEMPLATES:
        print(f"没有叫「{args.name}」的模板。可选：{'、'.join(TEMPLATES)}")
        return 2
    spec = json.loads(json.dumps(TEMPLATES[args.name], ensure_ascii=False))
    out = args.out or f"{args.name}示意图.json"
    if os.path.exists(out) and not args.force:
        print(f"错误：{out} 已存在。加 --force 覆盖。")
        return 1
    with open(out, "w", encoding="utf-8") as f:
        json.dump(spec, f, ensure_ascii=False, indent=2)
    print(f"已生成 {out}")
    print(f"改好里面的文字和尺寸后运行：schematic.py draw {out}")
    return 0


def cmd_render(args):
    """运行用户改过的绘图脚本。"""
    path = args.script
    if not os.path.exists(path):
        print(f"错误：找不到脚本 {path}")
        return 1
    spec_path = _spec_beside(path)
    if not spec_path:
        print("错误：脚本旁边没有找到 作图方案.json，无法确认输出目录。")
        return 1
    spec = lib.load_spec(spec_path)
    _apply_defaults(spec)
    out = out_dir_for(spec_path, None)
    import runpy
    ns = runpy.run_path(path, run_name="__schematic_script__")
    build = ns.get("build")
    if not callable(build):
        print("错误：脚本里没有 build() 函数。请用模板生成的脚本。")
        return 1
    spec["elements"] = build()
    stem = ns.get("NAME") or spec.get("title")
    written, checks, stem, size, font = lib.render_spec(
        spec, out, base_dir=os.path.dirname(os.path.abspath(path)), stem=stem,
        overwrite=True)
    _report(checks, size, font)
    _append_history(out, stem, checks)
    print()
    print(f"已重新生成：{os.path.join(out, stem + '.png')}")
    return 2 if checks["problems"] else 0


def _spec_beside(script):
    d = os.path.dirname(os.path.abspath(script))
    p = os.path.join(d, "作图方案.json")
    return p if os.path.exists(p) else None


def _copy_spec(spec, out):
    """把作图方案抄一份到输出目录。

    render 靠脚本旁边的这份方案确认输出位置，也顺手留个底：
    图改了、方案还在，下次能照着重画。
    """
    saved = {k: v for k, v in spec.items() if not k.startswith("_")}
    p = os.path.join(out, "作图方案.json")
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(saved, f, ensure_ascii=False, indent=2)
    except OSError:
        pass
    return p


def _apply_defaults(spec):
    """给没写全的字段补默认值，让 check 说出的话更贴近真问题。"""
    spec.setdefault("elements", [])
    spec.setdefault("preset", "中文期刊")
    spec.setdefault("_checks", {"problems": [], "warnings": [], "elements": [], "arrows": []})
    lib.preprocess(spec)


def _report(checks, size, font):
    W, H = size
    print(f"画布 {W:g}×{H:g} mm　字体 {font}")
    if checks["problems"]:
        print(f"\n问题（{len(checks['problems'])} 个，必须改）：")
        for m in checks["problems"]:
            print(f"  ✗ {m}")
    if checks["warnings"]:
        print(f"\n提醒（{len(checks['warnings'])} 条，确认一下）：")
        for m in checks["warnings"]:
            print(f"  ! {m}")
    if not checks["problems"] and not checks["warnings"]:
        print("检查通过：尺寸、字号、字体、排版都没有发现问题。")


def _py_literal(value, indent=0):
    """把方案写成 Python 字面量。

    不能直接塞 json.dumps 的结果：JSON 的 null / true / false 放在 .py 里，
    脚本一 import 就报 NameError——两个写法长得像，Python 不认。
    也不能用正则替换，文字里正好有「null」这个词就会被改坏。
    """
    pad = "    " * indent
    inner = "    " * (indent + 1)
    if isinstance(value, dict):
        if not value:
            return "{}"
        items = [f"{inner}{json.dumps(str(k), ensure_ascii=False)}: {_py_literal(v, indent + 1)}"
                 for k, v in value.items()]
        return "{\n" + ",\n".join(items) + f"\n{pad}}}"
    if isinstance(value, (list, tuple)):
        if not value:
            return "[]"
        items = [f"{inner}{_py_literal(v, indent + 1)}" for v in value]
        return "[\n" + ",\n".join(items) + f"\n{pad}]"
    if value is None:
        return "None"
    if value is True or value is False:
        return "True" if value else "False"
    return json.dumps(value, ensure_ascii=False)


def _write_script(spec, out, stem):
    """生成可改参数的绘图脚本：改开头的设置再运行就能重画。"""
    header = _py_literal(spec)
    body = f'''#!/usr/bin/env python3
"""{stem} —— 可以改的绘图脚本。

改下面 SETTINGS 里的数字，保存后运行：
  node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt \\
       <技能目录>/scripts/schematic.py render 本文件路径
图会在原位置重新生成，并重新做出图检查。
"""

SETTINGS = {_py_literal({
        "preset": spec.get("preset", "中文期刊"),
        "width_mm": spec.get("width_mm"),
        "height_mm": spec.get("height_mm"),
        "palette": spec.get("palette", "okabe-ito"),
        "font": spec.get("font"),
        "font_size": spec.get("font_size"),
        "line_width": spec.get("line_width"),
        "background": spec.get("background", "white"),
        "dpi": spec.get("dpi"),
        "formats": spec.get("formats") or [],
    })}

NAME = {json.dumps(stem, ensure_ascii=False)}

# 原始作图方案（改上面的 SETTINGS 优先，这里只是留个底）
SPEC = {header}


def build():
    """返回元素列表。每个元素就是作图方案里的一项，字段写法见 references/spec_format.md。"""
    return SPEC["elements"]
'''
    path = os.path.join(out, f"{stem}_绘图脚本.py")
    with open(path, "w", encoding="utf-8") as f:
        f.write(body)
    return path


def _append_history(out, stem, checks):
    p = os.path.join(out, "运行历史.md")
    line = (f"| {datetime.now():%Y-%m-%d %H:%M} | {stem} | "
            f"{len(checks['problems'])} 问题 / {len(checks['warnings'])} 提醒 |\n")
    if not os.path.exists(p):
        with open(p, "w", encoding="utf-8") as f:
            f.write("# 运行历史\n\n| 时间 | 图名 | 检查结果 |\n|---|---|---|\n")
    with open(p, "a", encoding="utf-8") as f:
        f.write(line)


def _write_record(out, spec, checks, stem, size, font):
    p = os.path.join(out, f"作图记录_{datetime.now():%Y-%m-%d}.md")
    lines = [f"# 作图记录 {datetime.now():%Y-%m-%d %H:%M}", "",
             f"- 图名：{stem}", f"- 期刊规格：{spec.get('preset')}",
             f"- 画布：{size[0]:g} × {size[1]:g} mm",
             f"- 字体：{font}（图上用的中文字体）",
             f"- 配色：{spec.get('palette', 'okabe-ito')}", "",
             "## 元素清单", ""]
    for kind, eid, b in checks["elements"]:
        lines.append(f"- {eid or '（未命名）'}：{kind}，位置 x={b[0]:.1f} y={b[1]:.1f} 宽={b[2]:.1f} 高={b[3]:.1f}")
    if checks["problems"]:
        lines += ["", "## 未解决的问题", ""] + [f"- {m}" for m in checks["problems"]]
    if checks["warnings"]:
        lines += ["", "## 提醒", ""] + [f"- {m}" for m in checks["warnings"]]
    lines += ["", "## 请自行核对", "",
              "- 图上的文字、数字、符号是否与你的实验一致；",
              "- 示意图表达的是机理或流程，属于作者的学术判断，请逐处确认后再投稿。", ""]
    with open(p, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


# ---------------------------------------------------------------- 入口


def main():
    ap = argparse.ArgumentParser(prog="schematic.py", description="Hopkit 科研示意图")
    sub = ap.add_subparsers(dest="cmd")

    sub.add_parser("presets", help="列出期刊规格、配色和模板")

    c = sub.add_parser("check", help="只校验作图方案，不出图")
    c.add_argument("spec")

    d = sub.add_parser("draw", help="按作图方案出图")
    d.add_argument("spec")
    d.add_argument("--out", help="输出目录（默认在作图方案旁边新建）")
    d.add_argument("--name", help="输出文件名（不含扩展名）")

    t = sub.add_parser("template", help="生成一份模板作图方案")
    t.add_argument("name")
    t.add_argument("--out")
    t.add_argument("--force", action="store_true")

    r = sub.add_parser("render", help="运行改过的绘图脚本")
    r.add_argument("script")

    args = ap.parse_args()
    if not args.cmd:
        ap.print_help()
        return 0
    return {"presets": cmd_presets, "check": cmd_check, "draw": cmd_draw,
            "template": cmd_template, "render": cmd_render}[args.cmd](args) or 0


if __name__ == "__main__":
    sys.exit(main())
