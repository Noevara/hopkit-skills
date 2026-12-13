"""组织架构图、思维导图、甘特图：缩进文字、Markdown 或 Excel 进来，出高清 PNG 和能接着改的文件
（架构图 PPTX、思维导图 XMind、甘特图 Excel）；核对重名、层级、前置任务冲突、节假日、负责人撞车。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import sys
from pathlib import Path

import chart_gantt as G
import chart_tree as T
import draw_util as U
import hk_route as hk

SAMPLES = {
    "架构": ("组织架构示例.txt", """某某科技有限公司 | 总经理 张明
    董事会办公室
    技术中心 | 技术总监 李华
        研发一部 | 12 人
        研发二部 | 9 人
        测试部 | 5 人
        运维部 | 4 人
    产品中心 | 产品总监 王芳
        产品部
        设计部
    市场营销中心 | 营销总监 赵强
        市场部
        销售一部（华东）
        销售二部（华南）
        客户成功部
    职能中心 | 行政总监 陈静
        人力资源部
        财务部
        行政部
"""),
    "导图": ("思维导图示例.md", """# 新员工入职培训
## 公司介绍
- 发展历程
- 组织架构
- 企业文化 | 客户第一、长期主义
## 规章制度
- 考勤 | 弹性工作 9:00–10:00 打卡
- 请假流程
- 报销流程
    - 差旅
    - 日常费用
## 岗位技能
- 业务流程
- 常用系统
    - 办公 OA
    - 项目管理
- 导师带教
## 考核
- 试用期目标
- 转正答辩
"""),
    "甘特": ("项目计划示例.txt", """# 官网改版项目
## 需求
需求调研 2027-03-01 5工作日 @王芳 100%
需求评审 ◆ 后:需求调研
## 设计
交互设计 6工作日 @小林 后:需求评审 60%
视觉设计 5工作日 @小林 后:交互设计
## 开发
前端开发 10工作日 @李华 后:视觉设计
后端接口 12工作日 @赵强 后:需求评审
联调测试 5工作日 @李华、赵强 后:前端开发,后端接口
## 上线
上线 ◆ 后:联调测试
"""),
}


def out_path(a, stem, suffix):
    p = Path(a.out).expanduser() if a.out else Path(f"{stem}{suffix}")
    return hk.new_path(p.with_suffix(suffix) if p.suffix.lower() != suffix else p)


def show_issues(issues):
    bad = [x for x in issues if x[0] == "✘"]
    for lv, msg, tip in issues:
        print(f"{lv} {msg}" + (f"：{tip}" if tip else ""))
    return bad


def cmd_org(a):
    U.CUSTOM["font"] = a.font
    root = T.load_tree(a.file, a.title, org=True)
    n = sum(1 for _ in root.walk())
    depth = max(x.depth for x in root.walk()) + 1
    W, H, lines = T.org_layout(root, U.color(a.color), a.wide)
    stem = (Path(a.out).stem if a.out else f"{root.title}-组织架构图")
    png = out_path(a, stem, ".png")
    T.org_png(root, W, H, lines, png)
    ppt = hk.new_path(png.with_suffix(".pptx"))
    T.org_pptx(root, W, H, lines, ppt)
    print(f"做好了：{png}（{W}×{H} 像素）；能改的 PowerPoint：{ppt}（每个框都是形状，双击改字）")
    print(f"{n} 个框、{depth} 层" + ("；最下一层竖着排（横着排加 --wide）" if not a.wide else ""))
    if W > 2.6 * H and W > 4000:
        print("图比较宽：去掉 --wide 让最下一层竖着排，或者拆成总图和几个部门图")
    issues = T.org_check(root)
    if issues:
        show_issues(issues)
    return 0


def cmd_mind(a):
    U.CUSTOM["font"] = a.font
    root = T.load_tree(a.file, a.title)
    n = sum(1 for _ in root.walk())
    W, H = T.mind_layout(root, a.right)
    stem = Path(a.out).stem if a.out else f"{root.title}-思维导图"
    png = out_path(a, stem, ".png")
    T.mind_png(root, W, H, png)
    xm = hk.new_path(png.with_suffix(".xmind"))
    T.xmind(root, xm, a.right)
    md = hk.new_path(png.with_name(png.stem + "-大纲.md"))
    md.write_text(T.outline_md(root), encoding="utf-8")
    print(f"做好了：{png}（{W}×{H} 像素）；XMind 文件：{xm}（XMind 打开接着改）；大纲：{md}")
    print(f"{len(root.kids)} 个分支、{n - 1} 个节点、{max(x.depth for x in root.walk())} 层")
    if len(root.kids) > 9:
        print("提醒：一级分支超过 9 个，看着会乱，可以合并几个")
    return 0


def load_gantt(a):
    f = hk.need_file(a.file, ".txt", ".md", ".docx", ".csv", ".xlsx", ".xlsm")
    year = a.year or dt.date.today().year
    if f.suffix.lower() in (".txt", ".md", ".docx"):
        info, tasks = G.read_text(hk.read_text(f), year)
    else:
        info, tasks = G.read_book(f, year)
    if not tasks:
        raise hk.UserError("没读到任务：一行一个「任务名 开始日期 天数 @负责人」")
    start = None
    if a.start:
        start = G.pdate(a.start, year)
        if not start:
            raise hk.UserError(f"--start「{a.start}」看不懂，写成 2027-03-01")
    issues = G.schedule(tasks, a.workdays, start)
    if a.title:
        info["name"] = a.title
    return f, info, tasks, issues


def summary(tasks, info):
    lo, hi = min(t.start for t in tasks), max(t.end for t in tasks)
    ms = [t for t in tasks if t.ms]
    print(f"{info.get('name') or '项目'}：{len(tasks)} 项（里程碑 {len(ms)} 个），{lo} ～ {hi}，"
          f"共 {(hi - lo).days + 1} 天、{G.count_work(lo, hi)} 个工作日")
    ch = G.critical(tasks)
    if len(ch) > 1:
        print("决定总工期的任务链：" + " → ".join(t.name for t in ch))
    for t in ms:
        print(f"  ◆ {t.name} {t.start}（周{'一二三四五六日'[t.start.weekday()]}）")


def cmd_gantt(a):
    U.CUSTOM["font"] = a.font
    f, info, tasks, issues = load_gantt(a)
    rev = [t for t in tasks if t.end < t.start]
    if rev:
        raise hk.UserError("这几项结束日期在开始日期前面，先改过来再画：" + "、".join(f"「{t.name}」{t.start}～{t.end}" for t in rev))
    stem = Path(a.out).stem if a.out else f"{info.get('name') or f.stem}-甘特图"
    png = out_path(a, stem, ".png")
    acc = U.color(a.color)
    W, H = G.to_png(tasks, info, png, acc)
    xl = hk.new_path(png.with_suffix(".xlsx"))
    ncol, week = G.to_xlsx(tasks, info, xl, a.workdays, acc)
    print(f"做好了：{png}（{W}×{H} 像素）；Excel：{xl}（{'按周' if week else '按天'} {ncol} 列，改开始、结束、进度，条会跟着变）")
    summary(tasks, info)
    issues += G.check(tasks, a.workdays)
    bad = show_issues(issues)
    if bad:
        print(f"\n{len(bad)} 个要改，图已经按现在的日期画了")
    return 0


def cmd_check(a):
    _, info, tasks, issues = load_gantt(a)
    summary(tasks, info)
    issues += G.check(tasks, a.workdays)
    if not issues:
        print("没发现问题：前置任务、日期、负责人都对得上。")
        return 0
    bad = show_issues(issues)
    print(f"\n{len(bad)} 个要改，{len(issues) - len(bad)} 个提醒。")
    return 1 if bad else 0


def cmd_days(a):
    year = dt.date.today().year
    s = G.pdate(a.start, year)
    if not s:
        raise hk.UserError(f"「{a.start}」看不懂，写成 2027-03-01")
    if a.end:
        e = G.pdate(a.end, year)
        if not e:
            raise hk.UserError(f"「{a.end}」看不懂")
        print(f"{s} ～ {e}：{(e - s).days + 1} 天，其中工作日 {G.count_work(s, e)} 天（扣掉周末和法定节假日，加上调休上班）")
    else:
        e = G.add_work(s, a.n) if a.workdays else s + dt.timedelta(a.n - 1)
        print(f"从 {s} 起{' ' + str(a.n) + ' 个工作日' if a.workdays else ' ' + str(a.n) + ' 天'}，最后一天是 {e}"
              f"（周{'一二三四五六日'[e.weekday()]}）")
    offs = [(d, G.holiday_info(d)) for d in G.daterange(s, e)]
    hs = [f"{d:%m-%d}{h[0]}{'调休上班' if h[1] else '放假'}" for d, h in offs if h]
    if hs:
        print("中间的节假日：" + "、".join(hs))
    try:
        from lunar_python.util import HolidayUtil
        miss = [y for y in range(s.year, e.year + 1) if not HolidayUtil.getHolidays(y)]
    except Exception:
        miss = []
    if miss:
        print(f"{'、'.join(map(str, miss))} 年的放假安排还没公布，只扣了周末")
    return 0


def cmd_sample(a):
    if a.kind not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    name, txt = SAMPLES[a.kind]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(name))
    if a.xlsx:
        from openpyxl import Workbook
        from openpyxl.styles import Font
        wb = Workbook()
        ws = wb.active
        if a.kind == "架构":
            ws.append(["部门", "上级", "负责人", "人数"])
            ws.append(["某某科技有限公司", "", "总经理 张明", ""])
            for dep, par, who, n in (("技术中心", "某某科技有限公司", "李华", ""), ("研发部", "技术中心", "", 12), ("测试部", "技术中心", "", 5),
                                     ("营销中心", "某某科技有限公司", "赵强", ""), ("市场部", "营销中心", "", 6),
                                     ("销售部", "营销中心", "", 15), ("财务部", "某某科技有限公司", "陈静", 4)):
                ws.append([dep, par, who, n])
        elif a.kind == "甘特":
            ws.append(["阶段", "任务", "负责人", "开始", "结束", "天数", "进度", "前置任务", "里程碑"])
            info, tasks = G.read_text(txt, 2027)
            for t in tasks:
                ws.append([t.phase, t.name, t.owner, t.start, t.end, f"{t.days}工作日" if t.days else "",
                           f"{t.pct}%" if t.pct is not None else "", "、".join(t.pred), "是" if t.ms else ""])
            for r in ws.iter_rows(min_row=2, min_col=4, max_col=5):
                for c in r:
                    c.number_format = "yyyy-mm-dd"
        else:
            raise hk.UserError("思维导图用文字写，没有 Excel 模板")
        for c in ws[1]:
            c.font = Font(bold=True)
        for col in "ABCDEFGHI":
            ws.column_dimensions[col].width = 14
        out = hk.new_path(out.with_suffix(".xlsx"))
        wb.save(out)
        print(f"Excel 模板：{out}")
        return 0
    out.write_text(txt, encoding="utf-8")
    print(f"示例：{out}")
    tips = {"架构": "一行一个部门，往里缩 4 个空格（或一个 Tab）就是下级；「|」后面是负责人、人数，写在框里第二行。",
            "导图": "# 中心主题，## 一级分支，下面用 - 列表、缩进表示更细的；也可以全用缩进。",
            "甘特": "# 项目名，## 阶段；一行一个任务：名称 开始日期 天数（5天 / 5工作日 / 2周）@负责人 进度% 后:前置任务；◆ 是里程碑。"}
    print("格式：" + tips[a.kind])
    return 0


def doctor():
    import PIL
    import openpyxl
    import pptx
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}，openpyxl {openpyxl.__version__}，python-pptx {pptx.__version__}")
    for kind in ("sans", "bold"):
        try:
            print(f"{kind} 字体：{U.font_path(kind)[0]}")
        except hk.UserError as e:
            print(f"{kind} 字体：{e}")
    try:
        from lunar_python.util import HolidayUtil
        ys = [y for y in range(2024, 2031) if HolidayUtil.getHolidays(y)]
        print(f"节假日数据：{ys[0]}～{ys[-1]} 年")
    except Exception as e:
        print(f"节假日数据：读不到（{e}），只按周末算")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="chart.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("--color", default="蓝", help="、".join(U.COLORS))
        c.add_argument("--font", help="字体文件路径")
        c.add_argument("--out", help="文件名（PNG；能改的文件同名放在旁边）")
        c.add_argument("--title", help="标题（最上面一个 / 中心主题 / 项目名）")
    c = s.add_parser("org", help="组织架构图：PNG + 能改的 PPTX")
    c.add_argument("file", help="缩进文字（.txt / .md / .docx）或表格（部门、上级两列）")
    c.add_argument("--wide", action="store_true", help="最下一层也横着排")
    common(c)
    c = s.add_parser("mind", help="思维导图：PNG + XMind + 大纲")
    c.add_argument("file")
    c.add_argument("--right", action="store_true", help="全部往右展开（默认左右两边）")
    common(c)
    for name, hp in (("gantt", "甘特图：PNG + Excel"), ("check", "只核对进度计划")):
        c = s.add_parser(name, help=hp)
        c.add_argument("file", help="任务文字或表格")
        c.add_argument("--start", help="项目开始日期（第一个任务没写日期时用）")
        c.add_argument("--workdays", action="store_true", help="天数都按工作日算（跳过周末和法定节假日）")
        c.add_argument("--year", type=int, help="日期只写月日时是哪一年，默认今年")
        if name == "gantt":
            common(c)
        else:
            c.add_argument("--title")
    c = s.add_parser("days", help="算工作日：两个日期之间几个工作日，或从某天起 N 个工作日到哪天")
    c.add_argument("start")
    c.add_argument("end", nargs="?")
    c.add_argument("-n", type=int, default=10, help="天数（没写 end 时）")
    c.add_argument("--workdays", action="store_true")
    c = s.add_parser("sample", help="示例：架构、导图、甘特")
    c.add_argument("kind", nargs="?", default="架构")
    c.add_argument("--xlsx", action="store_true")
    c.add_argument("--out")
    return hk.run(p, {"org": cmd_org, "mind": cmd_mind, "gantt": cmd_gantt, "check": cmd_check, "days": cmd_days,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
