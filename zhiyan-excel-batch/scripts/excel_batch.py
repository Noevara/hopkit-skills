"""Excel 批处理：体检 → 确认 → 按处理方案批量合并、清洗、去重、匹配、汇总、拆分，处理完自动核对。

  doctor                                检查运行环境
  inspect <文件或文件夹...> [--out 目录]   体检：生成《数据体检报告》和处理方案草稿，原文件只读
  run <处理方案.json> [--out 目录]         按处理方案处理，生成 结果.xlsx、处理记录.md 和本次用的处理方案，并自动核对

退出码：0 正常；2 输入或方案有误（看错误提示）；3 核对未通过，结果不能用。
"""
from __future__ import annotations

import argparse
import json
import sys
import traceback
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_privacy as zp  # noqa: E402

from cells import UserError  # noqa: E402


def unique_dir(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while True:
        p = path.with_name(f"{path.name}_{i}")
        if not p.exists():
            return p
        i += 1


def _no_write(p: Path):
    return UserError(f"没法在「{p}」里新建文件（没有写入权限，或者文件被占用）。请告诉 Codex 把结果放到别的文件夹，比如桌面。")


def _mkdir(p: Path):
    try:
        p.mkdir(parents=True, exist_ok=False)
    except PermissionError:
        raise _no_write(p.parent)
    except OSError as e:
        raise UserError(f"新建文件夹「{p}」失败（{e.strerror}）。请告诉 Codex 换一个文件夹。")


# ---------------------------------------------------------------- doctor

def cmd_doctor(a):
    import platform

    from zy_tmp import work_tmp
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：可用")
    except ImportError:
        print("openpyxl：没有安装。请用技能自带的命令运行，会自动安装。")
        return 2
    with work_tmp() as d:
        p = d / "t.xlsx"
        wb = openpyxl.Workbook()
        wb.active["A1"] = "0012"
        wb.save(p)
        ok = openpyxl.load_workbook(p).active["A1"].value == "0012"
    print("读写 Excel 文件：" + ("正常" if ok else "异常"))
    print("能处理的文件：.xlsx、.xlsm、.csv（UTF-8 或 GBK 编码）。旧版 .xls 和 WPS 的 .et 需要先另存为 .xlsx。")
    print("不需要安装 Excel、WPS 或 LibreOffice；看结果用 Excel 或 WPS 打开即可。")
    return 0 if ok else 2


# ---------------------------------------------------------------- inspect

def cmd_inspect(a):
    from inspector import draft_plan, inspect_files, write_report
    zp.require(a, [p for p in a.paths if Path(p).expanduser().exists()])
    I = inspect_files(a.paths)
    first = Path(a.paths[0]).expanduser().resolve()
    stem = first.name if first.is_dir() else first.stem
    if len(a.paths) > 1:
        stem += f"等{len(a.paths)}个"
    parent = Path(a.out).expanduser().resolve() if a.out else first.parent
    od = unique_dir(parent / f"Excel体检_{stem}")
    _mkdir(od)
    plan = draft_plan(I, od)
    try:
        (od / "处理方案.json").write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
        rep = write_report(I, plan, od / "数据体检报告.md")
    except PermissionError:
        raise _no_write(od)
    from collections import Counter
    kinds = Counter(x.kind for x in I.issues)
    n_rows = sum(len(t.rows) for t in I.tables)
    print(f"体检报告：{rep}")
    print(f"处理方案草稿：{od / '处理方案.json'}")
    print(f"读了 {len({t.file for t in I.tables})} 个文件、{len(I.tables)} 个工作表，共 {n_rows} 行数据。")
    if I.issues:
        print(f"发现 {len(kinds)} 类、{len(I.issues)} 处问题：" + "，".join(f"{k} {v} 处" for k, v in kinds.items()) + "。")
    else:
        print("没发现需要处理的问题。")
    print("原文件没有改动。处理之前，请先和用户确认报告第五节「需要你确认的事」。")
    return 0


# ---------------------------------------------------------------- run

def load_plan(p: Path):
    if not p.exists():
        raise UserError(f"找不到处理方案「{p}」。请先体检，体检会生成处理方案。")
    try:
        plan = json.loads(p.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise UserError(f"处理方案「{p.name}」第 {e.lineno} 行格式有误（常见原因：少了逗号或引号、多了逗号，或者用了中文引号）。"
                        "请改正后再处理，或者重新体检生成一份。")
    except UnicodeDecodeError:
        raise UserError(f"处理方案「{p.name}」不是 UTF-8 编码的文字文件，请重新体检生成一份。")
    if not isinstance(plan, dict):
        raise UserError(f"处理方案「{p.name}」内容不对，请重新体检生成一份。")
    return plan


def cmd_run(a):
    from steps import Ctx, load_inputs, run_steps, validate
    from verify import verify
    from writer import copy_originals, save_plan_copy, write_record, write_result
    from xlio import check_file, md5
    pp = Path(a.plan).expanduser().resolve()
    plan = load_plan(pp)
    validate(plan)
    files = []
    for d in plan["输入"]:
        f = (pp.parent / d["文件"]).resolve()
        check_file(f)
        if f not in files:
            files.append(f)
    before = {f: md5(f) for f in files}
    ctx = Ctx(plan, pp.parent)
    load_inputs(ctx)
    run_steps(ctx)
    out = plan.get("输出") or {}
    if a.out:
        parent = Path(a.out).expanduser().resolve()
    elif out.get("文件夹"):
        parent = (pp.parent / out["文件夹"]).resolve()
    else:
        parent = files[0].parent
    stem = files[0].stem + (f"等{len(files)}个文件" if len(files) > 1 else "")
    od = unique_dir(parent / f"Excel批处理_{stem}")
    _mkdir(od)
    try:
        W = write_result(ctx, od)
        plan_copy = save_plan_copy(ctx, od)
        if out.get("复制原文件"):
            copy_originals(ctx, od)
    except PermissionError:
        raise _no_write(od)
    try:
        checks = verify(ctx, W, before)
    except Exception as e:  # noqa: BLE001  核对本身出错：结果一律当作没核对过，不能用
        checks = [{"name": "核对过程", "ok": False, "summary": "核对时出了意外，没能核对完",
                   "problems": [f"核对程序出错（{type(e).__name__}：{e}），结果没有经过核对，不能用。请把处理记录交给 Codex 排查。"]}]
    ok = all(c["ok"] for c in checks)
    result_name = W["path"].name
    if not ok:
        bad_path = W["path"].with_name("结果_核对未通过_不能用.xlsx")
        W["path"].rename(bad_path)
        W["path"] = bad_path
        result_name = bad_path.name
    rec = write_record(od / "处理记录.md", ctx, W, checks, ok, result_name, plan_copy)
    print(f"结果：{W['path']}")
    if W["files"]:
        print(f"拆分出的文件：{W['files'][0]['path'].parent}（{len(W['files'])} 个）")
    print(f"处理记录：{rec}")
    print(f"本次用的处理方案：{plan_copy}")
    T = ctx.tables[ctx.main]

    def final(n):
        while n in ctx.consumed:
            n = ctx.consumed[n]
        return n
    n_main = sum(len(v) for k, v in ctx.orig_rids.items() if final(k) == ctx.main)
    others = [f"「{k}」{len(v)} 行" for k, v in ctx.orig_rids.items() if final(k) != ctx.main]
    msg = (f"主表读入 {n_main} 行" + (f"（另外读了{'、'.join(others)}，用来匹配）" if others else "")
           + f"，结果 {len(T.rows)} 行，" + (f"删掉 {len(ctx.removed)} 行" if ctx.removed else "没有删行"))
    print(msg + ("（删掉的行都在结果文件里单独列出）。原文件没有改动。" if ok and ctx.removed else "。原文件没有改动。" if ok else "。"))
    if ok:
        print(f"核对：{len(checks)} 项全部通过，结果可以使用。")
        return 0
    print("核对未通过，结果不能用：", file=sys.stderr)
    for c in checks:
        if not c["ok"]:
            print(f"  ✗ {c['name']}：{c['problems'][0] if c['problems'] else c['summary']}", file=sys.stderr)
    print("结果文件已改名为「结果_核对未通过_不能用.xlsx」，请不要使用。详情见处理记录。", file=sys.stderr)
    return 3


def main(argv=None):
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="excel_batch.py", description="Excel 批处理：体检、合并、清洗、去重、匹配、汇总、拆分，处理完自动核对")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境")
    p = sub.add_parser("inspect", help="体检：生成数据体检报告和处理方案草稿")
    p.add_argument("paths", nargs="+", help="表格文件（.xlsx / .xlsm / .csv）或文件夹")
    p.add_argument("--out", help="体检结果放在哪个文件夹下；默认是第一个文件旁边")
    zp.add_args(p)
    p = sub.add_parser("run", help="按处理方案处理并自动核对")
    p.add_argument("plan", help="处理方案.json")
    p.add_argument("--out", help="结果放在哪个文件夹下；默认是第一个输入文件旁边")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "inspect": cmd_inspect, "run": cmd_run}[a.cmd](a) or 0
    except UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 2
    except Exception as e:  # noqa: BLE001
        print(f"错误：处理时出了意外（{type(e).__name__}：{e}）。原文件没有改动。请把这段提示交给 Codex 排查。", file=sys.stderr)
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    sys.exit(main())
