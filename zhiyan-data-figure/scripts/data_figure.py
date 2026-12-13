"""出版级数据图：inspect 看数据 → 改作图方案 → plot 出图（每张图附一个可以自己改的绘图脚本）。"""
import argparse
import datetime as dt
import json
import logging
import platform
import re
import runpy
import sys
import traceback
import warnings
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_privacy as zp  # noqa: E402

from codegen import UserError, load_spec, render, resolve  # noqa: E402
from presets import PALETTE_NOTES, PRESETS  # noqa: E402


def _cmd(*parts):
    sk = str(HERE.parent)
    tail = " ".join(f'"{p}"' for p in parts)
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/data_figure.py" {tail}'


def _free_name(folder, name, formats):
    k = 1
    while True:
        nm = name if k == 1 else f"{name}_{k}"
        taken = [folder / f"{nm}.{f}" for f in formats] + [folder / f"{nm}_绘图脚本.py", folder / f"{nm}_预览.png"]
        if not any(p.exists() for p in taken):
            return nm
        k += 1


def _unique(path):
    if not path.exists():
        return path
    k = 2
    while (p := path.with_name(f"{path.stem}_{k}{path.suffix}")).exists():
        k += 1
    return p


class _LogCatcher(logging.Handler):
    def __init__(self):
        super().__init__(logging.WARNING)
        self.items = []

    def emit(self, record):
        self.items.append(warnings.WarningMessage(record.getMessage(), UserWarning, record.pathname, record.lineno))


def execute(script, R, F, name, folder, mode="run"):
    """运行绘图脚本的 build()，做出图检查，再保存。"""
    import checks
    mlog = logging.getLogger("matplotlib")
    catcher = _LogCatcher()
    mlog.addHandler(catcher)
    old_prop = mlog.propagate
    mlog.propagate = False
    try:
        return _execute(script, R, F, name, folder, checks, catcher, mode)
    finally:
        mlog.removeHandler(catcher)
        mlog.propagate = old_prop


def _execute(script, R, F, name, folder, checks, catcher, mode):
    with warnings.catch_warnings(record=True) as W:
        warnings.simplefilter("always")
        try:
            ns = runpy.run_path(str(script), run_name="zhiyan_figure")
            fig, axd = ns["build"]()
        except UserError:
            raise
        except Exception as e:
            tb = traceback.extract_tb(e.__traceback__)
            mine = [t for t in tb if Path(t.filename) == Path(script)]
            at = next((f"第 {t.lineno} 行" for t in reversed(mine) if t.name == "build"),
                      f"第 {mine[-1].lineno} 行" if mine else "")
            msg = str(e) if isinstance(e, ValueError) and re.search(r"[一-鿿]", str(e)) else f"{type(e).__name__}: {e}"
            if mode == "plot":
                raise UserError(f"图「{F['name']}」出图时出错：{msg}\n多半是作图方案里对应的写法不对；看不懂请把这条信息发给 Codex")
            raise UserError(f"「{script.name}」{at}运行出错：{msg}\n"
                            "如果改过脚本，检查刚改的地方；没改过请把这条信息发给 Codex")
        rec = ns["RECORD"]
        if "fix_mixed" in ns:
            ns["fix_mixed"](fig)
        fig.canvas.draw()
        res = checks.run(fig, axd, rec, R, F, list(W) + catcher.items)
        outs = ns["save"](fig, folder, name, R["formats"], R["dpi"])
    px = None
    tif = folder / f"{name}.tiff"
    if tif.exists():
        from PIL import Image
        with Image.open(tif) as im:
            px = im.size
            got = round(im.info.get("dpi", (0, 0))[0])
            if abs(got - R["dpi"]) > 1:
                res.append(("问题", "整图", f"TIFF 里记录的分辨率是 {got} dpi，不是 {R['dpi']}"))
    import matplotlib.pyplot as plt
    plt.close(fig)
    return rec, res, outs, px


def plot(args):
    spec_path = Path(args.spec).expanduser().resolve()
    spec = load_spec(spec_path)
    R = resolve(spec, spec_path)
    folder = spec_path.parent
    only = set(args.only or [])
    figs = [F for F in R["figures"] if not only or F["name"] in only]
    if only and not figs:
        raise UserError(f"作图方案里没有「{'、'.join(only)}」，现有：{'、'.join(F['name'] for F in R['figures'])}")
    _report(R, figs, folder, spec_path, mode="plot")


def rerun(args):
    """运行自己改过的绘图脚本：照样做出图检查和记录。"""
    script = Path(args.script).expanduser().resolve()
    if not script.exists():
        raise UserError(f"找不到脚本：{script}")
    ns = runpy.run_path(str(script), run_name="zhiyan_peek")
    for k in ("build", "NAME", "WIDTH_MM", "HEIGHT_MM", "DPI", "FORMATS"):
        if k not in ns:
            raise UserError(f"「{script.name}」不像是本技能生成的绘图脚本（缺少 {k}）")
    spec_path = Path(args.spec).expanduser().resolve() if args.spec else script.parent / "作图方案.json"
    journal = args.journal
    lang = "en"
    if spec_path.exists():
        try:
            sp = load_spec(spec_path)
            journal = journal or sp.get("journal")
            lang = sp.get("lang", lang)
        except UserError:
            pass
    from presets import find_preset
    key = find_preset(journal) or "nature"
    P = PRESETS[key]
    R = {"journal": key, "preset": P, "lang": lang, "dpi": ns["DPI"], "formats": ns["FORMATS"]}
    F = {"name": ns["NAME"], "width_mm": ns["WIDTH_MM"], "height_mm": ns["HEIGHT_MM"], "script": script}
    _report(R, [F], script.parent, spec_path, mode="run")


def _report(R, figs, folder, spec_path, mode):
    today = dt.date.today().isoformat()
    md = [f"# 作图记录 {dt.datetime.now():%Y-%m-%d %H:%M}", "",
          f"- 期刊规格：{R['preset']['name']}（栏宽 " +
          "、".join(f"{k} {v} mm" for k, v in R["preset"]["widths"].items()) +
          f"，最小字号 {R['preset']['min_size']:g} 磅，{R['dpi']} dpi）",
          f"- 作图方案：`{spec_path.name}`" if mode == "plot" else "- 来源：运行自己改过的绘图脚本", ""]
    files_md5 = {}
    summary = []
    for F in figs:
        if mode == "plot":
            name = _free_name(folder, F["name"], R["formats"])
            script = folder / f"{name}_绘图脚本.py"
            script.write_text(render(R, F, name, _cmd("run", script)), encoding="utf-8")
        else:
            name, script = F["name"], F["script"]
        try:
            rec, res, outs, px = execute(script, R, F, name, folder, mode)
        except UserError:
            if mode == "plot":
                script.unlink(missing_ok=True)
            raise
        files_md5.update(rec["files"])
        md += __import__("record").figure_md(F, rec, res, outs, name, script, px)
        nprob = sum(1 for r in res if r[0] == "问题")
        summary.append((name, outs, res, nprob, rec))
    md += ["## 数据文件指纹", "", "| 文件 | md5 |", "|---|---|"] + [f"| {k} | {v} |" for k, v in files_md5.items()]
    import matplotlib
    import numpy
    import pandas
    import scipy
    md += ["", f"- 环境：Python {platform.python_version()}，matplotlib {matplotlib.__version__}，numpy "
               f"{numpy.__version__}，pandas {pandas.__version__}，scipy {scipy.__version__}",
           f"- 重新出图：`{_cmd('plot', spec_path) if mode == 'plot' else _cmd('run', figs[0]['script'])}`", ""]
    log = _unique(folder / f"作图记录_{today}.md")
    log.write_text("\n".join(md), encoding="utf-8")
    hist = folder / "运行历史.md"
    if not hist.exists():
        hist.write_text("# 运行历史\n\n| 时间 | 图 | 期刊规格 | 检查 | 作图记录 |\n|---|---|---|---|---|\n", encoding="utf-8")
    with open(hist, "a", encoding="utf-8") as fh:
        for name, outs, res, nprob, rec in summary:
            fh.write(f"| {dt.datetime.now():%Y-%m-%d %H:%M} | {name} | {R['preset']['name']} | "
                     f"{'通过' if not res else f'问题 {nprob}，提醒 {len(res) - nprob}'} | {log.name} |\n")
    for name, outs, res, nprob, rec in summary:
        print(f"【{name}】" + "、".join(o.name for o in outs))
        for pid, p in rec["panels"].items():
            lab = p.get("label", pid).strip("()")
            for r, why in p.get("dropped") or []:
                print(f"  （{lab}）不计入 {r}：{why}")
            for r, c, why in p.get("missing") or []:
                print(f"  （{lab}）{r}「{c}」{why}，未画")
            for c in (p.get("compare") or {}).get("results", []):
                print(f"  （{lab}）{c['a']} vs {c['b']}：P = {c['p_adj']:.4g}（{c['label'].replace('$', '')}）")
        if not res:
            print("  出图检查：全部通过")
        for lv, pid, msg in res:
            print(f"  {lv}（{str(pid).strip('()')}）：{msg}")
    print(f"作图记录：{log}")


def inspect_cmd(args):
    from overview import inspect
    if Path(args.data).expanduser().exists():
        zp.require(args, [Path(args.data).expanduser()])
    try:
        out, spec, todo, nf = inspect(args.data, args.out)
    except FileNotFoundError as e:
        raise UserError(f"找不到：{e}")
    except ValueError as e:
        raise UserError(str(e))
    print(f"读了 {nf} 个数据文件")
    if todo:
        print(f"需要你确认 {len(todo)} 处：")
        for t in todo:
            print("  " + t[2:])
    print(f"数据概览：{out / '数据概览.md'}")
    print(f"作图方案：{spec}")


def presets_cmd(args):
    print("期刊规格（journal 填左边的名字）：")
    for k, p in PRESETS.items():
        w = "、".join(f"{a} {b:g}" for a, b in p["widths"].items())
        print(f"  {k:<10} {p['name']}｜栏宽 mm：{w}｜字体 {p['latin']}"
              f"{' + ' + p['cjk'] if p['lang'] == 'zh' else ''}｜字号 {p['size']:g}（最小 {p['min_size']:g}）"
              f"｜{p['dpi']} dpi｜子图编号 {p['label_style']}")
    print("配色（palette）：")
    for k, v in PALETTE_NOTES.items():
        print(f"  {k:<12} {v}")


def main():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    ap = argparse.ArgumentParser(description="出版级数据图")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("inspect", help="查看数据，生成数据概览和作图方案草稿")
    p.add_argument("data")
    p.add_argument("--out")
    zp.add_args(p)
    p = sub.add_parser("plot", help="按作图方案出图")
    p.add_argument("spec")
    p.add_argument("--only", nargs="*")
    p = sub.add_parser("run", help="运行改过的绘图脚本，并做出图检查")
    p.add_argument("script")
    p.add_argument("--spec")
    p.add_argument("--journal")
    sub.add_parser("presets", help="列出期刊规格和配色")
    args = ap.parse_args()
    try:
        {"inspect": inspect_cmd, "plot": plot, "run": rerun, "presets": presets_cmd}[args.cmd](args)
    except UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        sys.exit(2)


if __name__ == "__main__":
    main()
