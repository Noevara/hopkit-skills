"""周报月报与总结：整理材料 → Codex 写草稿（每条标出处）→ 核对后生成 Word。

  doctor  检查运行环境
  scan    按时间范围整理材料：编出处号、读修订痕迹、对照上一期计划，生成素材清单
  build   核对草稿（出处、数字日期、上期计划），没有必须改的问题时生成 Word
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_privacy as zp  # noqa: E402

from wr_read import UserError, iter_files, read_text_file  # noqa: E402
from wr_scan import DRAFT_NAME, md5_of, norm_type, scan  # noqa: E402
from wr_check import FAIL, WARN, ASK, Finding, check, parse_draft  # noqa: E402
from wr_lists import draft_skeleton, render_checklist, render_materials, render_sourced  # noqa: E402

MAT_JSON = "素材.json"
MAT_MD = "素材清单.md"
CHECKLIST = "核对清单.md"


def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while True:
        p = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not p.exists():
            return p
        i += 1


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    from importlib.metadata import version, PackageNotFoundError
    for mod, pkg, use in (("docx", "python-docx", "读 Word 材料、生成 Word"), ("openpyxl", "openpyxl", "读 Excel 材料")):
        try:
            __import__(mod)
            print(f"  ✓ {pkg} {version(pkg)}：{use}")
        except (ImportError, PackageNotFoundError):
            ok = False
            print(f"  ✗ {pkg} 没有安装（{use}）。请让 Codex 用技能自带的方式运行，会自动安装")
    print("程序只在本机读写文件，不联网、不上传。")
    print("结论：" + ("运行环境正常。" if ok else "运行环境不完整，见上面的 ✗。"))
    return 0 if ok else 2


# ---------------------------------------------------------------- scan

def cmd_scan(a) -> int:
    folder = Path(a.folder).expanduser().resolve()
    typ = norm_type(a.type)
    today = dt.date.fromisoformat(a.today) if a.today else dt.date.today()
    out_given = Path(a.out).expanduser().resolve() if a.out else None
    if folder.is_dir():
        zp.require(a, [folder])
    mat = scan(folder, a.range, typ, today, [out_given] if out_given else [])
    s, e = dt.date.fromisoformat(mat["时间范围"]["起"]), dt.date.fromisoformat(mat["时间范围"]["止"])
    if out_given:
        out = out_given if not out_given.exists() or not any(out_given.iterdir()) else unique(out_given)
    else:
        out = unique(folder.parent / f"{mat['名称']}_{s.month}月{s.day}日-{e.month}月{e.day}日")
    out.mkdir(parents=True, exist_ok=True)
    draft_name = DRAFT_NAME[mat["名称"]]
    (out / MAT_JSON).write_text(json.dumps(mat, ensure_ascii=False, indent=1), encoding="utf-8")
    (out / MAT_MD).write_text(render_materials(mat, draft_name), encoding="utf-8")
    (out / draft_name).write_text(draft_skeleton(mat), encoding="utf-8")

    files = mat["文件"]
    cnt = {}
    for f in files:
        cnt[f["范围"]] = cnt.get(f["范围"], 0) + 1
    unread = [f for f in files if not f["能读"]]
    units = mat["素材"]
    print(f"已整理材料：{mat['名称']}，{mat['时间范围']['写法']}（{mat['时间范围']['说明']}）")
    print("  " + "，".join(f"{k} {v} 个" for k, v in cnt.items()) + f"；没读取 {len(unread)} 个")
    for f in unread:
        print(f"    没读取 {f['文件']}：{f['说明']}")
    print(f"  素材 {len(units)} 段（{units[0]['编号']}–{units[-1]['编号']}）")
    prev = mat["上期"]
    if prev and prev["计划"]:
        ps = prev["计划"]
        kinds = {}
        for p in ps:
            kinds[p["初判"]] = kinds.get(p["初判"], 0) + 1
        ask = [p["编号"] for p in ps if p["需本人确认"]]
        print(f"  上一期（{prev['文件']}）计划 {len(ps)} 条：" + "、".join(f"{k} {v}" for k, v in kinds.items())
              + (f"；需本人确认：{'、'.join(ask)}" if ask else ""))
    elif prev:
        print(f"  上一期汇报是 {prev['文件']}，但里面没找到计划")
    else:
        print("  没有找到上一期的汇报")
    print(f"结果文件夹：{out}")
    print(f"  {MAT_MD}：每段材料的出处编号、上期计划对照（给你看）")
    print(f"  {MAT_JSON}：给 Codex 写草稿用")
    print(f"  {draft_name}：草稿骨架，Codex 照素材清单填写")
    print("下一步：Codex 先问本人下期计划和「需本人确认」的几条，再按素材清单写草稿，每条标出处，然后核对生成 Word。")
    return 0


# ---------------------------------------------------------------- build

def material_changes(mat: dict, skip: Path) -> list[Finding]:
    folder = Path(mat["材料文件夹"])
    if not folder.exists():
        return [Finding(WARN, "找不到材料文件夹", "整份草稿", f"整理材料时用的文件夹「{folder}」现在找不到了，没法确认材料有没有变",
                        "如果材料挪了位置，请 Codex 按新位置重新整理材料")]
    old = mat.get("原材料指纹") or {}
    now = {}
    for f in iter_files(folder, [skip]):
        now[f.relative_to(folder).as_posix()] = md5_of(f)
    changed = [k for k in old if k in now and now[k] != old[k]]
    added = [k for k in now if k not in old]
    gone = [k for k in old if k not in now]
    if not (changed or added or gone):
        return []
    parts = []
    for words, xs in (("改过", changed), ("新加", added), ("删掉或挪走", gone)):
        if xs:
            parts.append(f"{words}：{'、'.join(xs[:5])}" + (" 等" if len(xs) > 5 else ""))
    return [Finding(WARN, "材料有变动", "材料文件夹", "整理材料之后，材料文件夹里有文件变了（" + "；".join(parts) + "），素材清单里没有这些变化",
                    "请 Codex 重新整理材料，再按新的素材清单核对草稿")]


def cmd_build(a) -> int:
    dp = Path(a.draft).expanduser().resolve()
    if not dp.exists():
        raise UserError(f"找不到草稿「{dp}」。请告诉 Codex 草稿放在哪里")
    if dp.is_dir():
        raise UserError(f"「{dp.name}」是文件夹。请告诉 Codex 草稿文件（如 周报草稿.md）的位置")
    if dp.suffix.lower() not in (".md", ".txt", ".markdown"):
        raise UserError(f"草稿要是 .md 或 .txt 文本文件，「{dp.name}」不是。请把草稿存成 .md")
    mp = dp.parent / MAT_JSON
    if not mp.exists():
        raise UserError(f"草稿所在的文件夹里没有 {MAT_JSON}。草稿要放在整理材料时生成的结果文件夹里；"
                        "还没整理过材料的，请先让 Codex 整理材料")
    try:
        mat = json.loads(mp.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise UserError(f"{MAT_JSON} 被改坏了（第 {e.lineno} 行附近）。请 Codex 重新整理材料")
    text = read_text_file(dp)
    draft = parse_draft(text)
    F, nums = check(draft, mat)
    F = material_changes(mat, dp.parent) + F
    fails = [f for f in F if f.level == FAIL]
    name = mat["名称"]
    docx_path = None
    if not fails:
        from wr_docx import build_docx
        docx_path = unique(dp.parent / f"{name}.docx")
        build_docx(draft, mat, docx_path)
        (dp.parent / f"{name}_带出处.md").write_text(render_sourced(text, draft, mat), encoding="utf-8")
    cl = dp.parent / CHECKLIST
    cl.write_text(render_checklist(F, nums, mat, draft, str(dp), docx_path.name if docx_path else None), encoding="utf-8")
    nw = sum(f.level == WARN for f in F)
    na = sum(f.level == ASK for f in F)
    print(f"核对了 {len(draft.items)} 条、{len(nums)} 处数字日期编号：✗ 必须改 {len(fails)}，⚠ 建议改 {nw}，需人工确认 {na}")
    for f in fails[:8]:
        print(f"  ✗ {f.where}：{f.problem}")
    if len(fails) > 8:
        print(f"  …… 还有 {len(fails) - 8} 处，见核对清单")
    print(f"核对清单：{cl}")
    if fails:
        print(f"结果：有必须改的问题，没有生成 {name}.docx。请按核对清单改好草稿，再请 Codex 重新生成。")
        return 3
    print(f"已生成：{docx_path}")
    print(f"        {dp.parent / (name + '_带出处.md')}")
    print("结果：可以交付。" + ("发出前请看核对清单里的「建议改」和「需人工确认」。" if nw or na else ""))
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="weekly_report.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境")
    s = sub.add_parser("scan", help="整理材料，生成素材清单")
    s.add_argument("folder", help="放这段时间材料的文件夹")
    s.add_argument("--range", help="时间范围，如「9月28日到10月9日」「2026年9月」「2026年」")
    s.add_argument("--type", help="周报 / 月报 / 年终总结（学生）/ 教师年终总结，默认周报")
    s.add_argument("--out", help="结果文件夹，默认在材料文件夹旁边新建")
    s.add_argument("--today", help=argparse.SUPPRESS)
    zp.add_args(s)
    b = sub.add_parser("build", help="核对草稿，生成 Word")
    b.add_argument("draft", help="草稿文件（结果文件夹里的 周报草稿.md 等）")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "scan": cmd_scan, "build": cmd_build}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法读写「{name or err.filename}」。这个文件可能正在 Word / WPS / Excel 里打开着，关掉后请 Codex 再试一次。",
              file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
