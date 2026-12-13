#!/usr/bin/env python3
"""zhiyan-topic-check: 选题体检记录与报告生成（纯标准库）。

子命令：
  frame  <结果目录> --idea TEXT --question TEXT --concept 概念:界定 --step 阶段|做什么|产出 --risk 风险|应对 [可选参数]
  log    <结果目录> --round N --topic TEXT --changes TEXT --risks TEXT [可选参数]
  check  <结果目录>
  report <结果目录>

frame 是「立题」：把模糊的想法理成研究问题、核心概念、技术路线和风险清单；log 是三轮攻防。
check.json 结构见 assets/example_check.json（攻防）和 assets/example_frame.json（立题）。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import os
import re
import sys
from dataclasses import dataclass
from pathlib import Path

DIMENSIONS = ["重要性", "新颖性", "可行性", "匹配度", "风险"]
CHECK_FILE = "check.json"
REPORT_FILE = "体检表.md"
HISTORY_FILE = "修改记录.md"
FRAME_FILE = "立题单.md"
ROUTE_FILE = "技术路线.mmd"
DISCLAIMER = "体检表是思考工具，不是发表背书。选题是否值得做由导师和领域同行判断；文献线索须去数据库核实。"
FRAME_DISCLAIMER = "立题单是把想法理清楚的草稿，不是开题结论。研究问题由你自己决定，技术路线和风险请和导师逐条讨论；文献线索须去数据库核实。"
PENDING_MARK = "待核实"


# ---------------------------------------------------------------- utilities

def _setup_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
        except (AttributeError, ValueError):
            pass


def _die(msg: str) -> None:
    print(f"错误：{msg}", file=sys.stderr)
    sys.exit(1)


def _today() -> str:
    return _dt.date.today().isoformat()


def _parse_dim_pair(raw: str, flag: str) -> tuple[str, str]:
    """把 '维度:内容' / '维度：内容' / '维度=内容' 拆成 (维度, 内容)。"""
    for sep in (":", "：", "="):
        if sep in raw:
            dim, text = raw.split(sep, 1)
            dim, text = dim.strip(), text.strip()
            if dim not in DIMENSIONS:
                _die(f"{flag} 的维度「{dim}」无效，只能是：{'、'.join(DIMENSIONS)}")
            if not text:
                _die(f"{flag} 的内容为空：{raw}")
            return dim, text
    _die(f"{flag} 格式应为「维度:内容」，例如 新颖性:和张三2024的差异不清。收到：{raw}")
    raise AssertionError  # unreachable


def _append_unique(target: list, items) -> None:
    for item in items:
        if item and item not in target:
            target.append(item)


def _cell(items) -> str:
    """把字符串或列表转成 Markdown 表格单元格内容。"""
    if isinstance(items, str):
        items = [items] if items.strip() else []
    items = [str(x).strip() for x in items if str(x).strip()]
    if not items:
        return "—"
    text = "<br>".join(items)
    return text.replace("|", "\\|").replace("\r", "").replace("\n", "<br>")


def _load(result_dir: Path, must_exist: bool) -> dict:
    path = result_dir / CHECK_FILE
    if not path.exists():
        if must_exist:
            _die(f"找不到 {path}，请先运行 log 子命令记录至少一轮。")
        return {
            "选题": "",
            "学科": "",
            "身份": "",
            "积累": "",
            "轮次": [],
            "需人工核实": {},
            "待核实文献线索": [],
            "体检日期": _today(),
        }
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        _die(f"{path} 不是合法的 JSON：{exc}")
    if not isinstance(data, dict):
        _die(f"{path} 顶层应为对象。")
    data.setdefault("选题", "")
    data.setdefault("学科", "")
    data.setdefault("身份", "")
    data.setdefault("积累", "")
    data.setdefault("轮次", [])
    data.setdefault("需人工核实", {})
    data.setdefault("待核实文献线索", [])
    data.setdefault("体检日期", _today())
    return data


def _save(result_dir: Path, data: dict) -> Path:
    path = result_dir / CHECK_FILE
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return path


def _rounds(data: dict) -> list[dict]:
    rounds = [r for r in data.get("轮次", []) if isinstance(r, dict)]
    return sorted(rounds, key=lambda r: int(r.get("轮", 0) or 0))


def _frame(data: dict) -> dict:
    f = data.get("立题")
    return f if isinstance(f, dict) and f else {}


def _add_lits(data: dict, raw_lits) -> None:
    lits = []
    for lit in raw_lits or []:
        lit = lit.strip()
        if lit and PENDING_MARK not in lit:
            lit = f"【{PENDING_MARK}】{lit}"
        lits.append(lit)
    _append_unique(data["待核实文献线索"], lits)


# ---------------------------------------------------------------- frame（立题）

def _split_bar(raw: str, flag: str, names: list[str], need: int) -> list[str]:
    """把 'a|b|c' 拆开，前 need 段必填，不足的段补空字符串。"""
    parts = [p.strip() for p in raw.replace("｜", "|").split("|")]
    if len(parts) > len(names):
        _die(f"{flag} 最多 {len(names)} 段（{'|'.join(names)}），收到：{raw}")
    parts += [""] * (len(names) - len(parts))
    for i in range(need):
        if not parts[i]:
            _die(f"{flag} 的「{names[i]}」为空，格式是「{'|'.join(names)}」。收到：{raw}")
    return parts


def cmd_frame(args: argparse.Namespace) -> None:
    result_dir = Path(os.path.abspath(os.path.expanduser(args.result_dir)))
    result_dir.mkdir(parents=True, exist_ok=True)
    data = _load(result_dir, must_exist=False)
    if args.subject:
        data["学科"] = args.subject
    if args.identity:
        data["身份"] = args.identity
    if args.background:
        data["积累"] = args.background

    f = data.get("立题") if isinstance(data.get("立题"), dict) else {}
    verb = "已更新" if f else "已记录"
    if args.idea:
        f["想法"] = args.idea
    if args.question:
        f["研究问题"] = args.question
    # 列表类参数：给了就整体替换，方便改掉写错的
    if args.sub_question:
        f["子问题"] = list(dict.fromkeys(q.strip() for q in args.sub_question if q.strip()))
    if args.concept:
        concepts = {}
        for raw in args.concept:
            for sep in (":", "："):
                if sep in raw:
                    name, text = (x.strip() for x in raw.split(sep, 1))
                    break
            else:
                _die(f"--concept 格式应为「概念:怎么界定、怎么测」，收到：{raw}")
            if not name:
                _die(f"--concept 的概念名为空：{raw}")
            concepts[name] = text
        f["核心概念"] = concepts
    if args.step:
        f["技术路线"] = [dict(zip(("阶段", "做什么", "产出"), _split_bar(raw, "--step", ["阶段", "做什么", "产出"], 2)))
                     for raw in args.step]
    if args.risk:
        f["风险清单"] = [dict(zip(("风险", "应对"), _split_bar(raw, "--risk", ["风险", "应对"], 1))) for raw in args.risk]
    if not f.get("研究问题"):
        _die("第一次立题必须给 --question（主研究问题）。")
    f.setdefault("想法", "")
    for k, v in (("子问题", []), ("核心概念", {}), ("技术路线", []), ("风险清单", [])):
        f.setdefault(k, v)
    f["立题日期"] = _today()
    data["立题"] = f
    _add_lits(data, args.lit)
    if not _rounds(data):
        data["选题"] = f["研究问题"]
    _save(result_dir, data)
    print(f"{verb}立题，结果目录：{result_dir}")


def _wrap(text: str, width: int = 16) -> str:
    """Mermaid 节点文字：每行不超过 width 个字，英文双引号换成单引号。"""
    text = re.sub(r"\s+", " ", str(text)).strip().replace('"', "'")
    lines, cur, n = [], "", 0
    for ch in text:
        w = 1 if ord(ch) < 128 else 2
        if n + w > width * 2 and cur:
            lines.append(cur)
            cur, n = "", 0
        cur += ch
        n += w
    if cur:
        lines.append(cur)
    return "<br>".join(lines)


def _build_route(f: dict) -> str:
    steps = f.get("技术路线") or []
    out = [
        "%% 立题生成的技术路线草稿：改引号里的文字即可。",
        "%% 渲染：用「技术路线图」技能 roadmap.mjs render 技术路线.mmd",
        "flowchart TD",
        f'    Q["研究问题<br>{_wrap(f.get("研究问题", ""))}"]',
    ]
    prev = "Q"
    for i, s in enumerate(steps, 1):
        label = _wrap(s.get("阶段", ""))
        if s.get("做什么"):
            label += "<br>" + _wrap(s["做什么"])
        out.append(f'    S{i}["{label}"]')
        out.append(f"    {prev} --> S{i}")
        if s.get("产出"):
            out.append(f'    O{i}["产出：{_wrap(s["产出"])}"]')
            out.append(f"    S{i} -.-> O{i}")
        prev = f"S{i}"
    if steps:
        out.append("    classDef output fill:#f5f5f5,stroke:#999,stroke-dasharray:4 3")
        outs = [f"O{i}" for i, s in enumerate(steps, 1) if s.get("产出")]
        if outs:
            out.append(f"    class {','.join(outs)} output")
    return "\n".join(out) + "\n"


def _build_frame(data: dict, f: dict) -> str:
    out = ["# 立题单", ""]
    if f.get("想法"):
        out.append(f"- **最初的想法**：{f['想法']}")
    out += [
        f"- **学科**：{data.get('学科') or '未填写'}",
        f"- **身份**：{data.get('身份') or '未填写'}",
    ]
    if data.get("积累"):
        out.append(f"- **已有积累**：{data['积累']}")
    out += [f"- **立题日期**：{f.get('立题日期') or _today()}", "", "## 研究问题", "", f"**主问题**：{f.get('研究问题', '')}", ""]
    subs = f.get("子问题") or []
    if subs:
        out += [f"{i}. {q}" for i, q in enumerate(subs, 1)]
        out.append("")
    out += ["## 核心概念", "", "| 概念 | 怎么界定、怎么测 |", "|------|------------------|"]
    for name, text in (f.get("核心概念") or {}).items():
        out.append(f"| {_cell(name)} | {_cell(text)} |")
    out += ["", "## 技术路线", "", "| 阶段 | 做什么 | 产出 |", "|------|--------|------|"]
    for s in f.get("技术路线") or []:
        out.append(f"| {_cell(s.get('阶段', ''))} | {_cell(s.get('做什么', ''))} | {_cell(s.get('产出', ''))} |")
    out += ["", f"技术路线草稿已存为 `{ROUTE_FILE}`，可以用「技术路线图」技能渲染成图，改字后重新渲染。", "",
            "## 风险清单", "", "| 风险 | 应对 |", "|------|------|"]
    for r in f.get("风险清单") or []:
        out.append(f"| {_cell(r.get('风险', ''))} | {_cell(r.get('应对', '') or '未想好')} |")
    out += ["", "## 待核实文献线索", ""]
    lits = data.get("待核实文献线索") or []
    if lits:
        out.append("以下线索由 AI 给出，**可能不存在或信息有误**，请逐条去知网、Web of Science、Google Scholar 等数据库核实：")
        out.append("")
        out += [f"{i}. {lit}" for i, lit in enumerate(lits, 1)]
    else:
        out.append("立题时未记录文献线索。和谁比、新在哪里，要自己做一次完整的数据库检索。")
    out += ["", "## 下一步", "",
            "以上面的主问题为选题，开始三轮攻防体检（五维质疑），立题时没想清楚的地方会在攻防里被追问。",
            "", "---", "", f"> {FRAME_DISCLAIMER}", ""]
    return "\n".join(out)


QUESTION_HINT = re.compile(r"[？?]|是否|能否|如何|怎样|怎么|为什么|为何|哪些|什么|多大|多少|有没有|\b(?:how|why|what|whether|which|does|do|is|are|can)\b", re.I)
OVERCLAIM = ["首次", "首创", "填补空白", "国内外尚无", "尚未有人", "开创性", "国际领先", "国内领先"]
MAX_SUBQ = 4


def check_frame(data: dict) -> list[Issue]:
    f = _frame(data)
    issues: list[Issue] = []
    if not f:
        return issues
    W = "立题"
    q = str(f.get("研究问题") or "").strip()
    subs = [s for s in f.get("子问题") or [] if str(s).strip()]
    concepts = f.get("核心概念") or {}
    steps = f.get("技术路线") or []
    risks = f.get("风险清单") or []

    if not q:
        issues.append(Issue("要改", W, "没有写研究问题", "用 --question 写一句主研究问题"))
    elif not QUESTION_HINT.search(q):
        issues.append(Issue("要改", f"{W}·研究问题", f"研究问题不是问句：{q[:40]}",
                            "改成能回答的问题，例如「X 是否 / 在多大程度上 / 通过什么途径影响 Y？」，而不是题目或口号"))
    elif len(q) > 80:
        issues.append(Issue("提醒", f"{W}·研究问题", f"主问题有 {len(q)} 字，可能一句话装了好几个问题", "拆成一个主问题加几个 --sub-question"))
    if len(subs) > MAX_SUBQ:
        issues.append(Issue("提醒", f"{W}·子问题", f"子问题有 {len(subs)} 个", f"硕博一篇论文通常 2～{MAX_SUBQ} 个子问题，太多说明题目还偏大"))

    if not concepts:
        issues.append(Issue("要改", f"{W}·核心概念", "没有界定任何核心概念",
                            "用 --concept \"概念:怎么界定、用什么指标测\" 把研究问题里的关键词说清楚"))
    else:
        for name, text in concepts.items():
            if not str(text).strip():
                issues.append(Issue("要改", f"{W}·核心概念", f"「{name}」没写怎么界定、怎么测", "写清楚定义和测量方式，测不了的概念攻防时第一个被追问"))
        whole = q + "".join(subs)
        if q and not any(str(name) in whole for name in concepts):
            issues.append(Issue("提醒", f"{W}·核心概念", "界定的概念在研究问题里一个都没出现",
                                "概念名要和研究问题里的说法一致，否则读者对不上"))

    if len(steps) < 3:
        issues.append(Issue("要改", f"{W}·技术路线", f"技术路线只有 {len(steps)} 个阶段",
                            "至少拆成 3 个阶段（如 文献与设计 → 数据收集 → 分析与结论），用 --step \"阶段|做什么|产出\""))
    for i, s in enumerate(steps, 1):
        if not str(s.get("产出") or "").strip():
            issues.append(Issue("要改", f"{W}·技术路线", f"第 {i} 阶段「{s.get('阶段', '')}」没写产出",
                                "每个阶段写一个看得见的产出（问卷、数据集、模型、一章初稿），导师才好判断进度"))

    if not risks:
        issues.append(Issue("要改", f"{W}·风险清单", "没有列风险", "至少写 3 条：数据拿不到、结果不显著、时间不够等，各配一个应对"))
    else:
        if len(risks) < 3:
            issues.append(Issue("提醒", f"{W}·风险清单", f"只列了 {len(risks)} 条风险", "想想数据、方法、结果、时间、伦理五方面，至少写 3 条"))
        for r in risks:
            plan = str(r.get("应对") or "").strip()
            short = str(r.get("风险", ""))[:30]
            if not plan:
                issues.append(Issue("提醒", f"{W}·风险清单", f"「{short}」没写应对", "写一个兜底办法，想不出来就标「未想好」，带去问导师"))
            elif p := _hits(plan, VAGUE):
                issues.append(Issue("提醒", f"{W}·风险清单", f"「{short}」的应对太空（{'、'.join(p)}）", "写具体动作：换什么数据、改什么设计、砍掉哪部分"))

    text_all = " ".join([q, *subs, *map(str, concepts.values()),
                         *[" ".join(str(v) for v in s.values()) for s in steps],
                         *[" ".join(str(v) for v in r.values()) for r in risks]])
    if p := _hits(text_all, OVERCLAIM):
        issues.append(Issue("提醒", W, f"写了「{'、'.join(p)}」", "新颖性要等数据库检索后才能下结论，立题阶段先别这么写"))
    lits = " ".join(data.get("待核实文献线索") or [])
    for m in _CITE.finditer(text_all):
        cite = m.group(0).strip()
        if cite not in lits:
            issues.append(Issue("要改", W, f"提到了具体文献「{cite}」，但没有标「待核实」",
                                "用 --lit 把它记进文献线索清单（会自动标「待核实」），去数据库确认真的存在"))
    return issues


# ---------------------------------------------------------------- log

def cmd_log(args: argparse.Namespace) -> None:
    if args.round < 1:
        _die("--round 必须是正整数。")
    result_dir = Path(os.path.abspath(os.path.expanduser(args.result_dir)))
    result_dir.mkdir(parents=True, exist_ok=True)
    data = _load(result_dir, must_exist=False)

    # 选题基本信息（给了才覆盖）
    if args.subject:
        data["学科"] = args.subject
    if args.identity:
        data["身份"] = args.identity
    if args.background:
        data["积累"] = args.background

    challenges: dict[str, list[str]] = {}
    for raw in args.challenge or []:
        dim, text = _parse_dim_pair(raw, "--challenge")
        challenges.setdefault(dim, []).append(text)
    dim_changes = dict(_parse_dim_pair(raw, "--dim-change") for raw in (args.dim_change or []))
    dim_risks = dict(_parse_dim_pair(raw, "--dim-risk") for raw in (args.dim_risk or []))

    existing = next((r for r in data["轮次"] if isinstance(r, dict) and r.get("轮") == args.round), None)
    if existing is None:
        record = {
            "轮": args.round,
            "选题": args.topic,
            "质疑": {},
            "修改": args.changes,
            "理由": args.reason or "",
            "剩余风险": args.risks,
        }
        data["轮次"].append(record)
        verb = "已记录"
    else:
        record = existing
        record["选题"] = args.topic
        record["修改"] = args.changes
        record["剩余风险"] = args.risks
        if args.reason:
            record["理由"] = args.reason
        record.setdefault("质疑", {})
        verb = "已更新"

    # 同一维度重新记录时整体替换，方便改掉写错的质疑
    for dim, items in challenges.items():
        record["质疑"][dim] = list(dict.fromkeys(items))
    if dim_changes:
        record.setdefault("分维修改", {}).update(dim_changes)
    if dim_risks:
        record.setdefault("分维剩余风险", {}).update(dim_risks)

    for raw in args.verify or []:
        dim, text = _parse_dim_pair(raw, "--verify")
        _append_unique(data["需人工核实"].setdefault(dim, []), [text])

    _add_lits(data, args.lit)

    data["轮次"] = _rounds(data)
    # 顶层「选题」始终是最新一轮的版本
    data["选题"] = data["轮次"][-1].get("选题", args.topic)
    data["体检日期"] = _today()

    _save(result_dir, data)
    print(f"{verb}第 {args.round} 轮，结果目录：{result_dir}")


# ---------------------------------------------------------------- report

def _dim_row(dim: str, data: dict, rounds: list[dict]) -> list[str]:
    first = rounds[0]
    last = rounds[-1]
    multi = len(rounds) > 1

    # 初版漏洞：第一轮对该维的质疑
    flaws = (first.get("质疑") or {}).get(dim, [])

    # 修改动作：优先用分维修改；否则取该维被质疑那些轮的整体修改动作
    actions: list[str] = []
    for r in rounds:
        specific = (r.get("分维修改") or {}).get(dim)
        if specific:
            actions.append(f"第{r.get('轮')}轮：{specific}")
    if not actions and any(r.get("分维修改") for r in rounds):
        actions = ["未改"]
    if not actions:
        any_challenge = any((r.get("质疑") or {}) for r in rounds)
        for r in rounds:
            hit = (r.get("质疑") or {}).get(dim)
            if (hit or not any_challenge) and r.get("修改"):
                actions.append(f"第{r.get('轮')}轮：{r['修改']}")

    # 当前剩余风险
    risks: list[str] = []
    for r in reversed(rounds):
        specific = (r.get("分维剩余风险") or {}).get(dim)
        if specific:
            risks = [specific]
            break
    if not risks:
        last_hits = (last.get("质疑") or {}).get(dim, [])
        if multi and last_hits:
            risks = [f"第{last.get('轮')}轮仍被质疑："] + list(last_hits)
        elif multi:
            challenged = [r.get("轮") for r in rounds if (r.get("质疑") or {}).get(dim)]
            if challenged:
                risks = [f"第{challenged[-1]}轮后未再被质疑（请自查是否已真正解决）"]
        if not risks and dim == "风险" and last.get("剩余风险"):
            risks = [last["剩余风险"]]
        if not risks:
            risks = ["未单独记录，见下方「总体剩余风险」"]

    # 需人工核实
    verify: list[str] = []
    _append_unique(verify, (data.get("需人工核实") or {}).get(dim, []))
    for r in rounds:
        _append_unique(verify, [q for q in (r.get("质疑") or {}).get(dim, []) if PENDING_MARK in q])
    if dim == "新颖性" and data.get("待核实文献线索"):
        verify.append(f"文献线索 {len(data['待核实文献线索'])} 条，见下方清单")

    return [dim, _cell(flaws), _cell(actions), _cell(risks), _cell(verify)]


def _meta_lines(data: dict, rounds: list[dict]) -> list[str]:
    lines = [
        f"- **当前选题**：{data.get('选题') or rounds[-1].get('选题', '')}",
        f"- **学科**：{data.get('学科') or '未填写'}",
        f"- **身份**：{data.get('身份') or '未填写'}",
    ]
    if data.get("积累"):
        lines.append(f"- **已有积累**：{data['积累']}")
    lines.append(f"- **攻防轮数**：{len(rounds)}")
    lines.append(f"- **体检日期**：{data.get('体检日期') or _today()}")
    if _frame(data):
        lines.append(f"- **立题**：攻防前先做了立题，见 `{FRAME_FILE}`")
    return lines


def _build_report(data: dict, rounds: list[dict]) -> str:
    out = ["# 选题体检表", ""]
    out += _meta_lines(data, rounds)
    out += [
        "",
        "## 五维体检",
        "",
        "| 维度 | 初版漏洞 | 修改动作 | 当前剩余风险 | 需人工核实的事项 |",
        "|------|----------|----------|--------------|------------------|",
    ]
    for dim in DIMENSIONS:
        out.append("| " + " | ".join(_dim_row(dim, data, rounds)) + " |")

    last = rounds[-1]
    out += ["", "## 总体剩余风险", "", f"（截至第 {last.get('轮')} 轮）{last.get('剩余风险') or '未记录'}", ""]

    out += ["## 待核实文献线索清单", ""]
    lits = data.get("待核实文献线索") or []
    if lits:
        out.append("以下线索由 AI 在攻防中给出，**可能不存在或信息有误**，请逐条去知网、Web of Science、Google Scholar 等数据库核实：")
        out.append("")
        out += [f"{i}. {lit}" for i, lit in enumerate(lits, 1)]
    else:
        out.append("本次体检未记录文献线索。新颖性判断仍需自己做一次完整的数据库检索。")
    out += ["", "---", "", f"> {DISCLAIMER}", ""]
    return "\n".join(out)


def _build_history(data: dict, rounds: list[dict]) -> str:
    out = ["# 选题修改记录", ""]
    out += _meta_lines(data, rounds)
    out.append("")
    prev_topic = None
    for r in rounds:
        n = r.get("轮")
        topic = r.get("选题") or "未记录"
        out += [f"## 第 {n} 轮", ""]
        out.append(f"**选题版本**：{topic}")
        if prev_topic is not None and prev_topic == topic:
            out.append("")
            out.append("（选题文字与上一轮相同）")
        out.append("")
        challenges = r.get("质疑") or {}
        if any(challenges.get(d) for d in challenges):
            out.append("**本轮质疑**：")
            out.append("")
            ordered = [d for d in DIMENSIONS if d in challenges] + [d for d in challenges if d not in DIMENSIONS]
            for dim in ordered:
                for q in challenges.get(dim) or []:
                    out.append(f"- 【{dim}】{q}")
            out.append("")
        out.append(f"**修改动作**：{r.get('修改') or '未记录'}")
        out.append("")
        dim_changes = r.get("分维修改") or {}
        if dim_changes:
            for dim in [d for d in DIMENSIONS if d in dim_changes]:
                out.append(f"- 【{dim}】{dim_changes[dim]}")
            out.append("")
        out.append(f"**修改理由**：{r.get('理由') or '未记录'}")
        out.append("")
        out.append(f"**剩余风险**：{r.get('剩余风险') or '未记录'}")
        out.append("")
        prev_topic = topic

    if len(rounds) > 1:
        out += ["## 选题演变一览", ""]
        for r in rounds:
            out.append(f"{r.get('轮')}. {r.get('选题') or '未记录'}")
        out.append("")
    out += ["---", "", f"> {DISCLAIMER}", ""]
    return "\n".join(out)


# ---------------------------------------------------------------- check

PRAISE = ["很有意义", "很有价值", "很有潜力", "非常好", "很好的选题", "值得肯定", "创新性强", "具有重要意义", "前景广阔", "意义重大"]
VAGUE = ["需要更多文献支撑", "需要更多文献", "有待进一步研究", "有待深入", "需要进一步论证", "加强论证", "值得深入探讨", "还需完善", "需要进一步完善"]
REWRITE = ["建议改为", "可以改为", "可以改成", "建议改成", "题目改为", "不如改成", "不如做", "建议题目", "推荐题目", "更好的题目"]
_CITE = re.compile(
    r"(?:[A-Z][a-zA-Z\-]+(?:\s+et\s+al\.?|\s+(?:and|&)\s+[A-Z][a-zA-Z\-]+)?,?\s*\(?(?:19|20)\d{2}[a-z]?\)?)"
    r"|(?:[一-龥]{2,4}(?:等)?[（(]?(?:19|20)\d{2}[)）]?(?:年)?(?:的|发表|提出))"
    r"|(?:10\.\d{4,9}/\S+)"
)


@dataclass
class Issue:
    level: str  # 要改 / 提醒
    where: str
    what: str
    fix: str


def _hits(text: str, words: list[str]) -> list[str]:
    found = [w for w in words if w in text]
    return [w for w in found if not any(w != o and w in o for o in found)]


def check_data(data: dict) -> list[Issue]:
    rounds = _rounds(data)
    issues: list[Issue] = []
    if not rounds:
        return [Issue("要改", "全部", "还没有任何轮次记录", "先用 log 记录第 1 轮")]
    first = rounds[0]
    missing = [d for d in DIMENSIONS if not (first.get("质疑") or {}).get(d)]
    if missing:
        issues.append(Issue("要改", f"第{first.get('轮')}轮", f"五维没有攻全，缺：{'、'.join(missing)}",
                            "第一轮五个维度都要出质疑，用 --challenge \"维度:内容\" 补记"))
    lits = " ".join(data.get("待核实文献线索") or [])
    for r in rounds:
        n = r.get("轮")
        for dim, qs in (r.get("质疑") or {}).items():
            for q in qs:
                short = q if len(q) <= 40 else q[:38] + "…"
                if p := _hits(q, PRAISE):
                    issues.append(Issue("要改", f"第{n}轮·{dim}", f"质疑里在夸选题（{'、'.join(p)}）：{short}",
                                        "反方辩手只质疑不夸奖，删掉夸奖，换成具体的问题"))
                if p := _hits(q, REWRITE):
                    issues.append(Issue("要改", f"第{n}轮·{dim}", f"质疑里替你改了题（{'、'.join(p)}）：{short}",
                                        "改题由你自己决定。把这条改成问题，比如「X 和 Y 的区别是什么」"))
                if p := _hits(q, VAGUE):
                    issues.append(Issue("提醒", f"第{n}轮·{dim}", f"质疑太空（{'、'.join(p)}）：{short}",
                                        "追问具体到这个题：哪个概念没定义？哪个变量测不了？和哪篇文献比？"))
                for m in _CITE.finditer(q):
                    cite = m.group(0).strip()
                    if PENDING_MARK not in q and cite not in lits:
                        issues.append(Issue("要改", f"第{n}轮·{dim}", f"质疑里提到了具体文献「{cite}」，但没有标「待核实」",
                                            "用 --lit 把它记进文献线索清单（会自动标「待核实」），去数据库确认真的存在"))
        if not str(r.get("修改") or "").strip():
            issues.append(Issue("要改", f"第{n}轮", "没有记录修改动作", "用 --changes 写清楚这一轮改了什么；没改也写「未改，原因……」"))
    for prev, cur in zip(rounds, rounds[1:]):
        if (prev.get("选题") or "").strip() == (cur.get("选题") or "").strip():
            issues.append(Issue("提醒", f"第{cur.get('轮')}轮", "选题文字和上一轮完全相同",
                                "如果这一轮确实没改题，在 --changes 里写明原因；否则把修改后的选题写进 --topic"))
        if cur.get("质疑") and cur.get("质疑") == prev.get("质疑"):
            issues.append(Issue("提醒", f"第{cur.get('轮')}轮", "质疑和上一轮一模一样",
                                "后一轮的质疑应该更细，落到上一轮修改后的新问题上"))
    if not any(r.get("分维修改") for r in rounds):
        issues.append(Issue("提醒", "全部", "没有按维度记录修改动作",
                            "用 --dim-change \"维度:改了什么\" 分维度记录，体检表的「修改动作」列才对得上；否则只能填整轮的修改"))
    if len(rounds) < 2:
        issues.append(Issue("提醒", "全部", "只做了 1 轮", "至少再改一次、攻一次，看质疑是不是变细了"))
    if not str(rounds[-1].get("剩余风险") or "").strip():
        issues.append(Issue("要改", f"第{rounds[-1].get('轮')}轮", "没有写剩余风险", "用 --risks 写下还没解决的问题，这是带去和导师讨论的重点"))
    return issues


def _print_issues(issues: list[Issue], title: str = "攻防自查") -> None:
    must = [i for i in issues if i.level == "要改"]
    tips = [i for i in issues if i.level == "提醒"]
    if not issues:
        print(f"{title}：通过")
        return
    print(f"{title}：{len(must)} 处要改，{len(tips)} 处提醒")
    for i in must + tips:
        print(f"  [{i.level}] {i.where}：{i.what}\n         → {i.fix}")


def _all_issues(data: dict) -> tuple[list[Issue], list[Issue]]:
    """返回（立题问题, 攻防问题）。只做了立题、还没开始攻防时，攻防部分为空。"""
    frame = check_frame(data) if _frame(data) else []
    rounds = check_data(data) if (_rounds(data) or not _frame(data)) else []
    return frame, rounds


def _print_all(data: dict, frame: list[Issue], rounds: list[Issue]) -> None:
    if _frame(data):
        _print_issues(frame, "立题自查")
    if _rounds(data) or not _frame(data):
        _print_issues(rounds)
    else:
        print("还没有攻防记录：立题通过后，以研究问题为选题开始第 1 轮攻防（log --round 1）。")


def cmd_check(args: argparse.Namespace) -> None:
    result_dir = Path(os.path.abspath(os.path.expanduser(args.result_dir)))
    data = _load(result_dir, must_exist=True)
    frame, rounds = _all_issues(data)
    _print_all(data, frame, rounds)
    if any(i.level == "要改" for i in frame + rounds):
        sys.exit(2)


def cmd_report(args: argparse.Namespace) -> None:
    result_dir = Path(os.path.abspath(os.path.expanduser(args.result_dir)))
    data = _load(result_dir, must_exist=True)
    rounds = _rounds(data)
    f = _frame(data)
    if not rounds and not f:
        _die(f"{result_dir / CHECK_FILE} 里还没有立题或攻防记录，请先运行 frame 或 log。")
    frame_issues, round_issues = _all_issues(data)
    _print_all(data, frame_issues, round_issues)
    must = [i for i in frame_issues + round_issues if i.level == "要改"]
    if must:
        print(f"还有 {len(must)} 处要改，先按上面的提示改好（重新 frame / 重新 log 同一轮会覆盖），再生成。", file=sys.stderr)
        sys.exit(2)

    if f:
        frame_path = result_dir / FRAME_FILE
        route_path = result_dir / ROUTE_FILE
        frame_path.write_text(_build_frame(data, f), encoding="utf-8")
        route_path.write_text(_build_route(f), encoding="utf-8")
        print(f"立题单：{frame_path}")
        print(f"技术路线草稿：{route_path}")
    if rounds:
        report_path = result_dir / REPORT_FILE
        history_path = result_dir / HISTORY_FILE
        report_path.write_text(_build_report(data, rounds), encoding="utf-8")
        history_path.write_text(_build_history(data, rounds), encoding="utf-8")
        print(f"体检表：{report_path}")
        print(f"修改记录：{history_path}")


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="topic_check.py",
        description="选题体检：立题，记录三轮攻防，生成立题单、体检表与修改记录。",
    )
    sub = parser.add_subparsers(dest="command", metavar="{frame,log,check,report}")
    sub.required = True

    p_frame = sub.add_parser("frame", help="立题：把模糊的想法理成研究问题、核心概念、技术路线、风险清单")
    p_frame.add_argument("result_dir", help="结果目录（不存在会自动创建）")
    p_frame.add_argument("--idea", default="", help="用户最初的想法，原话记录")
    p_frame.add_argument("--question", default="", help="主研究问题（问句）；第一次立题必填")
    p_frame.add_argument("--sub-question", action="append", metavar="问题", help="子问题，可重复；给了就整体替换")
    p_frame.add_argument("--concept", action="append", metavar="概念:界定",
                         help="核心概念和它怎么界定、怎么测，可重复；给了就整体替换")
    p_frame.add_argument("--step", action="append", metavar="阶段|做什么|产出",
                         help="技术路线的一个阶段，按顺序写，可重复；给了就整体替换")
    p_frame.add_argument("--risk", action="append", metavar="风险|应对", help="一条风险和应对，可重复；给了就整体替换")
    p_frame.add_argument("--lit", action="append", metavar="线索", help="AI 给出的文献线索，自动标「待核实」（可重复）")
    p_frame.add_argument("--subject", default="", help="学科方向（可选）")
    p_frame.add_argument("--identity", default="", help="身份：硕士生/博士生/青年教师（可选）")
    p_frame.add_argument("--background", default="", help="已有积累（可选）")
    p_frame.set_defaults(func=cmd_frame)

    p_log = sub.add_parser("log", help="记录一轮攻防结果到 check.json")
    p_log.add_argument("result_dir", help="结果目录（不存在会自动创建）")
    p_log.add_argument("--round", type=int, required=True, help="轮次编号，从 1 开始；重复记录同一轮会覆盖更新")
    p_log.add_argument("--topic", required=True, help="本轮结束时的选题文本")
    p_log.add_argument("--changes", required=True, help="本轮的修改动作")
    p_log.add_argument("--risks", required=True, help="本轮结束后的剩余风险")
    p_log.add_argument("--reason", default="", help="修改理由（可选）")
    p_log.add_argument("--challenge", action="append", metavar="维度:内容",
                       help="本轮质疑，可重复，例如 --challenge \"可行性:综述质量怎么测量\"")
    p_log.add_argument("--dim-change", action="append", metavar="维度:内容", help="针对某维的修改动作（可选，可重复）")
    p_log.add_argument("--dim-risk", action="append", metavar="维度:内容", help="某维当前剩余风险（可选，可重复）")
    p_log.add_argument("--verify", action="append", metavar="维度:内容", help="需人工核实的事项（可选，可重复）")
    p_log.add_argument("--lit", action="append", metavar="线索", help="AI 给出的文献线索，自动标「待核实」（可重复）")
    p_log.add_argument("--subject", default="", help="学科方向（可选）")
    p_log.add_argument("--identity", default="", help="身份：硕士生/博士生/青年教师（可选）")
    p_log.add_argument("--background", default="", help="已有积累（可选）")
    p_log.set_defaults(func=cmd_log)

    p_check = sub.add_parser("check", help="自查攻防记录：五维是否攻全、有没有夸奖或替你改题、文献是否标了待核实")
    p_check.add_argument("result_dir", help="结果目录")
    p_check.set_defaults(func=cmd_check)

    p_report = sub.add_parser("report", help="自查通过后，生成 体检表.md 和 修改记录.md")
    p_report.add_argument("result_dir", help="结果目录")
    p_report.set_defaults(func=cmd_report)
    return parser


def main(argv: list[str] | None = None) -> None:
    _setup_stdout()
    args = build_parser().parse_args(argv)
    args.func(args)


if __name__ == "__main__":
    main()
