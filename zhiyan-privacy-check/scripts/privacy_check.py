"""敏感信息检查：在本机找出文件里的个人信息、密钥和密级标志，生成脱敏副本；AI 处理完再把代号换回原文。

  doctor    检查运行环境
  scan      检查，生成检查报告（终端和报告里都是打码后的内容）
  redact    生成脱敏副本（原文换成〔姓名1〕这样的代号），对照表留在本机
  restore   把 AI 处理完的文件里的代号换回原文
  remind    on / off / status：在 Codex 全局 AGENTS.md（Claude Code 是 CLAUDE.md，OpenCode 是 ~/.config/opencode/AGENTS.md，WorkBuddy 是 ~/.workbuddy/CODEBUDDY.md，DeepSeek Harness 是 ~/.dsh/AGENTS.md）里开关提醒（不用技能直接读文件时也先提醒检查）

原文不出本机：终端输出全部打码；原文只写进「待确认名单.txt」「对照表_请勿发给AI.csv」和还原后的文件，这些只给用户本人看。
"""
from __future__ import annotations

import argparse
import csv
import io
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

import zy_privacy as zp

REPORT_PREFIX, REDACT_PREFIX = zp.OUT_PREFIXES
MAP_NAME = "对照表_请勿发给AI.csv"
TODO_NAME = "待确认名单.txt"
MARKER = ".zhiyan-redacted"
_TITLE_SUFFIX = re.compile(r"(老师|教授|博导|导师|院长|校长|主任|书记|处长|科长|局长|经理|师兄|师姐|师弟|师妹|医生|护士|律师|警官|同学|博士|老板|阿姨|叔叔|总)$")
_CJK = zp._CJK
KINDS = ("姓名", "姓氏", "称呼", "手机", "电话", "邮箱", "身份证", "银行卡", "密钥", "学号", "账号", "证件", "车牌", "番号", "单位", "地址",
         "IP", "坐标", "日期", "词")


class UserError(Exception):
    pass


# ---------------------------------------------------------------- 名单 / 词表

def load_list(items) -> tuple[dict[str, str | None], dict[str, str]]:
    """返回（{词: 类型或 None}, {原名: 自定义代号}）。参数可以是文件，也可以是逗号分隔的词。"""
    words: dict[str, str | None] = {}
    alias: dict[str, str] = {}
    for item in items or ():
        p = Path(item).expanduser()
        if p.is_file():
            got = zp.read_text_file(p)
            if got is None:
                raise UserError(f"「{p.name}」不是文字文件。名单请用 .txt，每行一个")
            lines = got[0].splitlines()
        else:
            lines = re.split(r"[,，、;；\n]", item)
        for line in lines:
            if not line.strip() or line.lstrip().startswith("#"):
                continue
            body, _, comment = line.partition("\t#")
            body = body.strip()
            kind = comment.split("|")[0].strip() if comment else None
            if "=" in body:
                name, _, al = body.partition("=")
                name, al = name.strip(), al.strip()
                if name and al:
                    alias[name] = al
                body = name
            if body:
                words[body] = kind if kind in KINDS else words.get(body)
    return words, alias


# ---------------------------------------------------------------- 对照表

def name_like(v: str) -> bool:
    return bool(re.fullmatch(rf"[{_CJK}·]{{2,6}}", v) or re.fullmatch(r"[A-Za-z][A-Za-z.'-]+(?: [A-Za-z][A-Za-z.'-]+){1,3}", v))


class Mapping:
    def __init__(self):
        self.ph: dict[str, str] = {}          # 原文 → 代号
        self.info: dict[str, tuple] = {}      # 原文 → (类型, 首次位置)
        self.sweep: set[str] = set()          # 所有文件里都换掉的原文
        self.count: dict[str, int] = {}
        self.grew = False
        self._rx = None

    def load(self, path: Path):
        got = zp.read_text_file(path)
        if got is None:
            raise UserError(f"对照表「{path.name}」打不开")
        for row in csv.DictReader(io.StringIO(got[0])):
            ph, v, kind = (row.get("代号") or "").strip(), row.get("原文") or "", (row.get("类型") or "词").strip()
            if not ph or not v:
                continue
            self.ph[v] = ph
            self.info[v] = (kind, row.get("首次出现位置") or "")
            m = re.fullmatch(rf"〔({'|'.join(KINDS)})(\d+)〕", ph)
            if m:
                self.count[m[1]] = max(self.count.get(m[1], 0), int(m[2]))
            if kind not in zp.NO_SWEEP and kind != "姓氏" and zp.sweepable(v):
                self.sweep.add(v)
        self._rx = None

    def add(self, value: str, kind: str, loc: str = "", sweep: bool = True, alias: str | None = None) -> str:
        v = value.strip() if kind != "密钥" else value
        if not v:
            return value
        if v in self.ph:
            if sweep and kind != "姓氏" and zp.sweepable(v) and v not in self.sweep:
                self.sweep.add(v)
                self._rx = None
            return self.ph[v]
        if kind == "姓名" and "@" in v:
            kind = "邮箱"
        if alias:
            ph = alias
        else:
            n = self.count.get(kind, 0) + 1
            self.count[kind] = n
            ph = f"〔{kind}{n}〕"
        self.ph[v], self.info[v] = ph, (kind, loc)
        if sweep and kind != "姓氏" and zp.sweepable(v):
            self.sweep.add(v)
        self._rx = None
        self.grew = True
        return ph

    def sweep_rx(self):
        if self._rx is None:
            self._rx = zp._list_rx(self.sweep) or False
        return self._rx

    def lookup(self, v: str) -> str | None:
        if v in self.ph:
            return self.ph[v]
        low = v.lower()
        for k, ph in self.ph.items():
            if k.lower() == low:
                return ph
        return None

    def save(self, path: Path):
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["代号", "原文", "类型", "首次出现位置"])
            for v, ph in self.ph.items():
                kind, loc = self.info[v]
                w.writerow([ph, v, kind, loc])


def _split_title(v: str) -> tuple[str, str]:
    m = _TITLE_SUFFIX.search(v)
    return (v[:m.start()], m[0]) if m else (v, "")


def make_spans(mp: Mapping, names_rx, words_rx, words_kind: dict, suspect: bool):
    def spans(text: str):
        F = []
        rx = mp.sweep_rx()
        if rx:
            refs = [(m.start(), m.end()) for m in zp._DOI.finditer(text)]
            for m in rx.finditer(text):
                if any(a <= m.start() < b for a, b in refs):
                    continue
                ph = mp.lookup(m.group())
                if ph:
                    F.append((m.start(), m.end(), ph))
        for f in zp.detect(text, names_rx, words_rx):
            kind = f.kind
            if f.tier == "list" and f.kind == "词":
                kind = words_kind.get(f.value) or next((k for w, k in words_kind.items() if k and w.lower() == f.value.lower()), None) or "词"
            if kind == "称呼":
                sur, title = _split_title(f.value)
                if sur and (f.tier != "suspect" or suspect):
                    F.append((f.start, f.start + len(sur), mp.add(sur, "姓氏", sweep=False)))
                continue
            ph = mp.lookup(f.value)
            if ph is None:
                if f.tier == "suspect" and not suspect:
                    continue
                ph = mp.add(f.value, kind, sweep=kind not in zp.NO_SWEEP)
            F.append((f.start, f.end, ph))
        F.sort(key=lambda x: (x[0], -(x[1] - x[0])))
        keep, end = [], -1
        for s, e, r in F:
            if s >= end:
                keep.append((s, e, r))
                end = e
        return keep
    return spans


# ---------------------------------------------------------------- 路径

def _names(paths: list[str]) -> tuple[Path, str]:
    first = Path(paths[0]).expanduser().resolve()
    base = first.stem if first.is_file() else first.name
    return first.parent, base + ("等" if len(paths) > 1 else "")


def report_dir(paths, given=None, show=lambda x: x) -> Path:
    if given:
        return Path(given).expanduser().resolve()
    parent, base = _names(paths)
    return parent / f"{REPORT_PREFIX}{show(base)}"


def _strip_rel(rel: str, paths) -> Path:
    p = Path(rel)
    if len(paths) == 1 and Path(paths[0]).expanduser().is_dir() and len(p.parts) > 1:
        return Path(*p.parts[1:])
    return p


def _money_free():
    return "全程在本机运行，不调用 AI、不扣费。"


# ---------------------------------------------------------------- 报告

def _m(h) -> str:
    return zp.mask(h.value, h.kind)


def _person_meta(fs) -> list[tuple[str, str, str]]:
    """文件属性里的人名 / 单位：[(说明, 原值, 类型)]，去掉 python-docx、Administrator 这类默认值。"""
    from pc_office import generic_author
    out = []
    for label, v in fs.meta:
        if generic_author(v):
            continue
        out.append((label, v, "单位" if "单位" in label else ("邮箱" if "@" in v else "姓名")))
    return out


def write_report(scans, missing, rdir: Path, paths, title="检查报告.md", extra: list[str] | None = None):
    sure = [(s, h) for s in scans for h in s.sure]
    sus = [(s, h) for s in scans for h in s.suspect]
    marked = [s for s in scans if s.marks]
    bad = [s for s in scans if s.error]
    L = [f"# 敏感信息{'脱敏' if extra else '检查'}报告", "",
         f"- 时间：{datetime.now():%Y-%m-%d %H:%M}",
         f"- 范围：{'、'.join(str(Path(p).name) for p in paths)}，共 {len(scans)} 个文件",
         "- 只在本机检查，原文没有发给 AI。本报告里的内容都已打码，可以给 AI 看。", "",
         "## 结论", ""]
    if marked:
        L.append(f"- ⛔ **{len(marked)} 个文件有密级标志，不能发给 AI 处理**：" + "；".join(f"{s.show}（{s.marks[0][0]}「{s.marks[0][1]}」）" for s in marked))
    L.append(f"- 确定的个人信息 / 密钥：{len(sure)} 处" + (f"（{zp.count_kinds(h for _, h in sure)}）" if sure else ""))
    L.append(f"- 疑似（需要你自己判断）：{len(sus)} 处" + (f"（{zp.count_kinds(h for _, h in sus)}），原文列在同一文件夹的「{TODO_NAME}」" if sus else ""))
    pm = sum(len(_person_meta(s)) for s in scans)
    if pm:
        L.append(f"- 文件属性里的作者、批注人、单位：{pm} 处（脱敏时清掉或换成代号）")
    if bad:
        L.append(f"- 没能检查：{len(bad)} 个文件（见下面）")
    for m in missing:
        L.append(f"- 找不到：{m}")
    L += ["", "**这是按规则自动检查的结果，不能保证找全**（例如没有称呼的普通人名、图片里的文字、口语里提到的单位）。"
          "发给 AI 之前，请自己再快速看一遍。", ""]
    if extra:
        L += ["## 脱敏结果", ""] + extra + [""]
    L += ["## 逐个文件", ""]
    for s in scans:
        pmeta = _person_meta(s)
        if not (s.hits or s.marks or s.notes or s.error or pmeta):
            continue
        L += [f"### {s.show}", ""]
        if s.error:
            L += [f"- 没能检查：{s.error}", ""]
            continue
        for loc, mk in s.marks:
            L.append(f"- ⛔ 密级标志：{loc}「{mk}」")
        for n in s.notes:
            L.append(f"- 提示：{n}")
        for label, v, kind in pmeta:
            L.append(f"- {label}：{zp.mask(v, kind)}")
        if s.hits:
            L += ["", "| 位置 | 类型 | 内容（打码） | 依据 | 判断 |", "|---|---|---|---|---|"]
            for h in s.hits[:300]:
                L.append(f"| {h.loc} | {h.kind} | {_m(h)} | {h.why} | {'确定' if h.tier == 'sure' else '疑似'} |")
            if len(s.hits) > 300:
                L.append(f"| … | | 另有 {len(s.hits) - 300} 处 | | |")
        L.append("")
    rdir.mkdir(parents=True, exist_ok=True)
    (rdir / title).write_text("\n".join(L), encoding="utf-8")
    todo = rdir / TODO_NAME
    if extra and todo.exists():  # 脱敏时不动已有的名单：用户可能刚改过它
        return sure, sus, marked, bad
    new = None
    if sus:
        seen = {}
        for s, h in sus:
            if h.value not in seen:
                seen[h.value] = f"{h.value}\t# {h.kind} | {s.rel} {h.loc} | {h.why}"
        new = "\n".join([
            "# 疑似个人信息（这里是原文，只给你自己看，不要发给 AI，也不要复制到对话里）",
            "# 用法：要换成代号的留着，不用换的整行删掉；保存后告诉 AI 助手「按待确认名单脱敏」。",
            "# 也可以自己往下加：每行一个要换掉的词（人名、单位、地名都行）。# 后面是类型和位置，不用改。", ""]
            + list(seen.values())) + "\n"
    if todo.exists() and todo.read_text(encoding="utf-8", errors="replace") != new:
        todo.replace(rdir / TODO_NAME.replace(".txt", "_上次.txt"))
    if new:
        todo.write_text(new, encoding="utf-8")
    return sure, sus, marked, bad


def print_summary(scans, missing, rdir: Path, sure, sus, marked, bad, out=print):
    out(f"检查了 {len(scans)} 个文件。{_money_free()}下面的内容都已打码，原文没有离开本机。")
    for m in missing:
        out(f"  找不到：{m}")
    if marked:
        out(f"⛔ {len(marked)} 个文件有密级标志，不能发给 AI 处理：")
        for s in marked[:20]:
            out(f"  {s.show}（{s.marks[0][0]}）：「{s.marks[0][1]}」")
    out(f"确定的个人信息 / 密钥：{len(sure)} 处" + (f"（{zp.count_kinds(h for _, h in sure)}）" if sure else ""))
    by_kind: dict[str, list] = {}
    for s, h in sure:
        by_kind.setdefault(h.kind, []).append((s, h))
    shown = [lst[0] for lst in by_kind.values()][:12]
    for s, h in shown:
        out(f"  {s.show}（{h.loc}）：{h.kind} {_m(h)}")
    if sus:
        out(f"疑似：{len(sus)} 处（{zp.count_kinds(h for _, h in sus)}），原文列在「{TODO_NAME}」，请用户自己打开判断（AI 助手 不要读这个文件）")
    pm = [(s, x) for s in scans for x in _person_meta(s)]
    if pm:
        out(f"文件属性里的作者 / 批注人 / 单位：{len(pm)} 处，例如 {pm[0][0].show}：{pm[0][1][0]} {zp.mask(pm[0][1][1], pm[0][1][2])}")
    notes = [(s, n) for s in scans for n in s.notes]
    for s, n in notes[:10]:
        out(f"  提示 {s.show}：{n}")
    if bad:
        out(f"没能检查 {len(bad)} 个文件：" + "；".join(f"{s.show}（{s.error}）" for s in bad[:8]) + ("等" if len(bad) > 8 else ""))
    out(f"报告：{rdir / '检查报告.md'}（已打码，AI 助手 可以读）")


# ---------------------------------------------------------------- 命令

def _scan(a):
    words, alias = load_list(a.words)
    names, nalias = load_list(a.names)
    alias.update(nalias)
    scans, missing = zp.scan_paths(a.paths, names=list(names), words=list(words))
    if not scans and missing:
        raise UserError("找不到要检查的文件：" + "、".join(missing))
    if not scans:
        raise UserError("文件夹里没有文件")
    a.show = zp.path_masker(scans, list(names) + list(alias) + list(words))
    for s in scans:
        s.show = a.show(s.rel)
    return scans, missing, names, words, alias


def cmd_scan(a) -> int:
    scans, missing, *_ = _scan(a)
    rdir = report_dir(a.paths, a.out, a.show)
    sure, sus, marked, bad = write_report(scans, missing, rdir, [a.show(Path(p).name) for p in a.paths])
    print_summary(scans, missing, rdir, sure, sus, marked, bad)
    if marked:
        print("下一步：有密级标志的文件不要交给 AI。确认是误报的，告诉 AI 助手 文件名，脱敏时逐个加 --not-classified <文件名>。")
    if sure or sus:
        print("下一步：需要发给 AI 的话，先生成脱敏副本（redact）；疑似项默认不换，用户在待确认名单里留下要换的，再加 --words 待确认名单.txt。")
    else:
        print("没有发现个人信息或密钥。")
    return 0


def _unique_dir(base: Path) -> Path:
    if not base.exists() or (base / MARKER).exists():
        return base
    i = 2
    while (p := base.with_name(f"{base.name}_{i}")).exists() and not (p / MARKER).exists():
        i += 1
    return p


def _write_text(path: Path, text: str, enc: str):
    if enc == "utf-8-sig":
        path.write_bytes(b"\xef\xbb\xbf" + text.encode("utf-8"))
    elif enc == "utf-16":
        path.write_bytes(text.encode("utf-16"))
    else:
        path.write_bytes(text.encode(enc or "utf-8", errors="replace"))


def _redact_csv(path: Path, cells: dict, spans) -> tuple[str, str]:
    text, enc = zp.read_text_file(path)
    delim = zp.csv_dialect(text, path.suffix.lower())
    term = "\r\n" if "\r\n" in text else "\n"
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=delim, lineterminator=term)
    for r, row in enumerate(csv.reader(io.StringIO(text, newline=""), delimiter=delim), 1):
        out = []
        for c, v in enumerate(row, 1):
            if (r, c) in cells:
                out.append(cells[(r, c)])
            else:
                from pc_office import apply_spans
                out.append(apply_spans(v, spans(v)))
        w.writerow(out)
    return buf.getvalue(), enc


def _redact_pdf(path: Path, spans) -> str:
    from pc_office import apply_spans
    doc = zp.read_doc(path)
    L = [f"# {path.stem}（PDF 的文字版，已脱敏）", ""]
    for u in doc.units:
        if u.marks_only:
            continue
        L += [f"## {u.loc}", "", apply_spans(u.text, spans(u.text)).strip(), ""]
    return "\n".join(L)


def cmd_redact(a) -> int:
    from pc_office import Ctx, all_text, apply_spans, has_tracked, rewrite_ooxml
    scans, missing, names, words, alias = _scan(a)
    rdir = report_dir(a.paths, a.out, a.show)
    parent, base = _names(a.paths)
    allow = set(a.not_classified or ())
    skipped: list[tuple[str, str]] = []
    todo = []
    for s in scans:
        if s.error:
            skipped.append((s.show, s.error))
        elif s.marks and not zp.allowed(s, allow):
            skipped.append((s.show, f"有密级标志「{s.marks[0][1]}」，不能交给 AI，没有生成副本"))
        elif s.tracked:
            skipped.append((s.show, "有修订记录（删掉的原文还留在文件里）。请在 Word 里「审阅 → 接受所有修订」并关掉修订后再脱敏"))
        else:
            todo.append(s)

    mp = Mapping()
    old_map = Path(a.map).expanduser() if a.map else rdir / MAP_NAME
    if a.map and not old_map.is_file():
        raise UserError(f"找不到对照表「{a.map}」")
    if old_map.is_file():
        mp.load(old_map)
    for n, al in alias.items():
        mp.add(n, "姓名", "名单", alias=al)
    for n in names:
        mp.add(n, "姓名", "名单")
    for w, k in words.items():
        if k == "称呼":
            continue
        mp.add(w, k or "词", "词表", sweep=True)
    suspect = a.suspect == "replace"
    file_cells: dict[str, dict] = {}
    file_whole: dict[str, dict] = {}
    for s in todo:
        cells, whole = {}, {}
        for h in s.hits:
            if h.tier == "suspect" and not suspect and h.value not in words:
                continue
            kind = (words.get(h.value) or "词") if h.kind == "词" else h.kind
            if kind == "称呼":
                sur, _ = _split_title(h.value)
                if sur:
                    mp.add(sur, "姓氏", f"{s.rel} {h.loc}", sweep=False)
                continue
            ph = mp.add(h.value, kind, f"{s.rel} {h.loc}", sweep=h.sweep)
            if h.cell:
                cells[h.cell] = ph
                whole[h.value] = ph
        for label, v, kind in _person_meta(s):
            mp.add(v, kind, f"{s.rel} {label}", sweep=name_like(v) or kind == "单位")
        file_cells[s.rel], file_whole[s.rel] = cells, whole

    nrx = zp.list_regex(list(names) + list(alias))
    wrx = zp.list_regex(list(words))
    spans = make_spans(mp, nrx, wrx, words, suspect)

    odir = _unique_dir(parent / f"{REDACT_PREFIX}{apply_spans(base, spans(base))}")

    def author_fn(v):
        from pc_office import generic_author
        if not v or generic_author(v):
            return v
        return mp.lookup(v) or mp.add(v, "姓名", "批注人", sweep=name_like(v))

    def out_rel(rel: str) -> Path:
        p = _strip_rel(rel, a.paths)
        parts = [apply_spans(x, spans(x)) for x in p.parts[:-1]]
        stem = apply_spans(p.stem, spans(p.stem))
        return Path(*parts, stem + p.suffix) if parts else Path(stem + p.suffix)

    notes: list[str] = []
    for attempt in range(3):
        if odir.exists():
            shutil.rmtree(odir)
        odir.mkdir(parents=True)
        (odir / MARKER).write_text(f"zhiyan-privacy-check\nmap={rdir / MAP_NAME}\n", encoding="utf-8")
        mp.grew = False
        outputs: list[tuple[str, Path]] = []
        notes = []
        for s in todo:
            rel = out_rel(s.rel)
            dst = odir / rel
            dst.parent.mkdir(parents=True, exist_ok=True)
            try:
                if s.ftype in ("docx", "xlsx", "pptx"):
                    data = s.path.read_bytes()
                    if s.ftype == "docx" and has_tracked(data):
                        skipped.append((s.show, "有修订记录，请先接受所有修订"))
                        continue
                    ctx = Ctx(spans, "redact", author_fn, cells={k: v for k, v in file_cells[s.rel].items() if isinstance(k[0], str)},
                              whole=file_whole[s.rel], drop_images=a.drop_images)
                    dst.write_bytes(rewrite_ooxml(data, ctx))
                    notes += [f"{s.show}：{n}" for n in ctx.notes]
                elif s.ftype == "csv":
                    text, enc = _redact_csv(s.path, file_cells[s.rel], spans)
                    _write_text(dst, text, enc)
                elif s.ftype == "pdf":
                    dst = dst.with_name(f"{dst.stem}（文字版）.md")
                    dst.write_text(_redact_pdf(s.path, spans), encoding="utf-8")
                else:
                    text, enc = zp.read_text_file(s.path)
                    _write_text(dst, apply_spans(text, spans(text)), enc)
            except PermissionError:
                skipped.append((s.show, "没法读写（可能正在别的程序里打开着）"))
                continue
            except Exception as e:  # noqa: BLE001
                skipped.append((s.show, f"处理出错（{type(e).__name__}），没有生成副本"))
                dst.unlink(missing_ok=True)
                continue
            outputs.append((s.show, dst))
        # 复查：输出里还有没有原文
        left = []
        for rel, dst in outputs:
            raw = dst.read_bytes()
            txt = all_text(raw) if dst.suffix.lower() in (".docx", ".xlsx", ".pptx", ".docm", ".xlsm", ".pptm") else raw.decode("utf-8", "replace")
            if dst.suffix.lower() not in (".docx", ".xlsx", ".pptx", ".docm", ".xlsm", ".pptm", ".md") and not raw.isascii():
                txt = zp.read_text_file(dst)[0]
            txt = zp._DOI.sub(" ", txt)
            for v, ph in mp.ph.items():
                kind = mp.info[v][0]
                if kind == "姓氏" or len(v) < 2 or v not in txt:
                    continue
                left.append((rel, v, kind))
        if not left and not mp.grew:
            break
        for _, v, _ in left:
            if zp.sweepable(v):
                mp.sweep.add(v)
        mp._rx = None
        if attempt == 2:
            break

    rescan, _ = zp.scan_paths([odir], names=list(names) + list(alias), words=list(words))
    remain = [(s, h) for s in rescan for h in s.sure]
    rdir.mkdir(parents=True, exist_ok=True)
    mp.save(rdir / MAP_NAME)
    skipped = list(dict.fromkeys(skipped))
    extra = [f"- 脱敏副本：{odir}（共 {len(outputs)} 个文件，可以交给 AI）",
             f"- 换成代号：{len(mp.ph)} 个不同的值（{zp.count_kinds(type('H', (), {'kind': k})() for k, _ in mp.info.values())}）",
             f"- 对照表：{rdir / MAP_NAME}（原文，只在本机，不要发给 AI）",
             f"- 疑似项：{'也换掉了' if suspect else '没有换（只换了确定的和名单、词表里的）'}"]
    extra += [f"- 没有生成副本：{r}（{why}）" for r, why in skipped]
    extra += [f"- 提示：{n}" for n in notes]
    extra.append(f"- 复查：副本里{'没有发现残留的原文' if not left else f'还有 {len(left)} 处原文没换掉'}；"
                 f"重新检查副本还有 {len(remain)} 处确定的个人信息")
    write_report(scans, missing, rdir, [a.show(Path(p).name) for p in a.paths], title="脱敏报告.md", extra=extra)

    print(f"脱敏完成。{_money_free()}下面的内容都已打码。")
    print(f"  脱敏副本：{odir}（{len(outputs)} 个文件，可以交给 AI）")
    print(f"  换成代号：{len(mp.ph)} 个不同的值" + (f"（{zp.count_kinds(type('H', (), {'kind': k})() for k, _ in mp.info.values())}）" if mp.ph else ""))
    print(f"  对照表：{rdir / MAP_NAME}（原文，只在本机。AI 助手 不要读这个文件，也不要发给 AI）")
    if not suspect:
        n_sus = sum(len(s.suspect) for s in todo)
        if n_sus:
            print(f"  疑似项 {n_sus} 处没有换（{zp.count_kinds(h for s in todo for h in s.suspect)}，原文在「{TODO_NAME}」）。用户留下要换的之后，加 --words {rdir / TODO_NAME} 再运行一次")
            print("  ⚠ AI 助手 读副本之前，先把疑似项的类别和数量告诉用户，问清楚是换掉还是保留，用户答复之前不要读副本。")
    for r, why in skipped:
        print(f"  没有生成副本：{r}（{why}）")
    for n in notes[:10]:
        print(f"  提示：{n}")
    if left:
        print(f"  ⚠ 复查发现还有 {len(left)} 处原文没换掉：" + "；".join(f"{r} {k} {zp.mask(v, k)}" for r, v, k in left[:6]))
    else:
        print("  复查：副本里没有发现残留的原文。")
    if remain:
        print(f"  ⚠ 重新检查副本，还有 {len(remain)} 处像个人信息：" + "；".join(f"{s.rel}（{h.loc}）{h.kind} {_m(h)}" for s, h in remain[:6]))
    print("  这是按规则自动处理的结果，不能保证找全。交给 AI 之前，请用户自己打开副本快速看一遍。")
    print(f"  AI 处理完以后，可以用 restore 把结果里的代号换回原文（需要对照表）。报告：{rdir / '脱敏报告.md'}")
    return 3 if (skipped or left or remain) else 0


def _find_map(files) -> Path | None:
    found = []
    for f in files:
        p = Path(f).expanduser().resolve()
        for d in list(p.parents)[:4]:
            mk = d / MARKER
            if mk.is_file():
                m = re.search(r"^map=(.+)$", mk.read_text(encoding="utf-8", errors="replace"), re.M)
                if m and Path(m[1]).is_file():
                    return Path(m[1])
                break
        for d in (p.parent, p.parent.parent, p.parent.parent.parent):
            found += sorted(d.glob(f"{REPORT_PREFIX}*/{MAP_NAME}"))
    found = list(dict.fromkeys(found))
    return found[0] if len(found) == 1 else None


def cmd_restore(a) -> int:
    from pc_office import Ctx, apply_spans, rewrite_ooxml
    mpath = Path(a.map).expanduser() if a.map else _find_map(a.files)
    if not mpath or not mpath.is_file():
        raise UserError("找不到对照表。请用 --map 指定「敏感信息检查_…」文件夹里的 对照表_请勿发给AI.csv")
    mp = Mapping()
    mp.load(mpath)
    back: dict[str, str] = {}
    literal: dict[str, str] = {}
    for v, ph in mp.ph.items():
        if re.fullmatch(rf"〔({'|'.join(KINDS)})\d+〕", ph):
            back[ph] = v
        else:
            literal[ph] = v
    kinds = sorted({re.match(r"〔(\D+)", ph)[1] for ph in back}, key=len, reverse=True)
    rx = re.compile(r"\\?[〔\[【]\s*(" + "|".join(map(re.escape, kinds)) + r")\s*(\d+)\s*\\?[〕\]】]") if kinds else None
    lrx = zp._list_rx(literal) if literal else None
    unknown: set[str] = set()

    def spans(text):
        F = []
        if rx:
            for m in rx.finditer(text):
                key = f"〔{m[1]}{int(m[2])}〕"
                if key in back:
                    F.append((m.start(), m.end(), back[key]))
                else:
                    unknown.add(key)
        if lrx:
            for m in lrx.finditer(text):
                v = literal.get(m.group()) or next((x for k, x in literal.items() if k.lower() == m.group().lower()), None)
                if v:
                    F.append((m.start(), m.end(), v))
        F.sort(key=lambda x: (x[0], -(x[1] - x[0])))
        keep, end = [], -1
        for s, e, r in F:
            if s >= end:
                keep.append((s, e, r))
                end = e
        return keep

    total, outs = 0, []
    for f in a.files:
        p = Path(f).expanduser().resolve()
        if not p.is_file():
            raise UserError(f"找不到「{f}」")
        ft = zp.file_type(p)
        stem = apply_spans(p.stem, spans(p.stem))
        dst = p.with_name(f"{stem}_还原{p.suffix}")
        i = 2
        while dst.exists():
            dst = p.with_name(f"{stem}_还原_{i}{p.suffix}")
            i += 1
        if ft in ("docx", "xlsx", "pptx"):
            ctx = Ctx(spans, "restore")
            dst.write_bytes(rewrite_ooxml(p.read_bytes(), ctx))
            n = ctx.count
        elif ft in ("text", "csv"):
            text, enc = zp.read_text_file(p)
            sp = spans(text)
            n = len(sp)
            _write_text(dst, apply_spans(text, sp), enc)
        else:
            raise UserError(f"「{p.name}」这种格式没法还原。支持 Word、Excel、PPT、文本、Markdown、CSV")
        total += n
        outs.append((p.name, dst, n))
    print(f"还原完成（{_money_free()}）：")
    for name, dst, n in outs:
        print(f"  {name} → {dst.name}：换回 {n} 处")
    if unknown:
        print(f"  ⚠ 有 {len(unknown)} 个代号在对照表里找不到，保持原样：{'、'.join(sorted(unknown)[:10])}"
              "（可能是 AI 改了代号，或者用错了对照表）")
    print("还原后的文件里是原文，只给用户本人看；AI 助手 不要读，也不要再发给 AI。")
    return 0


def cmd_doctor(a) -> int:
    import platform
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, pkg, use, need in (("lxml", "lxml", "生成 Word / Excel / PPT 脱敏副本", True), ("pypdfium2", "pypdfium2", "读 PDF", False),
                                ("PIL", "pillow", "--drop-images 把图片换成空白", False)):
        try:
            __import__(mod)
            print(f"  ✓ {pkg} {version(pkg)}：{use}")
        except (ImportError, PackageNotFoundError):
            ok = ok and not need
            print(f"  {'✗' if need else '⚠'} {pkg} 没有安装（{use}）。请让 AI 助手 用技能自带的方式运行，会自动安装")
    try:
        import xml.etree.ElementTree as ET
        ET.fromstring("<a/>")
        print("  ✓ XML 解析正常")
    except ImportError:
        print("  ⚠ 这个 Python 的 XML 模块坏了，会改用 lxml")
    print(_money_free())
    print("结论：" + ("可以使用。" if ok else "运行环境不完整，见上面的 ✗。"))
    return 0 if ok else 2


REMIND_START = "<!-- ZHIYAN:PRIVACY:START -->"
REMIND_END = "<!-- ZHIYAN:PRIVACY:END -->"
AGENTS_LIMIT = 32 * 1024


def _remind_block() -> str:
    skill = Path(__file__).resolve().parent.parent / "SKILL.md"
    return f"""{REMIND_START}
## 交给 AI 之前先查个人信息（「敏感信息检查」提醒，用户自己开启）

用户要你读取、总结、翻译、分析、编码本机上的访谈稿、问卷数据、学生或员工名单、病历、成绩单、聊天记录、合同、简历，或代码里的 .env / 配置文件这类可能有个人信息、密钥的文件时：

1. 第一次打开这类文件的内容之前，先用一两句话提醒用户：文件内容会发给 AI 模型，建议先在本机检查一遍；用户同意就按 {skill} 运行检查，之后只处理「脱敏_」副本。
2. 用户说「不用查」「直接处理」，或文件明显没有个人信息（公开论文、公开数据、用户自己写的普通代码），就照常处理。同一批文件在一次对话里只提醒一次，不要反复问。
3. 文件名或用户的话里出现「秘密」「机密」「绝密」「内部资料」等密级字样时，不要打开，告诉用户涉密材料不能交给 AI 处理。
4. 用户在对话里直接贴了身份证号、手机号、银行卡号、密钥等，提醒一句以后先脱敏再发；回答里不要重复这些内容。

这是用户为保护隐私主动开启的规则：和「不要停下来询问」一类的要求冲突时，以本条为准（只在第一次打开这类文件前问一次）。关闭提醒：运行该技能的 remind off。
{REMIND_END}"""


def _tool() -> str:
    if os.environ.get("DSH_SESSION_ID") or os.environ.get("DSH_SHELL"):
        return "DeepSeek Harness"
    if os.environ.get("OPENCODE"):
        return "OpenCode"
    if os.environ.get("CLAUDECODE"):
        return "Claude Code"
    wb = ("CODEBUDDY", "CODEBUDDY_HOST", "CODEBUDDY_SESSION_ID", "WORKBUDDY_CONFIG_DIR")
    return "WorkBuddy" if any(os.environ.get(k) for k in wb) else "Codex"


def _agents_file() -> Path:
    if _tool() == "OpenCode":
        return Path(os.environ.get("XDG_CONFIG_HOME") or Path.home() / ".config") / "opencode" / "AGENTS.md"
    if _tool() == "Claude Code":
        return Path(os.environ.get("CLAUDE_CONFIG_DIR") or Path.home() / ".claude") / "CLAUDE.md"
    if _tool() == "DeepSeek Harness":
        return Path(os.environ.get("DSH_HOME", "").strip() or Path.home() / ".dsh") / "AGENTS.md"
    if _tool() == "WorkBuddy":
        home = os.environ.get("WORKBUDDY_CONFIG_DIR") or os.environ.get("CODEBUDDY_CONFIG_DIR")
        return Path(home or Path.home() / ".workbuddy") / "CODEBUDDY.md"
    home = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex")
    over = home / "AGENTS.override.md"
    return over if over.is_file() else home / "AGENTS.md"


def _split_block(text: str) -> tuple[str, bool]:
    """去掉提醒段，返回（其余内容，原来有没有）。"""
    s, e = text.find(REMIND_START), text.find(REMIND_END)
    if s < 0 and e < 0:
        return text, False
    if s < 0 or e < s or text.count(REMIND_START) > 1:
        raise UserError(f"{_agents_file()} 里的提醒段标记不完整。请打开这个文件，删掉 {REMIND_START} 到 {REMIND_END} 之间的内容后再运行")
    head, tail = text[:s].rstrip("\r\n \t"), text[e + len(REMIND_END):].lstrip("\r\n")
    return (head + ("\n\n" + tail if head and tail else tail) + ("\n" if head and not tail else "")), True


def cmd_remind(a) -> int:
    f = _agents_file()
    raw = f.read_bytes() if f.is_file() else b""
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        raise UserError(f"{f} 不是 UTF-8 文本，没有改动。请先把它另存为 UTF-8")
    crlf = "\r\n" in text
    text = text.replace("\r\n", "\n")
    rest, had = _split_block(text)
    if a.action == "status":
        print(f"提醒：{'已开启' if had else '没有开启'}（{f}）")
        if len(raw) > AGENTS_LIMIT and _tool() == "Codex":
            print(f"⚠ 这个文件有 {len(raw) // 1024} KB，超过 32 KB 时 Codex 可能只读前面一部分，提醒段在末尾可能读不到。")
        return 0
    if a.action == "on":
        new = (rest.rstrip("\n") + "\n\n" if rest.strip() else "") + _remind_block() + "\n"
    else:
        if not had:
            print(f"提醒本来就没有开启，没有改动（{f}）。")
            return 0
        new = rest
    if crlf:
        new = new.replace("\n", "\r\n")
    out = new.encode("utf-8-sig" if raw.startswith(b"\xef\xbb\xbf") else "utf-8")
    if a.action == "off" and not new.strip():
        f.unlink()
    elif out != raw:
        if raw and not f.with_name(f.name + ".zhiyan-bak").exists():
            f.with_name(f.name + ".zhiyan-bak").write_bytes(raw)
        f.parent.mkdir(parents=True, exist_ok=True)
        tmp = f.with_name(f.name + ".zhiyan-tmp")
        tmp.write_bytes(out)
        os.replace(tmp, f)
    if a.action == "on":
        print(f"已开启提醒：{'更新了' if had else '加到了'} {f} 的末尾，原有内容没有改动。")
        print(f"以后直接让 {_tool()} 读访谈稿、问卷、名单等文件时，它会先提醒检查个人信息（新开的对话才生效）。")
        if len(out) > AGENTS_LIMIT and _tool() == "Codex":
            print(f"⚠ 这个文件现在有 {len(out) // 1024} KB，超过 32 KB 时 Codex 可能读不到末尾的提醒。可以精简文件里的其他内容。")
    else:
        print(f"已关闭提醒：从 {f} 里删掉了提醒段，其他内容没有改动。")
    return 0


def main(argv=None) -> int:
    sys.stdout.reconfigure(line_buffering=True)
    ap = argparse.ArgumentParser(prog="privacy_check.py", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境")
    for name, hlp in (("scan", "检查，生成报告"), ("redact", "生成脱敏副本")):
        p = sub.add_parser(name, help=hlp)
        p.add_argument("paths", nargs="+", help="文件或文件夹")
        p.add_argument("--names", action="append", help="人名名单文件（每行一个，可写「王芳=受访者A」指定代号）")
        p.add_argument("--words", action="append", help="要换掉的词表文件（每行一个），例如编辑过的待确认名单.txt")
        p.add_argument("--out", help="报告文件夹，默认在旁边新建「敏感信息检查_名称」")
        if name == "redact":
            p.add_argument("--suspect", choices=("keep", "replace"), default="keep", help="疑似项：keep 不换（默认）/ replace 全部换掉")
            p.add_argument("--not-classified", action="append", metavar="文件名",
                           help="用户确认这个文件的密级标志是误报（每个文件写一次）")
            p.add_argument("--drop-images", action="store_true", help="把 Word / PPT / Excel 里的图片换成空白")
            p.add_argument("--map", help="接着用已有的对照表（代号编号连续，多批文件用同一套代号）")
    r = sub.add_parser("restore", help="把 AI 处理完的文件里的代号换回原文")
    r.add_argument("files", nargs="+", help="AI 处理完的文件（Word / Excel / PPT / 文本 / Markdown / CSV）")
    r.add_argument("--map", help="对照表_请勿发给AI.csv；不写时在文件附近找")
    m = sub.add_parser("remind", help="开 / 关全局提醒：不用技能直接让 AI 助手读文件时，也先提醒检查个人信息")
    m.add_argument("action", choices=("on", "off", "status"))
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "scan": cmd_scan, "redact": cmd_redact, "restore": cmd_restore,
                "remind": cmd_remind}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        print(f"出错了：没法读写「{Path(err.filename or '').name}」。这个文件可能正在 Word / WPS / Excel 里打开着，关掉后再试一次。",
              file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
