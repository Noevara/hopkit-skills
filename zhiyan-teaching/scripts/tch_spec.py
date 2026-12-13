"""教学内容文件（JSON）：读取、整理、核对（学时、目标覆盖、重难点、习题答案、计算复算、公式）。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from tch_math import (FormulaError, Renderer, block_of, latex_runs, math_plain, matches, safe_eval, split_inline)

FAIL, WARN, ASK = "✗ 必须改", "⚠ 建议改", "需人工确认"
PLACEHOLDER = re.compile(r"【待[^】]*】")
TYPE_ALIASES = {"选择": "选择题", "单选": "选择题", "单选题": "选择题", "多选": "选择题", "多选题": "选择题",
                "填空": "填空题", "判断": "判断题", "计算": "计算题", "简答": "简答题", "证明": "证明题",
                "论述": "论述题", "分析": "分析题", "综合": "综合题", "编程": "编程题", "实验": "实验题"}
TYPE_ORDER = ["选择题", "判断题", "填空题", "简答题", "计算题", "证明题", "分析题", "综合题", "论述题", "实验题", "编程题"]
SLIDE_TYPES = ("objectives", "bullets", "formula", "example", "exercise", "table", "image", "two_column", "section", "summary")
TRUE_WORDS = {"对", "正确", "√", "✓", "T", "TRUE", "是", "✔"}
FALSE_WORDS = {"错", "错误", "×", "✗", "F", "FALSE", "否", "✘"}
BLANK = re.compile(r"_{3,}|＿{2,}|（\s*）|\(\s{0,3}\)")
LETTERS = "ABCDEFGH"


class SpecError(Exception):
    pass


@dataclass
class Finding:
    level: str
    kind: str
    where: str
    what: str
    fix: str


@dataclass
class Exercise:
    id: str
    type: str
    stem: str
    options: list[str] = field(default_factory=list)
    answer: str = ""
    blanks: list[str] = field(default_factory=list)
    solution: str = ""
    objectives: list[str] = field(default_factory=list)
    difficulty: str = ""
    score: float | None = None
    lesson: str = ""
    checks: list[dict] = field(default_factory=list)
    figure: str = ""
    multi: bool = False


@dataclass
class Stage:
    name: str
    minutes: float | None
    teacher: str = ""
    students: str = ""
    design: str = ""
    objectives: list[str] = field(default_factory=list)
    slides: list[dict] = field(default_factory=list)
    pages: list[int] = field(default_factory=list)


@dataclass
class Lesson:
    id: str
    title: str
    periods: float
    objectives: list[tuple[str, str]]
    key_points: list[str] = field(default_factory=list)
    difficult_points: list[str] = field(default_factory=list)
    methods: list[str] = field(default_factory=list)
    resources: list[str] = field(default_factory=list)
    process: list[Stage] = field(default_factory=list)
    homework: list[str] = field(default_factory=list)
    board: list[str] = field(default_factory=list)
    reflection: str = ""
    kind: str = ""
    analysis: str = ""
    no: int = 1


@dataclass
class Course:
    path: Path
    dir: Path
    course: str
    teacher: str = ""
    school: str = ""
    audience: str = ""
    semester: str = ""
    lesson_minutes: float = 45
    theme: str = "蓝"
    syllabus: dict | None = None
    lessons: list[Lesson] = field(default_factory=list)
    exercises: list[Exercise] = field(default_factory=list)

    def ex_by_id(self) -> dict[str, Exercise]:
        return {e.id: e for e in self.exercises}

    def resolve(self, p: str) -> Path:
        c = Path(p).expanduser()
        return c if c.is_absolute() else self.dir / c


# ---------------------------------------------------------------- 读取

def _list(v, where: str) -> list:
    if v is None or v == "":
        return []
    if isinstance(v, list):
        return v
    if isinstance(v, (str, int, float, dict)):
        return [v]
    raise SpecError(f"{where} 应该是列表")


def _strs(v, where: str) -> list[str]:
    out = []
    for x in _list(v, where):
        if isinstance(x, dict):
            raise SpecError(f"{where} 里每一项应该是一句话，现在是 {json.dumps(x, ensure_ascii=False)[:60]}")
        out.append(str(x).strip())
    return [x for x in out if x]


def _num(v, where: str, required=False) -> float | None:
    if v is None or v == "":
        if required:
            raise SpecError(f"缺少 {where}")
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*(?:分钟|min|分|学时|节|%|％)?\s*", str(v))
    if not m:
        raise SpecError(f"{where} 要写数字，现在是「{v}」")
    return float(m[1])


def load(path: Path) -> Course:
    try:
        raw = json.loads(path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        lines = path.read_text(encoding="utf-8-sig").splitlines()
        near = lines[e.lineno - 1].strip()[:60] if 0 < e.lineno <= len(lines) else ""
        raise SpecError(f"内容文件不是合法的 JSON：第 {e.lineno} 行第 {e.colno} 列（{e.msg}）。那一行是：{near}。"
                        "常见原因：少了逗号、多了逗号、引号没配对、公式里的反斜杠没写成两个（\\\\frac）") from None
    if not isinstance(raw, dict):
        raise SpecError("内容文件最外层应该是 { ... }")
    if not raw.get("course"):
        raise SpecError("缺少 course（课程名称）")
    c = Course(path=path, dir=path.parent, course=str(raw["course"]).strip(), teacher=str(raw.get("teacher") or ""),
               school=str(raw.get("school") or ""), audience=str(raw.get("audience") or ""),
               semester=str(raw.get("semester") or ""), theme=str(raw.get("theme") or "蓝"))
    c.lesson_minutes = _num(raw.get("lesson_minutes", 45), "lesson_minutes（每节课分钟数）") or 45
    if raw.get("syllabus") is not None:
        if not isinstance(raw["syllabus"], dict):
            raise SpecError("syllabus（教学大纲）应该是 { ... }")
        c.syllabus = raw["syllabus"]
    for i, L in enumerate(_list(raw.get("lessons"), "lessons"), 1):
        c.lessons.append(_lesson(L, i))
    ids = [L.id for L in c.lessons]
    dup = sorted({x for x in ids if ids.count(x) > 1})
    if dup:
        raise SpecError(f"lessons 里的 id 重复：{'、'.join(dup)}")
    for i, e in enumerate(_list(raw.get("exercises"), "exercises"), 1):
        c.exercises.append(_exercise(e, i, c))
    eids = [e.id for e in c.exercises]
    dup = sorted({x for x in eids if eids.count(x) > 1})
    if dup:
        raise SpecError(f"exercises 里的 id 重复：{'、'.join(dup)}")
    if not c.lessons and not c.syllabus and not c.exercises:
        raise SpecError("内容文件里没有 syllabus（大纲）、lessons（教案和课件）、exercises（习题）中的任何一项")
    return c


def _lesson(L, i: int) -> Lesson:
    where = f"第 {i} 讲"
    if not isinstance(L, dict):
        raise SpecError(f"{where} 应该写成 {{ \"title\": ..., ... }}")
    if not L.get("title"):
        raise SpecError(f"{where} 缺少 title（这一讲的题目）")
    where = f"第 {i} 讲「{L['title']}」"
    objs = []
    for k, o in enumerate(_list(L.get("objectives"), f"{where} 的 objectives"), 1):
        if isinstance(o, dict):
            if not o.get("text"):
                raise SpecError(f"{where} 的第 {k} 个教学目标缺少 text")
            objs.append((str(o.get("id") or f"O{k}"), str(o["text"])))
        else:
            objs.append((f"O{k}", str(o)))
    process = []
    for k, s in enumerate(_list(L.get("process"), f"{where} 的 process"), 1):
        if not isinstance(s, dict) or not s.get("stage"):
            raise SpecError(f"{where} 的第 {k} 个教学环节要写成 {{\"stage\": \"新课导入\", \"minutes\": 5, ...}}")
        slides = _list(s.get("slides"), f"{where}「{s['stage']}」的 slides")
        for j, sp in enumerate(slides, 1):
            if not isinstance(sp, dict) or sp.get("type") not in SLIDE_TYPES:
                t = sp.get("type") if isinstance(sp, dict) else sp
                raise SpecError(f"{where}「{s['stage']}」的第 {j} 页 type 不对：{t!r}。可用：{'、'.join(SLIDE_TYPES)}")
        process.append(Stage(name=str(s["stage"]), minutes=_num(s.get("minutes"), f"{where}「{s['stage']}」的 minutes"),
                             teacher=str(s.get("teacher") or ""), students=str(s.get("students") or ""),
                             design=str(s.get("design") or ""),
                             objectives=_strs(s.get("objectives"), f"{where}「{s['stage']}」的 objectives"),
                             slides=slides))
    periods = _num(L.get("periods"), f"{where} 的 periods（几节课）", required=True)
    return Lesson(id=str(L.get("id") or f"L{i}"), title=str(L["title"]), periods=periods, objectives=objs,
                  key_points=_strs(L.get("key_points"), f"{where} 的 key_points"),
                  difficult_points=_strs(L.get("difficult_points"), f"{where} 的 difficult_points"),
                  methods=_strs(L.get("methods"), f"{where} 的 methods"),
                  resources=_strs(L.get("resources"), f"{where} 的 resources"),
                  process=process, homework=_strs(L.get("homework"), f"{where} 的 homework"),
                  board=_strs(L.get("board"), f"{where} 的 board"), reflection=str(L.get("reflection") or ""),
                  kind=str(L.get("type") or ""), analysis=str(L.get("analysis") or ""), no=i)


def _exercise(e, i: int, c: Course) -> Exercise:
    where = f"第 {i} 道习题"
    if not isinstance(e, dict):
        raise SpecError(f"{where} 应该写成 {{\"id\": \"E1\", \"type\": \"选择\", \"stem\": ...}}")
    if not e.get("stem"):
        raise SpecError(f"{where}（{e.get('id', '')}）缺少 stem（题干）")
    t = str(e.get("type") or "").strip()
    typ = TYPE_ALIASES.get(t, t if t in TYPE_ORDER else "")
    if not typ:
        raise SpecError(f"{where} 的 type「{t}」不认识。可用：选择、判断、填空、简答、计算、证明、分析、综合、论述、实验、编程")
    ans = e.get("answer")
    blanks = []
    if isinstance(ans, list):
        blanks = [str(x).strip() for x in ans]
        ans = "；".join(blanks)
    elif typ == "填空题" and ans:
        blanks = [x.strip() for x in re.split(r"[；;|｜]", str(ans)) if x.strip()]
    checks = []
    for ck in _list(e.get("check"), f"{where} 的 check"):
        if isinstance(ck, str):
            ck = {"expr": ck}
        if not isinstance(ck, dict) or not ck.get("expr"):
            raise SpecError(f"{where} 的 check 要写成 {{\"expr\": \"9.8*sin(radians(30))\"}}")
        checks.append(ck)
    return Exercise(id=str(e.get("id") or f"E{i}"), type=typ, stem=str(e["stem"]),
                    options=[str(x) for x in _list(e.get("options"), f"{where} 的 options")],
                    answer=str(ans or "").strip(), blanks=blanks, solution=str(e.get("solution") or ""),
                    objectives=_strs(e.get("objectives"), f"{where} 的 objectives"),
                    difficulty=str(e.get("difficulty") or ""), score=_num(e.get("score"), f"{where} 的 score"),
                    lesson=str(e.get("lesson") or (c.lessons[0].id if len(c.lessons) == 1 else "")),
                    checks=checks, figure=str(e.get("figure") or ""), multi=t in ("多选", "多选题"))


# ---------------------------------------------------------------- 遍历文字

def lesson_texts(L: Lesson):
    w = f"{L.id}「{L.title}」"
    yield f"{w} 标题", L.title
    for oid, t in L.objectives:
        yield f"{w} 目标 {oid}", t
    for k in ("key_points", "difficult_points", "methods", "resources", "homework", "board"):
        for t in getattr(L, k):
            yield f"{w} {k}", t
    for s in L.process:
        sw = f"{w}「{s.name}」"
        for k in ("teacher", "students", "design"):
            yield f"{sw} {k}", getattr(s, k)
        for j, sp in enumerate(s.slides, 1):
            for t in slide_texts(sp):
                yield f"{sw} 第 {j} 张幻灯片", t


def slide_texts(sp: dict):
    def walk(v):
        if isinstance(v, str):
            yield v
        elif isinstance(v, list):
            for x in v:
                yield from walk(x)
        elif isinstance(v, dict):
            for k, x in v.items():
                if k not in ("type", "image", "figure", "exercises", "check", "reveal"):
                    yield from walk(x)
    yield from walk(sp)


def exercise_texts(e: Exercise):
    yield f"习题 {e.id} 题干", e.stem
    for k, o in enumerate(e.options):
        yield f"习题 {e.id} 选项 {LETTERS[k] if k < len(LETTERS) else k}", o
    yield f"习题 {e.id} 答案", e.answer
    yield f"习题 {e.id} 解析", e.solution


def syllabus_texts(S: dict):
    def walk(v, w):
        if isinstance(v, str):
            yield w, v
        elif isinstance(v, list):
            for x in v:
                yield from walk(x, w)
        elif isinstance(v, dict):
            for k, x in v.items():
                yield from walk(x, f"{w} {k}")
    yield from walk(S, "大纲")


def all_texts(c: Course):
    if c.syllabus:
        yield from syllabus_texts(c.syllabus)
    for L in c.lessons:
        yield from lesson_texts(L)
    for e in c.exercises:
        yield from exercise_texts(e)


# ---------------------------------------------------------------- 核对

def _bigrams(s: str) -> set[str]:
    s = re.sub(r"[^\w]|_", "", math_plain(s))
    return {s[i:i + 2] for i in range(len(s) - 1)} or ({s} if s else set())


def _covered(point: str, corpus: str) -> bool:
    bp = _bigrams(point)
    if not bp:
        return True
    plain = re.sub(r"[^\w]|_", "", math_plain(point))
    if plain and plain in re.sub(r"[^\w]|_", "", corpus):
        return True
    bc = _bigrams(corpus)
    return len(bp & bc) / len(bp) >= 0.6


def fmt_val(v: float) -> str:
    if v == 0:
        return "0"
    if abs(v) >= 1e5 or abs(v) < 1e-3:
        return f"{v:.4e}"
    return f"{v:.6g}"


@dataclass
class Report:
    findings: list[Finding] = field(default_factory=list)
    calc: list[dict] = field(default_factory=list)  # 计算复算明细
    coverage: list[dict] = field(default_factory=list)  # 目标覆盖
    timing: list[dict] = field(default_factory=list)  # 学时
    formulas: int = 0

    def add(self, *a):
        self.findings.append(Finding(*a))


def check(c: Course, renderer: Renderer) -> Report:
    R = Report()
    _check_formulas(c, renderer, R)
    for t_where, t in all_texts(c):
        if t and PLACEHOLDER.search(t):
            R.add(ASK, "还没填的内容", t_where, "、".join(PLACEHOLDER.findall(t)), "问老师补上；生成的文件里黄色高亮")
    if c.syllabus:
        _check_syllabus(c, R)
    exs = c.ex_by_id()
    for L in c.lessons:
        _check_lesson(c, L, exs, R)
    _check_exercises(c, R)
    return R


def _check_formulas(c: Course, renderer: Renderer, R: Report):
    for where, text in all_texts(c):
        if not text or "$" not in text:
            continue
        for t in text.split("\n"):
            if "$" in t:
                _check_formula_line(t, where, renderer, R)


def _check_formula_line(t: str, where: str, renderer: Renderer, R: Report):
    blk = block_of(t)
    try:
        if blk is not None:
            renderer.render(blk, 24)
            R.formulas += 1
        else:
            for kind, v in split_inline(t):
                if kind == "m":
                    latex_runs(v)
                    R.formulas += 1
            rest = "".join(v for k, v in split_inline(t) if k == "t").replace("\\$", "")
            if "$" in rest:
                R.add(FAIL, "公式没配对", where, f"「{t[:40]}」里的 $ 数量不成对",
                      "行内公式写成 $...$，单独一行的公式整行写成 $$...$$；真要写美元符号写成 \\$")
    except FormulaError as e:
        R.add(FAIL, "公式写法", where, f"{e}（{t[:50]}）", "按 references/spec_format.md 的「公式写法」改")


def _hours(v) -> float | None:
    if isinstance(v, dict):
        v = v.get("total", v.get("总学时"))
    try:
        return _num(v, "学时")
    except SpecError:
        return None


def _check_syllabus(c: Course, R: Report):
    S = c.syllabus
    cos = [str(o.get("id")) for o in S.get("objectives") or [] if isinstance(o, dict) and o.get("id")]
    if not S.get("objectives"):
        R.add(WARN, "大纲缺课程目标", "大纲", "没有写 objectives（课程目标）", "写 3～5 条课程目标，编号 CO1、CO2……")
    total = _hours(S.get("hours"))
    sched = S.get("schedule") or []
    if not sched:
        R.add(WARN, "大纲缺教学安排", "大纲", "没有写 schedule（教学内容与学时安排）", "按周或按章写教学内容和学时")
    hsum = 0.0
    taught, assessed = set(), set()
    for k, row in enumerate(sched, 1):
        if not isinstance(row, dict):
            raise SpecError(f"大纲 schedule 第 {k} 行要写成 {{\"topic\": ..., \"hours\": 2, ...}}")
        h = _num(row.get("hours"), f"大纲 schedule 第 {k} 行的 hours")
        if h is None:
            R.add(FAIL, "缺学时", f"大纲第 {k} 行「{row.get('topic', '')}」", "没写学时", "补上 hours")
        hsum += h or 0
        refs = _strs(row.get("objectives"), "schedule.objectives")
        taught |= set(refs)
        for r in refs:
            if cos and r not in cos:
                R.add(FAIL, "目标编号不存在", f"大纲第 {k} 行「{row.get('topic', '')}」", f"引用了 {r}，课程目标里没有",
                      f"改成 {'、'.join(cos)} 中的一个")
    if total is not None and sched and abs(hsum - total) > 1e-6:
        R.add(FAIL, "学时对不上", "大纲 教学安排", f"各行学时加起来是 {hsum:g}，总学时写的是 {total:g}",
              "改各行学时或总学时，让两者相等")
    if total is None and sched:
        R.add(WARN, "缺总学时", "大纲", f"没写 hours（总学时），各行加起来是 {hsum:g}", f"补上 \"hours\": {hsum:g}")
    asm = S.get("assessment") or []
    if not asm:
        R.add(WARN, "大纲缺考核方式", "大纲", "没有写 assessment（考核方式与成绩评定）", "写清楚平时、实验、期末各占多少")
    wsum = 0.0
    for k, a in enumerate(asm, 1):
        if not isinstance(a, dict):
            raise SpecError(f"大纲 assessment 第 {k} 项要写成 {{\"item\": \"期末考试\", \"weight\": 60, ...}}")
        w = _num(a.get("weight"), f"大纲 assessment 第 {k} 项的 weight")
        if w is None:
            R.add(FAIL, "缺占比", f"大纲考核「{a.get('item', '')}」", "没写 weight（占总评的百分比）", "补上，如 \"weight\": 30")
        wsum += w or 0
        refs = _strs(a.get("objectives"), "assessment.objectives")
        assessed |= set(refs)
        for r in refs:
            if cos and r not in cos:
                R.add(FAIL, "目标编号不存在", f"大纲考核「{a.get('item', '')}」", f"引用了 {r}，课程目标里没有",
                      f"改成 {'、'.join(cos)} 中的一个")
    if asm and abs(wsum - 100) > 1e-6:
        R.add(FAIL, "占比不是 100%", "大纲 考核方式", f"各项占比加起来是 {wsum:g}%", "调整各项占比，加起来等于 100")
    for co in cos:
        if sched and co not in taught:
            R.add(WARN, "目标没有教学内容支撑", f"大纲 {co}", "教学安排里没有哪一行标了这个目标",
                  "在对应的教学内容行的 objectives 里加上它")
        if asm and co not in assessed:
            R.add(WARN, "目标没有考核", f"大纲 {co}", "考核方式里没有哪一项考这个目标",
                  "在考核项的 objectives 里加上它（专业认证会查课程目标达成度）")
        R.coverage.append({"位置": "大纲", "目标": co, "教学": "✓" if co in taught else "✗",
                           "考核": "✓" if co in assessed else "✗"})


def _check_lesson(c: Course, L: Lesson, exs: dict[str, Exercise], R: Report):
    w = f"第 {L.no} 讲「{L.title}」"
    need = L.periods * c.lesson_minutes
    if not L.objectives:
        R.add(FAIL, "缺教学目标", w, "没有写 objectives", "写 2～4 条可检验的教学目标（如「能用……求出……」）")
    if not L.key_points:
        R.add(WARN, "缺教学重点", w, "没有写 key_points", "写 1～3 个重点")
    if not L.difficult_points:
        R.add(WARN, "缺教学难点", w, "没有写 difficult_points", "写 1～2 个难点")
    if not L.process:
        R.add(FAIL, "缺教学过程", w, "没有写 process（教学环节）", "按 导入—新授—练习—小结—布置作业 写各环节和分钟数")
        return
    run = 0.0
    for s in L.process:
        if s.minutes is None:
            R.add(FAIL, "缺时间", f"{w}「{s.name}」", "这个环节没写 minutes", "补上分钟数")
        run += s.minutes or 0
        R.timing.append({"讲": f"第 {L.no} 讲", "环节": s.name, "分钟": f"{s.minutes:g}" if s.minutes is not None else "没写",
                         "累计": f"{run:g}"})
        if not s.teacher:
            R.add(WARN, "缺教师活动", f"{w}「{s.name}」", "没写 teacher（教师做什么）", "写清楚这一环节老师讲什么、问什么、演示什么")
    if abs(run - need) > 1e-6:
        R.add(FAIL, "时间对不上", w, f"各环节加起来 {run:g} 分钟，{L.periods:g} 节课应为 {need:g} 分钟",
              f"调整各环节分钟数，加起来等于 {need:g}")
    oids = [o for o, _ in L.objectives]
    labeled = any(s.objectives for s in L.process)
    for s in L.process:
        for r in s.objectives:
            if r not in oids:
                R.add(FAIL, "目标编号不存在", f"{w}「{s.name}」", f"标了 {r}，这一讲的教学目标里没有",
                      f"改成 {'、'.join(oids) or '已有目标的编号'}")
    ex_of = {}
    for e in c.exercises:
        for r in e.objectives:
            lid, oid = (r.split(".", 1) if "." in r else (e.lesson, r))
            if lid == L.id:
                ex_of.setdefault(oid, []).append(e.id)
    for oid, text in L.objectives:
        stages = [s.name for s in L.process if oid in s.objectives]
        if labeled and not stages:
            R.add(FAIL, "目标没人教", f"{w} {oid}", f"「{math_plain(text)[:30]}」没有哪个教学环节对应",
                  "在讲这部分内容的环节 objectives 里加上它；确实这讲不教的，从目标里删掉")
        if c.exercises and not ex_of.get(oid):
            R.add(WARN, "目标没有习题检验", f"{w} {oid}", f"「{math_plain(text)[:30]}」没有习题对应",
                  "加一道检验这个目标的习题，或在已有习题的 objectives 里标上")
        R.coverage.append({"位置": f"第 {L.no} 讲", "目标": f"{oid} {math_plain(text)}",
                           "教学": "、".join(stages) or ("✗" if labeled else "未标"),
                           "考核": "、".join(ex_of.get(oid, [])) or "✗"})
    if not labeled:
        R.add(WARN, "环节没标目标", w, "各教学环节都没写 objectives，看不出哪个环节落实哪个目标",
              "在每个环节写 \"objectives\": [\"O1\"]")
    corpus = "\n".join(t for _, t in lesson_texts(L) if t)
    proc = "\n".join(t for wh, t in lesson_texts(L) if "「" in wh.split("」", 1)[-1] and t)
    for kind, pts in (("重点", L.key_points), ("难点", L.difficult_points)):
        for p in pts:
            if not _covered(p, proc or corpus):
                R.add(WARN, f"{kind}没有展开", f"{w} {kind}", f"「{math_plain(p)[:30]}」在教学过程和课件里没找到对应内容",
                      f"在讲{kind}的环节里写出怎么讲、怎么突破，课件上也要有")
    n_slides = sum(len(s.slides) for s in L.process)
    if n_slides == 0:
        R.add(WARN, "没有课件页", w, "各环节都没写 slides，只会生成封面", "给主要环节写课件页")
    elif n_slides > need * 0.8:
        R.add(WARN, "课件页太多", w, f"{need:g} 分钟 {n_slides} 页，平均不到 1.3 分钟一页", "合并要点，或把练习放到课后")
    for s in L.process:
        for j, sp in enumerate(s.slides, 1):
            if sp["type"] == "exercise":
                ids = _strs(sp.get("exercises"), "exercises")
                if not ids:
                    R.add(FAIL, "练习页没有题", f"{w}「{s.name}」第 {j} 张", "exercise 页要写 exercises: [\"E1\"]", "写上习题编号")
                for x in ids:
                    if x not in exs:
                        R.add(FAIL, "习题编号不存在", f"{w}「{s.name}」第 {j} 张", f"引用了习题 {x}，exercises 里没有",
                              f"改成已有的编号（{'、'.join(list(exs)[:8])}）" if exs else "先在 exercises 里写这道题")
            if sp["type"] == "example":
                _check_example(sp, f"{w}「{s.name}」第 {j} 张（例题）", R)
            if sp["type"] in ("image",) or sp.get("figure"):
                img = sp.get("image") or sp.get("figure")
                if not img or not c.resolve(str(img)).exists():
                    R.add(FAIL, "图片找不到", f"{w}「{s.name}」第 {j} 张", f"图片「{img}」不存在",
                          "检查路径（相对内容文件所在文件夹）")
    for h in L.homework:
        if h in exs:
            continue
        for x in re.findall(r"\b([A-Z]{1,3}\d+(?:-\d+)?)\b", h):
            if exs and x not in exs and re.fullmatch(r"E\d+", x):
                R.add(WARN, "作业里的题号不存在", f"{w} 作业", f"提到 {x}，exercises 里没有", "核对题号")


def _check_example(sp: dict, where: str, R: Report):
    ans = str(sp.get("answer") or "")
    if not sp.get("problem"):
        R.add(FAIL, "例题没有题目", where, "example 页要写 problem（题目）", "补上题目")
    if not sp.get("steps") and not ans:
        R.add(WARN, "例题没有解答", where, "没写 steps（解题步骤）和 answer", "写出解题步骤")
    for ck in _list(sp.get("check"), "check"):
        ck = {"expr": ck} if isinstance(ck, str) else ck
        _calc(ck, ans or " ".join(map(str, _list(sp.get("steps"), "steps"))), where, R)


def _calc(ck: dict, answer: str, where: str, R: Report):
    expr = str(ck.get("expr"))
    try:
        v = safe_eval(expr)
    except (ValueError, OverflowError, TypeError) as e:
        R.add(FAIL, "复算算式有误", where, str(e), "check.expr 只写纯数字算式，如 2*9.8*sin(radians(30))")
        R.calc.append({"位置": where, "算式": expr, "复算": "算不出", "答案": answer, "结论": "✗"})
        return
    ok = matches(v, answer)
    R.calc.append({"位置": where, "算式": expr, "复算": fmt_val(v), "答案": math_plain(answer), "结论": "✓ 一致" if ok else "✗ 对不上"})
    if not ok:
        R.add(FAIL, "答案算错了", where, f"按 {expr} 算出 {fmt_val(v)}，答案里没有这个数（{math_plain(answer)[:40]}）",
              "重新算一遍：答案错了改答案；算式写错了改 check.expr")


def _check_exercises(c: Course, R: Report):
    lids = {L.id for L in c.lessons}
    single = []
    for e in c.exercises:
        w = f"习题 {e.id}"
        if not e.answer:
            R.add(FAIL, "缺答案", w, "没写 answer", "补上答案")
        if e.type == "选择题":
            n = len(e.options)
            if n < 2 or n > len(LETTERS):
                R.add(FAIL, "选项数不对", w, f"有 {n} 个选项", "选择题写 2～6 个 options")
            letters = re.sub(r"[\s、,，;；和及]", "", e.answer.upper())
            if e.answer and (not re.fullmatch(f"[{LETTERS[:max(n, 1)]}]+", letters)):
                R.add(FAIL, "选择题答案不对", w, f"答案「{e.answer}」不是 {LETTERS[0]}～{LETTERS[max(n, 1) - 1]} 中的字母",
                      "答案只写选项字母，多选写 BD")
            elif len(letters) > 1 and not e.multi:
                R.add(ASK, "多选题", w, f"答案是 {letters}，题型写的是单选", "多选题请把 type 写成「多选」，题干注明「多选」")
            elif len(letters) == 1:
                single.append(letters)
            for k, o in enumerate(e.options):
                if re.match(rf"^\s*[{LETTERS}]\s*[.．、:：)]", o):
                    R.add(WARN, "选项里多了字母", f"{w} 选项 {k + 1}", f"「{o[:20]}」开头已经有字母，生成时还会再加一个",
                          "options 里只写选项内容，不写 A. B.")
                    break
        elif e.type == "判断题":
            if e.answer and e.answer.upper().rstrip("。") not in TRUE_WORDS | FALSE_WORDS:
                R.add(FAIL, "判断题答案不对", w, f"答案「{e.answer}」", "判断题答案写「对」或「错」")
        elif e.type == "填空题":
            n = len(BLANK.findall(e.stem))
            if n == 0:
                R.add(FAIL, "填空题没有空", w, "题干里没有 ____ 或（ ）", "在要填的地方写 ____（至少三个下划线）")
            elif e.answer and n != len(e.blanks):
                R.add(FAIL, "空和答案数量不一致", w, f"题干有 {n} 个空，答案有 {len(e.blanks)} 个",
                      "答案按顺序写成列表，如 [\"9.8\", \"竖直向下\"]")
        if e.type in ("计算题", "证明题", "综合题", "分析题") and not e.solution:
            R.add(WARN, "缺解析", w, "没写 solution（解题过程）", "写出主要步骤，学生拿到答案才知道怎么做")
        for ck in e.checks:
            _calc(ck, e.answer, w, R)
        if e.type == "计算题" and not e.checks and re.search(r"\d", e.answer):
            R.add(ASK, "答案没复算", w, "计算题没写 check，程序没法替你复算答案", "写 check.expr（数字算式），程序会核对答案里的数")
        if c.lessons and len(c.lessons) > 1 and not e.lesson and any("." not in r for r in e.objectives):
            R.add(WARN, "看不出是哪一讲的", w, "有好几讲，这道题没写 lesson", "写 \"lesson\": \"L1\"，或目标写成 L1.O2")
        if e.lesson and lids and e.lesson not in lids:
            R.add(FAIL, "讲次不存在", w, f"lesson 写的是 {e.lesson}", f"改成 {'、'.join(sorted(lids))} 中的一个")
        for r in e.objectives:
            lid, oid = (r.split(".", 1) if "." in r else (e.lesson, r))
            L = next((x for x in c.lessons if x.id == lid), None)
            if L and oid not in [o for o, _ in L.objectives]:
                R.add(FAIL, "目标编号不存在", w, f"对应目标 {r}，第 {L.no} 讲没有这个目标", "核对目标编号")
        if e.figure and not c.resolve(e.figure).exists():
            R.add(FAIL, "图片找不到", w, f"图片「{e.figure}」不存在", "检查路径（相对内容文件所在文件夹）")
    if len(single) >= 4:
        top = max(set(single), key=single.count)
        if single.count(top) == len(single):
            R.add(WARN, "答案全是同一个字母", "选择题", f"{len(single)} 道单选答案都是 {top}", "调整选项顺序，让答案分散")
        elif single.count(top) / len(single) > 0.6:
            R.add(WARN, "答案过于集中", "选择题", f"{len(single)} 道单选里 {single.count(top)} 道答案是 {top}", "调整选项顺序")
    scored = [e for e in c.exercises if e.score is not None]
    if scored and len(scored) != len(c.exercises):
        miss = [e.id for e in c.exercises if e.score is None]
        R.add(WARN, "分值不全", "习题", f"{'、'.join(miss[:6])} 没写 score", "要么都写分值，要么都不写")


def judge_word(ans: str) -> str:
    a = ans.upper().rstrip("。")
    return "对" if a in TRUE_WORDS else "错" if a in FALSE_WORDS else ans


def choice_letters(ans: str) -> str:
    return re.sub(r"[\s、,，;；和及]", "", ans.upper())
