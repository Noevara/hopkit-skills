"""考公职位表筛岗：拿官方职位表（国考、省考的 .xls / .xlsx / .csv）和考生条件逐个职位对一遍，
分成「可以报」「要核对」「不能报」，每个都写原因。只用程序，不调模型。

- 结论只来自职位表里写的字：写得清楚的（学历、学位、政治面貌、基层年限、性别、应届）程序直接判；
  专业写成「某某类」「相关专业」、备注里有程序看不全的限制、户籍写「本市」这类的，放进「要核对」，不替用户猜。
- 专业的参考意见（posts note）由 AI 写，只是参考，表里标「以招录机关解释为准」，不改程序的结论。
"""
from __future__ import annotations

import csv
import json
import re
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

RESULT_XLSX, RESULT_MD, MAJORS_JSON = "筛岗结果.xlsx", "筛岗说明.md", "待核对专业.json"
NOTES_MD = "专业参考意见.md"
EXTS = (".xls", ".xlsx", ".csv")
MAX_FILES, MAX_ROWS, MAX_MAJORS, HEAD_ROWS = 6, 60000, 80, 15
AI_COL = "AI 参考意见（以招录机关解释为准）"
VERDICTS = ("可能符合", "可能不符合", "说不准")
DISCLAIMER = ("程序只按职位表上写的字逐条对，招考公告里的通用条件（年龄、身体、不得报考的情形等）和备注里写法特别的条件可能没对上；"
              "能不能报以招考公告和招录机关的解释为准，报名前逐条看公告和备注，拿不准的打职位表里的咨询电话问。")

EDU = {"大专": 1, "本科": 2, "硕士研究生": 3, "博士研究生": 4}
EDU_ALIAS = {"专科": "大专", "高职": "大专", "大学本科": "本科", "硕士": "硕士研究生", "研究生": "硕士研究生", "博士": "博士研究生"}
LEVEL_NAME = {0: "高中或中专", 1: "大专", 2: "本科", 3: "硕士研究生", 4: "博士研究生"}
DEGREE = {"学士": 1, "硕士": 2, "博士": 3}
POLITICS = ("中共党员", "中共预备党员", "共青团员", "群众", "民主党派")
PROJECTS = {"大学生村官": r"村官", "特岗教师": r"特岗|特设岗位", "三支一扶": r"三支一扶", "西部计划": r"西部计划|志愿服务西部",
            "退役士兵": r"退役"}
CERTS = (("英语四级", r"英语四级|四级英语|大学英语四级|CET-?4|英语[^，。；]{0,6}四级"),
         ("英语六级", r"英语六级|六级英语|大学英语六级|CET-?6|英语[^，。；]{0,6}六级"),
         ("法律职业资格", r"法律职业资格|司法考试|法律资格"),
         ("注册会计师", r"注册会计师|CPA"),
         ("计算机二级", r"计算机(?:等级考试)?二级"),
         ("驾驶证", r"驾驶证|驾照|驾驶执照|机动车驾驶"),
         ("教师资格", r"教师资格"),
         ("普通话", r"普通话"))
CERT_OK = {"英语四级": r"英语[四六]级|[四六]级|CET-?[46]|专业英语[四八]级|专四|专八", "英语六级": r"英语六级|六级|CET-?6|专业英语[四八]级|专八"}

NONE = re.compile(r"^(?:不限|无|无要求|无限制|不作要求|不做要求|没有要求|否|/|—|-|——)?$")
EDU_TOK = re.compile(r"博士研究生|博士|硕士研究生|硕士|研究生|大学本科|本科|大专|专科|高职|高中|中专|中职|技校")
EDU_LV = {"博士研究生": 4, "博士": 4, "硕士研究生": 3, "硕士": 3, "研究生": 3, "大学本科": 2, "本科": 2, "大专": 1, "专科": 1,
          "高职": 1, "高中": 0, "中专": 0, "中职": 0, "技校": 0}
DEG_TOK = re.compile(r"学士|硕士|博士")
CN_NUM = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
LEVEL_SPLIT = re.compile(r"(博士研究生|硕士研究生|研究生|博士|硕士|大学本科|本科|大专|专科|高职)(?:学历)?(?:专业)?[:：]")
SENT = re.compile(r"[。；;\n]|(?<![\d.])\d{1,2}[、.．](?!\d)")
RESTRICT = re.compile(r"仅限|只限|限于|(?<![不无上下年期权])限(?![制定期额时速])|面向|定向")

# 表头 → 角色。按顺序认，先认到的算；major（专业）和 remark（备注）可以有好几列
ROLES = (
    ("project", ("服务基层项目",), ()),
    ("years", ("基层工作最低年限", "基层工作年限", "基层工作经历", "基层工作"), ()),
    ("politics", ("政治面貌",), ()),
    ("edudeg", ("学历学位",), ()),
    ("edu", ("学历",), ()),
    ("degree", ("学位",), ()),
    ("code", ("职位代码", "岗位代码", "职位编码", "岗位编码", "职位编号", "岗位编号", "职位号"), ()),
    ("count", ("招考人数", "招录人数", "录用人数", "招聘人数", "计划人数", "计划数", "人数"), ("比例",)),
    ("bureau", ("用人司局", "内设机构", "用人处室"), ()),
    ("unit", ("部门名称", "招录机关", "招考机关", "招考单位", "招录单位", "用人单位", "单位名称", "机关名称", "部门"), ("代码", "性质", "网站")),
    ("post", ("招考职位", "招录职位", "职位名称", "岗位名称"), ("代码", "编码", "简介", "属性", "分布")),
    ("place2", ("落户地点",), ()),
    ("place", ("工作地点", "工作地区", "招考地区", "招录地区", "所在地区", "地区", "地市", "区县"), ()),
    ("hukou", ("户籍", "户口", "生源"), ()),
    ("gender", ("性别",), ()),
    ("age", ("年龄",), ()),
    ("target", ("招考对象", "招录对象", "报考对象", "面向对象", "招考范围"), ()),
    ("phone", ("咨询电话",), ()),
    ("remark", ("备注", "其他条件", "其他要求", "其它条件", "其它要求", "其他资格条件", "资格条件", "报考条件", "职位要求", "任职条件",
                "其他", "其它"), ()),
)
SKIP_MAJOR = ("专业能力", "专业科目", "专业考试", "专业测试", "专业技术")
LEAD = (("unit", "部门/单位"), ("bureau", "用人司局"), ("post", "职位"), ("code", "职位代码"), ("count", "招考人数"),
        ("place", "工作地点"))


class PostError(Exception):
    pass


def norm(s) -> str:
    s = unicodedata.normalize("NFKC", "" if s is None else str(s))
    return re.sub(r"\s+", "", s)


def cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "是" if v else "否"
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else f"{v:g}"
    return str(v).replace("\r", "").strip()


def none(t: str) -> bool:
    return bool(NONE.match(t)) or t.startswith("不限") or t.startswith("无限制")


# ================================================================ 读职位表


def _sheets(path: Path):
    """每张工作表一个 (名字, 行列表)。"""
    ext = path.suffix.lower()
    if ext == ".xls":
        try:
            import xlrd
        except ImportError as e:
            raise PostError("缺少 xlrd，读不了 .xls：运行 doctor 看看，也可以在 Excel 里另存为 .xlsx") from e
        try:
            book = xlrd.open_workbook(str(path))
        except Exception as e:  # noqa: BLE001
            raise PostError(f"{path.name} 打不开（{type(e).__name__}），在 Excel 里另存为 .xlsx 再试") from e
        for sh in book.sheets():
            yield sh.name, ([cell(sh.cell_value(r, c)) for c in range(sh.ncols)] for r in range(sh.nrows))
    elif ext == ".xlsx":
        from openpyxl import load_workbook
        try:
            wb = load_workbook(str(path), read_only=True, data_only=True)
        except Exception as e:  # noqa: BLE001
            raise PostError(f"{path.name} 打不开（{type(e).__name__}），确认是 Excel 文件") from e
        for ws in wb.worksheets:
            yield ws.title, ([cell(v) for v in row] for row in ws.iter_rows(values_only=True))
    elif ext == ".csv":
        raw = path.read_bytes()
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise PostError(f"{path.name} 的编码认不出来，在 Excel 里另存为 .xlsx 再试")
        yield path.stem, (list(map(cell, r)) for r in csv.reader(text.splitlines()))
    else:
        raise PostError(f"{path.name} 不是职位表（要 .xls、.xlsx 或 .csv）")


def role_of(h: str):
    """表头 → (角色, 学历层次)。专业列的层次：研究生、本科、大专，没写是空。"""
    h = norm(h)
    if not h or len(h) > 40:
        return None, ""
    if "专业" in h and not any(x in h for x in SKIP_MAJOR) and not h.startswith("是否"):
        lv = "研究生" if re.search(r"研究生|硕士|博士", h) else "本科" if "本科" in h else "大专" if re.search(r"大专|专科|高职", h) else ""
        return "major", lv
    for role, keys, bad in ROLES:
        if any(k in h for k in keys) and not any(b in h for b in bad):
            if role == "edu" and "学位" in h:
                return "edudeg", ""
            return role, ""
    return None, ""


def _score(row: list[str]) -> int:
    roles = {role_of(c)[0] for c in row if c}
    roles.discard(None)
    return len(roles) if roles & {"edu", "edudeg", "major"} else 0


def find_header(rows: list[list[str]]):
    """前 HEAD_ROWS 行里认表头。返回 (表头, 数据开始的行号)；认不出返回 None。两行表头（上面一行是合并的大标题）拼起来。"""
    best, at = 0, -1
    for i, row in enumerate(rows[:HEAD_ROWS]):
        s = _score(row)
        if s > best:
            best, at = s, i
    if best < 3:
        return None
    head = list(rows[at])
    nxt = rows[at + 1] if at + 1 < len(rows) else []
    if nxt and sum(1 for c in nxt if role_of(c)[0]) >= 2 and sum(1 for c in nxt if len(norm(c)) > 40) == 0:
        merged, parent = [], ""
        for j in range(max(len(head), len(nxt))):
            top = head[j] if j < len(head) else ""
            low = nxt[j] if j < len(nxt) else ""
            parent = top or (parent if low else "")
            merged.append((parent + low) if low and parent != low else (top or low))
        return merged, at + 2
    return head, at + 1


def read_posts(paths: list[Path]) -> tuple[list[dict], list[str], list[str]]:
    """返回 (职位, 表头的并集（按出现先后）, 说明)。每个职位 {"_file", "_sheet", "_row", "cols": {表头: 值}, "roles": {角色: [(表头, 层次)]}}。"""
    posts, heads, notes = [], [], []
    for path in paths:
        got = 0
        for sname, it in _sheets(path):
            rows = []
            for k, r in enumerate(it):
                rows.append(r)
                if k >= MAX_ROWS:
                    break
            if not rows:
                continue
            found = find_header(rows)
            if not found:
                if any(any(c for c in r) for r in rows[:HEAD_ROWS]):
                    notes.append(f"{path.name}「{sname}」没认出职位表的表头（找不到学历、专业这些列），跳过了")
                continue
            head, start = found
            names, roles = [], defaultdict(list)
            for j, h in enumerate(head):
                name = norm(h) or f"第{j + 1}列"
                while name in names:
                    name += "_"
                names.append(name)
                role, lv = role_of(h)
                if role:
                    roles[role].append((name, lv))
            for name in names:
                if name not in heads and not name.startswith("第"):
                    heads.append(name)
            hset = [norm(h) for h in head]
            for k, r in enumerate(rows[start:], start=start + 1):
                if sum(1 for c in r if c) < 3 or [norm(c) for c in r[:len(hset)]] == hset:
                    continue
                cols = {names[j]: r[j] for j in range(min(len(names), len(r))) if r[j]}
                if not any(cols.get(n) for role in ("edu", "edudeg", "major", "post", "code") for n, _ in roles.get(role, [])):
                    continue
                posts.append({"_file": path.name, "_sheet": sname, "_row": k, "cols": cols, "roles": dict(roles)})
                got += 1
            if len(rows) > MAX_ROWS:
                notes.append(f"{path.name}「{sname}」超过 {MAX_ROWS} 行，后面的没读")
        if not got:
            notes.append(f"{path.name} 里没有读到职位")
    return posts, heads, notes


def val(p: dict, role: str, lv: str | None = None) -> str:
    return "；".join(p["cols"].get(n, "") for n, l in p["roles"].get(role, []) if (lv is None or l == lv) and p["cols"].get(n))


# ================================================================ 考生条件


def load_me(path: Path) -> dict:
    try:
        d = json.loads(Path(path).read_text(encoding="utf-8"))
    except FileNotFoundError as e:
        raise PostError(f"找不到考生条件文件：{Path(path).name}") from e
    except json.JSONDecodeError as e:
        raise PostError(f"考生条件文件不是合法的 JSON（第 {e.lineno} 行）") from e
    if not isinstance(d, dict):
        raise PostError("考生条件文件要是一个 JSON 对象")
    me: dict = {}
    edu = str(d.get("学历") or "").strip()
    edu = EDU_ALIAS.get(edu, edu)
    if edu not in EDU:
        raise PostError(f"「学历」要写 {'、'.join(EDU)} 之一")
    me["学历"], me["lv"] = edu, EDU[edu]
    deg = d.get("学位", True)
    if isinstance(deg, str):
        deg = deg.strip() not in ("无", "没有", "否", "没有学位", "")
    me["学位"] = (me["lv"] - 1 if me["lv"] >= 2 else 0) if deg else 0
    me["全日制"] = d.get("全日制", True) not in (False, "否", "不是", "非全日制")
    major = _major_name(d.get("专业"))
    if len(major[0]) < 2 and not major[1]:
        raise PostError("「专业」要写最高学历的专业名称（例如 计算机科学与技术），也可以带专业代码")
    me["专业"] = {("研究生" if me["lv"] >= 3 else "本科" if me["lv"] == 2 else "大专"): major}
    if me["lv"] >= 3 and d.get("本科专业"):
        me["专业"]["本科"] = _major_name(d.get("本科专业"))
    pol = str(d.get("政治面貌") or "群众").strip()
    if pol not in POLITICS:
        raise PostError(f"「政治面貌」要写 {'、'.join(POLITICS)} 之一")
    me["政治面貌"] = pol
    me["应届"] = d.get("应届") in (True, "是", "应届")
    try:
        me["基层年限"] = max(0.0, float(d.get("基层年限") or 0))
    except (TypeError, ValueError) as e:
        raise PostError("「基层年限」要写数字，没有写 0") from e
    pj = d.get("基层项目") or []
    pj = [pj] if isinstance(pj, str) else pj
    bad = [x for x in pj if x not in PROJECTS]
    if bad:
        raise PostError(f"「基层项目」只认 {'、'.join(PROJECTS)}，不认 {'、'.join(map(str, bad))}")
    me["基层项目"] = list(pj)
    g = str(d.get("性别") or "").strip()
    if g not in ("男", "女", ""):
        raise PostError("「性别」写 男 或 女")
    me["性别"] = g
    age = d.get("年龄")
    me["年龄"] = int(age) if isinstance(age, (int, float)) and not isinstance(age, bool) and 16 <= age <= 70 else None
    me["户籍"], me["生源地"] = norm(d.get("户籍")), norm(d.get("生源地"))
    me["证书"] = norm(d.get("证书"))
    area = d.get("地区") or []
    area = re.split(r"[、，,；;\s]+", area) if isinstance(area, str) else area
    me["地区"] = [norm(x) for x in area if len(norm(x)) >= 2][:20]
    return me


def _major_name(v) -> tuple[str, str]:
    """「计算机科学与技术（080901）」→ (计算机科学与技术, 080901)。"""
    t = norm(v)
    code = "".join(re.findall(r"\d{4,6}[A-Z]?", t)[:1])
    name = re.sub(r"[（(][^）)]*[）)]|\d{4,6}[A-Z]?|专业$", "", t).strip("，,、")
    return name, code


def me_lines(me: dict) -> list[str]:
    majors = "；".join(f"{k}：{v[0]}" + (f"（{v[1]}）" if v[1] else "") for k, v in me["专业"].items())
    out = [f"学历：{me['学历']}" + ("" if me["全日制"] else "（非全日制）") + ("，有对应学位" if me["学位"] else "，没有学位"),
           f"专业：{majors}", f"政治面貌：{me['政治面貌']}", f"应届：{'是' if me['应届'] else '不是'}",
           f"基层工作：{me['基层年限']:g} 年" + (f"，服务基层项目：{'、'.join(me['基层项目'])}" if me["基层项目"] else "")]
    extra = [f"性别：{me['性别']}" if me["性别"] else "", f"年龄：{me['年龄']} 周岁" if me["年龄"] else "",
             f"户籍：{me['户籍']}" if me["户籍"] else "", f"生源地：{me['生源地']}" if me["生源地"] else "",
             f"证书：{me['证书']}" if me["证书"] else "", f"只看地区：{'、'.join(me['地区'])}" if me["地区"] else ""]
    return out + [x for x in extra if x]


# ================================================================ 逐条对


def edu_rule(t: str) -> tuple[set, set] | None:
    """学历要求 → (肯定可以的层次, 要核对的层次)；看不懂返回 None。"""
    t = norm(t)
    if none(t):
        return set(range(5)), set()
    toks = [(m.start(), EDU_LV[m[0]], m[0]) for m in EDU_TOK.finditer(t)]
    if not toks:
        return None
    lvs = sorted({lv for _, lv, _ in toks})

    def grow(lv: int, word: str) -> set:
        return {3, 4} if word == "研究生" else {lv}
    if re.search(r"及以上|以上", t):
        return set(range(min(lvs), 5)), set()
    if re.search(r"及以下|以下", t):
        return set(range(0, max(lvs) + 1)), set()
    allowed = set().union(*(grow(lv, w) for _, lv, w in toks))
    if len(toks) == 1 and not re.search(r"仅限|只限|限", t):
        return allowed, set(range(max(allowed) + 1, 5))
    return allowed, set()


def check_edu(p: dict, me: dict) -> list:
    t = val(p, "edu") or val(p, "edudeg")
    if not t:
        return []
    out = []
    r = edu_rule(t)
    if r is None:
        out.append(("check", "学历", f"学历要求「{t}」程序看不懂"))
    elif me["lv"] in r[1]:
        out.append(("check", "学历", f"学历写的是「{t}」，没写「及以上」，{me['学历']}能不能报要问招录机关"))
    elif me["lv"] not in r[0]:
        out.append(("no", "学历", f"学历要求「{t}」，你是{me['学历']}"))
    if "全日制" in t and "非全日制" not in t and not me["全日制"]:
        out.append(("no", "全日制", f"学历要求「{t}」，你不是全日制"))
    return out


def check_degree(p: dict, me: dict) -> list:
    t = norm(val(p, "degree"))
    if not t and val(p, "edudeg"):
        t = norm(val(p, "edudeg"))
        if "学位" not in t:
            return []
    if not t or none(t):
        return []
    need = None
    if re.search(r"相应|相对应|对应", t):
        need = me["lv"] - 1 if me["lv"] >= 2 else 0
        if need and me["学位"] < need:
            return [("no", "学位", f"学位要求「{t}」，你没有对应的学位")]
        return []
    toks = [DEGREE[m] for m in DEG_TOK.findall(t)]
    if not toks:
        return [("check", "学位", f"学位要求「{t}」程序看不懂")] if "学位" in t else []
    if re.search(r"仅限|只限", t) and len(set(toks)) == 1:
        if me["学位"] != toks[0]:
            return [("no", "学位", f"学位要求「{t}」")]
        return []
    need = min(toks)
    if me["学位"] < need:
        return [("no", "学位", f"学位要求「{t}」，你" + ("没有学位" if not me["学位"] else f"的学位不够"))]
    return []


def _clean_tok(x: str) -> str:
    x = re.sub(r"[（(][^）)]*[）)]|\d{4,6}[A-Z]?|[\[\]【】\"“”'‘’]", "", x)
    return re.sub(r"(?:等相关专业|相关专业|等专业|专业)$", "", x).strip("，,。.、 ")


def _same(a: str, b: str) -> bool:
    f = lambda s: s.replace("和", "与").replace("及", "与")  # noqa: E731
    return bool(a) and f(a) == f(b)


def major_match(req: str, name: str, code: str) -> tuple[str, str]:
    """一段专业要求对一个专业 → (ok / no / check, 说明)。"""
    t = norm(req)
    if none(t):
        return "ok", ""
    codes = re.findall(r"(?<!\d)(\d{4,6})[A-Z]?(?!\d)", t)
    if code and code in codes:
        return "ok", ""
    if code and len(code) == 6 and code[:4] in [c for c in codes if len(c) == 4]:
        return "ok", f"专业代码 {code} 的前 4 位是 {code[:4]}，按代码归在这一类"
    toks = [_clean_tok(x) for x in re.split(r"[、，,；;/／|]|或(?!者)", t)]
    toks = [x for x in toks if x]
    if any(_same(x, name) for x in toks):
        return "ok", ""
    vague = [x for x in toks if x.endswith("类") or x.endswith("学科")] or \
        re.findall(r"[^、，,；;]{0,12}(?:相关专业|相近专业|等专业|一级学科|门类|方向)", t)
    near = [x for x in toks if len(x) >= 2 and len(name) >= 2 and (x in name or name in x)]
    if vague:
        return "check", f"专业要求写的是「{t[:80]}」，「{name}」算不算在里面以招录机关解释为准"
    if near:
        return "check", f"专业要求里有「{near[0]}」，和你的「{name}」名字接近但不一样，以招录机关解释为准"
    return "no", f"专业要求「{t[:80]}」里没有「{name}」"


def check_major(p: dict, me: dict) -> list:
    reqs = {lv: val(p, "major", lv) for lv in ("研究生", "本科", "大专", "")}
    reqs = {k: v for k, v in reqs.items() if v}
    if not reqs:
        return []
    if "" in reqs:  # 一列里分层写：「本科：…；研究生：…」
        parts = LEVEL_SPLIT.split(reqs.pop(""))
        if len(parts) > 1:
            for i in range(1, len(parts) - 1, 2):
                lv = "研究生" if re.search(r"研究生|硕士|博士", parts[i]) else "本科" if "本科" in parts[i] else "大专"
                reqs.setdefault(lv, parts[i + 1].strip("；;，, "))
            if parts[0].strip("；;，, "):
                reqs[""] = parts[0]
        else:
            reqs[""] = parts[0]
    top = "研究生" if me["lv"] >= 3 else "本科" if me["lv"] == 2 else "大专"
    name, code = me["专业"][top]
    req = reqs.get(top) or reqs.get("")
    if req is None:
        if all(none(norm(v)) for v in reqs.values()):
            return []
        low = me["专业"].get("本科")
        if top == "研究生" and low and reqs.get("本科"):
            st, why = major_match(reqs["本科"], *low)
            if st != "no":
                return [("check", "专业", f"专业只写了本科「{norm(reqs['本科'])[:60]}」，你的本科专业对得上；按研究生学历报能不能用本科专业，以招考公告为准",
                         None)]
        return [("check", "专业", f"专业要求只写了{'、'.join(k for k in reqs if k)}的，没写{top}的，以招录机关解释为准", None)]
    st, why = major_match(req, name, code)
    if st == "ok":
        return [("note", "专业", why, None)] if why else []
    if st == "no" and top == "研究生" and me["专业"].get("本科") and not reqs.get("研究生"):
        st2, _ = major_match(req, *me["专业"]["本科"])
        if st2 != "no":
            return [("check", "专业", f"专业要求「{norm(req)[:60]}」对得上你的本科专业、对不上研究生专业；按哪个学历的专业算，以招考公告为准", None)]
    return [(st, "专业", why, (norm(req)[:300], name, top) if st == "check" else None)]


def check_politics(t: str, me: dict, where: str = "政治面貌") -> list:
    t = norm(t)
    if not t or none(t):
        return []
    party = "党员" in t and "非党员" not in t
    league = "团员" in t
    mass = "群众" in t
    dem = "民主党派" in t or "无党派" in t
    if not (party or league or mass or dem):
        return [("check", "政治面貌", f"{where}「{t}」程序看不懂")]
    you = me["政治面貌"]
    if you == "中共党员" and party or you == "共青团员" and league or you == "群众" and mass or you == "民主党派" and dem:
        return []
    if you == "中共预备党员" and party:
        if "预备" in t:
            return []
        return [("check", "政治面貌", f"{where}要「{t}」，预备党员能不能报以招考简章为准")]
    return [("no", "政治面貌", f"{where}要「{t}」，你是{you}")]


def years_of(t: str, head: str = "") -> float | None:
    t = norm(t)
    if not t or none(t):
        return 0
    m = re.search(r"(\d+(?:\.\d+)?|[一二两三四五六七八九十])(?:年|周年)", t)
    if m:
        return float(m[1]) if m[1][0].isdigit() else float(CN_NUM[m[1]])
    if t in ("是", "要求", "需要", "有"):
        m = re.search(r"(\d+|[一二两三四五六七八九十])年", norm(head))
        if m:
            return float(m[1]) if m[1].isdigit() else float(CN_NUM[m[1]])
    return None


def check_years(p: dict, me: dict) -> list:
    out = []
    for name, _ in p["roles"].get("years", []):
        t = p["cols"].get(name, "")
        n = years_of(t, name)
        if n is None:
            out.append(("check", "基层年限", f"{name}「{t}」程序看不懂"))
        elif n > me["基层年限"]:
            out.append(("no", "基层年限", f"要 {n:g} 年以上基层工作经历，你填的是 {me['基层年限']:g} 年"))
    return out


def check_project(t: str, me: dict, where: str = "服务基层项目") -> list:
    t = norm(t)
    if not t or none(t):
        return []
    if any(re.search(PROJECTS[x], t) for x in me["基层项目"]):
        return []
    if any(re.search(v, t) for v in PROJECTS.values()) or "服务基层项目" in t:
        return [("no", "基层项目", f"{where}要「{t[:80]}」" + ("，你没填服务基层项目经历" if not me["基层项目"] else ""))]
    return [("check", "基层项目", f"{where}「{t[:80]}」程序看不懂")]


def _cores(t: str) -> list[str]:
    t = re.sub(r"(?:限|仅限|只限|要求|具有|为|的)", "", t)
    out = []
    for x in re.split(r"[、，,或和及/／]", t):
        x = re.sub(r"(?:常住户口|户籍|户口|生源|籍|人员|考生)+$", "", x)
        x = re.sub(r"(?:维吾尔自治区|壮族自治区|回族自治区|自治区|特别行政区|省|市|地区|自治州|州|盟|县|区|旗)$", "", x)
        if len(x) >= 2:
            out.append(x)
    return out


def check_place(t: str, me: dict, where: str) -> list:
    t = norm(t)
    if not t or none(t):
        return []
    if re.search(r"本市|本县|本省|本区|本地|本州|本盟|当地", t):
        return [("check", "户籍", f"{where}「{t[:60]}」，看清楚是哪个地方")]
    cores = _cores(t)
    if not cores:
        return [("check", "户籍", f"{where}「{t[:60]}」程序看不懂")]
    hk, sy = me["户籍"], me["生源地"]
    if not hk and not sy:
        return [("check", "户籍", f"{where}「{t[:60]}」，你没填户籍和生源地")]
    want_hk = re.search(r"户籍|户口", t) or not re.search(r"生源", t)
    want_sy = "生源" in t
    hit_hk = any(c in hk for c in cores) if hk else False
    hit_sy = any(c in sy for c in cores) if sy else False
    if (want_hk and hit_hk) or (want_sy and hit_sy):
        return []
    if hit_hk or hit_sy:
        return [("check", "户籍", f"{where}「{t[:60]}」，你的" + ("户籍" if hit_hk else "生源地") + "对得上，但要求的是另一种，以招考公告为准")]
    if (want_hk and not hk) or (want_sy and not sy):
        return [("check", "户籍", f"{where}「{t[:60]}」，你没填" + ("户籍" if want_hk and not hk else "生源地"))]
    return [("no", "户籍", f"{where}「{t[:60]}」")]


def check_gender(t: str, me: dict, where: str) -> list:
    t = norm(t)
    if not t or none(t) or not me["性别"]:
        return [] if not t or none(t) else [("check", "性别", f"{where}「{t[:40]}」，你没填性别")]
    hard = re.search(r"(?:仅限|只限|限于?|要求)(男|女)", t) or re.fullmatch(r"(男|女)性?", t)
    soft = re.search(r"适合(男|女)", t)
    if hard and hard[1] != me["性别"]:
        return [("no", "性别", f"{where}「{t[:40]}」")]
    if soft and soft[1] != me["性别"]:
        return [("check", "性别", f"{where}「{t[:40]}」，写的是「适合」，能不能报问招录机关")]
    return []


def check_age(t: str, me: dict, where: str) -> list:
    nums = [int(x) for x in re.findall(r"(\d{2})\s*周?岁(?:以下|及以下|以内)", t)]
    if not nums:
        return []
    top = max(nums) if me["lv"] >= 3 and re.search(r"硕士|博士|研究生", t) else min(nums)
    if me["年龄"] is None:
        return [("check", "年龄", f"{where}有年龄限制「{t[:60]}」，你没填年龄")]
    if me["年龄"] > top:
        return [("no", "年龄", f"{where}要 {top} 周岁以下，你填的是 {me['年龄']} 周岁")]
    if me["年龄"] == top:
        return [("check", "年龄", f"{where}要 {top} 周岁以下，你正好 {top} 周岁，按出生日期算，以招考公告为准")]
    return []


def check_fresh(t: str, me: dict, where: str) -> list:
    t = norm(t)
    if not t or re.search(r"不限应届|非应届|应届和社会|社会和应届|应届或社会|社会或应届|应届生和社会|不限", t):
        return []
    fresh = re.search(r"(?:应届|\d{4}届|择业期)", t) and (where != "备注" or RESTRICT.search(t) or re.search(r"招录|招考|报考", t))
    social = re.search(r"社会人员|社会在职|在职人员", t) and (where != "备注" or RESTRICT.search(t))
    if fresh and not me["应届"]:
        return [("no", "应届", f"{where}「{t[:60]}」，你不是应届")]
    if social and not fresh and me["应届"]:
        return [("check", "应届", f"{where}「{t[:60]}」，应届生能不能报以招考公告为准")]
    return []


def check_certs(sent: str, me: dict) -> tuple[list, bool]:
    """备注里的一句。返回 (结果, 这句话有没有被证书规则用掉)。"""
    out, used = [], False
    if "优先" in sent:
        return [], any(re.search(p, sent) for _, p in CERTS)
    for name, pat in CERTS:
        if not re.search(pat, sent):
            continue
        if name == "英语四级" and re.search(CERTS[1][1], sent):
            continue
        used = True
        have = me["证书"]
        if not have:
            out.append(("check", "证书", f"备注要{name}（「{sent[:50]}」），你没填证书"))
        elif not re.search(CERT_OK.get(name, pat), have):
            out.append(("no", "证书", f"备注要{name}（「{sent[:50]}」）"))
    return out, used


def check_remark(t: str, me: dict, where: str = "备注") -> list:
    out = []
    for s in SENT.split(norm(t)):
        if len(s) < 2:
            continue
        got, used = check_certs(s, me)
        out += got
        hit = used
        if re.search(r"党员|团员|政治面貌", s) and RESTRICT.search(s) or re.search(r"(?:要求|须为|须是|必须是)(?:中共)?(?:党员|团员)", s):
            out += check_politics(s, me, where)
            hit = True
        if re.search(r"户籍|户口|生源", s) and (RESTRICT.search(s) or re.search(r"要求|具有", s)):
            out += check_place(s, me, where)
            hit = True
        if re.search(r"男|女", s) and re.search(r"(?:仅限|只限|限于?|要求|适合)(?:男|女)", s):
            out += check_gender(s, me, where)
            hit = True
        if re.search(r"周?岁", s) and re.search(r"\d{2}\s*周?岁(?:以下|及以下|以内)", s):
            out += check_age(s, me, where)
            hit = True
        if re.search(r"应届|\d{4}届|择业期|社会人员|在职人员", s):
            got = check_fresh(s, me, where)
            out += got
            hit = hit or bool(got) or bool(RESTRICT.search(s))
        if re.search("|".join(PROJECTS.values()) + r"|服务基层项目", s) and RESTRICT.search(s):
            out += check_project(s, me, where)
            hit = True
        if re.search(r"全日制", s) and not re.search(r"非全日制", s) and RESTRICT.search(s) and not me["全日制"]:
            out.append(("no", "全日制", f"{where}「{s[:60]}」，你不是全日制"))
            hit = True
        if not hit and RESTRICT.search(s) and not re.search(r"最低服务|服务年限|服务期|不限", s):
            out.append(("check", "备注", f"{where}里有限制条件：「{s[:80]}」"))
    return out


def evaluate(p: dict, me: dict) -> list:
    """一个职位 → [(no / check / note, 类别, 说明, 专业核对的键)]。"""
    res = []

    def add(items):
        res.extend((x + (None,)) if len(x) == 3 else x for x in items)
    add(check_edu(p, me))
    add(check_degree(p, me))
    add(check_major(p, me))
    add(check_politics(val(p, "politics"), me))
    add(check_years(p, me))
    add(check_project(val(p, "project"), me))
    for name, _ in p["roles"].get("hukou", []):
        add(check_place(p["cols"].get(name, ""), me, name))
    for name, _ in p["roles"].get("gender", []):
        add(check_gender(p["cols"].get(name, ""), me, name))
    for name, _ in p["roles"].get("age", []):
        add(check_age(norm(p["cols"].get(name, "")), me, name))
    for name, _ in p["roles"].get("target", []):
        add(check_fresh(p["cols"].get(name, ""), me, name))
    for name, _ in p["roles"].get("remark", []):
        add(check_remark(p["cols"].get(name, ""), me, "备注" if "备注" in name else name))
    seen, out = set(), []
    for x in res:
        if (x[0], x[2]) not in seen:
            seen.add((x[0], x[2]))
            out.append(x)
    return out


def in_area(p: dict, me: dict) -> bool:
    if not me["地区"]:
        return True
    text = "".join(norm(val(p, r)) for r in ("place", "place2", "unit", "bureau", "post"))
    text += norm(p["_sheet"])
    return any(a in text for a in me["地区"])


# ================================================================ 写结果


def _widths(ws, widths: list[int]):
    from openpyxl.utils import get_column_letter
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _sheet(wb, title: str, head: list[str], rows: list[list], first_w: int = 0):
    from openpyxl.styles import Alignment, Font, PatternFill
    ws = wb.create_sheet(title)
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E8F5E9" if title == "可以报" else "FFF8E1" if title == "要核对" else "F3F4F6")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in rows:
        ws.append(r)
    ws.freeze_panes = "B2" if first_w else "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    widths = []
    for i, h in enumerate(head):
        if i == 0 and first_w:
            widths.append(first_w)
            continue
        longest = max([len(str(h))] + [len(str(r[i])) for r in rows[:300] if i < len(r) and r[i]])
        widths.append(min(max(8, longest * 1.6), 40))
    _widths(ws, widths)
    if first_w:
        for row in ws.iter_rows(min_row=2, max_col=1):
            row[0].alignment = Alignment(wrap_text=True, vertical="top")
    return ws


def _lead(p: dict) -> list[str]:
    return [val(p, role) for role, _ in LEAD]


def _cat_count(items: list[list]) -> Counter:
    c = Counter()
    for it in items:
        for cat in {x[1] for x in it}:
            c[cat] += 1
    return c


def cmd_screen(paths: list[str], me_path: str, out: str) -> int:
    files = [Path(x).expanduser() for x in paths]
    miss = [f.name for f in files if not f.is_file()]
    if miss:
        raise PostError(f"找不到职位表：{'、'.join(miss)}")
    if len(files) > MAX_FILES:
        raise PostError(f"一次最多 {MAX_FILES} 个职位表文件")
    me = load_me(Path(me_path).expanduser())
    posts, heads, notes = read_posts(files)
    if not posts:
        raise PostError("没有读到职位：确认传的是招考公告附的职位表（表头里有学历、专业这些列）" +
                        ("；" + "；".join(notes) if notes else ""))
    outd = Path(out).expanduser()
    outd.mkdir(parents=True, exist_ok=True)
    ok, chk, no, away = [], [], [], 0
    for p in posts:
        if not in_area(p, me):
            away += 1
            continue
        res = evaluate(p, me)
        if any(x[0] == "no" for x in res):
            no.append((p, [x for x in res if x[0] == "no"]))
        elif any(x[0] == "check" for x in res):
            chk.append((p, [x for x in res if x[0] == "check"]))
        else:
            ok.append((p, [x for x in res if x[0] == "note"]))
    keys = Counter(x[3] for _, it in chk for x in it if x[3])
    ids = {k: f"Z{i:02d}" for i, (k, _) in enumerate(keys.most_common(MAX_MAJORS), 1)}
    majors = [{"编号": ids[k], "要求": k[0], "你的专业": k[1], "层次": k[2], "职位数": n} for k, n in keys.most_common(MAX_MAJORS)]
    more = max(0, len(keys) - MAX_MAJORS)
    (outd / MAJORS_JSON).write_text(json.dumps({"专业": {k: v[0] for k, v in me["专业"].items()}, "条目": majors, "还有": more},
                                               ensure_ascii=False, indent=1), encoding="utf-8")
    lead_names = [n for _, n in LEAD]
    used = {n for p in posts for role, _ in LEAD for n, _ in p["roles"].get(role, [])}
    rest = [h for h in heads if h not in used]
    multi = len({(p["_file"], p["_sheet"]) for p in posts}) > 1

    def row(p):
        return ([f"{p['_sheet']}" if multi else ""] if multi else []) + _lead(p) + [p["cols"].get(h, "") for h in rest]
    base = (["工作表"] if multi else []) + lead_names + rest
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    _sheet(wb, "可以报", ["说明"] + base, [["；".join(x[2] for x in it)] + row(p) for p, it in ok], first_w=18)
    _sheet(wb, "要核对", ["要核对的地方", "专业核对编号"] + base,
           [["；".join(x[2] for x in it), "、".join(sorted({ids[x[3]] for x in it if x[3] in ids}))] + row(p) for p, it in chk], first_w=48)
    _sheet(wb, "不能报", ["不能报的原因"] + base, [["；".join(x[2] for x in it)] + row(p) for p, it in no], first_w=48)
    info = wb.create_sheet("说明")
    lines = [["考公职位表筛岗"], [""], ["你的条件"], *[[x] for x in me_lines(me)], [""],
             [f"可以报 {len(ok)} 个，要核对 {len(chk)} 个，不能报 {len(no)} 个" + (f"；不在你选的地区 {away} 个，没列" if away else "")],
             [""], [DISCLAIMER], ["「可以报」只表示职位表上写的条件你都对得上；「要核对」写了具体哪一条，拿不准的打职位表里的咨询电话问。"]]
    for x in lines:
        info.append(x)
    info.column_dimensions["A"].width = 120
    wb.save(outd / RESULT_XLSX)

    src = "、".join(f.name for f in files)
    md = ["# 考公职位表筛岗", "", "本文件由 exam_tool.py 生成，结论是程序按职位表的文字逐条对出来的，没有用 AI。", "",
          f"- 职位表：{src}，读到 {len(posts)} 个职位" + (f"（不在你选的地区 {away} 个，没列）" if away else ""),
          f"- 结果：**可以报 {len(ok)} 个**，要核对 {len(chk)} 个，不能报 {len(no)} 个", "", "## 你的条件", "",
          *[f"- {x}" for x in me_lines(me)], ""]
    if ok:
        md += [f"## 可以报的职位" + (f"（前 30 个，全部见 {RESULT_XLSX}）" if len(ok) > 30 else ""), ""]
        md += _md_table(["部门/单位", "职位", "职位代码", "招考人数", "工作地点"],
                        [[val(p, "unit") or p["_sheet"], val(p, "post"), val(p, "code"), val(p, "count"), val(p, "place")] for p, _ in ok[:30]])
        md.append("")
    if chk:
        md += ["## 要核对的", "", "按要核对的地方数（一个职位可能有几处）：", ""]
        md += [f"- {k}：{v} 个职位" for k, v in _cat_count([it for _, it in chk]).most_common()]
        if majors:
            md += ["", f"专业写成「某某类」「相关专业」或名字接近的，一共 {len(keys)} 种写法，列在 {MAJORS_JSON}；"
                   "能不能报以招录机关解释为准。"]
        md.append("")
    if no:
        md += ["## 不能报的主要原因", ""]
        md += [f"- {k}：{v} 个职位" for k, v in _cat_count([it for _, it in no]).most_common()]
        md.append("")
    if notes:
        md += ["## 没读的", "", *[f"- {x}" for x in notes], ""]
    md += ["## 文件", "", f"- {RESULT_XLSX}：可以报、要核对、不能报三张表，每个职位写了原因；表头可以筛选",
           f"- {MAJORS_JSON}：要核对的专业写法", "", DISCLAIMER, ""]
    (outd / RESULT_MD).write_text("\n".join(md), encoding="utf-8")
    print(f"筛岗：读到 {len(posts)} 个职位，可以报 {len(ok)} 个、要核对 {len(chk)} 个、不能报 {len(no)} 个"
          + (f"、不在所选地区 {away} 个" if away else "") + f"。写到 {outd}/：{RESULT_XLSX}、{RESULT_MD}")
    for x in notes:
        print(f"⚠ {x}")
    return 0


def _md_table(head, rows) -> list[str]:
    esc = lambda s: str(s).replace("|", "／").replace("\n", " ")  # noqa: E731
    return ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)] + ["| " + " | ".join(esc(c) for c in r) + " |" for r in rows]


# ================================================================ AI 的专业参考意见


def notes_check(d, majors: dict) -> list[tuple[str, str]]:
    """专业意见.json → [(位置, 问题)]，空表示通过。"""
    if not isinstance(d, dict) or not isinstance(d.get("意见"), list):
        return [("整体", "要是 {\"意见\": [...]} 这样的 JSON")]
    want = {m["编号"] for m in majors.get("条目") or []}
    bad, got = [], set()
    for i, x in enumerate(d["意见"], 1):
        pos = f"第 {i} 条"
        if not isinstance(x, dict):
            bad.append((pos, "要是对象"))
            continue
        k = str(x.get("编号") or "").strip()
        if k not in want:
            bad.append((pos, f"编号「{k}」在 {MAJORS_JSON} 里没有"))
        elif k in got:
            bad.append((pos, f"编号 {k} 写了两次"))
        else:
            got.add(k)
        at = k if k in want else pos  # 编号不对的也接着查判断和理由，一轮改完
        if str(x.get("判断") or "").strip() not in VERDICTS:
            bad.append((at, f"「判断」只能写 {'、'.join(VERDICTS)}"))
        why = str(x.get("理由") or "").strip()
        if not 4 <= len(why) <= 150:
            bad.append((at, "「理由」写一句话（150 字以内）"))
        if re.search(r"一定|肯定|保证|绝对|百分之百|放心报", why):
            bad.append((at, "理由里不能写「一定」「肯定」「保证」这类说死的话，只是参考意见"))
    miss = sorted(want - got)
    if miss:
        bad.append(("整体", f"这些编号没写：{'、'.join(miss)}"))
    return bad


def cmd_note(xlsx: str, majors_path: str, notes_path: str, out: str) -> int:
    from openpyxl import load_workbook
    xp, mp, np_ = Path(xlsx).expanduser(), Path(majors_path).expanduser(), Path(notes_path).expanduser()
    for f in (xp, mp, np_):
        if not f.is_file():
            raise PostError(f"找不到 {f.name}")
    majors = json.loads(mp.read_text(encoding="utf-8"))
    try:
        d = json.loads(np_.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        raise PostError(f"{np_.name} 不是合法的 JSON（第 {e.lineno} 行）") from e
    bad = notes_check(d, majors)
    outd = Path(out).expanduser()
    outd.mkdir(parents=True, exist_ok=True)
    if bad:
        lines = ["# 专业参考意见：要先改的", "", "有「✗ 必须改」的，没有生成；改好 专业意见.json 后原命令再跑一次。", "",
                 f"## ✗ 必须改（{len(bad)} 处）", "", "| 位置 | 问题 | 说明 | 怎么改 |", "|---|---|---|---|",
                 *[f"| {a} | {b} | | 按 {MAJORS_JSON} 的编号逐条写，判断只写 {'、'.join(VERDICTS)} |" for a, b in bad]]
        (outd / "核对清单.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
        for a, b in bad:
            print(f"✗ {a}：{b}")
        return 2
    by = {str(x["编号"]).strip(): x for x in d["意见"]}
    text = {k: f"{v['判断']}：{str(v['理由']).strip()}" for k, v in by.items()}
    wb = load_workbook(xp)
    if "要核对" not in wb.sheetnames:
        raise PostError(f"{xp.name} 里没有「要核对」表，要用筛岗生成的 {RESULT_XLSX}")
    ws = wb["要核对"]
    head = [c.value for c in ws[1]]
    if "专业核对编号" not in head:
        raise PostError(f"{xp.name} 的「要核对」表里没有「专业核对编号」列")
    ci = head.index("专业核对编号") + 1
    if AI_COL in head:
        ai = head.index(AI_COL) + 1
    else:
        ws.insert_cols(ci + 1)
        ai = ci + 1
        ws.cell(row=1, column=ai, value=AI_COL)
        from copy import copy
        ws.cell(row=1, column=ai)._style = copy(ws.cell(row=1, column=ci)._style)
        from openpyxl.utils import get_column_letter
        ws.column_dimensions[get_column_letter(ai)].width = 48
    count = Counter()
    for r in range(2, ws.max_row + 1):
        ks = [k for k in str(ws.cell(row=r, column=ci).value or "").split("、") if k]
        if ks:
            ws.cell(row=r, column=ai, value="；".join(text[k] for k in ks if k in text))
            for k in ks:
                count[by[k]["判断"]] += 1 if k in by else 0
    if "专业参考意见" in wb.sheetnames:
        del wb["专业参考意见"]
    rows = [[m["编号"], m["要求"], m["你的专业"], m["层次"], m["职位数"], by[m["编号"]]["判断"], by[m["编号"]]["理由"]]
            for m in majors.get("条目") or []]
    _sheet(wb, "专业参考意见", ["编号", "专业要求", "你的专业", "层次", "职位数", "AI 参考判断", "理由（以招录机关解释为准）"], rows)
    if ws.auto_filter.ref:
        ws.auto_filter.ref = ws.dimensions
    wb.save(outd / RESULT_XLSX)
    verdict = Counter(by[m["编号"]]["判断"] for m in majors.get("条目") or [])
    md = ["# 专业参考意见", "", "专业是不是在要求的范围里，下面是 AI 对照专业名称给的参考意见，**不是结论**；"
          "能不能报以招录机关的解释为准，拿不准的打职位表里的咨询电话问。程序的筛岗结论没有改。", "",
          f"一共 {len(rows)} 种写法：" + "、".join(f"{k} {verdict[k]} 种" for k in VERDICTS if verdict[k]), ""]
    md += _md_table(["编号", "专业要求", "你的专业", "职位数", "AI 参考", "理由"], [[r[0], r[1][:60], r[2], r[4], r[5], r[6]] for r in rows])
    if majors.get("还有"):
        md += ["", f"还有 {majors['还有']} 种写法没列，在「要核对」表里看。"]
    (outd / NOTES_MD).write_text("\n".join(md) + "\n", encoding="utf-8")
    (outd / "核对清单.md").unlink(missing_ok=True)
    print(f"专业参考意见：{len(rows)} 种写法，" + "、".join(f"{k} {verdict[k]}" for k in VERDICTS if verdict[k])
          + f"。写到 {outd}/：{RESULT_XLSX}（「要核对」表多了一列）、{NOTES_MD}")
    return 0
