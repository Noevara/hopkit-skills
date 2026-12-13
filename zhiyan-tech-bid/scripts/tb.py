"""技术标·投标响应编制：把招标文件里的评分表（Excel / CSV）拆成一条条评分项，
映射到技术标章节，标出必须响应还是可选、我方响应状态、缺的证据材料，算出分值结构和
得分风险，出《响应表.xlsx》和《技术标骨架.docx》。全部本机跑，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 技能目录：打包后 hk_route.py 在 scripts/ 里，hk.ROOT 就是技能目录；
# 开发时 hk_route 在 ../_common 里，hk.ROOT 会指到上一级，这里纠回来（只影响本进程）。
SKILL_DIR = Path(__file__).resolve().parent.parent
if not (hk.ROOT / "references" / "routes.json").exists() and \
        (SKILL_DIR / "references" / "routes.json").exists():
    hk.ROOT = SKILL_DIR

TOTAL = 100.0             # 评分表满分，一般是 100
DEFAULT_WORDS = 20000     # 技术标骨架默认按全篇 2 万字分配
MAX_ROWS = 5000           # 超过这么多行的表基本不是评分表

# ---------- 表头别名 ----------
# 按这个顺序抢列：前面的键优先。同一个词可能被两个键认（比如「评分标准」），
# 表格里另有「评分项」列时它归「要求」，没有「评分项」列时它归「评分项」。
ALIASES = {
    "item": ("评分项", "评审因素", "评分标准", "评分因素", "评审内容", "评分内容",
             "评分细则", "评标因素", "评分点", "评审项", "评分条目"),
    "score": ("分值", "权重", "满分", "标准分", "评分值", "最高分", "分值权重", "分数"),
    "require": ("要求", "说明", "评分说明", "评审要求", "具体要求", "评分标准", "评分要点",
                "评审标准", "招标要求", "响应要求"),
    "chapter": ("章节", "对应章节", "所属章节", "技术方案章节", "对应条文", "对应章", "标书章节"),
    "response": ("响应", "我方响应", "响应情况", "应答", "响应内容", "应答情况", "响应说明"),
    "evidence": ("证据", "证明材料", "证明文件", "佐证材料", "支撑材料", "响应材料", "附件"),
    "owner": ("负责人", "责任人", "编制人", "牵头人", "编写人", "对接人"),
}
KEYS = ("item", "score", "require", "chapter", "response", "evidence", "owner")
LABEL = {"item": "评分项", "score": "分值", "require": "要求/评分标准", "chapter": "对应章节",
         "response": "我方响应", "evidence": "证明材料", "owner": "负责人"}
TOTAL_RE = re.compile(r"^(合计|小计|总计|总分|分值合计|评分合计|总得分|满分合计)$")

# ---------- 章节 ----------
# (章节名, 认这一章的关键词)。顺序就是从技术标常见的章节顺序，先命中先用。
CHAPTERS = [
    ("投标资格与资信证明", ("资格", "资质", "营业执照", "法人", "信用", "社保", "纳税", "证书", "认证", "财务")),
    ("项目理解与需求分析", ("需求", "理解", "现状", "调研", "背景", "痛点", "目标", "业务", "范围")),
    ("技术方案与技术路线", ("技术方案", "技术路线", "架构", "设计", "实现", "功能", "技术指标",
                            "参数", "系统", "平台", "算法", "接口", "数据库", "性能", "部署")),
    ("实施计划与进度安排", ("进度", "工期", "里程碑", "交付", "排期", "节点", "实施周期",
                            "实施计划", "进度计划", "总计划", "项目计划", "施工组织", "倒排")),
    ("项目组织与人员配置", ("团队", "人员", "项目经理", "组织", "分工", "配置", "简历", "岗位", "驻场人员")),
    ("质量保证与验收", ("质量", "质控", "保证", "验收", "测试", "抽检", "监理", "合格率")),
    ("安全与保密管理", ("保密", "等保", "信息安全", "权限", "加密", "数据安全", "安全生产", "安全" )),
    ("售后服务与运维保障", ("售后", "运维", "响应时间", "热线", "驻场", "维保", "巡检", "故障", "服务")),
    ("培训方案", ("培训", "交底", "操作手册", "课程", "教学", "上机")),
    ("类似业绩与案例", ("业绩", "案例", "类似项目", "合同", "经验", "标杆", "业绩证明")),
    ("风险与应急", ("风险", "应急", "预案", "备份", "容灾", "突发")),
    ("价格与商务响应", ("报价", "价格", "费用", "折扣", "付款", "商务", "结算", "预算")),
    ("其他承诺与增值服务", ("承诺", "增值", "附加", "赠送", "本地化", "创新", "优惠", "奖励")),
]
CHAPTER_ORDER = {c: i for i, (c, _) in enumerate(CHAPTERS)}

# 每章要写什么（写进骨架 Word 的「写作要点」）
CHAPTER_TIPS = {
    "投标资格与资信证明": ["营业执照、资质证书、体系认证按招标文件要求逐项对应，一项一张表",
                           "证书扫描件要清晰、在有效期内，过期的先换证",
                           "信用记录、无重大违法记录声明、社保纳税证明备齐"],
    "项目理解与需求分析": ["先复述招标人的业务现状和痛点，证明读懂了标书",
                           "把招标文件的需求条目做成对照表，一条一条回应",
                           "写清本项目的边界：做什么、不做什么、依赖谁配合"],
    "技术方案与技术路线": ["先给总体架构图，再按模块展开，图和文字要对得上",
                           "每条技术指标写「要求值—我方值—怎么做到—怎么证明」",
                           "关键技术点给选型理由和同类项目验证，别只堆名词"],
    "实施计划与进度安排": ["按里程碑排进度，标出关键路径和甲方配合节点",
                           "工期要能倒排回招标要求的交付时间，留出缓冲",
                           "人力投入曲线和进度表对齐，不能只有甘特图没有人"],
    "项目组织与人员配置": ["项目经理和核心成员的证书、同类项目经历要能对上评分要求",
                           "写清组织架构、岗位职责、驻场安排和人员稳定性承诺",
                           "附简历、证书、社保证明，人员表里的名字要和证明材料一致"],
    "质量保证与验收": ["写质量管理体系（ISO9001 等）和本项目的过程控制点",
                       "验收标准直接抄招标文件的验收条款，再补我方更严的内控标准",
                       "给出测试方案、缺陷处理和验收流程，谁签字谁确认写清楚"],
    "安全与保密管理": ["数据分级、权限控制、加密传输、日志审计逐项写",
                       "签保密协议、出保密管理制度，涉及等保的写清级别和测评安排",
                       "人员保密承诺和离场交接也要写，评标时最容易被追问"],
    "售后服务与运维保障": ["响应时间、到场时间、修复时间给具体数字，别写「及时」",
                           "写清服务方式（热线/远程/驻场）、服务窗口、升级机制",
                           "备品备件、巡检频次、服务期满后的延续方案一起写"],
    "培训方案": ["分角色培训（管理员/业务人员/领导），分别给课时和内容",
                 "写清培训方式、教材、考核和培训后答疑安排",
                 "附培训计划表和讲师简历，能加分的别漏"],
    "类似业绩与案例": ["业绩要和本项目同类，写清项目名称、金额、时间、甲方、联系人",
                       "附合同关键页和验收证明，敏感信息可遮盖但要能看出是真的",
                       "每个案例写一段「和本项目像在哪、我们解决了什么」"],
    "风险与应急": ["列项目风险清单：识别、影响、概率、应对措施、责任人",
                   "写应急预案和演练安排，关键系统要有回退方案",
                   "把甲方关心的「出问题怎么办」正面回答掉"],
    "价格与商务响应": ["逐条响应商务条款，偏离的写清偏离说明",
                       "报价口径、税费、付款方式、有效期和招标文件对齐",
                       "优惠和折扣写成可核对的数字，别写「面议」"],
    "其他承诺与增值服务": ["承诺要可执行、可考核，别写空话",
                           "增值服务写清免费范围和期限，避免后期扯皮",
                           "和评分标准逐条对应，承诺了就要做得到"],
}
FALLBACK_CHAPTER = ""     # 认不出章节的放这里
FALLBACK_LABEL = "附录：待归类评分项"

MUST_WORDS = ("实质性", "★", "▲", "必须", "须", "不得偏离", "不允许负偏离", "否决", "废标",
              "无效投标", "强制", "必备", "不许", "关键条款", "不予受理")
QUAL_WORDS = ("资格", "资质", "营业执照", "法人", "信用", "社保", "纳税", "财务")

RESP_NO = ("不响应", "不满足", "不符合", "不参与", "放弃", "无法提供", "否", "×", "✘",
           "no", "none", "不提供")
RESP_WAIT = ("待补", "待定", "待确认", "部分", "进行中", "筹备", "未完成", "不全", "缺",
             "准备中", "待提供", "待完善")
RESP_OK = ("已响应", "已应答", "响应", "满足", "符合", "已提供", "已准备", "完成", "√", "✓",
           "✔", "有", "是", "yes")

RISK_FATAL = "废标风险"
RISK_LOSE = "丢分风险"
RISK_EVID = "证据待补"
RISK_DROP = "主动放弃"


# ---------- 数字、日期容错 ----------

def _txt(v):
    """单元格转文字：去掉首尾空白，整数不带 .0。"""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).replace("　", " ").strip()


def _clean(v):
    """全角转半角、去空格、去千分位逗号，方便认数字。"""
    s = unicodedata.normalize("NFKC", _txt(v))
    return re.sub(r"[\s,，]", "", s)


def looks_like_date(s):
    """像不像日期：2026-05-01 / 2026/5/1 / 2026.5.1 / 2026年5月1日 / 2026年5月。"""
    t = _clean(s)
    return bool(re.fullmatch(r"\d{4}[-/.年]\d{1,2}([-/.月]\d{1,2}日?)?日?", t)
                or re.fullmatch(r"\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", t))


def parse_amount(v):
    """金额容错：500 / 500元 / 12.5万 / 12.5万元 / ¥1,200。
    返回 (数值或 None, 中文提示或 None)；认不出就返回 None 并说清楚，不猜。"""
    if v is None:
        return None, None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v), None
    s = _clean(v)
    if s in ("", "-", "—", "–", "/", "无", "待定"):
        return None, None
    if looks_like_date(s):
        return None, f"「{_txt(v)}」是日期，不是金额"
    s = s.replace("¥", "").replace("￥", "")
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)(万元|万|元|块|圆)?", s)
    if not m:
        return None, f"「{_txt(v)}」认不出是多少钱，写成数字（可带万、元）"
    n = float(m.group(1))
    unit = m.group(2) or ""
    if unit in ("万元", "万"):
        return n * 10000.0, "万元换算"
    return n, None


def parse_score(v):
    """分值容错：15 / 15分 / 10% / 10-15分 / 10/100 / 0.3。
    返回 (数值或 None, 中文提示或 None)。认不出的只给提示，不猜数。"""
    if v is None:
        return None, None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v), None
    s = _clean(v)
    if s == "不占分":
        return 0.0, "「不占分」按 0 分算"
    if s in ("", "-", "—", "–", "/", "无", "待定"):
        return None, (None if s == "" else
                      f"这里是「{_txt(v)}」，如果是不计分请写 0，不然补上分值")
    if looks_like_date(s):
        return None, f"「{_txt(v)}」是日期，不是分值"
    if "万" in s or "元" in s:
        amt, _ = parse_amount(v)
        return None, (f"「{_txt(v)}」像是金额（{amt:,.0f}），不是分值" if amt is not None
                      else f"「{_txt(v)}」像是金额，不是分值")
    m = re.fullmatch(r"(\d+(?:\.\d+)?)%", s)
    if m:
        n = float(m.group(1))
        return n, f"「{_txt(v)}」按百分制折算成 {_fmt(n, 2).rstrip('0').rstrip('.')} 分"
    m = re.fullmatch(r"(\d+(?:\.\d+)?)/(\d+(?:\.\d+)?)", s)
    if m and float(m.group(2)) > 0:
        n, base = float(m.group(1)), _fmt(m.group(2))
        return n, f"「{_txt(v)}」按 {base} 分制折算成 {_fmt(n, 2).rstrip('0').rstrip('.')} 分"
    t = s.replace("分", "").replace("值", "")
    m = re.fullmatch(r"(\d+(?:\.\d+)?)[-~～—–至](\d+(?:\.\d+)?)", t)
    if m:
        return float(m.group(2)), f"「{_txt(v)}」是区间分值，按上限 {_fmt(m.group(2))} 分算"
    m = re.fullmatch(r"(\d+(?:\.\d+)?)", t)
    if m:
        return float(m.group(1)), None
    return None, f"「{_txt(v)}」认不出是几分，改成数字（如 15 或 15分）"


def _fmt(x, nd=0):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


# ---------- 读表、认表头 ----------

def _nh(s):
    """表头归一：去括号里的单位、全角空格、冒号、星号。"""
    t = re.sub(r"[（(][^）)]*[）)]", "", _txt(s))
    t = unicodedata.normalize("NFKC", t)
    return re.sub(r"[\s:：*＊]", "", t)


def _match_cols(cells):
    """一行表头 → {键: 列号}。精确命中优先，其次开头命中，最后结尾命中；一列只归一个键。"""
    cand = []
    for ki, key in enumerate(KEYS):
        for j, c in enumerate(cells):
            if not c:
                continue
            for n in ALIASES[key]:
                if c == n:
                    cand.append((3, ki, key, j))
                    break
                if c.startswith(n):
                    cand.append((2, ki, key, j))
                    break
                if c.endswith(n):
                    cand.append((1, ki, key, j))
                    break
    cand.sort(key=lambda x: (-x[0], x[1], x[2]))
    cols, used = {}, set()
    for _, _, key, j in cand:
        if key in cols or j in used:
            continue
        cols[key] = j
        used.add(j)
    return cols


def read_grid(f):
    """把 Excel / CSV 读成 [{name, rows}]，每个工作表一项。"""
    if f.suffix.lower() == ".csv":
        text = hk.read_text(f)
        rows = [list(r) for r in csv.reader(io.StringIO(text))]
        return [{"name": f.name, "rows": rows}]
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。支持 .xlsx 和 .csv，老的 .xls 请先另存为 .xlsx")
    try:
        out = [{"name": ws.title, "rows": [list(r) for r in ws.iter_rows(values_only=True)]}
               for ws in wb.worksheets]
    finally:
        wb.close()
    return out


def load_table(f):
    """读评分表：前 5 行里找表头，数据行从表头下一行开始。"""
    for g in read_grid(f):
        rows = g["rows"]
        while rows and not any(_txt(v) for v in rows[-1]):
            rows.pop()
        if not rows:
            continue
        if len(rows) > MAX_ROWS:
            raise hk.UserError(f"{g['name']} 有 {len(rows)} 行，不像评分表；如果确实是，先拆成小表")
        best = None
        for i in range(min(5, len(rows))):
            cols = _match_cols([_nh(v) for v in rows[i]])
            if "item" not in cols or len(cols) < 2:
                continue
            weight = len(cols) * 10 + (5 if "score" in cols else 0)
            if best is None or weight > best[0]:
                best = (weight, i, cols)
        if best is None:
            continue
        _, hi, cols = best
        if hi + 1 >= len(rows):
            raise hk.UserError(f"工作表「{g['name']}」第 {hi + 1} 行是表头，下面没有数据行："
                               f"先把评分项和分值填进去")

        def cell(r, key):
            j = cols.get(key)
            return r[j] if j is not None and j < len(r) else None

        out, stated, skipped = [], None, []
        for ri in range(hi + 1, len(rows)):
            r = rows[ri]
            if not any(_txt(v) for v in r):
                continue
            item = _txt(cell(r, "item"))
            if TOTAL_RE.match(re.sub(r"[\s:：]", "", item)):
                stated, _ = parse_score(cell(r, "score"))
                continue
            rest = (_txt(cell(r, "require")), _txt(cell(r, "response")),
                    _txt(cell(r, "evidence")), _txt(cell(r, "owner")))
            if not _txt(cell(r, "score")) and item and not any(rest):
                skipped.append({"rowno": ri + 1, "item": item})
                continue     # 分组标题、填表说明这类没有分值的行
            score, note = parse_score(cell(r, "score"))
            out.append({
                "rowno": ri + 1, "item": item, "score": score, "score_note": note,
                "require": _txt(cell(r, "require")), "chapter_raw": _txt(cell(r, "chapter")),
                "response": _txt(cell(r, "response")), "evidence": _txt(cell(r, "evidence")),
                "owner": _txt(cell(r, "owner")),
            })
        if not out:
            raise hk.UserError(f"{g['name']} 里没读到评分项：表头下面要有评分项和分值")
        return {"file": f, "sheet": g["name"], "header_row": hi + 1, "cols": cols,
                "rows": out, "stated_total": stated, "skipped": skipped}
    raise hk.UserError(
        f"{f.name} 里没认出评分表表头：前 5 行要有一行写着「评分项」（或评审因素 / 评分因素）和「分值」"
        f"（或权重 / 满分）。加个标题行、表头别的写法都能认，但这两列必须有")


# ---------- 判断 ----------

def is_must(r):
    """必须响应（硬性门槛）：★▲、实质性条款、否决项、资格类。"""
    text = r["item"] + " " + r["require"]
    if any(w in text for w in MUST_WORDS):
        return True
    return any(w in r["item"] for w in QUAL_WORDS)


def infer_chapter(item, require):
    """按关键词猜章节，猜不出返回空串（不硬塞）。先看评分项，再看评分标准。"""
    for name, words in CHAPTERS:
        if any(w in item for w in words):
            return name
    for name, words in CHAPTERS:
        if any(w in require for w in words):
            return name
    return FALLBACK_CHAPTER


def resp_status(v):
    """我方响应状态：已响应 / 待补 / 不响应。没有填就按待补算。"""
    s = _clean(v).lower()
    if not s:
        return "待补"
    if "无负偏离" in s or "无偏离" in s:
        return "已响应"
    if any(k in s for k in RESP_NO):
        return "不响应"
    if any(k in s for k in RESP_WAIT):
        return "待补"
    if any(k in s for k in RESP_OK):
        return "已响应"
    return "待补"


CN_DIGIT = "零一二三四五六七八九"


def cn_num(n):
    if n <= 0:
        return "零"
    if n < 10:
        return CN_DIGIT[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + CN_DIGIT[n % 10]
    if n < 100:
        return CN_DIGIT[n // 10] + "十" + (CN_DIGIT[n % 10] if n % 10 else "")
    return str(n)


def cn_int(s):
    """一 / 十二 / 二十三 / 3 → 数字，认不出返回 None。"""
    if s.isdigit():
        return int(s)
    if not s or any(c not in CN_DIGIT + "十" for c in s):
        return None
    if "十" not in s:
        return CN_DIGIT.index(s) if len(s) == 1 else None
    a, _, b = s.partition("十")
    hi = CN_DIGIT.index(a) if a else 1
    lo = CN_DIGIT.index(b) if b else 0
    return hi * 10 + lo


def chapter_key(name, appear):
    """章节排序：带「第X章」「一、」编号的按编号，其余按在表里出现的顺序，待归类最后。"""
    if not name:
        return (3, 0, appear)
    m = re.match(r"^第([一二三四五六七八九十百\d]+)[章节部分篇]", name)
    if m:
        n = cn_int(m.group(1))
        if n is not None:
            return (0, n, appear)
    m = re.match(r"^([一二三四五六七八九十]+)[、.．]", name)
    if m:
        n = cn_int(m.group(1))
        if n is not None:
            return (0, n, appear)
    m = re.match(r"^(\d+)[、.．)]", name)
    if m:
        return (0, int(m.group(1)), appear)
    if name in CHAPTER_ORDER:
        return (1, CHAPTER_ORDER[name], appear)
    return (2, 0, appear)


def has_number(name):
    return bool(re.match(r"^(第[一二三四五六七八九十百\d]+[章节部分篇]|[一二三四五六七八九十]+[、.．]|\d+[、.．])", name))


# ---------- 分析 ----------

def analyze(t):
    rows = t["rows"]
    total = round(sum(max(0.0, r["score"] or 0.0) for r in rows), 4)
    for r in rows:
        r["must"] = is_must(r)
        r["chapter"] = r["chapter_raw"] or infer_chapter(r["item"], r["require"])
        r["chapter_inferred"] = bool(not r["chapter_raw"] and r["chapter"])
        r["status"] = resp_status(r["response"])
        r["has_evidence"] = bool(r["evidence"].strip())
        r["share"] = round((r["score"] or 0.0) / total, 6) if total else 0.0
        missing = []
        if r["status"] != "已响应":
            missing.append("响应内容没写" if r["status"] == "待补" else "写了不响应")
        if not r["has_evidence"]:
            missing.append("证明材料没附")
        if not r["chapter"]:
            missing.append("没定章节")
        if r["must"] and r["status"] != "已响应":
            missing.append("硬性条款没响应")
        r["missing"] = missing
        if r["must"] and r["status"] != "已响应":
            r["risk"] = RISK_FATAL
        elif r["status"] == "待补":
            r["risk"] = RISK_LOSE
        elif r["status"] == "不响应":
            r["risk"] = RISK_DROP
        elif not r["has_evidence"]:
            r["risk"] = RISK_EVID
        else:
            r["risk"] = ""
        r["action"] = {
            RISK_FATAL: "马上补响应和证明材料，这条不过可能直接废标",
            RISK_LOSE: "按评分标准补写正文，把证明材料附上",
            RISK_EVID: "正文有了，补证明材料并注明在第几页",
            RISK_DROP: "确认是不是真放弃；不是就改成已响应并补材料",
        }.get(r["risk"])
        if not r["action"]:
            r["action"] = ("确认这个评分项放在技术标哪一章，补上「对应章节」"
                           if "没定章节" in r["missing"] else "保持")

    # 按章节分组（顺序：编号 → 常见章节 → 出现顺序 → 待归类）
    order, first = [], {}
    for r in rows:
        c = r["chapter"]
        if c not in first:
            first[c] = len(first)
            order.append(c)
    order.sort(key=lambda c: chapter_key(c, first[c]))

    chapters = []
    for c in order:
        items = [r for r in rows if r["chapter"] == c]
        s = round(sum(max(0.0, r["score"] or 0.0) for r in items), 4)
        chapters.append({"name": c, "label": c or FALLBACK_LABEL, "rows": items,
                         "score": s, "share": round(s / total, 6) if total else 0.0})

    must = [r for r in rows if r["must"]]
    risky = [r for r in rows if r["risk"] == RISK_FATAL]
    wait = [r for r in rows if r["status"] == "待补"]
    no_evid = [r for r in rows if not r["has_evidence"]]
    unclass = [r for r in rows if not r["chapter"]]
    wait_score = round(sum(max(0.0, r["score"] or 0.0) for r in wait), 4)
    top3 = sorted(rows, key=lambda r: -(r["score"] or 0.0))[:3]
    top3_share = round(sum(r["share"] for r in top3), 6)

    if risky:
        level = "高"
    elif total and wait_score / total >= 0.2:
        level = "高"
    elif wait_score > 0 or no_evid:
        level = "中"
    else:
        level = "低"

    return {"rows": rows, "total": total, "chapters": chapters, "must": must,
            "risky": risky, "wait": wait, "no_evid": no_evid, "unclass": unclass,
            "wait_score": wait_score, "top3": top3, "top3_share": top3_share,
            "level": level, "stated_total": t["stated_total"],
            "score_missing": [r for r in rows if r["score"] is None]}


# ---------- 检查 ----------

def check_table(t):
    """返回 (bad, warn, tips)，每条是已经带 ✘/⚠/· 的整句。"""
    analyze(t)                 # 先算必须/可选、章节、响应状态，下面直接用
    bad, warn, tips = [], [], []
    hn = t["header_row"]
    for key in KEYS:
        if key in t["cols"]:
            continue
        if key == "item":
            bad.append(f"✘ 表头（第 {hn} 行）没有「评分项」（或评审因素 / 评分因素）列，认不出评分项就别往下走了")
        elif key == "score":
            bad.append(f"✘ 表头（第 {hn} 行）没有「分值」（或权重 / 满分）列，算不了分值合计和得分风险")
        elif key in ("chapter", "response", "evidence"):
            warn.append(f"⚠ 表头（第 {hn} 行）没有「{LABEL[key]}」列，这一项就没法查，建议补上")
        elif key == "require":
            tips.append(f"· 表头（第 {hn} 行）没有「要求 / 评分标准」列，只能按评分项名字判必须响应")
        elif key == "owner":
            tips.append(f"· 表头（第 {hn} 行）没有「负责人」列，响应表里这一列会空着")

    rows = t["rows"]
    for s in t.get("skipped", []):
        tips.append(f"· 第 {s['rowno']} 行「{s['item'][:24]}」没有分值，按分组标题跳过了"
                    f"（如果它是评分项，补上分值再跑）")
    if not rows:
        bad.append("✘ 表头下面没有评分项数据")
        return bad, warn, tips

    seen = {}
    total = 0.0
    for r in rows:
        no = r["rowno"]
        tag = f"第 {no} 行（{r['item'] or '评分项没填'}）"
        if not r["item"]:
            bad.append(f"✘ {tag}：评分项是空的，这一行是什么看不懂")
        if r["score"] is None:
            if "score" in t["cols"]:
                hint = r["score_note"] or "改成数字，比如 15 或 15分"
                bad.append(f"✘ {tag}：分值{hint}")
        else:
            if r["score"] < 0:
                bad.append(f"✘ {tag}：分值是 {_fmt(r['score'])}，不能是负数")
            elif r["score"] == 0:
                tips.append(f"· {tag}：分值是 0（资格条款通常不计分），确认一下")
            elif r["score"] > TOTAL:
                warn.append(f"⚠ {tag}：分值 {_fmt(r['score'])} 比满分 {_fmt(TOTAL)} 还大，像单位或小数点写错了")
            elif 0 < r["score"] < 1:
                warn.append(f"⚠ {tag}：分值 {_fmt(r['score'], 2)} 小于 1，像是 0–1 的权重；如果是权重请改成百分制")
            if r["score_note"]:
                tips.append(f"· {tag}：{r['score_note']}")
            total += max(0.0, r["score"])

        if r["item"]:
            name = re.sub(r"[\s（(].*$", "", r["item"])
            if name in seen:
                bad.append(f"✘ {tag}：和第 {seen[name]} 行的评分项重复，分值会被算两遍")
            else:
                seen[name] = no

        if r["must"] and r["status"] != "已响应":
            state = "空的" if not r["response"].strip() else f"「{r['response']}」"
            bad.append(f"✘ {tag}：这是必须响应的硬性条款，但我方响应是{state}"
                       f"——这条过不了可能直接废标")
        elif r["status"] == "待补" and r["require"]:
            warn.append(f"⚠ {tag}：我方响应是待补，正文和证明材料都还没落实")
        elif r["status"] == "不响应":
            warn.append(f"⚠ {tag}：我方响应写的是「{r['response']}」，等于放弃这 {_fmt(r['score'] or 0)} 分，"
                        f"确认不是填错")

        if r["status"] == "已响应" and not r["has_evidence"]:
            warn.append(f"⚠ {tag}：写了已响应，但证明材料是空的——评标时容易被扣分或判无效")

        if "chapter" in t["cols"]:
            if not r["chapter_raw"] and r["chapter"]:
                warn.append(f"⚠ {tag}：没填对应章节，已按关键词归到「{r['chapter']}」，确认一下")
            elif not r["chapter_raw"] and not r["chapter"]:
                bad.append(f"✘ {tag}：没填对应章节，也认不出该归哪一章——技术标里会漏掉这个评分点")

    # 分值合计（没有分值列时上面已经报过，这里不重复）
    st = t["stated_total"]
    if "score" not in t["cols"]:
        return bad, warn, tips
    if 0 < total <= 2:
        bad.append(f"✘ 分值合计只有 {_fmt(total, 2)} 分，像是 0–1 的权重；按百分制改成 {_fmt(total * 100)} 分")
    elif abs(total - TOTAL) > 0.01:
        way = "多" if total > TOTAL else "少"
        bad.append(f"✘ 分值合计 {_fmt(total)} 分，不等于满分 {_fmt(TOTAL)} 分（{way} {_fmt(abs(total - TOTAL))} 分）"
                   f"——要么抄错了，要么有评分项漏抄或多抄")
    if st is not None and abs(st - total) > 0.01:
        bad.append(f"✘ 表里合计行写的是 {_fmt(st)} 分，实际加总 {_fmt(total)} 分，对不上")
    elif st is not None:
        tips.append(f"· 表里的合计行 {_fmt(st)} 分和实际加总一致")
    return bad, warn, tips


def src_label(t):
    """来源标签：Excel 写作工作表，CSV 直接写文件。"""
    return "CSV 文件" if t["file"].suffix.lower() == ".csv" else f"工作表「{t['sheet']}」"


def print_check(f, t, bad, warn, tips):
    rows = t["rows"]
    print(f"检查 {f.name}：{src_label(t)}，表头在第 {t['header_row']} 行，"
          f"{len(rows)} 个评分项\n")
    for x in bad:
        print(f"  {x}")
    for x in warn:
        print(f"  {x}")
    for x in tips:
        print(f"  {x}")
    if bad or warn or tips:
        print()
    total = sum(max(0.0, r["score"] or 0.0) for r in rows)
    print(f"合计：{len(rows)} 个评分项、分值 {_fmt(total)} 分，"
          f"{len(bad)} 处必须改、{len(warn)} 处建议改、{len(tips)} 处提示")
    if bad:
        print("结论：先改上面 ✘ 标记的地方，改完再跑 check 和 respond。")
    elif warn:
        print("结论：没有硬伤，⚠ 的地方按需要补；可以跑 respond 出响应表和骨架了。")
    else:
        print("结论：这张表干净，直接跑 respond。")


# ---------- Excel ----------

def write_xlsx(out, t, an, src):
    from openpyxl import Workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    blue = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    orange = PatternFill("solid", fgColor="FFE0C0")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    green = PatternFill("solid", fgColor="E2EFDA")
    gray = PatternFill("solid", fgColor="EDEDED")
    thin = Alignment(vertical="top", wrap_text=True)

    def head_row(ws, row, cols, widths, fill=blue):
        for j, (h, w) in enumerate(zip(cols, widths), 1):
            c = ws.cell(row, j, h)
            c.font = Font(bold=True)
            c.fill = fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.row_dimensions[row].height = 30

    wb = Workbook()
    ws = wb.active
    ws.title = "评分点响应表"
    ws["A1"] = "评分点响应表"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (f"来源：{src.name}（{src_label(t)}，第 {t['header_row']} 行表头）｜"
                f"{len(an['rows'])} 个评分项｜分值合计 {_fmt(an['total'])} 分｜"
                f"本机生成，不联网、不上传")
    ws["A2"].font = Font(size=9, color="787878")

    head = ["序号", "评分项", "分值", "分值占比", "响应要求", "对应章节", "我方响应",
            "证明材料", "缺失项", "负责人", "得分风险"]
    hr = 4
    head_row(ws, hr, head, [6, 38, 7, 9, 10, 20, 10, 24, 20, 9, 11])
    first = hr + 1
    for i, r in enumerate(an["rows"]):
        row = first + i
        vals = [i + 1, r["item"], r["score"], r["share"], "必须响应" if r["must"] else "可选",
                r["chapter"] or FALLBACK_LABEL, r["status"], r["evidence"],
                "、".join(r["missing"]), r["owner"], r["risk"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            c.alignment = thin
            if j == 3:
                c.number_format = "0.##"
            if j == 4:
                c.number_format = "0.0%"
            if j == 5 and r["must"]:
                c.font = Font(bold=True, color="9C0006")
    last = first + len(an["rows"]) - 1
    if an["rows"]:
        rng = f"A{first}:K{last}"
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'$K{first}="{RISK_FATAL}"'],
                                                       fill=red, font=Font(color="9C0006", bold=True)))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'$K{first}="{RISK_LOSE}"'], fill=orange))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'$K{first}="{RISK_EVID}"'], fill=yellow))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'$K{first}="{RISK_DROP}"'], fill=gray))
        ws.conditional_formatting.add(f"G{first}:G{last}",
                                      FormulaRule(formula=[f'$G{first}="已响应"'], fill=green))
        ws.auto_filter.ref = f"A{hr}:K{last}"
        ws.freeze_panes = f"C{first}"

    # 分值结构
    ws2 = wb.create_sheet("分值结构")
    ws2["A1"] = "分值结构（按章节）"
    ws2["A1"].font = Font(bold=True, size=13)
    ws2["A2"] = (f"分值合计 {_fmt(an['total'])} 分；必须响应 {len(an['must'])} 项、"
                 f"待补 {len(an['wait'])} 项共 {_fmt(an['wait_score'])} 分；风险等级：{an['level']}")
    ws2["A2"].font = Font(size=9, color="787878")
    head_row(ws2, 4, ["章节", "评分项数", "分值", "分值占比", "必须响应", "待补",
                      "字数建议（约）"], [30, 10, 9, 10, 10, 9, 14], PatternFill("solid", fgColor="FCE4D6"))
    words = an.get("words", DEFAULT_WORDS)
    for i, ch in enumerate(an["chapters"], 5):
        ws2.cell(i, 1, ch["label"]).alignment = thin
        ws2.cell(i, 2, len(ch["rows"]))
        ws2.cell(i, 3, ch["score"]).number_format = "0.##"
        ws2.cell(i, 4, ch["share"]).number_format = "0.0%"
        ws2.cell(i, 5, sum(1 for r in ch["rows"] if r["must"]))
        ws2.cell(i, 6, sum(1 for r in ch["rows"] if r["status"] == "待补"))
        ws2.cell(i, 7, int(round(ch["share"] * words / 100.0) * 100)).number_format = "#,##0"

    r0 = 5 + len(an["chapters"]) + 1
    ws2.cell(r0, 1, "总体指标").font = Font(bold=True, size=11)
    metrics = [
        ("分值合计", _fmt(an["total"]) + " 分", "满分一般是 100 分"),
        ("与满分的差", ("+" if an["total"] >= TOTAL else "") + _fmt(an["total"] - TOTAL) + " 分",
         "不是 0 说明评分表抄漏或抄多了"),
        ("最大单项", f"{_fmt(max((r['score'] or 0) for r in an['rows']))} 分", "先把最高分的几项写透"),
        ("前 3 项集中度", f"{an['top3_share'] * 100:.1f}%",
         "、".join(r["item"][:12] for r in an["top3"])),
        ("必须响应分值", _fmt(sum(r['score'] or 0 for r in an['must'])) + " 分",
         f"{len(an['must'])} 项，一条不过就可能废标"),
        ("待补分值", _fmt(an['wait_score']) + " 分", f"{len(an['wait'])} 项还没写"),
        ("缺证明材料", f"{len(an['no_evid'])} 项", "写了已响应但没附证明的，评标时容易被扣分"),
        ("得分风险", an["level"], "高：有废标风险或待补超过两成；中：有待补或证据缺；低：基本齐了"),
    ]
    for i, (k, v, note) in enumerate(metrics, r0 + 1):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 4, note).alignment = Alignment(vertical="center", wrap_text=True)

    # 缺失清单
    ws3 = wb.create_sheet("缺失清单")
    ws3["A1"] = "缺失清单（按分值从高到低，先补上面几条）"
    ws3["A1"].font = Font(bold=True, size=13)
    ws3["A2"] = "缺什么、谁来补、补完在响应表里改成「已响应」并填上证明材料"
    ws3["A2"].font = Font(size=9, color="787878")
    head_row(ws3, 4, ["序号", "评分项", "分值", "响应要求", "缺什么", "建议动作", "负责人", "表里第几行"],
             [6, 36, 7, 10, 28, 34, 9, 11], red)
    miss = [r for r in an["rows"] if r["missing"]]
    miss.sort(key=lambda r: (0 if r["risk"] == RISK_FATAL else 1, -(r["score"] or 0)))
    for i, r in enumerate(miss, 5):
        vals = [i - 4, r["item"], r["score"], "必须响应" if r["must"] else "可选",
                "、".join(r["missing"]), r["action"], r["owner"], r["rowno"]]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            c.alignment = thin
            if j == 3:
                c.number_format = "0.##"
    if not miss:
        ws3.cell(5, 1, "没有缺项：全部已响应、都有证明材料。")

    # 填表说明
    ws4 = wb.create_sheet("填表说明")
    notes = [
        "这张表是工具按评分表生成的，红色=硬性条款没响应（可能废标）、橙色=待补会丢分、"
        "黄色=缺证明材料、灰色=写了不响应。",
        "「响应要求」的「必须响应」是按 ★ ▲ 实质性条款、否决项、资格类关键词判的，判错了直接改这一列。",
        "「得分风险」为空表示这条已经齐了；改完正文和证明材料，把「我方响应」改成「已响应」、"
        "「证明材料」填上文件名或标书页码。",
        "分值合计不等于 100 时，先回原表核对，别在这张表上改——这张表是照着评分表来的。",
        "筛选：表头第 4 行有筛选按钮，按「响应要求 = 必须响应」或「得分风险」筛，先把红的处理掉。",
        "本表由本机生成，招标文件和评分表都没有上传，不联网。",
    ]
    for i, n in enumerate(notes, 1):
        c = ws4.cell(i, 1, n)
        c.alignment = Alignment(vertical="top", wrap_text=True)
    ws4.column_dimensions["A"].width = 100

    wb.save(str(out))


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.oxml.ns import qn
        from docx.shared import Cm, Pt
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)
        for name, ea in (("Normal", "宋体"), ("Title", "黑体"), ("Heading 1", "黑体"),
                         ("Heading 2", "黑体"), ("Heading 3", "黑体")):
            s = self.d.styles[name]
            s.font.name = "Times New Roman"
            rpr = s.element.get_or_add_rPr()
            rf = rpr.find(qn("w:rFonts"))
            if rf is None:
                rf = rpr.makeelement(qn("w:rFonts"), {})
                rpr.insert(0, rf)
            rf.set(qn("w:ascii"), "Times New Roman")
            rf.set(qn("w:hAnsi"), "Times New Roman")
            rf.set(qn("w:eastAsia"), ea)
        self.d.styles["Normal"].font.size = Pt(10.5)

    def run(self, p, text, size=10.5, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=10.5, font="宋体", bold=False, center=False, before=0, after=3,
          color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.45
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def h(self, text, level=1):
        p = self.d.add_heading(text, level)
        return p

    def table(self, head, rows, widths, size=9):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def toc(self):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        p = self.d.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run()
        beg = OxmlElement("w:fldChar")
        beg.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = 'TOC \\o "1-2" \\h \\z \\u'
        sep = OxmlElement("w:fldChar")
        sep.set(qn("w:fldCharType"), "separate")
        t = OxmlElement("w:t")
        t.text = "（目录在 Word 里右键「更新域」生成）"
        end = OxmlElement("w:fldChar")
        end.set(qn("w:fldCharType"), "end")
        for el in (beg, instr, sep, t, end):
            r._r.append(el)

    def save(self, out):
        self.d.save(str(out))


def chapter_words(share, words):
    return int(round(share * words / 100.0) * 100)


def write_docx(out, t, an, src, project, words):
    d = Doc()
    n_items = len(an["rows"])
    d.p(project, 20, "黑体", True, center=True, after=2)
    d.p("技术标（投标文件技术部分）骨架", 15, "黑体", True, center=True, after=2)
    d.p(f"按评分表生成：{src.name} ｜ {n_items} 个评分项、分值合计 {_fmt(an['total'])} 分 ｜ "
        f"全篇按约 {_fmt(words)} 字分配", 9, color=(110, 110, 110), center=True, after=10)

    d.p("怎么用这份骨架", 11, "黑体", True, before=6, after=3)
    d.p("1. 每一章下面都有一张「本章要覆盖的评分项」小表——那是这一章必须回答的题，写的时候逐条对。", after=2)
    d.p("2. 标「必须响应」的是硬性条款，一个字都不能漏；标「待补」的先确认谁来补、什么时候补。", after=2)
    d.p("3. 字数建议是按分值占比分的，可以调，但高分的章节别压缩。", after=2)
    d.p("4. 写完用最后一页的「逐项自检清单」过一遍，每个评分项都要能在正文里指出第几页。", after=6)

    d.p("章节与分值分布", 11, "黑体", True, before=6, after=3)
    rows = []
    for i, ch in enumerate(an["chapters"], 1):
        rows.append([f"{i}", ch["label"], str(len(ch["rows"])), _fmt(ch["score"]),
                     f"{ch['share'] * 100:.1f}%", _fmt(chapter_words(ch["share"], words))])
    rows.append(["", "合计", str(n_items), _fmt(an["total"]), "100%", _fmt(words)])
    d.table(["序号", "章节", "评分项数", "分值", "占比", "字数建议"], rows,
            [1.4, 7.6, 2.2, 1.8, 1.6, 2.2], 9)

    if an["risky"]:
        d.p("必须先处理（硬性条款没响应，可能直接废标）", 11, "黑体", True,
            color=(176, 32, 32), before=6, after=3)
        for r in an["risky"]:
            d.p(f"· {r['item']}（{_fmt(r['score'])} 分，表里第 {r['rowno']} 行）"
                f"——{r['action']}", 10, color=(176, 32, 32), after=1)

    d.p("目　录", 14, "黑体", True, center=True, before=12, after=4)
    d.toc()
    d.d.add_page_break()

    n_ch = 0
    for ch in an["chapters"]:
        if ch["name"]:
            n_ch += 1
            title = ch["label"] if has_number(ch["label"]) else f"第{cn_num(n_ch)}章 {ch['label']}"
        else:
            title = ch["label"]          # 认不出章节的放附录，不占章号
        d.h(title, 1)
        n_must = sum(1 for r in ch["rows"] if r["must"])
        n_wait = sum(1 for r in ch["rows"] if r["status"] == "待补")
        d.p(f"本章对应 {len(ch['rows'])} 个评分项、{_fmt(ch['score'])} 分，"
            f"占总分 {ch['share'] * 100:.1f}%；其中必须响应 {n_must} 项、待补 {n_wait} 项。"
            f"字数建议约 {_fmt(chapter_words(ch['share'], words))} 字。", 10, color=(90, 90, 90))

        d.h("本章要覆盖的评分项", 2)
        rows = []
        for r in ch["rows"]:
            req = re.sub(r"\s+", " ", r["require"]).strip()
            req = (req[:60] + "…") if len(req) > 60 else (req or "—")
            rows.append([r["item"] or "（没填）", _fmt(r["score"]), "必须响应" if r["must"] else "可选",
                         r["status"], r["evidence"] or "缺", req])
        d.table(["评分项", "分值", "要求", "我方响应", "证明材料", "评分标准 / 要求"],
                rows, [3.6, 1.2, 1.4, 1.4, 2.6, 5.8], 8.5)

        d.h("写作要点", 2)
        tips = CHAPTER_TIPS.get(ch["name"], ["按评分标准逐条写，每条给出做法、依据和证明材料",
                                            "别写空话，能量化的给数字",
                                            "写完和招标文件条目对一遍，防止漏项"])
        for tip in tips:
            q = d.p("", after=1)
            d.run(q, "· " + tip, 10)
        for r in ch["rows"]:
            q = d.p("", after=1)
            head = f"【{_fmt(r['score'])} 分】{r['item']}："
            d.run(q, head, 10, bold=True)
            body = re.sub(r"\s+", " ", r["require"]).strip()
            body = (body[:80] + "…") if len(body) > 80 else body
            d.run(q, body or "按评分标准逐条回应", 10)
            extra = []
            if r["must"]:
                extra.append("必须响应")
            if r["status"] == "待补":
                extra.append("待补")
            if not r["has_evidence"]:
                extra.append("缺证明材料")
            if r["owner"]:
                extra.append(f"负责人 {r['owner']}")
            if extra:
                d.run(q, "（" + "、".join(extra) + "）", 9, color=(150, 90, 20))

        d.h("本节提纲", 2)
        for r in ch["rows"]:
            d.p(f"· {r['item']}：评分要求逐条回应 → 我方做法 → 依据和证明材料 → 承诺",
                10, after=1)
        d.p(f"（本章写完回到「本章要覆盖的评分项」小表，逐条确认都写到了、证明材料都附了。）",
            9, color=(120, 120, 120))

    d.h("附录：逐项自检清单", 1)
    d.p("定稿前逐条打勾：正文写了、证明材料附了、页码标了、必须响应的一条不落。", 10)
    rows = []
    for i, r in enumerate(an["rows"], 1):
        rows.append([str(i), r["item"] or "（没填）", _fmt(r["score"]),
                     "必须响应" if r["must"] else "可选", r["status"],
                     r["evidence"] or "缺", r["chapter"] or "待归类", r["owner"] or "—"])
    d.table(["序号", "评分项", "分值", "要求", "响应", "证明材料", "章节", "负责人"], rows,
            [1.2, 4.4, 1.2, 1.4, 1.4, 2.6, 2.4, 1.4], 8)

    d.h("生成说明", 1)
    d.p(f"本骨架由「技术标·投标响应编制」按 {src.name} 在本机生成：只读这一份评分表，"
        f"不联网、不调模型、不上传任何文件。", 10, color=(120, 120, 120))
    d.p("正文内容需要投标人自己写；骨架只负责把评分项分到章节、把要求摆到眼前、把缺的东西标出来。"
        "评分标准以招标文件正式文本为准。", 10, color=(120, 120, 120))
    d.save(out)


# ---------- 命令 ----------

SAMPLE_TITLE = "××市政务云平台建设项目（一期）技术评分表（示例：数字和问题都是编的）"
SAMPLE_HEAD = ["序号", "评分项", "分值", "评分标准", "对应章节", "我方响应", "证明材料", "负责人"]
SAMPLE_ROWS = [
    (1, "项目需求理解与分析", 10, "对招标文件的把握程度、需求理解的准确性、难点分析是否到位",
     "第二章 项目理解", "已响应", "需求调研记录、理解对照表", "张三"),
    (2, "总体技术方案与技术路线", "15分", "技术架构、实现路径、与现有系统的衔接是否清晰可行",
     "第三章 技术方案", "已响应", "总体架构图、技术路线说明", "李四"),
    (3, "关键技术指标响应（★实质性条款）", 12,
     "★招标文件第五章全部技术指标须逐条满足，不允许负偏离，否则按无效投标处理",
     "第三章 技术方案", "", "", "王五"),
    (4, "项目实施计划与工期保障", 10, "进度计划是否覆盖 120 个日历天工期、里程碑和资源配置",
     "第四章 实施计划", "已响应", "进度计划表、工期承诺函", "赵六"),
    (5, "项目组织与人员配置", 8, "项目经理须具备 PMP 或高级职称，并有同类项目经验",
     "第五章 项目组织", "已响应", "人员简历、证书扫描件", "张三"),
    (6, "质量保证与验收方案", 8, "质量管理体系、过程控制点、验收标准和验收流程",
     "第六章 质量保证", "待补", "", "李四"),
    (7, "信息安全与保密管理", 8, "数据分级、权限控制、保密协议、等保合规",
     "第七章 安全保密", "已响应", "保密承诺书、安全管理制度", "王五"),
    (8, "售后服务与运维保障", 12, "7×24 小时响应、故障到场时间、备品备件、驻场安排",
     "第八章 售后服务", "已响应", "服务承诺函", "赵六"),
    (9, "类似项目业绩", "10%", "近三年类似项目不少于 3 个，提供合同关键页和验收证明",
     "第十章 类似业绩", "已响应", "合同复印件 3 份、验收报告 2 份", "张三"),
    (10, "培训方案", 7, "面向管理员和业务人员的分层培训、课时安排、考核方式",
     "第九章 培训方案", "待补", "", "李四"),
    (11, "绿色低碳与节能施工措施", 5, "绿色施工、节能降耗、环保措施是否具体",
     "", "已响应", "绿色施工方案", "孙七"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else SKILL_DIR / "评分表示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "技术评分表"
    ws["A1"] = SAMPLE_TITLE
    ws["A1"].font = Font(bold=True, size=12)
    ws.merge_cells("A1:H1")
    for j, h in enumerate(SAMPLE_HEAD, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for j, w in enumerate([6, 30, 7, 46, 18, 10, 26, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "这是示例表，数字和问题都是编的，用来试 check 和 respond。",
        "表头在第 3 行也没关系——工具会从前 5 行里自己找表头，标题行、说明行会自动跳过。",
        "分值写「15分」「10%」「10-15」都能认；金额写成「12.5万」会按 12.5 万算，但分值列不认金额。",
        "对应章节留空时，工具会按评分项里的关键词猜章节；猜不出的会提醒你补。",
        "我方响应写：已响应 / 待补 / 不响应。空着按待补算。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 90
    wb.save(str(out))
    print(f"已存：{out}")
    print(f"{len(SAMPLE_ROWS)} 个评分项，故意留了 3 处问题：")
    print("  ✘ 第 6 行「关键技术指标响应（★实质性条款）」——硬性门槛没响应")
    print("  ✘ 分值合计 105 分——不等于 100")
    print("  ✘ 第 14 行「绿色低碳与节能施工措施」——没有对应章节，也认不出该归哪章")
    print("\n另外还有 2 处「待补」和 2 处要按规则折算的分值（15分、10%）。")
    print("\n接着跑：check 评分表示例.xlsx　→　respond 评分表示例.xlsx")
    return 0


def cmd_check(a):
    if not a.file:
        return selftest()
    f = hk.need_file(a.file, ".xlsx", ".csv")
    t = load_table(f)
    bad, warn, tips = check_table(t)
    print_check(f, t, bad, warn, tips)
    return 0 if not bad else 2


def selftest():
    """不带文件时自检：分值/金额/日期容错、章节识别、必须响应判断。"""
    cases = [
        ("分值 15", parse_score(15)[0], 15.0),
        ("分值「15分」", parse_score("15分")[0], 15.0),
        ("分值「15 分」", parse_score("15 分")[0], 15.0),
        ("分值「10%」", parse_score("10%")[0], 10.0),
        ("分值全角「２０」", parse_score("２０")[0], 20.0),
        ("分值「10-15分」取上限", parse_score("10-15分")[0], 15.0),
        ("分值「10/100」", parse_score("10/100")[0], 10.0),
        ("分值「—」为空", parse_score("—")[0], None),
        ("分值「详见评分细则」认不出", parse_score("详见评分细则")[0], None),
        ("分值「2026-05-01」是日期", parse_score("2026-05-01")[0], None),
        ("金额「12.5万」", parse_amount("12.5万")[0], 125000.0),
        ("金额「12.5万元」", parse_amount("12.5万元")[0], 125000.0),
        ("金额「500元」", parse_amount("500元")[0], 500.0),
        ("金额「¥1,200」", parse_amount("¥1,200")[0], 1200.0),
        ("金额「待定」为空", parse_amount("待定")[0], None),
        ("日期「2026年5月1日」", looks_like_date("2026年5月1日"), True),
        ("日期「2026.5.1」", looks_like_date("2026.5.1"), True),
        ("不是日期「15分」", looks_like_date("15分"), False),
        ("章节「技术架构设计」", infer_chapter("技术架构设计", ""), "技术方案与技术路线"),
        ("章节「近三年类似项目业绩」", infer_chapter("近三年类似项目业绩", ""), "类似业绩与案例"),
        ("章节「培训计划」", infer_chapter("培训计划", ""), "培训方案"),
        ("章节「绿色低碳与节能施工措施」认不出", infer_chapter("绿色低碳与节能施工措施", ""), ""),
        ("必须响应「★实质性条款」", is_must({"item": "关键技术指标", "require": "★实质性条款"}),
         True),
        ("必须响应「营业执照」", is_must({"item": "营业执照复印件", "require": ""}), True),
        ("可选「技术方案完整性」", is_must({"item": "技术方案完整性", "require": "内容完整即可"}),
         False),
        ("响应「已响应」", resp_status("已响应"), "已响应"),
        ("响应「待补」", resp_status("待补"), "待补"),
        ("响应空着按待补", resp_status(""), "待补"),
        ("响应「不满足」", resp_status("不满足"), "不响应"),
        ("响应「无偏离」算已响应", resp_status("无偏离"), "已响应"),
        ("章节编号排序 第三章", chapter_key("第三章 技术方案", 0)[:2], (0, 3)),
        ("中文章节号 十二", cn_int("十二"), 12),
    ]
    bad = 0
    for name, got, want in cases:
        ok = (got == want) if not isinstance(want, float) else (
            got is not None and abs(got - want) < 1e-6)
        if not ok:
            print(f"  ✘ {name}：得到 {got!r}，应为 {want!r}")
            bad += 1
    if bad:
        print(f"结论：{bad} 个自检不通过，先别用。")
        return 2
    print(f"  ✔ 分值、金额、日期容错和章节、必须响应判断，{len(cases)} 个自检全部通过")
    print("结论：引擎正常，可以 check 评分表。")
    print("（真正的检查要带文件：check 评分表示例.xlsx）")
    return 0


def cmd_respond(a):
    f = hk.need_file(a.file, ".xlsx", ".csv")
    t = load_table(f)
    if "score" not in t["cols"]:
        raise hk.UserError(f"{f.name} 没有「分值」列（或权重 / 满分）：响应表要算分值结构和得分风险，"
                           f"先在评分表里补一列分值")
    an = analyze(t)
    if an["score_missing"]:
        nums = "、".join(str(r["rowno"]) for r in an["score_missing"][:8])
        more = "等" if len(an["score_missing"]) > 8 else ""
        raise hk.UserError(f"第 {nums} 行{more}的分值没填或认不出，先补上再跑 respond")
    if an["total"] <= 0:
        raise hk.UserError("分值合计是 0，算不了占比；先确认评分表里的分值列")
    if an["total"] <= 2:
        raise hk.UserError(f"分值合计只有 {_fmt(an['total'], 2)} 分，像是 0–1 的权重："
                           f"先在评分表里改成百分制（0.3 写成 30 分）再跑 respond")

    words = int(a.words) if a.words else DEFAULT_WORDS
    if words < 1000:
        raise hk.UserError(f"字数 {words} 太少，技术标怎么也得几千字；不填按 {DEFAULT_WORDS} 字算")
    project = (a.project or "（项目名称）").strip()

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(out_dir / "响应表.xlsx")
    docx = hk.new_path(out_dir / "技术标骨架.docx")
    an["words"] = words
    write_xlsx(xlsx, t, an, f)
    write_docx(docx, t, an, f, project, words)

    n = len(an["rows"])
    print(f"读表：{f.name}（{src_label(t)}，表头第 {t['header_row']} 行）"
          f"→ {n} 个评分项，分值合计 {_fmt(an['total'])} 分")
    if t.get("skipped"):
        print(f"  · 跳过 {len(t['skipped'])} 行没有分值的标题行")
    if abs(an["total"] - TOTAL) > 0.01:
        diff = an["total"] - TOTAL
        print(f"  ⚠ 分值合计比 {_fmt(TOTAL)} 分{'多' if diff > 0 else '少'} {_fmt(abs(diff))} 分，"
              f"占比是按 {_fmt(an['total'])} 分算的，回原表核对一下")
    n_must = len(an["must"])
    n_ok = sum(1 for r in an["rows"] if r["status"] == "已响应")
    n_wait = len(an["wait"])
    n_no = sum(1 for r in an["rows"] if r["status"] == "不响应")
    print(f"章节：分成 {len(an['chapters'])} 章" +
          (f"，其中 {len(an['unclass'])} 项归不了类（放进附录）" if an["unclass"] else ""))
    print(f"响应：已响应 {n_ok} 项 / 待补 {n_wait} 项 / 不响应 {n_no} 项；"
          f"必须响应 {n_must} 项，其中 {len(an['risky'])} 项没响应")
    risk_txt = []
    if an["risky"]:
        risk_txt.append(f"{len(an['risky'])} 项硬性条款没响应（可能废标）")
    if an["wait"]:
        risk_txt.append(f"待补 {len(an['wait'])} 项共 {_fmt(an['wait_score'])} 分"
                        f"（{an['wait_score'] / an['total'] * 100:.0f}%）")
    if an["no_evid"]:
        risk_txt.append(f"{len(an['no_evid'])} 项缺证明材料")
    if not risk_txt:
        risk_txt.append("没有待补项，证明材料也齐")
    print(f"风险：{an['level']}——" + "，".join(risk_txt))
    print(f"产物：{xlsx}")
    print(f"      {docx}")
    if an["risky"]:
        print("\n先补这几条（硬性门槛）：")
        for r in an["risky"][:5]:
            print(f"  ✘ {r['item']}（{_fmt(r['score'])} 分，第 {r['rowno']} 行）")
    print("\n接下来：响应表红色那几行先补；骨架 Word 里按章写，目录右键「更新域」。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读评分表、能写响应表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写技术标骨架 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    try:
        rs = hk.routes()
        print(f"关联技能 {len({r['skill'] for r in rs})} 个：find / list 能用")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"references/routes.json 读不了：{e}")
    print("认表头：「评分项 / 评审因素」「分值 / 权重 / 满分」，表头在第 1–5 行都能找到")
    print("这个技能在本机运行：不联网、不用 Key、不上传招标文件和评分表，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="tb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("sample", help="造一份示例评分表（故意留 3 处问题）")
    c.add_argument("--out", help="存到哪（默认技能目录下的 评分表示例.xlsx，重名加 _2）")

    c = s.add_parser("check", help="查表头、分值合计、缺响应、重复项")
    c.add_argument("file", nargs="?", help="评分表（.xlsx / .csv）；不带参数时自检")

    c = s.add_parser("respond", help="出响应表和技术标骨架")
    c.add_argument("file", help="评分表（.xlsx / .csv）")
    c.add_argument("--project", help="项目名称，写进骨架封面")
    c.add_argument("--words", type=float, default=DEFAULT_WORDS,
                   help=f"技术标全篇字数，用来分配各章字数（默认 {DEFAULT_WORDS}）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "respond": cmd_respond}, argv)


if __name__ == "__main__":
    sys.exit(main())
