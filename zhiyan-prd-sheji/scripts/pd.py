"""PRD 转设计文档：把产品需求文档拆成开发能直接用的页面清单、字段表和状态流程。

读 PRD（md / txt / docx），只用规则（标题层级、表格、关键词）提取标题、目标用户、功能点、
字段、状态和流程，不调模型、不联网；再出 页面清单.xlsx、字段表.xlsx、状态与流程.docx，
并逐条检查 PRD 的缺漏（空态、异常态、权限、超时重试、验收标准、字段类型），每条给补法。
界面原型、流程图美化、评审 PPT 转到别的技能。不联网、不用 Key。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import hk_route as hk

PAGES_XLSX = "页面清单.xlsx"
FIELDS_XLSX = "字段表.xlsx"
FLOW_DOCX = "状态与流程.docx"
ANALYSIS_JSON = "PRD解析.json"
SAMPLE_MD = "PRD示例.md"
CHECK_TXT = "PRD缺漏清单.txt"

# ---------- 规则表 ----------

# 标题 → 这一节讲什么；顺序有意义，先命中先算
KINDS = (
    ("perm", ("权限", "访问控制")),
    ("nonfunc", ("非功能", "性能", "安全", "兼容", "国际化")),
    ("features", ("功能需求", "功能清单", "功能列表", "功能点", "需求清单", "需求列表", "功能说明", "需求说明")),
    ("users", ("目标用户", "用户角色", "角色", "用户画像", "使用人群", "适用对象", "受众")),
    ("fields", ("字段", "数据结构", "数据字典", "表结构", "数据项")),
    ("flow", ("流程", "状态", "流转", "业务规则")),
    ("accept", ("验收", "测试用例", "测试点", "上线标准")),
    ("error", ("异常", "错误", "失败处理")),
    ("meta", ("背景", "概述", "简介", "目的", "范围", "名词", "术语", "变更", "版本", "附录",
              "目录", "修订", "排期", "风险", "依赖", "指标", "埋点", "页面清单", "页面说明",
              "页面结构", "目标")),
)

PAGE_WORDS = ("页面", "列表页", "详情页", "首页", "弹窗", "抽屉", "面板", "表单", "界面", "视图", "后台")

# 页面块里「键：值」式小节的写法
PAGE_KEYS = {
    "入口": ("入口", "进入方式", "入口位置", "从哪进"),
    "权限": ("权限", "角色权限", "可见范围", "数据权限"),
    "元素": ("页面元素", "页面组成", "页面内容", "包含", "模块"),
    "正常态": ("正常态", "正常情况", "默认态", "有数据"),
    "空态": ("空态", "空状态", "无数据", "空数据"),
    "异常态": ("异常态", "异常情况", "失败处理", "报错"),
    "埋点": ("埋点", "统计", "指标", "数据上报"),
}

TYPE_WORDS = ("文本", "字符串", "数字", "整数", "小数", "金额", "日期", "时间", "枚举", "布尔",
              "图片", "文件", "富文本", "数组", "多选", "单选", "手机号", "邮箱", "编号", "对象")

REQ_YES = ("是", "必填", "必选", "必须", "required", "y", "yes", "√", "✓", "✔", "1", "true")
REQ_NO = ("否", "选填", "可选", "非必填", "optional", "n", "no", "×", "-", "–", "0", "false")

# 类型推断：按顺序命中，先具体后笼统
TYPE_HINTS = (
    ("手机号", ("手机", "电话")),
    ("邮箱", ("邮箱", "email", "邮件")),
    ("编号", ("编号", "单号", "发票号", "工号", "订单号", "流水号", "id")),
    ("金额", ("金额", "价格", "单价", "总价", "费用", "运费", "税额", "工资", "余额")),
    ("日期时间", ("时间", "日期", "截止", "有效期", "时效")),
    ("枚举", ("状态", "类型", "级别", "等级", "性别", "渠道", "来源", "类别", "科目")),
    ("布尔", ("是否", "开关", "启用", "已读", "允许")),
    ("数字", ("数量", "张数", "次数", "人数", "天数", "库存", "件数", "比例", "百分比", "排序")),
    ("图片", ("图片", "照片", "截图", "附件", "文件", "发票", "凭证", "扫描件")),
    ("文本", ("名称", "标题", "姓名", "备注", "说明", "事由", "描述", "地址", "原因", "内容", "标题")),
)

BRANCH_WORDS = ("驳回", "拒绝", "失败", "撤销", "取消", "退回", "关闭", "超时中断")


# ---------- 基础 ----------

def clean(s):
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s or "")
    s = re.sub(r"`(.+?)`", r"\1", s)
    s = re.sub(r"\[(.+?)\]\(.+?\)", r"\1", s)
    s = re.sub(r"~~(.+?)~~", r"\1", s)
    return s.strip()


def cut(s, n=90):
    s = re.sub(r"\s+", " ", (s or "").strip())
    return s if len(s) <= n else s[: n - 1] + "…"


HEAD_RE = re.compile(r"^(#{1,6})\s+(.+?)\s*#*$")
NUM_HEAD_RE = re.compile(r"^(\d+(?:\.\d+)+)[.、]?\s+(.+)$")
NUM1_HEAD_RE = re.compile(r"^(\d+)\s+(.+)$")
CN_HEAD_RE = re.compile(r"^([一二三四五六七八九十]{1,3})[、.]\s*(.+)$")
BULLET_RE = re.compile(r"^\s*(?:[-*+•]|\d+[.)、])\s+(.*)$")
TRANS_FROM_RE = re.compile(r"从(.{1,8}?)变为(.{1,8}?)(?=[，。；,;\s）)]|$)")
TRANS_TO_RE = re.compile(r"变为(.{1,8}?)(?=[，。；,;\s）)]|$)")


NUM_PREFIX = re.compile(r"^(?:\d+(?:\.\d+)*[.、]?|[一二三四五六七八九十]{1,3}[、.])\s*")


def strip_num(t):
    v = NUM_PREFIX.sub("", t or "").strip()
    return v or (t or "").strip()


def ok_head(t):
    return 0 < len(t) <= 40 and "。" not in t and not t.endswith(("，", "；", "：", "、", ",", ";"))


def heading(s):
    t = s.strip()
    if not t:
        return None
    m = HEAD_RE.match(t)
    if m:
        return len(m.group(1)), strip_num(m.group(2).strip())
    m = NUM_HEAD_RE.match(t)
    if m and ok_head(m.group(2).strip()):
        return min(m.group(1).count(".") + 2, 6), strip_num(m.group(2).strip())
    m = CN_HEAD_RE.match(t)
    if m and ok_head(m.group(2).strip()):
        return 1, strip_num(m.group(2).strip())
    m = NUM1_HEAD_RE.match(t)
    if m and ok_head(m.group(2).strip()):
        return 1, strip_num(m.group(2).strip())
    return None


def kind(title):
    t = title or ""
    for k, words in KINDS:
        if any(w in t for w in words):
            return k
    return None


def is_page(title):
    t = (title or "").strip()
    if any(w in t for w in PAGE_WORDS):
        return True
    return t.endswith("页") or bool(re.search(r"页[（(]", t))


class Block:
    __slots__ = ("level", "title", "line_no", "lines", "children", "parent")

    def __init__(self, level, title, line_no):
        self.level = level
        self.title = title
        self.line_no = line_no
        self.lines = []
        self.children = []
        self.parent = None


def build_tree(lines):
    root = Block(0, "", -1)
    stack = [root]
    for i, raw in enumerate(lines):
        s = raw.rstrip()
        h = heading(s)
        if h:
            lv, title = h
            while len(stack) > 1 and stack[-1].level >= lv:
                stack.pop()
            b = Block(lv, clean(title), i)
            b.parent = stack[-1]
            stack[-1].children.append(b)
            stack.append(b)
            continue
        stack[-1].lines.append(s)
    return root


def walk(b):
    for c in b.children:
        yield c
        yield from walk(c)


def block_text(b):
    out = [s for s in b.lines if s.strip()]
    for c in b.children:
        out.append("　" * 0 + c.title)
        out.append(block_text(c))
    return "\n".join(x for x in out if x)


def path_of(b):
    names = []
    x = b.parent
    while x is not None and x.level > 0:
        names.append(x.title)
        x = x.parent
    return " / ".join(reversed(names))


DOC_TITLE_LINE = [-1]


def is_page_block(b):
    """一级、二级里不是「背景/流程/权限」那类小节的标题，本身就是一个页面。"""
    if b is None or b.level == 0 or b.line_no == DOC_TITLE_LINE[0] or kind(b.title):
        return False
    return is_page(b.title) or b.level <= 2


def page_of(b):
    x = b
    while x is not None:
        if x.line_no == DOC_TITLE_LINE[0]:
            break
        if is_page_block(x):
            return x.title
        x = x.parent
    return "全局"


def tables_of(lines):
    groups, cur = [], []
    for s in lines:
        if s.strip().startswith("|"):
            cur.append(s)
        elif cur:
            groups.append(cur)
            cur = []
    if cur:
        groups.append(cur)
    out = []
    for g in groups:
        rows = []
        for s in g:
            cells = [c.strip() for c in s.strip().strip("|").split("|")]
            if cells and all((not c) or re.fullmatch(r":?-{2,}:?", c) for c in cells):
                continue
            if any(cells):
                rows.append(cells)
        if rows:
            out.append(rows)
    return out


def col(head, words):
    for i, c in enumerate(head):
        if any(w in c for w in words):
            return i
    return -1


def cell(row, i):
    return row[i].strip() if 0 <= i < len(row) else ""


def norm_req(v):
    v = clean(v).lower()
    if not v:
        return ""
    for w in REQ_YES:
        if v == w or v.startswith(w):
            return "是"
    for w in REQ_NO:
        if v == w or v.startswith(w):
            return "否"
    return clean(v)


def guess_type(name):
    low = (name or "").lower()
    for t, words in TYPE_HINTS:
        if any(w.lower() in low for w in words):
            return t
    return "文本"


def ptype(name):
    if any(w in name for w in ("新建", "编辑", "创建", "申请", "填写", "表单", "上传", "提交")):
        return "form"
    if "详情" in name:
        return "detail"
    if any(w in name for w in ("列表", "首页", "工作台", "看板", "管理")):
        return "list"
    return "other"


# ---------- 解析 ----------

def doc_title(lines):
    for i, s in enumerate(lines):
        t = s.strip()
        if not t:
            continue
        h = heading(t)
        if h:
            return clean(h[1]), i
        return clean(re.sub(r"^#+", "", t)), -1
    return "PRD", -1


def extract_roles(root):
    roles = []
    for b in [root] + list(walk(root)):
        if kind(b.title) != "users":
            continue
        for s in b.lines:
            m = BULLET_RE.match(s)
            if not m:
                continue
            body = clean(m.group(1))
            mm = re.match(r"^([一-龥A-Za-z]{2,8})\s*[：:]\s*(.+)$", body)
            if mm:
                roles.append({"角色": mm.group(1).strip(), "说明": cut(mm.group(2), 60)})
            elif len(body) <= 8:
                roles.append({"角色": body, "说明": ""})
    seen, out = set(), []
    for r in roles:
        if r["角色"] in seen:
            continue
        seen.add(r["角色"])
        out.append(r)
    if not out:
        for b in walk(root):
            if kind(b.title) != "perm":
                continue
            for s in b.lines:
                m = BULLET_RE.match(s)
                body = clean(m.group(1) if m else s)
                mm = re.match(r"^([一-龥]{2,8})\s*[：:]\s*(.+)$", body)
                if mm:
                    out.append({"角色": mm.group(1), "说明": cut(mm.group(2), 60)})
    return out


def field_row_values(row, head):
    name = cell(row, col(head, ("字段", "名称", "属性", "参数", "列名", "项")))
    if not name:
        return None
    t = cell(row, col(head, ("类型", "数据类型")))
    req = norm_req(cell(row, col(head, ("必填", "必选", "是否必填", "是否必录"))))
    ln = cell(row, col(head, ("长度", "格式", "限制")))
    df = cell(row, col(head, ("默认",)))
    desc = cell(row, col(head, ("说明", "描述", "备注", "含义", "解释", "用途")))
    if not (t or req or ln or df):
        return None
    return {"字段名": clean(name), "类型": clean(t), "必填": req, "长度/格式": clean(ln),
            "默认值": clean(df), "说明": clean(desc), "所属页面": "", "来源": "表格"}


def list_field(body):
    """- 费用科目：枚举，必填，从科目表里选"""
    m = re.match(r"^([^：:（(]{1,18})[：:]\s*(.+)$", body)
    if m:
        name, rest = clean(m.group(1)), clean(m.group(2))
    else:
        m = re.match(r"^([^（(]{1,18})[（(](.+?)[）)]\s*$", body)
        if not m:
            return None
        name, rest = clean(m.group(1)), clean(m.group(2))
    if not any(w in rest for w in TYPE_WORDS) and not any(w in rest for w in ("必填", "选填", "可选", "必选")):
        return None
    # 取出现位置最靠前的类型词：「金额，必填，两位小数」要判成金额而不是小数
    t = min(((rest.find(w), w) for w in TYPE_WORDS if w in rest), default=(0, ""))[1]
    req = "是" if ("必填" in rest or "必选" in rest) else ("否" if ("选填" in rest or "可选" in rest) else "")
    lm = re.search(r"(最长|最多|不超过|限制|最大)[^，,；;]{0,8}?(\d+)\s*(字|个字符|字符|位|字)?", rest)
    ln = lm.group(0) if lm else ""
    if not ln:
        lm = re.search(r"(\d+)\s*(位|个字|字|张|个字符)", rest)
        ln = lm.group(0) if lm else ""
    desc = ""
    mm = re.search(r"(?:说明|用途|含义)[：:]\s*(.+)$", rest)
    if mm:
        desc = mm.group(1)
        rest = rest.replace(mm.group(0), "")
    df = ""
    dm = re.search(r"默认(?:值)?(?:是|为|：|:)\s*([^，,；;]{1,12})", rest)
    if not dm:
        dm = re.search(r"默认\s*([^，,；;]{1,12})", rest)
    if dm:
        df = dm.group(1).strip()
    if not t and not req:
        return None
    return {"字段名": name, "类型": t, "必填": req, "长度/格式": ln, "默认值": df,
            "说明": desc, "所属页面": "", "来源": "列表"}


def score_field(f):
    s = sum(1 for k in ("类型", "必填", "长度/格式", "默认值", "说明") if f.get(k))
    return s + (4 if f.get("所属页面") not in ("", "全局") else 0)


def merge_fields(fs):
    groups = {}
    order = []
    for f in fs:
        n = f["字段名"]
        if n not in groups:
            groups[n] = []
            order.append(n)
        groups[n].append(f)
    out = []
    for n in order:
        g = sorted(groups[n], key=score_field, reverse=True)
        base = dict(g[0])
        for other in g[1:]:
            for k in ("类型", "必填", "长度/格式", "默认值", "说明", "所属页面"):
                if not base.get(k) and other.get(k):
                    base[k] = other[k]
        out.append(base)
    return out


def extract_fields(root):
    fs = []
    for b in [root] + list(walk(root)):
        page = page_of(b)
        for rows in tables_of(b.lines):
            head = rows[0]
            if col(head, ("字段", "名称", "属性", "参数", "列名", "项")) < 0:
                continue
            for row in rows[1:]:
                f = field_row_values(row, head)
                if f:
                    f["所属页面"] = page
                    fs.append(f)
        for s in b.lines:
            m = BULLET_RE.match(s)
            if not m:
                continue
            f = list_field(clean(m.group(1)))
            if f:
                f["所属页面"] = page
                fs.append(f)
    return merge_fields(fs)


def extract_states(text, fields):
    states = []
    for line in text.splitlines():
        m = re.search(r"状态(?:有|包括|分为)?\s*[：:]\s*(.+)$", line)
        if m:
            for w in re.split(r"[、，,；;／/|\s]+", m.group(1)):
                w = clean(w).strip("。.")
                if 2 <= len(w) <= 6:
                    states.append(w)
        for m in re.finditer(r"状态(?:会)?(?:变为|变成|改为|置为)(.{2,8}?)(?=[，。；,;\s）)]|$)", line):
            states.append(clean(m.group(1)))
    for f in fields:
        if "状态" in f["字段名"]:
            for w in re.split(r"[、，,；;／/|\s]+", f.get("类型", "") + " " + f.get("说明", "")):
                w = clean(w).strip("。.")
                if 2 <= len(w) <= 6 and w not in TYPE_WORDS:
                    states.append(w)
    seen, out = set(), []
    for s in states:
        if s and s not in seen and s not in ("是", "否", "正常", "异常"):
            seen.add(s)
            out.append(s)
    return out


def extract_flow(root):
    steps, branches, exceptions, perms = [], [], [], []
    for b in [root] + list(walk(root)):
        k = kind(b.title)
        for s in b.lines:
            body = clean(BULLET_RE.match(s).group(1)) if BULLET_RE.match(s) else clean(s)
            if not body:
                continue
            if k == "flow":
                if re.match(r"^状态\s*[：:]", body):
                    continue
                if 6 <= len(body) <= 80 and not body.endswith("："):
                    steps.append(body)
            if re.search(r"(如果|若|当)", body) and re.search(r"(则|就|需|要|才)", body):
                m = re.match(r"^(?:如果|若|当)?(.{2,40}?)[，,]?(?:则|就|需|要|才)(.{2,60})$", body)
                if m:
                    branches.append({"条件": cut(clean(m.group(1)), 40), "结果": cut(clean(m.group(2)), 60)})
                else:
                    branches.append({"条件": cut(body, 40), "结果": ""})
            if re.search(r"超时|失败|异常|重试|重复提交|断网|无权限|冲突|失效|已被处理", body) and 6 <= len(body) <= 90:
                exceptions.append(body)
            if re.search(r"权限|只能|仅可|可见|不能|禁止", body) and 6 <= len(body) <= 90:
                perms.append(body)
    # 去重保序
    def uniq(xs):
        seen, out = set(), []
        for x in xs:
            if x not in seen:
                seen.add(x)
                out.append(x)
        return out
    return {"步骤": uniq(steps), "分支": branches[:12], "异常": uniq(exceptions)[:12], "权限": uniq(perms)[:12]}


def page_block_text(b):
    return block_text(b)


def pick_key(lines, keys):
    for s in lines:
        t = clean(s).strip("-*+• ")
        for k in keys:
            for sep in ("：", ":"):
                idx = t.find(k + sep)
                if 0 <= idx <= 3:
                    v = clean(t[idx + len(k) + 1:]).strip("。")
                    if v:
                        return v
    return ""


def guess_for_page(lines, words, n=2):
    hits = []
    for s in lines:
        t = clean(s).strip("-*+• ")
        if any(w in t for w in words) and 4 <= len(t) <= 90:
            hits.append(cut(t, 80))
        if len(hits) >= n:
            break
    return "；".join(hits)


def build_pages(root, features, fields):
    pages = []
    for b in walk(root):
        if not is_page_block(b):
            continue
        name = b.title
        txt = page_block_text(b)
        lines = [x for x in txt.splitlines() if x.strip()]
        entry = pick_key(lines, PAGE_KEYS["入口"])
        if not entry:
            m = re.search(r"从(.{2,30}?)进入", txt)
            entry = f"从{m.group(1)}进入" if m else ""
        perm = pick_key(lines, PAGE_KEYS["权限"])
        elems = pick_key(lines, PAGE_KEYS["元素"])
        normal = pick_key(lines, PAGE_KEYS["正常态"])
        empty = pick_key(lines, PAGE_KEYS["空态"])
        err = pick_key(lines, PAGE_KEYS["异常态"])
        track = pick_key(lines, PAGE_KEYS["埋点"])
        if not normal:
            normal = guess_for_page(lines, ("正常", "默认显示", "默认展示", "倒序"), 1)
        if not empty:
            empty = guess_for_page(lines, ("空态", "无数据", "暂无", "为空", "没有数据"), 1)
        if not err:
            err = guess_for_page(lines, ("异常", "失败", "报错", "错误"), 1)
        if not elems:
            names = [f["名称"] for f in features if f["所属页面"] == name and f["名称"] != name]
            fnames = [f["字段名"] for f in fields if f["所属页面"] == name]
            elems = "、".join(list(dict.fromkeys(names + fnames))[:12])
        pages.append({
            "页面名": name, "类型": ptype(name), "入口": entry, "角色权限": perm,
            "元素": elems, "正常态": normal, "空态": empty, "异常态": err, "埋点": track,
            "功能点": [f["名称"] for f in features if f["所属页面"] == name and f["名称"] != name],
            "字段": [f["字段名"] for f in fields if f["所属页面"] == name],
        })
    if not pages:
        for f in features:
            if f["层级"] > 2 or not f.get("路径"):
                continue
            if any(p["页面名"] == f["名称"] for p in pages):
                continue
            pages.append({"页面名": f["名称"], "类型": ptype(f["名称"]), "入口": "", "角色权限": "",
                          "元素": "", "正常态": f["说明"], "空态": "", "异常态": "", "埋点": "",
                          "功能点": [], "字段": [x["字段名"] for x in fields if x["所属页面"] == f["名称"]]})
    if not pages and (features or fields):
        pages.append({"页面名": "（PRD 未分页）", "类型": "other", "入口": "", "角色权限": "",
                      "元素": "、".join([f["名称"] for f in features][:8] + [x["字段名"] for x in fields][:8]),
                      "正常态": "", "空态": "", "异常态": "", "埋点": "", "功能点": [], "字段": []})
    return pages


def extract_features(root, skip_line):
    out = []
    for b in walk(root):
        if b.line_no == skip_line or b.level == 0:
            continue
        if kind(b.title):
            continue
        page = page_of(b)
        body = " ".join(clean(x).strip("-*+• ") for x in b.lines if x.strip())
        prio = ""
        m = re.search(r"[【\[]?(P[0-3])[】\]]?", b.title + " " + body)
        if m:
            prio = m.group(1)
        else:
            m = re.search(r"优先级\s*[：:]\s*(高|中|低|P[0-3])", body)
            if m:
                prio = m.group(1)
        out.append({"名称": b.title, "层级": b.level, "路径": path_of(b), "所属页面": page,
                    "优先级": prio, "说明": cut(body, 100), "子块": len(b.children)})
    for b in walk(root):
        if kind(b.title) != "features":
            continue
        for s in b.lines:
            m = BULLET_RE.match(s)
            if not m:
                continue
            body = clean(m.group(1))
            if not (4 <= len(body) <= 40):
                continue
            out.append({"名称": body, "层级": max(b.level + 1, 2), "路径": b.title,
                        "所属页面": page_of(b), "优先级": "P0" if "P0" in body else "",
                        "说明": "", "子块": 0})
    if not out:
        # 一个标题都没有：把条目当功能点
        for s in root.lines:
            m = BULLET_RE.match(s)
            if not m:
                continue
            body = clean(m.group(1))
            if list_field(body):
                continue
            if 3 <= len(body) <= 60:
                out.append({"名称": cut(body, 20), "层级": 2, "路径": "", "所属页面": "全局",
                            "优先级": "", "说明": cut(body, 100), "子块": 0})
    return out


def analyze(path):
    path = Path(path)
    text = hk.read_text(path)
    lines = text.splitlines()
    root = build_tree(lines)
    title, skip = doc_title(lines)
    DOC_TITLE_LINE[0] = skip
    features = extract_features(root, skip)
    fields = extract_fields(root)
    roles = extract_roles(root)
    states = extract_states(text, fields)
    flow = extract_flow(root)
    pages = build_pages(root, features, fields)

    def has(*words):
        return any(w in text for w in words)

    flags = {
        "空态": has("空态", "空状态", "无数据", "暂无", "为空", "没有数据"),
        "异常态": has("异常", "失败", "报错", "错误"),
        "权限": bool(roles) and has("权限", "只能", "仅可", "可见"),
        "超时": has("超时", "timeout", "等待超过"),
        "重试": has("重试", "retry"),
        "重复提交": has("重复提交", "幂等", "重复点击", "防抖"),
        "验收": has("验收", "测试用例", "上线标准"),
        "失败": has("失败", "报错", "错误"),
        "断网": has("断网", "网络断开", "弱网", "网络异常"),
        "无权限": has("无权限", "权限不足", "没有权限", "无权"),
        "已被处理": has("已被处理", "已被他人", "并发"),
        "失效": has("失效", "已删除", "不存在"),
        "字段表": bool(fields),
        "状态": bool(states),
        "优先级": any(f["优先级"] for f in features),
    }
    return {
        "源文件": str(path),
        "标题": title,
        "目标用户": roles,
        "功能点": features,
        "字段": fields,
        "状态": states,
        "流程": flow,
        "页面": pages,
        "标记": flags,
        "统计": {"功能点": len(features), "字段": len(fields), "页面": len(pages),
                 "状态": len(states), "角色": len(roles)},
    }


# ---------- 建议文案 ----------

TYPE_ALIAS = {"日期": "日期时间", "时间": "日期时间", "字符串": "文本", "整数": "数字", "小数": "数字"}


def suggest_len(t):
    return {"文本": "≤50 字", "金额": "两位小数", "编号": "按业务规则（如 18 位）",
            "日期时间": "yyyy-mm-dd", "枚举": "取值见枚举表", "布尔": "是 / 否",
            "手机号": "11 位", "邮箱": "标准邮箱", "图片": "jpg/png/pdf，单张 ≤5MB，≤10 张",
            "数字": "整数，≤999999"}.get(TYPE_ALIAS.get(t, t or "文本"), "待确认")


def suggest_rule(t):
    t = TYPE_ALIAS.get(t, t or "文本")
    if t == "文本":
        return "必填校验；去首尾空格；长度上限；不允许只有空格；富文本过滤脚本"
    if t == "金额":
        return "数字；≥0；最多两位小数；上限 999999.99；合计要和服务端重算一致"
    if t == "编号":
        return "服务端生成，全局唯一；前端只读；重复时拒绝并提示"
    if t == "日期时间":
        return "格式校验；不能晚于当前时间（业务另有约定除外）；跨时区按服务器时间"
    if t == "枚举":
        return "只能是枚举值之一；默认值要在枚举里；服务端二次校验"
    if t == "布尔":
        return "true / false；不给空值，缺省按 false"
    if t == "手机号":
        return "^1[3-9]\\d{9}$；去空格和横线；重复注册要提示"
    if t == "邮箱":
        return "标准邮箱格式；长度 ≤64；域名要能解析"
    if t == "图片":
        return "后缀白名单；单张 ≤5MB；张数上限；服务端校验真实类型（防改后缀）"
    if t == "数字":
        return "整数；≥0；上限按业务定；非数字字符直接拒绝"
    return "必填校验；长度上限；服务端二次校验"


def dianmai(pname, tp):
    if tp == "list":
        return [f"{pname}曝光 page_view（带来源渠道、筛选条件、列表条数）",
                "筛选 / 翻页 page_filter（筛了哪些字段、第几页）",
                "主按钮点击 btn_main（新建 / 导出 / 批量操作）",
                "空态曝光 empty_view（区分「真没数据」和「筛空了」）",
                "列表→详情 item_click（点第几条）"]
    if tp == "form":
        return [f"{pname}曝光 page_view（带来源：新建 / 复制 / 驳回重提）",
                "字段聚焦 field_focus（字段名，看哪一项最费时间）",
                "提交 btn_submit、存草稿 btn_draft",
                "提交结果 submit_result（成功 / 失败、耗时、错误码）",
                "中途放弃 form_abandon（停在第几个字段）"]
    if tp == "detail":
        return [f"{pname}曝光 page_view（带来源：列表 / 消息 / 待办）",
                "关键操作 btn_click（撤回、复制新建、导出）",
                "操作结果 action_result（成功 / 失败、错误码）",
                "停留时长 dwell_time（超过 30 秒算深度阅读）"]
    return [f"{pname}曝光 page_view", "主按钮点击 btn_click", "操作结果 action_result"]


def page_row(p, i):
    tp = p["类型"]
    entry = p["入口"] or "待补：从哪个页面、点哪个按钮进来"
    perm = p["角色权限"] or "待补：哪些角色能进、能做什么"
    elems = p["元素"] or ("待补：本页有哪些字段和按钮" if tp == "form" else "待补：本页的筛选、列表、按钮")
    normal = p["正常态"] or ("建议：默认展示最近 20 条，按时间倒序，主按钮在右上角" if tp != "form"
                             else "建议：必填项标星，实时校验，合计自动算")
    if p["空态"]:
        empty = p["空态"]
    elif tp == "form":
        empty = "不适用（表单页）；但要写「未填写」时的占位提示"
    else:
        empty = "待补：无数据时显示什么文案 + 一个下一步动作（不要留白屏）"
    err = p["异常态"] or "待补：加载失败、提交失败、无权限各显示什么"
    track = p["埋点"] or "；".join(dianmai(p["页面名"], tp))
    return [i, p["页面名"], entry, perm, elems, normal, empty, err, track]


def field_row(f, i):
    t = f.get("类型") or guess_type(f["字段名"])
    inferred = not f.get("类型")
    req = f.get("必填") or "待确认"
    ln = f.get("长度/格式") or ("建议：" + suggest_len(t) if inferred else "待确认")
    df = f.get("默认值") or "空"
    desc = f.get("说明") or ""
    if inferred:
        desc = (desc + "；" if desc else "") + f"类型按字段名推断为「{t}」，PRD 没写，需确认"
    return [i, f["字段名"], f.get("所属页面") or "全局", t, req, ln, df,
            f.get("校验规则") or suggest_rule(t), desc]


def fix_text(x):
    return x[2:] if isinstance(x, str) and x.startswith("补：") else x


def check_items(d):
    items = []
    pages = d.get("页面", [])
    fields = d.get("字段", [])
    m = d.get("标记", {})

    for p in pages:
        if not p.get("异常态"):
            items.append(("✘", "异常态", f"页面「{p['页面名']}」没有写异常态",
                          "补三种：① 加载失败 →「加载失败，请点重试」，保留骨架屏；"
                          "② 提交 / 保存失败 → 保留已填内容，提示原因（网络 / 无权限 / 服务端错误）；"
                          "③ 数据失效（被删除、被撤回、被他人处理）→「该单据已失效」并退回列表。"))
    for p in pages:
        if p.get("空态"):
            continue
        if p["类型"] == "form":
            items.append(("⚠", "空态", f"表单页「{p['页面名']}」没写「未填写」时是什么样",
                          "补：初次进入的占位提示、必填项标星、示例值要放在 placeholder 里而不是填进输入框；"
                          "再写清「存草稿」后再次进入回填哪些字段。"))
        else:
            items.append(("✘", "空态", f"页面「{p['页面名']}」没有写空态",
                          "补：无数据时显示什么文案 + 一个下一步动作（「新建」「去筛选」），不要留白屏；"
                          "再区分「真的没有数据」和「筛选后没有」两种文案，后者要带「清空筛选」。"))
    if not m.get("权限"):
        items.append(("✘", "权限", "整份 PRD 没有写角色和数据权限",
                      "补：先列角色（员工 / 主管 / 财务 / 管理员），再逐页写每个角色能做什么"
                      "（能看 / 能改 / 能删 / 能导出 / 能审批），最后写越权时的提示文案"
                      "（403 时不要暴露单据内容）。"))
    else:
        for p in pages:
            if not p.get("角色权限"):
                items.append(("⚠", "权限", f"页面「{p['页面名']}」没写哪些角色能进、能做什么",
                              "补一句就行，格式：「员工只能看自己的；主管看本部门；财务看全部」，"
                              "再写越权时的提示。"))
    if not m.get("超时"):
        items.append(("✘", "超时/重试", "没有写超时和重试",
                      "补：接口超时时间（建议 10 秒）、重试次数（建议 2 次，间隔 1 秒 / 3 秒）、"
                      "超时后的提示文案；提交类接口不自动重试（防重复提单），只给「重试」按钮；"
                      "轮询类写清最长轮询时间和放弃条件。"))
    elif not m.get("重试"):
        items.append(("⚠", "超时/重试", "写了超时，但没写重试策略",
                      "补：哪些接口自动重试、几次、间隔多久；哪些只给按钮不自动重试；"
                      "重试仍失败时的兜底（错误码 + 客服入口）。"))
    if not m.get("重复提交"):
        items.append(("⚠", "重复提交", "没有写怎么防重复提交",
                      "补：按钮点击后立即置灰；服务端用业务单号 + 请求 ID 做幂等；"
                      "同一用户 10 秒内相同内容的第二次提交，直接返回第一次的结果。"))
    if not m.get("验收"):
        items.append(("✘", "验收标准", "没有验收标准",
                      "补：每个功能点写 3 条——正常路径（输入什么、看到什么）、"
                      "边界（空 / 最大 / 超长 / 并发）、异常（超时 / 失败 / 无权限）；"
                      "写成「前置条件 / 操作步骤 / 预期结果」三段式，测试照着就能写用例。"))
    if not fields:
        items.append(("✘", "字段", "整份 PRD 没有字段表",
                      "补一张表：字段名 / 类型 / 必填 / 长度或格式 / 默认值 / 校验 / 说明；"
                      "每个表单页、每个接口入参都要有。"))
    for f in fields:
        if f.get("类型"):
            continue
        t = guess_type(f["字段名"])
        items.append(("✘", "字段类型", f"字段「{f['字段名']}」没写类型",
                      f"补：类型写「{t}」；长度/格式写{suggest_len(t)}；默认值写「{f.get('默认值') or '空'}」；"
                      f"校验写「{suggest_rule(t)}」。类型决定数据库字段和前端控件，不能空着。"))
    if not m.get("状态"):
        items.append(("⚠", "状态", "没有写清有哪些状态、怎么流转",
                      "补：列出所有状态（草稿 / 待审批 / 已驳回 / 已打款 / 已失效），"
                      "再写每个状态由谁、做什么动作变成哪个状态，以及终态能不能再改。"))
    if not m.get("优先级"):
        items.append(("⚠", "优先级", "功能点没有标优先级",
                      "补：每个功能点标 P0 / P1 / P2——P0 是上线必须有的，P1 可以放到下个版本，"
                      "P2 是锦上添花；评审时按 P0 先过。"))
    return items


# ---------- 输出 Excel ----------

def write_xlsx(path, sheet, head, rows, widths, freeze="B2"):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(head)
    for r in rows:
        ws.append(r)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="D9E2F3")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w
    ws.freeze_panes = freeze
    ws.row_dimensions[1].height = 24
    wb.save(str(path))


PAGES_HEAD = ["序号", "页面名", "入口", "角色权限", "页面元素", "正常态", "空态", "异常态", "埋点建议"]
PAGES_W = [6, 18, 30, 26, 34, 30, 30, 32, 40]
FIELDS_HEAD = ["序号", "字段名", "所属页面", "类型", "必填", "长度/格式", "默认值", "校验规则", "说明"]
FIELDS_W = [6, 16, 16, 10, 8, 20, 12, 40, 34]


# ---------- 输出 Word ----------

def _run(p, text, size=10.5, bold=False, name="宋体", color=None):
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    r = p.add_run(text)
    r.font.name = name
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)
    r.font.size = Pt(size)
    r.bold = bold
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return r


def _shade(c, hexcolor):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tcPr = c._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def _table(d, head, rows, size=8.5):
    t = d.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    for i, h in enumerate(head):
        c = t.rows[0].cells[i]
        c.text = ""
        _run(c.paragraphs[0], h, size, True)
        _shade(c, "D9E2F3")
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row[: len(head)]):
            cells[i].text = ""
            _run(cells[i].paragraphs[0], str(v), size)
    d.add_paragraph("")
    return t


def _h(d, text, level=1):
    p = d.add_heading("", level=level)
    _run(p, text, {1: 14, 2: 12, 3: 11}.get(level, 11), True, "黑体", "1F3864")


PERM_VERBS = ("只能", "不可以", "不可以看", "可以", "不能", "不可", "禁止", "无权",
              "只", "看", "查", "可", "能", "负责", "维护", "提交", "审批", "导出",
              "修改", "删除", "新增", "录入", "查看")


def perm_cell(p, role, roles=None):
    roles = roles or []
    txt = (p.get("角色权限") or "").strip()
    if not txt:
        return "待确认"
    for clause in re.split(r"[；;。，,\n]", txt):
        clause = clause.strip(" 。　")
        if not clause:
            continue
        cut_at = min([i for i in (clause.find(v) for v in PERM_VERBS) if i > 0] or [len(clause)])
        subject, action = clause[:cut_at].strip(" 、和与：:"), clause[cut_at:].strip(" ，,。：:")
        if role in subject:
            return action or "可访问"
        if role in clause and not any(r != role and r in subject for r in roles):
            return action or "可访问"
    return "待确认"


def state_rows(states, steps):
    branches = [s for s in states if any(w in s for w in BRANCH_WORDS)]
    main = [s for s in states if s not in branches]
    edges = {}
    for s in steps:
        m = TRANS_FROM_RE.search(s)
        if m:
            a, b = clean(m.group(1)), clean(m.group(2))
            edges.setdefault(a, []).append(b)
            continue
        m = TRANS_TO_RE.search(s)
        if not m:
            continue
        b = clean(m.group(1))
        if b not in states:
            continue
        before = [x for x in main if states.index(x) < states.index(b)]
        a = before[-1] if before else states[0]
        edges.setdefault(a, []).append(b)
    for i, s in enumerate(states[:-1]):
        nxt = states[i + 1]
        if any(w in s for w in BRANCH_WORDS) or any(w in nxt for w in BRANCH_WORDS):
            continue
        edges.setdefault(s, []).append(nxt)
    for s in branches:
        tail = " ".join(x for x in steps if s in x)
        if any(w in tail for w in ("修改", "重新提交", "再次提交")):
            edges.setdefault(s, []).extend(states[:1] + [x for x in main[1:2]])
        else:
            edges.setdefault(s, []).append("（按业务规则）")
    rows = []
    for s in states:
        to = list(dict.fromkeys(edges.get(s, [])))
        trigger = ""
        for x in steps:
            m = TRANS_TO_RE.search(x)
            if m and clean(m.group(1)) == s:
                trigger = cut(x, 46)
                break
        if not trigger:
            trigger = next((cut(x, 46) for x in steps if s in x), "")
        rows.append([s, "、".join(to) or "终态", trigger or "待确认", ""])
    return rows


EXC_ROWS = (
    ("提交 / 保存超时", "前端 10 秒超时；不自动重试，保留已填内容", "网络超时，已为你保留填写内容，请重试", "超时"),
    ("接口失败（5xx）", "自动重试 2 次（间隔 1 秒、3 秒）；仍失败给错误码和客服入口", "服务开小差了，请稍后重试", "失败"),
    ("重复提交", "按钮点击后置灰；服务端按业务单号 + 请求 ID 幂等，10 分钟内重复提交返回第一次结果", "请勿重复提交", "重复提交"),
    ("网络中断 / 弱网", "断网检测；草稿存本地，恢复后提示继续编辑", "网络已断开，内容已暂存", "断网"),
    ("无权限 / 权限变更", "403 → 提示并退回列表，不暴露单据内容", "你没有该操作权限", "无权限"),
    ("已被他人处理", "409 → 刷新到最新状态，让用户重新决策", "该单据已被处理，已为你刷新", "已被处理"),
    ("数据不存在 / 已删除", "404 → 提示并退回列表", "该单据已失效", "失效"),
    ("空数据", "空态文案 + 下一步动作，不留白屏", "还没有数据，去新建", "空态"),
)


def write_docx(path, d):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt

    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "宋体"
    st.font.size = Pt(10.5)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")

    roles = [r["角色"] for r in d.get("目标用户", [])] or ["员工", "主管", "财务", "管理员"]
    pages = d.get("页面", [])
    steps = d.get("流程", {}).get("步骤", [])
    states = d.get("状态", [])
    branches = d.get("流程", {}).get("分支", [])
    flags = d.get("标记", {})

    p = doc.add_paragraph()
    _run(p, "状态与流程：" + (d.get("标题") or "PRD"), 18, True, "黑体", "1F3864")
    p = doc.add_paragraph()
    _run(p, f"来源：{Path(d.get('源文件', '')).name}　页面 {len(pages)} 个　字段 {len(d.get('字段', []))} 个　"
            f"状态 {len(states)} 个　角色 {len(roles)} 个", 9, False, "宋体", "595959")
    p = doc.add_paragraph()
    _run(p, "说明：主流程和状态流转是按 PRD 的文字和顺序推断的，标「待确认」和「推断」的地方要和产品确认；"
            "权限矩阵里 PRD 没写到的格子写「待确认」，不是默认放行。", 9, False, "宋体", "595959")

    _h(doc, "一、角色与权限矩阵", 1)
    if pages:
        head = ["角色"] + [cut(x["页面名"], 12) for x in pages]
        rows = [[r] + [perm_cell(x, r, roles) for x in pages] for r in roles]
        _table(doc, head, rows, 8)
        p = doc.add_paragraph()
        _run(p, "读法：格子里的字是 PRD 原文对该角色在本页能做什么的说法；「待确认」= PRD 没写，需要产品补。",
             8.5, False, "宋体", "595959")
    else:
        doc.add_paragraph("PRD 里没有按页面组织的权限说明，先补页面清单。")

    _h(doc, "二、主流程", 1)
    if steps:
        for i, s in enumerate(steps, 1):
            p = doc.add_paragraph()
            _run(p, f"{i}. {s}", 10.5)
    else:
        if pages:
            doc.add_paragraph("PRD 没写流程，按页面顺序给一版骨架（待确认）：")
            chain = [f"进入「{pages[0]['页面名']}」"]
            chain += [f"操作后进入「{x['页面名']}」" for x in pages[1:]]
            for i, s in enumerate(chain, 1):
                p = doc.add_paragraph()
                _run(p, f"{i}. {s}", 10.5)
        else:
            doc.add_paragraph("PRD 没写流程，先补页面清单。")

    _h(doc, "三、分支与判定", 1)
    if branches:
        _table(doc, ["序号", "条件", "结果", "备注"],
               [[i, b["条件"], b["结果"] or "待补：条件成立后做什么", ""] for i, b in enumerate(branches, 1)], 9)
    else:
        doc.add_paragraph("PRD 没写分支条件。至少要写：金额或数量超过阈值、角色不同、审批被驳回、重复操作。")

    _h(doc, "四、状态流转", 1)
    if states:
        _table(doc, ["状态", "可流转到", "触发动作（来自 PRD 原文）", "备注"],
               state_rows(states, steps), 9)
        p = doc.add_paragraph()
        _run(p, "「可流转到」按 PRD 文字和状态出现顺序推断，标记为推断结果；终态要写清能不能改、能不能撤回。",
             8.5, False, "宋体", "595959")
    else:
        doc.add_paragraph("PRD 没写状态。至少要列：初始态、处理中、成功、失败或驳回、终态，以及每个状态的可见范围。")

    _h(doc, "五、异常处理", 1)
    rows = []
    for scene, how, msg, key in EXC_ROWS:
        covered = "PRD 已写" if flags.get(key) else "建议补"
        if scene == "重复提交":
            covered = "PRD 已写" if flags.get("重复提交") else "建议补"
        rows.append([scene, how, msg, covered])
    _table(doc, ["场景", "建议处理", "提示文案", "PRD 是否已写"], rows, 8.5)
    p = doc.add_paragraph()
    _run(p, "「建议补」的行不是 PRD 原文，是这一版设计补的默认方案，评审时逐条过一遍再定。", 8.5, False, "宋体", "595959")

    _h(doc, "六、待确认清单", 1)
    bad = [x for x in check_items(d) if x[0] == "✘"]
    if bad:
        for lv, tag, subj, fix in bad:
            p = doc.add_paragraph()
            _run(p, f"【{tag}】{subj}", 10.5, True)
            p = doc.add_paragraph()
            _run(p, "补法：" + fix_text(fix), 9.5, False, "宋体", "595959")
    else:
        doc.add_paragraph("没有 ✘ 级的缺漏，剩下的 ⚠ 按评审意见决定补不补。")

    p = doc.add_paragraph()
    _run(p, "hopkit-prd-sheji　本文件由 PRD 按规则拆出，页面和字段以 Excel 为准；"
            "界面原型转 hopkit-imagegen，流程图美化转 hopkit-image-edit。", 8, False, "宋体", "808080")

    doc.save(str(path))


# ---------- 命令 ----------

def load(a, need_file=True):
    f = getattr(a, "file", None)
    if f:
        return analyze(hk.need_file(f, ".md", ".txt", ".docx"))
    cands = sorted(Path.cwd().glob("PRD解析*.json"), key=lambda x: x.stat().st_mtime, reverse=True)
    if not cands:
        raise hk.UserError("当前目录没有 PRD解析.json，先跑：pd.py parse PRD.md")
    j = cands[0]
    if j.name != ANALYSIS_JSON:
        print(f"（用的是最近一次解析：{j.name}）")
    return json.loads(j.read_text(encoding="utf-8"))


def cmd_parse(a):
    src = hk.need_file(a.file, ".md", ".txt", ".docx")
    d = analyze(src)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / ANALYSIS_JSON)
    out.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")

    print(f"标题：{d['标题']}")
    print("角色：" + ("、".join(r["角色"] for r in d["目标用户"]) or "没读到（要有「目标用户 / 角色」一节）"))
    print(f"功能点 {d['统计']['功能点']} 个，字段 {d['统计']['字段']} 个，页面 {d['统计']['页面']} 个，"
          f"状态 {d['统计']['状态']} 个")
    print("\n功能点（按标题层级）：")
    for i, f in enumerate(d["功能点"], 1):
        print(f" {i:>2}. [{f['层级']}] {f['名称']}　页面：{f['所属页面']}" + (f"　{f['优先级']}" if f["优先级"] else ""))
    print("\n字段：")
    for i, f in enumerate(d["字段"], 1):
        t = f["类型"] or "（没写）"
        print(f" {i:>2}. {f['字段名']}　{t}　{f['必填'] or '必填未写'}　{f['长度/格式'] or ''}　{f['所属页面']}")
    if d["状态"]:
        print("\n状态：" + "、".join(d["状态"]))
    fl = d["流程"]
    print(f"流程：步骤 {len(fl['步骤'])} 条，分支 {len(fl['分支'])} 条，异常 {len(fl['异常'])} 条，权限 {len(fl['权限'])} 条")
    print(f"\n已存：{out}")
    print("接着跑：pd.py pages（页面清单）、fields（字段表）、flow（状态与流程）、check（缺漏检查）")
    return 0


def cmd_pages(a):
    d = load(a)
    rows = [page_row(p, i) for i, p in enumerate(d.get("页面", []), 1)]
    if not rows:
        raise hk.UserError("没读到页面：PRD 里要有「XX页」这样的小标题，或者按模块分节")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / PAGES_XLSX)
    write_xlsx(out, "页面清单", PAGES_HEAD, rows, PAGES_W)
    print(f"页面 {len(rows)} 个：")
    for r in rows:
        mark = []
        if "待补" in str(r[4]):
            mark.append("元素待补")
        if "待补" in str(r[6]):
            mark.append("空态待补")
        if "待补" in str(r[7]):
            mark.append("异常态待补")
        print(f"  - {r[1]}" + ("（" + "、".join(mark) + "）" if mark else "　✔"))
    print(f"\n已存：{out}")
    print("列：" + " / ".join(PAGES_HEAD))
    return 0


def cmd_fields(a):
    d = load(a)
    rows = [field_row(f, i) for i, f in enumerate(d.get("字段", []), 1)]
    if not rows:
        raise hk.UserError("没读到字段：PRD 里要有一张「字段 / 名称 / 类型 / 必填」开头的表，或者「- 字段名：类型，必填」这样的列表")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / FIELDS_XLSX)
    write_xlsx(out, "字段表", FIELDS_HEAD, rows, FIELDS_W, "C2")
    miss = [r for r in rows if "推断" in str(r[8])]
    print(f"字段 {len(rows)} 个，其中 {len(miss)} 个没写类型、按字段名推断："
          + ("、".join(r[1] for r in miss) if miss else "无"))
    print(f"已存：{out}")
    print("列：" + " / ".join(FIELDS_HEAD))
    return 0


def cmd_flow(a):
    d = load(a)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / FLOW_DOCX)
    write_docx(out, d)
    print(f"状态 {len(d.get('状态', []))} 个，流程步骤 {len(d.get('流程', {}).get('步骤', []))} 条，"
          f"分支 {len(d.get('流程', {}).get('分支', []))} 条，页面 {len(d.get('页面', []))} 个")
    print(f"已存：{out}")
    print("里面六节：权限矩阵、主流程、分支与判定、状态流转、异常处理、待确认清单")
    return 0


def cmd_check(a):
    d = load(a)
    items = check_items(d)
    lines = [f"检查：{Path(d.get('源文件', '')).name}（{d.get('标题', '')}）", ""]
    bad = 0
    for lv, tag, subj, fix in items:
        bad += lv == "✘"
        lines.append(f"{lv} 【{tag}】{subj}")
        lines.append(f"   补法：{fix_text(fix)}")
        lines.append("")
    if not items:
        lines.append("✔ 没查出缺漏。")
        lines.append("")
    lines.append(f"共 {len(items)} 条：✘ {bad} 条必须补，⚠ {len(items) - bad} 条建议补。")
    text = "\n".join(lines)
    print(text)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / CHECK_TXT)
    out.write_text(text + "\n", encoding="utf-8")
    print(f"\n已存：{out}")
    return 0


SAMPLE_TEXT = """# 员工报销系统 PRD（v0.9）

## 一、背景与目标
公司现在报销靠微信群发 Excel，财务每月手工汇总两天。目标是把提单、审批、打款全流程搬到线上，
员工平均提单时间从 15 分钟降到 5 分钟，财务汇总时间从 2 天降到半天。

## 二、目标用户与角色
- 员工：提交报销单、查进度、撤回还没审批的单据。
- 主管：审批本部门员工提交的报销单，可以批量通过。
- 财务：复核已审批的单据、打款、导出月度明细。
- 管理员：维护费用科目和审批额度。

## 三、功能需求

### 3.1 报销单列表页
入口：从「工作台 → 财务 → 我的报销」进入。
权限：员工只看自己的单据；主管看本部门；财务和管理员看全部。
页面元素：状态筛选、时间范围筛选、关键词搜索、列表（单号、事由、金额、状态、提交时间）、分页、「新建报销」按钮。
正常态：按提交时间倒序，每页 20 条，状态用颜色区分。
空态：显示「还没有报销单」，下面放「新建报销」按钮。
异常态：加载失败显示「加载失败，点这里重试」。
埋点：列表曝光、筛选次数、列表到详情的点击率。

### 3.2 新建报销页
入口：列表页右上角「新建报销」，或首页快捷入口。
权限：员工、主管、财务都可以为自己提单。
页面元素：报销事由、费用归属部门、费用明细表格、发票上传、合计金额、备注、「提交」「存草稿」按钮。
正常态：费用明细行可以增删，合计金额自动计算。
异常态：提交失败保留已填内容并提示原因。

#### 3.2.1 费用明细
每行一个费用项，可以增删，最多 30 行。字段：
- 费用科目：枚举，必填，从管理员维护的科目里选
- 发生日期：日期，必填，不能晚于今天
- 金额：金额，必填，两位小数，单行不超过 5000

#### 3.2.2 上传发票
支持 jpg、png、pdf，单个不超过 5MB，最多 10 张。OCR 自动带出金额和发票号，识别不出来让用户手填。

### 3.3 报销单详情页
入口：列表点任意一行进入。
权限：员工看自己的；主管看本部门的；财务看全部。
页面元素：单据信息、费用明细、发票缩略图、审批记录时间线、「撤回」「复制新建」按钮。
正常态：显示完整信息，审批记录按时间正序。
空态：不适用，详情页一定能取到单据。
异常态：单据已被撤回或删除时提示「该单据已失效」并退回列表。
埋点：详情曝光、撤回点击、复制新建点击。

### 3.4 审批页
入口：主管从「待办」进入，或者在列表里勾选后批量审批。
权限：主管只能审批本部门，财务不能审批。
页面元素：待审批列表、单据摘要、通过和驳回按钮、驳回原因输入、批量通过。
正常态：单条审批后刷新列表，下一条自动展开。
异常态：别人已经处理过这张单时提示「该单据已被处理」，并刷新列表。
埋点：审批耗时、通过率、驳回原因分布。

## 四、状态与流程
状态：草稿、待审批、已驳回、待打款、已打款。
1. 员工提交报销单，状态从草稿变为待审批。
2. 主管审批通过，状态变为待打款，进入财务待办。
3. 主管驳回，状态变为已驳回，员工可以修改后重新提交。
4. 财务打款完成，状态变为已打款，单据锁定不可再改。
5. 如果单笔金额超过 5000 元，则先由部门总监审批，再进入财务。
6. 如果同一员工当月提交超过 10 单，则提示「本月单据较多，建议合并提交」。

## 五、字段说明
| 字段 | 类型 | 必填 | 长度/格式 | 默认值 | 说明 |
|---|---|---|---|---|---|
| 单号 | 编号 | 是 | 18 位 | 系统生成 | BR + 年月日 + 6 位流水 |
| 报销事由 | 文本 | 是 | 最长 50 字 | 空 | 员工填写，描述这笔费用的用途 |
| 费用科目 | 枚举 | 是 | 科目表 | 空 | 管理员维护 |
| 发生日期 | 日期 | 是 | yyyy-mm-dd | 今天 | 不能晚于提交日期 |
| 报销金额 | 金额 | 是 | 两位小数 | 空 | 费用明细合计，自动计算 |
| 发票金额 |  | 是 | 两位小数 | 空 | 发票 OCR 带出，可手改 |
| 收款账号 | 文本 | 是 | 16-19 位 | 员工档案 | 打款用，变更要走财务审核 |
| 附件 | 图片 | 否 | jpg/png/pdf，≤5MB，≤10 张 | 空 | 发票照片 |
| 备注 | 文本 | 否 | 最长 200 字 | 空 | 补充说明 |

## 六、权限说明
- 员工：只能看和操作自己的单据，不能看别人的。
- 主管：可以看和审批本部门的单据，不能跨部门。
- 财务：可以复核、打款、导出，不能修改单据内容。
- 管理员：维护科目和额度，不能审批。

## 七、异常处理
- 提交失败：提示失败原因，保留已填内容。
- 上传失败：单张失败不影响其他张，失败的标红可以单独重传。
- 无权限：提示「你没有该操作权限」，退回列表。

## 八、非功能需求
- 列表加载不超过 2 秒，单次查询不超过 500 条。
- 支持 500 人同时在线。
"""


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / SAMPLE_MD)
    out.write_text(SAMPLE_TEXT, encoding="utf-8")
    d = analyze(out)
    print(f"已造示例：{out}")
    print(f"这份示例里有 {d['统计']['功能点']} 个功能点、{d['统计']['字段']} 个字段、"
          f"{d['统计']['页面']} 个页面、{d['统计']['状态']} 个状态；故意留了几处缺漏给 check 查。")
    print("接着跑：pd.py parse " + out.name)
    return 0


def doctor():
    try:
        import docx
        dv = getattr(docx, "__version__", "?")
    except ImportError:
        dv = "没装"
    try:
        import openpyxl
        ov = openpyxl.__version__
    except ImportError:
        ov = "没装"
    try:
        rs = hk.routes()
    except (OSError, ValueError, KeyError):
        rs = json.loads((Path(__file__).resolve().parent.parent / "references" / "routes.json")
                        .read_text(encoding="utf-8"))
    skills = list(dict.fromkeys(r["skill"] for r in rs))
    have = [x for x in skills if hk.installed(x)]
    print(f"Python {sys.version.split()[0]}，python-docx {dv}，openpyxl {ov}")
    print(f"关联技能 {len(skills)} 个，同目录已装 {len(have)} 个" + ("：" + "、".join(have) if have else ""))
    print("这个技能在本机跑，不联网、不用 Key、不调模型；解析全按标题层级、表格和关键词的规则。")
    if "没装" in (dv, ov):
        print("缺依赖：pip install python-docx openpyxl")
        print("结论：缺东西，先把上面两个装上。")
    else:
        print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pd.py", description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("parse", help="读 PRD，拆功能点、字段、状态，存 PRD解析.json")
    c.add_argument("file", help="PRD 文件（.md / .txt / .docx）")
    c.add_argument("--out")
    c = s.add_parser("pages", help="出页面清单.xlsx")
    c.add_argument("file", nargs="?", help="PRD 文件；不给就读当前目录的 PRD解析.json")
    c.add_argument("--out")
    c = s.add_parser("fields", help="出字段表.xlsx")
    c.add_argument("file", nargs="?")
    c.add_argument("--out")
    c = s.add_parser("flow", help="出状态与流程.docx")
    c.add_argument("file", nargs="?")
    c.add_argument("--out")
    c = s.add_parser("check", help="查 PRD 的缺漏，逐条给补法")
    c.add_argument("file", nargs="?")
    c.add_argument("--out")
    c = s.add_parser("sample", help="造一份示例 PRD.md")
    c.add_argument("--out")
    return hk.run(p, {"parse": cmd_parse, "pages": cmd_pages, "fields": cmd_fields,
                      "flow": cmd_flow, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
