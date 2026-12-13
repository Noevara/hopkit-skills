"""读教案 / 说课稿 / 试讲稿（Markdown 风格的文字），整理成结构，核对时间和写法。"""
from __future__ import annotations

import re

import hk_route as hk

ALIAS = {
    "教材分析": ("说教材", "教材分析", "教材"),
    "学情分析": ("说学情", "学情分析", "学情", "学生情况"),
    "教学目标": ("说教学目标", "说目标", "教学目标", "核心素养目标", "学习目标", "目标"),
    "重难点": ("说教学重难点", "说重难点", "教学重难点", "重难点", "重点难点"),
    "教学重点": ("说教学重点", "教学重点", "重点"),
    "教学难点": ("说教学难点", "教学难点", "难点"),
    "教学方法": ("说教法学法", "说教法和学法", "说教法", "说学法", "教法学法", "教学方法", "教法", "学法"),
    "教学准备": ("教学准备", "教具准备", "课前准备", "教具", "准备"),
    "教学过程": ("说教学过程", "教学过程", "教学流程", "过程"),
    "板书设计": ("说板书设计", "说板书", "板书设计", "板书"),
    "作业布置": ("作业布置", "作业设计", "布置作业", "作业"),
    "教学反思": ("说教学反思", "教学反思", "反思", "教学评价", "说评价"),
}
META_KEYS = ("学科", "年级", "课时", "时长", "课型", "教材", "执教", "授课人", "姓名", "学校", "日期", "类型", "版本", "单元")
KINDS = ("教案", "说课", "试讲")
CPM = {"说课": 220, "试讲": 200, "教案": 200}
MIN_RE = re.compile(r"[（(]\s*约?\s*(\d+(?:\.\d+)?)\s*(?:分钟|分|min|['′])\s*[)）]|(?:约\s*)?(\d+(?:\.\d+)?)\s*(?:分钟|min)\s*$")
ROLE = (("教师", ("教师", "老师", "师", "T")), ("学生", ("学生", "生", "S")),
        ("意图", ("设计意图", "意图")))


def norm_section(h):
    h = re.sub(r"^[一二三四五六七八九十\d]+\s*[、.．)）]\s*", "", h.strip())
    h = h.strip("：: ")
    for key, names in ALIAS.items():
        if h in names:
            return key, h
    for key, names in ALIAS.items():
        if any(h.startswith(n) for n in names if len(n) >= 2):
            return key, h
    return None, h


def minutes_of(h):
    m = MIN_RE.search(h)
    if not m:
        return h.strip(), None
    v = float(m[1] or m[2])
    return MIN_RE.sub("", h).strip(" ：:，,"), (int(v) if v == int(v) else v)


def role_of(line):
    for role, names in ROLE:
        for n in names:
            m = re.match(rf"^{re.escape(n)}\s*[：:]\s*(.*)$", line)
            if m:
                return role, m[1]
    return None, line


class Step:
    def __init__(self, name, mins, line):
        self.name, self.mins, self.line = name, mins, line
        self.cols = {"教师": [], "学生": [], "意图": []}
        self.raw = []


class Doc:
    def __init__(self):
        self.title = ""
        self.meta = {}
        self.sections = []
        self.steps = []
        self.kind = "教案"

    def sec(self, key):
        for k, name, lines in self.sections:
            if k == key:
                return lines
        return None

    def sec_text(self, key):
        lines = self.sec(key)
        return "\n".join(lines).strip() if lines else ""


CN = "一二三四五六七八九十"
STEP_RE = re.compile(rf"^(?:[（(][{CN}\d]+[)）]|第[{CN}\d]+环节|环节[{CN}\d]+|[{CN}]+[、.．]|\d+[、.．])\s*[：:]?\s*(\S.{{0,24}})$")


def _cells(line):
    return [c.strip() for c in line.strip().strip("|").split("|")]


def normalize(text):
    """Word 里常见写法转成 ## / ###：「一、教学目标」这种普通段落、表格式教案"""
    if re.search(r"^\s*##\s", text, re.M):
        return text
    out, in_proc, cols = [], False, None
    for raw in text.splitlines():
        t = raw.strip()
        if t.startswith("|") and t.endswith("|"):
            cs = _cells(t)
            if any("教师活动" in c for c in cs):
                cols = cs
                if not in_proc:
                    out.append("## 教学过程")
                    in_proc = True
                continue
            if cols and len(cs) == len(cols) and cs[0]:
                row = dict(zip(cols, cs))
                name = next((v for k, v in row.items() if "环节" in k or "步骤" in k), cs[0])
                tm = next((v for k, v in row.items() if "时间" in k or "时长" in k), "")
                tm = re.sub(r"\s+", "", tm)
                out.append(f"### {name}" + (f"（{tm}）" if re.search(r"\d", tm) and "分" in tm else
                                             f"（{tm}分钟）" if re.fullmatch(r"\d+(?:\.\d+)?", tm) else ""))
                for k, lab in (("教师", "教师"), ("学生", "学生"), ("意图", "设计意图")):
                    v = next((v for kk, v in row.items() if k in kk), "")
                    if v:
                        out.append(f"{lab}：{v}")
                continue
            cols = None
            if len(cs) == 4 and re.sub(r"\s", "", cs[0]) in META_KEYS + ("课题",):
                for i in (0, 2):
                    k, v = re.sub(r"\s", "", cs[i]), cs[i + 1]
                    if k == "课题" and v:
                        out.insert(0, f"# {v}")
                    elif k in META_KEYS and v:
                        out.append(f"{k}：{v}")
                continue
            if len(cs) >= 2 and norm_section(cs[0])[0]:
                in_proc = norm_section(cs[0])[0] == "教学过程"
                out.append(f"## {cs[0]}")
                out.extend(c for c in cs[1:] if c)
                continue
            for i in range(0, len(cs) - 1, 2):
                k, v = re.sub(r"\s", "", cs[i]), cs[i + 1]
                if k == "课题" and v:
                    out.insert(0, f"# {v}")
                elif k in META_KEYS and v:
                    out.append(f"{k}：{v}")
            continue
        m = re.match(rf"^(?:[{CN}]+\s*[、.．]|第[{CN}]+部分|\d+\s*[、.．])?\s*([^：:，。；]{{2,12}}?)\s*[：:]?$", t)
        if m and len(t) <= 16 and norm_section(m[1])[0]:
            in_proc = norm_section(m[1])[0] == "教学过程"
            out.append(f"## {m[1]}")
            continue
        m = re.match(rf"^(?:[{CN}]+\s*[、.．]|\d+\s*[、.．])\s*(.{{2,12}}?)\s*[：:]\s*(\S.*)$", t)
        if m and norm_section(m[1])[0]:
            in_proc = norm_section(m[1])[0] == "教学过程"
            out += [f"## {m[1]}", m[2]]
            continue
        if in_proc:
            m = STEP_RE.match(t)
            if m and not re.search(r"[。？！]$", t):
                out.append(f"### {m[1]}")
                continue
        out.append(raw)
    return "\n".join(out)


def parse(text, kind=None):
    text = normalize(text)
    d = Doc()
    cur = None
    step = None
    for no, raw in enumerate(text.splitlines(), 1):
        s = raw.rstrip()
        t = s.strip()
        if not t:
            if cur is not None and cur[2] and cur[2][-1] != "":
                cur[2].append("")
            continue
        m = re.match(r"^#\s+(.*)$", t)
        if m and not d.title:
            d.title = m[1].strip()
            continue
        m = re.match(r"^##\s+(.*)$", t)
        if m:
            key, name = norm_section(m[1])
            cur = (key, name, [])
            d.sections.append(cur)
            step = None
            continue
        m = re.match(r"^#{3,6}\s+(.*)$", t)
        if m and cur is not None and cur[0] == "教学过程":
            name, mins = minutes_of(m[1])
            step = Step(name, mins, no)
            d.steps.append(step)
            cur[2].append(t)
            continue
        if cur is None:
            mm = re.match(r"^[-*•]?\s*([^：:\s]{2,4})\s*[：:]\s*(.*)$", t)
            if mm and mm[1] in META_KEYS:
                d.meta[mm[1]] = mm[2].strip()
                continue
            if not d.title:
                d.title = t
                continue
            d.meta.setdefault("说明", "")
            d.meta["说明"] = (d.meta["说明"] + " " + t).strip()
            continue
        cur[2].append(t)
        if step is not None:
            role, body = role_of(re.sub(r"^[-*•]\s+", "", t))
            step.raw.append(t)
            step.cols[role or "教师"].append(body)
    while d.sections and d.sections[-1][2] and d.sections[-1][2][-1] == "":
        d.sections[-1][2].pop()
    for _, _, lines in d.sections:
        while lines and lines[-1] == "":
            lines.pop()
    for k in ("说课", "试讲"):
        if d.title.startswith(k):
            d.kind = k
            d.title = re.sub(rf"^{k}(稿)?\s*[：:]?\s*", "", d.title)
    d.title = re.sub(r"^(课题|教案)\s*[：:]\s*", "", d.title)
    if re.fullmatch(r"《[^《》]+》", d.title):
        d.title = d.title[1:-1]
    t = d.meta.get("类型", "")
    for k in KINDS:
        if k in t:
            d.kind = k
    if kind:
        d.kind = kind
    elif "类型" not in d.meta and d.kind == "教案" and sum(1 for _, n, _ in d.sections if n.startswith("说")) >= 2:
        d.kind = "说课"
    if not d.sections and not d.steps:
        raise hk.UserError("没读到内容：用「## 教学目标」「## 教学过程」这样的二级标题分段，环节用「### 导入（5 分钟）」")
    return d


def split_kd(d):
    """重点、难点：分开写的直接取；合在「重难点」里的按「重点：」「难点：」拆"""
    zd, nd = d.sec_text("教学重点"), d.sec_text("教学难点")
    both = d.sec_text("重难点")
    if both and not (zd and nd):
        cur = None
        parts = {"重点": [], "难点": []}
        for ln in both.splitlines():
            m = re.match(r"^[-*•\d.、\s]*(?:教学)?(重点|难点)\s*[：:]?\s*(.*)$", ln)
            if m:
                cur = m[1]
                if m[2]:
                    parts[cur].append(m[2])
            elif cur:
                parts[cur].append(ln)
        zd = zd or "\n".join(parts["重点"]).strip()
        nd = nd or "\n".join(parts["难点"]).strip()
    return zd, nd


def spoken(text):
    """估算口头字数：去掉【】里的动作提示、Markdown 符号；英文按词算"""
    t = re.sub(r"【[^】]*】|\[[^\]]*\]", "", text)
    t = re.sub(r"^#+\s*.*$", "", t, flags=re.M)
    t = re.sub(r"^\s*(?:[-*•]|\d+[.、])\s*", "", t, flags=re.M)
    t = re.sub(r"^\s*(?:教师|老师|师|学生|生|设计意图|意图)\s*[：:]", "", t, flags=re.M)
    cjk = len(re.findall(r"[一-鿿]", t))
    words = len(re.findall(r"[A-Za-z]+|\d+(?:\.\d+)?", t))
    return cjk + words


def total_minutes(d, override=None):
    if override:
        return override, "命令行"
    for k in ("时长", "课时"):
        v = d.meta.get(k, "")
        m = re.search(r"(\d+(?:\.\d+)?)\s*(?:分钟|min)", v)
        if m:
            return float(m[1]), k
    if d.kind == "说课":
        return 15, "默认"
    if d.kind == "试讲":
        return 10, "默认"
    g = d.meta.get("年级", "") + d.meta.get("学科", "")
    if "小学" in g or re.search(r"[一二三四五六]年级", g):
        return 40, "默认（小学）"
    n = 1
    m = re.search(r"(\d+)\s*课时", d.meta.get("课时", ""))
    if m:
        n = int(m[1])
    return 45 * n, "默认"


TEACHER_SUBJ = re.compile(r"(使学生|让学生|培养学生|引导学生|帮助学生|提高学生|激发学生|教给学生|教会学生)")
VAGUE = re.compile(r"^(?:[-*•\d.、（()）\s]*)(?:了解|理解|掌握|知道|体会|感受|领会)[^，。；]{0,6}$")


def check(d, override=None):
    out = []
    total, src = total_minutes(d, override)
    has = {k for k, _, _ in d.sections}
    if d.kind == "教案":
        need = [("教学目标", "✘"), ("教学过程", "✘"), ("板书设计", "提醒"), ("作业布置", "提醒")]
        if not ({"教学重点", "教学难点", "重难点"} & has):
            out.append(("✘", "没写教学重点、难点", "加「## 教学重点」「## 教学难点」"))
    elif d.kind == "说课":
        need = [("教材分析", "✘"), ("学情分析", "✘"), ("教学目标", "✘"), ("教学方法", "✘"), ("教学过程", "✘"),
                ("板书设计", "提醒")]
        if not ({"教学重点", "教学难点", "重难点"} & has):
            out.append(("✘", "说课没说重难点", "加「## 说教学重难点」，说清为什么定它、怎么突破"))
    else:
        need = [("教学过程", "提醒")]
    for key, lv in need:
        if key not in has:
            out.append((lv, f"少了「{key}」", ""))
    goals = d.sec("教学目标") or []
    for ln in goals:
        if TEACHER_SUBJ.search(ln):
            out.append(("提醒", f"目标「{ln[:24]}」主语是老师", "目标写学生学完能做到什么：「学生能……」，不写「使学生」「培养学生」"))
            break
    vague = [ln for ln in goals if VAGUE.match(ln)]
    if vague:
        out.append(("提醒", f"目标「{vague[0].strip(' -*')}」太空", "写清楚学生能做出什么：能说出、能用……解释、能写出一段……"))
    zd, nd = split_kd(d)
    if zd and nd and re.sub(r"\W", "", zd) == re.sub(r"\W", "", nd):
        out.append(("提醒", "重点和难点写得一模一样", "难点写学生容易卡住的地方，和重点区分开"))
    if d.kind in ("教案", "试讲") and d.steps:
        known = [s for s in d.steps if s.mins is not None]
        if not known:
            out.append(("提醒", "环节没写时间", "写成「### 导入（5 分钟）」，才好核对总时长"))
        else:
            s = sum(x.mins for x in known)
            miss = [x.name for x in d.steps if x.mins is None]
            if miss:
                out.append(("提醒", f"这几个环节没写时间：{'、'.join(miss)}", ""))
            if abs(s - total) > 0.01 and not miss:
                lv = "✘" if abs(s - total) >= 3 else "提醒"
                out.append((lv, f"各环节加起来 {s:g} 分钟，{'课时' if d.kind == '教案' else '试讲'}是 {total:g} 分钟（{src}）",
                            "多了要删，少了补练习或小结"))
            big = [x for x in known if x.mins > 0.6 * total and len(d.steps) > 2]
            if big:
                out.append(("提醒", f"「{big[0].name}」占了 {big[0].mins:g} 分钟", "一个环节太长，拆成几步，中间安排学生活动"))
        if d.kind == "教案":
            nost = [x.name for x in d.steps if not x.cols["学生"]]
            if len(nost) == len(d.steps) and len(d.steps) >= 2:
                out.append(("提醒", "整节课没写学生活动", "每个环节写一行「学生：……」，表格式教案要用"))
            elif nost and len(nost) * 2 > len(d.steps):
                out.append(("提醒", f"这几个环节没写学生做什么：{'、'.join(nost[:4])}", ""))
    if d.kind in ("说课", "试讲"):
        body = "\n".join(ln for _, _, lines in d.sections for ln in lines)
        n = spoken(body)
        est = n / CPM[d.kind]
        if est > total * 1.05:
            out.append(("✘", f"全文约 {n} 字，按每分钟 {CPM[d.kind]} 字要讲 {est:.1f} 分钟，限时 {total:g} 分钟（{src}）",
                        f"删到 {int(total * CPM[d.kind])} 字以内"))
        elif est < total * 0.6:
            out.append(("提醒", f"全文约 {n} 字，只够讲 {est:.1f} 分钟，限时 {total:g} 分钟", "说得太快会显得单薄，教学过程那段多展开"))
        if d.kind == "试讲":
            for x in d.steps:
                if x.mins:
                    e = spoken("\n".join(x.raw)) / CPM["试讲"]
                    if e > x.mins * 1.5 + 0.5:
                        out.append(("提醒", f"「{x.name}」写 {x.mins:g} 分钟，稿子要讲约 {e:.1f} 分钟", "压一压"))
            if "【" not in body and "板书" not in body:
                out.append(("提醒", "稿子里没有板书提示", "在要写板书的地方加「【板书：……】」，试讲时别忘了转身写"))
            if not re.search(r"同学们|请.{0,6}(?:同学|大家)|大家", body):
                out.append(("提醒", "没有和学生的互动", "无生试讲也要有提问、请同学回答、表扬这些话"))
    if d.kind == "说课":
        proc = d.sec_text("教学过程")
        if proc and spoken(proc) < spoken("\n".join(ln for _, _, l in d.sections for ln in l)) * 0.35:
            out.append(("提醒", "教学过程那段太短", "说课的重点在教学过程，一般占一半左右时间"))
    board = d.sec("板书设计") or []
    if len([x for x in board if x.strip()]) > 14:
        out.append(("提醒", f"板书有 {len(board)} 行", "板书太多写不完，留关键词和结构"))
    return out


def time_table(d):
    rows = []
    for key, name, lines in d.sections:
        n = spoken("\n".join(lines))
        rows.append((name, n, n / CPM[d.kind]))
    return rows
