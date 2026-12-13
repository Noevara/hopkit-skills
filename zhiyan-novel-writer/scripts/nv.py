"""番茄小说·网文写作：本机管书稿（设定、人物卡、章节），统计字数和日更进度，检查章节编号、人设前后对不上、名字写错、
重复段落、套路词太多、段落太长、章节没写完、平台容易卡审核的字眼，合成上传用的 txt 或 Word。不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from collections import Counter
from pathlib import Path

import hk_route as hk

CN_NUM = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
CN_UNIT = {"十": 10, "百": 100, "千": 1000, "万": 10000}
HEAD = re.compile(r"^\s*(?:#{1,3}\s*)?第\s*([0-9０-９]+|[零〇一二两三四五六七八九十百千万]+)\s*[章节回]\s*[:：、.\s]*(.*?)\s*$")
TEXT_EXT = (".md", ".txt", ".docx")
LOG = ".写作记录.json"

SETTING = """# {name}

一句话简介：（谁，在什么处境下，要做成什么事，最大的阻碍是什么）
类型：{genre}
标签：（比如 都市、逆袭、系统、甜宠，3～5 个）
每章字数：{words}
更新：每天 {daily} 字

## 卖点
- 开头三章的钩子：
- 主角的金手指 / 特别之处：
- 读者追下去的理由：

## 人物
（一行一个：名字：性别，年龄，外号或别名，身份，性格、外貌里要前后一致的地方。check 会按这里核对）
- 林晚：女，24岁，外号 晚晚，市局法医，左撇子
- 陆沉：男，28岁，别名 陆队，刑侦支队长

## 世界观和规则
（力量体系、等级、货币、地名；写死了的规矩后面不能自己打破）

## 大纲
### 第一卷：（卷名）
- 第1～10章：
- 第11～30章：

## 伏笔记录
（埋在哪一章、打算在哪一章收）
"""

CHAPTER_TIP = """（这里写第 1 章正文。文件名照「第0001章 标题.md」起，一章一个文件；写完跑 stats 看字数、check 查问题。）
"""

# 网文里用多了显得水、显得套路的说法（每万字出现太多次才提示）
CLICHE = ["嘴角勾起一抹", "嘴角微微上扬", "眼中闪过一丝", "眼底闪过一丝", "倒吸一口凉气", "倒吸了一口凉气", "心中一动", "心中一凛", "心头一震",
          "不由得", "不禁", "微微一笑", "淡淡地说", "淡淡道", "冷冷地说", "冷冷道", "冷哼一声", "深吸一口气", "深吸了一口气", "下一秒",
          "与此同时", "就在这时", "就在此时", "仿佛", "似乎", "一股莫名的", "涌上心头", "嘴角抽了抽", "眉头紧锁", "瞳孔一缩", "瞳孔猛地一缩",
          "脸色一变", "众人哗然", "全场寂静", "一片死寂", "恐怖如斯", "竟然", "居然", "缓缓开口", "沉声道", "目光如炬", "意味深长"]
CLICHE_LIMIT = 4.0  # 每万字超过这么多次才提

# 平台审核容易卡的字眼（只作提醒，各平台的规则以平台公布的为准）
SENSITIVE = [
    ("低俗、擦边", r"做爱|性爱|性交|裸体|全裸|赤裸裸地躺|乳房|胸部挺|下体|呻吟|床戏|一夜情|约炮|嫖|卖淫|妓女|援交|春药|迷奸|强奸|轮奸|调教|SM"),
    ("血腥、虐杀细节", r"开膛破肚|肠子流|脑浆|剥皮|碎尸|分尸|肢解|挖出眼|活埋|凌迟|虐杀|虐猫|虐狗"),
    ("毒品、赌博", r"冰毒|海洛因|大麻|摇头丸|K粉|吸毒|贩毒|制毒|赌场|赌博|网赌|百家乐|老虎机|下注赢"),
    ("自杀、自残", r"自杀|自残|割腕|跳楼自尽|上吊|轻生"),
    ("迷信、邪教", r"邪教|招魂|下蛊|降头|符咒害人"),
    ("现实机构、人物", r"国家主席|总书记|政治局|中南海|公安部长|市委书记|省委书记"),
]
PLACEHOLDER = re.compile(r"×{2,}|[xX]{3,}|XX(?![a-zA-Z])|TODO|待补|待写|此处[^。\n]{0,8}(?:补|写)|【[^】]{0,10}(?:补|写|待)[^】]{0,10}】|\(\s*\)|（\s*）")
END_OK = set("。！？!?…”」』）)~～—*")


# ---------- 读书稿 ----------

def cn2int(s):
    s = s.translate(str.maketrans("０１２３４５６７８９", "0123456789"))
    if s.isdigit():
        return int(s)
    total, sect, num = 0, 0, 0
    for ch in s:
        if ch in CN_NUM:
            num = CN_NUM[ch]
        elif ch == "万":
            total += (sect + num) * 10000
            sect, num = 0, 0
        elif ch in CN_UNIT:
            sect += (num or 1) * CN_UNIT[ch]
            num = 0
    return total + sect + num


def count(s):
    return len(re.sub(r"\s", "", s))


def natural_key(p):
    m = HEAD.match(p.stem)
    if m:
        return (0, cn2int(m[1]), p.name)
    return (1, [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", p.stem)], p.name)


def split_text(text, source):
    """一个文件里按「第 N 章」拆开"""
    chs, cur = [], None
    for line in text.splitlines():
        m = HEAD.match(line)
        if m and len(line.strip()) <= 40:
            cur = {"no": cn2int(m[1]), "title": m[2].strip(), "lines": [], "src": source}
            chs.append(cur)
        elif cur is not None:
            cur["lines"].append(line)
        elif line.strip():
            cur = {"no": None, "title": "（第一章之前的内容）", "lines": [line], "src": source}
            chs.append(cur)
    return chs


def load_book(path):
    """返回 (书稿文件夹或 None, 章节列表, 设定文字)"""
    p = Path(path).expanduser()
    if not p.exists():
        raise hk.UserError(f"找不到：{path}")
    setting = ""
    if p.is_file():
        if p.suffix.lower() not in TEXT_EXT:
            raise hk.UserError(f"{p.name} 不是 txt / md / Word 文件")
        chs = split_text(hk.read_text(p), p.name)
        root = None
    else:
        root = p
        for name in ("设定.md", "设定.txt", "设定.docx", "大纲.md", "人物.md"):
            if (p / name).is_file():
                setting += "\n" + hk.read_text(p / name)
        d = p / "章节" if (p / "章节").is_dir() else p
        files = sorted((f for f in d.iterdir() if f.suffix.lower() in TEXT_EXT and not f.name.startswith((".", "~"))
                        and f.stem not in ("设定", "大纲", "人物") and not f.stem.startswith("合集")), key=natural_key)
        chs = []
        for f in files:
            text = hk.read_text(f)
            m = HEAD.match(f.stem)
            sub = split_text(text, f.name)
            if len([c for c in sub if c["no"] is not None]) > 1:
                chs += sub
                continue
            lines = text.splitlines()
            title = m[2].strip() if m else f.stem
            if lines and HEAD.match(lines[0]) and len(lines[0].strip()) <= 40:
                mm = HEAD.match(lines[0])
                title = mm[2].strip() or title
                lines = lines[1:]
            chs.append({"no": cn2int(m[1]) if m else None, "title": title, "lines": lines, "src": f.name})
    for c in chs:
        while c["lines"] and not c["lines"][0].strip():
            c["lines"].pop(0)
        while c["lines"] and not c["lines"][-1].strip():
            c["lines"].pop()
        c["text"] = "\n".join(c["lines"])
        c["paras"] = [x.strip() for x in c["lines"] if x.strip()]
        c["words"] = count(c["text"])
    chs = [c for c in chs if c["words"] or c["no"] is not None]
    if not chs:
        raise hk.UserError("没读到章节。一章一个文件（第0001章 标题.md），或者一个 txt 里用「第1章 标题」分开")
    return root, chs, setting


def label(c):
    return f"第{c['no']}章" if c["no"] is not None else c["src"]


# ---------- 人物卡 ----------

def parse_people(setting):
    people = []
    block = re.search(r"#+\s*人物[^\n]*\n(.*?)(?=\n#+\s|\Z)", setting, re.S)
    if not block:
        return people
    for line in block[1].splitlines():
        m = re.match(r"^\s*[-*·•]?\s*([一-鿿A-Za-z·]{2,6})\s*[:：]\s*(.+)$", line)
        if not m:
            continue
        name, rest = m[1], m[2]
        g = re.search(r"(?<![一-鿿])(男|女)(?:性|生)?(?=[，,、；;\s]|$)", rest)
        age = re.search(r"(\d{1,3})\s*岁", rest)
        alias = []
        for a in re.finditer(r"(?:外号|别名|又叫|昵称|小名|绰号|人称)\s*[:：]?\s*([^，,；;。]+)", rest):
            alias += [x for x in re.split(r"[、/\s]+", a[1].strip()) if 2 <= len(x) <= 6]
        people.append({"name": name, "gender": g[1] if g else None, "age": int(age[1]) if age else None, "alias": alias})
    return people


_PY = {}


def py1(ch):
    if ch not in _PY:
        try:
            from pypinyin import lazy_pinyin
            _PY[ch] = lazy_pinyin(ch)[0] if "一" <= ch <= "鿿" else ch
        except ImportError:
            _PY[ch] = ch
    return _PY[ch]


def name_typos(chs, people):
    """和人物名字读音一样、字不一样的写法（林晚 → 林婉）"""
    out = []
    names = {n for p in people for n in [p["name"]] + p["alias"] if len(n) >= 2 and all("一" <= c <= "鿿" for c in n)}
    for name in names:
        want = [py1(c) for c in name]
        hits = Counter()
        where = {}
        for c in chs:
            t = c["text"]
            for i in range(len(t) - len(name) + 1):
                if py1(t[i]) != want[0]:
                    continue
                w = t[i:i + len(name)]
                if w == name or w in names or not all("一" <= x <= "鿿" for x in w):
                    continue
                if [py1(x) for x in w] == want and sum(a == b for a, b in zip(w, name)) >= 1:
                    hits[w] += 1
                    where.setdefault(w, label(c))
        for w, n in hits.most_common(3):
            out.append(("⚠", f"「{w}」和人物「{name}」读音一样，出现 {n} 次（最早在{where[w]}），是不是写错了"))
    return out


def sentences(t):
    return [x for x in re.split(r"(?<=[。！？!?…])|\n", t) if x.strip()]


def people_checks(chs, people):
    res = []
    all_names = {n for p in people for n in [p["name"]] + p["alias"]}
    for p in people:
        own = [p["name"]] + p["alias"]
        others = all_names - set(own)
        ages, wrong_g = Counter(), []
        for c in chs:
            for s in sentences(c["text"]):
                if not any(n in s for n in own):
                    continue
                if p["age"] is not None and not any(o in s for o in others):
                    for m in re.finditer(r"(?<![\d一二三四五六七八九十])(\d{1,3}|[一二三四五六七八九十]{1,3})\s*(?:周)?岁", s):
                        v = cn2int(m[1])
                        if 3 <= v <= 120 and v != p["age"] and not re.search(r"那年|时候|那时|当年|小时候|以前|之前|后来|再过|以后", s):
                            ages[(v, label(c))] += 1
                if p["gender"]:
                    bad = "他" if p["gender"] == "女" else "她"
                    m = re.match(rf"^[“”\s]*(?:{'|'.join(map(re.escape, own))})[^“”，。]{{0,12}}[，,]\s*{bad}(?!们)", s)
                    if m and not any(o in m[0] for o in others) and bad not in m[0][:-1]:
                        wrong_g.append(f"{label(c)}「{s.strip()[:24]}」")
        for (v, where), n in list(ages.items())[:3]:
            res.append(("⚠", f"人物卡写「{p['name']}」{p['age']} 岁，{where}写成 {v} 岁（中间过了几年的可以不管）"))
        if wrong_g:
            res.append(("⚠", f"人物卡写「{p['name']}」是{p['gender']}的，有 {len(wrong_g)} 处紧跟着用了「{'他' if p['gender'] == '女' else '她'}」：" + "；".join(wrong_g[:2])))
        used = sum(c["text"].count(n) for c in chs for n in own)
        if used == 0:
            res.append(("·", f"人物卡里的「{p['name']}」正文里还没出现"))
    return res


# ---------- 检查 ----------

def check_book(chs, people, a):
    res = []
    nos = [c["no"] for c in chs if c["no"] is not None]
    dup = [n for n, k in Counter(nos).items() if k > 1]
    if dup:
        res.append(("✘", "章节号重复：" + "、".join(f"第{n}章" for n in sorted(dup)[:8])))
    if nos:
        miss = sorted(set(range(min(nos), max(nos) + 1)) - set(nos))
        if miss:
            res.append(("✘", "缺了章节：" + "、".join(f"第{n}章" for n in miss[:10]) + ("……" if len(miss) > 10 else "")))
        if nos != sorted(nos):
            res.append(("⚠", "章节顺序是乱的（文件名排序和章节号对不上），合成前检查一下文件名"))
    titles = Counter(c["title"] for c in chs if c["title"])
    for t, k in titles.items():
        if k > 1 and t:
            res.append(("⚠", f"章节标题「{t}」用了 {k} 次"))
    for c in chs:
        if not c["title"]:
            res.append(("·", f"{label(c)} 没有章节标题，平台上目录会只显示章节号"))
            break
    # 字数
    short = [c for c in chs if 0 < c["words"] < a.min]
    if short:
        res.append(("⚠", f"{len(short)} 章不到 {a.min} 字：" + "、".join(f"{label(c)}（{c['words']}）" for c in short[:6])))
    empty = [c for c in chs if c["words"] == 0]
    if empty:
        res.append(("✘", "空章节：" + "、".join(label(c) for c in empty[:6])))
    ws = sorted(c["words"] for c in chs if c["words"])
    if ws:
        med = ws[len(ws) // 2]
        long = [c for c in chs if c["words"] > max(med * 2.2, a.min * 3)]
        if long:
            res.append(("·", "这几章特别长，可以考虑拆开：" + "、".join(f"{label(c)}（{c['words']}）" for c in long[:5])))
    # 没写完、占位
    for c in chs:
        if c["paras"]:
            last = c["paras"][-1].rstrip()
            if last and last[-1] not in END_OK and not last.endswith("完") and c["words"] > 200:
                res.append(("⚠", f"{label(c)} 最后一句没有句号，像是没写完：「……{last[-16:]}」"))
        ph = PLACEHOLDER.findall(c["text"])
        if ph:
            res.append(("✘", f"{label(c)} 有没填的地方：{'、'.join(dict.fromkeys(ph[:4]))}"))
    # 重复段落
    seen, reps = {}, []
    for c in chs:
        for p in c["paras"]:
            k = re.sub(r"[\s，。！？、“”‘’,.!?…—\"']", "", p)
            if len(k) < 20:
                continue
            if k in seen:
                reps.append(f"{seen[k]} 和 {label(c)}「{p[:20]}…」")
            else:
                seen[k] = label(c)
    if reps:
        res.append(("⚠", f"{len(reps)} 段一字不差地重复了（容易被当成灌水）：" + "；".join(reps[:3])))
    # 段落太长
    longp = [(c, p) for c in chs for p in c["paras"] if count(p) > 300]
    if longp:
        res.append(("⚠", f"{len(longp)} 段超过 300 字，手机上一屏全是字，读者容易跳过；网文一段一般 1～4 句："
                    + "、".join(dict.fromkeys(label(c) for c, _ in longp[:6]))))
    # 套路词
    total = sum(c["words"] for c in chs) or 1
    full = "\n".join(c["text"] for c in chs)
    heavy = []
    for w in CLICHE:
        n = full.count(w)
        per = n / total * 10000
        if n >= 3 and per > CLICHE_LIMIT:
            heavy.append((per, w, n))
    if heavy:
        heavy.sort(reverse=True)
        res.append(("⚠", "这些说法用得太多（每万字次数）：" + "、".join(f"{w} {n} 次（{p:.1f}）" for p, w, n in heavy[:8])
                    + "。换成具体的动作、表情和对话"))
    # 标点
    half = len(re.findall(r"(?<=[一-鿿])[,.?!:;](?=[一-鿿“]|$)", full))
    if half >= 5:
        res.append(("·", f"中文里夹了 {half} 个英文标点（, . ? !），上传前换成中文标点"))
    dots = len(re.findall(r"\.{3,}|。{2,}", full))
    if dots >= 3:
        res.append(("·", f"{dots} 处省略号写成了「...」或「。。」，规范写法是「……」"))
    bang = len(re.findall(r"[！!]{3,}|[？?]{3,}", full))
    if bang >= 3:
        res.append(("·", f"{bang} 处连用三个以上的感叹号、问号"))
    # 对话占比
    talk = sum(len(x) for x in re.findall(r"“[^”]*”|「[^」]*」", full))
    if total > 5000 and talk / total < 0.08:
        res.append(("·", f"对话只占 {talk / total:.0%}，大段叙述读着累，网文一般三成上下是对话"))
    # 人物
    if people:
        res += people_checks(chs, people)
        res += name_typos(chs, people)
    # 敏感
    for cat, pat in SENSITIVE:
        hit = Counter()
        where = []
        for c in chs:
            for m in re.finditer(pat, c["text"]):
                hit[m[0]] += 1
                if label(c) not in where:
                    where.append(label(c))
        if hit:
            res.append(("⚠", f"{cat}：{'、'.join(f'{w}×{n}' for w, n in hit.most_common(5))}（{'、'.join(where[:4])}）。"
                        "平台审核容易卡，写得含蓄一点或删掉细节"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2))


# ---------- 进度 ----------

def load_log(root):
    f = root / LOG
    try:
        return json.loads(f.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def update_log(root, total, chapters):
    log = load_log(root)
    today = dt.date.today().isoformat()
    log[today] = {"字数": total, "章数": chapters}
    (root / LOG).write_text(json.dumps(dict(sorted(log.items())), ensure_ascii=False, indent=1), encoding="utf-8")
    return log


def daily_rows(log):
    rows, prev = [], None
    for d in sorted(log):
        tot = log[d]["字数"]
        rows.append((d, tot, None if prev is None else tot - prev, log[d]["章数"]))
        prev = tot
    return rows


def write_xlsx(out, chs, rows, a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "章节"
    ws.append(["章节", "标题", "字数", "文件", "备注"])
    for c in chs:
        ws.append([label(c), c["title"], c["words"], c["src"], "不到 %d 字" % a.min if 0 < c["words"] < a.min else ""])
    n = len(chs) + 1
    ws.append(["合计", f"{len(chs)} 章", f"=SUM(C2:C{n})", "", ""])
    ws.append(["平均", "", f"=ROUND(AVERAGE(C2:C{n}),0)", "", ""])
    for col, w in zip("ABCDE", (10, 30, 10, 30, 14)):
        ws.column_dimensions[col].width = w
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor="DCE6F1")
    ws.freeze_panes = "A2"
    w2 = wb.create_sheet("日更")
    w2.append(["日期", "累计字数", "当天新增", "章数", f"达到 {a.daily} 字"])
    for d, tot, inc, k in rows:
        w2.append([d, tot, inc, k, "" if inc is None else ("✔" if inc >= a.daily else "")])
    for col, w in zip("ABCDE", (12, 12, 10, 8, 12)):
        w2.column_dimensions[col].width = w
    for c in w2[1]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor="DCE6F1")
    for row in ws.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True)
    wb.save(out)


# ---------- 合成 ----------

def pick(chs, a):
    out = [c for c in chs if (a.start is None or (c["no"] or 0) >= a.start) and (a.end is None or (c["no"] or 0) <= a.end)]
    if not out:
        raise hk.UserError("这个范围里没有章节")
    return out


def head_line(c):
    return f"第{c['no']}章 {c['title']}".strip() if c["no"] is not None else c["title"]


def merge_txt(out, chs, indent):
    parts = []
    for c in chs:
        body = "\n".join(("　　" + p if indent else p) for p in c["paras"])
        parts.append(head_line(c) + "\n" + body)
    out.write_text("\n\n".join(parts) + "\n", encoding="utf-8")


def merge_docx(out, chs, title):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.6)
    st = d.styles["Normal"]
    st.font.name, st.font.size = "Times New Roman", Pt(12)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    for name in ("Title", "Heading 1"):
        h = d.styles[name]
        h.font.name = "Times New Roman"
        h.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
    if title:
        t = d.add_paragraph(title, style="Title")
        t.alignment = 1
    for i, c in enumerate(chs):
        h = d.add_heading(head_line(c), level=1)
        if i or title:
            h.paragraph_format.page_break_before = True
        for p in c["paras"]:
            q = d.add_paragraph(p)
            f = q.paragraph_format
            f.first_line_indent = Pt(24)
            f.line_spacing = 1.5
            f.space_after = Pt(0)
    d.save(str(out))


# ---------- 命令 ----------

def safe_name(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s)[:30] or "新书"


def cmd_new(a):
    root = Path(a.out).expanduser() if a.out else Path.cwd() / safe_name(a.name)
    if (root / "设定.md").exists():
        raise hk.UserError(f"{root} 里已经有设定.md，换个书名或者 --out 换文件夹")
    (root / "章节").mkdir(parents=True, exist_ok=True)
    (root / "设定.md").write_text(SETTING.format(name=a.name, genre=a.genre or "（比如 都市、玄幻、悬疑、言情）",
                                                words=a.words, daily=a.daily), encoding="utf-8")
    first = root / "章节" / "第0001章 （标题）.md"
    if not any((root / "章节").iterdir()):
        first.write_text(CHAPTER_TIP, encoding="utf-8")
    print(f"书稿文件夹：{root}")
    print("  设定.md：一句话简介、卖点、人物卡、世界观、大纲、伏笔记录（人物卡照示例写，check 会按它核对年龄、性别、名字）")
    print("  章节/：一章一个文件，文件名「第0001章 标题.md」")
    print(f"写几章以后：stats {root.name}（字数、日更）　check {root.name}（查问题）　merge {root.name}（合成上传用的 txt）")
    return 0


def cmd_stats(a):
    root, chs, _ = load_book(a.book)
    total = sum(c["words"] for c in chs)
    print(f"共 {len(chs)} 章，{total:,} 字，平均每章 {total // max(len(chs), 1):,} 字（字数按去掉空格、换行后的字符算，和平台统计可能差一点）")
    show = chs if len(chs) <= 30 or a.all else chs[-15:]
    if show is not chs:
        print(f"（只列最近 15 章，--all 列全部）")
    for c in show:
        flag = "  ← 偏短" if 0 < c["words"] < a.min else ""
        print(f"  {label(c):<8} {c['words']:>6,}  {c['title'][:24]}{flag}")
    rows = []
    if root is not None:
        log = update_log(root, total, len(chs))
        rows = daily_rows(log)
        recent = rows[-7:]
        if len(rows) >= 2:
            print("\n最近几次记录（每次跑 stats 记一次当天的累计字数）：")
            for d, tot, inc, _ in recent:
                print(f"  {d}  累计 {tot:,}" + ("" if inc is None else f"  新增 {inc:+,}" + ("  ✔" if inc >= a.daily else "")))
            streak = 0
            for d, tot, inc, _ in reversed(rows):
                if inc is not None and inc >= a.daily:
                    streak += 1
                else:
                    break
            if streak:
                print(f"已经连续 {streak} 次记录都达到 {a.daily} 字。")
        else:
            print(f"\n今天的字数记下了。以后每天写完跑一次 stats，能看到每天新增多少、有没有达到 {a.daily} 字。")
    if a.xlsx:
        out = hk.new_path(Path(a.xlsx).expanduser() if a.xlsx != "auto" else
                          ((root or Path.cwd()) / "写作进度.xlsx"))
        write_xlsx(out, chs, rows, a)
        print(f"\n进度表 Excel：{out}")
    return 0


def cmd_check(a):
    root, chs, setting = load_book(a.book)
    if a.setting:
        setting += "\n" + hk.read_text(hk.need_file(a.setting, *TEXT_EXT))
    people = parse_people(setting)
    total = sum(c["words"] for c in chs)
    print(f"检查 {len(chs)} 章、{total:,} 字" + (f"，人物卡 {len(people)} 人（{'、'.join(p['name'] for p in people[:8])}）" if people else
                                                 "（没找到人物卡：设定.md 里写「## 人物」，一行一个，就能核对年龄、性别、名字写法）"))
    res = check_book(chs, people, a)
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    print("\n这些是按规则查的提示，不是平台审核结果；剧情好不好、节奏对不对还要自己读。敏感字眼以平台公布的规则为准。")
    return 0


def cmd_merge(a):
    root, chs, _ = load_book(a.book)
    chs = pick(chs, a)
    name = (root.name if root else Path(a.book).stem) or "书稿"
    rng = f"_{chs[0]['no']}-{chs[-1]['no']}" if (a.start or a.end) and chs[0]["no"] is not None else ""
    ext = ".docx" if a.format == "docx" else ".txt"
    base = Path(a.out).expanduser() if a.out else (root or Path.cwd()) / f"合集_{name}{rng}{ext}"
    out = hk.new_path(base.with_suffix(ext))
    if ext == ".txt":
        merge_txt(out, chs, not a.no_indent)
    else:
        merge_docx(out, chs, a.title or name)
    print(f"合成 {len(chs)} 章、{sum(c['words'] for c in chs):,} 字：{out}")
    if ext == ".txt":
        print("txt 是一章「第N章 标题」开头、段首空两格，适合平台批量导入；平台要求不一样的按平台的来。")
    return 0


def doctor():
    import docx
    import openpyxl
    try:
        import pypinyin
        pv = f"，pypinyin {pypinyin.__version__}"
    except ImportError:
        pv = "（没有 pypinyin：查名字写错会弱一点）"
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}{pv}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="nv.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("new", help="新建书稿文件夹：设定（简介、卖点、人物卡、大纲）和章节目录")
    c.add_argument("name")
    c.add_argument("--genre")
    c.add_argument("--words", type=int, default=2000, help="每章字数，默认 2000")
    c.add_argument("--daily", type=int, default=4000, help="每天更新字数，默认 4000")
    c.add_argument("--out")
    for name, hp in (("stats", "字数统计和日更记录"), ("check", "检查书稿")):
        c = s.add_parser(name, help=hp)
        c.add_argument("book", help="书稿文件夹，或一个按「第N章」分好的 txt / Word")
        c.add_argument("--min", type=int, default=2000, help="每章至少多少字，默认 2000")
        c.add_argument("--daily", type=int, default=4000)
    s.choices["stats"].add_argument("--all", action="store_true")
    s.choices["stats"].add_argument("--xlsx", nargs="?", const="auto", help="出进度表 Excel")
    s.choices["check"].add_argument("--setting", help="另外给人物卡文件")
    c = s.add_parser("merge", help="合成上传用的 txt 或 Word")
    c.add_argument("book")
    c.add_argument("--format", choices=["txt", "docx"], default="txt")
    c.add_argument("--from", dest="start", type=int)
    c.add_argument("--to", dest="end", type=int)
    c.add_argument("--title")
    c.add_argument("--no-indent", action="store_true")
    c.add_argument("--out")
    return hk.run(p, {"new": cmd_new, "stats": cmd_stats, "check": cmd_check, "merge": cmd_merge}, argv)


if __name__ == "__main__":
    sys.exit(main())
