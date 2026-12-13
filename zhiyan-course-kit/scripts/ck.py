"""知识付费录播课：把一个主题做成能上架卖的课——课程大纲（Excel）、首节完整讲稿（Word）、
详情页文案和海报提示词（Word）。按总时长和节数分配每节分钟数，按「为什么学 → 第一次小成功 →
方法 → 落地 → 行动清单」排结构。全部本机生成，不联网、不调模型、不上传。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

MIN_PER, MAX_PER = 8, 20        # 每节分钟数
MIN_N, MAX_N = 3, 30            # 节数
W_LO, W_HI = 220, 260           # 口播每分钟字数
PAUSE = "\n〔停 1 秒〕"

FIELDS = [
    ("topic", "主题", ("主题", "课程主题", "课程名", "课程名称", "题目")),
    ("audience", "目标人群", ("目标人群", "人群", "适合谁", "面向人群", "学员画像", "学员")),
    ("pain", "痛点", ("痛点", "核心痛点", "要解决的问题", "问题")),
    ("total", "总时长", ("总时长", "课程总时长", "时长", "总分钟")),
    ("lessons", "节数", ("节数", "总节数", "课程节数", "课数", "集数")),
    ("price", "售价", ("售价", "价格", "定价", "卖价", "单价")),
    ("teacher", "讲师背景", ("讲师背景", "讲师介绍", "讲师", "老师背景", "老师")),
    ("format", "交付形式", ("交付形式", "交付", "课程形式", "形式")),
]
REQUIRED = ("topic", "audience", "pain", "total", "lessons", "price")
ALIAS = {k: names for k, _, names in FIELDS}
LABEL = {k: label for k, label, _ in FIELDS}

DEFAULT_FORMAT = "视频录播 + 图文讲义 + 每节作业"
DISCLAIM = ("课程卖点是按你填的主题和人群生成的文案骨架，方括号〔〕里要换成你自己的经历、数字和案例；"
            "效果承诺不要写成保证，平台对「包过、包赚」这类表述有审核风险。")


# ---------- 小工具 ----------

def fill(s, d):
    for k, v in d.items():
        s = s.replace("{" + k + "}", str(v))
    return s


def fmt(x, nd=0):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def cut(s, n):
    """按显示宽度截断，超出加省略号（控制台表格对齐用）。"""
    s = str(s)
    if dw(s) <= n:
        return s
    out = ""
    for ch in s:
        if dw(out + ch) > n - 1:
            break
        out += ch
    return out + "…"


def mmss(x):
    s = int(round(float(x) * 60))
    return f"{s // 60}:{s % 60:02d}"


def word_range(minutes):
    return int(round(float(minutes) * W_LO)), int(round(float(minutes) * W_HI))


def split_minutes(total, n):
    """把总时长切成 n 节，整数分钟，误差不超过 1 分钟。"""
    base, rem = divmod(int(total), int(n))
    return [base + (1 if i < rem else 0) for i in range(int(n))]


def to_num(v, name):
    """把「120 分钟」「2 小时」「10 节」「¥299」都转成数字。"""
    if v is None:
        return None
    if isinstance(v, bool):
        raise hk.UserError(f"「{v}」不是数字（{name}要填数字，比如 120、299）")
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(" ", "").replace("　", "")
    if s in ("", "-", "—", "–", "/", "无", "待定"):
        return None
    s = s.replace(",", "").replace("，", "")
    for t in ("人民币", "元", "¥", "￥"):
        s = s.replace(t, "")
    hour = 0.0
    m = re.search(r"([0-9]+(?:\.[0-9]+)?)\s*(?:小时|h|H)", s)
    if m:
        hour = float(m.group(1))
        s = s[:m.start()] + s[m.end():]
    for t in ("分钟", "分", "节", "课", "集", "个", "人", "次"):
        s = s.replace(t, "")
    s = s.strip()
    if s in ("", "-", "—"):
        return hour * 60 if hour else None
    try:
        val = float(s)
    except ValueError:
        raise hk.UserError(f"「{v}」不是数字（{name}要填数字，比如 120、299）")
    return hour * 60 + val


# ---------- 读配置 ----------

def _nh(s):
    t = str(s or "").strip()
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t)


def _match(cell):
    c = _nh(cell)
    if not c:
        return None
    for key, names in ALIAS.items():
        if c in names:
            return key
    for key, names in ALIAS.items():
        if any(c.startswith(n) for n in names) and len(c) <= 12:
            return key
    return None


def _rows_xlsx(f):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx 和 .csv")
    try:
        return [[list(r) for r in ws.iter_rows(max_row=40, values_only=True)] for ws in wb.worksheets]
    finally:
        wb.close()


def _rows_csv(f):
    text = hk.read_text(f)
    return [[list(r) for r in csv.reader(io.StringIO(text))]]


def _parse_rows(rows):
    """支持两种排法：①第一行是列名、第二行是值；②左边写项目名、右边写内容。
    返回 (配置, 认出来的项目数)——项目数用来区分「表不对」和「表对了但没填内容」。"""
    cfg, seen = {}, set()
    # ① 表头行 + 值行（先试这个：它要求一行里有 3 个以上列名，键值排法不会误判）
    for sheet in rows:
        for i, r in enumerate(sheet):
            hit = {}
            for j, c in enumerate(r):
                key = _match(c)
                if key and key not in hit:
                    hit[key] = j
            if len(hit) >= 3 and i + 1 < len(sheet):
                seen |= set(hit)
                nxt = sheet[i + 1]
                for key, j in hit.items():
                    if j < len(nxt) and nxt[j] is not None and str(nxt[j]).strip() != "":
                        cfg[key] = nxt[j]
                if len(cfg) >= 3:
                    return cfg, len(seen)
    cfg = {}
    # ② 项目名 → 内容
    for sheet in rows:
        for r in sheet:
            cells = list(r) + [None, None]
            for j, c in enumerate(r):
                key = _match(c)
                if not key:
                    continue
                seen.add(key)
                if key in cfg:
                    continue
                for v in cells[j + 1:]:
                    if v is not None and str(v).strip() != "":
                        cfg[key] = v
                        break
    return cfg, len(seen)


def load_config(path):
    f = hk.need_file(path, ".xlsx", ".csv")
    if f.suffix.lower() == ".csv":
        rows = _rows_csv(f)
    else:
        rows = _rows_xlsx(f)
    cfg, seen = _parse_rows(rows)
    if not cfg:
        if seen:
            raise hk.UserError(
                f"{f.name} 里认出 {seen} 个项目名，但右边的内容都是空的：照 sample 生成的模板填一遍，"
                f"至少有主题、目标人群、痛点、总时长、节数、售价")
        raise hk.UserError(
            f"{f.name} 里一个项目都没认出来：第一列写「主题 / 目标人群 / 痛点 / 总时长 / 节数 / 售价」，"
            f"右边一列写内容；或者先跑 sample 生成一份模板照着填")
    return f, cfg


# ---------- 校验 ----------

def audit(cfg):
    """返回 (data, errors, warns)。errors 里的每条都带「哪一项、怎么改」。"""
    data = {k: ("" if cfg.get(k) is None else str(cfg.get(k)).strip()) for k, _, _ in FIELDS}
    errs, warns = [], []
    nums = {}
    for key, label in (("total", "总时长"), ("lessons", "节数"), ("price", "售价")):
        try:
            nums[key] = to_num(cfg.get(key), label)
        except hk.UserError as e:
            nums[key] = None
            errs.append(str(e))

    if not data["topic"]:
        errs.append("主题是空的：写清这门课讲什么，比如「小红书起号」「Excel 做经营分析」")
    elif dw(data["topic"]) > 60:
        warns.append("主题有点长（超过 30 个字）：课程标题建议 20 字以内，长主题可以拆成「主题 + 副标题」")

    if not data["audience"]:
        errs.append("目标人群是空的：写清这门课卖给谁（年龄/职业/阶段），详情页和讲稿都要用到")
    if not data["pain"]:
        errs.append("痛点是空的：至少写一句学员现在最难受的事，比如「发了 20 篇没流量，不知道卡在哪」")

    n = nums.get("lessons")
    if n is None:
        errs.append("节数没填：录播课一般 5–15 节，最少 3 节、最多 30 节")
    elif n != int(n):
        errs.append(f"节数要整数（现在是 {n:g}）：建议改成 {int(round(n))} 节")
    elif not (MIN_N <= n <= MAX_N):
        errs.append(f"节数越界：{int(n)} 节，录播课要 {MIN_N}–{MAX_N} 节。"
                    f"低于 {MIN_N} 节撑不起一门课，多于 {MAX_N} 节建议拆成系列课")

    total = nums.get("total")
    if total is None:
        errs.append("总时长没填：填分钟数（比如 120），写「2 小时」也行")
    elif total <= 0:
        errs.append(f"总时长是 {total:g}：录播课至少 {MIN_N} 节 × {MIN_PER} 分钟 = {MIN_N * MIN_PER} 分钟，别填 0")
    elif total > MAX_N * MAX_PER:
        errs.append(f"总时长 {int(total)} 分钟超过 {MAX_N} 节 × {MAX_PER} 分钟 = {MAX_N * MAX_PER} 分钟："
                    f"显得每节太长，建议拆成两门课，或把节数定到 {MAX_N} 节以上（另一个系列）")

    if (isinstance(n, float) and n == int(n) and total and total > 0):
        per = total / n
        if per < MIN_PER:
            few = max(MIN_N, math.ceil(total / MIN_PER))
            errs.append(f"时长与节数不匹配：{int(total)} 分钟 ÷ {int(n)} 节 = {per:.1f} 分钟/节，"
                        f"低于每节 {MIN_PER} 分钟。把总时长加到 {int(n) * MIN_PER} 分钟以上，"
                        f"或把节数减到 {max(MIN_N, int(total // MIN_PER))} 节以内"
                        f"（{int(total)} 分钟最多撑 {max(MIN_N, int(total // MIN_PER))} 节）")
        elif per > MAX_PER:
            more = math.ceil(total / MAX_PER)
            errs.append(f"时长与节数不匹配：{int(total)} 分钟 ÷ {int(n)} 节 = {per:.1f} 分钟/节，"
                        f"超过每节 {MAX_PER} 分钟，注意力和完课率都会掉——建议拆节："
                        f"总时长不变就加到 {more} 节左右，或者把总时长压到 {int(n) * MAX_PER} 分钟以内")

    price = nums.get("price")
    if price is None:
        errs.append("售价没填：先定个价，拿不准就填 99 试做，正式上架前再改")
    elif price <= 0:
        errs.append(f"售价是 {price:g} 元：录播课要能卖，价格必须大于 0；纯引流的免费课另说")
    elif price < 9.9:
        warns.append(f"售价 {price:g} 元偏低：低于 9.9 容易被当成引流课，确认是故意的")
    elif price > 9999:
        warns.append(f"售价 {fmt(price)} 元偏高：这个价位通常要有陪跑或 1 对 1 才站得住，详情页要写清交付")

    if not data["teacher"]:
        warns.append("讲师背景没填：详情页的讲师介绍会留成填空模板，上架前补上")
    if not data["format"]:
        warns.append(f"交付形式没填，按「{DEFAULT_FORMAT}」写")

    data["total"] = int(round(total)) if isinstance(total, float) else None
    data["lessons"] = int(n) if isinstance(n, float) and n == int(n) else None
    data["price"] = price
    if total and isinstance(total, float) and total != int(total):
        warns.append(f"总时长按 {int(round(total))} 分钟算（每节分钟数取整）")
    data["format"] = data["format"] or DEFAULT_FORMAT
    return data, errs, warns


# ---------- 课程结构 ----------

MID_POOL = [
    dict(title="把{topic}拆成能照着做的流程",
         goal="拿到一条 5 步流程，任何一次{topic}都能照着走，不用每次从头想",
         points=["先定终点：交出去的东西长什么样，给一条判断标准",
                 "把过程拆成 5 步，每步只放一个动作、一个产出",
                 "标出最容易崩的那一步，提前写好补救方案",
                 "用你手头真实的一件事，把 5 步走一遍（全程演示）"],
         practice="拿你现在正在做的一件事，按 5 步拆开，写下每一步的产出。",
         homework="交一张自己的流程表（5 步 + 每步产出），下一节带着来。"),
    dict(title="选工具和模板：少走一半弯路",
         goal="用 3 个免费工具 + 1 张模板，把重复劳动压到最低",
         points=["先定需求再挑工具：三个问题筛掉 90% 的花哨工具",
                 "免费够用的 3 个工具（当场演示怎么装、怎么用）",
                 "一张主模板：以后所有{topic}都从它复制",
                 "哪些钱值得花、哪些纯属智商税"],
         practice="把 3 个工具装上，用主模板做出第一版，截图存下来。",
         homework="交一张工具截图 + 一句「这个工具帮我省了哪一步」。"),
    dict(title="案例拆解：一个真实案例从 0 到 1",
         goal="看懂一个完整案例的每一步决策，知道好和差差在哪",
         points=["案例背景：起点、预算、时间，先把限制条件说清楚",
                 "第一步到第五步分别做了什么、为什么这么做",
                 "中间出过的两个问题，怎么补救的",
                 "如果重来一次，哪一步会改"],
         practice="对着案例，把你自己正在做的事逐条对照，标出 3 处不一样。",
         homework="写 3 句话：这个案例里你最想抄的是哪一步、为什么。"),
    dict(title="抓住关键 20%：最影响结果的那几个动作",
         goal="分清「必须做对」和「做了也行」，把时间花在刀刃上",
         points=["列一遍你现在的所有动作，标出哪些直接决定结果",
                 "三个决定成败的动作，每个给一条可执行的标准",
                 "可以完全砍掉的动作（以及为什么舍不得砍）",
                 "时间紧的时候，最低限度做哪两件"],
         practice="给自己的动作清单打三个优先级，砍掉至少两条。",
         homework="交一份砍完之后的清单，写清省下的时间拿去做什么。"),
    dict(title="常见坑：90% 的人卡在这 5 个地方",
         goal="提前认出 5 个高频错误，少返工一遍",
         points=["坑一：目标定太大，第一版就想做完美",
                 "坑二：只学不做，收藏夹越攒越厚",
                 "坑三：没有对照样板，做完了也不知道好坏",
                 "坑四：中途换方向，前三步白做",
                 "坑五：一个人闷头做，错了没人说"],
         practice="对照 5 个坑，标出你已经踩过的，写一句当时怎么出来的。",
         homework="选一个最可能再踩的坑，写一条给自己的提醒，贴在桌前。"),
    dict(title="怎么判断做对了：3 个可量化的检查点",
         goal="用三个数判断自己做得好不好，不靠感觉",
         points=["检查点一：完成度（该有的部分齐不齐）",
                 "检查点二：可用度（别人能不能直接用）",
                 "检查点三：可复用（下次能不能省一半时间）",
                 "三个数怎么记、记在哪儿、多久看一次"],
         practice="用三个检查点给自己的第一版打分，写下最低的那一项。",
         homework="交评分表 + 一句「下一版先改哪一项」。"),
    dict(title="提效：把重复动作变成模板和清单",
         goal="把做过的事沉淀成模板，第二次做省一半时间",
         points=["找出你重复做过 3 次以上的动作",
                 "把它写成清单：顺序、标准、常见错误",
                 "模板怎么留空：哪些固定、哪些每次改",
                 "三个月后怎么更新模板"],
         practice="挑一个重复动作，写成 5 条以内的清单。",
         homework="交一份自己的清单模板，下一节互评。"),
    dict(title="一个人干不完：哪些能外包、哪些必须自己来",
         goal="分清核心动作和杂活，把时间留给最值钱的部分",
         points=["哪些环节只有你能做（判断、审美、跟人打交道）",
                 "哪些可以买工具、找兼职、用模板解决",
                 "外包怎么交代：给样板、给标准、给验收方式",
                 "预算有限时的顺序：先买时间，再买技能"],
         practice="列 5 件常做的事，标「自己做 / 买工具 / 找人做」。",
         homework="选一件准备外包的事，写好交代清单（做什么、什么标准、什么时候要）。"),
    dict(title="从 60 分到 85 分：细节决定成败的 4 个地方",
         goal="知道及格之后往哪儿使劲，避免无效精致",
         points=["细节一：开头 10 秒决定别人要不要看下去",
                 "细节二：结构清楚比辞藻重要",
                 "细节三：一个具体数字胜过三句形容词",
                 "细节四：交付前的最后一遍检查清单"],
         practice="挑一个旧成品，只改开头 10 秒，对比改前改后。",
         homework="交改前改后两版，写一句差别在哪。"),
    dict(title="换个场景怎么用：3 个变体的调整方法",
         goal="把同一套方法迁移到不同场景，不用重新学",
         points=["变体一：时间减半时砍哪几步",
                 "变体二：预算翻倍时加在哪",
                 "变体三：换成另一个行业/人群怎么改说法",
                 "哪些能变、哪些一变就失效"],
         practice="选一个变体，用你的主题套一遍，写出要改的三处。",
         homework="交一份变体方案：场景、改动、预期结果。"),
    dict(title="复盘：一次复盘省下三次试错",
         goal="用 20 分钟复盘，把经验变成下次能用的规则",
         points=["复盘只问四个问题：目标是什么、实际怎样、差在哪、下次改什么",
                 "别写流水账：只记决策点和结果",
                 "把结论写成一句能执行的话",
                 "多久复盘一次、记在哪里"],
         practice="用四个问题复盘你最近一次做砸的事，控制在 200 字内。",
         homework="交一份复盘，最后一行必须是「下次我会……」。"),
    dict(title="小成本试错：先花小钱验证，再决定加不加码",
         goal="用最小成本验证方向，避免一上来就重投入",
         points=["先做一个能拿出去的最小版本",
                 "找 5 个真实的人看，问三个固定问题",
                 "什么信号说明该继续、什么信号该停",
                 "验证通过后，第一笔钱花在哪"],
         practice="写下你要问的 3 个问题，找一个人试问一遍。",
         homework="交 3 条真实反馈（原话），写一句你的判断。"),
]


def lesson_first(d, n):
    return dict(
        stage="起步",
        title=fill("为什么现在就要解决「{pain}」", d),
        goal=fill("说清不解决的代价和解决后的样子，学完能判断自己卡在哪一步", d),
        points=[
            fill("「{pain}」的三个真实原因：不是不努力，是顺序反了", d),
            fill("算一笔账：再拖一年，{audience}要多花多少时间、多少钱", d),
            fill("一个和你起点差不多的人是怎么走出来的（真实路径）", d),
            fill("这门课 {n} 节课的全景图：每节解决哪一段", d),
            fill("今天先做一件小事：写下你最痛的那个具体场景", d),
        ],
        practice="现场练习（5 分钟）：三句话写下——我现在怎么做、卡在哪、希望 30 天后变成什么样。",
        homework="写下你的现状三句话，发到课程群；下一节带着它来。",
    )


def lesson_success(d):
    return dict(
        stage="起步",
        title=fill("第一次小成功：今天就把第一版做出来", d),
        goal=fill("跟着做完一个最小可用版本，第一次拿到「原来我也能做出来」的确定感", d),
        points=[
            "只保留 3 个必要动作：其他都是加分项，今天先不做",
            "手把手走一遍：从空白到能拿出手的成品（全程演示，可暂停跟做）",
            "三条及格线：做完用它自查，达标就算成功",
            "当场解决三个最常见的卡点",
        ],
        practice="跟做：暂停视频照着做一遍。允许做得丑，但必须做完。",
        homework="交第一版成品 + 回答三个问题（哪里最顺、哪里最卡、下一步想改哪里）。",
    )


def lesson_base(d):
    return dict(
        stage="起步",
        title=fill("打地基：{topic}的 3 个核心概念和 1 套工具箱", d),
        goal=fill("用{audience}听得懂的话讲清 3 个概念，配一套马上能用的工具", d),
        points=[
            "概念一「目标」：做成什么样算成，给一条能判断的标准",
            "概念二「约束」：你现在有多少时间、多少钱、什么能力",
            "概念三「反馈」：怎么知道做对了，谁给你真话",
            "工具箱：3 个免费工具 + 1 张模板表，当场装好",
            "别急着学高级技巧：先把这三个词用对",
        ],
        practice="用三个概念重新描述上一节做的成品，找出可以改进的一处。",
        homework="把工具装好、模板存好，下一节直接用。",
    )


def lesson_mid(k, d):
    tpl = MID_POOL[k % len(MID_POOL)]
    rnd = k // len(MID_POOL)
    title = fill(tpl["title"], d)
    points = [fill(p, d) for p in tpl["points"]]
    if rnd:
        title = title + "（进阶）"
        more = "把上一轮的做法拿来对照，找出可以固定下来的部分"
        points = (points[:4] + [more]) if len(points) >= 5 else (points + [more])
    return dict(stage="", title=title, goal=fill(tpl["goal"], d), points=points,
                practice=fill(tpl["practice"], d), homework=fill(tpl["homework"], d))


def lesson_drill(d):
    return dict(
        stage="收尾",
        title=fill("综合演练：独立完成一个完整的{topic}", d),
        goal=fill("不看教程，用前面学的方法独立做一遍，确认自己真的会了", d),
        points=[
            "给一个明确任务：今天之内做出一个完整成品",
            "不许翻前面的课，卡住了先自己判断卡在哪一步",
            "做完对照评分表自评（完成度 / 可用度 / 可复用，各 5 分）",
            "两人互评：交换成品，各提一条最值得改的地方",
            "把整个过程写成 5 步清单，作为你以后的标准动作",
        ],
        practice="计时 60 分钟独立完成，中间不查教程。",
        homework=fill("交成品 + 评分表 + 5 步清单。", d),
    )


def lesson_last(d):
    return dict(
        stage="收尾",
        title=fill("行动清单：接下来 30 / 60 / 90 天怎么走", d),
        goal=fill("拿到一份能照着执行的计划，并知道下一步该学什么", d),
        points=[
            "30 天：把课上的 5 步跑成习惯，每周 2 次、每次 45 分钟，做出 4 个成品",
            "60 天：挑最好的一个对外用一次，收集 3 条真实反馈",
            "90 天：复盘一次——哪步最慢、哪步最容易错、要不要换方向",
            "两个放弃点：第 2 周（新鲜感没了）和第 5 周（第一个成品被否定），提前约人互相打卡",
            fill("下一步：进阶课（{topic}进阶实战）→ 陪跑社群（每周答疑 + 作业批改）→ 1 对 1 诊断，按需要选，不用全买", d),
        ],
        practice="当场写下 30 天第一周的具体安排：哪天、几点、做哪一步。",
        homework="把 30 天第一周计划发到群里打卡；卡住了在群里问，别自己憋着。",
    )


def lesson_combo3(d):
    return dict(
        stage="起步",
        title=fill("从「{pain}」到第一次小成功：这门课怎么带你走", d),
        goal="一次说清为什么必须现在解决，并当场做出第一个最小版本",
        points=[
            fill("「{pain}」的三个真实原因：不是能力问题，是顺序反了", d),
            "不解决的代价：再拖一年会损失什么（时间和钱各算一笔）",
            "这门课 3 节的全景图：先做出来，再补方法，最后定计划",
            "第一次小成功：只做 3 个动作，做出能看的第一版",
            "三条及格线：怎么知道自己做对了",
        ],
        practice="跟做：暂停视频，用 10 分钟做出第一版。",
        homework="交第一版 + 三句话：现在怎么做、卡在哪、想达到什么。",
    )


def lesson_mid3(d):
    return dict(
        stage="方法",
        title=fill("方法加练习：把{topic}做完整的 5 步", d),
        goal="拿到 5 步流程和一张模板，能把事情从开始做到交出去",
        points=[
            "先定终点：交出去的东西长什么样",
            "5 步流程：每步一个动作、一个产出（全程演示）",
            "最容易崩的一步，以及补救方案",
            "常见坑：目标太大、只学不做、中途换方向",
        ],
        practice="拿你手头的一件事，按 5 步走一遍，写下每步产出。",
        homework="交流程表（5 步 + 每步产出）+ 一句「哪一步最卡」。",
    )


def build_lessons(d, n):
    if n == 3:
        ls = [lesson_combo3(d), lesson_mid3(d), lesson_last(d)]
    elif n == 4:
        ls = [lesson_first(d, n), lesson_success(d), lesson_mid(0, d), lesson_last(d)]
    else:
        ls = [lesson_first(d, n), lesson_success(d), lesson_base(d)]
        mids = n - 5
        half = mids / 2
        for k in range(mids):
            L = lesson_mid(k, d)
            L["stage"] = "方法" if k < half else "落地"
            ls.append(L)
        ls += [lesson_drill(d), lesson_last(d)]
    for i, L in enumerate(ls, 1):
        L["no"] = i
        L.setdefault("stage", "方法")
    return ls


# ---------- 首节讲稿 ----------

def script_plan(d, L, next_title):
    m = float(L["minutes"])
    hook = 0.5
    pain = max(1.0, round(m * 0.15, 1))
    goal = max(0.5, round(m * 0.08, 1))
    summary = 1.0 if m >= 10 else 0.5
    prev = 0.5
    body = round(m - hook - pain - goal - summary - prev, 1)
    if body <= 1.5:
        body = max(1.5, m * 0.5)
    seg = round(body / 3, 1)
    parts = [
        ("开场 30 秒钩子", hook, "1 秒",
         "〔看镜头，停 1 秒再开口〕\n"
         f"先对个号：如果你的情况是「{d['audience']}」，那你大概率遇到过这件事：{d['pain']}。\n"
         "先别急着怪自己不够努力。接下来这几分钟，我不讲理论，就带你把第一版做出来——"
         "做完你再判断这门课值不值得往下学。"),
        ("痛点共鸣", pain, "2 秒",
         "我知道你试过。〔停 1 秒〕\n"
         "你可能收藏了一堆教程，看完就放下了；可能照着别人的方法做过一遍，结果不对；"
         "也可能做到一半，不知道下一步该干什么。\n"
         "这三种情况我都见过。问题通常不在你，而在这三件事："
         "〔第一，目标太大，没有一个能交出去的最小版本；第二，缺一个能对照的样板；第三，错了没人告诉你。〕\n"
         "所以这门课的顺序是：先做出一个小的，再补方法，最后放大。"),
        ("本节目标", goal, "1 秒",
         "这一节结束时，你手上会有三样东西：\n"
         "〔1. 一张写清现状和目标的纸；2. 一个能拿出手的第一版；3. 三条自查标准。〕\n"
         "做不到就把视频倒回去再做一遍；做到了，后面的课才有意义。"),
        ("讲解一：为什么会卡在这里", seg, "2 秒",
         "我们先看原因。〔停 2 秒，让对方反应一下〕\n"
         f"「{d['pain']}」这件事，通常不是不会做，而是顺序反了：先学技巧、再想目标；先买工具、再想做什么；"
         "先追求完整、再考虑能不能交出去。\n"
         "举个例子：〔换成你自己或学员的真实经历——谁、什么起点、卡在哪、怎么过的，30 秒讲完，不美化。〕\n"
         "注意：例子里的数字越具体越好（多久、多少钱、失败了几次），这是建立信任最快的一段。"),
        ("讲解二：正确的顺序", seg, "2 秒",
         "正确的顺序反过来：先定终点，再拆步骤，最后挑工具。〔停 2 秒〕\n"
         "这一步只做三件事：\n"
         "　1）终点：做完之后交出去的东西长什么样，说清一条标准；\n"
         "　2）步骤：把过程拆成 5 步，每步一个动作、一个产出；\n"
         "　3）工具：能完成就行，不必最贵最新。\n"
         "举个例子：〔用同一个例子往下讲，说明按正确顺序做完，结果差在哪，最好给两个能比的数字。〕"),
        ("讲解三：跟着做一遍", max(0.5, round(body - 2 * seg, 1)), "3 秒",
         "现在跟着我做，随时可以暂停。〔停 3 秒〕\n"
         "我打开〔工具或模板，画面切屏〕，先……再……最后……\n"
         "举个例子：〔拿一份学员作业或你以前的成品当样板，边看边讲「这样为什么算过、那样差在哪」。〕\n"
         "到这里停一下：〔点名最容易错的那一步，放慢速度再讲一遍〕。这一步错了，后面全要返工。\n"
         "做完用三条及格线自查：〔1. 能不能一句话说清做了什么；2. 别人看不看得懂；3. 你愿不愿意拿它给人看。〕"
         "三条都过，这一节就成了。"),
        ("小结", summary, "",
         "回顾一下这一节：〔第一……；第二……；第三……〕。\n"
         "如果只记一句话，记这句：〔这门课最重要的一条判断标准〕。"),
        ("下节预告", prev, "",
         f"下一节我们讲「{next_title}」，会用到今天做出来的第一版，先别删。\n"
         "下课之前把作业做了——〔作业用一句话说清〕。我们下节见。"),
    ]
    used, out = 0.0, []
    for title, mins, pause_s, text in parts:
        st = used
        used = round(used + mins, 1)
        out.append(dict(title=title, minutes=mins, start=st, end=used, pause=pause_s,
                        text=text, words=word_range(mins)))
    return out


# ---------- 海报提示词 ----------

def poster_prompt(d, lessons):
    n = len(lessons)
    total = sum(L["minutes"] for L in lessons)
    price = d["price"] or 0
    price_txt = f"{fmt(price)} 元" if price else "〔填售价〕"
    main = (f"画面主体：一位目标学员（{d['audience']}）坐在桌前，桌面干净，只放〔笔记本电脑 / 本子加笔 / 手机支架〕；"
            "人物侧身或背影，不露正脸，左侧留出约 40% 的空白放文字。"
            "背景用同色系的浅色墙面或整块色块，不要堆书架、咖啡杯和便签。"
            f"右下角放一个代表「{d['topic']}」的具体物件，占画面 15% 以内。")
    color = ("三色以内：主色 #1F3A5F（稳、专业，用于背景块和主标题）、"
             "强调色 #FF6B35（只用在价格和角标，面积不超过 10%）、底色 #F7F3EC（文字区）。"
             "不要渐变叠渐变，不要超过三种颜色。")
    text = (f"第一层主标题：≤12 字，最大字号，占画面宽度 60–70%；"
            f"第二层副标题：≤20 字，主标题一半字号；"
            f"第三层信息条：「{n} 节课 · {total} 分钟 · 每节作业」，小字号，放主标题下方；"
            f"第四层价格区：底部或右下，写「{price_txt}」，用强调色；"
            "角标「限时 / 首发」只在真有活动时加。")
    size = ("1080×1440 像素（3:4 竖版），四周安全边距 72 像素，文字不贴边；"
            "同一版式再出一张 1080×1080 方图，用于朋友圈和课程平台封面。")
    one = (f"生成一张中文课程海报，竖版 3:4，1080×1440。{main}{color}"
           f"排版层级：{text}画面干净、有杂志感，白天自然光，浅景深，文字清晰不虚。"
           f"课程主题：{d['topic']}；目标人群：{d['audience']}。")
    negative = ("不要：乱码文字、错别字、多余的手指、水印、logo、复杂 3D 渲染、荧光色、"
                "超过三色的配色、人物正脸大特写、密密麻麻的小字。")
    variants = [
        ("人物场景版", "用上面的整段提示词，人物侧身、留白放标题，适合详情页头图和朋友圈。"),
        ("纯文字排版版", "去掉人物，只留大色块和三层文字，标题占画面 1/2，适合信息流广告。"),
        ("物件特写版", f"只拍代表「{d['topic']}」的那一个物件，背景虚化，标题压在画面上三分之一，适合做系列课统一封面。"),
    ]
    return dict(main=main, color=color, text=text, size=size, one=one,
                negative=negative, variants=variants, n=n, total=total, price=price_txt)


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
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

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def lines(self, text, size=11, font="宋体", bold=False, color=None):
        for line in str(text).split("\n"):
            self.p(line, size, font, bold, color=color)

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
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

    def save(self, out):
        self.d.save(str(out))


def write_script(out, d, lessons, plan):
    L = lessons[0]
    d0 = d
    doc = Doc()
    doc.p(f"《{d0['topic']}》第一讲讲稿", 20, "黑体", True, center=True, after=2)
    doc.p(f"{L['title']}", 12, "黑体", False, center=True, after=2)
    lo, hi = word_range(L["minutes"])
    doc.p(f"本节 {L['minutes']} 分钟　｜　按 220–260 字/分钟，口播约 {lo:,}–{hi:,} 字　｜　"
          f"目标人群：{d0['audience']}", 9.5, color=(110, 110, 110), center=True, after=10)

    doc.h("一、本节节奏表")
    rows, used = [], 0.0
    for s in plan:
        rows.append([s["title"], f"{s['minutes']:g} 分钟", f"{mmss(s['start'])}–{mmss(s['end'])}",
                     f"{s['words'][0]:,}–{s['words'][1]:,} 字", s["pause"] or "—"])
    doc.table(["段落", "时长", "时间轴", "预计字数", "停顿"], rows, [5.4, 2.2, 3.0, 3.4, 1.8], 9)
    doc.hint("字数按口播语速 220–260 字/分钟估。写稿时先按字数下限写，录的时候自然会多几句。")

    doc.h("二、口播讲稿")
    for i, s in enumerate(plan, 1):
        st, en = mmss(s["start"]), mmss(s["end"])
        q = doc.p(f"{i}｜{s['title']}", 12, "黑体", True, before=8, after=2)
        q.paragraph_format.keep_with_next = True
        doc.hint(f"　{st}–{en}　预计 {s['minutes']:g} 分钟　约 {s['words'][0]:,}–{s['words'][1]:,} 字")
        doc.lines(s["text"], 11)
        if s["pause"]:
            doc.p(f"〔停顿 {s['pause']}：让观众消化，也方便剪辑分段〕", 9, color=(150, 90, 30), after=6)
        else:
            doc.p("")

    doc.h("三、录制提示")
    for t in [
        "分段录：一个段落一条视频，错了只重录这一句，别整条重来。",
        "每 2–3 分钟留一个停顿点，剪辑时好切，观众也不累。",
        "语速控制在每分钟 220–260 字；讲例子时可以慢一点，讲结论时可以快一点。",
        "方括号〔〕里的内容必须换成你自己的经历和数字；不换的话，这一节就是一篇通用模板，转化会差很多。",
        "第一节别超过本节时长：超了就拆成两节，或者在下一节继续——完播率比讲全更重要。",
    ]:
        doc.p("· " + t, 10, after=3)
    doc.save(out)


def write_page(out, d, lessons):
    n = len(lessons)
    total = sum(L["minutes"] for L in lessons)
    price = d["price"] or 0
    per = price / n if price else 0
    anchor = int(math.ceil(price * 1.5 / 10.0) * 10 - 1) if price else 0
    topic, audience, pain = d["topic"], d["audience"], d["pain"]
    teacher = d["teacher"] or "〔填你的名字和一句话背景〕"
    doc = Doc()
    doc.p(f"《{topic}》详情页文案", 20, "黑体", True, center=True, after=2)
    doc.p(f"{n} 节 · {total} 分钟 · 建议售价 {fmt(price)} 元　｜　改完直接贴到课程平台", 9.5,
          color=(110, 110, 110), center=True, after=10)

    doc.h("一、标题（3 个备选，按渠道挑）")
    doc.table(["序号", "标题", "适合"], [
        ["1", f"《{topic}》：{audience}从 0 到能交付，{n} 节课跟着做", "详情页主标题、搜索场景"],
        ["2", f"别再为「{pain}」交学费了——{n} 节课，把{topic}做成能用的成品", "朋友圈、社群、私聊转发"],
        ["3", f"{n} 节课 · {total} 分钟 · 1 套模板：{audience}的{topic}入门课", "信息流广告、平台推荐位"],
    ], [1.4, 10.4, 4.2], 9.5)
    doc.hint("标题只留一个重点：要么说结果，要么说痛点，要么说数字。三个都塞进去就没人点。")

    doc.h("二、副标题")
    doc.p(f"{n} 节录播课 + 每节作业 + 模板包，学完能独立完成一次{topic}；不用囤课，按顺序做就行。")
    doc.hint("副标题别重复标题，补一句「凭什么信你」或者「学完拿到什么」。")

    doc.h("三、适合谁 / 不适合谁")
    doc.p("适合：", 11, bold=True, after=2)
    for t in [f"{audience}，尤其是刚开始做{topic}、身边没人带的",
              f"已经试过，但总卡在「{pain}」的",
              "想在一个月内做出第一个成品、拿出去用的人",
              "能每周拿出 2 次、每次 45 分钟的人"]:
        doc.p("· " + t, 10, after=2)
    doc.p("不适合：", 11, bold=True, before=6, after=2)
    for t in ["想找「一键生成」工具的——这门课要动手",
              "已经有稳定方法、只想学高级技巧的",
              "买了不打算做作业的（作业是这门课的一半）"]:
        doc.p("· " + t, 10, after=2)
    doc.hint("写清「不适合谁」反而更容易成交：对号入座的人会更信你。")

    doc.h("四、学完能得到什么")
    for t in [f"能独立完成一次完整的{topic}，不是只会说概念",
              f"手里有一套 5 步流程 + 1 张模板，下次直接套",
              f"知道「{pain}」这类问题出在哪一步，不用再瞎试",
              "有一套自查标准，做完能自己判断好坏",
              f"有一份 30 / 60 / 90 天的执行计划，学完不会停在「看完了」",
              "作业有人看、有人回，卡住不至于放弃"]:
        doc.p("● " + t, 10.5, after=3)

    doc.h("五、课程目录")
    rows = [[str(L["no"]), L["title"], f"{L['minutes']} 分钟"] for L in lessons]
    doc.table(["节", "标题", "时长"], rows, [1.4, 11.6, 3.0], 9.5)
    doc.hint("目录页把第一节标成「免费试看」；标题里尽量带结果词，别只写「基础概念」。")

    doc.h("六、讲师介绍模板")
    doc.p(f"我是〔姓名〕，{teacher}。", 10.5, after=3)
    doc.p(f"过去〔X 年〕我一直在做{topic}相关的事：〔写 2 件能验证的具体事——服务过谁、做出过什么、"
          f"数字是多少〕。带过〔X〕位学员，最常见的问题就是「{pain}」，所以我把走过的路拆成了这 {n} 节课。", 10.5, after=3)
    doc.p("我不承诺学完一定怎样，但可以保证：每一节都有能立刻动手的部分，作业我会看。", 10.5, after=3)
    doc.hint("讲师介绍只写能验证的事：年限、案例、数字。形容词越少越可信。")

    doc.h("七、价格锚点怎么写")
    if price:
        doc.p(f"单节折算：{fmt(price)} ÷ {n} = {fmt(per)} 元/节，比一杯咖啡贵一点。", 10.5, after=3)
        doc.p(f"对比锚点：一次 1 对 1 咨询通常 500–2,000 元，这门课相当于一次咨询的 "
              f"{price / 2000 * 100:.0f}%–{price / 500 * 100:.0f}%；自己摸索通常要 3–6 个月。", 10.5, after=3)
        doc.p(f"三档写法：原价 ¥{anchor}（划线）→ 首发价 ¥{fmt(price)} → 两人拼团 ¥{fmt(round(price * 0.8))}。", 10.5, after=3)
    else:
        doc.p("先定价：单节折算控制在 20–80 元之间最好卖；原价写售价的 1.5 倍做划线价。", 10.5, after=3)
    doc.p("顺序：先写「学完能省什么 / 能换什么」，再写价格，最后写「今天下单多得到什么」"
          "（作业批改、模板包、答疑群，任选一样，别全给）。", 10.5, after=3)
    doc.hint("别写「原价 999 现价 99」这种一眼假的锚点；划线价和实际成交价差 1.5 倍以内更可信。")

    doc.h("八、常见问题（5 条，直接抄）")
    faq = [
        ("零基础能学吗？",
         f"能。第 1–3 节就是从零开始的，第一节只要求你动手做一个小东西，不需要任何基础。"
         f"真正需要的是每周两次、每次 45 分钟的时间。"),
        ("学完多久能见效？",
         f"按课程节奏，第 1 节就能做出第一版；{n} 节全部跟完大约 〔2–4 周〕。"
         f"能不能出结果取决于你做的次数，不是看完的次数。"),
        ("课程能看多久？有更新吗？",
         f"〔一次购买，长期可看 / 有效期 1 年〕。内容有更新会直接加进原课程，不另外收费。"),
        ("有作业和答疑吗？",
         f"每节一个 10–20 分钟能做完的作业；答疑在学员群，〔每周固定 1 次集中回复〕，"
         f"紧急问题群里问，我看到会回。"),
        ("不合适能退吗？",
         f"〔按平台规则：购买后 7 天内、看课进度不超过 20% 可退〕。"
         f"建议先看第一节试看，确认风格适合你再买。"),
    ]
    for i, (q, a) in enumerate(faq, 1):
        doc.p(f"{i}. {q}", 10.5, bold=True, after=2)
        doc.p("　 " + a, 10, after=4)
    doc.hint("方括号里按你的实际情况改：有效期、退款规则写清楚，能少一半售后。")

    p = poster_prompt(d, lessons)
    doc.h("附：海报提示词（贴给 hopkit-imagegen）")
    doc.p("① 主视觉", 10.5, bold=True, after=2)
    doc.p(p["main"], 10, after=4)
    doc.p("② 配色", 10.5, bold=True, after=2)
    doc.p(p["color"], 10, after=4)
    doc.p("③ 文案层级", 10.5, bold=True, after=2)
    doc.p(p["text"], 10, after=4)
    doc.p("④ 尺寸", 10.5, bold=True, after=2)
    doc.p(p["size"], 10, after=4)
    doc.p("⑤ 整段提示词（复制这一整段）", 10.5, bold=True, after=2)
    doc.p(p["one"], 10, after=4)
    doc.p("⑥ 负面提示", 10.5, bold=True, after=2)
    doc.p(p["negative"], 10, after=4)
    doc.p("⑦ 三个变体", 10.5, bold=True, after=2)
    for name, txt in p["variants"]:
        doc.p(f"· {name}：{txt}", 10, after=2)
    doc.hint("出图后检查：文字有没有错字、价格有没有写对、标题在手机缩略图下还看不看得清。")

    doc.h("最后：上架前自查")
    for t in ["标题、副标题、目录、价格四处说法一致（节数、时长别对不上）",
              "所有〔〕都换成了真实内容，没有遗留占位符",
              "不写「包过、包赚、保证月入」这类承诺，平台会限流或下架",
              "试看片段剪第一节前 3 分钟，别放纯自我介绍"]:
        doc.p("· " + t, 10, after=3)
    doc.p(DISCLAIM, 9, color=(120, 120, 120), before=6)
    doc.save(out)


# ---------- Excel ----------

def write_outline(out, d, lessons):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    n = len(lessons)
    total = sum(L["minutes"] for L in lessons)
    price = d["price"] or 0
    wb = Workbook()
    ws = wb.active
    ws.title = "课程概览"
    ws["A1"] = f"《{d['topic']}》课程大纲"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "本机生成，不联网、不上传；每节 8–20 分钟，前 3 节先解决「为什么要学」和「第一次小成功」"
    ws["A2"].font = Font(size=9, color="787878")

    info = [
        ("课程主题", d["topic"]),
        ("目标人群", d["audience"]),
        ("核心痛点", d["pain"]),
        ("总时长", f"{total} 分钟"),
        ("节数", f"{n} 节"),
        ("每节时长", f"{min(L['minutes'] for L in lessons)}–{max(L['minutes'] for L in lessons)} 分钟"),
        ("售价", f"{fmt(price)} 元"),
        ("单节折算", f"{fmt(price / n if price else 0, 2)} 元/节"),
        ("讲师背景", d["teacher"] or "（未填）"),
        ("交付形式", d["format"]),
        ("预计口播总字数", f"{total * W_LO:,}–{total * W_HI:,} 字（220–260 字/分钟）"),
        ("建议录制", f"按每天录 3 节算，约 {math.ceil(n / 3)} 天；首节讲稿已单独出 Word"),
    ]
    for i, (k, v) in enumerate(info, 4):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 1).fill = PatternFill("solid", fgColor="DCE6F1")
        c = ws.cell(i, 2, v)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[i].height = max(18, 16 * (dw(str(v)) // 44 + 1))
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 70

    ws2 = wb.create_sheet("课程大纲")
    ws2["A1"] = "节号｜阶段｜标题｜时长｜学习目标｜要点｜案例或练习｜作业"
    ws2["A1"].font = Font(bold=True, size=12)
    head = ["节号", "阶段", "标题", "时长（分钟）", "学习目标", "要点", "案例或练习", "作业"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, L in enumerate(lessons, 3):
        vals = [L["no"], L["stage"], L["title"], L["minutes"], L["goal"],
                "\n".join(f"{k}) {p}" for k, p in enumerate(L["points"], 1)),
                L["practice"], L["homework"]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            c.alignment = Alignment(wrap_text=True, vertical="top",
                                    horizontal="center" if j in (1, 2, 4) else "left")
        ws2.row_dimensions[i].height = max(40, 15 * (len(L["points"]) + 1))
    for j, w in enumerate([6, 7, 30, 11, 34, 52, 30, 30], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A3"

    ws3 = wb.create_sheet("时间分配")
    for j, h in enumerate(["节号", "标题", "时长（分钟）", "累计（分钟）",
                           "占比", "预计字数下限", "预计字数上限"], 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E2EFDA")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    used = 0
    for i, L in enumerate(lessons, 2):
        used += L["minutes"]
        lo, hi = word_range(L["minutes"])
        for j, v in enumerate([L["no"], L["title"], L["minutes"], used,
                               L["minutes"] / total if total else 0, lo, hi], 1):
            c = ws3.cell(i, j, v)
            if j == 5:
                c.number_format = "0.0%"
            elif j in (6, 7):
                c.number_format = "#,##0"
            c.alignment = Alignment(wrap_text=True, vertical="top")
    r = len(lessons) + 2
    ws3.cell(r, 1, "合计").font = Font(bold=True)
    ws3.cell(r, 3, total).font = Font(bold=True)
    ws3.cell(r, 6, total * W_LO).number_format = "#,##0"
    ws3.cell(r, 7, total * W_HI).number_format = "#,##0"
    for j, w in enumerate([7, 34, 13, 13, 9, 14, 14], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("上架清单")
    for j, h in enumerate(["序号", "项目", "要求", "状态"], 1):
        c = ws4.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FFF2CC")
        c.alignment = Alignment(horizontal="center")
    items = [
        ("封面", "1080×1440 主图，标题 12 字以内，手机上缩略图能看清；提示词见详情页文案附录"),
        ("详情页", "标题 / 副标题 / 适合谁 / 学完得到什么 / 目录 / 讲师 / 价格 / 5 条 FAQ 齐全"),
        ("试看", "第一节前 3 分钟剪成试看片段，放钩子和第一次小成功，别放自我介绍"),
        ("定价", "单节折算 20–80 元最好卖；原价写售价 1.5 倍以内做划线价"),
        ("作业", "每节一个 10–20 分钟能做完的作业，写清交到哪、什么时候交"),
        ("答疑", "学员群 + 每周固定 1 次集中回复，响应时间写进详情页"),
        ("复购", "最后一节留进阶课 / 陪跑社群 / 1 对 1 诊断的入口，按需要选"),
        ("上线", "前 3 天发预告，首日发学员案例；上线后每周看一次完课率"),
        ("核对", "节数、时长、价格在标题、目录、详情页三处说法一致"),
    ]
    for i, (k, v) in enumerate(items, 2):
        ws4.cell(i, 1, i - 1)
        ws4.cell(i, 2, k)
        c = ws4.cell(i, 3, v)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws4.row_dimensions[i].height = max(30, 16 * (dw(v) // 46 + 1))
    for j, w in enumerate([6, 12, 86, 10], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---------- 命令 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "课程配置示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "课程配置"
    ws["A1"] = "示例：一门 10 节的录播课配置（内容可以整行替换成你的）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["项目", "内容"], 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    rows = [
        ("主题", "小红书起号与第一篇笔记"),
        ("目标人群", "25–40 岁、有主业、想靠内容做副业的上班族"),
        ("痛点", "发了 20 篇笔记没流量，不知道问题出在选题还是封面"),
        ("总时长", 120),
        ("节数", 10),
        ("售价", 299),
        ("讲师背景", "6 年内容运营，带过 300 多个账号从 0 到 1 万粉"),
        ("交付形式", "视频录播 + 图文讲义 + 每节作业 + 学员群答疑"),
    ]
    for i, (k, v) in enumerate(rows, 3):
        ws.cell(i, 1, k).font = Font(bold=True)
        c = ws.cell(i, 2, v)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[i].height = max(20, 16 * (dw(str(v)) // 34 + 1))
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 64

    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "主题：这门课讲什么，写在 20 字以内。",
        "目标人群：卖给谁——年龄、职业、阶段，写得越具体，详情页越好写。",
        "痛点：学员现在最难受的一件事，用他自己的话说，别写「效率低」这种空词。",
        "总时长：分钟数，写「2 小时」也行；总时长 ÷ 节数要落在每节 8–20 分钟之间。",
        "节数：3–30 节；10 节是最常见的录播课长度。",
        "售价：元，必须大于 0；拿不准先填 99。",
        "讲师背景：一句话，写能验证的年限和案例，不写形容词。",
        "交付形式：录取播、直播、图文、作业、答疑，按实际写。",
        "表头写「主题」「节数」就能认出来，括号里的单位会自动忽略；也可以是第一行列名、第二行填值的排法。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 90
    wb.save(str(out))
    print(f"已存：{out}")
    print("示例是 10 节、120 分钟、每节 12 分钟、售价 299 元。")
    print("\n接着跑：build 课程配置示例.xlsx　和　check 课程配置示例.xlsx")
    return 0


def cmd_check(a):
    if not a.file:
        return selftest()
    f, cfg = load_config(a.file)
    data, errs, warns = audit(cfg)
    print(f"检查 {f.name}\n")
    for key, label, _ in FIELDS:
        v = data.get(key)
        if v in (None, ""):
            print(f"  {label}：（空）")
        elif key == "total":
            print(f"  总时长：{v} 分钟")
        elif key == "lessons":
            print(f"  节数：{v} 节")
        elif key == "price":
            print(f"  售价：{fmt(v)} 元")
        else:
            print(f"  {label}：{v}")
    print()
    if errs:
        for e in errs:
            print(f"  ✘ {e}")
    else:
        n, total = data["lessons"], data["total"]
        print(f"  ✔ 节数 {n}，在 {MIN_N}–{MAX_N} 之间")
        print(f"  ✔ 总时长 {total} 分钟 ÷ {n} 节 = {total / n:.1f} 分钟/节，在 {MIN_PER}–{MAX_PER} 分钟之间")
        print("  ✔ 目标人群、痛点、售价都填了，且售价大于 0")
        print("  ✔ 前 3 节解决「为什么要学」和「第一次小成功」，最后一节有行动清单和复购钩子（build 时按规则排）")
    for w in warns:
        print(f"  ⚠ {w}")
    print()
    if errs:
        print(f"结论：{len(errs)} 个问题要改，改完再 build。")
        return 2
    print("结论：可以 build。")
    return 0


def selftest():
    print("参数校验：用内置算例检查分钟分配、课程结构和字数估算\n")
    bad = 0
    for total, n in ((120, 10), (83, 10), (24, 3), (600, 30), (150, 9)):
        mins = split_minutes(total, n)
        ok = sum(mins) == total and MIN_PER <= min(mins) and max(mins) <= MAX_PER and len(mins) == n
        if not ok:
            print(f"  ✘ 分配 {total} 分钟给 {n} 节：{mins}（合计 {sum(mins)}）")
            bad += 1
    for n in range(MIN_N, MAX_N + 1):
        d = {"topic": "测试主题", "audience": "测试人群", "pain": "测试痛点"}
        ls = build_lessons(d, n)
        if len(ls) != n:
            print(f"  ✘ {n} 节：只排出 {len(ls)} 节")
            bad += 1
            continue
        if [L["no"] for L in ls] != list(range(1, n + 1)):
            print(f"  ✘ {n} 节：节号不连续")
            bad += 1
        for L in ls:
            if not (3 <= len(L["points"]) <= 5):
                print(f"  ✘ {n} 节第 {L['no']} 节要点有 {len(L['points'])} 条（要 3–5 条）")
                bad += 1
            if not L["practice"] or not L["homework"] or not L["goal"] or not L["title"]:
                print(f"  ✘ {n} 节第 {L['no']} 节缺目标/练习/作业")
                bad += 1
        first3 = " ".join(L["title"] + L["goal"] for L in ls[:3])
        if "为什么" not in first3 or "小成功" not in first3:
            print(f"  ✘ {n} 节：前 3 节没同时覆盖「为什么要学」和「第一次小成功」")
            bad += 1
        last = ls[-1]
        if "行动清单" not in last["title"] or not any("进阶课" in p for p in last["points"]):
            print(f"  ✘ {n} 节：最后一节缺行动清单或复购钩子")
            bad += 1
    for minutes, want in ((12, (2640, 3120)), (8, (1760, 2080)), (20, (4400, 5200))):
        if word_range(minutes) != want:
            print(f"  ✘ {minutes} 分钟的字数估算：{word_range(minutes)}，应为 {want}")
            bad += 1
    for bad_total, bad_n in ((70, 10), (210, 10), (0, 10), (120, 2), (120, 31)):
        cfg = {"topic": "测试", "audience": "测试", "pain": "测试", "total": bad_total,
               "lessons": bad_n, "price": 99}
        _, errs, _ = audit(cfg)
        if not errs:
            print(f"  ✘ {bad_total} 分钟 / {bad_n} 节：应该报错但通过了")
            bad += 1
    if bad:
        print(f"\n结论：{bad} 处不对，先别用。")
        return 2
    print("  ✔ 分钟分配：24/83/120/150/600 分钟共 5 组，合计对得上，每节都在 8–20 分钟")
    print(f"  ✔ 结构规则：{MIN_N}–{MAX_N} 节共 {MAX_N - MIN_N + 1} 种长度，每节 3–5 条要点、都有练习和作业，"
          "前 3 节覆盖为什么学 + 小成功，末节有行动清单和复购钩子")
    print("  ✔ 字数估算：8 分钟 1,760–2,080 字、12 分钟 2,640–3,120 字、20 分钟 4,400–5,200 字")
    print("  ✔ 越界拦截：每节不足 8 分钟、超过 20 分钟、总时长 0、节数 2、节数 31，都能报出来")
    print("\n结论：引擎正常，可以 build。")
    return 0


def cmd_build(a):
    f, cfg = load_config(a.file)
    data, errs, warns = audit(cfg)
    if errs:
        print(f"✘ {f.name} 有 {len(errs)} 个问题：")
        for e in errs:
            print("  · " + e)
        raise hk.UserError("上面的改完再 build（可以先跑 check 看全部问题）")
    for w in warns:
        print(f"⚠ {w}")
    n, total = data["lessons"], data["total"]
    mins = split_minutes(total, n)
    ls = build_lessons(data, n)
    for L, m in zip(ls, mins):
        L["minutes"] = m
    plan = script_plan(data, ls[0], ls[1]["title"] if len(ls) > 1 else "下一节")

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    p_x = hk.new_path(d / "课程大纲.xlsx")
    p_s = hk.new_path(d / "首节讲稿.docx")
    p_p = hk.new_path(d / "详情页文案.docx")
    write_outline(p_x, data, ls)
    write_script(p_s, data, ls, plan)
    write_page(p_p, data, ls)
    pp = poster_prompt(data, ls)

    print(f"《{data['topic']}》\n")
    print("【输入】")
    print(f"  目标人群    {data['audience']}")
    print(f"  核心痛点    {data['pain']}")
    print(f"  总时长      {total} 分钟 ÷ {n} 节")
    print(f"  售价        {fmt(data['price'])} 元（单节折算 {fmt(data['price'] / n, 2)} 元）")
    print(f"  交付形式    {data['format']}")
    print("\n【时间分配】")
    widths = (4, 34, 8, 10)
    print("  " + "  ".join(pad(c, w) for c, w in zip(("节", "标题", "分钟", "累计"), widths)))
    print("  " + "  ".join("-" * w for w in widths))
    used = 0
    for L in ls:
        used += L["minutes"]
        print("  " + "  ".join([pad(L["no"], widths[0]), pad(cut(L["title"], widths[1]), widths[1]),
                                pad(L["minutes"], widths[2], True), pad(used, widths[3], True)]))
    span = f"{min(mins)} 分钟" if min(mins) == max(mins) else f"{min(mins)}–{max(mins)} 分钟"
    print(f"\n  合计 {total} 分钟，每节 {span}；"
          f"预计口播 {total * W_LO:,}–{total * W_HI:,} 字")
    head_n = min(3, n - 1)
    print(f"  结构：前 {head_n} 节先解决「为什么要学」和「第一次小成功」，第 {n} 节给行动清单和复购钩子")
    print("\n【已生成】")
    print(f"  {p_x}")
    print(f"  {p_s}")
    print(f"  {p_p}")
    print("\n【海报提示词（复制给 hopkit-imagegen）】")
    print("  " + pp["one"])
    print("\n下一步：打开 详情页文案.docx，把〔〕里的内容换掉；要封面、宣传视频、课件就 find。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读课程配置、能写课程大纲 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写首节讲稿和详情页文案")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print(f"课程规则：每节 {MIN_PER}–{MAX_PER} 分钟、{MIN_N}–{MAX_N} 节、口播 {W_LO}–{W_HI} 字/分钟；"
          "check 不带参数会跑一遍结构自检")
    print("这个技能在本机生成文本：不联网、不用 Key、不上传，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ck.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("build", help="出课程大纲 Excel、首节讲稿 Word、详情页文案 Word")
    c.add_argument("file", help="课程配置表（.xlsx 或 .csv）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
    c = s.add_parser("check", help="检查配置（时长与节数、人群、痛点、售价、节数越界）；不带文件时自检引擎")
    c.add_argument("file", nargs="?")
    c = s.add_parser("sample", help="造一份 10 节的课程配置示例")
    c.add_argument("--out")
    return hk.run(p, {"build": cmd_build, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
