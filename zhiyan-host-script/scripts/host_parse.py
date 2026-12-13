"""主持词、串词：读稿子，排流程、估时间，核对串词和节目对不对得上。"""
from __future__ import annotations

import re

import hk_route as hk

META = ("场合", "主持人", "主持", "开始", "开场", "限时", "时长", "语速", "地点", "日期")
OPEN = r"尊敬的|亲爱的|各位|女士们|先生们|朋友们|同学们|老师们|来宾|大家好|晚上好|下午好|中午好|上午好"
KINDS = (("致辞", r"致辞|讲话|发言|贺词|证婚|主婚|答谢"), ("抽奖", r"抽奖"), ("颁奖", r"颁奖|表彰|颁发|领奖"),
         ("合唱", r"合唱"), ("歌曲", r"歌|唱|独唱|对唱|说唱|rap"), ("舞蹈", r"舞"),
         ("语言类", r"小品|相声|脱口秀|快板|情景剧|话剧|三句半"), ("朗诵", r"朗诵|诵读|诗"),
         ("器乐", r"演奏|钢琴|古筝|小提琴|吉他|二胡|琵琶|笛|乐器|架子鼓|萨克斯"), ("魔术", r"魔术"),
         ("游戏", r"游戏|互动|有奖问答"), ("视频", r"视频|VCR|短片|宣传片"), ("仪式", r"仪式|交换|戒指|拜|敬茶|改口|切蛋糕|开香槟|点亮|启动"),
         ("开场", r"开场|开幕"), ("结束", r"结束|结尾|闭幕|谢幕|尾声"))
SHOW = {"合唱", "歌曲", "舞蹈", "语言类", "朗诵", "器乐", "魔术"}
TABOO = {"婚礼": ("死", "离婚", "分手", "散伙", "前任", "再婚", "完蛋", "晦气", "破裂"),
         "寿宴": ("死", "去世", "老了", "送终", "后事"), "开业": ("倒闭", "关门", "亏损", "破产", "冷清")}
PLACE = re.compile(r"×{2,}|[xX]{2,}|_{3,}|（(?:姓名|名字|节目名|单位|职务|奖项|某某)）|【(?:待填|填写|此处)[^】]*】|某某|……")
TOGETHER = ("合", "齐", "全体", "众", "一起", "同")
TRANS = ("接下来", "下面", "让我们", "有请", "掌声", "精彩")


class Seg:
    def __init__(self, title):
        self.raw = title
        parts = [p.strip() for p in re.split(r"\s*[|｜]\s*", title)]
        self.name, self.who, self.minutes = parts[0], "", None
        for p in parts[1:]:
            m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(分钟|分|min|秒|s)", p)
            if m:
                self.minutes = float(m[1]) / (60 if m[2] in ("秒", "s") else 1)
            elif p:
                self.who = (self.who + "、" + p).strip("、")
        self.lines = []  # (说话人, 文字)
        self.kind = kind_of(self.name)
        m = re.search(r"《([^》]+)》", self.name)
        self.work = m[1] if m else ""

    @property
    def is_show(self):
        return self.kind in SHOW


def kind_of(name):
    for k, pat in KINDS:
        if re.search(pat, name, re.I):
            return k
    return "其他"


class Doc:
    def __init__(self):
        self.title, self.meta, self.segs = "", {}, []

    @property
    def speakers(self):
        return list(dict.fromkeys(s for g in self.segs for s, _ in g.lines if s))

    @property
    def hosts(self):
        return [s for s in self.speakers if s not in TOGETHER]


def parse(text):
    d = Doc()
    cur = None
    for raw in text.splitlines():
        t = raw.strip()
        if not t:
            continue
        m = re.match(r"^#\s+(.*)$", t)
        if m and not d.title and not d.segs:
            d.title = m[1].strip()
            continue
        if not d.segs:
            kv = re.match(r"^([^：:\s]{2,3})\s*[：:]\s*(.+)$", t)
            if kv and kv[1] in META:
                d.meta[kv[1]] = kv[2].strip()
                continue
        m = re.match(r"^#{2,6}\s+(.*)$", t)
        if m:
            cur = Seg(m[1].strip())
            d.segs.append(cur)
            continue
        if t.startswith("|") and t.endswith("|"):  # Word 里的表格行
            cells = [c.strip() for c in t.strip("|").split("|")]
            if cells and re.fullmatch(r"\d{1,3}[.、]?", cells[0]):
                cells = cells[1:]
            head = cells and re.fullmatch(r"序号|节目|节目名称?|环节|名称|内容|流程|项目", cells[0])
            if len(cells) >= 2 and cells[0] and not head and not re.fullmatch(r"[-:\s]+", cells[0]):
                cur = Seg(" | ".join(c for c in cells if c))
                d.segs.append(cur)
            continue
        if cur is None:
            if not d.title and len(t) <= 24 and not re.search(r"[。！？，,：:]", t):
                d.title = t
                continue
            cur = Seg("开场")
            d.segs.append(cur)
        sp = re.match(r"^([^：:\s，。,]{1,4})\s*[：:]\s*(.+)$", t)
        if sp and not re.search(OPEN, sp[1]):
            cur.lines.append((sp[1], sp[2].strip()))
        else:
            cur.lines.append(("", t))
    if not d.segs:
        raise hk.UserError("没读到内容：每个环节写一行「## 节目：舞蹈《xx》| 表演者 | 4 分钟」，下面一行一句串词，开头写「A：」「B：」分主持人")
    return d


def clean(text):
    return re.sub(r"【[^】]*】", "", text).replace("**", "")


def spoken(text):
    t = clean(text)
    return len(re.findall(r"[一-鿿]", t)) + len(re.findall(r"[A-Za-z]+|\d+(?:\.\d+)?", t))


def cpm_of(d, override=None):
    if override:
        return override
    m = re.search(r"\d+", d.meta.get("语速", ""))
    return int(m[0]) if m else 210


def limit_of(d, override=None):
    if override:
        return override * 60
    for k in ("限时", "时长"):
        m = re.search(r"(\d+(?:\.\d+)?)\s*(小时|分钟|分|min)", d.meta.get(k, ""))
        if m:
            return float(m[1]) * (3600 if m[2] == "小时" else 60)
    return None


def start_of(d):
    m = re.search(r"(\d{1,2})[:：点](\d{2})?", d.meta.get("开始", "") or d.meta.get("开场", ""))
    return (int(m[1]) * 60 + int(m[2] or 0)) * 60 if m else None


def scene_of(d):
    s = d.meta.get("场合", "") + d.title
    for k, pat in (("婚礼", r"婚|订婚"), ("寿宴", r"寿"), ("开业", r"开业|开张|庆典"), ("年会", r"年会|尾牙|年终"),
                   ("晚会", r"晚会|联欢|元旦|迎新|毕业"), ("班会", r"班会")):
        if re.search(pat, s):
            return k
    return "其他"


def mmss(sec):
    sec = int(round(sec))
    return f"{sec // 60}:{sec % 60:02d}"


def clock(sec):
    sec = int(round(sec)) % 86400
    return f"{sec // 3600}:{sec // 60 % 60:02d}"


def timing(d, cpm):
    """每个环节：(环节, 串词秒数, 节目秒数, 开始秒, 结束秒)；串词在节目前面讲"""
    rows, acc = [], 0.0
    for g in d.segs:
        talk = spoken("".join(t for _, t in g.lines)) / cpm * 60
        show = (g.minutes or 0) * 60
        rows.append((g, talk, show, acc, acc + talk + show))
        acc += talk + show
    return rows


def check(d, minutes=None, cpm=None):
    out = []
    cpm = cpm_of(d, cpm)
    rows = timing(d, cpm)
    total = rows[-1][4] if rows else 0
    lim = limit_of(d, minutes)
    if lim and total > lim * 1.1:
        out.append(("✘", f"整场估计 {mmss(total)}，限时 {mmss(lim)}", f"多了 {mmss(total - lim)}：删节目或缩串词"))
    elif lim and total < lim * 0.7:
        out.append(("提醒", f"整场估计 {mmss(total)}，限时 {mmss(lim)}", "还空出不少，节目时长写全了吗"))
    body = "\n".join(t for g in d.segs for _, t in g.lines) + "\n" + "\n".join(g.raw for g in d.segs)
    ph = sorted({m[0] for m in PLACE.finditer(body)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", "节目名、表演者、领导职务、奖项换成真的"))
    nomin = [g.name for g in d.segs if (g.is_show or g.kind in ("致辞", "游戏", "视频", "抽奖", "颁奖")) and g.minutes is None]
    if nomin:
        out.append(("提醒", f"{len(nomin)} 个环节没写时长：{'、'.join(nomin[:3])}", "标题后面加「| 4 分钟」，整场时间才算得准"))
    for i, g in enumerate(d.segs):
        text = clean("".join(t for _, t in g.lines))
        if g.is_show or g.kind in ("致辞", "颁奖", "抽奖", "游戏"):
            if not text:
                prev = d.segs[i - 1] if i else None
                out.append(("提醒", f"「{g.name}」前面没有串词", "主持人要把它引出来；连着上的节目也至少报一句幕"
                            if not prev or prev.is_show else "报一句幕再上"))
                continue
            names = [x for x in (g.work, *re.split(r"[、，,]", g.who)) if x]
            if g.is_show and names and not any(x in text for x in names):
                out.append(("提醒", f"「{g.name}」的串词里没报节目名或表演者", "报幕一般要说出节目名和谁来表演"))
            other = [w for w in re.findall(r"《([^》]+)》", text) if g.work and w != g.work]
            if other and g.work and g.work not in text:
                out.append(("✘", f"「{g.name}」的串词报的是《{other[0]}》", f"和节目单上的《{g.work}》对不上"))
        n = spoken(text)
        if g.kind not in ("开场", "结束") and n / cpm * 60 > 75:
            out.append(("提醒", f"「{g.name}」前的串词约 {n} 字，要讲 {mmss(n / cpm * 60)}", "串词一般 30 秒到 1 分钟，长了观众会等急"))
    shows = [g for g in d.segs if g.is_show]
    pairs = [(a, b) for a, b in zip(d.segs, d.segs[1:]) if a.is_show and a.kind == b.kind]
    if pairs:
        a, b = pairs[0]
        out.append(("提醒", f"{len(pairs)} 处同类节目挨着：「{a.name}」「{b.name}」都是{a.kind}", "歌舞、语言类穿插着排，现场更有起伏"))
    first = d.segs[0]
    ftext = clean("".join(t for _, t in first.lines))
    if not re.search(OPEN, ftext[:40]):
        out.append(("提醒", "开场没有称呼", "第一句「尊敬的各位领导、各位来宾，亲爱的朋友们」"))
    if shows and not re.search(r"宣布|开始|拉开|开幕|正式", ftext):
        out.append(("提醒", "开场没有宣布开始", "开场最后一句「……现在开始！」"))
    last = clean("".join(t for _, t in d.segs[-1].lines))
    if len(d.segs) > 2 and not re.search(r"结束|圆满|再见|散场|闭幕|到此|下次", last):
        out.append(("提醒", "最后没有结束语", "加一段「结束」：感谢、祝福、宣布结束、提醒带好随身物品"))
    allt = clean("\n".join(t for g in d.segs for _, t in g.lines))
    over = [f"「{w}」{allt.count(w)} 次" for w in TRANS if allt.count(w) >= max(5, len(d.segs) // 2 + 2)]
    if over:
        out.append(("提醒", f"过渡的话重复多：{'、'.join(over[:3])}", "换着说：「掌声送给」「欢迎」「请看」「一起来欣赏」"))
    sps = d.hosts
    if len(sps) >= 2:
        cnt = {s: spoken("".join(t for g in d.segs for x, t in g.lines if x == s)) for s in sps}
        tot = sum(cnt.values()) or 1
        top = max(cnt, key=cnt.get)
        if len(sps) == 2 and cnt[top] / tot > 0.7:
            out.append(("提醒", f"{top} 说了 {cnt[top] * 100 // tot}% 的词", "两个人分得匀一点，一人一句地接"))
    taboo = [w for w in TABOO.get(scene_of(d), ()) if w in allt]
    if taboo:
        out.append(("提醒", f"{scene_of(d)}场合一般避开「{'」「'.join(taboo)}」", "看一下上下文，能换就换"))
    if any(g.kind in ("抽奖", "颁奖") for g in d.segs):
        out.append(("提醒", "有抽奖 / 颁奖环节", "奖项名称、获奖名单、颁奖嘉宾的名字和职务提前和主办方核对，念名字前确认读音"))
    return out
