"""致辞、发言稿：读稿子，按场合核对时长、结构、忌讳词、没填的地方、长句和口头禅。"""
from __future__ import annotations

import re

import hk_route as hk

OPEN = r"尊敬的|亲爱的|各位|女士们|先生们|朋友们|同学们|老师们|家人们|大家好|同志们|来宾"
END = r"谢谢|祝|愿|干杯|举杯|安息|千古|怀念"

# 场合：别名、建议时长（分钟）、每分钟字数、结构（名称, 认的写法）、忌讳词、说明
SCENES = {
    "婚礼": (("婚礼", "婚宴", "证婚", "主婚", "新郎", "新娘", "结婚", "订婚", "回门"), 3, 190,
           [("称呼", OPEN), ("身份或开场", r"我是|作为|受.{0,8}(?:委托|邀请)|荣幸|代表"),
            ("新人的故事和祝愿", r"祝|愿|幸福|白头|相伴|携手"), ("感谢来宾", r"感谢|谢谢")],
           ("死", "离婚", "分手", "散伙", "分离", "前任", "再婚", "破裂", "完蛋", "晦气"),
           "证婚人、主婚人 3 分钟左右，父母、新郎 2–3 分钟；讲一两件新人的小事，比堆成语动人"),
    "年会": (("年会", "年终", "尾牙", "新年致辞", "新春致辞", "总结大会", "联欢"), 4, 200,
           [("称呼", OPEN), ("回顾这一年", r"这一年|过去|回顾|\d{4}\s*年|取得|完成"), ("感谢", r"感谢|谢谢|辛苦"),
            ("展望", r"新的一年|明年|未来|目标|接下来"), ("祝福", r"祝|愿|新年快乐|万事如意")],
           (), "领导致辞 3–5 分钟；回顾用两三个数字加具体的人和事，感谢点到部门，别念成工作报告"),
    "开业": (("开业", "开张", "揭牌", "奠基", "庆典", "周年庆", "启动仪式", "签约"), 3, 200,
           [("称呼", OPEN), ("欢迎和感谢", r"欢迎|感谢|谢谢"), ("介绍", r"成立|开业|项目|门店|公司|我们"),
            ("祝福", r"祝|愿|兴隆|红火|顺利|圆满")],
           ("倒闭", "关门", "亏损", "赔钱", "破产", "失败", "冷清", "散伙"), "3 分钟以内；介绍讲清楚是做什么的、给谁带来什么"),
    "寿宴": (("寿宴", "祝寿", "大寿", "寿辰", "生日宴", "生日"), 3, 180,
           [("称呼", OPEN), ("感谢来宾", r"感谢|谢谢"), ("老人的故事", r"一生|这些年|年轻时|操劳|养育|教导|当年"),
            ("祝福", r"福如东海|寿比南山|健康|长寿|祝")],
           ("死", "去世", "走了", "老了", "送终", "最后一次", "病重", "后事"), "子女代表 3 分钟左右；讲一件老人的往事，再敬酒"),
    "升学宴": (("升学宴", "谢师宴", "答谢宴", "满月", "百日宴", "乔迁", "感恩宴"), 3, 200,
            [("称呼", OPEN), ("感谢", r"感谢|谢谢"), ("回顾或心里话", r"这些年|三年|一路|老师|父母|陪伴|当初"),
             ("敬酒或结尾", r"举杯|干杯|敬|祝")],
            (), "家长 2–3 分钟，学生 1–2 分钟；感谢点到具体的人"),
    "开学典礼": (("开学", "毕业", "典礼", "入学", "国旗下", "开营", "结业"), 5, 200,
              [("称呼", OPEN), ("欢迎或祝贺", r"欢迎|祝贺|恭喜|迎来"), ("寄语", r"希望|愿|期待|送给"), ("结尾", r"谢谢|祝")],
              (), "校长 5–8 分钟，教师、学生代表 3–5 分钟；寄语给两三条具体的，不要喊口号"),
    "家长会": (("家长会", "家长代表", "家长发言", "家委会"), 5, 200,
            [("称呼", OPEN), ("身份", r"我是|作为|家长"), ("做法或经验", r"孩子|陪伴|习惯|学习|做法"), ("感谢老师", r"感谢|谢谢")],
            (), "家长代表 3–5 分钟；讲自家的两三个具体做法，不评价别人家孩子"),
    "欢迎词": (("欢迎词", "来访", "开幕", "论坛", "研讨会", "会议", "接待"), 3, 200,
            [("称呼", OPEN), ("欢迎", r"欢迎"), ("介绍", r"会议|本次|此次|活动|交流|主题"), ("预祝", r"预祝|祝|圆满")],
            (), "2–3 分钟；来宾单位和姓名核对清楚，领导排序按对方给的名单"),
    "欢送": (("退休", "欢送", "离职", "送别", "荣休", "调任"), 3, 190,
           [("称呼", OPEN), ("回顾", r"\d+\s*年|这些年|入职|工作|共事"), ("感谢", r"感谢|谢谢"), ("祝福", r"祝|愿|健康|顺利")],
           ("一路走好", "走了", "老了", "没用了", "退下来就", "安息"), "3 分钟左右；「一路走好」是悼念用语，送别说「一路顺风」「前程似锦」"),
    "获奖感言": (("获奖", "感言", "颁奖", "表彰", "领奖", "受表彰"), 1.5, 200,
              [("感谢", r"感谢|谢谢"), ("心得", r"我|这份|荣誉|奖"), ("结尾", r"继续|努力|谢谢")],
              (), "1–2 分钟；感谢点到两三个具体的人，别念长名单"),
    "竞聘": (("竞聘", "竞选", "就职", "任职", "竞岗", "班干部"), 5, 200,
           [("称呼", OPEN), ("自我介绍", r"我叫|我是|大家好"), ("优势", r"经验|曾|负责|\d+\s*年"),
            ("打算", r"如果|假如|将|打算|做好|计划"), ("结尾", r"谢谢|请|支持")],
           (), "按规定时间，一般 3–5 分钟；优势用经历和数字说，打算写两三条能做到的"),
    "祝酒词": (("祝酒", "敬酒", "酒桌", "宴会"), 1, 220,
            [("称呼", OPEN), ("举杯", r"举杯|干杯|敬|满上")], (), "1 分钟以内，几句话就举杯"),
    "悼词": (("悼词", "追悼", "告别仪式", "缅怀", "遗体告别"), 5, 160,
           [("称呼", OPEN), ("生平", r"\d{4}\s*年|出生|一生|生前|参加工作"), ("品格", r"为人|一生|勤劳|善良|正直|朴实"),
            ("结尾", r"安息|永垂|怀念|千古|一路走好")],
           ("恭喜", "祝贺", "热烈", "庆祝", "喜庆", "欢迎"), "5 分钟左右，语速放慢；生平的年份、单位、职务和家属核对清楚"),
}
GENERIC = (("",), 3, 200, [("称呼", OPEN), ("结尾", END)], (), "")
PLACE = re.compile(r"×{2,}|[xX]{2,}|_{3,}|（(?:姓名|名字|单位|公司|职务|日期|时间|数字|某某)）|\(姓名\)|【(?:待填|填写|此处)[^】]*】|某某|……")
SLANG = ("yyds", "绝绝子", "栓Q", "家人们谁懂", "破防", "emo", "躺平", "摆烂", "666")
OVER = (("非常", 4), ("十分", 4), ("特别", 4), ("在这里", 3), ("借此机会", 2), ("我想说", 3), ("真的", 4), ("衷心", 3))


def scene_of(name):
    name = name or ""
    for k, v in SCENES.items():
        if k in name or any(a and a in name for a in v[0]):
            return k, v
    return "其他", GENERIC


class Doc:
    def __init__(self):
        self.title = ""
        self.meta = {}
        self.segs = []  # (名称, [行])

    @property
    def lines(self):
        return [ln for _, ls in self.segs for ln in ls]


META = ("场合", "场景", "类型", "身份", "致辞人", "发言人", "时长", "限时", "语速", "对象")


def parse(text):
    d = Doc()
    has_h = re.search(r"^\s*##\s", text, re.M)
    cur = None
    started = False
    for raw in text.splitlines():
        t = raw.strip()
        if not t:
            continue
        m = re.match(r"^#\s+(.*)$", t)
        if m and not d.title and not started:
            d.title = m[1].strip()
            continue
        if not started:
            kv = re.findall(r"([^：:\s　]{2,3})\s*[：:]\s*([^　]+)", t)
            if kv and all(k in META for k, _ in kv) and re.match(r"^[^：:\s　]{2,3}\s*[：:]", t):
                for k, v in kv:
                    d.meta[k] = v.strip()
                continue
            if re.fullmatch(r"约 \d+ 字，约 \d+:\d{2}", t):
                continue
            if not d.title and not d.meta and len(t) <= 24 and not re.search(r"[。！？；，,：:]", t):
                d.title = t
                continue
            mm = re.match(r"^(?:标题|题目)\s*[：:]\s*(.+)$", t)
            if mm:
                d.title = mm[1].strip()
                continue
        m = re.match(r"^#{2,6}\s+(.*)$", t)
        if m:
            cur = (m[1].strip(), [])
            d.segs.append(cur)
            started = True
            continue
        started = True
        if has_h:
            if cur is None:
                cur = ("开头", [])
                d.segs.append(cur)
            cur[1].append(t)
        else:
            d.segs.append((f"第 {len(d.segs) + 1} 段", [t]))
    if not d.segs:
        raise hk.UserError("没读到正文：一段一行写稿子，开头可以写「场合：婚礼（证婚人）」「时长：3 分钟」")
    return d


def clean(text):
    t = re.sub(r"【[^】]*】", "", text)
    t = t.replace("**", "")
    return re.sub(r"^#+\s*.*$", "", t, flags=re.M)


def spoken(text):
    t = clean(text)
    return len(re.findall(r"[一-鿿]", t)) + len(re.findall(r"[A-Za-z]+|\d+(?:\.\d+)?", t))


def scene(d, override=None):
    return scene_of(override or d.meta.get("场合") or d.meta.get("场景") or d.meta.get("类型") or d.title)


def seconds_limit(d, override=None, sc=None):
    if override:
        return override * 60, "命令行"
    for k in ("时长", "限时"):
        v = d.meta.get(k, "")
        m = re.search(r"(\d+(?:\.\d+)?)\s*(分钟|分|min|秒|s)", v)
        if m:
            x = float(m[1])
            return (x if m[2] in ("秒", "s") else x * 60), k
    k, v = scene(d, sc)
    return v[1] * 60, f"{k}默认"


def cpm_of(d, override=None, sc=None):
    if override:
        return override
    m = re.search(r"\d+", d.meta.get("语速", ""))
    if m:
        return int(m[0])
    return scene(d, sc)[1][2]


def mmss(sec):
    sec = int(round(sec))
    return f"{sec // 60}:{sec % 60:02d}"


def sentences(text):
    out, buf = [], ""
    for x in re.split(r"(【[^】]*】)", text):
        if x.startswith("【"):
            buf += x
            continue
        parts = re.findall(r"[^。！？；!?;\n]+[。！？；!?;”’」]*", x)
        for i, p in enumerate(parts):
            if i == len(parts) - 1 and not re.search(r"[。！？；!?;”’」]$", p):
                buf += p
            else:
                out.append(buf + p)
                buf = ""
    if buf.strip():
        out.append(buf)
    return [s for s in out if s.strip()]


def check(d, minutes=None, sc=None, cpm=None):
    out = []
    key, (_, _, _, parts, taboo, _) = scene(d, sc)
    cpm = cpm_of(d, cpm, sc)
    limit, src = seconds_limit(d, minutes, sc)
    body = "\n".join(d.lines)
    plain = clean(body)
    n = spoken(body)
    sec = n / cpm * 60
    if sec > limit * 1.1:
        out.append(("✘", f"全文约 {n} 字，按每分钟 {cpm} 字要讲 {mmss(sec)}，限时 {mmss(limit)}（{src}）",
                    f"删到 {int(limit / 60 * cpm)} 字以内"))
    elif sec < limit * 0.6:
        out.append(("提醒", f"全文约 {n} 字，只够讲 {mmss(sec)}，限时 {mmss(limit)}（{src}）", "偏短，可以加一件具体的事"))
    ph = sorted({m[0] for m in PLACE.finditer(body)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", "名字、单位、日期、数字换成真的"))
    first = clean(d.segs[0][1][0]) if d.segs and d.segs[0][1] else ""
    for name, pat in parts:
        if name == "称呼":
            if not re.search(pat, first):
                out.append(("提醒", "开头没有称呼", "第一句写「尊敬的各位来宾、亲爱的朋友们：」这样的称呼"))
            elif "亲爱的" in first and "尊敬的" in first and first.index("亲爱的") < first.index("尊敬的"):
                out.append(("提醒", "称呼顺序", "一般先「尊敬的……」（领导、长辈、来宾），再「亲爱的……」"))
            continue
        if not re.search(pat, plain):
            out.append(("提醒", f"{key}致辞一般有「{name}」，稿子里没看到", ""))
    last = clean(d.lines[-1]) if d.lines else ""
    if not re.search(END, last) and not any(p[0] == "结尾" for p in parts):
        out.append(("提醒", "结尾没有致谢或祝福", "最后一句收在「谢谢大家」或祝福上"))
    hit = [w for w in taboo if w in plain]
    if hit:
        out.append(("提醒", f"{key}场合一般避开「{'」「'.join(hit[:5])}」", "看一下上下文，能换就换个说法"))
    sl = [w for w in SLANG if w.lower() in plain.lower()]
    if sl and key not in ("祝酒词",):
        out.append(("提醒", f"有网络用语「{'」「'.join(sl[:3])}」", "正式场合换成口语但规范的说法"))
    if plain.count("最后") >= 2:
        out.append(("提醒", f"说了 {plain.count('最后')} 次「最后」", "听众听到「最后」就以为要结束了，只留一次"))
    over = [f"「{w}」{plain.count(w)} 次" for w, k in OVER if plain.count(w) >= max(k, n // 250 + k - 1)]
    if over:
        over_s = "、".join(over[:4])
        out.append(("提醒", f"口头禅偏多：{over_s}", "删掉一半，话反而更有分量"))
    long = [s for s in sentences(plain) if spoken(s) > 60 and not re.search(r"[，,、：:]", s)]
    long += [s for s in sentences(plain) if spoken(s) > 90 and s not in long]
    if long:
        out.append(("提醒", f"有 {len(long)} 句太长，一口气念不完：「{long[0].strip()[:20]}…」", "拆成两三句，一句 20–30 字最好念"))
    if re.search(r"https?://|www\.|[\U0001F300-\U0001FAFF]", body):
        out.append(("提醒", "有网址或表情符号", "念不出来，删掉"))
    if re.search(r"\d+(?:\.\d+)?\s*%", plain) and key == "婚礼":
        out.append(("提醒", "婚礼致辞里有百分比", "数字少一点，多讲故事"))
    return out


def timing(d, cpm):
    rows, acc = [], 0.0
    for name, ls in d.segs:
        n = spoken("\n".join(ls))
        s = n / cpm * 60
        acc += s
        rows.append((name, ls, n, s, acc))
    return rows
