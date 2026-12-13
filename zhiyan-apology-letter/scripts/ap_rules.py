"""检讨书、道歉信、保证书：读信，核对写没写清错在哪、原因、怎么改、推卸的话、套话、凑字数、几篇雷同。"""
from __future__ import annotations

import re

import hk_route as hk

PLACE = re.compile(r"×{2,}|[xX]{2,}|_{3,}|某某|（(?:姓名|名字|班级|部门|公司|日期|时间|事情|原因)）|【[^】]{1,10}】")
DATE_RE = re.compile(r"(\d{4})\s*[年.\-/]\s*(\d{1,2})\s*[月.\-/]\s*(\d{1,2})\s*日?")
SIGN_HEAD = re.compile(r"^(检讨人|道歉人|保证人|申请人|签名|署名|姓名|本人|学生|员工|家长)[：:]")
# 写清楚了哪件事：时间、地点、数字、具体动作
WHEN = re.compile(r"\d|[一二三四五六七八九十]+[月日号点节天次]|昨天|前天|今天|上周|本周|上个月|那天|当天|当时|早上|上午|中午|下午|晚上|课上|课间|自习|考试|会上|期间")
WHAT = re.compile(r"迟到|旷课|逃课|早退|缺勤|没交|未交|抄|作弊|打架|顶撞|吵架|骂|玩手机|带手机|上课说话|睡觉|喝酒|抽烟|夜不归宿|晚归|违反|违规|"
                  r"失误|出错|弄错|写错|发错|算错|漏|忘了|忘记|没有及时|未及时|延误|耽误|丢失|弄丢|损坏|弄坏|超速|闯红灯|酒驾|"
                  r"投诉|延迟|发货|退款|错发|缺货|态度|冲你|冲您|发脾气|失约|爽约|没回|说谎|撒谎|骗")
CAUSE = re.compile(r"原因|因为|由于|根源|归根到底|说到底|究其|反思|反省|我意识到|认识到|根本上|问题出在|是我(太|没|不)|心存侥幸|侥幸|图省事|嫌麻烦|没当回事|不够重视|放松了")
FIX = re.compile(r"今后|以后|从今天起|从现在起|接下来|下一步|保证|一定|决不|绝不|再也不|做到|改正|整改|措施|弥补|补救|补上|补交|重新|赔偿|补偿|退款|退还|承担|计划|每天|每周|每次|定好闹钟|提前")
CONCRETE_FIX = re.compile(r"\d|每天|每周|每次|每节|闹钟|提前|核对|检查|清单|补交|补上|赔偿|补偿|退款|退还|重新|写下来|记在|交给|请.{0,6}监督|当面")
SORRY = re.compile(r"对不起|抱歉|道歉|歉意|致歉|请原谅|请您原谅|请你原谅|向您.{0,6}认错|我错了")
SHIFT = (("但是", r"但(是)?[^。！？]{0,20}(也|其实|并不|不是|都|才)"), ("其实", r"其实(我|也|并|不是|没)"),
         ("都怪", r"都怪|怪[他她]|怪别人|要不是[他她你]"), ("别人也", r"(别人|其他人|大家|同学们|他们)(也|都)(这样|这么|有|在|会)"),
         ("情有可原", r"情有可原|也不能全怪|不全是我的|不完全是我|事出有因|我也是没办法|实属无奈|不得已|身不由己"),
         ("如果…道歉", r"如果[^。！？]{0,20}(让|使|给)[^。！？]{0,20}(道歉|对不起|抱歉)"),
         ("你也", r"你也(有|不|没)|您也(有|不|没)"))
CLICHE = ("怀着愧疚和懊悔的心情", "愧疚和懊悔", "深刻的认识", "深刻认识到", "痛定思痛", "悔恨不已", "追悔莫及", "无地自容", "下不为例",
          "辜负了老师的期望", "辜负了领导的信任", "辜负了大家的期望", "影响极坏", "造成了极坏的影响", "给班级抹黑", "给集体抹黑",
          "一失足成千古恨", "亡羊补牢", "知错就改", "浪子回头", "引以为戒", "以此为戒", "深感愧疚", "深表歉意", "万分抱歉",
          "我保证今后不再犯", "敲响了警钟", "思想上不够重视", "纪律观念淡薄", "给您带来不便", "给您带来的不便", "不便之处敬请谅解",
          "高标准严要求", "严格要求自己")
FILLER = re.compile(r"(我错了[，。！]?){2,}|(对不起[，。！]?){3,}|(深刻[^。]{0,6}){3,}")
KINDS = {"检讨书": "检讨书", "检讨": "检讨书", "检查": "检讨书", "道歉信": "道歉信", "道歉": "道歉信", "致歉信": "道歉信",
         "保证书": "保证书", "保证": "保证书", "情况说明": "情况说明"}


def chars(s):
    return len(re.sub(r"\s", "", s))


def han(s):
    return len(re.findall(r"[一-鿿]", s))


def role(x):
    if re.fullmatch(r"此致[，,。]?", x):
        return "zhi"
    if re.fullmatch(r"敬礼[！!。]?", x):
        return "li"
    if re.fullmatch(r"此致[，,]?\s*敬礼[！!。]?", x):
        return "zhili"
    if SIGN_HEAD.match(x) or (DATE_RE.search(x) and len(x) <= 24 and not re.search(r"[，。]", x)):
        return "sign"
    return "body"


class Letter:
    def __init__(self, text, name=""):
        self.name = name
        lines = [re.sub(r"^#+\s*", "", x.strip()) for x in text.splitlines()]
        lines = [x for x in lines if x]
        if not lines:
            raise hk.UserError("文件是空的")
        self.title = ""
        if len(lines[0]) <= 20 and not re.search(r"[。，：:！？]", lines[0]):
            self.title, lines = lines[0], lines[1:]
        self.call = ""
        if lines and len(lines[0]) <= 40 and re.search(r"[：:]$", lines[0]) and not re.search(r"[。！？]", lines[0]):
            self.call, lines = lines[0], lines[1:]
        roles = [role(x) for x in lines]
        k = len(lines)
        while k > 0 and (roles[k - 1] != "body" or
                         (len(lines[k - 1]) <= 24 and not re.search(r"[。！？，；]", lines[k - 1]) and len(lines) - k < 4)):
            k -= 1
        self.lines = lines
        self.paras = [x for x, r in zip(lines[:k], roles[:k]) if r == "body"]
        self.tail = lines[k:]
        self.zhi = any(r in ("zhi", "zhili") for r in roles)
        self.li = any(r in ("li", "zhili") for r in roles)
        self.sign = [x for x in self.tail if role(x) not in ("zhi", "li", "zhili") and not DATE_RE.search(x)]
        self.date = next((x for x in reversed(self.tail) if DATE_RE.search(x)), "")
        self.kind = kind_of(self.title, self.body)

    @property
    def body(self):
        return "\n".join(self.paras)


def kind_of(title, body):
    for k, v in KINDS.items():
        if k in title:
            return v
    if re.search(r"检讨|检查", body[:200]):
        return "检讨书"
    if SORRY.search(body[:300]):
        return "道歉信"
    if "保证" in body[:200]:
        return "保证书"
    return "检讨书"


def sentences(t):
    return [s.strip() for s in re.split(r"[。！？；\n]", t) if s.strip()]


def check(e, need=None, upto=None):
    out = []
    t = e.body
    n = chars(t)
    k = e.kind
    if not e.title:
        out.append(("提醒", "没有标题", f"第一行写「{k}」"))
    if not e.call and k != "情况说明":
        who = "尊敬的××老师：" if k == "检讨书" else "尊敬的××：" if k == "道歉信" else "××："
        out.append(("提醒", "没有称呼", f"开头顶格写写给谁，比如「{who}」"))
    if not (WHAT.search(t) and WHEN.search(t)):
        out.append(("✘", "没写清楚是哪件事", "第一段就写明：哪天、在哪儿、我做了什么（或没做什么）、造成了什么后果；别只写「我犯了错误」"))
    if k in ("检讨书", "道歉信") and not CAUSE.search(t):
        out.append(("✘" if k == "检讨书" else "提醒", "没写为什么会犯这个错",
                    "写一两句真实的原因，落到自己身上（心存侥幸、没当回事、没提前核对），别写成「思想认识不够」这种空话"))
    if not FIX.search(t):
        out.append(("✘", "没写怎么改", "写两三条能做到的：哪天前补上什么、以后每次做什么、请谁监督"))
    elif not CONCRETE_FIX.search(t):
        out.append(("提醒", "改正措施太空", "「今后一定严格要求自己」换成具体的事：定闹钟、提前十分钟到、发之前对照清单核对一遍"))
    if k == "道歉信" and not SORRY.search(t):
        out.append(("✘", "通篇没有道歉的话", "明明白白说一句「对不起」「向您道歉」"))
    shift = [name for name, pat in SHIFT if re.search(pat, t)]
    if shift:
        sents = [s for s in sentences(t) if any(re.search(p, s) for nm, p in SHIFT if nm in shift)]
        out.append(("提醒", f"有像在推卸、找理由的话（{'、'.join(shift)}）：「{sents[0][:30]}」" if sents else f"有像在推卸的话：{'、'.join(shift)}",
                    "检讨、道歉别解释客观原因、别带上别人；真有误会可以另找时间当面说清楚"))
    hit = [c for c in CLICHE if c in t]
    hit = [c for c in hit if not any(c != o and c in o for o in hit)]
    if len(hit) >= 3:
        out.append(("提醒", f"套话多：{'、'.join(hit[:6])}", "一看就是网上抄的模板，留一两句，换成你自己的话和具体的事"))
    elif hit:
        out.append(("提醒", f"有套话：{'、'.join(hit)}", "能换成具体的就换"))
    if FILLER.search(t):
        out.append(("提醒", "有重复认错、凑字数的句子", "同一句话说一遍就够，字数不够就补原因和措施"))
    sents = [s for s in sentences(t) if han(s) >= 10]
    dup = sorted({s for s in sents if sents.count(s) > 1})
    if dup:
        out.append(("提醒", f"有句子重复：「{dup[0][:20]}…」", "删掉一处"))
    if need and n < need:
        out.append(("✘", f"正文 {n} 字，要求 {need} 字", f"还差 {need - n} 字；补事情经过、原因、具体措施，别重复认错"))
    if upto and n > upto:
        out.append(("提醒", f"正文 {n} 字，超过 {upto} 字", "删套话和重复的认错"))
    if k == "道歉信" and n > 1000:
        out.append(("提醒", f"道歉信 {n} 字，太长", "对方没耐心看长信，三五百字说清楚错在哪、怎么弥补"))
    ph = sorted({m[0] for m in PLACE.finditer("\n".join([e.title, e.call] + e.lines))})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    if not e.sign:
        out.append(("提醒", "没有署名", "落款写班级 / 部门和姓名"))
    if not e.date:
        out.append(("提醒", "没有日期", "最后一行写日期"))
    return out


def similar(a, b, n=8):
    def grams(t):
        t = "".join(re.findall(r"[一-鿿]", t))
        return {t[i:i + n] for i in range(max(len(t) - n + 1, 0))}
    ga, gb = grams(a), grams(b)
    if not ga or not gb:
        return 0.0
    return len(ga & gb) / min(len(ga), len(gb))


def outline(kind, words):
    if kind == "道歉信":
        parts = [("开头：认错", .15, "直接说对不起，一句话说清楚为了哪件事"),
                 ("经过", .25, "哪天、我做了什么，给对方造成了什么麻烦和感受（站在对方那边说）"),
                 ("原因", .15, "为什么会这样，落到自己身上，不找客观理由、不带上别人"),
                 ("弥补", .30, "已经做了什么、接下来做什么（补救、赔偿、退款、重新做），哪天前做到"),
                 ("结尾", .15, "再说一次抱歉，请对方监督；不催对方原谅")]
    elif kind == "保证书":
        parts = [("开头", .15, "因为哪件事写这份保证书"),
                 ("保证内容", .55, "一条一条写，每条能做到、能检查：不再做什么、每天 / 每次做什么"),
                 ("做不到怎么办", .15, "自己愿意承担的后果，合理、合法"),
                 ("结尾", .15, "请谁监督，签名、日期")]
    else:
        parts = [("开头：认错", .10, "向谁检讨、为了哪件事"),
                 ("事情经过", .25, "哪天、在哪儿、我做了什么（或没做什么），如实写，不夸大不缩小"),
                 ("错在哪、影响", .20, "违反了哪条规定，给班级 / 部门 / 别人带来了什么后果"),
                 ("原因", .20, "为什么会犯，真实的原因，落到自己身上"),
                 ("怎么改", .25, "两三条具体能做到的：哪天前补上什么、以后每次做什么、请谁监督")]
    return [(name, round(words * r / 10) * 10, tip) for name, r, tip in parts]
