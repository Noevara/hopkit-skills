"""读后感·观后感·心得体会：分段（复述 / 感想 / 联系实际）、核对字数、标题、书名号、复述占多少、套话、引文、几篇雷同。"""
from __future__ import annotations

import re

import hk_route as hk

KINDS = {"读后感": "读后感", "观后感": "观后感", "心得": "心得体会", "心得体会": "心得体会", "学习心得": "心得体会", "读书笔记": "读后感",
         "读书报告": "读后感", "观影": "观后感"}
CLICHE = ("感触很深", "感触颇深", "受益匪浅", "受益良多", "让我明白了很多道理", "明白了很多道理", "合上书本", "合上书", "掩卷沉思", "掩卷长思",
          "久久不能平静", "心潮澎湃", "思绪万千", "深深地打动了我", "深深打动了我", "深深地震撼", "深受启发", "感慨万千", "热泪盈眶",
          "这本书让我", "读完这本书", "看完这部电影", "看完这部影片", "让我深受感动", "给我留下了深刻的印象", "留下了深刻的印象",
          "值得我们学习", "我们应该向他学习", "在今后的工作中", "在今后的学习和工作中", "不忘初心", "砥砺前行", "奋楫笃行", "踔厉奋发")
TELL = re.compile(r"讲述了|讲的是|讲了|描写了|描述了|记叙了|叙述了|主人公|主角|故事|情节|后来|于是|接着|最后他|最后她|小说|影片中|电影中|片中|书中|剧中|这一章|第[一二三四五六七八九十\d]+章")
FEEL = re.compile(r"我想|我认为|我觉得|我明白|我意识到|我体会|我感到|让我|使我|我想到|我不禁|我开始|我反思|我深知|我们应该|我们要|启发|启示|感悟|体会到|意识到|明白了|才明白|不理解|反思|想起|联想到|由此|这让")
REAL = re.compile(r"工作|岗位|生活中|身边|现实|当下|如今|现在|今天|我们这一代|青年|学习中|班级|学校|单位|公司|家里|父母|孩子|疫情|社会|我曾|我也曾|有一次|去年|前年|那年|小时候")
PLACE = re.compile(r"×{2,}|[xX]{2,}|_{3,}|某某|XXX|（(?:书名|作者|姓名|单位|电影名)）|【[^】]{1,10}】")
TITLE_PAT = re.compile(r"《[^》]+》")
MINE = re.compile(r"我曾|我也曾|有一次|那年|小时候|我所在|我们单位|我们公司|我们班|我的工作|上学期|上学年|去年|前年|想起自己|我自己|记得|有段时间|有一段时间|当时|那时候|那段时间|实习|工作以后|刚入职|刚上大学")
PLAN = re.compile(r"今后|接下来|下一步|我打算|我会|我要|一是|二是|努力做到")


class Essay:
    def __init__(self, text, name=""):
        self.name = name
        lines = [re.sub(r"^#+\s*", "", x.strip()) for x in text.splitlines()]
        lines = [x for x in lines if x]
        if not lines:
            raise hk.UserError("文件是空的")
        self.title = lines[0] if len(lines[0]) <= 30 and not re.search(r"[。！？]$", lines[0]) else ""
        rest = lines[1:] if self.title else lines
        self.sub = ""
        if self.title and rest and re.match(r"^[—\-－]{1,2}", rest[0]) and len(rest[0]) <= 40:
            self.sub, rest = rest[0], rest[1:]
        self.byline = ""
        if rest and len(rest[0]) <= 30 and re.search(r"[：:]|班|部|学院|支部|单位|^\S{2,4}$", rest[0]) and not re.search(r"[。！？]", rest[0]):
            self.byline, rest = rest[0], rest[1:]
        self.paras = rest
        self.kind = kind_of(self.title + self.sub + "".join(self.paras[:2]))

    @property
    def head(self):
        return self.title + self.sub

    @property
    def body(self):
        return "\n".join(self.paras)


def kind_of(s):
    if re.search(r"观后感|观看|观影|电影|影片|纪录片|电视剧|话剧", s):
        return "观后感"
    if re.search(r"心得|体会|学习.{0,6}(会议|讲话|精神|培训)|培训", s):
        return "心得体会"
    return "读后感"


def han(s):
    return len(re.findall(r"[一-鿿]", s))


def chars(s):
    return len(re.sub(r"\s", "", s))


def role(p):
    """一段是复述、感想、联系实际"""
    t = len(TELL.findall(p))
    f = len(FEEL.findall(p))
    r = len(REAL.findall(p))
    first = len(re.findall(r"我|自己", p))
    third = len(re.findall(r"[他她它]们?", p))
    if f + first >= 3 and (r >= 2 or MINE.search(p)):
        return "联系实际"
    if PLAN.search(p) and first >= 1:
        return "感想"
    if t >= 2 and first == 0 and f == 0:
        return "复述"
    if t >= 1 and third > first and f <= 1:
        return "复述"
    if third >= 4 and first == 0:
        return "复述"
    if f >= 1 or first >= 2:
        return "感想"
    return "复述" if third > first else "感想"


def quotes(text):
    return [m for m in re.findall(r"“([^”]{8,80})”", text) if not re.search(r"[我你]", m[:1])]


def check(e, need=None, upto=None, book=None, author=None):
    out = []
    k = e.kind
    n = chars(e.body)
    if not e.title:
        out.append(("提醒", "没有标题", "读后感一般写「读《书名》有感」，观后感写「《片名》观后感」，也可以自己起个题目加副标题"))
    elif k in ("读后感", "观后感") and not TITLE_PAT.search(e.head) and not re.search(r"有感|观后感|读后感", e.head):
        out.append(("提醒", f"标题「{e.title}」看不出是哪本书、哪部片", "加个副标题：「——读《××》有感」"))
    names = set(TITLE_PAT.findall(e.head + e.body))
    if book:
        b = book if book.startswith("《") else f"《{book}》"
        if b not in names:
            bare = b.strip("《》")
            if bare in e.head + e.body:
                out.append(("✘", f"书名 {bare} 没加书名号", f"写成「{b}」"))
            else:
                out.append(("✘", f"通篇没提到{b}", "开头交代读的是哪本书、看的是哪部片"))
        else:
            other = [x for x in names if x != b and similar_name(x, b)]
            if other:
                out.append(("✘", f"书名写法不一致：{b}、{'、'.join(other)}", "核对一下，前后写成一样的"))
        if author and author not in e.body + e.head:
            out.append(("提醒", f"没提作者 {author}", "开头可以带一句作者和这本书讲什么"))
    elif not names and k in ("读后感", "观后感"):
        bare = re.search(r"(读了|看了|观看了|阅读了)([一-鿿]{2,10})(这本书|这部|一书|一片)", e.body)
        out.append(("✘" if bare else "提醒", "书名、片名没加书名号" if bare else "通篇没有《》书名", "书名、片名、文章名都用《》"))
    if need and n < need:
        out.append(("✘", f"正文 {n} 字，要求 {need} 字", f"还差 {need - n} 字；补联系实际的部分，别靠多复述凑字数"))
    if upto and n > upto:
        out.append(("提醒", f"正文 {n} 字，超过要求的 {upto} 字", "先删复述的情节"))
    ph = sorted({m[0] for m in PLACE.finditer(e.head + e.body + e.byline)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    roles = [(role(p), p) for p in e.paras]
    tell = sum(chars(p) for r, p in roles if r == "复述")
    real = sum(chars(p) for r, p in roles if r == "联系实际")
    if n >= 200:
        rt = tell / max(n, 1)
        if rt > 0.5:
            out.append(("✘" if rt > 0.65 else "提醒", f"复述情节、内容的段落占了 {rt:.0%}",
                        "读后感重在「感」：情节用一两段带过（三分之一以内），多写你的想法和联系实际"))
        if k != "心得体会" and real == 0 and not MINE.search(e.body):
            out.append(("提醒", "没有联系自己的经历和实际", "写一件你自己经历过、看到过的事，和书里的哪一点对得上"))
        if k == "心得体会" and not re.search(r"今后|下一步|接下来|将|要|打算|努力", "".join(e.paras[-2:])):
            out.append(("提醒", "心得体会最后没写今后怎么做", "结尾落到下一步具体做什么"))
    if e.paras:
        first = e.paras[0]
        if k in ("读后感", "观后感") and not TITLE_PAT.search(first) and not TITLE_PAT.search(e.head):
            out.append(("提醒", "开头没交代读的是什么", "第一段点出书名、片名，一两句说它讲什么"))
        if len(e.paras) < 3 and n > 500:
            out.append(("提醒", f"{n} 字只分了 {len(e.paras)} 段", "按「引出—感想—联系实际—结尾」分段"))
        long = [i + 1 for i, p in enumerate(e.paras) if chars(p) > 450]
        if long:
            out.append(("提醒", f"第 {'、'.join(map(str, long))} 段太长", "一段一个意思，三四百字以内"))
    hit = [c for c in CLICHE if c in e.body]
    hit = [c for c in hit if not any(c != o and c in o for o in hit)]
    if len(hit) >= 3:
        out.append(("提醒", f"套话多：{'、'.join(hit[:6])}", "换成你具体想到了什么、哪句话让你停下来"))
    elif hit:
        out.append(("提醒", f"有套话：{'、'.join(hit)}", "能换成具体的就换"))
    qs = quotes(e.body)
    if qs:
        out.append(("提醒", f"引了 {len(qs)} 句原文", "对照原书核对一字不差，记下页码；拿不准的改成转述"))
    sents = [s for s in re.split(r"[。！？；]", e.body) if han(s) >= 12]
    dup = sorted({s for s in sents if sents.count(s) > 1})
    if dup:
        out.append(("提醒", f"有句子重复：「{dup[0][:20]}…」", "删掉一处"))
    return out, roles


def similar_name(a, b):
    a, b = a.strip("《》"), b.strip("《》")
    return a != b and (a in b or b in a or len(set(a) & set(b)) >= max(2, min(len(a), len(b)) - 1))


def similar(a, b, n=10):
    def grams(t):
        t = "".join(re.findall(r"[一-鿿]", t))
        return {t[i:i + n] for i in range(max(len(t) - n + 1, 0))}
    ga, gb = grams(a), grams(b)
    if not ga or not gb:
        return 0.0
    return len(ga & gb) / min(len(ga), len(gb))


def outline(kind, book, words, author=""):
    """返回 [(部分, 字数, 写什么)]"""
    b = book if not book or book.startswith("《") or kind == "心得体会" else f"《{book}》"
    w = words
    if kind == "心得体会":
        parts = [("开头：交代学的什么", .12, f"什么时候、在哪儿学了{b or '什么'}，一句话说你最大的收获是什么"),
                 ("体会一", .25, "第一点认识：原文 / 讲话里哪句话，你怎么理解的"),
                 ("体会二", .25, "第二点认识：和你的岗位、工作里遇到的哪件事对得上"),
                 ("对照找差距", .18, "对照这些要求，自己哪里还做得不够，举一个具体的例子"),
                 ("今后怎么做", .20, "两三条具体的打算，能落到行动上")]
    else:
        what = "这本书" if kind == "读后感" else "这部片"
        parts = [("开头：引出", .12, f"{b or what}{('，' + author) if author else ''}；是怎么读到 / 看到的，一两句说它讲什么"),
                 ("简述（别多写）", .18, "只写和你的感想有关的情节、内容，三五句带过"),
                 ("感想", .30, f"最打动你的一个人、一句话、一个情节，为什么；你的看法是什么"),
                 ("联系实际", .28, "你自己经历过、身边看到过的一件事，和书里哪一点对得上；读之前和读之后的想法有什么不一样"),
                 ("结尾", .12, "回到开头的那一点，说说你以后会怎么做，别喊口号")]
    return [(name, round(w * r / 10) * 10, tip) for name, r, tip in parts]
