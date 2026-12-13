"""高情商回消息：拒绝借钱、拒绝帮忙、催还钱、道歉、安慰、慰问、挡酒、回领导（收到任务、被批评、被夸、请假）、
回长辈催婚、推掉聚会、被问工资、拒绝推销、感谢，每种出委婉、直接、轻松三个版本；检查要发的消息：命令口气、反问、
阴阳怪气、[微笑]、只回一个字、你总是、翻旧账、道歉带「但是」、安慰踩雷、骂人、满篇问号；出高情商回复手册 Word。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")

# 场景：(标题, 别名, [(版本, 话)]×3, 要点)
SCENES = {
    "拒绝借钱": ("朋友、亲戚开口借钱，不想借或借不了", ("借钱", "不借", "借钱拒绝"), [
        ("委婉", "{to}，你开口找我，肯定是遇到难处了。不过我这阵子手头确实紧，【你的真实情况，如 刚交了房子首付】，实在拿不出来，真不好意思。要是需要我帮忙想想别的办法，你随时说。"),
        ("直接", "{to}，这次我真帮不上，钱都有安排了。不是不把你当朋友，是确实拿不出来，你别多想。"),
        ("留余地", "{to}，大头我真没办法，能拿出来的只有【金额】，先给你应个急。剩下的你再问问别人，别因为这个耽误事。"),
    ], "拒绝要快，别拖几天再回；说在乎这个人＋说清办不到；理由说真的，编的借口以后容易穿帮；不想借就别说「过阵子再看」，对方会一直等。"),
    "拒绝帮忙": ("同事、朋友找你帮忙，你忙不过来或不想做", ("拒绝", "拒绝同事", "不想帮", "推掉", "加活"), [
        ("委婉", "{to}，你找我是信得过我。不过我手上【正在做的事】【时间】前要交，这次真腾不出手，怕接了反而耽误你。"),
        ("直接", "{to}，这个我这次帮不了，【原因】。你可以问问【更合适的人】，这块他比我熟。"),
        ("给一部分", "{to}，整件事我接不下来，【其中一小部分】我可以帮你看一下，【时间】前给你，剩下的还得你来。"),
    ], "先说清帮不了，再给替代（找谁、帮一小部分）；别先答应再拖着不做，那比拒绝更伤人。"),
    "催还钱": ("借出去的钱对方迟迟不还", ("催钱", "要钱", "催债", "还钱", "讨债"), [
        ("轻", "{to}，最近忙不忙？【日期】借你的【金额】，我这边【用钱的地方，如 月底要交房租】，方便的话这周转我一下哈。"),
        ("中", "{to}，跟你说个事：【日期】那笔【金额】，到现在有段时间了，我这边也要用钱。你看【具体日期】前能不能还上？一次不方便，分两次也行。"),
        ("正式", "{to}，【金额】的事拖得有点久了，咱们定个准日子吧：【具体日期】前转给我，可以吗？有困难你直说，咱们商量分几次还，但总得有个计划。"),
    ], "写清金额、哪天借的、希望哪天还；给台阶（分期）但要落到具体日期；留好聊天记录和转账记录，真不还再走法律途径。"),
    "道歉": ("自己做错了事，跟朋友、伴侣、同事道歉", ("认错", "对不起", "赔礼"), [
        ("认真", "{to}，对不起，【具体哪件事】是我不对，【让你等了一个小时／没提前跟你说】，换我也会生气。以后【具体怎么改】。"),
        ("正式", "{to}，【事情】是我的疏忽，给您添麻烦了。我已经【补救的办法】，【时间】前给您结果，以后【怎么避免】。"),
        ("轻松", "{to}，我错了，【事情】确实是我掉链子了。晚上请你吃饭赔罪，地方你挑。"),
    ], "说清哪件事错了＋认对方的感受＋怎么改；不加「但是」，不解释自己本意多好；「轻松」版只用在关系近、事情不大的时候。"),
    "安慰": ("朋友失恋、失业、考试没过、生病、遇到难事", ("安慰人", "失恋", "失业", "落榜", "心情不好", "难过"), [
        ("陪伴", "{to}，这事搁谁身上都难受，你想说就说，不想说我就陪着你。【今晚／周末】我都在。"),
        ("行动", "{to}，【这件事】我听说了。你先别管别的，需要我做点什么你直接说，【帮你看简历／陪你去医院／给你送饭】这种我都行。"),
        ("轻松", "{to}，先吃顿好的再说，我请。难过一阵子很正常，你不用急着好起来。"),
    ], "先接住情绪，不急着讲道理、给建议；别说「想开点」「多大点事」「比你惨的人多了」；能做的具体帮忙比一堆话管用。"),
    "慰问": ("对方家里有人去世", ("节哀", "去世", "吊唁", "过世"), [
        ("正式", "{to}，惊闻【逝者称呼】离世，深感悲痛。请您节哀，保重身体。有需要帮忙的地方，请一定告诉我。"),
        ("朋友", "{to}，刚知道【逝者称呼】的事，很难过。这几天你肯定很累，家里有什么要跑腿的，你说一声我就去。"),
        ("简短", "{to}，节哀。我在，有事随时找我。"),
    ], "简短、真诚，不问细节（怎么走的、多大年纪）；不说「走了也是解脱」「喜丧」；之后过一阵再问候一次。"),
    "挡酒": ("酒桌上有人劝酒，不想喝或不能喝", ("劝酒", "不喝酒", "敬酒", "拒酒"), [
        ("以茶代酒", "{to}，这杯我以茶代酒敬您，【我开车来的／最近在吃药】，心意全在里面，您随意。"),
        ("捧对方", "谢谢{to}抬爱！我酒量实在不行，喝了待会儿就没法陪大家聊了。我倒满这杯饮料，敬您！"),
        ("缓一下", "{to}，这杯我先抿一口表示心意，剩下的留着一会儿敬大家，您看行吗？"),
    ], "理由用真的（开车、吃药、身体），说了不喝就别再喝；先接住对方的好意再敬回去；开车一滴都不喝。"),
    "收到任务": ("领导在微信上布置工作", ("回领导", "领导安排", "收到", "布置任务"), [
        ("标准", "收到，【具体任务】我【时间】前发您，中间有问题及时跟您汇报。"),
        ("确认细节", "收到。我确认一下：【要点1】、【要点2】，【时间】前交，对吗？"),
        ("手上有冲突", "收到。我手上【正在做的事】【时间】要交，这个任务是先做，还是排在它后面？您定一下顺序，我好安排。"),
    ], "别只回「嗯」「好」「哦」；复述任务＋说什么时候给；有冲突当场说，别答应了再延期。"),
    "被批评": ("领导批评了你的工作", ("挨批", "被骂", "领导批评", "批评"), [
        ("认领", "{to}，您说得对，【问题】是我考虑不周。我马上改，【时间】前改好给您看，以后【怎么避免】。"),
        ("说明情况", "{to}，【问题】是我没做好。补充一个情况：【客观原因，一句话】，我当时应该提前跟您说。现在我【补救】，【时间】前给您。"),
        ("请教", "{to}，这块我确实没想到。您看【改法A】还是【改法B】更合适？我按您的意思【时间】前改完。"),
    ], "先认问题，再说怎么改、什么时候改好；有客观原因只说一句，别长篇解释；不在群里争。"),
    "被夸": ("领导、同事夸你", ("领导夸", "被表扬", "表扬"), [
        ("谦虚", "谢谢{to}！也离不开【同事】的配合，还有您前期给的方向清楚。我再接再厉。"),
        ("落到下一步", "谢谢{to}认可！这次【做得好的地方】我总结一下，下次【类似的工作】照着做。"),
        ("轻松", "谢谢{to}！被您夸一句，这周加班都值了。"),
    ], "接住表扬，提一下帮过忙的人；别过度谦虚（「没有没有，我做得很差」），也别顺势邀功。"),
    "请假": ("跟领导请假", ("请假条", "请个假", "休假"), [
        ("标准", "{to}好，我【日期】需要请假【天数】，原因是【原因】。手上的【工作】已经【交接给谁／提前做完】，有急事电话能找到我。您看可以吗？"),
        ("急事", "{to}，不好意思临时请假：【原因】，今天得请【半天／一天】。【今天要交的事】我已经【怎么安排】，晚上我再补。"),
        ("病假", "{to}，我【症状】，今天想请一天病假去医院。【手上的事】我已经交代给【同事】，回来补病历给您。"),
    ], "说清哪天、几天、为什么、工作怎么安排；先请再走，别先走再说；按公司规定在系统里补流程。"),
    "催婚": ("长辈催婚、催生", ("催生", "长辈", "过年被问", "相亲"), [
        ("安抚", "知道您是为我好，这事我心里有数，遇到合适的第一个告诉您。"),
        ("转话题", "这事我自己在上心呢。对了，您上次说【身体或家里的事】，现在好点没？"),
        ("说想法", "我现在的想法是【先把工作稳定下来】，想找个真合得来的，着急反而容易选错。您给我点时间。"),
    ], "先认长辈的好意，再说自己的打算；不顶嘴、不当众争；说一次清楚的想法比每次敷衍更管用。"),
    "推掉聚会": ("不想去聚会、饭局、团建", ("不去", "饭局", "聚会", "聚餐", "拒绝邀请"), [
        ("委婉", "{to}，谢谢叫上我！这次【时间】我已经有安排了，去不了，你们玩得开心，下次我请。"),
        ("直接", "{to}，这次我就不去了，最近想在家歇歇。你们拍点照片给我看。"),
        ("换个时间", "{to}，这周我真抽不开身，【下周几】有空吗？咱们单独约。"),
    ], "谢谢邀请＋说去不了＋给一句好话；说「下次我请」就要真请；别临时放鸽子。"),
    "问工资": ("被问工资、存款、房子这些隐私", ("隐私", "工资多少", "问收入", "打听"), [
        ("打太极", "够花，饿不着哈哈。你们公司最近怎么样？"),
        ("直接", "收入这个我一般不跟人说，你别介意哈。"),
        ("反问换话题", "跟你比差远啦。对了，你上次说的【那件事】后来怎么样了？"),
    ], "不想说就不说，不用编数字；语气轻一点，然后换话题。"),
    "拒绝推销": ("朋友推销保险、理财、微商，或拉你入会", ("推销", "微商", "保险", "拉人头", "拉人"), [
        ("委婉", "{to}，谢谢你想着我，这个我暂时用不上，就不浪费你的时间啦。"),
        ("直接", "{to}，【保险／理财】这块我家里有固定的安排，就不考虑了，你别介意。"),
        ("留朋友", "{to}，买东西这事咱们就不聊啦，不想因为这个影响咱们的关系。改天约饭？"),
    ], "一次说清不需要，别说「我考虑考虑」；不评价对方的产品和工作。"),
    "感谢": ("别人帮了你，表示感谢", ("谢谢", "致谢", "道谢"), [
        ("具体", "{to}，【具体哪件事】多亏你，【帮你省了什么／解决了什么】。改天请你吃饭！"),
        ("正式", "{to}，感谢您在【事情】上的帮助，【结果】离不开您的支持。以后有需要我的地方，您尽管说。"),
        ("简短", "{to}，太感谢了，帮大忙了！欠你一顿饭。"),
    ], "说清谢什么、帮了你什么；说了请吃饭就约个日子。"),
}

NEG = re.compile(r"(?:不要|别|不能|避免|不说|不用|千万别|切忌)[^，。！？]{0,3}$")

# (级别, 正则, 说明, 只查哪类对象)
RULES = [
    ("⚠", r"你(?:必须|给我|赶紧|马上|立刻|最好(?:给我)?|务必)|赶紧(?:给|把|回|还)|速度点|限你|不准|不许", "命令口气", "像下命令，对方会先不舒服；改成「方便的话……吗」「……可以吗」", None),
    ("⚠", r"难道[^。？！]{0,15}[吗么]|你不知道[^。？！]{0,8}吗|凭什么|有意思吗|你说呢[？?]|不是吗[？?]|好意思吗|你没长眼|你看不到吗|你自己不会", "反问", "反问句像质问；直接说你的想法和要求", None),
    ("⚠", r"呵呵|你开心就好|您真(?:厉害|行|是大忙人)|真是辛苦(?:您|你)了|好的呢|大忙人|贵人多忘事|随便你|你说了算|我哪敢|行行行|是是是|对对对|您老|厉害了我的", "阴阳怪气", "听起来在讽刺；有不满就直接、平静地说", None),
    ("⚠", r"🙂|\[微笑\]|\[呵呵\]|\[再见\]", "表情", "[微笑]🙂 这类表情很多人读成讽刺、不耐烦；换成[抱拳][愉快]或不用", None),
    ("⚠", r"你(?:总是|老是|每次都|从来(?:不|没)|一直都|就知道)", "你总是", "「你总是／你从来不」是在给人下定论，对方只会辩解；说这一次的具体事", None),
    ("⚠", r"我早(?:就)?(?:说过|告诉过你|跟你说)|早(?:跟你|告诉你)说|上次也是|又来了|活该|自找的|当初不听", "翻旧账", "翻旧账、说「早说过」只会让人难受；说现在怎么办", None),
    ("⚠", r"(?:对不起|抱歉|不好意思|我错了)[^。！？\n]{0,20}(?:但是|不过|可是|只是)|要不是你|你也有(?:问题|责任|错)|如果(?:我)?(?:让|使)?你(?:觉得|感到)?(?:不舒服|不开心|受伤|生气)", "道歉带推卸", "道歉后面接「但是」「要不是你」「如果让你不舒服」，等于没道歉；只说哪错了、怎么改", None),
    ("⚠", r"想开(?:点|些)|多大点事|别哭了|有什么好(?:哭|难过|伤心)|比你惨的|至少你还|一切都是最好的安排|早知道|别矫情|坚强点|不就是[^。！？]{0,8}[吗嘛]|走了也是解脱|喜丧", "安慰踩雷", "这些话在否定对方的感受；先说「这事搁谁都难受」，再问需要什么帮忙", None),
    ("⚠", r"你(?:是不是)?有病|神经病|脑子(?:进水|有病|被驴)|滚(?:蛋|开|吧|[！!]|$)|傻[逼BbX]|弱智|蠢货|废物|你配吗|去死", "骂人", "骂人的话发出去收不回来；冷静了再回", None),
    ("·", r"[？?]{2,}|[！!]{3,}|。{2,}", "标点", "连续问号、感叹号像在吼；一个就够", None),
    ("·", r"会好的|别想太多|往好处想|加油哦?$|多喝热水", "安慰太空", "「会好的」「多喝热水」太空，最好加一句具体能帮的", None),
    ("·", r"哈哈哈|嗯嗯|好滴|好哒|木有|酱紫|亲[，,！!]|么么", "太随意", "跟领导、客户、长辈说话少用「好滴」「酱紫」「亲」", ("领导", "客户", "长辈")),
]

COLD = re.compile(r"^(?:哦+|噢+|嗯+|好|行|随便|呵|。|ok|OK|知道了|1)[。！!～~]?$")
TOS = ("领导", "客户", "长辈", "朋友", "伴侣", "同事")
PLACEHOLDER = re.compile(r"【[^】]*】")


def count(s):
    return len(re.sub(r"\s+", "", s))


def pick_scene(s):
    if not s:
        return None
    s = s.strip()
    if s in SCENES:
        return s
    for k, v in SCENES.items():
        if s in v[1] or any(a in s for a in v[1]) or k in s:
            return k
    raise hk.UserError(f"场景写：{'、'.join(SCENES)}")


def fill(s, a):
    to = getattr(a, "to_name", None)
    if to:
        s = s.replace("{to}", to)
    else:
        s = re.sub(r"^\{to\}，", "", s).replace("{to}好", "您好").replace("{to}", "您")
    for key, val in (("金额", getattr(a, "money", None)), ("日期", getattr(a, "date", None)), ("具体哪件事", getattr(a, "thing", None)),
                     ("事情", getattr(a, "thing", None)), ("具体任务", getattr(a, "thing", None)), ("这件事", getattr(a, "thing", None))):
        if val:
            s = s.replace(f"【{key}】", val.strip())
    return re.sub(r"(?<=[一-鿿])(?=\d)|(?<=\d)(?=[一-鿿])", " ", s) if re.search(r"\d", s) else s


def check_text(text, to=None, scene=None):
    res = []
    flat = re.sub(r"\s+", "", text)
    n = count(text)
    if PLACEHOLDER.search(text):
        ph = list(dict.fromkeys(PLACEHOLDER.findall(text)))
        res.append(("✘", f"有 {len(ph)} 处没填的【】：{'、'.join(ph[:4])}"))
    for lv, pat, name, msg, only in RULES:
        if only and to not in only:
            continue
        hits = []
        for m in re.finditer(pat, flat):
            if NEG.search(flat[max(0, m.start() - 6):m.start()]):
                continue
            hits.append(m.group(0))
        hits = list(dict.fromkeys(hits))
        if hits:
            res.append((lv, f"{name}：「{'」「'.join(hits[:4])}」，{msg}"))
    if COLD.match(flat):
        if to in ("领导", "客户"):
            res.append(("⚠", f"只回「{flat}」：{to}会觉得你没上心；回「收到，……我……前给您」"))
        elif to in ("伴侣", "朋友", "长辈"):
            res.append(("⚠", f"只回「{flat}」容易被读成冷淡、不耐烦；多说半句（「好，那我……」）"))
        else:
            res.append(("·", f"只回「{flat}」：对方情绪不好或者是领导时会显得冷淡，多说半句"))
    if re.fullmatch(r"(?:收到|好的)[。！!]?", flat) and to in ("领导", "客户") and scene is None:
        res.append(("·", "只回「收到」也行，多半句更好：「收到，……前给您」"))
    starts = len(re.findall(r"(?:^|[。！？!?\n])\s*你(?!好|们好)", text))
    if starts >= 3:
        res.append(("·", f"{starts} 句用「你」开头，读着像在指责；说感受时用「我」开头（「我有点着急」比「你怎么还不……」好接）"))
    if n > 200:
        res.append(("·", f"{n} 字，微信一条太长了；分两三条发，或者直接打电话、当面说"))
    if scene == "催还钱":
        if not re.search(r"\d|[一二三四五六七八九十百千万两]+(?:块|元|万|千)", flat):
            res.append(("⚠", "催还钱没写金额：写清多少钱、哪天借的"))
        if not re.search(r"\d+[月号日]|周[一二三四五六日末]|月底|月初|明天|后天|这周|下周|今天", flat):
            res.append(("⚠", "没说希望哪天还：给个具体日子，对方才好答复"))
    if scene in ("拒绝借钱", "拒绝帮忙", "推掉聚会", "拒绝推销") and not re.search(r"不能|没办法|帮不上|帮不了|去不了|不方便|拿不出|不去|不考虑|用不上|算了|不了|不借|没法", flat):
        res.append(("⚠", "没说清楚拒绝：只说难处不说「帮不上」，对方会以为还有戏"))
    if scene == "道歉":
        if not re.search(r"对不起|抱歉|我错了|是我不对|我的(?:错|疏忽|问题)|不好意思", flat):
            res.append(("⚠", "没有道歉的话：直接说「对不起」「是我不对」"))
        if not re.search(r"以后|下次|会|已经|马上|改", flat):
            res.append(("·", "没说以后怎么改或已经怎么补救"))
    if scene in ("收到任务", "被批评", "请假"):
        if not re.search(r"\d|前|今天|明天|下午|上午|晚上|周[一二三四五六日]|马上|小时", flat):
            res.append(("·", "回领导最好带上时间：什么时候给结果"))
    if scene == "安慰" and re.search(r"你应该|你要|你得", flat):
        res.append(("·", "安慰时少说「你应该」，先陪着，等对方问了再给建议"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2)), n


# ---------- Word ----------

def _doc():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.4)
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    for name in ("Normal", "Title", "Heading 1", "Heading 2"):
        st = doc.styles[name]
        st.font.name = "Times New Roman"
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "黑体" if name != "Normal" else "宋体")
    doc.styles["Normal"].font.size = Pt(11)
    doc.styles["Normal"].paragraph_format.line_spacing = 1.5
    doc.styles["Normal"].paragraph_format.space_after = Pt(2)
    t = doc.styles["Title"]
    t.font.size = Pt(20)
    t.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)
    pPr = t.element.get_or_add_pPr()
    for b in pPr.findall(qn("w:pBdr")):
        pPr.remove(b)
    for name, size in (("Heading 1", 14), ("Heading 2", 12)):
        h = doc.styles[name]
        h.font.size = Pt(size)
        h.font.bold = True
        h.font.color.rgb = None
        h.paragraph_format.space_before = Pt(10)
        h.paragraph_format.space_after = Pt(4)
    return doc


def para(doc, text, head=None, size=None, color=None):
    from docx.enum.text import WD_COLOR_INDEX
    from docx.shared import Pt, RGBColor
    p = doc.add_paragraph()
    if head:
        r = p.add_run(head)
        r.bold = True
    for part in re.split(r"(【[^】]*】)", text):
        if not part:
            continue
        r = p.add_run(part)
        if part.startswith("【"):
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
    return p


def write_book(out, scenes, a):
    doc = _doc()
    doc.add_heading("高情商回复手册", 0)
    para(doc, f"{len(scenes)} 个场景，每个三种说法。黄色的【】换成真实情况，没有的就删掉那句；理由只说真的。", size=10, color="666666")
    for k in scenes:
        desc, _, lines, tip = SCENES[k]
        doc.add_heading(k, 1)
        para(doc, desc, size=10, color="666666")
        for label, s in lines:
            para(doc, fill(s, a), head=f"{label}：")
        para(doc, tip, head="要点：", size=10, color="2E6B4F")
    doc.add_heading("发之前查一遍", 1)
    for lv, pat, name, msg, only in RULES:
        if lv == "⚠":
            para(doc, msg, head=f"{name}：", size=10)
    para(doc, "只回「嗯」「哦」「好」：对方是领导、客户，或者情绪不好时，会显得冷淡。", head="冷处理：", size=10)
    doc.save(str(out))


# ---------- 命令 ----------

SAMPLE = """对不起，昨天的事是我不对，但是你也有问题，要不是你一直催我，我也不会忘。
你总是这样，我早就说过了，你自己不会看时间吗？？？
你开心就好[微笑]
"""


def read_doc(a):
    if a.text:
        return a.text.replace("\\n", "\n"), None
    if not a.file:
        raise hk.UserError("给一个文件（txt / md / Word），或者用 --text 直接贴要发的消息")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例消息.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n故意写了道歉带「但是」、你总是、翻旧账、反问、连续问号、阴阳怪气和[微笑]；")
    print(f"跑 check {out.name} --scene 道歉 看看")
    return 0


def cmd_reply(a):
    k = pick_scene(a.scene)
    desc, _, lines, tip = SCENES[k]
    print(f"【{k}】{desc}\n")
    for label, s in lines:
        print(f"{label}：{fill(s, a)}\n")
    print(f"要点：{tip}")
    if any("【" in fill(s, a) for _, s in lines):
        print("\n【】换成真实情况；没有的就删掉那句，理由只说真的。")
    return 0


def cmd_scenes(a):
    for k, (desc, alias, _, _) in SCENES.items():
        print(f"{k}：{desc}（也认：{'、'.join(alias[:4])}）")
    return 0


def cmd_book(a):
    scenes = [pick_scene(x) for x in re.split(r"[,，、\s]+", a.scenes) if x] if a.scenes else list(SCENES)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "高情商回复手册.docx")
    write_book(out, list(dict.fromkeys(scenes)), a)
    print(f"已存：{out}（{len(scenes)} 个场景，每个三种说法和要点，最后一页是发之前的检查清单）")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    if not text.strip():
        raise hk.UserError("内容是空的")
    scene = pick_scene(a.scene) if a.scene else None
    res, n = check_text(text, a.to, scene)
    print(f"检查：{f.name if f else '贴的消息'}（{n} 字{'，发给' + a.to if a.to else ''}{'，场景：' + scene if scene else ''}）\n")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    if any(lv in "✘⚠" for lv, _ in res) and scene:
        print(f"\n想看三种说法：跑 reply {scene}")
    elif not scene:
        print("\n加 --scene（催还钱、道歉、拒绝借钱……）和 --to（领导、客户、长辈、朋友、伴侣）查得更准。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="em.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def info(c):
        c.add_argument("--name", dest="to_name", help="称呼，如 张姐、王总")
        c.add_argument("--money", help="金额，如 3000 元")
        c.add_argument("--date", help="日期，如 3 月 5 日")
        c.add_argument("--thing", help="具体哪件事")

    c = s.add_parser("sample", help="出一份写得有问题的示例消息")
    c.add_argument("--out")
    c = s.add_parser("reply", help="这个场景怎么回：出三种说法")
    c.add_argument("scene", help="场景，跑 scenes 看全部")
    info(c)
    c = s.add_parser("scenes", help="列出全部场景")
    c = s.add_parser("book", help="出高情商回复手册 Word")
    c.add_argument("--scenes", help="只出这几个场景（逗号隔开）")
    info(c)
    c.add_argument("--out")
    c = s.add_parser("check", help="检查要发的消息")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--to", choices=TOS, help="发给谁")
    c.add_argument("--scene", help="场景，如 催还钱、道歉")
    return hk.run(p, {"sample": cmd_sample, "reply": cmd_reply, "scenes": cmd_scenes, "book": cmd_book, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
