"""商务邮件：询价、报价、催款、合作、道歉、跟进六类，中文、英文都有，按填的信息出能直接粘贴的邮件（主题 + 正文 + 署名）；
检查主题太空太长、没称呼、没署名、提到附件、语气太冲或阴阳怪气、只写「尽快」没写日期、截止日期已经过了、日期和星期对不上、
金额大写小写对不上、单价乘数量算错、几个合计金额不一样、这类邮件该写没写的（催款没写账号、报价没写有效期）、英文邮件里夹了中文标点。不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx", ".eml")
KINDS = ("询价", "报价", "催款", "合作", "道歉", "跟进")
EN_KIND = {"询价": "inquiry", "报价": "quotation", "催款": "payment reminder", "合作": "partnership", "道歉": "apology", "跟进": "follow-up"}

ZH = {
    "询价": ("询价：{items}（{company}）", """{hi}

您好！我是{org}的{me}。我们近期需要采购{items}，想请贵司报个价：

1. 品名和规格：{items}
2. 数量：{qty}
3. 交货地点和时间：{where}，希望 {date} 前到货
4. 请在报价里写明：单价、是否含税和运费、交货期、付款方式、报价有效期

方便的话请在 {reply} 前回复，谢谢！"""),
    "报价": ("{company}：{items}报价（有效期至 {valid}）", """{hi}

您好！感谢您对{org}的关注。按您的需求，报价如下：

1. 品名和规格：{items}
2. 数量：{qty}
3. 单价：{price}，合计：{amount}（{tax}）
4. 交货期：收到订单后 {lead}
5. 付款方式：{pay}
6. 报价有效期：至 {valid}

详细报价单见附件。有任何问题随时联系我。"""),
    "催款": ("付款提醒：{ref}，{amount}，{date}到期", """{hi}

您好！我是{org}的{me}。贵司{ref}的款项 {amount} 已于 {date} 到期，目前我们还没有收到。麻烦您帮忙确认一下付款进度。

收款账户：
户名：{org}
开户行：{bank}
账号：{account}

如果已经安排付款，请忽略这封邮件，方便的话回一下付款日期；如有其他情况也请告诉我，我们一起看怎么处理。谢谢！"""),
    "合作": ("合作邀请：{org} × {company}，{topic}", """{hi}

您好！我是{org}的{me}。{about}

我们关注到贵司在{their}方面做得很好，想和您聊聊{topic}的合作。初步想法是：

1. {idea}
2. 双方各自投入和收益可以再细谈

不知道您 {date} 前后是否方便约 30 分钟线上聊一聊？我这边时间都可以配合。"""),
    "道歉": ("关于{issue}的致歉和处理方案", """{hi}

您好！关于{issue}，给您添麻烦了，非常抱歉。

经过核查，问题出在{cause}，这是我们的责任。
我们会这样处理：{fix}，预计 {date} 前完成。
之后我们会{prevent}，避免再出现同样的问题。

处理进展我会第一时间告诉您。再次向您致歉。"""),
    "跟进": ("跟进：{topic}", """{hi}

您好！{date0}我们就{topic}沟通过，想跟进一下目前的进展。

{ask}

如果需要我这边补充资料，请随时告诉我。方便的话，能否在 {date} 前回复？谢谢！"""),
}
EN = {
    "询价": ("Request for Quotation: {items}", """{hi}

I am {me} from {org}. We are looking to purchase {items} and would like to request a quotation.

1. Item and specifications: {items}
2. Quantity: {qty}
3. Delivery: to {where}, by {date}
4. Please include unit price, taxes and shipping, lead time, payment terms, and quote validity.

We would appreciate your reply by {reply}. Thank you."""),
    "报价": ("Quotation for {items} (valid until {valid})", """{hi}

Thank you for your interest in {org}. Please find our quotation below:

1. Item and specifications: {items}
2. Quantity: {qty}
3. Unit price: {price}; total: {amount} ({tax})
4. Lead time: {lead} after order confirmation
5. Payment terms: {pay}
6. This quotation is valid until {valid}.

The detailed quotation is attached. Please let me know if you have any questions."""),
    "催款": ("Payment Reminder: {ref}, {amount} due {date}", """{hi}

I hope you are well. This is a friendly reminder that payment of {amount} for {ref} was due on {date}, and we have not yet received it.

Bank details:
Account name: {org}
Bank: {bank}
Account number: {account}

If payment has already been made, please disregard this email and let me know the payment date. If there is any issue, I am happy to discuss it. Thank you."""),
    "合作": ("Partnership Opportunity: {org} x {company}", """{hi}

I am {me} from {org}. {about}

I have been following your work in {their}, and I believe there is a good opportunity for us to collaborate on {topic}. Our initial idea:

1. {idea}
2. We are open to discussing how both sides contribute and benefit.

Would you be available for a 30-minute call around {date}? I am happy to work around your schedule."""),
    "道歉": ("Our Apology Regarding {issue}", """{hi}

I am sorry for the trouble caused by {issue}.

We have looked into it, and the problem was caused by {cause}. This was our mistake.
To fix it, we will {fix}, which we expect to complete by {date}.
Going forward, we will {prevent} to make sure this does not happen again.

I will keep you updated on our progress. Again, please accept our apologies."""),
    "跟进": ("Following Up: {topic}", """{hi}

I am following up on our conversation on {date0} about {topic}.

{ask}

Please let me know if you need any further information from me. Could you reply by {date}? Thank you."""),
}
NEED = {  # 这类邮件该写的：(名字, 中文正则, 英文正则)
    "询价": [("数量", r"数量|\d+\s*(?:件|个|台|套|吨|箱|份|批|pcs)", r"quantity|\d+\s*(?:pcs|units|sets|pieces|tons|boxes)"),
           ("规格", r"规格|型号|尺寸|材质|参数", r"spec|model|size|material"), ("交期或到货时间", r"交[货期]|到货|发货", r"deliver|lead time|ship"),
           ("回复期限", r"\d+\s*月\s*\d+\s*[日号]前|前回复|之前回复", r"reply by|respond by|by \w+ \d+")],
    "报价": [("单价或总价", r"单价|总价|合计|报价[:：]?\s*[¥￥\d]", r"unit price|total|price"), ("是否含税", r"含税|不含税|税", r"tax|VAT|GST"),
           ("报价有效期", r"有效期|有效至", r"valid"), ("交货期", r"交[货期]|发货|工作日", r"lead time|deliver|ship"),
           ("付款方式", r"付款|预付|账期|结算", r"payment|prepay|net \d+|T/T")],
    "催款": [("金额", r"[¥￥]\s*\d|\d[\d,.]*\s*(?:万|元)|RMB|人民币", r"[$€£¥]\s*\d|(?:USD|EUR|RMB|CNY|GBP)\s*\d|\d[\d,.]*\s*(?:USD|EUR|RMB|CNY|GBP)"),
           ("合同号或发票号", r"合同|发票|订单|单号|编号", r"invoice|order|contract|PO"), ("到期日", r"到期|应于|应在|应该在|截止|前付清|付款期限", r"due"),
           ("收款账户", r"账号|账户|开户行|收款", r"account|bank|IBAN|SWIFT")],
    "合作": [("自我介绍", r"我是|我们是|我司|本公司", r"I am|I'm|we are|our company"), ("合作内容", r"合作|共同|一起", r"collaborat|partner|together"),
           ("下一步（约时间）", r"约|方便.{0,6}(?:聊|通话|见面|会议)|电话|线上", r"call|meeting|meet|chat|available")],
    "道歉": [("道歉的话", r"抱歉|对不起|致歉|歉意", r"sorry|apolog"), ("原因", r"原因|由于|出在|因为", r"caused|because|due to|reason"),
           ("怎么补救", r"处理|补发|退|换|赔|补偿|解决", r"fix|replace|refund|resolve|compensat|resend"), ("以后怎么避免", r"以后|今后|避免|杜绝|改进", r"going forward|in future|prevent|avoid|ensure")],
    "跟进": [("上次沟通", r"上次|之前|前几天|\d+\s*月\s*\d+\s*[日号].{0,15}(?:沟通|聊|电话|邮件|会|见面)|此前", r"following up|our (?:call|meeting|conversation)|last|previous|on \w+ \d+"),
           ("这次要对方做什么", r"能否|是否|请|麻烦|希望", r"could you|would you|please|can you")],
}

HARSH_ZH = r"必须(?:立即|马上)|立刻|马上给|否则后果自负|后果自负|你们怎么|为什么还不|为什么到现在|再不.{0,8}就|别再|最后一次提醒|一再拖延|我已经说过|我说过很多遍|难道|简直|太离谱|不负责任|无法理解"
HARSH_EN = r"\bASAP\b|\burgent(?:ly)?\b!|\bper my last email\b|\bas I (?:already )?(?:said|mentioned)\b|\bas previously stated\b|\byou (?:must|failed to|should have)\b|\bobviously\b|\bfinal warning\b|\bwhy haven't you\b|\bI don't understand why\b"
EXCUSE_ZH = r"但是(?:贵方|您|你们)|也是因为(?:贵方|您|你们)|由于(?:贵方|您|你们)|并不是我们|不是我们的问题|系统原因|快递原因"
EXCUSE_EN = r"\bbut you\b|\bnot our fault\b|\bbeyond our control\b|\bif you were offended\b|\bsorry if\b"
SOON = r"尽快|尽早|抓紧|早日|及时回复|ASAP|as soon as possible|at your earliest convenience"
PLACEHOLDER = re.compile(r"【[^】]{0,20}】|\[[A-Za-z一-鿿 ]{1,20}\]|<[A-Za-z一-鿿 ]{1,20}>|\{[^}]{1,20}\}|X{3,}|×{2,}|某某|TODO|TBD", re.I)
CN_PUNCT = re.compile(r"[，。；：！？“”（）、]")
WEEK_ZH = "一二三四五六日"
WEEK_EN = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"]
MONTH = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
CN_DIG = {"零": 0, "壹": 1, "贰": 2, "叁": 3, "肆": 4, "伍": 5, "陆": 6, "柒": 7, "捌": 8, "玖": 9}
CN_UNIT = {"拾": 10, "佰": 100, "仟": 1000}

SAMPLE = """主题：款项

王总：

你们的货款为什么到现在还没付？我已经说过很多遍了，合同上写得很清楚，这次必须立即付款，否则后果自负。

应付金额：¥128,600.00（大写：壹拾贰万捌仟伍佰元整），本来应该在2026年11月20日（星期四）前付清。
明细：A 型号 200 件 × 534 元 = 108,600 元，运费 20,000 元，合计 128,600 元。

请尽快处理，详见附件对账单。
"""


# ---------- 出邮件 ----------

def is_en(text):
    cjk = len(re.findall(r"[一-鿿]", text))
    lat = len(re.findall(r"[A-Za-z]", text))
    return lat > cjk * 2


def greeting(a, en):
    name = a.to or ""
    if en:
        if not name:
            return "Dear 【name】,"
        return f"Dear {name}," if re.match(r"(?:Mr|Ms|Mrs|Dr|Prof)\.?\s", name) or " " in name else f"Dear {name},"
    if not name:
        return "【称呼】：" if not a.company else f"{a.company}的各位："
    return name if name.endswith(("：", ":")) else name + "："


def signoff(a, en):
    lines = ["Best regards," if en else "祝好！" if a.kind not in ("催款", "道歉") else "此致\n敬礼！", "", a.me or ("【your name】" if en else "【你的名字】")]
    if a.title:
        lines.append(a.title)
    lines.append(a.org or ("【company】" if en else "【公司名】"))
    lines.append(a.phone or ("【phone】" if en else "【电话 / 微信】"))
    return "\n".join(lines)


def make_email(a):
    en = a.lang == "en"
    subj_t, body_t = (EN if en else ZH)[a.kind]
    blank = (lambda k: f"【{k}】") if not en else (lambda k: f"【{k}】")
    vals = {
        "items": a.items, "qty": a.qty, "company": a.company, "org": a.org, "me": a.me, "date": a.date, "date0": a.date0,
        "reply": a.reply or a.date, "price": a.price, "amount": a.amount, "tax": a.tax,
        "valid": a.valid, "lead": a.lead, "pay": a.pay, "ref": a.ref, "bank": a.bank, "account": a.account, "topic": a.topic,
        "about": a.about, "their": a.their, "idea": a.idea, "issue": a.issue, "cause": a.cause, "fix": a.fix, "prevent": a.prevent,
        "ask": a.ask, "where": a.where,
    }
    zh_names = {"items": "品名规格", "qty": "数量", "company": "对方公司", "org": "你的公司", "me": "你的名字", "date": "日期", "date0": "上次沟通的日期",
                "reply": "回复期限", "price": "单价", "amount": "金额", "tax": "是否含税", "valid": "有效期", "lead": "几个工作日", "pay": "付款方式", "ref": "合同号或发票号",
                "bank": "开户行", "account": "账号", "topic": "事项", "about": "一句话介绍你们公司", "their": "对方擅长的方面", "idea": "合作的具体想法",
                "issue": "什么问题", "cause": "原因", "fix": "补救办法", "prevent": "以后怎么避免", "ask": "这次想请对方做什么", "where": "交货地点"}

    en_names = {"items": "item and specs", "qty": "quantity", "company": "their company", "org": "your company", "me": "your name", "date": "date",
                "date0": "date of last contact", "reply": "reply-by date", "price": "unit price", "amount": "amount", "tax": "tax included or not",
                "valid": "valid-until date", "lead": "lead time", "pay": "payment terms", "ref": "invoice or contract no.", "bank": "bank name",
                "account": "account number", "topic": "topic", "about": "one line about your company", "their": "what they are good at",
                "idea": "your idea", "issue": "what went wrong", "cause": "cause", "fix": "how you will fix it", "prevent": "how you will prevent it",
                "ask": "what you need from them", "where": "delivery place"}

    def rep(m):
        k = m[1]
        if k == "hi":
            return greeting(a, en)
        v = vals.get(k)
        return v if v else blank(zh_names.get(k, k) if not en else en_names.get(k, k))
    subject = re.sub(r"\{(\w+)\}", rep, subj_t)
    body = re.sub(r"\{(\w+)\}", rep, body_t)
    if a.attach:
        body += ("\n\nAttachments: " if en else "\n\n附件：") + "、".join(x.strip() for x in re.split(r"[,，、]", a.attach))
    return subject, body + "\n\n" + signoff(a, en)


# ---------- 读邮件 ----------

def split_mail(text):
    lines = text.strip().splitlines()
    subject = None
    for i, line in enumerate(lines[:4]):
        m = re.match(r"^\s*(?:主题|标题|邮件主题|Subject|Title)\s*[:：]\s*(.*)$", line, re.I)
        if m:
            subject = m[1].strip()
            lines = lines[:i] + lines[i + 1:]
            break
    body = "\n".join(lines).strip()
    return subject, body


def cn_upper_to_int(s):
    """壹拾贰万捌仟伍佰元整 → 128500（只算到元角分）"""
    s = s.replace("圆", "元")
    yuan, _, rest = s.partition("元")
    total, sect, num = 0, 0, 0
    for ch in yuan:
        if ch in CN_DIG:
            num = CN_DIG[ch]
        elif ch in CN_UNIT:
            sect += (num or 1) * CN_UNIT[ch]
            num = 0
        elif ch in "万萬":
            total += (sect + num) * 10000
            sect, num = 0, 0
        elif ch in "亿億":
            total = (total + sect + num) * 100000000
            sect, num = 0, 0
    val = total + sect + num
    j = re.search(r"([零壹贰叁肆伍陆柒捌玖])角", rest)
    f = re.search(r"([零壹贰叁肆伍陆柒捌玖])分", rest)
    return val + (CN_DIG[j[1]] / 10 if j else 0) + (CN_DIG[f[1]] / 100 if f else 0)


def num(s):
    s = s.replace(",", "").replace("，", "")
    v = float(re.search(r"\d+(?:\.\d+)?", s)[0])
    return v * 10000 if "万" in s else v


def check_money(text):
    res = []
    for m in re.finditer(r"([¥￥$]?\s*\d[\d,]*(?:\.\d+)?\s*万?\s*(?:元|RMB|USD)?)[^。\n]{0,12}?[（(]?\s*大写[:：]?\s*([零壹贰叁肆伍陆柒捌玖拾佰仟万萬亿億]+[元圆][零壹贰叁肆伍陆柒捌玖角分整正]*)", text):
        low, up = num(m[1]), cn_upper_to_int(m[2])
        if abs(low - up) > 0.001:
            res.append(("✘", f"金额大写和小写对不上：小写 {m[1].strip()} = {low:,.2f}，大写「{m[2]}」= {up:,.2f}"))
    for m in re.finditer(r"(\d[\d,]*(?:\.\d+)?)\s*(?:件|个|台|套|箱|份|吨|米|pcs|units|sets)?\s*[×xX*]\s*[¥￥$]?\s*(\d[\d,]*(?:\.\d+)?)\s*(?:元|USD|RMB)?(?:/\S{1,2})?\s*[=＝]\s*[¥￥$]?\s*(\d[\d,]*(?:\.\d+)?)", text):
        a, b, c = (float(x.replace(",", "")) for x in m.groups())
        if abs(a * b - c) > 0.01:
            res.append(("✘", f"「{m[0].strip()}」算错了：{a:g} × {b:g} = {a * b:,.2f}"))
    totals = {}
    for m in re.finditer(r"(?:合计|总计|总额|总价|应付|欠款|未付|应付金额|共计|total(?: amount)?|amount due|balance due|outstanding)\s*(?:金额)?\s*(?:为|是|is|of|:|：)?\s*(?:USD|RMB|CNY|EUR)?\s*([¥￥$]?\s*\d[\d,]*(?:\.\d+)?\s*万?)", text, re.I):
        v = num(m[1])
        totals.setdefault(v, m[0].strip())
    if len(totals) > 1:
        res.append(("⚠", "几处总金额不一样：" + "；".join(totals.values()) + "，确认是不是同一笔"))
    return res


def parse_dates(text, today):
    out = []
    for m in re.finditer(r"(?:(\d{4})\s*年\s*)?(\d{1,2})\s*月\s*(\d{1,2})\s*[日号](?:\s*[（(]?\s*(?:星期|周|礼拜)([一二三四五六日天])\s*[)）]?)?", text):
        y = int(m[1]) if m[1] else None
        try:
            d = dt.date(y or today.year, int(m[2]), int(m[3]))
        except ValueError:
            out.append((m, None, None, y))
            continue
        out.append((m, d, ("日" if m[4] == "天" else m[4]) if m[4] else None, y))
    pat = r"(?:(Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\.?,?\s+)?(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+(\d{1,2})(?:st|nd|rd|th)?(?:,?\s+(\d{4}))?"
    for m in re.finditer(pat, text, re.I):
        y = int(m[4]) if m[4] else None
        try:
            d = dt.date(y or today.year, MONTH[m[2][:3].lower()], int(m[3]))
        except ValueError:
            out.append((m, None, None, y))
            continue
        wk = None
        if m[1]:
            wk = WEEK_ZH[[w[:3] for w in WEEK_EN].index(m[1][:3].lower())]
        out.append((m, d, wk, y))
    return out


def check_dates(text, today):
    res = []
    for m, d, wk, y in parse_dates(text, today):
        if d is None:
            res.append(("✘", f"日期不存在：「{m[0]}」"))
            continue
        if wk and (y or abs((d - today).days) < 200):
            want = WEEK_ZH[d.weekday()]
            if wk != want:
                res.append(("✘", f"「{m[0].strip()}」星期对不上：{d.year}年{d.month}月{d.day}日是星期{want}（{WEEK_EN[d.weekday()].title()}）"))
        after = text[m.end():m.end() + 12]
        before = text[max(0, m.start() - 10):m.start()]
        if d < today and (re.search(r"^\s*(?:前|之前|以前)(?:回复|反馈|确认|提供|报价|付款|完成|到货)", after) or re.search(r"(?:by|before|until|no later than)\s*$", before, re.I)) \
                and not re.search(r"应|本应|已于|到期|was due|were due", before + text[max(0, m.start() - 20):m.start()]):
            res.append(("⚠", f"「{m[0].strip()}」已经过了，还写着要对方在这之前做事；改成以后的日期"))
    return res


GREET_ZH = re.compile(r"^(?:尊敬的|亲爱的|敬爱的)?[^\n，。！？]{1,20}[：:，,]?\s*$|^(?:尊敬的|亲爱的|您好|你好|各位)")
GREET_EN = re.compile(r"^(?:Dear|Hi|Hello|Hey|Good (?:morning|afternoon|evening)|To whom it may concern|Greetings)\b", re.I)
CLOSE = re.compile(r"此致|敬礼|祝好|顺颂|商祺|顺祝|祝[^\n]{0,6}(?:顺利|愉快|安好)|谢谢|感谢|Best|Regards|Sincerely|Thanks|Thank you|Cheers|Kind regards|Yours", re.I)
CONTACT = re.compile(r"电话|手机|微信|邮箱|Tel|Phone|Mobile|WeChat|[\w.+-]+@[\w-]+\.[\w.]+|\d{3,4}[- ]?\d{7,8}|1[3-9]\d[- ]?\d{4}[- ]?\d{4}|\+\d[\d -]{8,}\d|公司|集团|有限|科技|工作室|Studio|Ltd|Inc\b|Co\.|LLC|GmbH", re.I)
SARCASM = r"呵呵|真是辛苦(?:您|你)了|您可真|贵人多忘事|不知道(?:您|你)是否还记得|又一次|再次提醒您|想必您|应该不难吧|这点小事|也不知道|是不是忘了"


def guess_kind(text):
    score = {"催款": len(re.findall(r"付款|货款|欠款|到期|逾期|对账|未付|payment|overdue|invoice|due", text, re.I)) * 2,
             "报价": len(re.findall(r"报价如下|报价单|单价|有效期|quotation|unit price|valid until", text, re.I)) * 2,
             "询价": len(re.findall(r"询价|请报价|报个价|报价|采购|RFQ|request for quotation|quote", text, re.I)),
             "道歉": len(re.findall(r"抱歉|致歉|对不起|歉意|sorry|apolog", text, re.I)) * 2,
             "合作": len(re.findall(r"合作|共赢|携手|partner|collaborat", text, re.I)),
             "跟进": len(re.findall(r"跟进|进展|进度|上次|follow(?:ing)? up|progress|update", text, re.I))}
    subj = split_mail(text)[0] or ""
    hits = []
    for k, pat in (("催款", r"付款|催款|货款|对账|payment|overdue|invoice"), ("报价", r"报价|quotation|quote"), ("询价", r"询价|RFQ|inquiry|enquiry|request for quot"),
                   ("道歉", r"致歉|道歉|抱歉|apolog|sorry"), ("合作", r"合作|partner|collaborat"), ("跟进", r"跟进|follow")):
        m = re.search(pat, subj, re.I)
        if m and not (k == "报价" and re.search(r"询价|请.{0,4}报价|RFQ|request for", subj, re.I)):
            hits.append((m.start(), k))
    if hits:
        return min(hits)[1]
    k = max(score, key=score.get)
    return k if score[k] else "跟进"


def has_date(text, today, future=False):
    ds = [d for _, d, _, _ in parse_dates(text, today) if d]
    if any(d >= today for d in ds) or (ds and not future):
        return True
    if ds and future:
        return False
    return bool(re.search(r"\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|周[一二三四五六日]|星期[一二三四五六日]|下周|本周|月底|月初|\bby (?:Mon|Tue|Wed|Thu|Fri|end of)", text, re.I))


def check_mail(text, kind, today, subject=None):
    res = []
    subj, body = split_mail(text)
    subject = subject if subject is not None else subj
    en = is_en(body)
    # 主题
    if subject is None:
        res.append(("⚠", "没有主题（第一行写「主题：…」）；空主题的邮件容易被当垃圾邮件，对方也搜不到"))
    elif not subject.strip():
        res.append(("⚠", "主题是空的"))
    else:
        short = len(subject.split()) < 3 if en else len(re.sub(r"\s", "", subject)) < 6
        if short:
            eg = "Payment Reminder: Invoice INV-0921, USD 8,400 due Nov 20" if en else "付款提醒：合同 HT-2026-018，¥128,600，11 月 20 日到期"
            res.append(("⚠", f"主题「{subject}」太笼统，对方看不出是什么事；写清事由和要点，如「{eg}」"))
        elif (en and len(subject) > 80) or (not en and len(re.sub(r"\s", "", subject)) > 45):
            res.append(("·", f"主题 {len(subject)} 字符，太长，手机上只显示前面一截；把要点留在主题，细节放正文"))
        if re.search(r"[!！]{2,}|紧急紧急|URGENT", subject) or (en and subject.isupper() and len(subject) > 10):
            res.append(("⚠", "主题里连用感叹号或全大写，像在吼，也容易进垃圾箱"))
    lines = [x.strip() for x in body.splitlines() if x.strip()]
    if not lines:
        return subject, en, [("✘", "正文是空的")]
    first = lines[0]
    zh_ok = re.match(r"^(?:尊敬的|亲爱的|敬爱的)", first) or re.search(r"(?:您好|你好|各位|大家好)\s*[！!，,。：:]?$", first) \
        or re.match(r"^[^\n，。！？；]{1,20}[：:，,]$", first)
    if not (GREET_EN.match(first) if en else zh_ok):
        res.append(("⚠", "开头没有称呼；中文写「王总：」「李经理，您好！」，英文写「Dear Ms. Wang,」"))
    elif not en and "【" not in first and re.match(r"^[^\n]{1,4}[：:]$", first) and not re.search(r"总|经理|老师|先生|女士|主任|工|姐|哥|各位|您好", first):
        res.append(("·", f"称呼「{first}」只写了名字，商务邮件一般带职务或先生 / 女士"))
    tail = "\n".join(lines[-4:])
    if not CLOSE.search("\n".join(lines[-8:])):
        res.append(("⚠", "结尾没有「此致 敬礼」「祝好」「Best regards」这类收尾"))
    if not CONTACT.search(tail):
        res.append(("⚠", "没有署名（名字、公司、电话）；对方想打电话找你都找不到"))
    # 附件
    att = re.search(r"附件|附上|随附|附表|attached|attachment|enclosed", body, re.I)
    if att:
        res.append(("·", f"正文提到「{att[0]}」，发之前确认附件真的加上了、是最新版本"))
    # 语气
    harsh = list(dict.fromkeys(re.findall(HARSH_EN if en else HARSH_ZH, body, re.I)))
    if harsh:
        eg = "Could you please confirm the payment status?" if en else "麻烦您确认一下付款进度"
        res.append(("⚠", f"语气太冲：{'、'.join('「' + h + '」' for h in harsh[:6])}；商务邮件对事不对人，改成「{eg}」这类说法"))
    sar = list(dict.fromkeys(re.findall(SARCASM, body)))
    if sar:
        res.append(("⚠", f"有点阴阳怪气：{'、'.join('「' + s + '」' for s in sar)}；对方读起来不舒服，直接说事"))
    bang = len(re.findall(r"[!！]", re.sub(r"(?:您好|你好|谢谢|敬礼|感谢|祝好|辛苦了|Hi|Hello|Thanks|Thank you)[!！]", "", body)))
    if bang >= 3:
        res.append(("·", f"感叹号 {bang} 个，读起来情绪化；商务邮件留一两个就够"))
    if en and re.search(r"\b[A-Z]{5,}\b", body) and len(re.findall(r"\b[A-Z]{5,}\b", body)) >= 3:
        res.append(("·", "好几个全大写的词，英文里像在大声嚷"))
    if kind == "道歉":
        ex = list(dict.fromkeys(re.findall(EXCUSE_EN if en else EXCUSE_ZH, body, re.I)))
        if ex:
            res.append(("⚠", f"道歉信里在推责任：{'、'.join('「' + e + '」' for e in ex)}；先认错、说清怎么补救，原因客观说明就行"))
    # 尽快
    soon = re.search(SOON, body, re.I)
    if soon:
        if has_date(body, today, future=True):
            res.append(("·", f"写了「{soon[0]}」，正文已经有具体日期，「{soon[0]}」可以删掉或换成日期"))
        else:
            d = today + dt.timedelta(days=7)
            eg = f"Could you reply by {WEEK_EN[d.weekday()].title()}, {d.strftime('%b')} {d.day}?" if en else f"请在 {d.month} 月 {d.day} 日（周{WEEK_ZH[d.weekday()]}）前回复"
            res.append(("⚠", f"只写了「{soon[0]}」，没写哪天；写具体日期，如「{eg}」"))
    res += check_dates(text, today)
    res += check_money(text)
    # 该写没写
    miss = [n for n, zr, er in NEED[kind] if not re.search(er if en else zr, text, re.I)]
    if miss:
        res.append(("⚠", f"{kind}邮件一般要写：{'、'.join(miss)}，这封里没找到"))
    ph = list(dict.fromkeys(PLACEHOLDER.findall(text)))
    if ph:
        res.append(("✘", f"有没填的地方：{'、'.join(ph[:6])}"))
    if en:
        cp = CN_PUNCT.findall(body)
        if cp:
            res.append(("⚠", f"英文邮件里有 {len(cp)} 个中文标点（{''.join(dict.fromkeys(cp))}），换成英文标点"))
        if re.search(r"[一-鿿]", body):
            res.append(("·", "英文邮件里夹了中文字，确认是不是该删"))
        if "　" in body:
            res.append(("·", "有全角空格，英文邮件里会显示成一大块空白"))
    n = len(body.split()) if en else len(re.sub(r"\s", "", body))
    if (en and n > 400) or (not en and n > 1000):
        res.append(("·", f"正文 {n} {'词' if en else '字'}，偏长；对方要做的事放前面，细节放附件"))
    order = {"✘": 0, "⚠": 1}
    return subject, en, sorted(res, key=lambda x: order.get(x[0], 2))


# ---------- 命令 ----------

def read_mail(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), Path.cwd() / "邮件.txt"
    if not a.file:
        raise hk.UserError("给一个邮件文件（txt / md / Word / eml），或者用 --text 直接贴")
    f = hk.need_file(a.file, *TEXT_EXT)
    if f.suffix.lower() == ".eml":
        import email
        from email import policy
        msg = email.message_from_bytes(f.read_bytes(), policy=policy.default)
        part = msg.get_body(preferencelist=("plain", "html"))
        body = part.get_content() if part else ""
        if part and part.get_content_type() == "text/html":
            body = re.sub(r"<br\s*/?>|</p>|</div>", "\n", body, flags=re.I)
            body = re.sub(r"<[^>]+>", "", body)
        return f"主题：{msg.get('subject', '')}\n\n{body}", f
    return hk.read_text(f), f


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例邮件.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"示例邮件：{out}（故意写了主题太笼统、语气冲、大写金额和小写对不上、单价乘数量算错、星期写错、没写收款账户、没署名）")
    print(f"接着跑：check {out.name}")
    return 0


def cmd_write(a):
    if not a.kind:
        raise hk.UserError(f"用 --kind 选一类：{'、'.join(KINDS)}")
    subject, body = make_email(a)
    text = ("Subject: " if a.lang == "en" else "主题：") + f"{subject}\n\n{body}\n"
    name = f"邮件_{a.kind}" + ("_英文" if a.lang == "en" else "")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"{name}.txt")
    out.write_text(text, encoding="utf-8")
    print(text)
    blanks = list(dict.fromkeys(re.findall(r"【([^】]+)】", text)))
    if blanks:
        print(f"还没填：{'、'.join(blanks)}（邮件里【】的地方，补上再发）")
    _, _, res = check_mail(text, a.kind, dt.date.today())
    res = [r for r in res if not r[1].startswith("有没填的地方")]
    if res:
        print("顺手检查了一遍：")
        for lv, m in res:
            print(f"{lv} {m}")
    print(f"已存：{out}")
    return 0


def cmd_check(a):
    text, f = read_mail(a)
    kind = a.kind or guess_kind(text)
    subject, en, res = check_mail(text, kind, dt.date.today(), a.subject)
    print(f"检查：{f.name}（按「{kind}」邮件查，{'英文' if en else '中文'}；主题：{subject if subject else '（没有）'}）")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    print("\n只查写法、语气和前后一致；金额、账号、日期是否属实，发之前和合同、对账单核对。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="be.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一封写得不好的示例邮件")
    c.add_argument("--out")
    c = s.add_parser("write", help="按填的信息出邮件（主题 + 正文 + 署名）")
    c.add_argument("--kind", choices=KINDS)
    c.add_argument("--lang", choices=("zh", "en"), default="zh")
    opts = {"to": "称呼（王总 / Ms. Wang）", "company": "对方公司", "org": "你的公司", "me": "你的名字", "title": "你的职务", "phone": "电话 / 微信",
            "items": "品名规格", "qty": "数量", "where": "交货地点", "date": "关键日期（到货、到期、约见、完成、回复）", "date0": "上次沟通的日期（跟进）",
            "reply": "回复期限（询价）", "price": "单价", "amount": "金额", "tax": "含税 / 不含税", "valid": "报价有效期", "lead": "交货期（如 15 个工作日）",
            "pay": "付款方式", "ref": "合同号或发票号", "bank": "开户行", "account": "账号", "topic": "事项", "about": "一句话介绍你们公司",
            "their": "对方擅长的方面", "idea": "合作的具体想法", "issue": "出了什么问题", "cause": "原因", "fix": "补救办法", "prevent": "以后怎么避免",
            "ask": "这次想请对方做什么", "attach": "附件名，逗号分开"}
    for k, hp in opts.items():
        c.add_argument(f"--{k}", help=hp)
    c.add_argument("--out")
    c = s.add_parser("check", help="检查邮件")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--kind", choices=KINDS)
    c.add_argument("--subject", help="主题（正文里没写「主题：」时用）")
    return hk.run(p, {"sample": cmd_sample, "write": cmd_write, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
