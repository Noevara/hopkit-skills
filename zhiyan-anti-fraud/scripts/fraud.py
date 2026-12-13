"""防骗：本机比对常见骗术的话术，拆开链接看域名，列出先做什么。不联网、不打开链接、不调用模型，不判断对方是不是骗子。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from urllib.parse import unquote, urlsplit

import hk_route as hk

# (类型, 话术, 怎么回事, 先做什么)
KINDS = [
    ("刷单返利", ["点赞评论返", "任务单", "组合任务", "垫资", "佣金", "刷单", "做任务", "返利", "返佣", "点赞赚钱", "关注赚钱", "垫付", "做单", "派单员", "连单", "福利单", "兼职日结"], "先给小额返利，再要你垫大额，以「连单没做完」「操作失误」为由不让提现", "不再垫钱，也不为了「解冻」「拿回本金」继续转"),
    ("投资理财", ["投资群", "投资导师", "金融理财顾问", "平台有漏洞", "高额理财回报", "无法提现", "不能提现", "提现不了", "提不了现", "直播课", "炒股", "投资平台", "带你投资", "内幕消息", "稳赚", "保本高收益", "老师带单", "荐股", "股票群", "数字货币", "虚拟币", "博彩", "漏洞平台", "跟单"], "平台和涨跌都是假的，前期能提一点，后期提不出来", "停止充值；不交「税」「保证金」「解冻费」"),
    ("网恋交友", ["婚恋", "网络上结识", "网上认识", "白富美", "高富帅", "确定恋爱", "网恋", "杀猪盘", "宝贝借我", "给我转点", "见面要路费", "裸聊", "录了视频", "发给你通讯录", "群发你的视频"], "先聊感情再要钱、带你投资；或者用视频勒索", "裸聊勒索：不要给钱（给了还会要），保存证据马上报警"),
    ("冒充客服", ["重新激活店铺", "质量问题", "理赔退款", "不良记录", "消除记录", "银保监会", "校园贷", "验证流水", "征信", "理赔", "退款", "快递丢失", "商品质量问题", "百万保障", "误开通", "取消会员", "关闭服务", "会扣费", "影响征信", "注销校园贷", "注销账户", "备用金"], "假冒平台、快递、银行客服，让你开屏幕共享、去贷款再转给「对公账户」", "挂断，自己打开官方 App 里的客服问"),
    ("冒充公检法", ["逮捕证", "财产冻结", "非法出入境", "快递藏毒", "公安局警察", "非法洗钱", "涉嫌洗钱", "涉案", "通缉令", "逮捕令", "安全账户", "资金核查", "资金清查", "配合调查", "不能告诉任何人", "不要告诉家人", "公安局的"], "公检法不会在电话、网上办案，没有「安全账户」", "挂断，不照着对方给的号码打，直接拨 110 问"),
    ("冒充熟人领导", ["不方便接听", "时间紧迫", "总经理", "冒充领导", "指定账户", "工程款", "我是你领导", "猜猜我是谁", "换号了", "帮我转一笔", "不方便接电话", "先帮我垫", "急用钱", "老师收费", "资料费请家长", "我在开会"], "头像昵称都能盗用，声音和视频也可能是合成的", "用原来的号码打电话、当面问，问一件只有你们知道的事"),
    ("贷款办卡", ["免征信", "快速放贷", "保证金", "代办费", "手续费", "无抵押", "秒放款", "不看征信", "先交", "工本费", "验资", "刷流水", "解冻费", "会员费", "卡号填错", "放款失败", "征信修复"], "没放款先收钱，交了一笔还有下一笔", "放款前要钱的一律不交"),
    ("共享屏幕", ["共享屏幕", "屏幕共享", "远程控制", "下载这个会议", "安装这个软件", "开启飞行模式", "验证码发我", "验证码告诉我", "验证码给我", "念一下验证码", "把验证码"], "对方能看到你的密码、验证码，甚至直接操作手机", "马上退出共享、断网、卸载，换一部手机改密码、打银行电话"),
    ("租借卡号", ["出租银行卡", "借用银行卡", "收购银行卡", "收卡", "跑分", "借你的微信", "租微信", "租qq", "代收款", "帮忙转账给你提成", "解封微信", "辅助验证"], "帮人收款转账，你的卡会被用来转赃款", "不做。反电信网络诈骗法第三十一条禁止买卖、出租、出借电话卡、银行账户、支付账户和互联网账号"),
    ("票务游戏交易", ["游戏道具", "游戏装备", "免费领取游戏", "注册费", "解冻费", "私下交易", "加微信交易", "游戏账号", "装备交易", "解封账号", "内部票", "转让门票", "演唱会门票", "绕过平台"], "离开平台交易，付了款就不见人", "只在平台里付款"),
    ("虚假购物服务", ["低价打折", "定金", "内部价", "海外代购", "0元购", "厂家直销", "论文代写", "私家侦探", "跟踪定位", "定位找人", "补交关税", "交易税", "私下转账"], "低价或特殊服务引你加好友私下付款，再以「关税」「定金」「手续费」接着要", "只在平台里付款；已经付过的不再补交任何费用"),
    ("机票退改签", ["航班取消", "航班延误", "机票退改签", "改签费", "延误险", "退改签", "航班因故", "机票退款"], "拿着你的真实航班信息，以取消、延误为由让你点链接、开屏幕共享、转账", "不点不回拨，自己打开航空公司或购票 App 查航班"),
    ("养老保健", ["免费领鸡蛋", "保健品", "包治", "专家坐诊", "养老项目", "以房养老", "预订床位", "养老公寓", "养老金补缴", "养老金认证"], "以养老、保健、投资名义收钱", "先跟家人说，不当场付款、不签字、不给证件"),
    ("求职培训", ["交培训费", "交押金", "内推费", "包就业", "高薪招聘", "海外高薪", "包机票", "缅甸", "境外务工", "培训贷"], "以招聘为名收费、办贷款，甚至骗出境", "正规单位入职不收押金；让你出境的不去，告诉家人"),
    ("中奖补贴", ["中奖", "领取补贴", "医保卡停用", "社保卡异常", "etc失效", "etc已", "个税退税链接", "积分兑换", "积分清零", "百亿补贴领取", "扫码领"], "链接通向假网站，套卡号、密码、验证码", "不点，不扫，自己打开官方 App 查"),
]
# 平常也会说的词；一类里对上的全是这些，不算「像」，只提醒留神
ASK = re.compile(r"(?:需|须|请|要求|让|叫)(?:您|你|我|他|她|受害人|其)?(?:先|再|继续|尽快)?(?:缴纳|交纳|支付|转账|汇款|打款|转到|转入|转给|存入|贷款|垫付)|(?:指定|对方|安全|提供的|认证对接)(?:的)?账户|转(?:入|到|给)(?:对方|他们|其)")
COMMON = {"不能提现", "影响征信", "佣金", "炒股", "直播课", "婚恋", "网上认识", "白富美", "高富帅", "质量问题", "不良记录", "校园贷", "征信", "银保监会", "时间紧迫", "总经理", "工程款", "保证金", "手续费", "代办费", "注册费", "定金", "低价打折", "游戏道具", "游戏装备", "投资平台", "垫资", "指定账户", "内部价", "海外代购", "厂家直销", "航班取消", "航班延误", "延误险", "退改签", "机票退改签", "改签费", "机票退款", "理赔", "退款", "返利", "做任务", "先交", "验资", "会员费", "取消会员", "关闭服务", "注销账户", "通缉令", "急用钱", "我在开会", "不方便接电话", "换号了", "下载这个会议", "收卡", "代收款", "游戏账号", "演唱会门票", "转让门票", "保健品", "养老公寓", "养老项目", "交押金", "包就业", "高薪招聘", "缅甸", "中奖", "领取补贴", "积分兑换", "网恋", "股票群", "数字货币", "虚拟币", "公安局的", "涉案", "备用金", "老师收费"}
DANGER = ["转账", "汇款", "打款", "验证码", "密码", "银行卡号", "身份证照片", "人脸", "共享屏幕", "屏幕共享", "下载", "扫码", "不要告诉", "马上", "立刻", "过期", "最后机会"]
PAID = re.compile(r"(?:已经?|刚才?|都|我|给(?:他|她|对方|人家)|又|前后|一共)(?:转|付|汇|充|垫|打)(?:账|款|钱)?(?:了|过去)|(?:转|汇|打)过去了|被骗|(?:转|付|汇|充|垫|打)了(?:他|她|对方)?[\d一二两三四五六七八九十几百千万]+(?:多)?(?:块|元|万|千|百|笔)|钱(?:已经)?(?:转|打|付)(?:了|过去)")
NOTYET = re.compile(r"(?:差点儿?|差一点|险些)(?:就)?(?:被骗|(?:转|付|汇|充|垫|打)(?:账|款|钱)?)了?|(?:没有?|还没|别|不要|不敢|未)(?:给\S{1,3})?(?:转|付|汇|充|垫|打|被骗)(?:账|款|钱)?")
KNOWN = {"taobao.com": "淘宝", "tmall.com": "天猫", "jd.com": "京东", "pinduoduo.com": "拼多多", "yangkeduo.com": "拼多多", "alipay.com": "支付宝", "qq.com": "腾讯", "weixin.qq.com": "微信", "icbc.com.cn": "工商银行", "ccb.com": "建设银行", "abchina.com": "农业银行",
         "boc.cn": "中国银行", "cmbchina.com": "招商银行", "bankcomm.com": "交通银行", "psbc.com": "邮储银行", "10086.cn": "中国移动", "10010.com": "中国联通", "189.cn": "中国电信", "12306.cn": "12306", "sf-express.com": "顺丰", "ems.com.cn": "邮政", "douyin.com": "抖音", "meituan.com": "美团"}
BRAND = {"taobao": "淘宝", "tmall": "天猫", "alipay": "支付宝", "weixin": "微信", "wechat": "微信", "icbc": "工商银行", "ccb": "建设银行", "abchina": "农业银行", "cmb": "招商银行", "10086": "中国移动", "10010": "中国联通", "12306": "12306", "etc": "ETC", "gov": "政府", "jd": "京东", "sf-express": "顺丰", "yibao": "医保", "shebao": "社保"}
SHORT = {"t.cn", "dwz.cn", "url.cn", "suo.im", "bit.ly", "tinyurl.com", "t.co", "is.gd", "reurl.cc", "goo.gl", "u.nu"}
ODD = {"top", "xyz", "vip", "icu", "cc", "club", "shop", "site", "online", "live", "buzz", "cyou", "cfd", "sbs", "win", "bond", "work", "life", "fun", "info"}
URL = re.compile(r"(?:https?|hxxps?)://[^\s，。；、）)」』\"'<>]+|(?<![@\w.])(?:[a-z0-9-]+\.)+(?:com|cn|net|org|cc|top|xyz|vip|icu|club|shop|site|online|live|buzz|cyou|cfd|sbs|win|bond|work|life|fun|info|me|io|app)(?::\d+)?(?:/[^\s，。；、）)」』\"'<>]*)?", re.I)
TWO = {"com.cn", "net.cn", "org.cn", "gov.cn", "edu.cn", "ac.cn", "com.hk", "co.uk", "co.jp"}


def base(host):
    p = host.split(".")
    n = 3 if ".".join(p[-2:]) in TWO else 2
    return ".".join(p[-n:])


def lookalikes(host):
    """把常见的换字还原回去：0→o，1→l 或 i，rn→m，vv→w，各种组合都试"""
    out = {host}
    for a, b in (("0", "o"), ("1", "l"), ("1", "i"), ("rn", "m"), ("vv", "w")):
        out |= {x.replace(a, b) for x in out}
    return out - {host}


def look(u):
    raw = u if "://" in u else "http://" + u
    raw = re.sub(r"^hxxp", "http", raw, flags=re.I)
    try:
        s = urlsplit(raw)
        host, port = (s.hostname or "").lower().rstrip("."), s.port
    except ValueError:
        return "?", ["网址格式不对"], ""
    bad, b = [], base(host)
    if s.scheme == "http" and "://" in u:
        bad.append("没有加密（http）")
    if "@" in s.netloc:
        bad.append("网址里有 @，真正打开的是 @ 后面的网站")
    if re.fullmatch(r"[\d.]+", host) or ":" in host:
        bad.append("用的是 IP 地址，不是域名")
    if port and port not in (80, 443):
        bad.append(f"用了不常见的端口 {port}")
    if "xn--" in host or any(ord(c) > 127 for c in host):
        bad.append("域名里有非英文字符，可能是用相似字冒充")
    if b in SHORT:
        bad.append("短链接，看不出真正去哪")
    if b.rsplit(".", 1)[-1] in ODD:
        bad.append(f"「.{b.rsplit('.', 1)[-1]}」后缀注册便宜，骗子常用（正规网站也有用的）")
    own = next((n for k, n in KNOWN.items() if host == k or host.endswith("." + k)), "")
    official = own or ("政府网站" if host.endswith(".gov.cn") or host == "gov.cn" else "")
    if not official:
        like = next((n for r in lookalikes(host) for k, n in KNOWN.items() if r == k or r.endswith("." + k)), "")
        if like:
            bad.append(f"长得像{like}的域名，但不是（有字符被换过）")
        parts = re.split(r"[.-]", host)
        for k, n in BRAND.items():
            if k in parts or (len(k) >= 5 and k in host):
                bad.append(f"名字里带「{k}」，但域名不是{n}的")
                break
    if host.count(".") >= 4:
        bad.append("域名层级很多，只看最后的「" + b + "」")
    if re.search(r"\.(apk|exe|ipa|mobileconfig|dmg|msi)$", unquote(s.path), re.I):
        bad.append("直接下载安装包")
    return host, bad, official


def read(a):
    if a.file:
        return hk.read_text(hk.need_file(a.file, ".txt", ".md", ".docx"))
    if a.text:
        return " ".join(a.text)
    raise hk.UserError("给一段文字，或者 --file 聊天记录.txt")


def urgent(paid):
    L = ["## 先做这几件", ""]
    if paid:
        L += ["1. **马上拨 110**，或者去最近的派出所，说清楚转账时间、金额、对方账号。越早越可能止付。", "2. **打你付款那家银行、支付平台的官方客服**，说被骗了，要求止付、挂失。号码看银行卡背面或者官方 App。",
              "3. 不再转任何钱。对方说交「解冻费」「保证金」才能拿回来，是接着骗；说能帮你「追回」的也是。", "4. 留证据：聊天记录、转账记录、对方账号、网址、App，截图，不删除。", "5. 给过验证码、密码，装过对方的软件，开过屏幕共享的：断网、换一部手机改密码，卸载前先截图。"]
    else:
        L += ["1. 先不转账、不给验证码、不共享屏幕、不装对方给的软件。", "2. 挂断，自己打开官方 App 或拨官方电话核实，不用对方给的号码和链接。", "3. 跟家人说一声。拿不准的，拨 110 或者到派出所问。", "4. 96110 是全国反诈预警劝阻电话，它打来的要接。"]
    return L


def cmd_scan(a):
    t = read(a)
    low = re.sub(r"\s+", "", t.lower())
    hits = [(k, [w for w in ws if w in low], why, do) for k, ws, why, do in KINDS]
    hits = sorted((h for h in hits if h[1]), key=lambda h: -len(h[1]))
    paid = a.paid or bool(PAID.search(NOTYET.sub("", low)))
    L = [*urgent(paid), ""]
    # 平常的词单独出现不算；同时在要钱、要转账、要贷款的，就算
    weak = [h for h in hits if all(w in COMMON for w in h[1])] if not ASK.search(low) else []
    hits = [h for h in hits if h not in weak]
    if hits:
        L += ["## 和这些常见骗术的话术像", ""]
        for k, w, why, do in hits[:4]:
            L.append(f"- **{k}**（出现了：{'、'.join(w[:6])}）：{why}。→ {do}")
        L.append("")
    if weak:
        L += ["## 出现了这些词，平常聊天也会有，看是谁说的、要你做什么", ""]
        L += [f"- {'、'.join(w[:4])}（{k}里常见）" for k, w, _, _ in weak] + [""]
    dg = [w for w in DANGER if w in low]
    if dg:
        L += ["## 要留神的词", "", "- " + "、".join(dg), ""]
    us = list(dict.fromkeys(m[0].rstrip(".,;") for m in URL.finditer(t)))
    if us:
        L += ["## 链接（只看了网址，没有打开）", ""]
        for u in us[:20]:
            host, bad, off = look(u)
            L.append(f"- {host}：" + ("；".join(bad) if bad else "网址上没看出问题") + (f"（域名属于{off}）" if off else "（不在本技能的常用网站表里）"))
        L.append("")
    if not hits and not weak and not us:
        L += ["没有对上常见的话术，也没有链接。", ""]
    L.append("这只是比对话术和网址，不能判断对方是不是骗子；**没对上不等于安全**。")
    md = "\n".join(L)
    print(md)
    if a.out:
        out = hk.new_path(Path(a.out).expanduser())
        out.write_text("# 防骗自查\n\n" + md + "\n", encoding="utf-8")
        print(f"\n已写：{out}")


def cmd_url(a):
    for u in a.url:
        host, bad, off = look(u)
        print(f"{host}：" + ("；".join(bad) if bad else "网址上没看出问题") + (f"（域名属于{off}）" if off else "（不在本技能的常用网站表里）"))
    print("只看了网址，没有打开。没看出问题不等于安全。")


def cmd_kinds(a):
    for k, ws, why, do in KINDS:
        print(f"【{k}】{why}\n  常见说法：{'、'.join(ws[:6])}\n  怎么办：{do}\n")


def cmd_evidence(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path("报案材料清单.md"))
    out.write_text("""# 报案材料清单

> 先打 110，材料可以边整理边补。只写自己知道的，不知道的写「不清楚」。

| 项目 | 内容 |
|---|---|
| 我的姓名、电话 | 【本人到派出所再填，不用发给 AI】 |
| 怎么认识对方的（平台、时间） | 【待填】 |
| 对方的账号、昵称、电话 | 【待填】 |
| 对方给的网址、App 名 | 【待填】 |
| 对方怎么说的（按时间写几句） | 【待填】 |

## 转账记录（一笔一行）

| 时间（到分钟） | 金额 | 我用的银行 / 支付方式 | 对方户名、账号 | 流水号 |
|---|---|---|---|---|
| 【待填】 | 【待填】 | 【待填】 | 【待填】 | 【待填】 |

## 要带的

- 身份证
- 转账用的银行卡、银行流水（可以到网点或 App 里打）
- 聊天记录、通话记录、短信、网页、App 的截图，手机本身（不要删记录，不要恢复出厂）
- 快递单、合同等
""", encoding="utf-8")
    print(f"已写：{out}")


def main(argv=None):
    p = argparse.ArgumentParser(prog="fraud.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("scan", help="比对话术和链接"); c.add_argument("text", nargs="*"); c.add_argument("--file"); c.add_argument("--paid", action="store_true"); c.add_argument("--out")
    c = s.add_parser("url", help="只看网址"); c.add_argument("url", nargs="+")
    s.add_parser("kinds", help="常见骗术")
    c = s.add_parser("evidence", help="报案材料清单"); c.add_argument("--out")
    return hk.run(p, {"scan": cmd_scan, "url": cmd_url, "kinds": cmd_kinds, "evidence": cmd_evidence}, argv)


if __name__ == "__main__":
    sys.exit(main())
