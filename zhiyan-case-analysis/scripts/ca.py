"""案件分析（法律关系分析法）：把案情要素整理成法律关系图、争议焦点、举证责任和证据清单，
出 Excel 分析表和 Word 报告。内置买卖、借款、租赁、劳动、服务、侵权六类关系的通用要件和
取证框架，不替代具体法条检索。全部本机运行，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

DISCLAIM = ("本报告是对用户提供案情要素的整理和证据清单，不是律师意见或法律意见书；"
            "内置规则表是通用分析框架，不替代具体法条检索；法律、司法解释以现行有效文本为准；"
            "诉讼时效、管辖、主体资格和胜诉可能需结合完整材料由执业律师核实。")

WEAK_TYPES = ("证人证言", "口头", "口头说明", "复印件", "传来证据", "当事人陈述")
GAP_DAYS = 180          # 时间线相邻节点超过半年算断点
MAX_AMOUNT = 1e12       # 单个金额超过 1 万亿基本是单位写错

# ---------- 内置规则表（通用框架，不替代法条检索） ----------

RELATIONS = {
    "买卖": {
        "aliases": ("买卖", "购销", "供货", "采购", "销售"),
        "elements": (
            "合同成立：双方就标的、数量、价款达成一致（书面合同、订单、对账单均可证明）",
            "合同有效：当事人适格、意思表示真实、不违反强制性规定",
            "履行：卖方交付货物并转移所有权，买方按约支付价款",
            "对价：货物与价款互为对价，关注数量、质量、价格和检验期限",
            "违约：逾期付款、拒收、质量不符等，注意异议期和检验期",
        ),
        "proof": (
            {"name": "买卖合同/订单", "kw": ("买卖合同", "购销合同", "供货合同", "采购合同", "订单", "购销"),
             "advice": "补书面合同、订单或报价确认；没有书面合同的，用送货单、对账单、微信下单记录相互印证"},
            {"name": "交付凭证（送货单/签收单）", "kw": ("送货", "签收", "收货", "交付", "物流", "出库", "验收"),
             "advice": "补送货单、签收单、物流面单；让对方盖章签收或在微信里确认收货"},
            {"name": "对账/结算凭证", "kw": ("对账", "结算", "发票", "欠条", "确认欠款"),
             "advice": "补双方盖章的对账单、发票及抵扣记录；没有对账单的，用付款流水倒推欠款"},
            {"name": "付款凭证（银行流水）", "kw": ("流水", "转账", "付款", "收款", "回单", "汇款"),
             "advice": "调取银行流水和回单，标出已付、未付金额；现金支付的要收据和见证人"},
            {"name": "催收记录", "kw": ("催", "函", "聊天", "微信", "邮件", "短信", "通知"),
             "advice": "补催款函（EMS 回执）、微信/邮件催收记录，证明主张权利和诉讼时效中断"},
        ),
    },
    "借款": {
        "aliases": ("借款", "借贷", "民间借贷", "出借"),
        "elements": (
            "借款合意：借条、借款合同或聊天记录能看出借谁、借多少、什么时候还",
            "款项实际交付：转账、现金收条或其他交付凭证",
            "利息与期限：约定利率、还款日；自然人之间没约定利息的，一般按无息处理（需核实）",
            "还款与逾期：已还本金利息、逾期利息和违约责任",
        ),
        "proof": (
            {"name": "借款合同/借条", "kw": ("借条", "借款合同", "借款协议", "欠条", "借款"),
             "advice": "补借条或借款合同，写清出借人、借款人、金额、期限、利息"},
            {"name": "款项交付凭证", "kw": ("流水", "转账", "回单", "汇款", "支付", "收款"),
             "advice": "调取转账流水/回单；现金交付的补收条、取现记录和见证人"},
            {"name": "利息/期限约定", "kw": ("利息", "利率", "期限", "还款日", "逾期"),
             "advice": "补利息和还款期限的书面约定；自然人之间没约定利息的，按无息处理（需核实）"},
            {"name": "催收记录", "kw": ("催", "函", "聊天", "微信", "短信", "邮件"),
             "advice": "补催收函、聊天记录，证明催告和诉讼时效中断"},
            {"name": "还款记录", "kw": ("还款", "已还", "结清", "归还"),
             "advice": "整理还款流水，算清已还本金和利息，避免重复主张"},
        ),
    },
    "租赁": {
        "aliases": ("租赁", "出租", "承租"),
        "elements": (
            "租赁合同：租赁物、期限、租金、用途、押金和维修责任",
            "交付使用：房屋/场地/设备已交付并正常使用",
            "租金与押金：租金标准、支付周期、欠租金额、押金退还条件",
            "解除与返还：解除事由、通知、腾退交接和费用结清",
        ),
        "proof": (
            {"name": "租赁合同", "kw": ("租赁合同", "租赁协议", "租约", "租赁"),
             "advice": "补租赁合同；没有书面合同的，用租金流水、交接单、聊天记录证明租赁关系"},
            {"name": "交付凭证", "kw": ("交付", "交接", "验收", "钥匙", "进场", "入住"),
             "advice": "补房屋/场地交接单、钥匙签收、进场记录"},
            {"name": "租金支付凭证", "kw": ("流水", "转账", "租金", "收据", "收款"),
             "advice": "整理租金支付流水和收据，标出欠租期间和金额"},
            {"name": "押金凭证", "kw": ("押金", "保证金", "收据"),
             "advice": "补押金收据或转账备注，明确押金性质和退还条件"},
            {"name": "解除/退租交接", "kw": ("解除", "退租", "腾退", "交接", "通知", "返还"),
             "advice": "补解除通知、退租交接单、水电物业结清单"},
        ),
    },
    "劳动": {
        "aliases": ("劳动", "聘用", "用工", "雇佣"),
        "elements": (
            "劳动关系：用工事实、从属性（考勤、管理、工资发放）",
            "工资标准与支付：约定工资、实发工资、欠发月份和金额",
            "工时与加班：标准工时/综合工时、加班审批和加班费计算",
            "解除/终止：解除理由、程序、经济补偿或赔偿金",
            "社保：参保期间、缴费基数和未缴、断缴情况",
        ),
        "proof": (
            {"name": "劳动合同", "kw": ("劳动合同", "聘用合同", "入职", "用工", "协议"),
             "advice": "补劳动合同；没有合同的，用工牌、考勤、工资流水、工作群证明事实劳动关系"},
            {"name": "工资支付记录", "kw": ("工资", "流水", "转账", "薪资", "发放", "工资条"),
             "advice": "调取工资流水、工资条，标出欠发月份和金额"},
            {"name": "考勤/加班记录", "kw": ("考勤", "打卡", "加班", "排班", "工时"),
             "advice": "补考勤记录、加班审批、排班表；这类证据多由单位掌握，可申请仲裁委调取"},
            {"name": "解除/终止通知", "kw": ("解除", "辞退", "离职", "终止", "通知", "开除"),
             "advice": "补解除通知书、离职证明、沟通记录；单位解除的，要求单位说明理由"},
            {"name": "社保缴纳记录", "kw": ("社保", "公积金", "参保", "缴费"),
             "advice": "打社保参保缴费明细，证明劳动关系存续期间"},
            {"name": "工作沟通记录", "kw": ("微信", "聊天", "邮件", "工作群", "安排", "汇报"),
             "advice": "保存工作安排、汇报、请假等聊天记录，注意保留原始载体"},
        ),
    },
    "服务": {
        "aliases": ("服务", "委托"),
        "elements": (
            "服务合同/委托关系：服务范围、标准、期限和报酬",
            "服务内容与标准：做到了什么程度、是否符合约定",
            "成果交付与验收：交付物、验收记录、对方确认",
            "报酬支付：付款条件、已付未付、发票",
        ),
        "proof": (
            {"name": "服务合同", "kw": ("服务合同", "委托合同", "服务协议", "委托协议", "服务"),
             "advice": "补服务合同/委托协议，写清服务范围、标准、期限和报酬"},
            {"name": "成果/验收凭证", "kw": ("成果", "验收", "交付", "报告", "确认", "完成"),
             "advice": "补成果交付记录、验收单、确认邮件；微信确认也可"},
            {"name": "付款凭证", "kw": ("流水", "转账", "付款", "发票", "收款"),
             "advice": "整理付款流水和发票，标出已付、未付"},
            {"name": "沟通/整改记录", "kw": ("聊天", "微信", "邮件", "沟通", "整改", "通知", "催告"),
             "advice": "补沟通记录、整改通知、催告函，证明对方知情和违约"},
            {"name": "违约/损失凭证", "kw": ("违约", "损失", "赔偿", "鉴定", "费用"),
             "advice": "补损失凭证（维修、重做、另行委托费用）和违约事实证据"},
        ),
    },
    "侵权": {
        "aliases": ("侵权", "人身损害", "财产损害", "交通事故", "产品责任"),
        "elements": (
            "加害行为：谁在什么时间、地点实施了什么行为",
            "损害后果：人身伤害、财产损失或精神损害，金额和凭证",
            "因果关系：行为与损害之间的因果链条",
            "过错：故意或过失；过错推定、无过错责任等特殊情形另论（需核实）",
        ),
        "proof": (
            {"name": "侵权事实证据", "kw": ("照片", "视频", "现场", "监控", "记录", "录音"),
             "advice": "补现场照片/视频、监控、录音，注意保留原始文件和时间信息"},
            {"name": "损失凭证", "kw": ("损失", "发票", "票据", "维修", "医疗", "鉴定", "费用"),
             "advice": "补维修/医疗票据、费用清单、鉴定意见，算清直接和间接损失"},
            {"name": "因果关系材料", "kw": ("鉴定", "因果", "检测", "报告", "认定"),
             "advice": "补鉴定意见、检测报告；没有鉴定的，用时间顺序和专家说明佐证"},
            {"name": "对方过错证据", "kw": ("过错", "责任", "认定", "处罚", "报警", "违规"),
             "advice": "补事故认定书、行政处罚决定、报警回执等认定过错的材料"},
            {"name": "报警/立案材料", "kw": ("报警", "立案", "回执", "公安", "接警"),
             "advice": "补报警回执、受案回执、询问笔录"},
        ),
    },
}

GENERIC = {
    "elements": (
        "先确认关系性质：合同、侵权、不当得利还是其他",
        "找出约定或法定的权利义务依据",
        "梳理履行、违约和损害事实",
        "确定请求权基础和主张对象",
    ),
    "proof": (
        {"name": "基础约定凭证", "kw": ("合同", "协议", "约定", "订单", "承诺"),
         "advice": "补合同、协议、订单或书面承诺；没有书面的，用聊天记录、录音、履行行为证明"},
        {"name": "履行凭证", "kw": ("交付", "履行", "签收", "验收", "完成", "发货"),
         "advice": "补交付、验收、履行记录"},
        {"name": "付款/结算凭证", "kw": ("流水", "转账", "付款", "收款", "回单", "结算", "发票"),
         "advice": "调取付款流水、回单、对账单"},
        {"name": "沟通/催告记录", "kw": ("聊天", "微信", "邮件", "催", "函", "通知", "沟通"),
         "advice": "补催告函、聊天记录、邮件，证明主张权利和时效中断"},
        {"name": "违约/损失凭证", "kw": ("违约", "损失", "赔偿", "欠费", "逾期", "欠款"),
         "advice": "补违约事实和损失凭证"},
    ),
}

PTYPE_CHECKS = {
    "公司": (
        "营业执照在有效期内、经营状态正常（是否注销、吊销、经营异常）",
        "核对统一社会信用代码与合同盖章是否一致",
        "签约人有法定代表人或授权委托手续",
        "经营范围是否涵盖涉案业务",
    ),
    "自然人": (
        "核对身份证件与本人签字、手印",
        "确认具有完全民事行为能力",
        "本人或合法授权代理人签约",
        "涉及夫妻共同债务的，核对婚姻关系",
    ),
    "未填": (
        "确认是自然人还是公司/其他组织",
        "补营业执照或身份证件",
        "核对签约主体与实际履行主体是否一致",
    ),
}

# ---------- 表头识别 ----------

ALIAS = {
    "seq": ("序号", "编号", "no"),
    "party": ("当事人", "主体", "姓名", "公司名称", "名称"),
    "ptype": ("主体类型", "主体性质", "当事人类型"),
    "counter": ("相对方", "对方当事人", "对方", "对手方", "相对人"),
    "relation": ("关系类型", "法律关系", "关系", "合同类型"),
    "subject": ("标的", "标的物", "合同标的", "事项"),
    "amount": ("金额", "标的额", "价款", "数额"),
    "date": ("日期", "时间", "发生日期", "时间点"),
    "event": ("事件", "事实", "经过", "事项经过"),
    "claim": ("诉求", "诉讼请求", "请求", "主张"),
    "ev_name": ("证据名称", "证据", "现有证据"),
    "ev_type": ("证据类型", "证据形式", "形式"),
    "ev_purpose": ("证明目的", "证明事项", "证明内容", "拟证明"),
    "note": ("备注", "说明"),
}
CONTENT_KEYS = ("relation", "claim", "ev_name", "date", "event")


def norm_header(s):
    s = str(s or "")
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return re.sub(r"[\s　:：*]+", "", s).lower()


def match_header(c):
    """先精确匹配，再按最长别名前缀匹配，避免「证据」抢走「证据类型」。"""
    c = norm_header(c)
    if not c:
        return None
    for key, names in ALIAS.items():
        if c in names:
            return key
    best, best_len = None, 0
    for key, names in ALIAS.items():
        for n in names:
            if (c.startswith(n) or n.startswith(c)) and len(n) > best_len:
                best, best_len = key, len(n)
    return best


def detect_header(rows):
    best = None
    for i, r in enumerate(rows[:12]):
        cols = {}
        for j, v in enumerate(r):
            key = match_header(v)
            if key and key not in cols:
                cols[key] = j
        score = len(cols)
        if score >= 3 and ("party" in cols or any(k in cols for k in CONTENT_KEYS)):
            if best is None or score > best[0]:
                best = (score, i, cols)
    return best


def read_table(f):
    """返回 (rows, header_row, cols, sheet)。rows 是表头以下的原始行，保留 Excel 行号。"""
    if f.suffix.lower() == ".csv":
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                pass
        if text is None:
            raise hk.UserError(f"读不了 {f.name}：编码不是 UTF-8 或 GB18030")
        rows = [list(r) for r in csv.reader(text.splitlines())]
        hit = detect_header(rows)
        if not hit:
            raise hk.UserError(f"{f.name} 里没认出表头：至少要有「当事人」，以及「关系/诉求/证据/日期」中的一列")
        _, hi, cols = hit
        body = [(i + 1, r) for i, r in enumerate(rows) if i > hi]
        return body, hi + 1, cols, "CSV"

    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx 和 .csv")
    best = None
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        hit = detect_header(rows)
        if hit and (best is None or hit[0] > best[0]):
            best = (hit[0], ws.title, rows, hit[1], hit[2])
    wb.close()
    if not best:
        raise hk.UserError(f"{f.name} 里没认出表头：至少要有「当事人」，以及「关系/诉求/证据/日期」中的一列")
    _, sheet, rows, hi, cols = best
    body = [(i + 1, r) for i, r in enumerate(rows) if i > hi]
    return body, hi + 1, cols, sheet


# ---------- 解析 ----------

def clean_name(v):
    s = str(v or "").strip().strip("　")
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)
    return re.sub(r"^[「『“\"']+|[」』”\"']+$", "", s)


def norm_ptype(v):
    s = re.sub(r"[\s　]", "", str(v or ""))
    if not s:
        return ""
    if any(k in s for k in ("自然人", "个人", "公民", "身份证")):
        return "自然人"
    if any(k in s for k in ("公司", "企业", "单位", "组织", "合伙", "个体", "法人")):
        return "公司"
    return s


def parse_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        # Excel 序列号日期（1900 基准）
        if 20000 <= float(v) <= 80000:
            base = dt.date(1899, 12, 30)
            return base + dt.timedelta(days=int(v))
        return None
    s = str(v).strip()
    s = re.sub(r"[年月/.]", "-", s).replace("日", "")
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.match(r"^(\d{4})(\d{2})(\d{2})$", s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def parse_amount(v):
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "")
    s = s.replace(" ", "").replace("　", "")
    if s in ("", "-", "—", "–", "无"):
        return None
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return None
    n = float(m.group())
    if "亿" in s:
        n *= 100000000
    elif "万" in s:
        n *= 10000
    return n


def split_parties(s):
    parts = re.split(r"\s*(?:—|–|-|~|～|、|/|\||与|和|及|VS|vs)\s*", s)
    parts = [p.strip() for p in parts if p.strip()]
    if len(parts) == 2 and all(len(p) <= 30 for p in parts):
        return parts[0], parts[1]
    return None


def relation_type(raw):
    t = re.sub(r"[\s　]", "", str(raw or ""))
    if not t:
        return "", False
    for name, spec in RELATIONS.items():
        if any(a in t for a in spec["aliases"]):
            return name, True
    return "未识别", False


def add_years(d, n):
    try:
        return d.replace(year=d.year + n)
    except ValueError:
        return d.replace(year=d.year + n, day=28)


def fmt_money(v):
    return "—" if v is None else f"{v:,.0f}"


def fmt_date(d):
    return d.strftime("%Y-%m-%d") if d else "—"


def relation_label(r):
    if r.get("known"):
        return r["type"]
    return f"未识别（原填：{r['raw']}）" if r.get("raw") else "未识别"


# ---------- 构建案件 ----------

def build_case(f):
    body, header_row, cols, sheet = read_table(f)
    if not any(k in cols for k in CONTENT_KEYS):
        raise hk.UserError(f"{f.name} 里没认出内容列：要有「关系/诉求/证据/日期」中的至少一列")
    if "party" not in cols:
        raise hk.UserError(f"{f.name} 里没认出「当事人」列；表头写「当事人」就行，括号里的说明会自动忽略")

    issues = []

    def add(level, msg, row=None):
        issues.append({"level": level, "msg": msg, "row": row})

    def cell(row, key):
        j = cols.get(key)
        return row[j] if j is not None and j < len(row) else None

    data = [(rn, r) for rn, r in body if any(v not in (None, "") for v in r)]
    if not data:
        raise hk.UserError(f"{f.name} 表头下面没有数据；先用 sample 造一份示例看看格式")

    parties, order = {}, []

    def reg(name, ptype, row):
        name = clean_name(name)
        if not name:
            return None
        if name not in parties:
            parties[name] = {"name": name, "type": "", "row": row}
            order.append(name)
        p = parties[name]
        t = norm_ptype(ptype)
        if t:
            if p["type"] and p["type"] != t:
                add("提醒", f"「{name}」主体类型前后不一致（{p['type']} / {t}），按第一次填的算，请核对", row)
            else:
                p["type"] = t
        return p

    relations, timeline, claims, evidence = [], [], [], []

    for rn, row in data:
        party = clean_name(cell(row, "party"))
        ptype = cell(row, "ptype")
        counter = clean_name(cell(row, "counter"))
        rel_raw = cell(row, "relation")
        subject = clean_name(cell(row, "subject"))
        amount_raw = cell(row, "amount")
        date_raw = cell(row, "date")
        event = clean_name(cell(row, "event"))
        claim = clean_name(cell(row, "claim"))
        ev_name = clean_name(cell(row, "ev_name"))
        ev_type = clean_name(cell(row, "ev_type"))
        ev_purpose = clean_name(cell(row, "ev_purpose"))
        note = clean_name(cell(row, "note"))

        if party:
            reg(party, ptype, rn)
        if counter:
            reg(counter, None, rn)

        # 法律关系
        if rel_raw not in (None, ""):
            a, b = party, counter
            if not b and a:
                sp = split_parties(a)
                if sp:
                    a, b = sp
                    reg(a, ptype, rn)
            if not a:
                add("错误", "这一行写了关系类型，但没写当事人", rn)
            else:
                rtype, known = relation_type(rel_raw)
                amount = parse_amount(amount_raw)
                if amount is not None and amount < 0:
                    add("错误", f"金额不能是负数（{amount_raw}）", rn)
                    amount = None
                elif isinstance(amount_raw, str) and amount_raw.strip() and amount is None:
                    add("提醒", f"金额「{amount_raw}」不是数字，按未填处理", rn)
                elif amount is not None and amount > MAX_AMOUNT:
                    add("提醒", f"金额 {amount_raw} 过大，像单位写错（万元要写成 480000 或 48万）", rn)
                if not b:
                    add("提醒", f"「{a}」的关系「{rel_raw}」没写相对方，按单方列示；补「相对方」才能画关系图", rn)
                if not known:
                    add("提醒", f"关系类型「{rel_raw}」认不出；内置只认 {('、'.join(RELATIONS))}，先按通用要件分析", rn)
                relations.append({"a": a, "b": b, "raw": str(rel_raw).strip(), "type": rtype,
                                  "known": known, "subject": subject or note, "amount": amount,
                                  "row": rn, "note": note})

        # 时间线
        if date_raw not in (None, "") or event:
            d = parse_date(date_raw)
            if date_raw not in (None, "") and d is None:
                add("提醒", f"日期「{date_raw}」认不出，按无日期处理（支持 2024-03-01、2024/3/1、2024年3月1日）", rn)
            if d is None and event:
                add("提醒", f"事件「{event[:18]}」没写可识别的日期，时间线里排在最后", rn)
            timeline.append({"date": d, "event": event or "（未写事件）", "row": rn,
                             "raw_date": str(date_raw or "").strip()})

        # 诉求
        if claim:
            claimant = party
            if not claimant:
                for n in order:
                    if n in claim:
                        claimant = n
                        break
            respondent = ""
            m = re.search(r"(?:要求|请求|主张|诉请|请)(.{1,20}?)(?:支付|返还|赔偿|承担|履行|交付|退还|"
                          r"偿还|补发|补缴|继续|解除|确认|办理|停止|排除|消除|恢复)", claim)
            if m:
                cand = m.group(1).strip("，,。；;：: ")
                for n in order:
                    if n != claimant and (n in cand or cand in n):
                        respondent = n
                        break
                if not respondent and 1 <= len(cand) <= 20 and not re.search(r"[，,。；;]", cand):
                    respondent = cand
            if not respondent:
                for n in order:
                    if n != claimant and n in claim:
                        respondent = n
                        break
            amt = None
            nums = re.findall(r"(\d[\d,]*(?:\.\d+)?)\s*(万元|万|元)?", claim)
            if nums:
                n, unit = nums[-1]
                try:
                    amt = float(n.replace(",", "")) * (10000 if unit in ("万", "万元") else 1)
                except ValueError:
                    amt = None
            if not respondent:
                add("提醒", f"诉求「{claim[:24]}」没看出向谁主张，焦点里标「相对方待明确」", rn)
            claims.append({"claimant": claimant or "（未写主张方）", "respondent": respondent,
                           "text": claim, "amount": amt, "row": rn})

        # 证据
        if ev_name:
            if not ev_purpose:
                add("提醒", f"证据「{ev_name}」没写证明目的；分析时这条只能算「不足」", rn)
            evidence.append({"name": ev_name, "type": ev_type, "purpose": ev_purpose,
                             "party": party, "row": rn})

    for n in order:
        p = parties[n]
        if not p["type"] and re.search(r"(公司|集团|厂|店|中心|事务所|合作社|研究院|学校|医院)$", n):
            p["type"] = "公司"
            p["inferred"] = True

    if not parties:
        raise hk.UserError(f"{f.name} 里没读到任何当事人")
    if not (relations or timeline or claims or evidence):
        raise hk.UserError(f"{f.name} 里只有当事人，没有关系/时间线/诉求/证据，没法分析")

    dated = [t for t in timeline if t["date"]]
    for i in range(1, len(dated)):
        if dated[i]["date"] < dated[i - 1]["date"]:
            add("提醒", f"时间线日期乱序：{fmt_date(dated[i]['date'])} 排在上一行 "
                        f"{fmt_date(dated[i - 1]['date'])} 之后（analyze 会按日期重排）", dated[i]["row"])

    for key, msg in (("relation", "没有「关系类型」列：只能按通用要件分析，建议补上"),
                     ("subject", "没有「标的」列：法律关系里的标的会空着"),
                     ("amount", "没有「金额」列：算不了标的额，建议补上"),
                     ("date", "没有「日期」列：排不了时间线，也算不了时效"),
                     ("event", "没有「事件」列：时间线只剩日期"),
                     ("claim", "没有「诉求」列：拆不出争议焦点，只能按关系列通用要件"),
                     ("ev_name", "没有「证据」列：证据清单会全部标「缺」"),
                     ("ev_purpose", "没有「证明目的」列：现有证据只能算「不足」")):
        if key not in cols:
            add("提醒", msg)
    if "relation" in cols and not relations:
        add("提醒", "「关系类型」列里一条都没填：法律关系图会是空的")
    if "claim" in cols and not claims:
        add("提醒", "「诉求」列里一条都没填：拆不出争议焦点，只能按关系要件代替")
    if "ev_name" in cols and not evidence:
        add("提醒", "「证据」列里一条都没填：证据清单会全部标「缺」")

    return {"file": f.name, "sheet": sheet, "header_row": header_row, "cols": cols,
            "parties": [parties[n] for n in order], "relations": relations,
            "timeline": timeline, "claims": claims, "evidence": evidence, "issues": issues}


# ---------- 分析 ----------

def party_checkpoints(p):
    t = p["type"] if p["type"] in PTYPE_CHECKS else "未填"
    checks = list(PTYPE_CHECKS[t])
    if p.get("inferred"):
        checks.insert(0, "主体类型没填，按名称推断为公司，需核实营业执照")
    return "；".join(checks)


def find_relation(relations, a, b):
    if a and b:
        for r in relations:
            if {r["a"], r["b"]} == {a, b}:
                return r
        for r in relations:
            if not r["b"] and r["a"] == a:
                return r
        return None
    for r in relations:
        if a and a in (r["a"], r["b"]):
            return r
        if b and b in (r["a"], r["b"]):
            return r
    return None


def burden_of(rtype, text, claimant):
    if rtype == "劳动" and any(k in text for k in ("工资", "加班", "解除", "辞退", "离职", "社保",
                                                   "工伤", "经济补偿", "考勤")):
        return ("举证责任倒置（用人单位）",
                "劳动争议中，与争议事项有关的证据属于用人单位掌握管理的，用人单位应当提供"
                "（《劳动争议调解仲裁法》第六条）；工资支付、考勤、解除理由等主要由用人单位举证。")
    if rtype == "侵权" and any(k in text for k in ("环境污染", "产品", "高度危险", "医疗", "饲养动物")):
        return ("部分倒置（需核实具体情形）",
                "环境污染、产品责任、高度危险等特殊侵权存在过错推定或无过错责任，"
                "具体举证分配需按案由核实，不一律适用谁主张谁举证。")
    return (f"谁主张谁举证（主张方：{claimant}）",
            "主张权利的一方对权利成立、对方违约或侵权、损害金额承担举证责任；"
            "对方对反驳事实（已履行、已付款、时效届满等）承担举证责任。")


def build_focuses(case, relations):
    focuses = []
    if case["claims"]:
        for i, c in enumerate(case["claims"], 1):
            rel = find_relation(relations, c["claimant"], c["respondent"])
            rtype = rel["type"] if rel else "未识别"
            spec = RELATIONS.get(rtype, GENERIC)
            burden, note = burden_of(rtype, c["text"], c["claimant"])
            focuses.append({"index": i - 1, "no": i, "claimant": c["claimant"],
                            "respondent": c["respondent"], "text": c["text"],
                            "amount": c["amount"], "rtype": rtype, "known": rtype in RELATIONS,
                            "proof": spec["proof"], "burden": burden, "burden_note": note,
                            "items": [], "status": "缺", "cov": 0, "ins": 0, "miss": 0,
                            "source": "claim"})
    elif relations:
        for i, r in enumerate(relations, 1):
            spec = RELATIONS.get(r["type"], GENERIC)
            focuses.append({"index": i - 1, "no": i, "claimant": r["a"], "respondent": r["b"],
                            "text": f"（未写诉求）按{r['type']}关系梳理权利义务和履行情况",
                            "amount": r["amount"], "rtype": r["type"], "known": r["known"],
                            "proof": spec["proof"],
                            "burden": "谁主张谁举证（主张方）",
                            "burden_note": "没有写诉求，先按关系要件列证据；补齐诉求后再分配举证责任。",
                            "items": [], "status": "缺", "cov": 0, "ins": 0, "miss": 0,
                            "source": "relation"})
    else:
        focuses.append({"index": 0, "no": 1, "claimant": "（未写）", "respondent": "（未写）",
                        "text": "（未写诉求）按通用要件梳理案情", "amount": None,
                        "rtype": "未识别", "known": False, "proof": GENERIC["proof"],
                        "burden": "谁主张谁举证（主张方）",
                        "burden_note": "没有诉求和关系，先补事实和主张。",
                        "items": [], "status": "缺", "cov": 0, "ins": 0, "miss": 0,
                        "source": "none"})
    return focuses


def assign_evidence(case, focuses):
    for e in case["evidence"]:
        text = f"{e['name']} {e['type']} {e['purpose']}"
        e["text"] = text
        best = None
        for f in focuses:
            hit = [it["name"] for it in f["proof"] if any(kw in text for kw in it["kw"])]
            w = 2 if f["rtype"] in RELATIONS else 1
            score = len(hit) * w
            if best is None or score > best[0]:
                best = (score, f["index"], hit)
        if best and best[0] > 0:
            e["focus"] = best[1]
            e["items"] = best[2]
        else:
            e["focus"] = None
            e["items"] = []


def coverage(case, focuses):
    for f in focuses:
        rows = []
        for it in f["proof"]:
            evs = [e for e in case["evidence"] if e["focus"] == f["index"] and it["name"] in e["items"]]
            strong = [e for e in evs if e["purpose"] and not any(w in e["type"] for w in WEAK_TYPES)]
            if not evs:
                status, advice = "缺", it["advice"]
            elif strong:
                status, advice = "已覆盖", ""
            else:
                status = "不足"
                if any(not e["purpose"] for e in evs):
                    advice = f"现有证据没写证明目的，补写它具体证明哪一项事实；{it['advice']}"
                else:
                    advice = f"现有证据是证人证言/复印件等，证明力弱，补书证或原始载体；{it['advice']}"
            rows.append({"item": it["name"], "evs": evs, "status": status, "advice": advice})
            if status == "已覆盖":
                f["cov"] += 1
            elif status == "不足":
                f["ins"] += 1
            else:
                f["miss"] += 1
        f["items"] = rows
        total = len(rows)
        f["pct"] = round((f["cov"] + 0.5 * f["ins"]) / total * 100) if total else 0
        if f["pct"] >= 80:
            f["status"] = "已覆盖"
        elif f["pct"] >= 30:
            f["status"] = "不足"
        else:
            f["status"] = "缺"


PRE_FORMATION_OK = ("洽谈", "沟通", "磋商", "报价", "考察", "谈判", "询价", "招标")
FORM_KW = ("签订", "签署", "订立", "成立", "入职", "中标", "委托", "出借", "放款")
LOAN_KW = ("借款", "出借", "放款", "交付借款")
REPAY_KW = ("还款", "偿还", "结清", "归还")


def analyze_timeline(case):
    items = case["timeline"]
    dated = [t for t in items if t["date"]]
    undated = [t for t in items if not t["date"]]
    ordered = sorted(dated, key=lambda x: (x["date"], x["row"]))
    order_issues, gaps, contradictions = [], [], []

    for i in range(1, len(dated)):
        if dated[i]["date"] < dated[i - 1]["date"]:
            order_issues.append((dated[i], dated[i - 1]))
            dated[i]["order_bad"] = True

    for i, t in enumerate(ordered):
        t["gap"] = (t["date"] - ordered[i - 1]["date"]).days if i else None
        marks = []
        if t.get("order_bad"):
            marks.append("原表日期乱序，已按日期重排")
        if t["gap"] is not None and t["gap"] > GAP_DAYS:
            marks.append(f"断点：距上一节点 {t['gap']} 天，需补中间经过")
            gaps.append(t)
        t["marks"] = marks

    forms = [t for t in ordered if any(k in t["event"] for k in FORM_KW)]
    formation = forms[0] if forms else None
    if formation:
        for t in ordered:
            if t is formation or t["date"] >= formation["date"]:
                continue
            if any(k in t["event"] for k in PRE_FORMATION_OK):
                t["marks"].append("签约前磋商，不构成矛盾")
            else:
                t["marks"].append(f"早于关系成立（{fmt_date(formation['date'])}），需核实")
                contradictions.append(f"{fmt_date(t['date'])}「{t['event']}」早于关系成立")

    loans = [t for t in ordered if any(k in t["event"] for k in LOAN_KW)]
    if loans:
        first_loan = loans[0]
        for t in ordered:
            if t["date"] < first_loan["date"] and any(k in t["event"] for k in REPAY_KW):
                t["marks"].append(f"还款早于借款（借款始 {fmt_date(first_loan['date'])}），需核实")
                contradictions.append(f"{fmt_date(t['date'])}「{t['event']}」早于借款发生")

    return {"ordered": ordered, "undated": undated, "order_issues": order_issues,
            "gaps": gaps, "contradictions": contradictions, "formation": formation,
            "first": ordered[0]["date"] if ordered else None,
            "last": ordered[-1]["date"] if ordered else None}


def limitation_of(tinfo):
    if not tinfo["ordered"]:
        return {"base": None, "deadline": None,
                "text": "时间线没有可用日期，算不了诉讼时效；补合同签订、履行、到期和催告日期"}
    cands = [t for t in tinfo["ordered"]
             if any(k in t["event"] for k in ("到期", "逾期", "违约", "拒绝", "催告", "催款", "解除", "欠款"))]
    base = cands[-1] if cands else tinfo["ordered"][-1]
    deadline = add_years(base["date"], 3)
    src = "最后催告/权利受侵害事件" if cands else "时间线最后事件"
    return {"base": base, "deadline": deadline,
            "text": f"按{src} {fmt_date(base['date'])} 起算，普通诉讼时效 3 年约至 "
                    f"{fmt_date(deadline)}（需核实起算点和中断、中止情形）"}


def risk_items(case, focuses, tinfo, lim):
    risks = []
    covered = [f for f in focuses if f["status"] == "已覆盖"]
    weak = [f for f in focuses if f["status"] != "已覆盖"]
    for f in covered:
        risks.append({"kind": "胜诉要点",
                      "text": f"焦点 {f['no']}（{f['claimant']} → {f['respondent'] or '待明确'}）："
                              f"核心要件均有证据支撑（{f['cov']}/{len(f['items'])} 项已覆盖）",
                      "advice": "继续固定原件和原始载体，开庭前做证据目录和质证预案"})
    for f in weak:
        lacks = [r["item"] for r in f["items"] if r["status"] != "已覆盖"]
        risks.append({"kind": "薄弱环节",
                      "text": f"焦点 {f['no']}（{f['claimant']} → {f['respondent'] or '待明确'}）："
                              f"{f['status']}，{len(lacks)} 项要件证据不足或缺失",
                      "advice": "缺：" + "、".join(lacks[:6]) + ("等" if len(lacks) > 6 else "")})

    missing, seen = [], set()
    for f in focuses:
        for r in f["items"]:
            if r["status"] != "缺" or r["item"] in seen:
                continue
            seen.add(r["item"])
            missing.append(f"{r['item']}（{r['advice']}）")
    if missing:
        risks.append({"kind": "需要补的材料",
                      "text": "；".join(missing[:10]) + ("；等" if len(missing) > 10 else ""),
                      "advice": "按焦点优先级补：先补能直接证明主张成立的核心书证，再补金额和催告"})

    risks.append({"kind": "时效提醒", "text": lim["text"],
                  "advice": "普通诉讼时效 3 年，从知道或应当知道权利被侵害之日起算；有催告、对方同意履行等情形的可能中断，"
                            "具体起算点需结合合同履行期和最后一次主张核实"})

    if case["relations"]:
        bad = [r for r in case["relations"] if not r["known"]]
        if bad:
            risks.append({"kind": "关系识别",
                          "text": "；".join(f"{r['a']}—{r['b'] or '相对方未填'}：{r['raw']}" for r in bad)
                                  + " 的关系类型不在内置六类里，按通用要件分析",
                          "advice": "先确认关系性质（合同/侵权/不当得利），再找对应的请求权基础；必要时检索具体法条"})
        single = [r for r in case["relations"] if not r["b"]]
        if single:
            risks.append({"kind": "主体与关系",
                          "text": "；".join(f"{r['a']} 的「{r['raw']}」没写相对方" for r in single),
                          "advice": "补相对方名称和主体类型，才能画完整的法律关系图"})
    unknown = [p["name"] for p in case["parties"] if not p["type"]]
    if unknown:
        risks.append({"kind": "主体资格",
                      "text": "没填主体类型：" + "、".join(unknown),
                      "advice": "补营业执照或身份证件，核对签约主体和实际履行主体是否一致"})

    data_bits = []
    if tinfo["order_issues"]:
        data_bits.append(f"时间线 {len(tinfo['order_issues'])} 处日期乱序（已按日期重排）")
    if tinfo["contradictions"]:
        data_bits.append(f"{len(tinfo['contradictions'])} 处时间矛盾")
    if tinfo["undated"]:
        data_bits.append(f"{len(tinfo['undated'])} 条事件没日期")
    empty_purpose = [e["name"] for e in case["evidence"] if not e["purpose"]]
    if empty_purpose:
        data_bits.append(f"{len(empty_purpose)} 份证据没写证明目的")
    if data_bits:
        risks.append({"kind": "材料质量", "text": "；".join(data_bits),
                      "advice": "先补日期、相对方和证明目的，否则关系图、时间线和证据归位都会打折"})

    if weak:
        concl = (f"现有材料覆盖 {len(covered)}/{len(focuses)} 个争议焦点；"
                 f"优先补「{weak[0]['items'][0]['item'] if weak[0]['items'] else '核心书证'}」等要件证据。")
    else:
        concl = f"{len(focuses)} 个争议焦点的核心要件均有证据支撑；重点转向原件核对、金额计算和时效。"
    risks.append({"kind": "结论", "text": concl,
                  "advice": "本结论只反映证据覆盖情况，不代表裁判结果；重大案件请委托执业律师"})
    return risks


def build_analysis(case):
    relations = case["relations"]
    for r in relations:
        spec = RELATIONS.get(r["type"], GENERIC)
        r["elements"] = "；".join(spec["elements"])
        r["rstatus"] = "已识别" if r["known"] else "未识别（按通用要件）"
    for p in case["parties"]:
        p["checks"] = party_checkpoints(p)

    focuses = build_focuses(case, relations)
    assign_evidence(case, focuses)
    coverage(case, focuses)
    tinfo = analyze_timeline(case)
    lim = limitation_of(tinfo)
    risks = risk_items(case, focuses, tinfo, lim)

    n_cov = sum(1 for f in focuses if f["status"] == "已覆盖")
    n_ins = sum(1 for f in focuses if f["status"] == "不足")
    n_miss = sum(1 for f in focuses if f["status"] == "缺")
    summary = (f"本案识别当事人 {len(case['parties'])} 方："
               + "、".join(f"{p['name']}（{p['type'] or '类型未填'}）" for p in case["parties"])
               + f"。梳理法律关系 {len(relations)} 组、诉求 {len(case['claims'])} 项、"
                 f"争议焦点 {len(focuses)} 个、现有证据 {len(case['evidence'])} 份、"
                 f"时间线 {len(case['timeline'])} 个节点"
               + (f"（{fmt_date(tinfo['first'])} 至 {fmt_date(tinfo['last'])}）" if tinfo["first"] else "")
               + f"。证据覆盖：已覆盖 {n_cov} 个、不足 {n_ins} 个、缺 {n_miss} 个焦点。"
               + (f"时间线发现 {len(tinfo['order_issues'])} 处乱序、{len(tinfo['contradictions'])} 处矛盾。"
                  if tinfo["order_issues"] or tinfo["contradictions"] else "")
               + f"时效：{lim['text']}。")
    return {"focuses": focuses, "relations": relations, "timeline": tinfo, "lim": lim,
            "risks": risks, "summary": summary,
            "stats": {"parties": len(case["parties"]), "relations": len(relations),
                      "claims": len(case["claims"]), "focuses": len(focuses),
                      "evidence": len(case["evidence"]), "timeline": len(case["timeline"]),
                      "covered": n_cov, "insufficient": n_ins, "missing": n_miss}}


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


def docx_report(out, case, an):
    d = Doc()
    d.p("案件分析报告", 20, "黑体", True, center=True, after=2)
    d.p(f"数据来源：{case['file']}（{case['sheet']}）　｜　本机生成，不联网、不上传", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、案情摘要")
    d.p(an["summary"], after=4)
    d.table(["当事人", "主体类型", "主体适格性检查点"],
            [[p["name"], p["type"] or "未填", p["checks"]] for p in case["parties"]],
            [4.0, 2.6, 9.4], 8.5)
    d.hint("主体类型按表里填的算；没填的按名称推断或标「未填」，都要用营业执照/身份证核实。")

    d.h("二、法律关系")
    if case["relations"]:
        rows = []
        for i, r in enumerate(an["relations"], 1):
            rows.append([str(i), r["a"], r["b"] or "（相对方未填）",
                         relation_label(r) + ("*" if not r["known"] else ""),
                         r["subject"] or "—", fmt_money(r["amount"]), r["elements"]])
        d.table(["#", "当事人 A", "当事人 B", "关系类型", "标的", "金额（元）", "成立要件（通用框架）"],
                rows, [0.9, 2.4, 2.4, 2.2, 2.6, 2.0, 3.5], 8.3)
        if any(not r["known"] for r in an["relations"]):
            d.p("带 * 的关系类型不在内置六类（买卖、借款、租赁、劳动、服务、侵权）里，已按通用要件分析；"
                "先确认关系性质，再检索对应的请求权基础。", 9.5, color=(160, 60, 60), after=3)
    else:
        d.p("表里没有识别到法律关系行；补「关系类型」「相对方」两列，才能画关系图。")

    d.h("三、争议焦点与举证")
    rows = []
    for f in an["focuses"]:
        proof = "；".join(r["item"] for r in f["items"])
        rows.append([f"焦点 {f['no']}", f"{f['claimant']} → {f['respondent'] or '待明确'}",
                     f["text"], proof, f["burden"], f["status"]])
    d.table(["焦点", "谁向谁主张", "主张什么", "需要证明什么", "举证责任", "证据覆盖"],
            rows, [1.2, 2.8, 3.2, 4.8, 2.4, 1.6], 8.3)
    d.hint("举证责任按「谁主张谁举证」为原则；劳动争议中工资、考勤、解除理由等由用人单位举证；"
           "环境污染、产品责任等特殊侵权需按案由核实。")

    d.h("四、证据清单")
    rows = []
    for f in an["focuses"]:
        for r in f["items"]:
            ev = "、".join(e["name"] for e in r["evs"]) or "—"
            rows.append([f"焦点 {f['no']}", r["item"], ev, r["status"], r["advice"] or "保持原件，做证据目录"])
    d.table(["焦点", "证据项", "对应现有证据", "状态", "取证/补强建议"],
            rows, [1.2, 3.4, 4.8, 1.6, 5.0], 8.3)
    un = [e for e in case["evidence"] if e["focus"] is None]
    if un:
        d.p("未归位的现有证据：" + "、".join(e["name"] for e in un), after=3)
    d.hint("归位是按证据名称和证明目的里的关键词自动匹配的，可能需要人工调整；"
           "「已覆盖」只表示有证据，「不足」表示证明目的没写或证明力弱，「缺」表示还没有。")

    d.h("五、时间线")
    rows = []
    for t in an["timeline"]["ordered"]:
        rows.append([fmt_date(t["date"]), t["event"],
                     str(t["gap"]) if t["gap"] is not None else "—",
                     "；".join(t["marks"]) or "—"])
    for t in an["timeline"]["undated"]:
        rows.append(["无日期", t["event"], "—", "没写日期，无法排序"])
    d.table(["日期", "事件", "距上一节点（天）", "标记"], rows, [2.4, 8.6, 2.2, 2.8], 8.5)
    d.p("时效提醒：" + an["lim"]["text"], 10, color=(160, 60, 60), after=3)
    if an["timeline"]["contradictions"]:
        d.p("时间矛盾：" + "；".join(an["timeline"]["contradictions"]), 10, color=(160, 60, 60))

    d.h("六、风险与建议")
    for r in an["risks"]:
        d.p(f"【{r['kind']}】{r['text']}", 10.5, bold=r["kind"] in ("结论", "薄弱环节"), after=1)
        d.p(f"　→ {r['advice']}", 9.5, color=(90, 90, 90), after=4)

    d.h("七、免责声明")
    d.p(DISCLAIM, 10, color=(110, 110, 110))
    d.p("内置规则表是通用分析框架：买卖、借款、租赁、劳动、服务、侵权六类关系各自的成立要件和常见证据项，"
        "只用来整理材料和发现问题，不能替代具体法条检索，也不是对案件结果的预测。", 9.5, color=(110, 110, 110))
    d.hint("报告里的「已覆盖/不足/缺」只反映你提供的材料，不代表法院或仲裁机构的认定。")
    d.save(out)


# ---------- Excel ----------

def write_xlsx(out, case, an):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    warn_fill = PatternFill("solid", fgColor="FCE4D6")

    def sheet(name, title, note, headers, rows, widths, freeze="A5"):
        ws = wb.create_sheet(name)
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=13)
        ws["A2"] = note
        ws["A2"].font = Font(size=9, color="787878")
        for j, h in enumerate(headers, 1):
            c = ws.cell(4, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[4].height = 30
        for i, r in enumerate(rows, 5):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        if freeze:
            ws.freeze_panes = freeze
        return ws

    # 概览
    ws = wb.active
    ws.title = "概览"
    ws["A1"] = "案件分析（法律关系、争议焦点、证据清单）"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"数据来源：{case['file']}（{case['sheet']}）；本机生成，不联网、不上传；不是律师意见"
    ws["A2"].font = Font(size=9, color="787878")
    ws["A4"] = "案情摘要"
    ws["A4"].font = Font(bold=True, size=11)
    ws["A5"] = an["summary"]
    ws["A5"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A5:B5")
    ws.row_dimensions[5].height = 96
    stats = [("当事人", an["stats"]["parties"]), ("法律关系", an["stats"]["relations"]),
             ("诉求", an["stats"]["claims"]), ("争议焦点", an["stats"]["focuses"]),
             ("现有证据", an["stats"]["evidence"]), ("时间线节点", an["stats"]["timeline"]),
             ("证据已覆盖的焦点", an["stats"]["covered"]),
             ("证据不足的焦点", an["stats"]["insufficient"]),
             ("证据缺失的焦点", an["stats"]["missing"])]
    ws["A7"] = "统计"
    ws["A7"].font = Font(bold=True, size=11)
    for i, (k, v) in enumerate(stats, 8):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v)
    r = 8 + len(stats) + 1
    ws.cell(r, 1, "结论").font = Font(bold=True, size=11)
    ws.cell(r, 2, next((x["text"] for x in an["risks"] if x["kind"] == "结论"), ""))
    ws.cell(r + 1, 1, "时效").font = Font(bold=True)
    ws.cell(r + 1, 2, an["lim"]["text"])
    ws.cell(r + 2, 1, "免责").font = Font(bold=True)
    ws.cell(r + 2, 2, DISCLAIM)
    for rr in (r, r + 1, r + 2):
        ws.cell(rr, 2).alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 96

    # 法律关系
    rows = []
    for i, r0 in enumerate(an["relations"], 1):
        a = next((p for p in case["parties"] if p["name"] == r0["a"]), None)
        b = next((p for p in case["parties"] if p["name"] == r0["b"]), None)
        rows.append([i, r0["a"], a["type"] if a and a["type"] else "未填",
                     r0["b"] or "（相对方未填）", b["type"] if b and b["type"] else "未填",
                     relation_label(r0), r0["subject"] or "—", r0["amount"], r0["elements"],
                     (a["checks"] if a else "—"), (b["checks"] if b else "—"), r0["rstatus"]])
    sheet("法律关系", "法律关系梳理", "按当事人对建关系；要件是通用框架，不替代具体法条检索",
          ["#", "当事人 A", "A 主体类型", "当事人 B", "B 主体类型", "关系类型", "标的", "金额（元）",
           "成立要件（合同/履行/对价）", "A 主体适格性检查点", "B 主体适格性检查点", "识别状态"],
          rows, [5, 16, 11, 16, 11, 14, 18, 14, 48, 42, 42, 16])

    # 争议焦点
    rows = []
    for f in an["focuses"]:
        rows.append([f["no"], f["claimant"], f["respondent"] or "待明确", f["text"],
                     "；".join(r["item"] for r in f["items"]), f["burden"],
                     f["burden_note"], f"{f['cov']}/{len(f['items'])}", f["status"], f["pct"] / 100])
    ws2 = sheet("争议焦点", "争议焦点、举证责任与证据覆盖",
                "按诉求拆「谁向谁主张什么 → 需要证明什么」；举证责任以谁主张谁举证为原则",
                ["#", "主张方", "相对方", "主张什么", "需要证明什么", "举证责任方",
                 "举证责任说明", "已覆盖要件", "证据覆盖", "覆盖率"],
                rows, [5, 10, 10, 34, 52, 22, 46, 12, 10, 9])
    for i, f in enumerate(an["focuses"], 5):
        ws2.cell(i, 10).number_format = "0%"
        if f["status"] == "缺":
            ws2.cell(i, 9).font = Font(color="C00000", bold=True)
        elif f["status"] == "不足":
            ws2.cell(i, 9).font = Font(color="C07000", bold=True)

    # 证据清单
    rows, i = [], 0
    for f in an["focuses"]:
        for r in f["items"]:
            i += 1
            rows.append([i, f"焦点 {f['no']}", r["item"],
                         "、".join(e["name"] for e in r["evs"]) or "—",
                         "、".join(e["type"] for e in r["evs"]) or "—",
                         r["status"], r["advice"] or "保持原件，做证据目录"])
    ws3 = sheet("证据清单", "证据清单（按争议焦点归位）",
                "状态：已覆盖＝有证据且写了证明目的；不足＝证明目的没写或证明力弱；缺＝还没有",
                ["#", "对应焦点", "证据项", "对应现有证据", "证据类型", "状态", "取证/补强建议"],
                rows, [5, 11, 26, 34, 16, 9, 60])
    for i2, r in enumerate(rows, 5):
        if r[5] == "缺":
            ws3.cell(i2, 6).font = Font(color="C00000", bold=True)
        elif r[5] == "不足":
            ws3.cell(i2, 6).font = Font(color="C07000", bold=True)

    # 时间线
    rows = []
    for t in an["timeline"]["ordered"]:
        rows.append([fmt_date(t["date"]), t["event"], t["gap"], "；".join(t["marks"]) or "—", t["row"]])
    for t in an["timeline"]["undated"]:
        rows.append(["无日期", t["event"], None, "没写日期，无法排序", t["row"]])
    ws4 = sheet("时间线", "时间线（按日期重排）",
                "断点＝相邻节点超过 180 天；矛盾＝事件早于关系成立、还款早于借款等",
                ["日期", "事件", "距上一节点（天）", "标记", "原表行号"],
                rows, [14, 56, 16, 44, 10])
    for i2, r in enumerate(rows, 5):
        if r[3] != "—":
            ws4.cell(i2, 4).font = Font(color="C00000" if "矛盾" in r[3] or "早于" in r[3] or "断点" in r[3] else "7F6000")

    # 现有证据
    rows = []
    for i2, e in enumerate(case["evidence"], 1):
        focus = f"焦点 {an['focuses'][e['focus']]['no']}" if e["focus"] is not None and e["focus"] < len(an["focuses"]) else "未归位"
        if not e["purpose"]:
            status = "待补证明目的"
        elif any(w in e["type"] for w in WEAK_TYPES):
            status = "证明力偏弱"
        elif e["focus"] is None:
            status = "未归位"
        else:
            status = "已归位"
        advice = ("补写它具体证明哪一项事实" if not e["purpose"] else
                  ("尽量补书证或原始载体，证人证言单独证明力弱" if status == "证明力偏弱" else
                   ("补写证明目的或注明对应哪项主张" if e["focus"] is None else "保持原件和原始载体")))
        rows.append([i2, e["name"], e["type"] or "—", e["purpose"] or "（空）", focus,
                     "、".join(e["items"]) or "—", status, advice, e["row"]])
    sheet("现有证据", "现有证据归位情况", "按证据名称和证明目的里的关键词自动归位，可人工调整",
          ["#", "证据名称", "类型", "证明目的", "归位焦点", "对应要件", "状态", "建议", "原表行号"],
          rows, [5, 30, 14, 40, 11, 30, 13, 38, 10])

    # 风险与建议
    rows = [[r["kind"], r["text"], r["advice"]] for r in an["risks"]]
    sheet("风险与建议", "风险与结论", "「胜诉要点」只表示证据覆盖较好，不代表裁判结果",
          ["类别", "内容", "建议"], rows, [14, 76, 56])

    # 规则说明
    rows = []
    for name, spec in RELATIONS.items():
        rows.append([name, "；".join(spec["elements"]),
                     "、".join(p["name"] for p in spec["proof"]),
                     "通用框架，不替代具体法条检索"])
    rows.append(["通用兜底", "；".join(GENERIC["elements"]),
                 "、".join(p["name"] for p in GENERIC["proof"]),
                 "关系类型认不出时使用"])
    sheet("规则说明", "内置规则表（通用框架）",
          "只用来整理材料和发现问题；具体构成要件、举证责任和时效以现行有效的法律、司法解释为准",
          ["关系类型", "成立要件", "常见证据项", "说明"], rows, [12, 70, 62, 34])

    wb.save(str(out))


# ---------- 命令 ----------

def parse_and_report(f):
    case = build_case(f)
    print(f"表头：第 {case['header_row']} 行（{case['sheet']}），认出 {len(case['cols'])} 列")
    print(f"当事人 {len(case['parties'])} 方，法律关系 {len(case['relations'])} 组，"
          f"诉求 {len(case['claims'])} 项，证据 {len(case['evidence'])} 份，"
          f"时间线 {len(case['timeline'])} 条")
    return case


def print_issues(case):
    errs = [x for x in case["issues"] if x["level"] == "错误"]
    warns = [x for x in case["issues"] if x["level"] == "提醒"]
    for x in errs:
        print(f"  ✘ {('第 ' + str(x['row']) + ' 行：') if x['row'] else ''}{x['msg']}")
    for x in warns:
        print(f"  ⚠ {('第 ' + str(x['row']) + ' 行：') if x['row'] else ''}{x['msg']}")
    return errs, warns


def cmd_check(a):
    if not a.file:
        print("内置规则表自检")
        bad = 0
        names = list(RELATIONS)
        if names != ["买卖", "借款", "租赁", "劳动", "服务", "侵权"]:
            print(f"  ✘ 关系类型不齐：{names}")
            bad += 1
        for name, spec in RELATIONS.items():
            if len(spec["elements"]) < 4:
                print(f"  ✘ {name}：成立要件少于 4 条")
                bad += 1
            if len(spec["proof"]) < 5:
                print(f"  ✘ {name}：证据项少于 5 项")
                bad += 1
            for p in spec["proof"]:
                if not p["kw"] or not p["advice"]:
                    print(f"  ✘ {name} / {p['name']}：缺关键词或取证建议")
                    bad += 1
        if len(GENERIC["proof"]) < 4:
            print("  ✘ 通用兜底证据项少于 4 项")
            bad += 1
        if bad:
            print(f"结论：{bad} 处不对，先别用。")
            return 2
        print(f"  ✔ 关系类型 {len(RELATIONS)} 类：{'、'.join(RELATIONS)}")
        print(f"  ✔ 成立要件 {sum(len(s['elements']) for s in RELATIONS.values())} 条、"
              f"证据项 {sum(len(s['proof']) for s in RELATIONS.values())} 项，每项都有取证建议")
        print(f"  ✔ 通用兜底 {len(GENERIC['proof'])} 项（关系类型认不出时用）")
        print("  ✔ 举证规则：谁主张谁举证；劳动争议特定事项倒置；特殊侵权部分倒置（标注需核实）")
        print("  ✔ 时效规则：普通诉讼时效 3 年，按时间线最后催告/违约事件起算并标「需核实」")
        print("结论：规则表完整，可以 analyze。")
        return 0

    f = hk.need_file(a.file, ".xlsx", ".csv")
    case = parse_and_report(f)
    print()
    errs, warns = print_issues(case)
    if errs:
        print(f"\n结论：{len(errs)} 处错误，改完再 analyze。")
        return 2
    if warns:
        print(f"\n结论：能分析；{len(warns)} 处建议先补，不影响出报告。")
    else:
        print("\n结论：没问题，可以 analyze。")
    return 0


def cmd_analyze(a):
    f = hk.need_file(a.file, ".xlsx", ".csv")
    case = parse_and_report(f)
    print()
    errs, _ = print_issues(case)
    if errs:
        raise hk.UserError(f"表里有 {len(errs)} 处错误，先改表再 analyze（可以跑 check 看明细）")
    an = build_analysis(case)

    print("\n【案情摘要】")
    print("  " + an["summary"])

    print("\n【法律关系】")
    if an["relations"]:
        for i, r in enumerate(an["relations"], 1):
            label = relation_label(r) + ("（按通用要件）" if not r["known"] else "")
            print(f"  {i}. {r['a']} — {r['b'] or '（相对方未填）'}：{label}"
                  + f"｜标的 {r['subject'] or '—'}｜金额 {fmt_money(r['amount'])} 元")
            print(f"     要件：{r['elements']}")
    else:
        print("  没有识别到法律关系行。")

    print("\n【争议焦点与举证】")
    for f0 in an["focuses"]:
        print(f"  焦点 {f0['no']}：{f0['claimant']} → {f0['respondent'] or '待明确'}：{f0['text']}")
        print(f"     需要证明：{'；'.join(r['item'] for r in f0['items'])}")
        print(f"     举证责任：{f0['burden']}")
        print(f"     证据覆盖：已覆盖 {f0['cov']}、不足 {f0['ins']}、缺 {f0['miss']} → {f0['status']}（{f0['pct']}%）")
        lacks = [r["item"] for r in f0["items"] if r["status"] != "已覆盖"]
        if lacks:
            print(f"     要补：{'、'.join(lacks)}")

    print("\n【时间线】")
    if an["timeline"]["ordered"] or an["timeline"]["undated"]:
        for t in an["timeline"]["ordered"]:
            mark = f"　［{'；'.join(t['marks'])}］" if t["marks"] else ""
            print(f"  {fmt_date(t['date'])}  {t['event']}{mark}")
        for t in an["timeline"]["undated"]:
            print(f"  无日期      {t['event']}")
        if an["timeline"]["order_issues"]:
            print(f"  ⚠ {len(an['timeline']['order_issues'])} 处原表日期乱序，已按日期重排")
        if an["timeline"]["contradictions"]:
            print(f"  ⚠ 时间矛盾：{'；'.join(an['timeline']['contradictions'])}")
    else:
        print("  没有时间线数据。")
    print(f"  时效：{an['lim']['text']}")

    print("\n【风险与结论】")
    for r in an["risks"]:
        print(f"  【{r['kind']}】{r['text']}")
        print(f"     → {r['advice']}")

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_x = hk.new_path(d / "案件分析.xlsx")
    out_d = hk.new_path(d / "分析报告.docx")
    write_xlsx(out_x, case, an)
    docx_report(out_d, case, an)
    print(f"\n已存：{out_x}")
    print(f"已存：{out_d}")
    return 0


SAMPLE_ROWS = [
    # 序号, 当事人, 主体类型, 相对方, 关系, 标的, 金额, 日期, 事件, 诉求, 证据, 类型, 证明目的, 备注
    [1, "甲方", "公司", "乙方", "买卖", "建筑钢材", 480000, None, None, None, None, None, None, "主合同关系"],
    [2, "乙方", "公司", "第三方", "保证", "连带责任保证", 480000, None, None, None, None, None, None,
     "关系类型故意写成六类之外的「保证」"],
    [3, "甲方", "公司", None, None, None, None, None, None, None, None, None, None, "华盛建材有限公司"],
    [4, "乙方", "公司", None, None, None, None, None, None, None, None, None, None, "宏远建筑工程有限公司"],
    [5, "第三方", "自然人", None, None, None, None, None, None, None, None, None, None, "李静"],
    [6, "甲方", "公司", None, None, None, None, "2024-03-01", "双方签订《钢材买卖合同》，约定 30 日内付清",
     None, None, None, None, None],
    [7, "甲方", "公司", None, None, None, None, "2024-03-15", "甲方交付全部钢材，乙方签收",
     None, None, None, None, None],
    [8, "甲方", "公司", None, None, None, None, "2024-03-20", "甲方开具全额增值税发票",
     None, None, None, None, None],
    [9, "乙方", "公司", None, None, None, None, "2024-04-10", "乙方支付部分货款 180,000 元",
     None, None, None, None, None],
    [10, "乙方", "公司", None, None, None, None, "2024-06-30", "双方对账，乙方确认尚欠 300,000 元",
     None, None, None, None, None],
    [11, "甲方", "公司", None, None, None, None, "2025-01-10", "甲方发送催款函，乙方未回复",
     None, None, None, None, None],
    [12, "甲方", "公司", None, None, None, None, "2023-12-01", "双方开始洽谈合作（日期故意乱序）",
     None, None, None, None, None],
    [13, "甲方", "公司", "乙方", None, None, None, None, None,
     "甲方要求乙方支付剩余货款 300,000 元", None, None, None, None],
    [14, "甲方", "公司", "第三方", None, None, None, None, None,
     "甲方要求第三方承担连带保证责任 300,000 元", None, None, None, None],
    [15, "甲方", None, None, None, None, None, None, None, None,
     "《钢材买卖合同》", "书证", "证明买卖合同关系成立及价款约定", None],
    [16, "甲方", None, None, None, None, None, None, None, None,
     "送货单及乙方签收记录", "书证", "证明甲方已按约交付全部钢材", None],
    [17, "甲方", None, None, None, None, None, None, None, None,
     "银行流水及转账回单", "书证", "证明乙方仅支付 180,000 元，尚欠 300,000 元", None],
    [18, "甲方", None, None, None, None, None, None, None, None,
     "双方盖章的对账单", "书证", "证明乙方确认欠款金额", None],
    [19, "甲方", None, None, None, None, None, None, None, None,
     "微信聊天记录", "电子数据", None, "证明目的故意留空"],
    [20, "甲方", None, None, None, None, None, None, None, None,
     "《保证合同》", "书证", "证明第三方李静为乙方债务提供连带责任保证", None],
    [21, "甲方", None, None, None, None, None, None, None, None,
     "催款函及 EMS 回执", "书证", "证明甲方已催告，诉讼时效中断", None],
    [22, "甲方", None, None, None, None, None, None, None, None,
     "证人证言（仓库管理员口头说明）", "证人证言", "证明收货数量与送货单一致", "证明力偏弱的例子"],
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "案情要素示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "案情要素"
    ws["A1"] = "案情要素示例（当事人、关系、时间线、诉求、证据；数字和案情都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["序号", "当事人", "主体类型", "相对方", "关系类型", "标的", "金额（元）",
            "日期", "事件", "诉求", "证据名称", "证据类型", "证明目的", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, row in enumerate(SAMPLE_ROWS, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if j == 7:
                c.number_format = "#,##0"
    for j, w in enumerate([5, 9, 10, 9, 11, 15, 12, 12, 42, 38, 30, 11, 38, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    lines = [
        "一行可以只填一类内容：关系行填「当事人+相对方+关系类型」；时间线填「日期+事件」；",
        "诉求填「当事人+诉求」；证据填「证据名称+证据类型+证明目的」。其他列留空就行。",
        "",
        "当事人：写简称（甲方、乙方、第三方）或全称都行，同一行出现会自动归并。",
        "主体类型：自然人 / 公司；不填会按名称推断，推断不出的标「未填」。",
        "关系类型：内置买卖、借款、租赁、劳动、服务、侵权六类；其他类型会标「未识别」，按通用要件分析。",
        "金额：写 480000 或 48万 都行；万元会自动乘 10000。",
        "日期：支持 2024-03-01、2024/3/1、2024年3月1日；认不出的会提示。",
        "诉求：最好写成「谁要求谁做什么、多少钱」，方便拆争议焦点。",
        "证据：证明目的要写清证明哪一项事实；空着会在分析里算「不足」。",
        "",
        "这份示例故意留了 3 处问题：",
        "  1. 时间线最后一行 2023-12-01 的日期乱序（analyze 会按日期重排并标出来）；",
        "  2. 第二行的关系类型写成「保证」，不在内置六类里（会标「未识别」）；",
        "  3. 微信聊天记录没写证明目的（证据会算「不足」）。",
        "",
        "接着跑：check 案情要素示例.xlsx → analyze 案情要素示例.xlsx",
    ]
    for i, t in enumerate(lines, 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96
    wb.save(str(out))
    print(f"已存：{out}")
    print("22 行示例，覆盖 3 方当事人、2 组关系、7 个时间节点、2 项诉求、8 份证据。")
    print("故意留了 3 处问题：日期乱序、关系类型「保证」认不出、微信证据证明目的为空。")
    print("\n接着跑：check 案情要素示例.xlsx　和　analyze 案情要素示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读案情要素表、能写分析 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写分析报告 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print(f"内置规则表：{len(RELATIONS)} 类关系、"
          f"{sum(len(s['elements']) for s in RELATIONS.values())} 条成立要件、"
          f"{sum(len(s['proof']) for s in RELATIONS.values())} 项常见证据，另带通用兜底")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ca.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("sample", help="造一份案情要素示例表")
    c.add_argument("--out", help="输出路径（默认当前目录的 案情要素示例.xlsx）")

    c = s.add_parser("check", help="校验案情要素表；不带参数则自检内置规则表")
    c.add_argument("file", nargs="?", help="案情要素表（.xlsx 或 .csv）")

    c = s.add_parser("analyze", help="梳理法律关系、争议焦点、举证责任和证据清单，出 Excel 和 Word")
    c.add_argument("file", help="案情要素表（.xlsx 或 .csv）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "analyze": cmd_analyze}, argv)


if __name__ == "__main__":
    sys.exit(main())
