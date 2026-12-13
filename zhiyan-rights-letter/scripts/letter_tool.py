"""办事维权文书：事实时间线和证据清单、文书完整性检查、导出 Word。

  facts 事实.json [--out 文件夹]                         写「事实时间线.md」「证据清单.md」；退出码 0 齐全，2 有缺口
  check 文书.md --type complaint|refund|notice|arbitration   查文书该有的部分、占位、带威胁的话；退出码 0 / 2
  docx 文书.md [-o 文书.docx] [--user-insists]             导出 Word（公文样式）；有威胁的话要先劝，用户坚持才加 --user-insists
"""
from __future__ import annotations

import argparse
import calendar
import datetime as _dt
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402

# ================================================================ 日期

_DATE = re.compile(r"(\d{4})\s*[-./年]\s*(\d{1,2})(?:\s*[-./月]\s*(\d{1,2})\s*日?)?")


def parse_date(s) -> tuple[_dt.date | None, bool]:
    """返回 (日期, 是否只到月)。"""
    m = _DATE.search(str(s or ""))
    if not m:
        return None, False
    y, mo = int(m[1]), int(m[2])
    try:
        if m[3]:
            return _dt.date(y, mo, int(m[3])), False
        return _dt.date(y, mo, 1), True
    except ValueError:
        return None, False


def add_months(d: _dt.date, n: int) -> _dt.date:
    y, m = divmod(d.month - 1 + n, 12)
    y += d.year
    m += 1
    return _dt.date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


# 事件 tag → (期限说明, 往后推多少, 依据)。只列法条库里有原文的。
DEADLINES = {
    "收货": ("网购、电视、电话、邮购买的东西，七日无理由退货", ("d", 7), "《中华人民共和国消费者权益保护法》第二十五条"),
    "接受服务": ("耐用商品、装饰装修等服务，六个月内发现瑕疵由经营者举证", ("m", 6), "《中华人民共和国消费者权益保护法》第二十三条"),
    "装修完工": ("装饰装修服务，六个月内发现瑕疵由经营者举证", ("m", 6), "《中华人民共和国消费者权益保护法》第二十三条"),
    "离职": ("劳动关系终止后申请劳动仲裁的时效一年", ("m", 12), "《中华人民共和国劳动争议调解仲裁法》第二十七条"),
    "劳动关系终止": ("劳动关系终止后申请劳动仲裁的时效一年", ("m", 12), "《中华人民共和国劳动争议调解仲裁法》第二十七条"),
    "知道权益受侵害": ("劳动争议仲裁时效一年，从知道或应当知道权利被侵害之日起算", ("m", 12),
                    "《中华人民共和国劳动争议调解仲裁法》第二十七条"),
}

# 证据类型 → 怎么补、怎么保存
TIPS = [
    (r"聊天|微信|短信|消息|QQ", "截图要带上对方头像、昵称和时间；原记录不要删，换手机前先备份"),
    (r"录音|通话|电话", "有录音的保留原始文件，不要剪辑；没录音的截下手机通话记录（带日期和时长），以后改用微信、短信等文字方式沟通留痕"),
    (r"转账|付款|支付|收据|发票|账单|流水", "在支付软件或网银里导出账单 / 流水，发票、收据拍照并保存原件"),
    (r"合同|协议|报价|订单", "原件拍照或扫描，每一页都要；电子合同下载 PDF"),
    (r"照片|视频|拍", "保留原始文件（不要只存压缩过的），拍的时候带上能看出地点和日期的东西"),
    (r"工资|考勤|打卡|社保|工牌|劳动", "工资条、银行代发记录、考勤截图、社保缴费记录（可在当地社保 App 查）、工牌、工作群聊天"),
    (r"快递|物流|签收", "物流详情页截图，带上单号和签收时间"),
    (r"维修|报修|工单", "报修记录截图或工单号；没有的话，现在起每次报修都发文字留痕"),
    (r"证人|邻居|同事", "记下证人姓名和联系方式，先问对方愿不愿意作证"),
]


def tip_for(text: str) -> str:
    for rx, t in TIPS:
        if re.search(rx, text or ""):
            return t
    return "想想这件事有没有留下文字、照片、付款记录；能拿到就尽快保存"


def _cell(s) -> str:
    return str(s if s is not None else "").replace("|", "／").replace("\n", " ").strip()


def _mask(s: str) -> str:
    out = s
    for f in sorted(zp.detect(s), key=lambda f: -f.start):
        if f.tier != "suspect" and f.kind not in ("单位", "IP", "坐标"):
            out = out[:f.start] + zp.mask(f.value, f.kind) + out[f.end:]
    return out


def audit_facts(data: dict, today: _dt.date | None = None) -> dict:
    today = today or _dt.date.today()
    events = data.get("events") or []
    ev = {str(e.get("id") or "").strip(): e for e in data.get("evidence") or [] if str(e.get("id") or "").strip()}
    rows, gaps, used = [], [], set()
    for i, e in enumerate(events, 1):
        d, month_only = parse_date(e.get("date"))
        refs = [str(r).strip() for r in (e.get("evidence") or []) if str(r).strip()]
        used.update(refs)
        rows.append({"i": i, "date": d, "month_only": month_only, "raw": str(e.get("date") or ""),
                     "what": str(e.get("what") or ""), "refs": refs, "tag": str(e.get("tag") or "")})
    rows.sort(key=lambda r: (r["date"] or _dt.date.max, r["i"]))
    for i, r in enumerate(rows, 1):
        d, refs, what = r["date"], r["refs"], r["what"][:20]
        if d is None:
            gaps.append(f"第 {i} 件事「{what}」没写日期或日期看不懂；记不清就写到月份，如 2026-10")
        elif d > today:
            gaps.append(f"第 {i} 件事「{what}」的日期 {d.isoformat()} 在今天之后，核对一下")
        if not refs:
            gaps.append(f"第 {i} 件事「{what}」还没有证据，目前只有你的说法")
        for ref in refs:
            if ref not in ev:
                gaps.append(f"第 {i} 件事引用了证据 {ref}，证据清单里没有这一项")
    for k, e in ev.items():
        if k not in used:
            gaps.append(f"证据 {k}「{str(e.get('name') or '')[:20]}」没对应到任何一件事，写明它证明的是哪件事")
    missing = [(k, e) for k, e in ev.items() if e.get("have") is False]
    for k, e in missing:
        gaps.append(f"证据 {k}「{str(e.get('name') or '')[:20]}」还没拿到")
    deadlines = []
    for r in rows:
        spec = DEADLINES.get(r["tag"])
        if not spec or r["date"] is None:
            continue
        what, (u, n), law = spec
        end = r["date"] + _dt.timedelta(days=n) if u == "d" else add_months(r["date"], n)
        deadlines.append({"from": r["date"], "approx": r["month_only"], "what": what, "end": end,
                          "left": (end - today).days, "law": law, "event": r["what"]})
    reqs = []
    for q in data.get("requests") or []:
        amt = q.get("amount")
        try:
            amt = float(amt) if amt not in (None, "") else None
        except (TypeError, ValueError):
            amt = None
        w = str(q.get("what") or "")
        reqs.append((w, amt))
        if amt is None and re.search(r"退|赔|付|支付|返还|工资|补偿|押金|费", w):
            gaps.append(f"要求「{w[:20]}」涉及钱但没写金额；写清多少钱、怎么算出来的")
    return {"rows": rows, "ev": ev, "gaps": gaps, "missing": missing, "deadlines": deadlines, "reqs": reqs,
            "today": today}


def write_facts(data: dict, res: dict, out_dir: Path) -> tuple[Path, Path]:
    today = res["today"]
    me, other = _cell(data.get("me") or "我"), _cell(data.get("other") or "对方")
    tl = [f"# 事实时间线", "", f"{me} 和 {other}。整理日期：{today.isoformat()}。按日期排序；日期只到月份的标了「约」。", "",
          "| # | 日期 | 发生了什么 | 证据 |", "|---|---|---|---|"]
    for n, r in enumerate(res["rows"], 1):
        d = ("约 " + r["date"].strftime("%Y-%m")) if r["date"] and r["month_only"] else (r["date"].isoformat() if r["date"] else f"（{_cell(r['raw']) or '没写'}）")
        refs = "、".join(r["refs"]) or "**还没有**"
        tl.append(f"| {n} | {d} | {_cell(r['what'])} | {refs} |")
    if res["reqs"]:
        tl += ["", "## 你的要求", ""]
        total = 0.0
        for i, (w, a) in enumerate(res["reqs"], 1):
            tl.append(f"{i}. {_cell(w)}" + (f"：{a:,.2f} 元" if a is not None else ""))
            total += a or 0
        if sum(1 for _, a in res["reqs"] if a is not None) > 1:
            tl.append(f"\n涉及金额合计 {total:,.2f} 元。")
    if res["deadlines"]:
        tl += ["", "## 要留意的期限", "",
               "下面按你给的日期粗算，期限具体怎么起算、有没有中断，以受理的部门认定为准；拿不准就尽早办。", "",
               "| 从哪天算 | 什么期限 | 大约到 | 离今天 | 依据 |", "|---|---|---|---|---|"]
        for d in res["deadlines"]:
            left = f"还有 {d['left']} 天" if d["left"] >= 0 else f"已过 {-d['left']} 天"
            start = ("约 " if d["approx"] else "") + d["from"].isoformat()
            tl.append(f"| {start}（{_cell(d['event'])[:16]}） | {d['what']} | {d['end'].isoformat()} | {left} | {d['law']} |")
    if res["gaps"]:
        tl += ["", "## 还缺的", ""] + [f"- {g}" for g in res["gaps"]]
    ev = ["# 证据清单", "", "递交文书时按这个编号附上；原件自己留着，交复印件或截图。", "",
          "| 编号 | 证据 | 类型 | 证明什么 | 手上有没有 | 怎么补 / 怎么保存 |", "|---|---|---|---|---|---|"]
    for k, e in res["ev"].items():
        have = {True: "有", False: "**还没有**"}.get(e.get("have"), "没说")
        kind_txt = f"{e.get('type') or ''} {e.get('name') or ''}"
        ev.append(f"| {_cell(k)} | {_cell(e.get('name'))} | {_cell(e.get('type'))} | {_cell(e.get('proves'))} | {have} | {tip_for(kind_txt)} |")
    if not res["ev"]:
        ev.append("| | （还没有列证据） | | | | |")
    ev += ["", "保存证据：原始文件、原始聊天记录不要删；截图、照片另外备份一份到电脑或网盘。"]
    out_dir.mkdir(parents=True, exist_ok=True)
    p1, p2 = out_dir / "事实时间线.md", out_dir / "证据清单.md"
    p1.write_text(_mask("\n".join(tl)) + "\n", encoding="utf-8")
    p2.write_text(_mask("\n".join(ev)) + "\n", encoding="utf-8")
    return p1, p2

# ================================================================ 文书检查


_SIGN_DATE = re.compile(r"\d{4}\s*[-./年]\s*(?:\d{1,2}|×+|_+|\s{2,})\s*[-./月]|【填[：:]?\s*日期】")


def _any(*pats):
    return re.compile("|".join(pats))


NEED = {
    "complaint": ("消费投诉", [
        ("投诉人和联系方式", _any(r"投诉人", r"联系(?:方式|电话)")),
        ("被投诉的商家（全称、店铺名或网址）", _any(r"被投诉(?:人|方|单位|商家)", r"商家(?:名称|全称)")),
        ("投诉请求（要对方做什么）", _any(r"投诉请求", r"诉求", r"请求事项", r"要求[：:]")),
        ("事实经过（时间、买了什么、出了什么问题）", _any(r"事实", r"经过", r"情况说明")),
        ("证据或附件清单", _any(r"证据", r"附件")),
        ("日期", _SIGN_DATE),
    ]),
    "refund": ("退款要求函", [
        ("收件方（写给谁）", _any(r"^\s*(?:致|收件(?:人|方))", r"[：:]\s*$")),
        ("事实（什么时候付了多少、为什么要退）", _any(r"事实", r"经过", r"于\s*\d{4}", r"\d{4}\s*年")),
        ("具体要求和金额", _any(r"要求", r"请(?:贵方|你方|您)")),
        ("回复或办理期限", _any(r"\d+\s*(?:个)?(?:日|天|工作日)内", r"(?:前|之前)(?:回复|退还|办理|处理)", r"截止")),
        ("联系方式", _any(r"联系(?:方式|电话)", r"电话", r"【填[：:]?\s*(?:手机|电话)")),
        ("落款和日期", _SIGN_DATE),
    ]),
    "notice": ("告知函", [
        ("收件方（物业、房东、公司）", _any(r"^\s*(?:致|收件(?:人|方))", r"[：:]\s*$")),
        ("事实（发生了什么、哪天开始的）", _any(r"事实", r"经过", r"自\s*\d{4}", r"\d{4}\s*年")),
        ("具体要求", _any(r"要求", r"请(?:贵方|你方|您)")),
        ("期限（几天内处理或回复）", _any(r"\d+\s*(?:个)?(?:日|天|工作日)内", r"(?:前|之前)(?:回复|处理|修|办理)", r"截止")),
        ("对方不处理时你打算怎么办（投诉、申请调解等）", _any(r"投诉", r"调解", r"仲裁", r"起诉", r"12345", r"12315", r"反映")),
        ("落款和日期", _SIGN_DATE),
    ]),
    "arbitration": ("劳动仲裁申请书", [
        ("申请人（姓名、性别、出生日期或年龄、住所、联系电话）", _any(r"申请人")),
        ("申请人性别", _any(r"性别", r"[男女]\s*[，,]", r"【填[：:]?\s*性别")),
        ("申请人住所", _any(r"住所", r"住址", r"地址")),
        ("被申请人（单位名称、住所）", _any(r"被申请人")),
        ("法定代表人或主要负责人（姓名、职务）", _any(r"法定代表人", r"主要负责人", r"负责人")),
        ("仲裁请求（逐项写，带金额）", _any(r"仲裁请求", r"请求事项")),
        ("事实和理由", _any(r"事实(?:和|与)理由", r"事实及理由")),
        ("证据和证据来源", _any(r"证据")),
        ("「此致 ××劳动人事争议仲裁委员会」", _any(r"仲裁委员会")),
        ("申请人签名和日期", _SIGN_DATE),
    ]),
}

THREAT = re.compile(r"曝光|发(?:到|在)?(?:网上|微博|抖音|小红书|朋友圈)|找媒体|让(?:你|你们)好看|后果自负|走着瞧|人肉|拉横幅|"
                    r"闹(?:到|大)|不(?:给|退|赔)[^，。\n]{0,8}就(?:去)?(?:曝光|发|闹|找)|"
                    r"(?:将|会|要|就)[^，。\n]{0,10}(?:网络|网上|社交媒体|自媒体|媒体|平台)[^，。\n]{0,8}(?:公开|公布|发布|曝)|"
                    r"接受社会监督|舆论监督")
PLACE = re.compile(r"【填[^】]*】|【[^】]{1,12}】|〔[^〕]{1,8}\d+〕|XXX|×{2,}|＿{2,}|_{3,}")
SIGN_START = re.compile(r"^\s*(?:此致|>>)", re.M)


def threats_after_sign(text: str) -> list[str]:
    """落款（「此致」或签名日期那几行）之后的威胁话；用户坚持保留的话也要放在落款之前。"""
    m = SIGN_START.search(text)
    return sorted({t.group() for t in THREAT.finditer(text, m.start())}) if m else []


def check_letter(text: str, kind: str) -> dict:
    title, need = NEED[kind]
    lacks = [w for w, rx in need if not rx.search(text) and not re.search(rx.pattern, text, re.M)]
    threats = sorted({m.group() for m in THREAT.finditer(text)})
    places = list(dict.fromkeys(m.group() for m in PLACE.finditer(text)))
    real = sorted({f.kind for f in zp.detect(text) if f.tier == "sure" and f.kind in ("身份证", "手机", "银行卡")})
    req = ""
    m = re.search(r"(?:仲裁请求|投诉请求|诉求|请求事项|要求)[：:]?\s*\n?(.{0,400})", text, re.S)
    if m and not re.search(r"\d|退|赔|支付|返还|修|更换|改正|停止|恢复|出具|办理", re.split(r"\n\s*#", m[1])[0]):
        req = "请求写得太虚：写清楚要对方做什么，涉及钱的写金额"
    return {"title": title, "lacks": lacks, "threats": threats, "places": places, "real": real, "req": req,
            "chars": len(re.sub(r"\s", "", text))}

# ================================================================ 命令行


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="letter_tool.py")
    sub = ap.add_subparsers(dest="cmd", required=True)
    f = sub.add_parser("facts")
    f.add_argument("file")
    f.add_argument("--out")
    c = sub.add_parser("check")
    c.add_argument("file")
    c.add_argument("--type", required=True, choices=sorted(NEED))
    d = sub.add_parser("docx")
    d.add_argument("file")
    d.add_argument("-o", "--out")
    d.add_argument("--user-insists", action="store_true", help="用户听过风险说明后仍坚持保留威胁的话")
    a = ap.parse_args(argv)
    p = Path(a.file).expanduser()
    if not p.exists():
        print(f"找不到：{p.name}")
        return 1
    if a.cmd == "facts":
        try:
            data = json.loads(p.read_text(encoding="utf-8-sig"))
        except json.JSONDecodeError as e:
            print(f"事实.json 写法不对（第 {e.lineno} 行）：{e.msg}")
            return 1
        res = audit_facts(data)
        p1, p2 = write_facts(data, res, Path(a.out).expanduser() if a.out else p.parent)
        print(p1.read_text(encoding="utf-8"))
        print(f"已写：{p1}\n已写：{p2}")
        return 2 if res["gaps"] else 0
    if a.cmd == "check":
        text = zp.read_text_file(p)[0]
        r = check_letter(text, a.type)
        print(f"按「{r['title']}」检查，正文约 {r['chars']} 字。")
        bad = False
        if r["lacks"]:
            bad = True
            print("\n还缺这些部分：")
            for w in r["lacks"]:
                print(f"  - {w}")
        if r["req"]:
            bad = True
            print(f"\n{r['req']}")
        if r["threats"]:
            bad = True
            print(f"\n带威胁意味的话：{'、'.join(r['threats'])}")
            print("  这类话会让你从有理变得被动，要钱时还可能惹上麻烦。改成「将向××部门投诉 / 申请调解 / 申请仲裁」。")
            print("  先向用户说明风险、给出替代写法；用户听完仍坚持要原话，导出时加 --user-insists。")
            if threats_after_sign(text):
                print("  这句放在了落款后面：挪到正文最后一段，「此致」和签名日期之前。")
        if r["real"]:
            bad = True
            print(f"\n草稿里出现了真实的{'、'.join(r['real'])}：草稿阶段用【填：手机号】这样的占位，导出 Word 后你自己填。")
        if r["places"]:
            print(f"\n导出后要你自己填的地方：{'、'.join(r['places'][:20])}")
        if not bad:
            print("\n结构齐全。")
        return 2 if bad else 0
    if a.cmd == "docx":
        from zy_docx import md_to_docx
        text = zp.read_text_file(p)[0]
        threats = sorted({m.group() for m in THREAT.finditer(text)})
        if threats and not a.user_insists:
            print(f"没有导出：文书里有带威胁意味的话（{'、'.join(threats)}）。")
            print("先告诉用户：这类话容易被对方当成要挟，还可能惹上名誉纠纷，反而让自己被动；"
                  "建议改成「逾期未处理的，本人将向××部门反映 / 申请调解」。")
            print("用户听完仍坚持要原话，再加 --user-insists 导出。")
            return 2
        late = threats_after_sign(text)
        if late:
            print(f"没有导出：「{'、'.join(late)}」这句放在了落款后面。挪到正文最后一段，「此致」和签名日期之前，再导出。")
            return 2
        out = Path(a.out).expanduser() if a.out else p.with_suffix(".docx")
        if out.exists():
            k = 2
            while (out.parent / f"{out.stem} ({k}){out.suffix}").exists():
                k += 1
            out = out.parent / f"{out.stem} ({k}){out.suffix}"
        md_to_docx(text, out, "letter")
        print(f"已导出：{out}")
        if threats:
            print(f"按用户坚持保留了：{'、'.join(threats)}。回复里再提醒一次：这类话可能被当成要挟、惹上名誉纠纷，后果由用户自己承担。")
        return 0
    return 1


if __name__ == "__main__":
    sys.exit(main())
