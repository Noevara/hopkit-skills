#!/usr/bin/env python3
"""zhiyan-publish-check：发布前检查（纯标准库，只在本机读文件，不联网、不调用模型）。

子命令：
  doctor                      检查运行环境和 IP 档案
  check 内容包或单篇文章        查要发出去的文字：个人信息和密钥、未发表成果和课题组的事、
                              广告法和承诺、学术不端、出处、数字、照抄、AI 生成声明、有没有本人自己的内容；
                              结果写进内容包的 check.md（单篇文章写在旁边的「文件名-check.md」）
"""
from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402
import zy_privacy as zp  # noqa: E402

REPORT = "check.md"
BASIS = "写作依据"
PLATFORM_FILES = {"xhs.md": "小红书", "wechat.md": "公众号", "zhihu.md": "知乎", "talk-script.md": "口播"}
NO_LINK_PLATFORMS = {"小红书", "口播", "卡片", "视频"}
IMG_EXT = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".heic", ".bmp"}
GENERATED_IMG = re.compile(r"^(cover(-1x1)?|xhs-\d{2}|bg-\d+)\.", re.I)

# ---------------------------------------------------------------- 规则

def _rx(s: str) -> re.Pattern:
    return re.compile(s, re.I)


ACADEMIC = _rx(r"代写|代笔|代发|包发|包过|包录用|包中稿|保录用?|买论文|卖论文|论文买卖|论文代|枪手|代考|替考|数据代做|代做实验")
UNPUBLISHED = _rx(r"未发表|还没发表|尚未发表|还没发出来|没发出来的|在投的|正在投|投稿中|审稿中|还在审|under review|in submission"
                  r"|最新(实验)?(数据|结果)|初步(数据|结果)|预实验(数据|结果)|刚(测|跑)出来")
GROUP = [
    _rx(r"(课题组|实验室|组里|组会|师门|同门|导师|老板)[^。！？!?\n]{0,20}"
        r"(经费|报销|劳务费|工资|补贴|绩效|署名|作者顺序|一作|排名|矛盾|吵架|骂|PUA|压榨|克扣|内部|私事|家事|八卦)"),
    _rx(r"(经费|报销|劳务费|署名|作者顺序|一作)[^。！？!?\n]{0,10}(导师|老板|组里|课题组|师门)"),
]
COMMERCIAL = _rx(r"广告|推广|商务合作|合作推广|赞助|带货|好物推荐|种草|优惠码|折扣码|返佣|佣金|团购|购买链接|付费咨询|有偿|接单|报价"
                 r"|付费社群|知识星球|训练营|陪跑|私教")
MEDICAL = _rx(r"根治|治愈率|包治|药到病除|无副作用|疗效显著|神药|秘方")
FINANCE = _rx(r"荐股|稳赚不赔|保本保息|内幕消息|翻倍收益|带你炒")
EXTRA_ABSOLUTE = _rx(r"首个|首家|独家|王牌|领先|NO\.?\s?1\b|TOP\s?1\b|第一品牌")
CLAIM = _rx(r"(研究|调查|实验|数据|统计|报告|论文)(表明|显示|发现|证明|指出)|据(统计|报道|调查|研究)|有(研究|报道|数据)(说|称|显示|表明)"
            r"|专家(表示|认为|指出)|科学家(发现|表示|认为)|权威(机构|数据)")
NAMED = _rx(r"《[^》]+》|[A-Z][A-Za-z]{2,}|\d{4}\s*年|大学|学院|研究所|研究院|期刊|杂志|日报|晚报|团队|机构|协会|组织|卫健委|教育部|统计局")
FAMOUS = _rx(r"(爱因斯坦|鲁迅|乔布斯|马斯克|丘吉尔|居里夫人|霍金|牛顿|达尔文|苏格拉底|莎士比亚|胡适|钱钟书|杨绛|王阳明|孔子)[^。！？\n]{0,6}(说|曾说|讲过|名言)"
              r"|有句(名言|话)(说|讲)|名人(说|讲)过")
LEAD = _rx(r"微信号?|[vV][xX]|wx号|加我|加V|私信(我)?领|扫码|二维码|进群|拉你进")
INSTITUTION = _rx(r"公务员|事业单位|事业编|体制内|在编|国企|央企|公立(医院|学校)|选调|军人|军队|部队|警察|公安|法官|检察|"
                  r"高校老师|大学老师|中学老师|小学老师|教师|医生|护士|辅导员")

PRIVACY_LEVEL = {
    "身份证": "✗", "银行卡": "✗", "密钥": "✗", "证件": "✗", "番号": "✗", "手机": "✗", "学号": "✗",
    "电话": "⚠", "邮箱": "⚠", "车牌": "⚠", "地址": "⚠", "IP": "⚠", "坐标": "⚠", "称呼": "⚠", "单位": "⚠", "账号": "⚠",
}
PRIVACY_FIX = {
    "身份证": "删掉", "银行卡": "删掉", "证件": "删掉", "番号": "删掉",
    "密钥": "删掉，并到对应后台把这个密钥作废、换新的（发出去过就当已经泄露）",
    "手机": "删掉；平台也不许留联系方式", "学号": "删掉",
    "电话": "不是公开的办公电话就删掉", "邮箱": "确认是愿意公开的邮箱；小红书正文留邮箱算导流",
    "车牌": "删掉或打码", "地址": "具体门牌删掉，写到区或学校就够了", "IP": "删掉", "坐标": "删掉",
    "称呼": "提到了别人：确认对方同意，或改成「我导师」「一位老师」这样不指名的说法",
    "单位": "合规边界写着不公开单位，换成「某高校」「985」这类范围",
    "账号": "微信号、QQ 号是导流，平台会限流；也会暴露隐私。删掉，想让人找到写「公众号同名」",
}

# ---------------------------------------------------------------- 要查的文字


@dataclass
class Piece:
    label: str              # 显示名，如「小红书（platforms/xhs.md）」
    platform: str           # 小红书 / 公众号 / 知乎 / 口播 / 卡片 / 视频 / 主稿 / 文章
    rel: str
    text: str               # 已去掉注释，行号和原文件一致

    def lines(self):
        return enumerate(self.text.splitlines(), 1)


@dataclass
class Report:
    items: list = field(default_factory=list)   # (级别, 位置, 类别, 说明)
    confirm: list = field(default_factory=list)  # 本人确认的条目
    numbers: list = field(default_factory=list)  # (片, 找到的数字)

    def add(self, lv, where, what, msg):
        it = (lv, where, what, msg)
        if it not in self.items:
            self.items.append(it)

    def ask(self, msg):
        if msg not in self.confirm:
            self.confirm.append(msg)


def blank_comments(md: str) -> str:
    return re.sub(r"<!--.*?-->", lambda m: "\n" * m.group(0).count("\n"), md, flags=re.S)


def read(p: Path) -> str:
    try:
        return p.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeDecodeError):
        return ""


def draft_parts(md: str) -> tuple[str, str]:
    md = blank_comments(md)
    m = re.search(rf"^##\s*{BASIS}\s*$", md, flags=re.M)
    return (md[:m.start()], md[m.end():]) if m else (md, "")


def pack_pieces(pack: Path) -> list[Piece]:
    out = []
    pdir = pack / "platforms"
    for fn, pl in PLATFORM_FILES.items():
        f = pdir / fn
        if f.is_file():
            out.append(Piece(f"{pl}（platforms/{fn}）", pl, f"platforms/{fn}", blank_comments(read(f))))
    if not out and (pack / "draft.md").is_file():
        body, _ = draft_parts(read(pack / "draft.md"))
        out.append(Piece("主稿（draft.md，还没有各平台版本，按主稿查）", "主稿", "draft.md", body))
    cards = pack / "images" / "cards.md"
    if cards.is_file():
        t = blank_comments(read(cards))
        t = "\n".join("" if re.match(r"\s*-\s*(背景|重点)[：:]", ln) else ln for ln in t.splitlines())
        out.append(Piece("卡片文字（images/cards.md）", "卡片", "images/cards.md", t))
    story = pack / "video" / "storyboard.md"
    if story.is_file():
        t = blank_comments(read(story))
        t = "\n".join("" if re.match(r"\s*##\s*画面", ln) else ln for ln in t.splitlines())
        out.append(Piece("视频字幕（video/storyboard.md）", "视频", "video/storyboard.md", t))
    note = pack / "video" / "发布说明.md"
    if note.is_file():
        keep, lines = False, []
        for ln in blank_comments(read(note)).splitlines():
            if ln.startswith("## "):
                keep = ln[3:].strip() in ("简介（可改）", "简介", "话题")
                ln = ""
            lines.append(ln if keep else "")
        out.append(Piece("视频简介（video/发布说明.md）", "视频", "video/发布说明.md", "\n".join(lines)))
    return out


# ---------------------------------------------------------------- 档案


@dataclass
class Profile:
    pd: Path | None
    own_names: list[str]
    limits: list[str]
    hide_org: bool
    institution: str
    style_md: str
    ai_label: bool


def load_profile(ws: Path | None) -> Profile:
    pd = zm.profile_dir(ws) if ws and zm.profile_dir(ws).is_dir() else None
    if not pd:
        return Profile(None, [], [], False, "", "", True)
    prof = zm.strip_comments(read(pd / "profile.md"))
    secs = zm.sections(prof)
    names = []
    m = re.search(r"称呼[：:]\s*(\S+)", prof)
    if m and "待填写" not in m.group(1):
        names.append(m.group(1))
    for ln in (zm.find_section(secs, "平台") or "").splitlines():
        cells = [c.strip() for c in ln.strip().strip("|").split("|")]
        if len(cells) >= 2 and cells[1] and "待填写" not in cells[1] and not set(cells[1]) <= set("-: "):
            names.append(cells[1])
    try:
        vis = json.loads(read(pd / "visual.json") or "{}")
    except ValueError:
        vis = {}
    names += [vis.get(k) or "" for k in ("author", "account")]
    comp = zm.find_section(secs, "合规边界") or ""
    real = re.search(r"是否实名[：:]\s*(.+)", comp)
    know = re.search(r"单位和导师是否知道[：:]\s*(.+)", comp)
    hide = bool(real and re.search(r"不实名|匿名", real.group(1))) or bool(know and re.search(r"不知道|都不知|不想让", know.group(1)))
    me = zm.strip_comments(zm.find_section(secs, "我是谁") or "")
    ident = re.search(r"身份[：:]\s*(.+)", me)
    who = (ident.group(1) if ident else me) + "。" + (know.group(1) if know else "")
    # 「给银行、国企做咨询」说的是客户，不是本人单位
    own = [c for c in re.split(r"[，,。；;\n]", who.replace("待填写", "")) if not re.search(r"给|(?<!作)为|帮|服务|面向|客户", c)]
    inst = INSTITUTION.search("。".join(own))
    return Profile(pd, [n for n in dict.fromkeys(names) if n], ck.profile_limits(pd), hide,
                   inst.group(0) if inst else "", read(pd / "style.md"), vis.get("ai_label", True) is not False)


def limit_cores(limits: list[str]) -> list[tuple[str, str]]:
    """「不写」里每项拿一个能在正文里搜的词：「导师的私事」→「导师」，「组里的事」→「组里」。"""
    out = []
    for item in limits:
        for part in re.split(r"[、，,；;]", item):
            part = re.sub(r"（[^）]*）|\([^)]*\)", "", part).strip().rstrip("等。")
            # 「用『某城商行』」「标【待补】」「不贬低…」这类是写法规矩，不是能在正文里搜的词
            if not part or re.search(r"[「【]", part) or part.startswith(("不", "用", "标", "转化", "写")):
                continue
            core = part.split("的", 1)[0] if "的" in part else part
            if len(core) >= 2 and core not in ("数据", "内容", "东西", "事情", "任何形式", "案例", "对话不写"):
                out.append((part, core))
    return out


# ---------------------------------------------------------------- 检查


def where(piece: Piece, n: int | None) -> str:
    return f"{piece.rel} 第 {n} 行" if n else piece.rel


def check_privacy(rep: Report, piece: Piece, prof: Profile) -> None:
    own = "".join(prof.own_names)
    for n, ln in piece.lines():
        for f in zp.detect(ln):
            if f.kind in ("称呼", "单位") and (f.value in own or any(f.value in nm or nm in f.value for nm in prof.own_names)):
                continue
            if f.kind == "单位" and not prof.hide_org:
                continue
            lv = PRIVACY_LEVEL.get(f.kind, "⚠")
            if f.kind == "账号" and piece.platform in NO_LINK_PLATFORMS:
                lv = "✗"
            what = "密钥" if f.kind == "密钥" else "个人信息"
            rep.add(lv, where(piece, n), what, f"{f.why}「{zp.mask(f.value, f.kind)}」：{PRIVACY_FIX.get(f.kind, '确认能公开，不能就删掉')}")
    for mk in zp.marks_in(piece.text, head=True, max_lines=5):
        rep.add("✗", piece.rel, "密级", f"有「{mk}」字样：涉密或内部材料不能公开发")


def hits(piece: Piece, *rxs: re.Pattern):
    """每行一条：(行号, 「a」「b」)，同一行的多个命中合在一起。"""
    for n, ln in piece.lines():
        found = list(dict.fromkeys(m.group(0) for rx in rxs for m in rx.finditer(ln)))
        if found:
            yield n, "「" + "」「".join(found) + "」"


def check_rules(rep: Report, piece: Piece, prof: Profile) -> None:
    for n, h in hits(piece, ACADEMIC):
        rep.add("✗", where(piece, n), "学术不端", f"{h}：代写、代发、包录用一类说法平台禁止，也可能违法；就算是在批评它，也换个说法（如「找人代劳」）")
    for n, h in hits(piece, UNPUBLISHED):
        rep.add("⚠", where(piece, n), "未发表成果", f"{h}：像是在讲还没发表的成果。发表前公开可能影响投稿、违反课题组规定；只讲经历和方法，不放具体数据、图、配方和参数")
    for n, h in hits(piece, *GROUP):
        rep.add("⚠", where(piece, n), "课题组", f"{h}：像是课题组内部或导师的事。确认导师和组里同意公开，不确定就删掉")
    text = piece.text
    m = ck.SELF_AI.search(text)
    if m:
        rep.add("✗", piece.rel, "用语", f"出现了「{m.group(0)}」，要以本人的口吻写")
    for n, ln in piece.lines():
        for r in zm.PROMISE:
            for m in r.rx.finditer(ln):
                h = m.group(0) + (re.match(r"\s*[万千wWkK]", ln[m.end():]) or re.match("", "")).group(0)
                if not ACADEMIC.search(h):
                    rep.add("✗", where(piece, n), "承诺", f"「{h.strip()}」（{r.label}）：{r.fix}")
        for r in zm.ABSOLUTE:
            for m in r.rx.finditer(ln):
                if m.group(0) == "最好" and not ln[m.end():m.end() + 1] == "的":
                    continue
                if re.search(r"(不是|并非|未必|不一定|不算|称不上)$", ln[max(0, m.start() - 4):m.start()]):
                    continue
                rep.add("⚠", where(piece, n), "广告法", f"「{m.group(0)}」：{r.fix}")
    for n, h in hits(piece, EXTRA_ABSOLUTE):
        rep.add("⚠", where(piece, n), "广告法", f"{h}：广告法禁止的绝对化说法，拿不出可查证的依据就删掉")
    for n, h in hits(piece, MEDICAL):
        rep.add("⚠", where(piece, n), "医疗功效", f"{h}：医疗功效说法平台审核很严，非医疗资质账号别写")
    for n, h in hits(piece, FINANCE):
        rep.add("⚠", where(piece, n), "金融", f"{h}：荐股、保本一类说法平台不允许")
    if piece.platform in NO_LINK_PLATFORMS:
        for n, h in hits(piece, LEAD):
            rep.add("⚠", where(piece, n), "导流", f"{h}：{piece.platform}里放微信、二维码、引导私信会被限流；想让人找到写「公众号同名」")
    com = [(n, h) for n, h in hits(piece, COMMERCIAL)]
    if com:
        locs = "、".join(f"第 {n} 行{h}" for n, h in com[:4]) + ("…" if len(com) > 4 else "")
        if prof.institution:
            rep.add("⚠", piece.rel, "体制内", f"{locs}：档案里身份是「{prof.institution}」。有偿推广、付费咨询这类兼职收入，很多单位要报批或不允许，先查清本单位规定")
        else:
            rep.add("⚠", piece.rel, "商业合作", f"{locs}：收了钱或拿了东西的推广，要按平台规定标「广告」或走平台的合作功能（小红书是蒲公英）；没有合作就不用管")


def check_sources(rep: Report, piece: Piece, units, standalone: bool, external: list[tuple[str, str]]) -> None:
    for n, ln in piece.lines():
        for s in zm.sentences(ln) or [ln]:
            m = CLAIM.search(s)
            if m and not NAMED.search(s):
                rep.add("⚠", where(piece, n), "出处", f"「{m.group(0)}」没说是哪项研究、哪个机构：写明出处（期刊、机构、年份），找不到出处就删掉")
        for m in FAMOUS.finditer(ln):
            rep.add("⚠", where(piece, n), "引用", f"「{m.group(0)}」：名人名言常被张冠李戴，核对原始出处，核不到就删掉")
    if piece.platform not in ("卡片", "视频") and external:
        c = zm.canon(piece.text)
        missing = [f"「{title}」" + (f"（{pub}）" if pub else "") for title, pub in external
                   if not ((pub and zm.canon(pub) in c) or zm.canon(title)[:12] in c)]
        if missing:
            rep.add("⚠", piece.rel, "出处", "选题来自" + "、".join(missing) + "，这一版没提出处。用了别人的观点、数字，用文字注明来源（如「Nature 上的一篇文章」）")
    clean = piece.text
    for f in zp.detect(clean):
        clean = clean.replace(f.value, " ")
    ok, bad = ck.number_check(clean, units)
    rep.numbers.append((piece, ok))
    for s in bad:
        if standalone:
            rep.ask(f"数字「{s}」（{piece.rel}）：没有素材可对，本人核对出处")
        else:
            rep.add("✗", piece.rel, "数字", f"{s} 在主稿、素材、档案、旧文里都找不到：照主稿和素材改；是本人说的，记进 素材/本人口述.md")
    for lbl, para in ck.long_copies(piece.text, units):
        rep.add("⚠", piece.rel, "版权", f"有一大段和{lbl}一字不差（「{para}…」）：别人写的要用自己的话讲，引用的注明出处")


def check_limits(rep: Report, pieces: list[Piece], prof: Profile) -> None:
    for part, core in limit_cores(prof.limits):
        locs = [where(p, n) for p in pieces for n, ln in p.lines() if core in ln]
        if locs:
            rep.ask(f"档案里「不写 / 不能公开」：{part}。正文提到「{core}」{len(locs)} 处（{'、'.join(locs[:4])}{'…' if len(locs) > 4 else ''}），确认没碰到")
    if prof.limits:
        rep.ask("档案里「不写 / 不能公开」的：" + "；".join(prof.limits) + "。主稿、各版本、卡片和视频都确认一遍")


def own_content(pack: Path) -> tuple[int, int]:
    """(本人口述条数, 写作依据里来自本人的条数)。"""
    oral = zm.bullet_items(zm.strip_comments(read(pack / ck.SRC_DIR / ck.ORAL)))
    _, basis = draft_parts(read(pack / "draft.md"))
    mine = [b for b in zm.bullet_items(basis) if re.search(r"本人口述|旧文|档案|本人", b)]
    return len(oral), len(mine)


def ai_items(rep: Report, pack: Path, pieces: list[Piece], prof: Profile) -> None:
    costs = pack / "costs.csv"
    ai_bg = False
    if costs.exists():
        with costs.open(encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        ai_bg = any(r.get("状态") == "成功" and r.get("技能", "zhiyan-cover-card") == "zhiyan-cover-card" for r in rows)
    ai_bg = ai_bg or bool(re.search(r"^\s*-\s*背景：\s*bg-\d+", read(pack / "images" / "cards.md"), re.M))
    videos = [p for p in (pack / "video").glob("*.mp4")] if (pack / "video").is_dir() else []
    if ai_bg and not prof.ai_label:
        rep.add("⚠", "IP档案/visual.json", "AI 标注", "封面用了 AI 画的背景，但 ai_label 关了，图上不会标「AI 生成」。平台要求标注，改回 true 重新出图")
    what = "文字是 AI 按你的档案和素材起草的" + ("，封面背景是 AI 画的" if ai_bg else "") + ("，视频配音是 AI 合成的" if videos else "")
    rep.ask(f"AI 生成内容声明：{what}。发的时候按平台规定主动声明：")
    plats = [p.platform for p in pieces]
    say = {
        "小红书": "小红书：发布页「内容类型声明」（有的版本叫「笔记内容声明」）勾「笔记含AI合成内容」；只在正文写一句不算",
        "公众号": "公众号：编辑器里有「AI 生成内容」一类的声明就勾上；找不到的，文末写一句「本文由 AI 辅助写作」",
        "知乎": "知乎：创作声明里选和 AI 辅助创作相关的一项",
        "口播": "视频号 / 抖音：发布页勾「内容由 AI 生成」一类的声明（文案、配音、画面用了 AI 都算）",
        "视频": "视频号 / 抖音：发布页勾「内容由 AI 生成」一类的声明（文案、配音、画面用了 AI 都算）",
        "主稿": "各平台都有 AI 内容声明，发哪个平台就按哪个平台的勾",
    }
    for pl in dict.fromkeys(plats):
        if pl in say:
            rep.ask("　" + say[pl])


def image_items(rep: Report, pack: Path) -> list[Path]:
    idir = pack / "images"
    imgs = sorted(p for p in idir.iterdir() if p.suffix.lower() in IMG_EXT) if idir.is_dir() else []
    others = [p for p in imgs if not GENERATED_IMG.match(p.name)]
    if others:
        rep.ask(f"图片版权：images/ 里有 {len(others)} 张不是程序出的图（{'、'.join(p.name for p in others[:5])}{'…' if len(others) > 5 else ''}）。"
                "别人的图、网上找的图要有授权或注明出处；论文里的图注明期刊和作者")
    return imgs


# ---------------------------------------------------------------- 命令


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        ws = zm.find_workspace(a.workspace)
        pd = zm.profile_dir(ws)
        print(f"  ✓ IP 档案：{pd}")
        lib = ws / zm.LIBRARY_DIR
        n = len([p for p in lib.iterdir() if p.is_dir()]) if lib.is_dir() else 0
        print(f"  · 内容库：{lib}（{n} 条内容）")
    except zm.UserError as e:
        print(f"  · {e}")
        print("  没有 IP 档案也能查，但查不了档案里「不写」的内容、体制内的规定和本人的账号名。")
    print("程序只在本机读文件，不联网、不上传、不调用模型、不花钱。")
    print("结论：可以检查。")
    return 0


def cmd_check(a) -> int:
    target = Path(a.target).expanduser().resolve()
    if not target.exists():
        raise zm.UserError(f"找不到：{a.target}")
    standalone = target.is_file() and not ((target.parent / "brief.md").exists() or target.name == "draft.md"
                                           or target.parent.name in ("platforms", "images", "video", "素材"))
    if standalone:
        try:
            text = zm.read_doc(target)
        except zm.UserError:
            raise
        pack = target.parent
        pieces = [Piece(f"文章（{target.name}）", "文章", target.name, blank_comments(text))]
        out = target.with_name(f"{target.stem}-{REPORT}")
        ws = zm.find_workspace(a.workspace) if a.workspace else zm.find_workspace_of_pack(target.parent)
    else:
        pack = target.parent if target.is_file() else target
        if pack.name in ("platforms", "images", "video", "素材"):
            pack = pack.parent
        pieces = pack_pieces(pack)
        if not pieces:
            raise zm.UserError(f"{pack} 里没有要发的文字（platforms/ 里的平台版本、draft.md、images/cards.md）。单篇文章请直接给文件")
        out = pack / REPORT
        ws = zm.find_workspace(a.workspace) if a.workspace else zm.find_workspace_of_pack(pack)
    prof = load_profile(ws)
    rep = Report()

    draft_full = read(pack / "draft.md") if not standalone else ""
    extra = [("主稿 draft.md", draft_parts(draft_full)[0])] if draft_full else []
    units_all = ck.source_units(pack, prof.pd, extra)
    external = []
    if not standalone:
        secs = zm.sections(zm.strip_comments(read(pack / "brief.md")))
        for s in zm.bullet_items(zm.find_section(secs, "选题来源")):
            if not re.search(r"https?://", s):
                continue
            s = re.sub(r"^[A-Za-z]*\d+[：:]\s*", "", re.sub(r"https?://\S+", "", s)).strip()
            m = re.match(r"(.+?)（([^，,）]+)", s)
            title, pub = (m.group(1).strip(), m.group(2).strip()) if m else (s, "")
            if title:
                external.append((title, pub))

    for p in pieces:
        units = [u for u in units_all if not (p.platform == "主稿" and u[0] == "主稿 draft.md")]
        check_privacy(rep, p, prof)
        check_rules(rep, p, prof)
        check_sources(rep, p, units, standalone, external)
        ph = zm.placeholders(p.text)
        if ph:
            rep.add("✗", p.rel, "待填写", f"{len(ph)} 处【待填写】还没补：" + "；".join(dict.fromkeys(ph))[:120])

    if not prof.pd:
        rep.ask("没找到 IP 档案：档案里「不写」的内容、体制内规定、本人账号名都没法对，本人自己把关")
    check_limits(rep, pieces, prof)
    if prof.institution:
        rep.ask(f"体制内：档案里身份是「{prof.institution}」。开号、接推广、收打赏和付费咨询前，查清单位对兼职和有偿活动的规定；"
                "稿子里别用单位名义、别透露工作内容")

    if not standalone:
        oral, mine = own_content(pack)
        if not oral and not mine:
            rep.add("⚠", "整篇", "同质化", "这篇没有本人口述，写作依据里也没有来自本人经历或旧文的：只是改写公开资料，和别人写的会很像，"
                    "平台对同质化内容会限流。加一段自己的经历、看法或做法，记进 素材/本人口述.md 再改稿")
        else:
            _, basis = draft_parts(draft_full)
            said = [b.rsplit("：", 1)[0] for b in zm.bullet_items(basis) if "本人口述" in b]
            if said:
                rep.ask(f"本人口述的 {len(said)} 条（draft.md「写作依据」）：" + "；".join(s[:30] for s in said) + "。看一眼有没有写错、有没有说过头")
        ai_items(rep, pack, pieces, prof)
        imgs = image_items(rep, pack)
    else:
        if zm.measure(pieces[0].text).get("每千字我", 0) < 2:
            rep.add("⚠", pieces[0].rel, "同质化", "通篇几乎没有「我」：像是资料汇编。加一段自己的经历或看法，和别人写的才不一样")
        rep.ask("AI 生成内容声明：用 AI 起草或改写过的，发的时候按平台规定勾选 AI 声明（小红书「笔记含AI合成内容」、公众号「AI 生成内容」、知乎创作声明）")
        imgs = []
    key_found = any(it[2] == "密钥" for it in rep.items)
    rep.ask("密钥和账号（必查）：文字里" + ("查到了，见上面「必须改」" if key_found else "没查到 API Key、令牌、密码")
            + "；截图、录屏、配图里的 Key、后台地址、聊天记录里别人的信息，程序看不到，本人逐张看一眼"
            + (f"（images/ 里 {len(imgs)} 张）" if imgs else ""))
    rep.ask("平台规则：自己手动发，别用自动发布、批量发布工具（会被警告、限流）")

    return write_report(rep, pack, pieces, out, standalone)


def write_report(rep: Report, pack: Path, pieces: list[Piece], out: Path, standalone: bool) -> int:
    order = {"✗": 0, "⚠": 1}
    items = sorted(rep.items, key=lambda i: order[i[0]])
    x = sum(i[0] == "✗" for i in items)
    w = len(items) - x
    n_confirm = sum(not c.startswith("　") for c in rep.confirm)
    verdict = f"有 {x} 处必须改" if x else "可以发" + (f"，另有 {w} 处建议改" if w else "")
    title = ""
    for p in pieces:
        m = re.search(r"^#\s+(.+)$", p.text, re.M)
        if m:
            title = m.group(1).strip()
            break
    md = [f"# 发布前检查：{title or pack.name}", "",
          f"生成于 {datetime.now():%Y-%m-%d %H:%M}。内容改过的，重新检查。", "",
          "查了：" + "、".join(p.label for p in pieces), "",
          f"结论：**{verdict}**。发之前本人确认 {n_confirm} 项。", ""]
    md += ["## ✗ 必须改", ""] + ([f"- {wh} · {what}：{msg}" for lv, wh, what, msg in items if lv == "✗"] or ["- 没有"]) + [""]
    md += ["## ⚠ 建议改", ""] + ([f"- {wh} · {what}：{msg}" for lv, wh, what, msg in items if lv == "⚠"] or ["- 没有"]) + [""]
    md += ["## 发之前本人确认", ""] + [(f"  - {c.strip()}" if c.startswith("　") else f"- [ ] {c}") for c in rep.confirm] + [""]
    nums = [(p, ok) for p, ok in rep.numbers if ok]
    if nums:
        md += ["## 数字出处", ""]
        for p, ok in nums:
            md.append(f"- {p.rel}：" + "；".join(f"{s}（{'、'.join(locs[:2])}）" for s, locs in ok))
        md.append("")
    md += ["## 程序查不了的", "",
           "- 事实本身对不对：程序只看数字在素材里有没有、说法有没有出处，不能证明内容是真的",
           "- 图片和视频画面里的内容（截图里的个人信息、密钥、别人的图）",
           "- 时政、宗教、民族、灾难事故、疫情等话题：平台审核严，程序不查，本人把关",
           "- 平台规则会变：以发布页当时的提示为准", "",
           "程序和 Codex 都不替你发布。"]
    out.write_text("\n".join(md) + "\n", encoding="utf-8")

    print(f"{'文章' if standalone else '内容包'}：{pack if not standalone else pieces[0].rel}")
    print("查了：" + "、".join(p.label for p in pieces))
    for lv, wh, what, msg in items:
        print(f"  {lv} {wh} · {what}：{msg}")
    print(f"本人确认 {n_confirm} 项（见报告「发之前本人确认」）")
    print(f"结论：{verdict}。报告：{out}")
    return 2 if x else 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="publish_check.py", description="发布前检查")
    sub = p.add_subparsers(dest="command", required=True)
    s = sub.add_parser("doctor", help="检查运行环境")
    s.add_argument("--workspace")
    s = sub.add_parser("check", help="检查内容包或单篇文章，写 check.md")
    s.add_argument("target", help="内容包文件夹，或一篇文章（.md / .txt / .docx / .html）")
    s.add_argument("--workspace")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "check": cmd_check}[a.command]
    try:
        return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
