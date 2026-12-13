"""公众号写作·排版：读文章（标题、摘要、作者、正文），核对标题和摘要字数、标题党、诱导分享关注、极限词、外链点不了、本地图片、段落太长、没小标题、占位符；把 Markdown 排成带内联样式、能直接粘进公众号编辑器的网页。"""
from __future__ import annotations

import re
from html import escape
from pathlib import Path

import hk_route as hk

TITLE_MAX, DIGEST_MAX, AUTHOR_MAX, BODY_MAX = 64, 120, 8, 20000
EXTREME = (r"(全网|全国|全球|行业|业内|史上|销量|全平台)(第一|最)",
           r"最(好|佳|强|优|全|权威|专业|有效|便宜|低价|先进|划算|好用|实惠)(?![^，。！？\n]{0,4}(之一|的时候|的办法是|的方式是))",
           r"(唯一|顶级|极致|国家级|万能|绝无仅有|史无前例)(?!的?(方法|选择|办法)是)",
           r"100\s*[%％]\s*(有效|成功|通过|保证|纯|天然)",
           r"首个|首家|独家|王牌|NO\.?\s?1\b|TOP\s?1\b|第一品牌|全网最低|史上最低|零风险|无副作用")
CLICKBAIT = re.compile(r"震惊|惊呆|吓尿|刚刚|突发|速看|必看|必转|赶紧看|马上删|快删|紧急扩散|紧急通知|再不看就|看完沉默|"
                       r"99\s*[%％]\s*的人(都)?不知道|不转不是|千万别|太可怕|后悔死|赶快收藏|内部消息|即将删除|错过后悔")
INDUCE = re.compile(r"转发(到|至)?朋友圈|分享(到|至)?朋友圈|集赞|转发有礼|分享有礼|转发(\d+|[一二三四五六七八九十]+)个?群|"
                    r"关注(后|即可|就)(领取|获取|免费|送)|关注公众号(领取|获取|免费|送)|不转不是|转给你|转发给.{0,6}(?:在乎|关心|爱)的人|点赞(后|就)(领取|送)|"
                    r"在看(后|就)(领取|送)|回复.{0,6}(即可|就能)?(领取|获取)")
EFFECT = re.compile(r"治疗|治愈|根治|药到病除|疗效|抗癌|防癌|降血压|降血糖|降血脂|替代药物|包治")
MONEY = re.compile(r"月入\s*[\d一二三四五六七八九十几]+\s*[万千wW]|躺赚|稳赚|保证赚|一夜暴富|(?:包|保证)(?:过|上岸|录取|拿证)")
PLACE = re.compile(r"×{2,}|[xX]{3,}|_{3,}|某某|【待[^】]{0,10}】|（待补充）|\(待补充\)|TODO|TBD", re.I)
AI_MADE = re.compile(r"AI\s*(生成|绘制|作图|画的)|由\s*AI|AIGC|数字人", re.I)
IMG = re.compile(r"^!\[([^\]]*)\]\(([^)\s]+)(?:\s+\"[^\"]*\")?\)$")
LINK = re.compile(r"(?<!!)\[([^\]]+)\]\(([^)\s]+)\)")
THEMES = {
    "青": ("#0E9F9A", "#E7F6F5"), "绿": ("#2E7D4F", "#EAF4EE"), "蓝": ("#2F6FD6", "#EAF1FC"),
    "橙": ("#D9690B", "#FDF0E4"), "红": ("#C8302F", "#FBEAEA"), "紫": ("#7B4FC4", "#F1ECFA"), "黑": ("#333333", "#F3F3F3"),
}
INK, INK2, INK3, LINE = "#333333", "#555555", "#888888", "#E5E5E5"


def chars(s):
    return len(re.sub(r"\s", "", s or ""))


def plain(md):
    """去掉 Markdown 记号，用来数字数"""
    t = re.sub(r"^```.*?^```", "", md, flags=re.M | re.S)
    t = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", t)
    t = LINK.sub(r"\1", t)
    t = re.sub(r"^\s*(#{1,6}|>|[-*+]|\d+[.)、])\s*", "", t, flags=re.M)
    t = re.sub(r"\*\*|__|`|^\|.*\|$", "", t, flags=re.M)
    return t


def extreme(t):
    spans = sorted((m.start(), m.end()) for pat in EXTREME for m in re.finditer(pat, t, re.I))
    merged = []
    for a, b in spans:
        if merged and a < merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], b)
        else:
            merged.append([a, b])
    return list(dict.fromkeys(t[a:b] for a, b in merged))


def parse(text):
    """开头几行「标题：」「摘要：」「作者：」可写可不写；没写标题时第一个「# 」当标题"""
    meta = {"标题": "", "摘要": "", "作者": "", "原文链接": ""}
    lines = text.splitlines()
    body, head = [], True
    for x in lines:
        t = x.strip()
        m = re.match(r"^(标题|摘要|作者|原文链接|阅读原文)\s*[:：]\s*(.*)$", t)
        if head and m:
            meta["原文链接" if m[1] == "阅读原文" else m[1]] = m[2].strip()
            continue
        if head and not t:
            continue
        if head and not meta["标题"] and re.match(r"^#\s+\S", t):
            meta["标题"] = t[1:].strip()
            continue
        head = False
        body.append(x.rstrip())
    while body and not body[0].strip():
        body.pop(0)
    return meta, "\n".join(body).strip()


def title_issues(t):
    out = []
    n = chars(t)
    if not n:
        return [("✘", "没写标题", "第一行写「标题：…」或者「# 标题」")]
    if n > TITLE_MAX:
        out.append(("✘", f"标题 {n} 个字，公众号最多 {TITLE_MAX} 个字", "改短"))
    elif n > 30:
        out.append(("提醒", f"标题 {n} 个字", "消息列表和转发卡片里大概只显示两行，后面的看不到；最要紧的词放前面"))
    elif n < 6:
        out.append(("提醒", f"标题只有 {n} 个字", "说清楚这篇讲什么、读者能得到什么，常见是 15～30 个字"))
    hit = list(dict.fromkeys(m[0] for m in CLICKBAIT.finditer(t)))
    if hit:
        out.append(("✘", f"标题有标题党的说法：{'、'.join(hit[:4])}", "平台会限制推荐，严重的删文；换成具体说这篇讲了什么"))
    hit = extreme(t)
    if hit:
        out.append(("✘", f"标题有极限词：{'、'.join(hit[:4])}", "广告法不许用绝对化用语"))
    if re.search(r"[!！]{2,}|[?？]{2,}", t):
        out.append(("提醒", "标题连着用了几个感叹号或问号", "一个就够"))
    return out


def check(meta, body):
    out = []
    out += title_issues(meta["标题"])
    d = meta["摘要"]
    if not d:
        out.append(("提醒", "没写摘要", "开头写一行「摘要：…」，转发到聊天和朋友圈时显示；不写的话默认取正文前 54 个字"))
    elif chars(d) > DIGEST_MAX:
        out.append(("✘", f"摘要 {chars(d)} 个字，最多 {DIGEST_MAX} 个", "改短"))
    if meta["作者"] and len(meta["作者"]) > AUTHOR_MAX:
        out.append(("✘", f"作者「{meta['作者']}」超过 {AUTHOR_MAX} 个字", "后台作者栏最多 8 个字（以后台提示为准）"))
    txt = plain(body)
    n = chars(txt)
    if n > BODY_MAX:
        out.append(("✘", f"正文 {n} 个字，公众号正文最多 2 万字", "拆成上下两篇"))
    elif n < 300:
        out.append(("提醒", f"正文只有 {n} 个字", "短文也可以发，确认是不是没写完"))
    heads = re.findall(r"^#{2,4}\s+\S", body, flags=re.M)
    if n > 1500 and not heads:
        out.append(("提醒", f"{n} 个字没有小标题", "手机上读长文要有小标题分段，每 400～800 字加一个「## 小标题」"))
    long_p = [p for p in re.split(r"\n\s*\n", body) if not p.lstrip().startswith(("|", "```", "!")) and chars(plain(p)) > 200]
    if long_p:
        out.append(("提醒", f"有 {len(long_p)} 段超过 200 字：「{plain(long_p[0]).strip()[:14]}…」", "手机一屏放不下一段会很累，拆成两三段"))
    imgs = [m[2] for m in (IMG.match(x.strip()) for x in body.splitlines()) if m]
    local = [x for x in imgs if not re.match(r"https?://", x)]
    if local:
        out.append(("提醒", f"有 {len(local)} 张本地图片", "复制粘贴带不过去，排好的网页里标了位置，到编辑器里在那儿重新插图"))
    links = [(a, u) for a, u in LINK.findall(body)]
    outer = [u for _, u in links if not re.match(r"https?://mp\.weixin\.qq\.com/", u)]
    if outer:
        out.append(("提醒", f"有 {len(outer)} 个外部链接", "公众号正文里只有公众号文章的链接能点，别的网址排版时放到文末「参考链接」；要放一个能点的外链用「阅读原文」"))
    raw = re.findall(r"(?<![(\[])https?://[^\s)）]+", re.sub(r"\]\([^)]*\)", "]", body))
    if raw:
        out.append(("提醒", f"正文里直接写了网址：{raw[0][:40]}", "读者点不了，也不好复制；不要紧的删掉，要紧的放文末或者「阅读原文」"))
    allt = meta["标题"] + "\n" + meta["摘要"] + "\n" + txt
    hit = extreme(txt)
    if hit:
        out.append(("✘", f"正文有极限词：{'、'.join(hit[:6])}", "广告法不许说最、第一、顶级；推广文尤其要注意，换成具体的数字和对比"))
    hit = list(dict.fromkeys(m[0] for m in INDUCE.finditer(allt)))
    if hit:
        out.append(("✘", f"有诱导分享、诱导关注的说法：{'、'.join(hit[:5])}", "要求转发朋友圈、集赞、关注后才给东西，平台会删文甚至封号；「觉得有用可以转给朋友」这种不带条件的可以"))
    hit = list(dict.fromkeys(m[0] for m in CLICKBAIT.finditer(txt[:300])))
    if hit:
        out.append(("提醒", f"开头有标题党的说法：{'、'.join(hit[:4])}", "平台会按标题党限制推荐"))
    hit = list(dict.fromkeys(m[0] for m in EFFECT.finditer(allt)))
    if hit:
        out.append(("✘", f"有疗效用语：{'、'.join(hit[:5])}", "不是药品、医疗器械不能说治病；健康科普写清楚依据、不推荐具体产品"))
    hit = list(dict.fromkeys(m[0] for m in MONEY.finditer(allt)))
    if hit:
        out.append(("✘", f"有收益、结果承诺：{'、'.join(hit[:5])}", "月入几万、躺赚、包过这类说法平台重点处罚，也可能违反广告法"))
    ph = sorted({m[0] for m in PLACE.finditer(allt)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    if AI_MADE.search(allt):
        out.append(("提醒", "文章用了 AI 生成的内容", "发表时在「声明」里选「内容由 AI 生成」"))
    if re.search(r"(?:转载|来源|摘自|引自|原文作者)\s*[:：]|转载自|转自", txt):
        out.append(("提醒", "有转载、引用的内容", "转别人的文章要先取得授权，标明作者和出处；这篇不能勾「原创」"))
    return out


# ---------------------------------------------------------------- html

def _inline(s, c, notes):
    s = escape(s, quote=False)

    def link(m):
        a, u = m[1], m[2]
        if re.match(r"https?://mp\.weixin\.qq\.com/", u):
            return f'<a href="{escape(u)}" style="color:{c[0]};text-decoration:none;border-bottom:1px solid {c[0]};">{a}</a>'
        if u not in notes:
            notes.append(u)
        return f'{a}<sup style="color:{c[0]};font-size:11px;">[{notes.index(u) + 1}]</sup>'
    s = re.sub(r"(?<!!)\[([^\]]+)\]\(([^)\s]+)\)", link, s)
    s = re.sub(r"\*\*(.+?)\*\*|__(.+?)__", lambda m: f'<strong style="color:{c[0]};font-weight:bold;">{m[1] or m[2]}</strong>', s)
    s = re.sub(r"(?<![*\w])\*(?!\s)(.+?)(?<!\s)\*(?![*\w])", r'<em style="font-style:italic;">\1</em>', s)
    s = re.sub(r"`([^`]+)`", r'<code style="padding:1px 4px;background:#F2F3F5;border-radius:3px;font-size:14px;color:#C7254E;">\1</code>', s)
    s = re.sub(r"==(.+?)==", lambda m: f'<span style="background:{c[1]};padding:0 2px;">{m[1]}</span>', s)
    return s


def to_html(body, theme="青", base=Path(".")):
    """返回 (正文 HTML, 本地图片列表)。全部用内联样式，公众号编辑器会去掉 class 和 <style>"""
    c = THEMES.get(theme) or THEMES["青"]
    S = {
        "wrap": f"font-size:15px;line-height:1.8;color:{INK};letter-spacing:0.5px;word-wrap:break-word;",
        "p": "margin:0 0 16px;text-align:justify;",
        "h2": f"margin:32px 0 16px;padding-left:10px;border-left:4px solid {c[0]};font-size:18px;font-weight:bold;color:{INK};line-height:1.5;",
        "h3": f"margin:24px 0 12px;font-size:16px;font-weight:bold;color:{c[0]};line-height:1.5;",
        "quote": f"margin:0 0 16px;padding:12px 16px;background:{c[1]};border-left:3px solid {c[0]};color:{INK2};font-size:14px;line-height:1.75;",
        "ul": "margin:0 0 16px;padding-left:22px;", "li": "margin:0 0 6px;",
        "img": "display:block;max-width:100%;height:auto;margin:0 auto 16px;border-radius:4px;",
        "cap": f"margin:-8px 0 16px;text-align:center;font-size:13px;color:{INK3};",
        "slot": f"margin:0 0 16px;padding:28px 12px;border:1px dashed {c[0]};text-align:center;color:{c[0]};font-size:14px;background:{c[1]};",
        "hr": f"margin:28px auto;width:60%;border:0;border-top:1px solid {LINE};",
        "pre": "margin:0 0 16px;padding:12px;background:#F6F8FA;border-radius:4px;font-size:13px;line-height:1.6;overflow-x:auto;white-space:pre-wrap;word-break:break-all;font-family:Menlo,Consolas,monospace;color:#24292E;",
        "table": "width:100%;margin:0 0 16px;border-collapse:collapse;font-size:14px;",
        "th": f"padding:6px 8px;border:1px solid {LINE};background:{c[1]};font-weight:bold;text-align:left;",
        "td": f"padding:6px 8px;border:1px solid {LINE};",
        "notes": f"margin:32px 0 0;padding-top:12px;border-top:1px solid {LINE};font-size:12px;line-height:1.7;color:{INK3};word-break:break-all;",
    }
    out, notes, local = [f'<section style="{S["wrap"]}">'], [], []
    para, lst, quote = [], None, []
    lines = body.splitlines()

    def flush():
        nonlocal para, lst, quote
        if para:
            out.append(f'<p style="{S["p"]}">{"<br/>".join(_inline(x, c, notes) for x in para)}</p>')
            para = []
        if lst:
            tag, its = lst
            out.append(f'<{tag} style="{S["ul"]}">' + "".join(f'<li style="{S["li"]}">{_inline(i, c, notes)}</li>' for i in its) + f"</{tag}>")
            lst = None
        if quote:
            out.append(f'<p style="{S["quote"]}">{"<br/>".join(_inline(x, c, notes) for x in quote)}</p>')
            quote = []

    i = 0
    while i < len(lines):
        t = lines[i].strip()
        i += 1
        if t.startswith("```"):
            flush()
            code = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code.append(lines[i])
                i += 1
            i += 1
            out.append(f'<pre style="{S["pre"]}">{escape(chr(10).join(code))}</pre>')
            continue
        if not t:
            flush()
            continue
        if t.startswith("|") and i < len(lines) and re.fullmatch(r"\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?", lines[i].strip()):
            flush()
            rows = [t]
            i += 1
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(lines[i].strip())
                i += 1
            cells = [[x.strip() for x in r.strip("|").split("|")] for r in rows]
            h = "".join(f'<th style="{S["th"]}">{_inline(x, c, notes)}</th>' for x in cells[0])
            b = "".join("<tr>" + "".join(f'<td style="{S["td"]}">{_inline(x, c, notes)}</td>' for x in r) + "</tr>" for r in cells[1:])
            out.append(f'<table style="{S["table"]}"><thead><tr>{h}</tr></thead><tbody>{b}</tbody></table>')
            continue
        m = re.match(r"^(#{1,4})\s+(.+)$", t)
        if m:
            flush()
            k = "h2" if len(m[1]) <= 2 else "h3"
            out.append(f'<{k} style="{S[k]}">{_inline(m[2], c, notes)}</{k}>')
            continue
        m = IMG.match(t)
        if m:
            flush()
            alt, src = m[1], m[2]
            if re.match(r"https?://", src):
                out.append(f'<img src="{escape(src)}" alt="{escape(alt)}" style="{S["img"]}"/>')
            else:
                local.append(src)
                out.append(f'<p style="{S["slot"]}">【在这里插图：{escape(Path(src).name)}】</p>')
            if alt:
                out.append(f'<p style="{S["cap"]}">{escape(alt)}</p>')
            continue
        if re.fullmatch(r"-{3,}|\*{3,}|_{3,}", t):
            flush()
            out.append(f'<hr style="{S["hr"]}"/>')
            continue
        if t.startswith(">"):
            if para or lst:
                keep, quote = quote, []
                flush()
                quote = keep
            quote.append(t.lstrip(">").strip())
            continue
        m = re.match(r"^([-*+]|\d+[.)、])\s+(.+)$", t)
        if m:
            if para or quote:
                keep, lst = lst, None
                flush()
                lst = keep
            tag = "ol" if m[1][0].isdigit() else "ul"
            if lst and lst[0] != tag:
                flush()
            lst = lst or (tag, [])
            lst[1].append(m[2])
            continue
        if lst or quote:
            flush()
        para.append(t)
    flush()
    if notes:
        out.append(f'<p style="{S["notes"]}">参考链接<br/>' + "<br/>".join(f"[{k}] {escape(u)}" for k, u in enumerate(notes, 1)) + "</p>")
    out.append("</section>")
    return "\n".join(out), local


def page(meta, article, issues):
    t = escape(meta["标题"] or "（没写标题）")
    d = escape(meta["摘要"] or "（没写，默认取正文前 54 个字）")
    bad = [x for x in issues if x[0] == "✘"]
    warn = "".join(f"<br>✘ {escape(m)}" for _, m, _ in bad[:5])
    return f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>{t}</title></head>
<body style="margin:0;background:#EDEDED;font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif">
<div style="max-width:480px;margin:0 auto;padding:14px 16px;background:#FFF8E6;font-size:13px;line-height:1.7;color:#664D03">
用法：点「复制正文」，到公众号后台「新的创作 → 文章」的正文里粘贴。标题、作者、摘要另外填：<br>
标题：{t}<br>作者：{escape(meta["作者"]) or "（没写）"}<br>摘要：{d}{warn}<br>
虚线框是本地图片的位置，在编辑器里点那儿重新插图。
<br><button onclick="copyIt()" style="margin-top:8px;padding:6px 16px;font-size:14px">复制正文</button> <span id="ok"></span>
</div>
<div style="max-width:480px;margin:0 auto;background:#fff;padding:20px 16px 40px">
<h1 style="font-size:22px;line-height:1.4;margin:0 0 8px;color:#111">{t}</h1>
<p style="color:#576B95;font-size:14px;margin:0 0 22px">{escape(meta["作者"])}</p>
<div id="article">
{article}
</div></div>
<script>
function copyIt() {{
  var el = document.getElementById('article');
  var ok = false;
  try {{
    var r = document.createRange(); r.selectNodeContents(el);
    var s = window.getSelection(); s.removeAllRanges(); s.addRange(r);
    ok = document.execCommand('copy'); s.removeAllRanges();
  }} catch (e) {{ ok = false; }}
  document.getElementById('ok').textContent = ok ? '已复制，去编辑器粘贴' : '没复制成功，请手动全选正文复制';
}}
</script></body></html>
"""
