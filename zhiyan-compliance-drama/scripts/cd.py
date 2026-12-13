"""合规培训情景剧：把一张制度要点表排成能演、能拍、能考的企业培训情景剧——角色表、
先错后对的分场剧本、分镜表、1 天拍摄排期和考核题。全部在本机生成，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

# 开发时用 PYTHONPATH 指向 _common，打包后 hk_route.py 在 scripts 里；两种情况下都把
# 路由锚定到本技能目录，find / list 才能读到本技能的 references/routes.json。
hk.ROOT = Path(__file__).resolve().parent.parent

MAX_LINE = 25          # 每句台词最多 25 字
SPLIT_OVER = 20        # 总时长超过 20 分钟提示拆上下集

# 输入表：字段 -> 表头别名
COLS = [
    ("rule", ("制度名称", "制度名", "制度")),
    ("role", ("适用岗位", "适用对象", "适用人群", "岗位")),
    ("scene", ("违规场景", "风险场景", "问题场景", "场景")),
    ("wrong", ("错误做法", "错误操作", "错误行为", "常见错误")),
    ("right", ("正确做法", "正确操作", "规范做法", "应对做法")),
    ("consequence", ("后果", "影响", "风险后果", "处罚后果")),
    ("clause", ("条款依据", "制度条款", "条款", "依据")),
]
LABEL = {"rule": "制度名称", "role": "适用岗位", "scene": "违规场景", "wrong": "错误做法",
         "right": "正确做法", "consequence": "后果", "clause": "条款依据"}
REQUIRED = ("rule", "role", "scene", "wrong", "right", "consequence", "clause")

CAST = [
    ("小张", "本剧主角", "怕麻烦，想快点收工", "差不多得了。"),
    ("小李", "同班组同事", "想提醒又怕得罪人", "这样真行吗？"),
    ("王主管", "直属主管", "盯进度、要结果", "先把活干完。"),
    ("陈合规", "合规专员", "守住制度和底线", "不合规的活不能干。"),
]

GENERIC_OPTS = ["先按老习惯办，事后再补说明", "让同事代签，自己不去核对", "等领导问起再解释",
                "只做表面动作，不留下记录", "把问题推给下一个班次"]


# ---------- 读表 ----------

def nh(s):
    """表头归一：去括号、去空白。"""
    t = str(s or "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t)


def sval(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"[ \t　]+", " ", str(v)).strip()


def key_of(s):
    return re.sub(r"[\s　，。；、,.;:：!！?？]+", "", str(s or ""))


def read_rules(f):
    """读制度要点表，返回 [{row, rule, role, scene, wrong, right, consequence, clause}]。"""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx，CSV 请先另存为 Excel")

    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(min_row=1, max_row=15, values_only=True)]
        hrow, cols = None, {}
        for i, r in enumerate(rows):
            cells = [nh(c) for c in r]
            hit, used = {}, set()
            # 先认完全相同的表头，再认前缀，避免「制度条款」被当成「制度名称」
            for key, names in COLS:
                for j, c in enumerate(cells):
                    if j not in used and c in names:
                        hit[key] = j
                        used.add(j)
                        break
            for key, names in COLS:
                if key in hit:
                    continue
                for j, c in enumerate(cells):
                    if j not in used and c and any(c.startswith(n) for n in names):
                        hit[key] = j
                        used.add(j)
                        break
            if "rule" in hit and "scene" in hit:
                hrow, cols = i, hit
                break
        if hrow is None:
            continue

        missing = [LABEL[k] for k in REQUIRED if k not in cols]
        if missing:
            wb.close()
            raise hk.UserError(
                f"{f.name} 缺列：{'、'.join(missing)}。表头照这 7 列写："
                f"制度名称、适用岗位、违规场景、错误做法、正确做法、后果、条款依据")

        out = []
        for ri, r in enumerate(ws.iter_rows(min_row=hrow + 2, values_only=True), start=hrow + 2):
            if not any(v not in (None, "") for v in r):
                continue

            def g(k):
                j = cols.get(k)
                return sval(r[j]) if j is not None and j < len(r) else ""
            row = {k: g(k) for k, _ in COLS}
            if not any(row.values()):
                continue
            row["row"] = ri
            out.append(row)
        wb.close()
        if not out:
            raise hk.UserError(f"{f.name} 里只有表头，没有数据行；先跑 sample 造一份示例")
        return out
    wb.close()
    raise hk.UserError(f"{f.name} 里没认出表头。表头照这 7 列写："
                       f"制度名称、适用岗位、违规场景、错误做法、正确做法、后果、条款依据")


# ---------- 查问题 ----------

def check_issues(rules):
    """返回 [{row, scene, problems:[…]}]。"""
    issues, seen = [], {}
    for r in rules:
        probs = []
        if not r["rule"]:
            probs.append("制度名称空")
        if not r["scene"]:
            probs.append("违规场景空")
        if not r["role"]:
            probs.append("适用岗位空")
        if not r["right"]:
            probs.append("正确做法空")
        if not r["clause"]:
            probs.append("条款依据空")
        if not r["consequence"]:
            probs.append("后果空")
        k = key_of(r["scene"])
        if k:
            if k in seen:
                probs.append(f"场景与第 {seen[k]} 行重复")
            else:
                seen[k] = r["row"]
        if probs:
            issues.append({"row": r["row"], "scene": r["scene"], "problems": probs})
    return issues


def issue_counts(issues):
    c = {k: 0 for k in ("场景重复", "正确做法缺", "条款依据缺", "适用岗位空", "后果空",
                        "违规场景空", "制度名称空", "其他")}
    for it in issues:
        for p in it["problems"]:
            if p.startswith("场景与"):
                c["场景重复"] += 1
            elif p == "正确做法空":
                c["正确做法缺"] += 1
            elif p == "条款依据空":
                c["条款依据缺"] += 1
            elif p == "适用岗位空":
                c["适用岗位空"] += 1
            elif p == "后果空":
                c["后果空"] += 1
            elif p == "违规场景空":
                c["违规场景空"] += 1
            elif p == "制度名称空":
                c["制度名称空"] += 1
            else:
                c["其他"] += 1
    return c


def fmt_counts(c):
    parts = [f"{k} {v}" for k, v in c.items() if v]
    return "、".join(parts) if parts else "没有"


# ---------- 造场景 ----------

def clip(s, n=MAX_LINE):
    """整理成一行口语台词，保证不超过 n 字。"""
    t = re.sub(r"[\s　]+", "", str(s or "")).strip("。；;，,、 ")
    if len(t) > n - 1:
        t = t[:n - 1].rstrip("，、；;：:") + "…"
    return t if t.endswith(("。", "？", "！", "…")) else t + "。"


def plain(s, n):
    t = re.sub(r"[\s　]+", "", str(s or "")).strip("。；;，,、 ")
    return t if len(t) <= n else t[:n - 1] + "…"


def make_scene(no, r):
    scene = r["scene"] or "未命名场景"
    wrong = r["wrong"] or "先按老办法来，出了事再说"
    right = r["right"] or "按制度要求把关键动作重做一遍"
    consequence = r["consequence"] or "按规定追责，并在全公司通报"
    clause = r["clause"] or "制度原文（待补）"
    role = r["role"] or "相关岗位"
    head = clip(f"{scene}这事今天必须弄完")
    wrong_line = clip(wrong)
    blocks = [
        ("先错", [
            ("小张", head),
            ("小李", "制度里好像不是这么写的。"),
            ("小张", wrong_line),
            ("小李", "要不要先问下王主管？"),
            ("小张", "问来问去，活就干不完了。"),
        ][: 3 + (no - 1) % 3]),
        ("代价", [
            ("旁白", clip(f"一个月后检查发现：{consequence}")),
            ("王主管", "这事怎么处理，你说说。"),
            ("小张", "我以为问题不大。"),
        ]),
        ("复盘", [
            ("陈合规", "这条制度写得很清楚。"),
            ("陈合规", clip(f"依据是{clause}")),
            ("小张", "我当时只想着赶进度。"),
            ("陈合规", "赶进度不能拿合规换。"),
            ("小李", "以后我先提醒你。"),
        ]),
        ("正确做法", [
            ("旁白", "同样的场景，重来一次。"),
            ("小李", "这次先按制度来？"),
            ("小张", clip(right)),
            ("王主管", "对，就这么办。"),
            ("陈合规", "关键动作做到位才算合规。"),
        ]),
    ]
    return {
        "no": no, "rule": r["rule"] or "未命名制度", "role": role, "scene": scene,
        "wrong": wrong, "right": right, "consequence": consequence, "clause": clause,
        "src_row": r["row"], "duration": 3 + (no - 1) % 3, "blocks": blocks,
    }


def build_scenes(rules):
    """按违规场景合并（重复场景只排一场），返回 (scenes, warns)。"""
    scenes, index, warns = [], {}, []
    for r in rules:
        k = key_of(r["scene"])
        if k and k in index:
            base = scenes[index[k]]
            warns.append(f"第 {r['row']} 行与第 {base['src_row']} 行场景重复（{r['scene']}），已合并为一场")
            for f in ("role", "wrong", "right", "consequence", "clause"):
                if not base[f] and r[f]:
                    base[f] = r[f]
            continue
        s = make_scene(len(scenes) + 1, r)
        if k:
            index[k] = len(scenes)
        scenes.append(s)

    for i, s in enumerate(scenes, 1):
        s["no"] = i
        s["duration"] = 3 + (i - 1) % 3
    return scenes, warns


def total_minutes(scenes):
    return sum(s["duration"] for s in scenes)


def split_plan(scenes):
    """总时长超 20 分钟时，找最接近一半的拆分点，返回 (k, 上集分钟, 下集分钟)。"""
    total = total_minutes(scenes)
    if total <= SPLIT_OVER or len(scenes) < 2:
        return None
    cum, best = 0, None
    for k, s in enumerate(scenes[:-1], 1):
        cum += s["duration"]
        d = abs(cum - total / 2)
        if best is None or d < best[0]:
            best = (d, k, cum, total - cum)
    return best[1], best[2], best[3]


def all_lines(scene):
    return [line for _, lines in scene["blocks"] for _, line in lines]


def props_for(*texts):
    """按场景名、错误做法、后果的顺序找道具，先命中的优先。"""
    table = [
        (("投诉", "客服", "挂电话"), "电话、工单、耳机"),
        (("客户", "商业秘密", "名单"), "笔记本电脑、客户名单、手机"),
        (("数据", "网盘", "文件", "信息"), "笔记本电脑、U 盘、手机"),
        (("安全", "劳保", "防护", "车间"), "安全帽、防护手套、工牌"),
        (("廉洁", "购物卡", "礼品", "回扣"), "购物卡、登记表、信封"),
        (("采购", "供应商", "招标", "合同"), "采购申请单、合同、公章"),
        (("报销", "发票", "费用", "财务"), "发票、报销单、计算器"),
        (("考勤", "打卡", "请假"), "考勤机、工牌、请假单"),
    ]
    for t in texts:
        t = str(t or "")
        for keys, p in table:
            if any(k in t for k in keys):
                return p
    return "工牌、文件夹、制度手册"


# ---------- 分镜 / 排期 ----------

def shots(scene):
    total = scene["duration"] * 60
    weights = [0.10, 0.20, 0.18, 0.12, 0.22, 0.18]
    secs = [int(round(total * w)) for w in weights]
    secs[-1] = total - sum(secs[:-1])
    props = props_for(scene["scene"], scene["wrong"], scene["consequence"])
    wrong_txt = plain(scene["wrong"], 18)
    cost_txt = plain(scene["consequence"], 18)
    clause_txt = plain(f"依据是{scene['clause']}", 18)
    right_txt = plain(scene["right"], 18)
    first_line = scene["blocks"][0][1][2][1]
    n = scene["no"]
    return [
        (n, "全景", f"工作场所全景：{scene['scene']}，人物入场", "（环境声）",
         "先定环境，交代时间和地点", props, secs[0]),
        (n, "中景", "小张和小李在工位前对话", first_line,
         "手持跟拍，保留同期声", props, secs[1]),
        (n, "近景", f"小张{wrong_txt}", wrong_txt,
         "给关键动作和手部特写", props, secs[2]),
        (n, "特写", f"问题暴露：{cost_txt}", cost_txt,
         "定格两秒，接旁白", props, secs[3]),
        (n, "中近景", "陈合规和小张复盘对话", clause_txt,
         "正反打，注意眼神和停顿", "制度手册、笔记本", secs[4]),
        (n, "中景", "同样的场景再演一遍正确做法", right_txt,
         "同机位重拍，方便前后对比", props, secs[5]),
    ]


def fmt_clock(m):
    return f"{m // 60}:{m % 60:02d}"


def schedule_rows(scenes):
    n = len(scenes)
    morning_n = (n + 1) // 2
    rows = [["第 1 天", "上午 8:30–9:00", "—", "布景、走位、试拍",
             "A机（主机位）", "导演、摄影、全体演员", 30, "先拍空镜和环境音"]]
    t = 9 * 60
    for i, s in enumerate(scenes):
        if i == morning_n:
            t = 13 * 60 + 30
        period = "上午" if i < morning_n else "下午"
        end = t + s["duration"]
        rows.append(["第 1 天", f"{period} {fmt_clock(t)}–{fmt_clock(end)}", f"第 {s['no']} 场",
                     s["scene"], "A机（主机位）" if i % 2 == 0 else "B机（侧机位）",
                     "小张、小李、王主管、陈合规", s["duration"], "按分镜表 6 个镜头拍"])
        t = end + 10
    rows.append(["第 1 天", f"下午 {fmt_clock(max(t, 17 * 60))}–18:00", "—",
                 "补空镜、收工、备份素材", "A机（主机位）", "导演、摄影", 30,
                 "当天备份，按场次标素材"])
    return rows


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


def unique_roles(scenes):
    out = []
    for s in scenes:
        if s["role"] and s["role"] not in out:
            out.append(s["role"])
    return out


def rule_names(scenes):
    out = []
    for s in scenes:
        if s["rule"] and s["rule"] not in out:
            out.append(s["rule"])
    return out


def write_script_docx(out, scenes, src, warns):
    total = total_minutes(scenes)
    names = rule_names(scenes)
    roles = unique_roles(scenes)
    role_text = "、".join(roles[:3]) + ("等" if len(roles) > 3 else "")
    d = Doc()
    d.p("合规培训情景剧", 20, "黑体", True, center=True, after=2)
    d.p(f"{'、'.join(names[:3])}{'等' if len(names) > 3 else ''}　｜　{len(scenes)} 场　｜　"
        f"约 {total} 分钟　｜　本机生成，不联网", 9.5, color=(110, 110, 110), center=True, after=10)
    d.hint("本剧本只作企业内训材料，条款以公司正式发布的制度原文为准，不替代法务意见。")

    d.h("一、角色表")
    d.table(["角色", "身份", "动机", "口头禅"], [
        [c[0], c[1] + (f"（{role_text}）" if i == 0 and role_text else ""), c[2], c[3]]
        for i, c in enumerate(CAST)
    ], [2.4, 6.4, 4.2, 3.2])
    d.hint("固定四人班底：主角演违规和改正，同事负责提醒，主管给压力，合规负责复盘。")

    d.h("二、分场剧本")
    for s in scenes:
        d.h(f"第 {s['no']} 场　{s['scene']}", 12.5)
        d.hint(f"制度：{s['rule']}　｜　适用岗位：{s['role']}　｜　本场时长：约 {s['duration']} 分钟　"
               f"｜　来源：第 {s['src_row']} 行")
        for title, lines in s["blocks"]:
            d.p(f"【{title}】", 11, "黑体", True, before=6, after=2)
            for who, line in lines:
                d.p(f"{who}：{line}", 11, after=1)
        d.hint(f"对应条款：{s['clause']}")

    d.h("三、拍摄与拆分提示")
    d.p(f"总时长按每场 3–5 分钟估，共 {len(scenes)} 场，合计约 {total} 分钟。", after=3)
    plan = split_plan(scenes)
    if plan:
        k, up, down = plan
        d.p(f"超过 20 分钟，建议拆成上下集：上集第 1–{k} 场（约 {up} 分钟），"
            f"下集第 {k + 1}–{len(scenes)} 场（约 {down} 分钟）；中间留 5 分钟讨论。", after=3)
    else:
        d.p("总时长在 20 分钟以内，可以一次播完，留 5–10 分钟提问。", after=3)
    d.p("拍摄顺序建议按场次走，先拍全景再补特写；同一场的「先错」和「正确做法」用同机位，方便对比剪辑。", after=3)
    if warns:
        d.p("四、生成时发现的问题（正式使用前请先核对原表）", 11, "黑体", True, before=8, after=3)
        for w in warns[:12]:
            d.p(f"· {w}", 9.5, color=(170, 80, 0))
    else:
        d.p("四、生成时发现的问题", 11, "黑体", True, before=8, after=3)
        d.p("没有发现缺项，可以直接用作培训材料。", 9.5)

    d.h("五、配套材料" if warns else "四、配套材料")
    d.p("分镜与排期.xlsx：分镜表（场次、景别、画面、台词摘要、拍摄要点、道具、时长）"
        "和排期表（1 天，上午/下午/机位）。", after=2)
    d.p("考核题.docx：每场 2 道单选 + 1 道情景判断，附答案、解析和对应条款。", after=2)
    d.save(out)


def write_quiz_docx(out, scenes):
    total_q = len(scenes) * 3
    d = Doc()
    d.p("合规培训考核题", 20, "黑体", True, center=True, after=2)
    d.p(f"共 {len(scenes)} 组 {total_q} 题　｜　每题 10 分　｜　答案、解析和条款附在题后", 9.5,
        color=(110, 110, 110), center=True, after=8)
    d.hint("用法：直接打印成卷；要发电子答题卡，把「答案」「解析」「对应条款」三行删掉即可。")

    qno = 0
    for s in scenes:
        d.h(f"第 {s['no']} 组　{s['scene']}（{s['rule']}）", 12)
        d.hint(f"适用岗位：{s['role']}　｜　对应条款：{s['clause']}")

        # 第 1 题：正确做法
        qno += 1
        correct = s["right"] or "按制度要求把关键动作重做一遍"
        distractors = [s["wrong"] or "先按老习惯办，事后再补说明",
                       "先干完再补手续，跟主管口头说一声",
                       "让同事帮忙签字，自己不去核对"]
        opts, ans = mcq(correct, distractors, (s["no"] * 2) % 4)
        d.p(f"{qno}. 单选：按《{s['rule']}》，遇到「{s['scene']}」时，正确做法是？", 11, bold=True, before=6)
        for letter, o in zip("ABCD", opts):
            d.p(f"{letter}. {o}", 10.5, after=1)
        d.p(f"答案：{ans}", 10.5, color=(180, 0, 0), after=1)
        d.p(f"解析：制度要求的是「{correct}」。", 10.5, after=1)
        d.p(f"对应条款：{s['clause']}", 9, color=(120, 120, 120))

        # 第 2 题：后果
        qno += 1
        correct2 = s["consequence"] or "按规定追责并通报"
        distractors2 = ["只是口头提醒，不影响考核和评优",
                        "私下改正就行，不用记录和上报",
                        "由同事承担责任，本人不受影响"]
        opts2, ans2 = mcq(correct2, distractors2, (s["no"] * 2 + 1) % 4)
        d.p(f"{qno}. 单选：违反《{s['rule']}》关于「{s['scene']}」的要求，可能带来什么后果？", 11, bold=True, before=6)
        for letter, o in zip("ABCD", opts2):
            d.p(f"{letter}. {o}", 10.5, after=1)
        d.p(f"答案：{ans2}", 10.5, color=(180, 0, 0), after=1)
        d.p(f"解析：违反后的后果是「{correct2}」，不是提醒一下就过去。", 10.5, after=1)
        d.p(f"对应条款：{s['clause']}", 9, color=(120, 120, 120))

        # 第 3 题：情景判断
        qno += 1
        d.p(f"{qno}. 情景判断：「{s['scene']}」。小张的做法是：{s['wrong'] or '先按老办法来'}。他这样做对吗？",
            11, bold=True, before=6)
        d.p("A. 对，先把任务完成再说", 10.5, after=1)
        d.p("B. 不对，应按制度要求做", 10.5, after=1)
        d.p("答案：B", 10.5, color=(180, 0, 0), after=1)
        d.p(f"解析：不对。遇到「{s['scene']}」应当「{correct}」，不能先干后补。", 10.5, after=1)
        d.p(f"对应条款：{s['clause']}", 9, color=(120, 120, 120))

    d.h("评分建议")
    d.p("单选每题 10 分，情景判断 10 分；满分 %d 分。错 2 题以内为通过，"
        "错在「正确做法」上的要回到对应场次重看剧本。" % total_q, after=3)
    d.hint("本考核题只作培训测评，不替代法务意见；条款以公司正式制度原文为准。")
    d.save(out)


def mcq(correct, distractors, pos):
    """把正确答案转到指定位置，返回 (4 个选项, 答案字母)。"""
    opts = []
    for x in [correct] + list(distractors):
        x = str(x or "").strip()
        if x and x not in opts:
            opts.append(x)
    for g in GENERIC_OPTS:
        if len(opts) >= 4:
            break
        if g not in opts:
            opts.append(g)
    opts = opts[:4]
    correct = opts[0]
    rest = opts[1:]
    pos = max(0, min(pos, 3))
    rest.insert(pos, correct)
    return rest, "ABCD"[pos]


def write_board_xlsx(out, scenes, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "分镜表"
    ws["A1"] = f"分镜表：{src.name}（{len(scenes)} 场，台词每句不超过 {MAX_LINE} 字）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["场次", "景别", "画面", "台词摘要", "拍摄要点", "道具", "时长（秒）"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    r = 3
    for s in scenes:
        for n, size, pic, line, tip, prop, sec in shots(s):
            vals = [f"第 {n} 场", size, pic, line, tip, prop, sec]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.alignment = Alignment(vertical="top", wrap_text=True,
                                        horizontal="center" if j in (1, 2, 7) else "left")
            r += 1
    for j, w in enumerate([10, 10, 36, 26, 30, 26, 11], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:G{r - 1}"

    ws2 = wb.create_sheet("排期表")
    ws2["A1"] = "排期表：1 天拍完（上午/下午/机位），时长按场次估算"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["日期", "时段", "场次", "拍摄内容", "机位", "参与人员", "时长（分钟）", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(schedule_rows(scenes), 3):
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=True,
                                    horizontal="center" if j in (1, 2, 3, 5, 7) else "left")
    for j, w in enumerate([9, 20, 10, 36, 15, 26, 12, 26], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A3"

    ws3 = wb.create_sheet("说明")
    total = total_minutes(scenes)
    lines = [
        f"来源：{src.name}",
        f"场次：{len(scenes)} 场（每条违规场景 1 场；重复场景已合并）",
        f"总时长：约 {total} 分钟（每场 3–5 分钟，含台词、走位和停顿）",
        f"台词：口语化，每句不超过 {MAX_LINE} 字；分镜表共 {len(scenes) * 6} 个镜头",
        "拍摄顺序：按场次走，先全景后特写；同一场「先错」和「正确做法」用同机位，方便对比剪辑。",
        "排期：上午拍前半场次，下午拍后半场次；A 机主机位、B 机侧机位交替。",
    ]
    plan = split_plan(scenes)
    if plan:
        k, up, down = plan
        lines.append(f"拆分提示：总时长超过 {SPLIT_OVER} 分钟，建议上集第 1–{k} 场（约 {up} 分钟），"
                     f"下集第 {k + 1}–{len(scenes)} 场（约 {down} 分钟）。")
    lines += [
        "道具：按场次从分镜表「道具」列领用，开拍前统一清点。",
        "免责：本表是拍摄计划，只作企业内训材料，条款以公司正式制度原文为准，不替代法务意见。",
    ]
    for i, t in enumerate(lines, 1):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 100
    wb.save(str(out))


# ---------- 示例 ----------

SAMPLE = [
    ("安全培训管理制度", "生产车间一线员工", "进入车间未佩戴安全帽",
     "觉得麻烦，直接把安全帽挂在门口", "进入车间前戴好安全帽，系紧下颚带",
     "被安全员拦下，全车间通报，扣当月安全奖", "第 3.2 条"),
    ("安全培训管理制度", "生产车间一线员工", "未按规定穿戴劳保用品",
     "图凉快，把防护手套摘了", "按岗位要求穿戴手套、护目镜",
     "手部划伤，认定为工伤，班组被约谈", "第 3.3 条"),
    ("采购管理制度", "采购专员", "先找供应商干活，后补采购申请",
     "为了让项目快点开工，口头让供应商先送货", "先提采购申请，审批通过后再下单",
     "无法付款，供应商投诉，采购员被问责", "第 5.1 条"),
    ("费用报销制度", "全体员工", "拿餐饮发票报销团建费用",
     "把聚餐发票开成办公用品", "按实际事项填写报销科目，附活动通知",
     "发票被退回，报销人写检查，部门负责人连带", "第 6.4 条"),
    ("商业秘密管理制度", "研发、销售岗位", "把客户名单发到个人微信",
     "为方便联系，把客户表转发到自己手机", "客户资料只存在公司系统，外发需审批",
     "客户信息泄露，公司被索赔，员工被解除合同", "第 8.2 条"),
    ("考勤管理制度", "全体员工", "让同事代打卡",
     "迟到怕扣钱，让同组同事帮忙打卡", "迟到如实报备，按制度申请补签",
     "代打卡双方各记过一次，取消年度评优", "第 4.5 条"),
    ("安全培训管理制度", "仓储岗位", "未按规定穿戴劳保用品",
     "搬货时嫌热，不穿防砸鞋", "",
     "脚趾被砸伤，停工两周", "第 3.3 条"),
    ("廉洁从业制度", "采购、销售岗位", "收受供应商购物卡",
     "觉得金额不大，收下没上报", "当场拒收，拒收不了就登记上交",
     "被举报后停职调查，退还并记大过", ""),
    ("数据安全管理制度", "全体涉密岗位", "用个人网盘存工作文件",
     "图方便，把报表传到个人网盘", "只用公司批准的存储，定期清理个人设备",
     "网盘泄露，监管通报，项目暂停整改", "第 7.1 条"),
    ("客户投诉处理制度", "客服岗位", "接到投诉先挂电话",
     "被骂急了，直接挂断不再回拨", "先听完，记录诉求，2 小时内回电",
     "客户升级投诉，客服被扣绩效，品牌受损", "第 9.2 条"),
]


def sample_rules():
    out = []
    for i, row in enumerate(SAMPLE):
        d = dict(zip(("rule", "role", "scene", "wrong", "right", "consequence", "clause"), row))
        d["row"] = i + 3
        out.append(d)
    return out


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "制度要点示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "制度要点"
    ws["A1"] = "示例：10 条制度要点（故意留了 3 处问题，跑 check 会指出来）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["制度名称", "适用岗位", "违规场景", "错误做法", "正确做法", "后果", "条款依据"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for j, w in enumerate([22, 18, 30, 34, 34, 34, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for i in range(3, 3 + len(SAMPLE)):
        ws.row_dimensions[i].height = 32
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    notes = [
        "这 7 列都要填：制度名称、适用岗位、违规场景、错误做法、正确做法、后果、条款依据。",
        "一条违规场景排一场戏；同一个场景写两行只会排一场，check 会提示重复。",
        "示例故意留了 3 处问题：第 9 行和第 4 行场景重复、第 9 行正确做法空、第 10 行条款依据空。",
        "正确做法要写成动作（谁、在什么时候、做什么），不要只写「加强管理」。",
        "条款依据写制度里的条号或原文摘要，考核题会逐题标注。",
        "建议 8–12 条；超过 20 分钟会提示拆上下集。",
        "只支持 .xlsx；CSV 请先另存为 Excel。",
    ]
    for i, t in enumerate(notes, 1):
        ws2.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical="top")
    ws2.column_dimensions["A"].width = 100
    wb.save(str(out))
    print(f"已存：{out}")
    print("10 条制度要点，故意留了 3 处问题：")
    print("  · 第 9 行与第 4 行场景重复（未按规定穿戴劳保用品）")
    print("  · 第 9 行正确做法空")
    print("  · 第 10 行条款依据空")
    print("\n接着跑：check 制度要点示例.xlsx　和　script 制度要点示例.xlsx")
    return 0


# ---------- 命令 ----------

def cmd_check(a):
    if not a.file:
        rules = sample_rules()
        issues = check_issues(rules)
        scenes, _ = build_scenes(rules)
        total = total_minutes(scenes)
        plan = split_plan(scenes)
        lines = [line for s in scenes for line in all_lines(s)]
        longest = max((len(line) for line in lines), default=0)
        cases = [
            ("示例 10 条", len(rules) == 10),
            ("查出 3 处问题", sum(len(i["problems"]) for i in issues) == 3),
            ("合并后 9 场", len(scenes) == 9),
            ("总时长 36 分钟", total == 36),
            ("超 20 分钟给出拆分点", plan is not None and plan[0] == 5),
            (f"台词最长 {longest} 字（≤{MAX_LINE}）", longest <= MAX_LINE),
            ("每条场景都有台词", all(all_lines(s) for s in scenes)),
        ]
        bad = 0
        print("引擎自检：用内置示例检查读表、查重、合并、时长和台词长度\n")
        for name, ok in cases:
            print(("  ✔ " if ok else "  ✘ ") + name)
            bad += not ok
        print()
        print("结论：" + ("正常，可以 script。" if not bad else f"{bad} 项不对，先别用。"))
        print("查自己的表：check 制度要点.xlsx")
        return 0 if not bad else 2

    f = hk.need_file(a.file, ".xlsx")
    rules = read_rules(f)
    issues = check_issues(rules)
    scenes, _ = build_scenes(rules)
    print(f"检查 {f.name}：读到 {len(rules)} 条，合并后 {len(scenes)} 场\n")
    if not issues:
        print("  ✔ 没有发现问题：场景不重复，正确做法、条款依据、适用岗位、后果都填了。")
        print("\n结论：可以直接 script。")
        return 0
    for it in issues:
        print(f"  ✘ 第 {it['row']} 行（{it['scene'] or '场景未填'}）：" + "；".join(it["problems"]))
    c = issue_counts(issues)
    total = sum(len(it["problems"]) for it in issues)
    print(f"\n共 {total} 处问题：{fmt_counts(c)}。")
    print("结论：先改表再正式用；script 会先把能排的排出来，缺的字段用占位提示。")
    return 2


def cmd_script(a):
    if not a.file:
        raise hk.UserError("要给一张制度要点表：script 制度要点.xlsx（没有表先跑 sample）")
    f = hk.need_file(a.file, ".xlsx")
    rules = read_rules(f)
    scenes, warns = build_scenes(rules)
    for it in check_issues(rules):
        for p in it["problems"]:
            if p.startswith("场景与"):
                continue
            warns.append(f"第 {it['row']} 行：{p}，剧本和考核题里用占位提示")
    if not scenes:
        raise hk.UserError(f"{f.name} 里没有能排的场景")

    total = total_minutes(scenes)
    plan = split_plan(scenes)
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    p_doc = hk.new_path(outdir / "情景剧剧本.docx")
    p_xls = hk.new_path(outdir / "分镜与排期.xlsx")
    p_quiz = hk.new_path(outdir / "考核题.docx")

    write_script_docx(p_doc, scenes, f, warns)
    write_board_xlsx(p_xls, scenes, f)
    write_quiz_docx(p_quiz, scenes)

    print("合规培训情景剧（本机生成，不联网、不上传制度原文）\n")
    print(f"读入：{f.name}，{len(rules)} 条 → {len(scenes)} 场")
    print(f"角色：{'、'.join(c[0] for c in CAST)}")
    print(f"总时长：约 {total} 分钟（每场 3–5 分钟）")
    if plan:
        k, up, down = plan
        print(f"⚠ 超过 {SPLIT_OVER} 分钟，建议拆上下集：上集第 1–{k} 场（约 {up} 分钟），"
              f"下集第 {k + 1}–{len(scenes)} 场（约 {down} 分钟）")
    if warns:
        print(f"\n生成提示（{len(warns)} 条，正式使用前核对原表）：")
        for w in warns[:12]:
            print(f"  ⚠ {w}")
        if len(warns) > 12:
            print(f"  … 另有 {len(warns) - 12} 条，见剧本第四节")
    else:
        print("\n✔ 表里没发现缺项。")
    print("\n已存：")
    print(f"  {p_doc}（角色表 + 分场剧本 + 拍摄提示）")
    print(f"  {p_xls}（分镜表 {len(scenes) * 6} 个镜头 + 1 天排期）")
    print(f"  {p_quiz}（{len(scenes)} 组 {len(scenes) * 3} 题，附答案、解析、条款）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读制度要点表、能写分镜与排期 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写剧本和考核题 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print(f"剧本结构：先错（3–5 回合）→ 代价 → 复盘 → 正确做法；台词每句 ≤{MAX_LINE} 字")
    print("这个技能在本机运行：不联网、不用 Key、不上传制度原文，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cd.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="查场景重复、正确做法/条款缺失、适用岗位空、后果空")
    c.add_argument("file", nargs="?", help="制度要点表（.xlsx）；不给就运行内置示例自检")

    c = s.add_parser("script", help="主命令：出剧本、分镜与排期、考核题")
    c.add_argument("file", nargs="?", help="制度要点表（.xlsx）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("sample", help="造一份 10 条的制度要点示例表")
    c.add_argument("--out")

    return hk.run(p, {"check": cmd_check, "script": cmd_script, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
