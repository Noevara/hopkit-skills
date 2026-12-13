"""中医体质辨识：读答卷（题号、得分 1–5）和题目映射（题号、体质），
按九种体质算转化分 =（原始分 − 条目数）÷（条目数 × 4）× 100，
判定平和质（≥60 且偏颇质均 <30）和偏颇质（≥40 是、30–39 倾向、<30 否），
出体质报告、养生建议、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

NINE = ("平和质", "气虚质", "阳虚质", "阴虚质", "痰湿质", "湿热质", "血瘀质", "气郁质", "特禀质")
BIASED = NINE[1:]
PINGHE = "平和质"

# 体质别名：平和 / 平和型 / 平和体质 都认；血淤、特秉这种常见写法也认
TZ_ALIAS = {}
for _n in NINE:
    TZ_ALIAS[_n] = _n
    TZ_ALIAS[_n[:-1]] = _n
    TZ_ALIAS[_n[:-1] + "型"] = _n
    TZ_ALIAS[_n[:-1] + "体质"] = _n
TZ_ALIAS.update({"血淤质": "血瘀质", "血淤": "血瘀质", "血淤型": "血瘀质",
                 "特秉质": "特禀质", "特秉": "特禀质", "特秉型": "特禀质",
                 "气郁型": "气郁质", "湿热型": "湿热质"})

ANS_ALIASES = {"qid": ("题号", "题目", "题目编号", "编号", "题序", "序号", "变量", "条目"),
               "score": ("得分", "分数", "评分", "分值", "回答", "选项", "答案", "选择")}
MAP_ALIASES = {"qid": ("题号", "题目", "题目编号", "编号", "题序", "序号", "条目"),
               "tz": ("体质", "体质类型", "所属体质", "体质名称", "分类", "维度")}
ANS_ORDER = ["qid", "score"]
MAP_ORDER = ["qid", "tz"]
ANS_NAME = {"qid": "题号", "score": "得分"}
MAP_NAME = {"qid": "题号", "tz": "体质"}

DISCLAIM = "本结果仅供健康管理参考，不替代医生诊断和治疗。"


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def norm_tz(v):
    t = str(v or "").replace("　", " ").strip()
    t = re.sub(r"\s+", "", t)
    if not t:
        return None
    if t in TZ_ALIAS:
        return TZ_ALIAS[t]
    t2 = re.sub(r"(体质|质|型)$", "", t)
    if t2 in TZ_ALIAS:
        return TZ_ALIAS[t2]
    return None


def norm_qid(v):
    if v is None or isinstance(v, bool):
        return ""
    if isinstance(v, float) and float(v).is_integer():
        return str(int(v))
    if isinstance(v, int):
        return str(v)
    s = str(v).replace("　", " ").strip()
    s = re.sub(r"^第", "", s)
    s = re.sub(r"题$", "", s)
    s = re.sub(r"\s+", "", s)
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in aliases[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, aliases, order, need):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if not all(k in cols for k in need):
            continue
        sc = len(cols) * 10 - i
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        out = []
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def parse_score(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
        return int(x) if x.is_integer() else None
    s = str(v).strip()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"分$", "", s)
    if re.fullmatch(r"[+-]?\d+(\.0+)?", s):
        return int(float(s))
    return None


def parse_answers(rows, hrow, cols):
    qi, si = cols.get("qid"), cols.get("score")
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        qv = row[qi] if qi is not None and qi < len(row) else None
        sv = row[si] if si is not None and si < len(row) else None
        qid = norm_qid(qv)
        if not qid and sv is None:
            continue
        out.append({"row": i + 1, "qid": qid, "raw_score": sv,
                    "score": parse_score(sv)})
    return out


def parse_mapping(rows, hrow, cols):
    qi, ti = cols.get("qid"), cols.get("tz")
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        qv = row[qi] if qi is not None and qi < len(row) else None
        tv = row[ti] if ti is not None and ti < len(row) else None
        qid = norm_qid(qv)
        tz_raw = "" if tv is None else str(tv).strip()
        if not qid and not tz_raw:
            continue
        out.append({"row": i + 1, "qid": qid, "tz_raw": tz_raw, "tz": norm_tz(tz_raw)})
    return out


# ---------- 计算 ----------

def q1(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(
        Decimal("0.1"), rounding=ROUND_HALF_UP)


def score_of(raw, n):
    return q1(Decimal(raw - n) * Decimal(100) / Decimal(n * 4))


def analyze(mapping, answers):
    problems = []
    items = {t: [] for t in NINE}
    seen = {}
    for m in mapping:
        if not m["qid"]:
            problems.append({"lv": "✘", "where": f"映射第 {m['row']} 行", "row": m["row"],
                             "what": "题号空着，这一行没法计分",
                             "fix": "补上题号；整行没用就删掉"})
            continue
        if m["qid"] in seen:
            problems.append({"lv": "✘", "where": f"映射第 {m['row']} 行", "row": m["row"],
                             "what": f"映射里题号 {m['qid']} 重复（第一次在第 "
                                     f"{seen[m['qid']]['row']} 行），按第一次的体质算",
                             "fix": "一个题号只留一行，删掉多的"})
            continue
        seen[m["qid"]] = m
        if m["tz"] is None:
            problems.append({"lv": "✘", "where": f"映射第 {m['row']} 行", "row": m["row"],
                             "what": f"体质不认识：「{m['tz_raw']}」，题号 {m['qid']} 不计分",
                             "fix": "只能写这九种：平和质、气虚质、阳虚质、阴虚质、痰湿质、"
                                    "湿热质、血瘀质、气郁质、特禀质（写「气虚」「气虚型」也认）"})
            continue
        items[m["tz"]].append(m["qid"])

    ans = {}
    for a in answers:
        if not a["qid"]:
            problems.append({"lv": "✘", "where": f"答卷第 {a['row']} 行", "row": a["row"],
                             "what": "题号空着，这一行没法计分",
                             "fix": "补上题号；整行没用就删掉"})
            continue
        if a["score"] is None or not (1 <= a["score"] <= 5):
            problems.append({"lv": "✘", "where": f"答卷第 {a['row']} 行", "row": a["row"],
                             "what": f"题号 {a['qid']} 的得分「{a['raw_score']}」不是 1–5 的整数",
                             "fix": "量表是 5 级计分：1 没有、2 很少、3 有时、4 经常、5 总是"})
            continue
        if a["qid"] not in seen:
            problems.append({"lv": "✘", "where": f"答卷第 {a['row']} 行", "row": a["row"],
                             "what": f"题号 {a['qid']} 不在题目映射里，算不进任何一种体质",
                             "fix": "核对题号；映射表漏了这个题就补一行"})
            continue
        if a["qid"] in ans:
            problems.append({"lv": "✘", "where": f"答卷第 {a['row']} 行", "row": a["row"],
                             "what": f"题号 {a['qid']} 作答了两次（第一次在第 "
                                     f"{ans[a['qid']]['row']} 行），按第一次的分算",
                             "fix": "一题只留一个答案；确实要改用改第一次那行"})
            continue
        ans[a["qid"]] = a

    for t in NINE:
        qids = items[t]
        if not qids:
            problems.append({"lv": "✘", "where": f"体质「{t}」", "row": None,
                             "what": f"{t}没有题目：映射里没有一条属于它，算不出分数",
                             "fix": "确认这份问卷是否包含该体质的题目；不含就在报告里按「无题目」处理"})
            continue
        miss = [q for q in qids if q not in ans]
        if miss:
            problems.append({"lv": "⚠", "where": f"体质「{t}」",
                             "row": seen[miss[0]]["row"] if miss and miss[0] in seen else None,
                             "what": f"{t}有 {len(miss)} 题没作答：{'、'.join(miss)}（按 0 分算）",
                             "fix": "补答这几题重跑；缺答会把这个体质的分数拉低"})

    rows = []
    for t in NINE:
        qids = items[t]
        n = len(qids)
        answered = [q for q in qids if q in ans]
        raw = sum(ans[q]["score"] for q in answered)
        sc = score_of(raw, n) if n else None
        rows.append({"tz": t, "n": n, "answered": len(answered), "missing": n - len(answered),
                     "raw": raw if n else None, "score": sc, "mark": ""})

    idx = {r["tz"]: r for r in rows}
    ph = idx[PINGHE]["score"]
    biased_scores = [idx[t]["score"] for t in BIASED if idx[t]["score"] is not None]
    others_ok = all(s < Decimal("30") for s in biased_scores) and len(biased_scores) == len(BIASED)

    for r in rows:
        sc = r["score"]
        if sc is None:
            r["mark"] = "—"
        elif r["tz"] == PINGHE:
            if sc >= Decimal("60") and others_ok:
                r["mark"] = "是"
            elif sc >= Decimal("60"):
                r["mark"] = "否"
            else:
                r["mark"] = "否"
        else:
            if sc >= Decimal("40"):
                r["mark"] = "是"
            elif sc >= Decimal("30"):
                r["mark"] = "倾向"
            else:
                r["mark"] = "否"

    yes = [r for r in rows if r["mark"] == "是"]
    lean = [r for r in rows if r["mark"] == "倾向"]
    yes_biased = sorted([r for r in yes if r["tz"] != PINGHE],
                        key=lambda r: -r["score"])
    if idx[PINGHE]["mark"] == "是":
        main = "平和质"
        concl = "平和质达标，其余八种体质都低于 30 分，按平和质保养即可。"
    elif yes_biased:
        main = "、".join(r["tz"] for r in yes_biased)
        concl = ("以" + yes_biased[0]["tz"] + f"为主（{yes_biased[0]['score']} 分，是）"
                 + ("" if len(yes_biased) == 1 else "，兼有 " + "、".join(r["tz"] for r in yes_biased[1:]))
                 + "；按对应的养生建议调养，倾向的体质一并留意。")
    elif lean:
        main = "、".join(r["tz"] for r in sorted(lean, key=lambda r: -r["score"])) + "（倾向）"
        concl = "没有达到「是」的体质，但 " + "、".join(
            f"{r['tz']} {r['score']} 分" for r in sorted(lean, key=lambda r: -r["score"])) + \
            " 在 30–39 分，属于倾向，先按推荐条目调整生活方式。"
    else:
        main = "未见明显偏颇"
        concl = "九种体质都在 30 分以下，未见明显偏颇；保持现有作息和饮食，定期复查。"

    return {"rows": rows, "items": items, "ans": ans, "problems": problems,
            "main": main, "concl": concl, "ph": ph, "others_ok": others_ok,
            "yes": yes, "lean": lean, "answers": answers, "mapping": mapping}


# ---------- 养生建议 ----------

ADVICE = {
    "平和质": [
        {"topic": "保持均衡，别乱补",
         "diet": "五谷为主、粗细搭配，每天蔬菜 300–500 克、水果 200–350 克，少油少盐少糖",
         "rest": "23 点前入睡，睡 7–8 小时，午间小憩 20 分钟",
         "exercise": "每周 5 天、每次 30 分钟快走、慢跑或八段锦",
         "caution": "季节交替注意保暖；没有医生建议不要长期吃补品"},
        {"topic": "定期体检，管好情绪",
         "diet": "三餐定时，不暴饮暴食，酒适量或不喝",
         "rest": "固定作息，睡前 1 小时不看手机",
         "exercise": "每周加 2 次力量或拉伸练习，久坐每小时起身活动",
         "caution": "每年体检一次；情绪长期低落要找专业人员聊"},
    ],
    "气虚质": [
        {"topic": "补气健脾，别大汗",
         "diet": "山药、莲子、小米、鸡肉、大枣适量；少吃生冷瓜果、冰饮和油炸",
         "rest": "早睡不熬夜，午休 20–30 分钟，别连续加班",
         "exercise": "散步、太极、八段锦，微微出汗就停，别做大重量训练",
         "caution": "出汗后及时擦干换衣；容易感冒的季节少去人多密闭场所"},
        {"topic": "省着用力气",
         "diet": "三餐定时，早餐要有主食和蛋白质",
         "rest": "说话多、用脑多时每小时休息 5 分钟",
         "exercise": "爬楼改电梯、短途改步行，量力而行",
         "caution": "持续乏力、气短明显要先查血常规和甲状腺，别只当体质问题"},
    ],
    "阳虚质": [
        {"topic": "温阳散寒，护住腰腹",
         "diet": "生姜、羊肉、桂圆、韭菜适量；少喝冰饮、少吃生冷",
         "rest": "早睡，腰腹和脚部注意保暖，睡前温水泡脚 15 分钟",
         "exercise": "快走、慢跑、晒太阳，冬天选中午时段",
         "caution": "别对着空调冷风直吹；出汗后不要马上吹风冲凉"},
        {"topic": "动起来生热",
         "diet": "早餐吃热的，少沙拉冷餐",
         "rest": "卧室别太冷，被子盖到肩",
         "exercise": "每周 3 次、每次 30 分钟中等强度运动，运动到身体发热",
         "caution": "怕冷伴心慌、水肿、体重变化要就医，别自行长期温补"},
    ],
    "阴虚质": [
        {"topic": "滋阴润燥，少熬夜",
         "diet": "银耳、百合、梨、芝麻、鸭肉适量；少辛辣烧烤、少酒、少浓茶咖啡",
         "rest": "23 点前睡，熬夜最耗阴；午间闭目养神 15 分钟",
         "exercise": "瑜伽、游泳、散步，避开正午高温剧烈运动",
         "caution": "室内别太干，多喝温水；口干、盗汗持续要查原因"},
        {"topic": "别上火",
         "diet": "多吃深色蔬菜和水分足的水果，少吃火锅和辣条",
         "rest": "睡前泡脚水温别太高，时间 10 分钟即可",
         "exercise": "以柔缓运动为主，运动后及时补水",
         "caution": "长期口干眼干、体重下降要排查干燥综合征等问题"},
    ],
    "痰湿质": [
        {"topic": "健脾化湿，管住嘴",
         "diet": "薏米、赤小豆、冬瓜、白萝卜适量；少甜食、少油炸、不吃夜宵",
         "rest": "规律作息，饭后别马上躺下，散步 20 分钟",
         "exercise": "每天 40 分钟有氧，出汗为宜，逐步加量",
         "caution": "控制体重和腰围；梅雨季注意除湿，衣服被褥常晒"},
        {"topic": "少坐多动",
         "diet": "晚餐七分饱，主食减一点、蔬菜多一点",
         "rest": "睡眠打鼾严重、白天嗜睡要查睡眠呼吸暂停",
         "exercise": "每周 3 次力量训练，提高基础代谢",
         "caution": "血脂、血糖、尿酸偏高要按医生要求复查"},
    ],
    "湿热质": [
        {"topic": "清热利湿，少辛辣",
         "diet": "绿豆、冬瓜、苦瓜、芹菜适量；少辛辣烧烤、少酒、少甜饮",
         "rest": "不熬夜，保持大便通畅，每天足量饮水",
         "exercise": "中等强度有氧，避开正午高温时段",
         "caution": "勤换衣物，皮肤油腻和易出汗部位保持清洁干燥"},
        {"topic": "给身体降降火",
         "diet": "少油炸和奶茶，多吃清淡蒸煮",
         "rest": "作息固定，避免连续熬夜后补觉",
         "exercise": "游泳、快走，运动后洗澡换衣",
         "caution": "反复长痘、口苦、尿黄明显要就医，别长期自行吃清热药"},
    ],
    "血瘀质": [
        {"topic": "活血通络，别久坐",
         "diet": "山楂、黑木耳、玫瑰花茶适量；少油腻、少盐",
         "rest": "规律作息，久坐久站每小时起身活动 3–5 分钟",
         "exercise": "快走、拉伸、八段锦，循序渐进，避免突然剧烈运动",
         "caution": "注意保暖防磕碰；在吃抗凝药的人运动前先问医生"},
        {"topic": "促进循环",
         "diet": "三餐清淡，多吃深色蔬菜",
         "rest": "睡前温水泡脚 10–15 分钟",
         "exercise": "每周 3 次、每次 30 分钟有氧，配合拉伸",
         "caution": "固定部位疼痛、肤色改变、下肢肿胀要就医排查"},
    ],
    "气郁质": [
        {"topic": "疏肝解郁，多说话",
         "diet": "陈皮、玫瑰花、佛手、柑橘类适量；少浓茶咖啡和酒",
         "rest": "固定作息，睡前不刷手机，可听轻音乐放松",
         "exercise": "慢跑、游泳、瑜伽或团体运动，每周 3 次以上",
         "caution": "多和家人朋友交流；情绪持续低落两周以上找心理咨询或精神科"},
        {"topic": "给自己留出口",
         "diet": "三餐规律，别用暴食或不吃来应对情绪",
         "rest": "每天留 20 分钟做喜欢的事，周末安排户外活动",
         "exercise": "结伴运动更容易坚持，散步也算",
         "caution": "胸闷、叹气频繁、睡不好影响工作时及时就医"},
    ],
    "特禀质": [
        {"topic": "避敏固表",
         "diet": "清淡饮食，记录并避开已知过敏食物，少海鲜和辛辣",
         "rest": "规律作息，室内勤打扫、被褥常晒",
         "exercise": "室内有氧为主，花粉季减少户外，外出戴口罩",
         "caution": "随身带医生开的抗过敏药；出现呼吸困难、喉头紧立即就医"},
        {"topic": "把过敏原记下来",
         "diet": "新食物少量试吃，留意皮肤和呼吸道反应",
         "rest": "换季前提前收拾房间，减少尘螨",
         "exercise": "运动避开扬尘和马路边，室内通风选空气质量好的时段",
         "caution": "过敏反复发作建议做过敏原检测，按医生方案处理"},
    ],
}


def advice_rows(res):
    out = []
    for r in res["rows"]:
        if r["mark"] not in ("是", "倾向"):
            continue
        entries = ADVICE.get(r["tz"], [])
        if r["mark"] == "倾向":
            entries = entries[:1]
        for i, e in enumerate(entries, 1):
            out.append({"tz": r["tz"], "mark": r["mark"], "score": r["score"], "no": i,
                        "topic": e["topic"], "diet": e["diet"], "rest": e["rest"],
                        "exercise": e["exercise"], "caution": e["caution"]})
    if not out:
        out.append({"tz": "平和质", "mark": "—", "score": res["rows"][0]["score"], "no": 1,
                    "topic": "保持现状",
                    "diet": "均衡饮食，蔬菜水果足量，少油少盐少糖",
                    "rest": "23 点前入睡，睡 7–8 小时",
                    "exercise": "每周 5 天、每次 30 分钟中等强度运动",
                    "caution": "没有明显偏颇也要每年体检一次"})
    return out


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


def fmt_score(s):
    return "—" if s is None else f"{s:.1f}"


def build_summary(res):
    rows = []
    for r in res["rows"]:
        rows.append([r["tz"], r["n"], r["answered"], r["missing"],
                     "—" if r["raw"] is None else r["raw"], fmt_score(r["score"]), r["mark"]])
    print("一、九种体质得分（转化分保留 1 位小数）")
    print_table(["体质", "条目", "已答", "缺答", "原始分", "转化分", "判定"], rows)
    print(f"\n主判定：{res['main']}")
    print(res["concl"])

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    print(f"\n二、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    for p in res["problems"][:10]:
        print(f"  {p['lv']} {p['where']}　{p['what']}")
        print(f"      → {p['fix']}")
    if len(res["problems"]) > 10:
        print(f"  （还有 {len(res['problems']) - 10} 条，见「汇总.xlsx」的「问题清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = center
        c.border = border


def build_report(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    wrap = Alignment(vertical="top", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "体质得分"
    head = ["体质", "类型", "题目数", "已答", "缺答", "原始分", "转化分", "判定", "说明"]
    ws.append(head)
    _head(ws, 1, head, head_fill, box, center)
    for i, r in enumerate(res["rows"], 2):
        typ = "平和质" if r["tz"] == PINGHE else "偏颇质"
        if r["score"] is None:
            note = "没有题目，算不出分数"
        elif r["tz"] == PINGHE:
            note = "≥60 且其余八种都 <30 才是平和质"
        else:
            note = "≥40 是；30–39 倾向；<30 否"
        ws.append([r["tz"], typ, r["n"], r["answered"], r["missing"],
                   "—" if r["raw"] is None else r["raw"],
                   float(r["score"]) if r["score"] is not None else "—", r["mark"], note])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = center if j != 9 else wrap
        fill = None
        if r["mark"] == "是":
            fill = green
        elif r["mark"] == "倾向":
            fill = yellow
        elif r["mark"] == "—":
            fill = red
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = fill
    r0 = len(res["rows"]) + 3
    ws.cell(r0, 1, "转化分 =（原始分 − 条目数）÷（条目数 × 4）× 100，保留 1 位小数").font = Font(italic=True)
    ws.cell(r0 + 1, 1, "原始分按已回答题目求和；没作答的题按 0 分算，分母仍是该体质的全部题目数。")
    ws.cell(r0 + 2, 1, DISCLAIM)
    for j, w in enumerate([10, 8, 8, 7, 7, 8, 9, 7, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("计分明细")
    head = ["题号", "体质", "得分", "状态", "备注"]
    ws2.append(head)
    _head(ws2, 1, head, head_fill, box, center)
    row = 2
    for m in res["mapping"]:
        if m["qid"] not in res["seen_map"]:
            continue
        tz = m["tz"] or "（不认识）"
        a = res["ans"].get(m["qid"])
        if a is None:
            state, note = "未作答", "按 0 分算"
            fill = yellow
        else:
            state, note = "已计分", ""
            fill = None
        ws2.append([m["qid"], tz, a["score"] if a else "—", state, note])
        for j in range(1, 6):
            ws2.cell(row, j).border = box
            ws2.cell(row, j).alignment = center if j != 5 else wrap
            if fill:
                ws2.cell(row, j).fill = fill
        row += 1
    for j, w in enumerate([10, 12, 8, 12, 30], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("判定规则")
    lines = [
        ("项目", "内容"),
        ("九种体质", "平和质、气虚质、阳虚质、阴虚质、痰湿质、湿热质、血瘀质、气郁质、特禀质"),
        ("转化分", "（原始分 − 条目数）÷（条目数 × 4）× 100，保留 1 位小数；最低 0 分，最高 100 分"),
        ("平和质判定", "转化分 ≥60，且其余八种偏颇体质全部 <30，判「是」；否则「否」"),
        ("偏颇质判定", "转化分 ≥40 判「是」；30–39 判「倾向」；<30 判「否」"),
        ("缺答处理", "没作答的题按 0 分计入原始分，分母仍是该体质的全部题目数，缺答会拉低分数"),
        ("无题目", "某体质在映射里一道题都没有，分数记「—」；这时无法证明它 <30，平和质一律判「否」"),
        ("免责", DISCLAIM),
        ("量表", "按用户提供的题目映射计分，本工具不内置题目，也不做反向计分；"
                 "如果你们的问卷里平和质是反向题，请先在答卷里把分数换算成同方向再跑"),
    ]
    for i, (a, b) in enumerate(lines, 1):
        ws3.cell(i, 1, a).font = Font(bold=True)
        ws3.cell(i, 2, b).alignment = wrap
    ws3.column_dimensions["A"].width = 14
    ws3.column_dimensions["B"].width = 96

    ws4 = wb.create_sheet("结论")
    for i, t in enumerate([
        f"主判定：{res['main']}",
        res["concl"],
        f"是：{'、'.join(r['tz'] for r in res['yes']) or '无'}",
        f"倾向：{'、'.join(r['tz'] for r in res['lean']) or '无'}",
        DISCLAIM,
        f"数据来源：{meta['ans']}（工作表「{meta['ans_sheet']}」）、"
        f"{meta['map']}（工作表「{meta['map_sheet']}」）",
    ], 1):
        c = ws4.cell(i, 1, t)
        c.alignment = wrap
    ws4.column_dimensions["A"].width = 110
    wb.save(str(out))


def build_advice(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    wrap = Alignment(vertical="top", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "养生建议"
    head = ["体质", "判定", "转化分", "序号", "主题", "饮食", "作息", "运动", "注意"]
    ws.append(head)
    _head(ws, 1, head, head_fill, box, center)
    for i, a in enumerate(advice_rows(res), 2):
        sc = a["score"]
        ws.append([a["tz"], a["mark"], float(sc) if sc is not None else "—", a["no"],
                   a["topic"], a["diet"], a["rest"], a["exercise"], a["caution"]])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = center if j <= 4 else wrap
    for j, w in enumerate([10, 8, 9, 6, 20, 44, 36, 40, 42], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("说明")
    for i, t in enumerate([
        "怎么给建议：判定「是」的体质给全部条目；「倾向」只给第一条；「否」不给条目。",
        "条目是通用的生活方式建议，不是处方，也不针对个人病史；有慢性病、在服药、孕期哺乳期先问医生。",
        DISCLAIM,
        f"主判定：{res['main']}",
        f"数据来源：{meta['ans']}、{meta['map']}",
    ], 1):
        ws2.cell(i, 1, t).alignment = wrap
    ws2.column_dimensions["A"].width = 110
    wb.save(str(out))


def build_summary_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    wrap = Alignment(vertical="top", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["项目", "数值", "说明"])
    _head(ws, 1, ["项目", "数值", "说明"], head_fill, box, center)
    n_ans = sum(1 for a in res["answers"] if a["qid"] and a["score"] is not None)
    n_map = len(res["mapping"])
    yes = [r["tz"] for r in res["yes"]]
    lean = [r["tz"] for r in res["lean"]]
    top = max((r for r in res["rows"] if r["tz"] != PINGHE and r["score"] is not None),
              key=lambda r: r["score"], default=None)
    rows = [
        ["答卷行数", n_ans, "读完的作答行"],
        ["映射行数", n_map, "读完的映射行"],
        ["可计分题数", sum(r["answered"] for r in res["rows"]), "命中映射、得分 1–5、没有重复"],
        ["主判定", res["main"], res["concl"]],
        ["判「是」", "、".join(yes) or "无", "达到 40 分的偏颇质，或达标的平和质"],
        ["判「倾向」", "、".join(lean) or "无", "30–39 分，先按建议调整"],
        ["最高偏颇分", f"{top['tz']} {top['score']}" if top else "—", "偏颇质里转化分最高的"],
        ["问题条数", len(res["problems"]),
         f"✘ {sum(1 for p in res['problems'] if p['lv'] == '✘')} 条，"
         f"⚠ {sum(1 for p in res['problems'] if p['lv'] == '⚠')} 条"],
        ["免责", DISCLAIM, "结果只做健康管理参考"],
    ]
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            c.border = box
            c.alignment = wrap if j == 3 or (j == 2 and isinstance(v, str) and len(v) > 20) else center
    for j, w in enumerate([14, 40, 76], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("中医体质")
    head = ["体质", "题目数", "原始分", "转化分", "判定"]
    ws2.append(head)
    _head(ws2, 1, head, head_fill, box, center)
    for i, r in enumerate(res["rows"], 2):
        ws2.append([r["tz"], r["n"], "—" if r["raw"] is None else r["raw"],
                    float(r["score"]) if r["score"] is not None else "—", r["mark"]])
        for j in range(1, 6):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = center
    for j, w in enumerate([12, 9, 9, 10, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("问题清单")
    head = ["级别", "位置", "问题", "怎么改"]
    ws3.append(head)
    _head(ws3, 1, head, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        ws3.append([p["lv"], p["where"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, 5):
            ws3.cell(i, j).border = box
            ws3.cell(i, j).alignment = wrap
            if fill:
                ws3.cell(i, j).fill = fill
    if not res["problems"]:
        ws3.cell(2, 1, "✔")
        ws3.cell(2, 2, "全部")
        ws3.cell(2, 3, "没发现问题")
        ws3.cell(2, 4, "可以直接用")
    for j, w in enumerate([6, 20, 56, 56], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("说明")
    for i, t in enumerate([
        "转化分 =（原始分 − 条目数）÷（条目数 × 4）× 100，保留 1 位小数。",
        "平和质：≥60 且其余八种偏颇体质全部 <30 判「是」；偏颇质：≥40「是」、30–39「倾向」、<30「否」。",
        "没作答的题按 0 分算，分母不变；缺答会拉低该体质分数。",
        "题目和体质归属按你提供的映射表，本工具不内置题库，也不做反向计分。",
        DISCLAIM,
        f"数据来源：{meta['ans']}（工作表「{meta['ans_sheet']}」）、"
        f"{meta['map']}（工作表「{meta['map_sheet']}」）；生成日期 {meta['date']}。",
    ], 1):
        ws4.cell(i, 1, t).alignment = wrap
    ws4.column_dimensions["A"].width = 110
    wb.save(str(out))


# ---------- 命令 ----------

def load_file(a, which):
    if which == "ans":
        f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
        sheet, aliases, order, need = a.sheet, ANS_ALIASES, ANS_ORDER, ("qid", "score")
        label = "答卷"
    else:
        f = hk.need_file(a.map, ".xlsx", ".xlsm", ".csv")
        sheet, aliases, order, need = a.sheet_map, MAP_ALIASES, MAP_ORDER, ("qid", "tz")
        label = "题目映射"
    sheets = open_book(f, sheet)
    if sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rs in sheets:
            h, _ = find_header(rs, aliases, order, need)
            if h is not None and 100 - h > best[0]:
                best = (100 - h, (nm, rs))
        if best[0] < 0:
            raise hk.UserError(f"没找到{label}表：表头里要有「{ANS_NAME[need[0]] if which == 'ans' else MAP_NAME[need[0]]}」"
                               f"和「{ANS_NAME[need[1]] if which == 'ans' else MAP_NAME[need[1]]}」两列")
        name, rows = best[1]
    hrow, cols = find_header(rows, aliases, order, need)
    if hrow is None:
        want = ("「题号」「得分」" if which == "ans" else "「题号」「体质」")
        raise hk.UserError(f"「{name}」里没找到{label}表头：需要 {want} 两列，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def load_all(a):
    af, asheet, arows, ahrow, acols = load_file(a, "ans")
    answers = parse_answers(arows, ahrow, acols)
    if not answers:
        raise hk.UserError(f"「{asheet}」里只有表头，没有作答记录；先跑 sample 看看表该怎么填")
    mf, msheet, mrows, mhrow, mcols = load_file(a, "map")
    mapping = parse_mapping(mrows, mhrow, mcols)
    if not mapping:
        raise hk.UserError(f"「{msheet}」里只有表头，没有题目映射；先跑 sample 看看表该怎么填")
    return (af, asheet, answers, acols), (mf, msheet, mapping, mcols)


def prepare(res):
    seen = {}
    for m in res["mapping"]:
        if m["qid"] and m["qid"] not in seen:
            seen[m["qid"]] = m
    res["seen_map"] = seen
    return res


def cmd_assess(a):
    if not getattr(a, "file", None):
        raise hk.UserError("assess 要同时给两张表：assess 答卷.xlsx 题目映射.xlsx")
    if not getattr(a, "map", None):
        raise hk.UserError("assess 要同时给两张表：assess 答卷.xlsx 题目映射.xlsx")
    (af, asheet, answers, acols), (mf, msheet, mapping, mcols) = load_all(a)
    res = prepare(analyze(mapping, answers))

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "体质报告.xlsx")
    x2 = hk.new_path(out_dir / "养生建议.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    from datetime import date
    meta = {"ans": af.name, "ans_sheet": asheet, "map": mf.name, "map_sheet": msheet,
            "date": date.today().isoformat()}
    build_report(x1, res, meta)
    build_advice(x2, res, meta)
    build_summary_xlsx(x3, res, meta)

    print(f"读表：{af.name}（工作表「{asheet}」）{len(answers)} 行作答；"
          f"{mf.name}（工作表「{msheet}」）{len(mapping)} 行映射")
    print("答卷认出 " + str(len(acols)) + " 列：" + "、".join(ANS_NAME[k] for k in ANS_ORDER if k in acols))
    print("映射认出 " + str(len(mcols)) + " 列：" + "、".join(MAP_NAME[k] for k in MAP_ORDER if k in mcols))
    print()
    build_summary(res)
    print("\n已生成：")
    print(f"  {x1}\n    体质得分 + 计分明细 + 判定规则 + 结论")
    print(f"  {x2}\n    养生建议（按判定给条目，每条含饮食、作息、运动、注意）")
    print(f"  {x3}\n    总览 + 中医体质 + 问题清单 + 说明")
    print("\n" + DISCLAIM)
    print("改过答卷之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def check_file(a):
    (af, asheet, answers, _), (mf, msheet, mapping, _) = load_all(a)
    res = prepare(analyze(mapping, answers))
    p = res["problems"]
    bad = [x for x in p if x["lv"] == "✘"]
    warn = [x for x in p if x["lv"] == "⚠"]
    print(f"体检：{af.name}（「{asheet}」）{len(answers)} 行；"
          f"{mf.name}（「{msheet}」）{len(mapping)} 行")
    print(f"✘ {len(bad)} 条　⚠ {len(warn)} 条，共 {len(p)} 条\n")
    for x in p:
        print(f"  {x['lv']} {x['where']}　{x['what']}")
        print(f"      → {x['fix']}")
    if not p:
        print("  没发现问题。")
    print(f"\n主判定：{res['main']}")
    return 0


def cmd_check(a):
    if getattr(a, "file", None):
        if not getattr(a, "map", None):
            raise hk.UserError("带文件体检要同时给两个表：check 答卷.xlsx 题目映射.xlsx")
        return check_file(a)

    print("内置例子自检（中医体质辨识）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def M(row, qid, tz):
        return {"row": row, "qid": qid, "tz_raw": tz, "tz": norm_tz(tz)}

    def A(row, qid, sc):
        return {"row": row, "qid": qid, "raw_score": sc, "score": parse_score(sc)}

    base_map = [M(2, "1", "平和质"), M(3, "2", "平和质"), M(4, "3", "平和质"), M(5, "4", "平和质"),
                M(6, "5", "气虚质"), M(7, "6", "气虚质"), M(8, "7", "气虚质"),
                M(9, "8", "阳虚质"), M(10, "9", "阳虚质"),
                M(11, "10", "阴虚质"), M(12, "11", "阴虚质"),
                M(13, "12", "痰湿质"), M(14, "13", "痰湿质"),
                M(15, "14", "湿热质"), M(16, "15", "血瘀质"),
                M(17, "16", "气郁质"), M(18, "17", "特禀质")]
    base_ans = [A(2, "1", 4), A(3, "2", 4), A(4, "3", 4), A(5, "4", 4),
                A(6, "5", 2), A(7, "6", 1), A(8, "7", 2),
                A(9, "8", 1), A(10, "9", 2),
                A(11, "10", 1), A(12, "11", 1),
                A(13, "12", 1), A(14, "13", 1),
                A(15, "14", 1), A(16, "15", 1),
                A(17, "16", 1), A(18, "17", 1)]
    r = prepare(analyze(base_map, base_ans))
    idx = {x["tz"]: x for x in r["rows"]}

    print("\n例子 1：平和质达标（4 题都是 4 分）")
    ok(idx["平和质"]["raw"] == 16 and idx["平和质"]["n"] == 4,
       "平和质 4 题、原始分 16")
    ok(idx["平和质"]["score"] == Decimal("75.0"),
       f"转化分 =（16 − 4）÷（4 × 4）× 100 = {idx['平和质']['score']}（应 75.0）")
    ok(idx["气虚质"]["score"] == Decimal("16.7"),
       f"气虚质（5−3）÷12×100 = {idx['气虚质']['score']}（应 16.7）")
    ok(idx["阳虚质"]["score"] == Decimal("12.5"),
       f"阳虚质（3−2）÷8×100 = {idx['阳虚质']['score']}（应 12.5）")
    ok(idx["阴虚质"]["score"] == Decimal("0.0"), "阴虚质（2−2）÷8×100 = 0.0")
    ok(idx["平和质"]["mark"] == "是" and r["main"] == "平和质",
       "平和质 75.0 ≥60 且其余都 <30 → 判「是」，主判定平和质")
    ok(not r["problems"], "九种都有题目、得分都在 1–5 → 没有问题")

    print("\n例子 2：有偏颇质「是」时，平和质判否")
    ans2 = [x for x in base_ans]
    ans2[4] = A(6, "5", 4)
    ans2[5] = A(7, "6", 5)
    ans2[6] = A(8, "7", 4)
    r2 = prepare(analyze(base_map, ans2))
    i2 = {x["tz"]: x for x in r2["rows"]}
    ok(i2["气虚质"]["raw"] == 13 and i2["气虚质"]["score"] == Decimal("83.3"),
       f"气虚质（13−3）÷12×100 = {i2['气虚质']['score']}（应 83.3）")
    ok(i2["气虚质"]["mark"] == "是", "气虚质 ≥40 → 是")
    ok(i2["平和质"]["score"] == Decimal("75.0") and i2["平和质"]["mark"] == "否",
       "平和质 75.0 但气虚质 ≥30 → 平和质判「否」")
    ok(r2["main"] == "气虚质", f"主判定气虚质（实际 {r2['main']}）")

    print("\n例子 3：30–39 分是「倾向」")
    m3 = [M(2, "8", "阳虚质"), M(3, "9", "阳虚质"), M(4, "10", "阳虚质"),
          M(5, "11", "阳虚质"), M(6, "12", "阳虚质")]
    a3 = [A(2, "8", 2), A(3, "9", 2), A(4, "10", 3), A(5, "11", 2), A(6, "12", 3)]
    r3 = prepare(analyze(m3, a3))
    i3 = {x["tz"]: x for x in r3["rows"]}
    ok(i3["阳虚质"]["score"] == Decimal("35.0"),
       f"（12−5）÷20×100 = {i3['阳虚质']['score']}（应 35.0）")
    ok(i3["阳虚质"]["mark"] == "倾向", "35.0 在 30–39 → 倾向")
    ok(r3["main"].startswith("阳虚质（倾向）"), f"只有倾向时主判定写「阳虚质（倾向）」（实际 {r3['main']}）")

    print("\n例子 4：边界值（5 题，转化分 40 / 35 / 30 / 25）")
    m4 = [M(2, q, "阳虚质") for q in ("8", "9", "10", "11", "12")]
    cases = ((13, [5, 3, 3, 1, 1], "40.0", "是"),
             (12, [5, 3, 2, 1, 1], "35.0", "倾向"),
             (11, [4, 3, 2, 1, 1], "30.0", "倾向"),
             (10, [4, 2, 2, 1, 1], "25.0", "否"))
    for raw, parts, want_sc, want in cases:
        assert sum(parts) == raw
        a4 = [A(2 + i, q, parts[i]) for i, q in enumerate(("8", "9", "10", "11", "12"))]
        rr = prepare(analyze(m4, a4))
        got = {x["tz"]: x for x in rr["rows"]}["阳虚质"]
        ok(fmt_score(got["score"]) == want_sc and got["mark"] == want,
           f"原始分 {raw} → {fmt_score(got['score'])} 分，判 {got['mark']}（应 {want_sc} / {want}）")

    print("\n例子 5：缺答按 0 分算，分母不变")
    a5 = [A(2, "5", 3), A(3, "6", 4)]
    r5 = prepare(analyze(base_map, a5))
    i5 = {x["tz"]: x for x in r5["rows"]}
    ok(i5["气虚质"]["raw"] == 7 and i5["气虚质"]["missing"] == 1,
       "气虚质答了 2 题、缺 1 题，原始分 7")
    ok(i5["气虚质"]["score"] == Decimal("33.3"),
       f"（7−3）÷12×100 = {i5['气虚质']['score']}（应 33.3）")
    ok(any(p["lv"] == "⚠" and "没作答" in p["what"] and "气虚质" in p["where"]
           for p in r5["problems"]), "缺答 → ⚠ 点名")

    print("\n例子 6：数据错误逐项报出")
    m6 = base_map + [M(19, "18", "阴虚火旺质")]
    a6 = base_ans + [A(19, "99", 3), A(20, "30", 6), A(21, "12", 2)]
    r6 = prepare(analyze(m6, a6))
    w = [p["what"] for p in r6["problems"]]
    ok(any("体质不认识" in x for x in w), "映射写「阴虚火旺质」→ ✘ 体质不认识")
    ok(any("不在题目映射里" in x for x in w), "答卷题号 99 → ✘ 题号不在映射")
    ok(any("不是 1–5" in x for x in w), "得分 6 → ✘ 越界")
    ok(any("作答了两次" in x for x in w), "题号 12 重复 → ✘ 重复题号")
    m7 = [x for x in base_map if x["tz"] != "特禀质"]
    r7 = prepare(analyze(m7, base_ans))
    ok(any(p["lv"] == "✘" and "没有题目" in p["what"] and "特禀质" in p["what"]
           for p in r7["problems"]), "映射里没有特禀质 → ✘ 某体质无题")
    ok({x["tz"]: x for x in r7["rows"]}["特禀质"]["score"] is None, "没题目的体质分数为 —")

    print("\n例子 7：别名和取整")
    ok(norm_tz("气虚") == "气虚质" and norm_tz("阳虚型") == "阳虚质"
       and norm_tz("血淤质") == "血瘀质", "「气虚」「阳虚型」「血淤质」都认")
    ok(norm_tz("阴虚火旺质") is None, "「阴虚火旺质」不认")
    ok(score_of(10, 3) == Decimal("58.3"), f"（10−3）÷12×100 = {score_of(10, 3)}（应 58.3）")
    ok(score_of(5, 3) == Decimal("16.7"), f"（5−3）÷12×100 = {score_of(5, 3)}（应 16.7）")
    ok(score_of(3, 2) == Decimal("12.5"), "（3−2）÷8×100 = 12.5")
    ok(score_of(17, 4) == Decimal("81.3"), f"（17−4）÷16×100 = {score_of(17, 4)}（应 81.3，四舍五入）")

    print("\n例子 8：养生建议按判定给条目")
    adv = advice_rows(r2)
    ok(all(x["tz"] != "平和质" for x in adv), "平和质判否 → 不给平和质条目")
    ok(len([x for x in adv if x["tz"] == "气虚质"]) == 2, "气虚质判「是」→ 给 2 条")
    adv3 = advice_rows(r3)
    ok(len([x for x in adv3 if x["tz"] == "阳虚质"]) == 1, "阳虚质判「倾向」→ 只给 1 条")
    ok(all(x["diet"] and x["rest"] and x["exercise"] and x["caution"] for x in adv),
       "每条都带饮食、作息、运动、注意")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：转化分、取整、平和质条件、偏颇质三档、缺答、题号/得分/重复/体质/无题、"
          "别名、建议条数都对。")
    return 0


SAMPLE_MAP = []
for _n, _t in ((8, "平和质"), (8, "气虚质"), (7, "阳虚质"), (8, "阴虚质"),
               (8, "痰湿质"), (6, "湿热质"), (7, "血瘀质"), (7, "气郁质")):
    SAMPLE_MAP.append((_t, _n))
SAMPLE_ANSWERS = [
    # (题号, 得分) 1–59；后面故意加三行错数据
    (1, 4), (2, 4), (3, 4), (4, 4), (5, 4), (6, 4), (7, 3), (8, 3),
    (9, 5), (10, 4), (11, 4), (12, 4), (13, 4), (14, 3), (15, 3), (16, 3),
    (17, 3), (18, 3), (19, 3), (20, 2), (21, 2), (22, 2), (23, 2),
    (24, 2), (25, 2), (26, 1), (27, 2), (28, 1), (29, 1), (30, 6), (31, 1),
    (32, 2), (33, 2), (34, 2), (35, 1), (36, 2), (37, 1), (38, 2), (39, 1),
    (40, 1), (41, 2), (42, 1), (43, 1), (44, 2), (45, 1),
    (46, 2), (47, 1), (48, 2), (49, 1), (50, 2), (51, 1), (52, 2),
    (53, 3), (54, 2), (55, 2), (56, 2), (57, 2), (58, 2), (59, 2),
    (99, 3),
    (12, 2),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    f_ans = hk.new_path(out_dir / "答卷.xlsx")
    f_map = hk.new_path(out_dir / "题目映射.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "答卷"
    ws["A1"] = "答卷（示例，题目是编的，只看格式）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["题号", "得分"], 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (q, s) in enumerate(SAMPLE_ANSWERS, 4):
        ws.cell(i, 1, q)
        ws.cell(i, 2, s)
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 10

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份答卷故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        "题号 99 不在题目映射里 → ✘ 题号不在映射。",
        "题号 30 得分 6 → ✘ 得分越界（量表只有 1–5）。",
        "题号 12 写了两次（4 分和 2 分）→ ✘ 重复题号，按第一次的 4 分算。",
        "得分对应：1 没有、2 很少、3 有时、4 经常、5 总是。",
        "跑 assess 答卷.xlsx 题目映射.xlsx 看体质报告。",
    ], 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 60

    wb2 = Workbook()
    wm = wb2.active
    wm.title = "题目映射"
    wm["A1"] = "题目映射（示例，题号对应体质）"
    wm["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["题号", "体质"], 1):
        c = wm.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    q = 1
    for tz, n in SAMPLE_MAP:
        for _ in range(n):
            wm.cell(3 + q, 1, q)
            wm.cell(3 + q, 2, tz)
            q += 1
    wm.cell(3 + q, 1, 68)
    wm.cell(3 + q, 2, "阴虚火旺质")
    wm.cell(4 + q, 1, 69)
    wm.cell(4 + q, 2, "阴虚火旺质")
    wm.column_dimensions["A"].width = 10
    wm.column_dimensions["B"].width = 14

    wm2 = wb2.create_sheet("说明")
    wm2["A1"] = "这份映射故意留了这些情况"
    wm2["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        "八种体质有题目（平和质 8、气虚质 8、阳虚质 7、阴虚质 8、痰湿质 8、湿热质 6、血瘀质 7、气郁质 7），"
        "特禀质一题都没有 → ✘ 某体质无题。",
        "题号 68、69 的体质写成「阴虚火旺质」→ ✘ 体质不认识，这两题不计分。",
        "体质只写「气虚」「阳虚」也认，会补成 气虚质、阳虚质。",
        "真实使用时，题号按你们问卷的原题号填，体质按九种体质归属填。",
    ], 3):
        wm2.cell(i, 1, t)
    wm2.column_dimensions["A"].width = 96

    wb.save(str(f_ans))
    wb2.save(str(f_map))
    print(f"已存：{f_ans}（答卷 {len(SAMPLE_ANSWERS)} 行 + 说明）")
    print(f"已存：{f_map}（映射 {q - 1 + 2} 行 + 说明）")
    print("故意留的：题号 99 不在映射、题号 30 得分 6、题号 12 重复、"
          "体质「阴虚火旺质」不认识、特禀质没有题目。")
    print("\n接着跑：assess 答卷.xlsx 题目映射.xlsx")
    print("　　　　check 答卷.xlsx 题目映射.xlsx　（只体检，不出文件）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    try:
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="tz.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("assess", help="算九种体质转化分、判体质，出体质报告、养生建议、汇总")
    c.add_argument("file", nargs="?", help="答卷（xlsx/csv）")
    c.add_argument("map", nargs="?", help="题目映射（xlsx/csv）")
    c.add_argument("--sheet", help="答卷在 Excel 的第几张表")
    c.add_argument("--sheet-map", help="题目映射在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件时自检算法；带两张表时只体检、不出文件")
    c.add_argument("file", nargs="?", help="答卷（可省）")
    c.add_argument("map", nargs="?", help="题目映射（带文件体检时必填）")
    c.add_argument("--sheet", help="答卷在 Excel 的第几张表")
    c.add_argument("--sheet-map", help="题目映射在 Excel 的第几张表")

    c = s.add_parser("sample", help="造示例：答卷 61 行 + 映射 61 行，含越界、重复、无题")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"assess": cmd_assess, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
