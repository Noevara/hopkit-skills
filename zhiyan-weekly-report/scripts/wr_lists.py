"""给人看的 Markdown：素材清单、核对清单、带出处的周报。"""

from __future__ import annotations

from collections import OrderedDict

from wr_check import ASK, FAIL, WARN, Draft, Finding
from wr_scan import PLAN_SECTIONS, REVIEW_SECTION, TYPES


def cell(s) -> str:
    s = "" if s is None else str(s)
    return s.replace("\\", "\\\\").replace("|", "\\|").replace("\r", " ").replace("\n", " ").strip()


def _table(head: list[str], rows: list[list]) -> list[str]:
    out = ["| " + " | ".join(head) + " |", "|" + "|".join("------" for _ in head) + "|"]
    out += ["| " + " | ".join(cell(x) for x in r) + " |" for r in rows]
    return out


def _period_words(mat: dict) -> tuple[str, str]:
    t = TYPES[mat["类型"]]
    return t["期"], t["下期"]


# ---------------------------------------------------------------- 素材清单

def render_materials(mat: dict, draft_name: str) -> str:
    tr = mat["时间范围"]
    this, nxt = _period_words(mat)
    L = [f"# 素材清单：{mat['名称']}（{tr['写法']}）", "",
         "> 这份清单是程序从你的材料里原样摘出来的，没有分析、没有解读。"
         f"{mat['名称']}里的每一句话，都要能在下面找到出处编号（如 [S12]）；找不到出处的事不写。", "",
         f"- 时间范围：{tr['写法']}（{tr['说明']}）",
         f"- 材料文件夹：{mat['材料文件夹']}",
         f"- 整理时间：{mat['生成时间']}",
         f"- 固定结构：{'、'.join(mat['结构'])}", ""]

    files = mat["文件"]
    cnt = OrderedDict((k, 0) for k in ("期内", "上一期汇报", "范围外但被提到", "范围外"))
    for f in files:
        cnt[f["范围"]] = cnt.get(f["范围"], 0) + 1
    L += ["## 一、材料文件", "",
          "、".join(f"{k} {v} 个" for k, v in cnt.items() if v) + f"，共 {len(files)} 个。"
          "「期内」按文件修改时间或文中日期判断；「范围外但被提到」是期内材料里提到了它的文件名，只作参考。", ""]
    L += _table(["文件", "类型", "修改时间", "范围", "判断依据", "出处编号", "说明"],
                [[f["文件"], f["类型"], f["修改时间"], f["范围"], f["判断依据"], f["出处"] or "—",
                  f["说明"] or ("能读" if f["能读"] else "")] for f in files])
    L.append("")
    unread = [f for f in files if not f["能读"]]
    if unread:
        L += ["**没有读取的文件**（里面的内容不会进入素材，也不能写进周报）：", ""]
        L += [f"- {f['文件']}：{f['说明']}" for f in unread]
        L.append("")

    prev = mat.get("上期")
    L += ["## 二、上一期计划逐条对照", ""]
    if not prev:
        L += ["没有找到上一期的汇报（文件名或标题里带「周报」「月报」「汇报」「总结」的文件）。"
              f"「{REVIEW_SECTION}」一节可以不写；如果上一期写在别处，把它放进材料文件夹，再请 Codex 重新整理。", ""]
    elif not prev["计划"]:
        L += [f"上一期汇报是「{prev['文件']}」，但里面没找到「下周计划」「下月计划」这样的小标题，没有抽出计划。"
              "如果上一期确实写了计划，请告诉 Codex 是哪几条。", ""]
    else:
        L += [f"上一期汇报：{prev['文件']}（时间到 {prev['时间到']}），共 {len(prev['计划'])} 条计划。"
              "「程序初判」只是按材料里的字面线索给的参考，最后怎么写以本人说的为准。", ""]
        rows = []
        for p in prev["计划"]:
            basis = "；".join(f"{e['出处']}（{e['线索']}）" for e in p["依据"]) or "—"
            men = "、".join(e["出处"] for e in p["相关提及"]) or "—"
            judge = p["初判"] + ("，**需本人确认**" if p["需本人确认"] else "")
            rows.append([p["编号"], p["计划"], judge, basis, men])
        L += _table(["编号", "上期计划", "程序初判", "依据（出处和线索）", "只是提到（不算进展）"], rows)
        L.append("")
        ask = [p for p in prev["计划"] if p["需本人确认"]]
        if ask:
            L += ["**需本人确认**：下面这几条在本期材料里没有找到任何做过的痕迹。写草稿前先问本人做了没有——"
                  "做了的，按本人的话写并标 [本人]；没做的写「未开展」和原因。**不能写成已完成。**", ""]
            L += [f"- {p['编号']}：{p['计划']}" for p in ask]
            L.append("")
        part = [p for p in prev["计划"] if p["初判"] == "有进展"]
        if part:
            L += ["**有进展但没看到做完**：下面这几条材料里有进展，但没有「做完」的说法，一般写「进行中」或「部分完成」：", ""]
            L += [f"- {p['编号']}：{p['计划']}" for p in part]
            L.append("")

    revs = [f for f in files if f["修订"]]
    if revs:
        L += ["## 三、Word 修订痕迹", "", "修订的插入和删除已经单独编号，类别写「修订插入」「修订删除」。", ""]
        L += _table(["文件", "插入", "删除", "修订人", "修订日期"],
                    [[f["文件"], f["修订"]["插入"], f["修订"]["删除"], "、".join(f["修订"]["修订人"]) or "—",
                      "、".join(f["修订"]["日期"]) or "—"] for f in revs])
        L.append("")

    L += ["## 四、素材（按文件）", "",
          "表格只给行数、列名和各列的数字范围，程序不做统计分析。"
          "「上一期汇报」和「范围外」的素材只用来对照，不能当作本期做的事。", ""]
    by: OrderedDict[str, list] = OrderedDict()
    for u in mat["素材"]:
        by.setdefault(u["文件"], []).append(u)
    info = {f["文件"]: f for f in files}
    for fn, us in by.items():
        f = info.get(fn, {})
        L += [f"### {fn}（{f.get('范围', '')}，{f.get('类型', '')}，修改时间 {f.get('修改时间', '')}）", ""]
        L += _table(["编号", "位置", "类别", "原文"], [[u["编号"], u["位置"], u["类别"], u["文本"]] for u in us])
        L.append("")

    chats = [f["文件"] for f in files if f["类型"] == "聊天记录" and f["范围"] != "范围外"]
    L += ["## 五、写草稿前请注意", "",
          f"- 草稿写成「{draft_name}」，放在这份清单所在的文件夹里，格式见技能说明。每条后面标出处编号，如 [S12]；"
          "本人口头告诉你、材料里没有的，标 [本人]。",
          f"- 「{nxt}计划」由本人决定：先问本人；没说的写【待填写】，不要替本人定计划。",
          "- 数字、日期、编号（受访者编号、样本量、章节）照材料原样写，不换算、不估计、不凑整。",
          "- 只写材料里有的事，不夸大：「改了一部分」不写成「完成」，「打算做」不写成「做了」。"]
    if chats:
        L.append(f"- 材料里有聊天记录（{'、'.join(chats)}），里面可能有别人的私事和原话。"
                 "周报里只写和你工作有关的事实，不要转述别人的私事。")
    L.append("- 程序整理材料时不上传任何东西；但 Codex 读材料、写草稿时，内容会发给它所用的模型服务。")
    L.append("")
    return "\n".join(L)


def draft_skeleton(mat: dict) -> str:
    tr = mat["时间范围"]
    this, nxt = _period_words(mat)
    plans = ((mat.get("上期") or {}).get("计划") or [])
    L = [f"# {mat['名称']}（{tr['写法']}）", "", "汇报人：【待填写】", ""]
    for s in mat["结构"]:
        if s == REVIEW_SECTION and not plans:
            continue
        L += [f"## {s}", ""]
        if s == REVIEW_SECTION:
            L += [f"- [{p['编号']}] 【待填写】" for p in plans]
        elif s in PLAN_SECTIONS:
            L += ["- 【待填写】"]
        L.append("")
    return "\n".join(L)


# ---------------------------------------------------------------- 核对清单

def render_checklist(F: list[Finding], nums: list[dict], mat: dict, draft: Draft, draft_path: str,
                     docx_name: str | None) -> str:
    groups = {FAIL: [], WARN: [], ASK: []}
    for f in F:
        groups[f.level].append(f)
    nf, nw, na = (len(groups[k]) for k in (FAIL, WARN, ASK))
    name = mat["名称"]
    L = [f"# 核对清单：{draft.title or name}", ""]
    if nf:
        L += [f"> **结论：有 {nf} 处必须改（✗），这次没有生成 {name}.docx，现在的草稿不能交。**"
              f"请按下面「✗ 必须改」逐条改好草稿，再请 Codex 重新生成。", ""]
    else:
        L += [f"> **结论：没有必须改的问题，已生成 {docx_name}。**"
              + (f"还有 {nw} 处建议改、{na} 处需人工确认，发出前请看一遍。" if nw or na else ""), ""]
    L += [f"- 草稿：{draft_path}",
          f"- 时间范围：{mat['时间范围']['写法']}",
          f"- 核对了：每条有没有出处、出处编号在不在、数字日期编号能不能在所引出处里找到、上期计划是否逐条交代",
          f"- 结果：✗ 必须改 {nf} 处，⚠ 建议改 {nw} 处，需人工确认 {na} 处", ""]
    for lv, title in ((FAIL, "✗ 必须改"), (WARN, "⚠ 建议改"), (ASK, "需人工确认")):
        L += [f"## {title}（{len(groups[lv])}）", ""]
        if groups[lv]:
            L += _table(["检查项", "位置", "问题", "怎么改"], [[f.item, f.where, f.problem, f.fix] for f in groups[lv]])
        else:
            L.append("无。")
        L.append("")

    plans = ((mat.get("上期") or {}).get("计划") or [])
    if plans:
        wrote = {it.plan: it for it in draft.items if it.section == REVIEW_SECTION and it.plan}
        L += ["## 上期计划对照", ""]
        L += _table(["编号", "上期计划", "程序初判", "草稿写的", "草稿的出处"],
                    [[p["编号"], p["计划"], p["初判"] + ("（需本人确认）" if p["需本人确认"] else ""),
                      (wrote[p["编号"]].status or "（没写状态）") if p["编号"] in wrote else "（没写）",
                      ("、".join(wrote[p["编号"]].sids) + (" [本人]" if wrote[p["编号"]].me else "")) if p["编号"] in wrote else ""]
                     for p in plans])
        L.append("")

    L += ["## 数字、日期、编号核对明细", ""]
    if nums:
        L += _table(["位置", "类别", "内容", "结论", "在哪里找到"],
                    [[n["位置"], n["类别"], n["内容"], n["结论"], "、".join(n["出处"]) or "—"] for n in nums])
    else:
        L.append("草稿里没有需要核对的数字、日期和编号。")
    L.append("")
    L += ["## 发出前请做的事", "",
          f"- 用 Word 或 WPS 打开 {name}.docx 从头看一遍；黄色的【待填写】要补上。",
          "- 「需人工确认」的每一条都请本人再看一眼，尤其是标了 [本人] 的内容。",
          f"- {name}.docx 里不带出处标记；想知道某句话出自哪份材料，看同一文件夹里的「{name}_带出处.md」。",
          "- 周报里如果用到了聊天记录，确认没有写进别人的私事。", ""]
    return "\n".join(L)


# ---------------------------------------------------------------- 带出处

def render_sourced(draft_text: str, draft: Draft, mat: dict) -> str:
    by = {u["编号"]: u for u in mat["素材"]}
    used = []
    for it in draft.items:
        for s in it.sids:
            if s in by and s not in used:
                used.append(s)
    used.sort(key=lambda s: int(s[1:]))
    plans = ((mat.get("上期") or {}).get("计划") or [])
    L = [draft_text.rstrip(), "", "---", "", "## 出处", ""]
    if used:
        L += _table(["编号", "文件", "位置", "范围", "原文"],
                    [[s, by[s]["文件"], by[s]["位置"], by[s]["范围"], by[s]["文本"]] for s in used])
    else:
        L.append("草稿没有引用任何素材。")
    if plans:
        L += ["", "## 上一期计划", ""]
        L += _table(["编号", "计划", "上一期汇报里的位置"],
                    [[p["编号"], p["计划"], f"{p['出处']}（{mat['上期']['文件']}）"] for p in plans])
    L.append("")
    return "\n".join(L)
