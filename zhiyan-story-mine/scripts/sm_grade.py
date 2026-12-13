"""grade：模型给每篇定级（A 能拍成情节 / B 要补细节 / C 观点方法），程序核对摘的原句。按 token 计费，先报价。"""
from __future__ import annotations

import json
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import quote_check as qc
import sm_common as cm
import zy_media as zm
import zy_spend as sp

MODEL = "deepseek-v4-flash"
PROMPT_VER = "4"
MAX_CHARS = 6000
WORKERS = 6
SEC_PER_ITEM = 10  # 实测单次 10–120 秒、中位约 50 秒，6 篇并发
# 查不到平台标价时用（¥/token）。deepseek-v4-flash 实测：输入约 ¥2.7、输出约 ¥8.2 每百万
FALLBACK = {"deepseek-v4-flash": (2.7e-6, 8.2e-6)}
SYS_TOKENS = 1100
OUT_TOKENS = (260, 520)  # 平均、最多
SENSITIVE = ["真实姓名", "具体单位或学校", "工作内部事务", "财务隐私", "健康隐私", "家人隐私", "第三方隐私"]
CODE = re.compile(r"^V(\d+)$")


def prices(model: str) -> tuple[float, float, str]:
    """(每 token 输入元, 输出元, 来源)。"""
    import urllib.request
    try:
        req = urllib.request.Request(sp.origin() + "/api/pricing", headers={"User-Agent": sp.UA, "Accept": "application/json"})
        with urllib.request.urlopen(req, timeout=10) as r:
            d = json.loads(r.read().decode("utf-8"))
        g = float((d.get("group_ratio") or {}).get("default", 1))
        for m in d.get("data") or []:
            if m.get("model_name") != model or m.get("quota_type") != 0:
                continue
            ex = m.get("billing_expr") or ""
            mm = re.search(r'tier\("standard",\s*p\s*\*\s*([\d.]+)\s*\+\s*c\s*\*\s*([\d.]+)', ex)
            if mm:
                return float(mm.group(1)) * g / 1e6, float(mm.group(2)) * g / 1e6, "本站标价"
            r_in = float(m.get("model_ratio") or 0) * 2 * g / 1e6
            if r_in:
                return r_in, r_in * float(m.get("completion_ratio") or 1), "本站标价"
    except Exception:  # noqa: BLE001
        pass
    if model in FALLBACK:
        return *FALLBACK[model], "参考价（查不到本站标价）"
    raise zm.UserError(f"查不到模型 {model} 的价格：检查网络，或者模型名写错了（默认 {MODEL}）")


def est_tokens(chars: int) -> int:
    return SYS_TOKENS + int(min(chars, MAX_CHARS) * 0.75) + 30


def system_prompt(ws: Path) -> str:
    views = cm.core_views(ws)
    dirs = cm.directions(ws)
    who = zm.find_section(zm.sections(cm.profile_text(ws)), "我是谁") or ""
    who = re.sub(r"【待填写[^】]*】", "", who).strip()
    v = "\n".join(f"V{i} {x}" for i, x in enumerate(views, 1)) or "（档案里还没写核心观点，view 一律填 \"\"）"
    d = "、".join(dirs + ["其他"]) if dirs else "按文章内容用 2–6 个字概括"
    return f"""你在帮一位作者从自己的旧文里挑能讲成故事的真实经历，建「情节库」。作者是：
{who or "（档案里没写）"}

读全文后只输出一个 JSON 对象，不要解释。先写 why，再按 why 定 grade，两者不能矛盾。

why：一句话：文中有没有一件具体发生过的事、作者本人的经历占多大篇幅
grade：A / B / C
  A = 文中至少有一件具体发生过的事（哪怕只占一段）：能说出在哪儿或哪一天、和谁、做了什么或说了什么、结果怎样；能直接拍成 3–4 个镜头。细节不全不要紧，缺的写进 missing。
      例：通篇在回顾这几年，但中间有一段「上周回老家，我妈一见面就问我……我说……」，就是 A，冲突、转折都从这一段摘。
  B = 大半篇幅在讲作者本人的某段真实经历，但都是概括的（「那段时间」「经常」「每次」「这几年」），挑不出一件具体的事，要补细节才能讲成故事。
  C = 主要是观点、方法、经验总结、知识、通知、转载、评论别人的事或感慨；夹着几句自己的经历当引子或例子的，也是 C。
event：这篇讲的那件事，一句话 ≤40 字，只写文中有的（C 写主要观点）
theme：从这些里选 1 个：{d}
view：最直接体现下面哪条核心观点，填编号如 "V2"；文中的事件或作者的结论必须直接体现它，泛泛的「坚持」「努力」不算；没有填 ""
{v}
quote：文中最能代表作者的一句话，**逐字复制原文**，15–50 字

只有 A、B 再填下面这些（C 不填）：
hook：讲这个故事的开头一句（台词或画面），≤25 字，可以改写，但事实只能来自原文
conflict：冲突是什么，≤60 字，概括
conflict_src：写了这个冲突的那一句原文，**逐字复制**，15–60 字
turn：转折或结果，≤60 字，概括；文中没有就填 ""
turn_src：写了这个转折的那一句原文，**逐字复制**，15–60 字；没有填 ""
people：出场人物，如 ["导师","父亲"]，用身份不用真名
beats：4 个字符串：开头钩子、冲突升级、转折、结尾一句。只用原文里有的事和话；原文没有的写「【待补：缺什么】」
missing：讲之前要找作者本人补的细节，≤40 字，没有填 ""
sensitive：要脱敏或征得同意的，从这些里选：{"、".join(SENSITIVE)}；没有填 []
verify：文中要先核实的事实（时间、数字、结果），≤40 字，没有填 ""

不编造：文中没有的事件、人物、对话、数字一律不写。逐字复制的字段一个字都不能改。"""


def user_msg(item: dict, text: str) -> str:
    t = text[:MAX_CHARS]
    more = f"\n（原文 {len(text)} 字，这里只给了前 {MAX_CHARS} 字）" if len(text) > MAX_CHARS else ""
    return f"标题：{item['title']}\n日期：{item.get('date') or '不详'}\n正文：\n{t}{more}"


def call(model: str, sys_p: str, msg: str, key: str) -> tuple[dict | None, dict]:
    """返回 (定级, 用量)。模型回的不是 JSON 时定级是 None，但用量照记（已经扣费了）。"""
    body = {"model": model, "temperature": 0.2, "max_tokens": 1000, "response_format": {"type": "json_object"},
            "messages": [{"role": "system", "content": sys_p}, {"role": "user", "content": msg}]}
    if model.startswith("deepseek"):
        body["thinking"] = {"type": "disabled"}
    d = sp._post("/chat/completions", body, key, 180)
    try:
        c = d["choices"][0]["message"]["content"] or ""
    except (KeyError, IndexError, TypeError):
        raise sp.SpendError(f"返回里没有内容：{json.dumps(d, ensure_ascii=False)[:120]}", sp.TIMEOUT) from None
    c = re.sub(r"^```(?:json)?\s*|\s*```$", "", c.strip())
    u = d.get("usage") or {}
    try:
        out = json.loads(c)
        if not isinstance(out, dict):
            raise ValueError
    except ValueError:
        m = re.search(r"\{.*\}", c, re.S)
        try:
            out = json.loads(m.group(0)) if m else None
        except ValueError:
            out = None
        if not isinstance(out, dict):
            return None, u
    return out, u


def _s(v, n: int = 200) -> str:
    return re.sub(r"\s+", " ", str(v or "")).strip()[:n]


def verify(ws_views: int, dirs: list[str], item: dict, text: str, raw: dict, limits: list[str]) -> dict:
    """把模型的回答整理成一条记录，核对逐字复制的原句，按核对结果调整等级。"""
    g = _s(raw.get("grade"), 3).upper()[:1]
    g = g if g in cm.GRADES_OK else "C"
    rec = {"id": item["id"], "grade": g, "model_grade": g, "why": _s(raw.get("why")), "event": _s(raw.get("event"), 80),
           "theme": _s(raw.get("theme"), 20), "view": "", "flags": []}
    v = _s(raw.get("view"), 6).upper()
    m = CODE.match(v)
    if m and 1 <= int(m.group(1)) <= ws_views:
        rec["view"] = v
    if dirs and rec["theme"] not in dirs + ["其他"]:
        rec["theme"] = next((d for d in dirs if d in rec["theme"] or rec["theme"] in d), "其他")
    src = qc.Source([(item["id"], text)], unit="篇")
    nums = qc.NumberIndex([(item["id"], text)])

    def checked(field: str, label: str) -> str:
        q = _s(raw.get(field), 120)
        if not q:
            return ""
        r = src.locate(q)
        if r.status == qc.EXACT:
            return q
        if r.status == qc.NEAR and r.original:
            return r.original
        rec["flags"].append(f"{label}在原文里找不到（模型改写了），已去掉")
        return ""

    rec["quote"] = checked("quote", "金句")
    if g in ("A", "B"):
        for k, n in (("hook", 40), ("conflict", 90), ("turn", 90), ("missing", 60), ("verify", 60)):
            rec[k] = _s(raw.get(k), n)
        rec["conflict_src"] = checked("conflict_src", "冲突原句")
        rec["turn_src"] = checked("turn_src", "转折原句") if rec["turn"] else ""
        people = raw.get("people") if isinstance(raw.get("people"), list) else []
        rec["people"] = [_s(p, 12) for p in people if _s(p)][:6]
        beats = raw.get("beats") if isinstance(raw.get("beats"), list) else []
        rec["beats"] = [_s(b, 120) for b in beats][:4]
        sens = raw.get("sensitive") if isinstance(raw.get("sensitive"), list) else []
        rec["sensitive"] = [s for s in (_s(x, 12) for x in sens) if s in SENSITIVE]
        made_up = []
        for f in ("conflict", "turn", "hook", "event"):
            for s, pct in qc.numbers_in(rec.get(f, "")):
                if not nums.find(s, pct)[0]:
                    made_up.append(s + ("%" if pct else ""))
        for b in rec["beats"]:
            for s, pct in qc.numbers_in(re.sub(r"【待补[^】]*】", "", b)):
                if not nums.find(s, pct)[0]:
                    made_up.append(s + ("%" if pct else ""))
        if made_up:
            rec["flags"].append(f"数字 {'、'.join(dict.fromkeys(made_up))} 原文里没有，用之前核对")
        if g == "A" and not (rec["conflict_src"] and (rec["turn_src"] or not rec["turn"])):
            rec["grade"] = "B"
            rec["flags"].append("冲突或转折在原文里找不到对应的原句，从 A 降为 B")
        if g == "A" and not rec["turn"]:
            rec["grade"] = "B"
            rec["flags"].append("没有转折或结果，从 A 降为 B")
    risk = sorted(set(cm.RISK.findall(text)))
    if risk:
        rec["caution"] = risk
    hit = [t for t in limits if zm.canon(t) in zm.canon(text)]
    if hit:
        rec["limits"] = hit
    return rec


LOCK = "定级中.lock"
BEAT = 20  # 秒；锁文件超过 BEAT*4 没刷新，算上次的进程已经没了


class GradeLock:
    """同一个情节库同时只跑一个定级：AI 助手的执行窗口截断后进程还在跑，再跑一次会重复扣费。"""

    def __init__(self, md: Path):
        self.p = md / LOCK
        self.stop = threading.Event()

    def __enter__(self):
        if self.p.exists() and time.time() - self.p.stat().st_mtime < BEAT * 4:
            raise zm.UserError("这个情节库已经有一个定级在跑（可能是上次执行窗口断开后还在后台继续）："
                               "等 1–2 分钟再运行 grade（不加 --confirm）看还剩几篇；不要同时再跑 --confirm，会重复扣费")
        self.p.write_text(cm.now().strftime("%Y-%m-%d %H:%M:%S"), encoding="utf-8")
        threading.Thread(target=self._beat, daemon=True).start()
        return self

    def _beat(self):
        while not self.stop.wait(BEAT):
            try:
                self.p.touch()
            except OSError:
                pass

    def __exit__(self, *exc):
        self.stop.set()
        try:
            self.p.unlink()
        except OSError:
            pass


def pending(ws: Path, redo: bool, ids: list[str] | None) -> list[dict]:
    done = cm.grades(ws)
    items = cm.corpus(ws)
    if ids:
        want = {i.strip().upper() for i in ids}
        miss = want - {it["id"] for it in items}
        if miss:
            raise zm.UserError(f"情节库里没有：{'、'.join(sorted(miss))}")
        return [it for it in items if it["id"] in want]
    return [it for it in items if redo or it["id"] not in done]


def run(ws: Path, a) -> int:
    md = cm.mine_dir(ws)
    items = cm.corpus(ws)
    if not items:
        raise zm.UserError("情节库里还没有旧文：先 import")
    model = a.model or MODEL
    todo = pending(ws, a.again, a.ids)
    if a.limit:
        todo = todo[:a.limit]
    if not todo:
        print(f"{len(items)} 篇都定过级了。下一步：build 出情节库表格和网页。要换模型重新定级加 --again。")
        return 0
    p_in, p_out, how = prices(model)
    tok = [est_tokens(it["chars"]) for it in todo]
    est = sum(t * p_in + OUT_TOKENS[0] * p_out for t in tok)
    hi = sum(t * 1.2 * p_in + OUT_TOKENS[1] * p_out for t in tok)
    key = sp.resolve_key()
    if not key:
        raise zm.UserError("没有找到密钥：Codex 没接上本站时，设置环境变量 ZHIYAN_API_KEY（只在本机用，不会打印）")
    if not cm.core_views(ws):
        print("⚠ IP 档案里还没写「核心观点」：能定级，但没法按观点归类，连载也没法围着观点排。建议先补上再定级。")
    print(f"定级 {len(todo)} 篇（共 {len(items)} 篇），模型 {model}（{how}：输入每百万 token ¥{p_in * 1e6:.2f}，输出 ¥{p_out * 1e6:.2f}）")
    print(f"  预计 ¥{est:.2f}，最多约 ¥{hi:.2f}（按 token 计，每篇约 ¥{est / len(todo):.3f}）")
    mins = max(1, round(len(todo) * SEC_PER_ITEM / 60))
    print(f"  大约要 {mins} 分钟（{WORKERS} 篇一起定，模型忙时更久）；中途断了再跑同一条命令接着做")
    info = sp.account(sp.BASE_URL, key)
    lock_p = md / LOCK
    if lock_p.exists() and time.time() - lock_p.stat().st_mtime < BEAT * 4:
        print(f"  ⚠ 这个情节库有一个定级正在跑（{lock_p.read_text(encoding='utf-8')} 开始的），上面的篇数里有它正在定的："
              "等它跑完再看，不要再加 --confirm")
        return 0
    if not a.confirm:
        if info:
            where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
            print(f"  {where}约 {sp.money(info['balance'])}")
        print("还没有定级，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        if len(todo) > 30 and not a.limit:
            print(f"  篇数多的，可以先 --limit 20 试一小批，看过结果再定全部。")
        return 0
    if not sp.check(hi, True, info):
        return 1
    with GradeLock(md):
        return _grade(ws, md, items, todo, model, key, p_in, p_out)


def _grade(ws: Path, md: Path, items: list[dict], todo: list[dict], model: str, key: str, p_in: float, p_out: float) -> int:
    sys_p = system_prompt(ws)
    views, dirs, limits = len(cm.core_views(ws)), cm.directions(ws), cm.limit_terms(ws)
    led = sp.Ledger(md, "zhiyan-story-mine")
    lock = threading.Lock()
    tally = {"ok": 0, "bad": 0, "timeout": 0, "cost": 0.0, "pin": 0, "pout": 0, "n": 0}
    flush = {"cost": 0.0, "n": 0}
    stop = threading.Event()
    t0 = time.time()

    def flush_ledger():
        if flush["n"]:
            led.add("定级", model, flush["n"], flush["cost"] / flush["n"], sp.OK, cm.GRADES, "", f"{flush['n']} 篇")
            flush["cost"], flush["n"] = 0.0, 0

    def one(it):
        if stop.is_set():
            return
        try:
            text = cm.text_of(ws, it)
        except zm.UserError as e:
            with lock:
                tally["bad"] += 1
                cm.append_jsonl(md / cm.GRADES, {"id": it["id"], "error": str(e)})
            return
        msg = user_msg(it, text)
        err, raw, pin, pout = None, None, 0, 0
        for attempt in range(3):
            try:
                raw, u = call(model, sys_p, msg, key)
                pin += u.get("prompt_tokens") or 0
                pout += u.get("completion_tokens") or 0
                if raw is not None:
                    break
                err = sp.SpendError("模型返回的不是 JSON")
            except sp.SpendError as e:
                err = e
                if "余额不足" in str(e) or "密钥无效" in str(e) or e.status == sp.TIMEOUT:
                    # 超时可能已经扣了费，不自动重试
                    if e.status != sp.TIMEOUT:
                        stop.set()
                    break
                time.sleep(2 * (attempt + 1))
        u = {"prompt_tokens": pin, "completion_tokens": pout} if pin or pout else {}
        cost = pin * p_in + pout * p_out
        with lock:
            if raw is not None:
                rec = verify(views, dirs, it, text, raw, limits)
                rec.update(model=model, v=PROMPT_VER, at=cm.now().strftime("%Y-%m-%d %H:%M"))
                cm.append_jsonl(md / cm.GRADES, rec)
                tally["ok"] += 1
            else:
                st = err.status if err else sp.FAILED
                tally["timeout" if st == sp.TIMEOUT else "bad"] += 1
                cm.append_jsonl(md / cm.GRADES, {"id": it["id"], "error": str(err)[:200], "status": st})
                if st == sp.TIMEOUT:
                    led.add("定级", model, 1, None, sp.TIMEOUT, "", it["id"], f"{it['id']}：{err}")
            tally["cost"] += cost
            tally["pin"] += u.get("prompt_tokens") or 0
            tally["pout"] += u.get("completion_tokens") or 0
            flush["cost"] += cost
            flush["n"] += 1 if u else 0
            tally["n"] += 1
            if flush["n"] >= 50:
                flush_ledger()
            if tally["n"] % 10 == 0 or tally["n"] == len(todo):
                print(f"  …{tally['n']}/{len(todo)}，已花约 ¥{tally['cost']:.2f}", flush=True)

    try:
        with ThreadPoolExecutor(WORKERS) as ex:
            list(ex.map(one, todo))
    except KeyboardInterrupt:
        stop.set()
        print("中途停下了：已定级的都存着，再运行同一条命令接着做。")
    finally:
        with lock:
            flush_ledger()

    gs = cm.grades(ws)
    by = {g: sum(1 for r in gs.values() if r["grade"] == g) for g in cm.GRADES_OK}
    now_ids = {it["id"] for it in todo}
    down = sum(1 for r in gs.values() if r["id"] in now_ids and r.get("model_grade") == "A" and r["grade"] == "B")
    print(f"定级完成 {tally['ok']} 篇，用时 {time.time() - t0:.0f} 秒；这次 token：输入 {tally['pin']:,}、输出 {tally['pout']:,}，"
          f"约 ¥{tally['cost']:.2f}（按标价算，以控制台使用日志为准）")
    if down:
        print(f"  · {down} 篇模型给了 A，但冲突或转折在原文里找不到原句，程序降成了 B")
    if tally["bad"] or tally["timeout"]:
        print(f"  · 没定成的 {tally['bad'] + tally['timeout']} 篇（失败 {tally['bad']}、超时 {tally['timeout']}）："
              "再运行同一条命令只补这几篇")
    if stop.is_set() and tally["ok"] < len(todo):
        print("  · 余额不足或密钥有问题，停下了")
    print(f"情节库现在：A {by['A']} 篇、B {by['B']} 篇、C {by['C']} 篇（共 {len(items)} 篇，没定级 {len(items) - len(gs)} 篇）")
    print("下一步：build 出 情节库.xlsx 和 情节库.html，请本人看 A 和 B。")
    zm.remember_workspace(ws)
    return 0 if not (tally["bad"] or tally["timeout"]) else 1
