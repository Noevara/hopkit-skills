#!/usr/bin/env python3
"""装机配置·兼容性核对：按预算和用途出三档配置单（CPU、主板、内存、显卡、硬盘、电源、机箱、散热），
核对配置单的兼容性（CPU 插槽、DDR4/DDR5、显卡长度、电源功率、M.2 数量、内存插槽、散热高度），
算整机功耗、总价和性价比，出 Excel 配置单和 Word 装机清单。
全部在本机算：不联网、不上传配置单、不调模型。内置参数表只覆盖常见型号，型号参数以厂商页面为准。
"""
from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

hk.ROOT = Path(__file__).resolve().parent.parent  # find/list 从技能目录的 references/routes.json 读

# ---------------------------------------------------------------- 内置参数表
# 价格是整机市场的常见参考价（元），会随行情波动；型号参数以厂商页面为准。

CPUS = [
    dict(name="Intel i3-12100F", socket="LGA1700", mem=["DDR4", "DDR5"], tdp=60, price=649, score=42, spec="4核8线程", igpu=False),
    dict(name="Intel i3-12100", socket="LGA1700", mem=["DDR4", "DDR5"], tdp=60, price=899, score=42, spec="4核8线程 核显", igpu=True),
    dict(name="Intel i5-12400F", socket="LGA1700", mem=["DDR4", "DDR5"], tdp=65, price=749, score=58, spec="6核12线程", igpu=False),
    dict(name="Intel i5-12400", socket="LGA1700", mem=["DDR4", "DDR5"], tdp=65, price=999, score=58, spec="6核12线程 核显", igpu=True),
    dict(name="Intel i5-13400F", socket="LGA1700", mem=["DDR4", "DDR5"], tdp=75, price=999, score=68, spec="10核16线程", igpu=False),
    dict(name="Intel i5-13400", socket="LGA1700", mem=["DDR4", "DDR5"], tdp=75, price=1199, score=68, spec="10核16线程 核显", igpu=True),
    dict(name="Intel i5-13600KF", socket="LGA1700", mem=["DDR4", "DDR5"], tdp=125, price=1599, score=82, spec="14核20线程", igpu=False),
    dict(name="Intel i7-13700KF", socket="LGA1700", mem=["DDR4", "DDR5"], tdp=150, price=2299, score=92, spec="16核24线程", igpu=False),
    dict(name="Intel i9-13900K", socket="LGA1700", mem=["DDR4", "DDR5"], tdp=200, price=3599, score=100, spec="24核32线程 核显", igpu=True),
    dict(name="AMD R5 5600", socket="AM4", mem=["DDR4"], tdp=65, price=549, score=52, spec="6核12线程", igpu=False),
    dict(name="AMD R5 5600G", socket="AM4", mem=["DDR4"], tdp=65, price=649, score=50, spec="6核12线程 核显", igpu=True),
    dict(name="AMD R7 5700X", socket="AM4", mem=["DDR4"], tdp=65, price=899, score=60, spec="8核16线程", igpu=False),
    dict(name="AMD R5 7500F", socket="AM5", mem=["DDR5"], tdp=65, price=999, score=68, spec="6核12线程", igpu=False),
    dict(name="AMD R7 7700", socket="AM5", mem=["DDR5"], tdp=65, price=1699, score=78, spec="8核16线程 核显", igpu=True),
    dict(name="AMD R7 7800X3D", socket="AM5", mem=["DDR5"], tdp=90, price=2599, score=95, spec="8核16线程 大缓存", igpu=True),
    dict(name="AMD R9 7950X", socket="AM5", mem=["DDR5"], tdp=170, price=3599, score=100, spec="16核32线程 核显", igpu=True),
]

MBS = [
    dict(name="华硕 PRIME A520M-K", socket="AM4", mem="DDR4", dimm=2, m2=1, form="M-ATX", price=379, cpu_max=95),
    dict(name="华擎 B550M Pro4", socket="AM4", mem="DDR4", dimm=4, m2=2, form="M-ATX", price=499, cpu_max=150),
    dict(name="华硕 TUF B550M-PLUS", socket="AM4", mem="DDR4", dimm=4, m2=2, form="M-ATX", price=699, cpu_max=150),
    dict(name="华硕 PRIME H610M-K D4", socket="LGA1700", mem="DDR4", dimm=2, m2=1, form="M-ATX", price=479, cpu_max=125),
    dict(name="微星 PRO B760M-A DDR4", socket="LGA1700", mem="DDR4", dimm=4, m2=2, form="M-ATX", price=799, cpu_max=180),
    dict(name="华硕 TUF B760M-PLUS D5", socket="LGA1700", mem="DDR5", dimm=4, m2=2, form="M-ATX", price=999, cpu_max=180),
    dict(name="微星 MPG Z790 EDGE TI", socket="LGA1700", mem="DDR5", dimm=4, m2=4, form="ATX", price=2299, cpu_max=250),
    dict(name="技嘉 B650M AORUS ELITE AX", socket="AM5", mem="DDR5", dimm=4, m2=2, form="M-ATX", price=1099, cpu_max=170),
    dict(name="华硕 TUF B650M-PLUS", socket="AM5", mem="DDR5", dimm=4, m2=2, form="M-ATX", price=1199, cpu_max=170),
    dict(name="微星 MPG X670E CARBON", socket="AM5", mem="DDR5", dimm=4, m2=4, form="ATX", price=2999, cpu_max=250),
]

RAMS = [
    dict(name="光威 天策 8G DDR4 3200", type="DDR4", gb=8, sticks=1, speed=3200, price=119),
    dict(name="金百达 16G DDR4 3200", type="DDR4", gb=16, sticks=1, speed=3200, price=179),
    dict(name="金百达 32G(16G×2) DDR4 3600", type="DDR4", gb=32, sticks=2, speed=3600, price=339),
    dict(name="金百达 16G DDR5 6000", type="DDR5", gb=16, sticks=1, speed=6000, price=299),
    dict(name="金百达 32G(16G×2) DDR5 6000", type="DDR5", gb=32, sticks=2, speed=6000, price=549),
    dict(name="光威 神武 64G(32G×2) DDR5 6400", type="DDR5", gb=64, sticks=2, speed=6400, price=999),
]

GPUS = [
    dict(name="无独显（用核显）", length=0, tdp=0, price=0, score=0, vram=0),
    dict(name="影驰 RTX 3050 8G", length=242, tdp=130, price=1499, score=38, vram=8),
    dict(name="撼讯 RX 7600 8G", length=220, tdp=165, price=1799, score=48, vram=8),
    dict(name="华硕 DUAL RTX 4060 8G", length=227, tdp=115, price=2199, score=55, vram=8),
    dict(name="七彩虹 战斧 RTX 4060 Ti 8G", length=240, tdp=160, price=2899, score=65, vram=8),
    dict(name="蓝宝石 RX 7800 XT 16G", length=320, tdp=263, price=3799, score=82, vram=16),
    dict(name="影驰 RTX 4070 SUPER 12G", length=300, tdp=220, price=4499, score=85, vram=12),
    dict(name="技嘉 RTX 4070 Ti SUPER 16G", length=336, tdp=285, price=6299, score=95, vram=16),
    dict(name="蓝宝石 RX 7900 XTX 24G", length=320, tdp=355, price=6999, score=98, vram=24),
    dict(name="华硕 TUF RTX 4080 SUPER 16G", length=348, tdp=320, price=7999, score=100, vram=16),
]

SSDS = [
    dict(name="铠侠 RC20 500G", gb=500, m2=True, price=229),
    dict(name="致态 TiPlus7100 1T", gb=1000, m2=True, price=429),
    dict(name="致态 TiPlus7100 2T", gb=2000, m2=True, price=799),
    dict(name="三星 990 PRO 2T", gb=2000, m2=True, price=1099),
    dict(name="希捷 酷鱼 2T 机械硬盘", gb=2000, m2=False, price=349),
]

PSUS = [
    dict(name="长城 额定 450W", watt=450, grade="白牌", price=229),
    dict(name="航嘉 WD500K 500W", watt=500, grade="铜牌", price=269),
    dict(name="微星 A550BN 550W", watt=550, grade="铜牌", price=299),
    dict(name="振华 冰山金蝶 650W", watt=650, grade="金牌", price=399),
    dict(name="海韵 FOCUS GX-750", watt=750, grade="金牌全模", price=599),
    dict(name="长城 巨龙 850W", watt=850, grade="金牌", price=699),
    dict(name="海韵 PRIME GX-1000", watt=1000, grade="金牌全模", price=1199),
]

CASES = [
    dict(name="先马 平头哥 M1", form="M-ATX", max_gpu=330, max_cooler=160, price=129),
    dict(name="爱国者 星璨 岚", form="M-ATX", max_gpu=400, max_cooler=165, price=199),
    dict(name="先马 趣造", form="M-ATX", max_gpu=300, max_cooler=160, price=199),
    dict(name="酷冷至尊 MB400L", form="M-ATX", max_gpu=344, max_cooler=166, price=249),
    dict(name="乔思伯 D31", form="M-ATX", max_gpu=400, max_cooler=168, price=299),
    dict(name="追风者 P400A", form="ATX", max_gpu=420, max_cooler=170, price=399),
    dict(name="乔思伯 A4", form="ITX", max_gpu=325, max_cooler=55, price=399),
    dict(name="联力 包豪斯 O11D", form="ATX", max_gpu=420, max_cooler=167, price=699),
]

COOLERS = [
    dict(name="盒装自带散热器", kind="下压", height=60, max_tdp=100, price=0),
    dict(name="利民 AXP90-X47", kind="下压", height=47, max_tdp=100, price=129),
    dict(name="利民 AX120 R SE", kind="单塔", height=154, max_tdp=180, price=69),
    dict(name="利民 PA120 SE", kind="双塔", height=155, max_tdp=220, price=169),
    dict(name="九州风神 大霜塔", kind="双塔", height=157, max_tdp=240, price=199),
    dict(name="利民 FC140", kind="双塔", height=160, max_tdp=260, price=299),
    dict(name="猫头鹰 NH-D15", kind="双塔", height=165, max_tdp=280, price=699),
]

NO_GPU = GPUS[0]
TABLE = {"CPU": CPUS, "主板": MBS, "内存": RAMS, "显卡": GPUS,
         "硬盘": SSDS, "电源": PSUS, "机箱": CASES, "散热": COOLERS}

CATS = ["CPU", "主板", "内存", "显卡", "硬盘", "电源", "机箱", "散热"]
CAT_ALIAS = {
    "cpu": "CPU", "处理器": "CPU", "主板": "主板", "内存": "内存", "内存条": "内存",
    "显卡": "显卡", "gpu": "显卡", "硬盘": "硬盘", "固态": "硬盘", "ssd": "硬盘",
    "电源": "电源", "psu": "电源", "机箱": "机箱", "散热": "散热", "散热器": "散热",
}

USES = ("办公", "游戏", "剪辑", "设计")
USE_NOTE = {
    "办公": "核显办公机，重点在稳定、安静、内存和硬盘够用",
    "游戏": "预算优先给显卡，CPU 够带动显卡就行",
    "剪辑": "CPU 和内存优先，显卡次之，硬盘要大",
    "设计": "显卡和 CPU 均衡，内存 32G 起步",
}
TIERS = [("够用版", 0.78), ("均衡版", 0.92), ("拉满版", 1.00)]
ORDER = {
    "办公": ["CPU", "主板", "内存", "硬盘", "机箱", "散热", "电源"],
    "游戏": ["显卡", "CPU", "主板", "内存", "机箱", "散热", "硬盘", "电源"],
    "剪辑": ["CPU", "主板", "内存", "显卡", "硬盘", "机箱", "散热", "电源"],
    "设计": ["显卡", "CPU", "主板", "内存", "硬盘", "机箱", "散热", "电源"],
}
PERF_W = {  # 性能权重：CPU、显卡、内存、硬盘
    "办公": (0.72, 0.00, 0.14, 0.14),
    "游戏": (0.35, 0.62, 0.015, 0.015),
    "剪辑": (0.56, 0.29, 0.07, 0.08),
    "设计": (0.42, 0.44, 0.07, 0.07),
}
RAM_MIN = {"办公": 16, "游戏": 16, "剪辑": 32, "设计": 32}
SSD_MIN = {"办公": 500, "游戏": 1000, "剪辑": 1000, "设计": 1000}
RAM_CAP = {"办公": 32, "游戏": 16, "剪辑": 32, "设计": 32}   # 超过这个容量不再加分
SSD_CAP = {"办公": 1000, "游戏": 1000, "剪辑": 2000, "设计": 2000}

POWER_NOTE = "整机峰值按 CPU 峰值 + 显卡峰值 + 主板 30W + 每根内存 5W + 硬盘 + 风扇余量估算；电源按峰值 ×1.5 选。"


# ---------------------------------------------------------------- 通用小工具

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


NUMCELL = re.compile(r"^[¥+\-]?[\d,]+(?:\.\d+)?\s*(?:W|%|分|G|TB|mm)?$")


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) if rows else dw(h) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=bool(NUMCELL.match(str(v).strip())))
                        for i, v in enumerate(r)))


def money(x):
    return "—" if x is None else f"¥{x:,.0f}"


def norm(s):
    s = str(s or "").lower()
    for ch in " 　()（）[]【】·/\\-—_,，×*x":
        s = s.replace(ch, "")
    return s


def cat_of(text):
    t = str(text or "").lower().replace(" ", "")
    for k, v in CAT_ALIAS.items():
        if k in t:
            return v
    return None


def find_item(cat, name):
    """在参数表里找型号：返回 (类别, 条目)，找不到返回 (None, None)"""
    key = norm(name)
    if not key:
        return None, None
    pools = [(cat, TABLE[cat])] if cat in TABLE else list(TABLE.items())
    best, blen = (None, None), 0
    for c, items in pools:
        for it in items:
            n = norm(it["name"])
            if n and (n == key or n in key or key in n) and len(n) > blen:
                best, blen = (c, it), len(n)
    return best


def spec(cat, it):
    if cat == "CPU":
        return f"{it['socket']} · {it['spec']} · {it['tdp']}W"
    if cat == "主板":
        return f"{it['socket']} · {it['mem']} · {it['dimm']}×DIMM · {it['m2']}×M.2"
    if cat == "内存":
        return f"{it['type']} {it['speed']} · {it['gb']}G（{it['sticks']} 条）"
    if cat == "显卡":
        return "核显" if it["tdp"] == 0 else f"{it['vram']}G · 长 {it['length']}mm · {it['tdp']}W"
    if cat == "硬盘":
        cap = f"{it['gb'] // 1000}TB" if it["gb"] >= 1000 else f"{it['gb']}G"
        return cap + (" · M.2 NVMe" if it["m2"] else " · SATA")
    if cat == "电源":
        return f"额定 {it['watt']}W · {it['grade']}"
    if cat == "机箱":
        return f"{it['form']} · 显卡限长 {it['max_gpu']}mm · 散热限高 {it['max_cooler']}mm"
    if cat == "散热":
        return f"{it['kind']} · 高 {it['height']}mm · 压 {it['max_tdp']}W"
    return ""


def peak(P):
    p = 15
    if P.get("CPU"):
        p += P["CPU"]["tdp"]
    if P.get("显卡"):
        p += P["显卡"]["tdp"]
    if P.get("主板"):
        p += 30
    sticks = P.get("_sticks") or (P["内存"]["sticks"] if P.get("内存") else 0)
    p += 5 * sticks
    d = P.get("硬盘")
    if d:
        p += 8 if d["m2"] else 12
    return p


def psu_need(P):
    return int(math.ceil(peak(P) * 1.5 / 50.0) * 50)


def perf(P, use):
    cpu = P.get("CPU")["score"] if P.get("CPU") else 0
    gpu = P.get("显卡")["score"] if P.get("显卡") else 0
    gb = P.get("内存")["gb"] if P.get("内存") else 0
    disk = P.get("硬盘")["gb"] if P.get("硬盘") else 0
    w = PERF_W[use]
    return (cpu * w[0] + gpu * w[1] + min(gb, RAM_CAP[use]) / RAM_CAP[use] * 100 * w[2]
            + min(disk, SSD_CAP[use]) / SSD_CAP[use] * 100 * w[3])


# ---------------------------------------------------------------- 选配件

def _allowed_cpus(use):
    return [c for c in CPUS if c["igpu"]] if use == "办公" else CPUS


def _combos(use):
    """把常见的完整组合走一遍，逐套给出配件表（主板按供电上限卡 CPU）"""
    gpus = [NO_GPU] if use == "办公" else [g for g in GPUS if g["tdp"] > 0]
    disks = [s for s in SSDS if s["m2"] and s["gb"] >= SSD_MIN[use]]
    for cpu in _allowed_cpus(use):
        for mb in [m for m in MBS if m["socket"] == cpu["socket"] and m["cpu_max"] >= cpu["tdp"]]:
            for ram in [r for r in RAMS if r["type"] == mb["mem"]
                        and r["gb"] >= RAM_MIN[use] and r["sticks"] <= mb["dimm"]]:
                for gpu in gpus:
                    cases = [c for c in CASES if c["max_gpu"] >= gpu["length"]]
                    if not cases:
                        continue
                    case = min(cases, key=lambda c: (c["price"], -c["max_cooler"]))
                    coolers = [k for k in COOLERS if k["height"] <= case["max_cooler"]
                               and k["max_tdp"] >= cpu["tdp"]]
                    if not coolers:
                        continue
                    cooler = min(coolers, key=lambda k: (k["price"], -k["max_tdp"]))
                    for disk in disks:
                        P = {"CPU": cpu, "主板": mb, "内存": ram, "显卡": gpu,
                             "硬盘": disk, "机箱": case, "散热": cooler,
                             "_sticks": ram["sticks"], "_m2": 1 if disk["m2"] else 0}
                        ok = [p for p in PSUS if p["watt"] >= psu_need(P)]
                        if not ok:
                            continue
                        P["电源"] = min(ok, key=lambda p: (p["price"], p["watt"]))
                        yield P


def build_total(P):
    return sum(P[c]["price"] for c in CATS)


def best_build(use, cap):
    """预算内取性能最高的一套；同性能取更便宜的"""
    best, best_key = None, None
    for P in _combos(use):
        total = build_total(P)
        if total > cap:
            continue
        key = (round(perf(P, use), 6), -total)
        if best_key is None or key > best_key:
            best, best_key = P, key
    if best is None:
        raise hk.UserError("这套预算配不出完整的一台机器，把预算加几百再试")
    return {c: best[c] for c in CATS if c in best}, best


def min_cost(use):
    """这个用途最低能配出多少钱一台"""
    return min(build_total(P) for P in _combos(use))


# ---------------------------------------------------------------- 兼容性检查

def _bnames(ms, k=2):
    return "、".join(f"{m['name']}（¥{m['price']}）" for m in ms[:k])


def run_checks(P):
    cpu, mb, ram = P.get("CPU"), P.get("主板"), P.get("内存")
    gpu, case, cooler, psu, disk = (P.get("显卡"), P.get("机箱"), P.get("散热"),
                                    P.get("电源"), P.get("硬盘"))
    sticks = P.get("_sticks") or (ram["sticks"] if ram else 0)
    m2 = P.get("_m2", 1 if disk and disk["m2"] else 0)
    pk, need = peak(P), psu_need(P)
    out = []

    if cpu and not mb:
        out.append(("⚠", "缺主板", f"CPU 是 {cpu['socket']} 插槽，没找到主板", "补一块接口对得上的主板"))
    if mb and not cpu:
        out.append(("⚠", "缺 CPU", f"主板是 {mb['socket']} 插槽，没找到 CPU", "补一颗接口对得上的 CPU"))
    if cpu and mb and cpu["socket"] != mb["socket"]:
        ms = sorted([m for m in MBS if m["socket"] == cpu["socket"]],
                    key=lambda m: abs(m["price"] - mb["price"]))[:2]
        cs = sorted([c for c in CPUS if c["socket"] == mb["socket"]],
                    key=lambda c: abs(c["price"] - cpu["price"]))[:2]
        fix = "换主板：" + _bnames(ms)
        if cs:
            fix += "；或者换 CPU：" + "、".join(f"{c['name']}（¥{c['price']}）" for c in cs)
        out.append(("✘", "CPU 插槽",
                    f"CPU {cpu['name']} 是 {cpu['socket']}，主板 {mb['name']} 是 {mb['socket']}，装不上", fix))

    if ram and mb and ram["type"] != mb["mem"]:
        ms = sorted([m for m in MBS if (not cpu or m["socket"] == cpu["socket"]) and m["mem"] == ram["type"]],
                    key=lambda m: m["price"])[:2]
        rs = sorted([r for r in RAMS if r["type"] == mb["mem"] and r["gb"] >= min(ram["gb"], 16)],
                    key=lambda r: r["price"])[:2]
        fix = "换内存：" + _bnames(rs) if rs else ""
        if ms:
            fix = (fix + "；或换主板：" + _bnames(ms)) if fix else "换主板：" + _bnames(ms)
        out.append(("✘", "内存代数",
                    f"内存 {ram['name']} 是 {ram['type']}，主板 {mb['name']} 只吃 {mb['mem']}，插不上", fix))

    if ram and cpu and ram["type"] not in cpu["mem"]:
        cs = sorted([c for c in CPUS if ram["type"] in c["mem"]],
                    key=lambda c: abs(c["price"] - (cpu["price"] if cpu else 0)))[:2]
        out.append(("✘", "CPU 内存支持",
                    f"CPU {cpu['name']} 只支持 {'/'.join(cpu['mem'])}，内存是 {ram['type']}",
                    "换 CPU：" + "、".join(f"{c['name']}（¥{c['price']}）" for c in cs) + "；或换内存"))

    if gpu and case and gpu["length"] > case["max_gpu"]:
        cs = sorted([c for c in CASES if c["max_gpu"] >= gpu["length"]],
                    key=lambda c: (c["price"], -c["max_gpu"]))[:2]
        out.append(("✘", "显卡长度",
                    f"显卡 {gpu['name']} 长 {gpu['length']}mm，机箱 {case['name']} 只到 {case['max_gpu']}mm，塞不进去",
                    "换机箱：" + "、".join(f"{c['name']}（限长 {c['max_gpu']}mm，¥{c['price']}）" for c in cs)))

    if psu and psu["watt"] < pk * 1.5:
        ok = sorted([p for p in PSUS if p["watt"] >= need], key=lambda p: p["price"])[:2]
        out.append(("✘", "电源功率",
                    f"整机峰值约 {pk}W，按 ×1.5 要 {need}W，现在只有 {psu['watt']}W，满载容易重启",
                    ("换电源：" + "、".join(f"{p['name']}（¥{p['price']}）" for p in ok)) if ok else "内置表里没有够大的电源，选额定 1000W 以上"))
    if not psu:
        out.append(("⚠", "缺电源", f"整机峰值约 {pk}W，建议额定 {need}W", "补一个额定功率够的电源"))

    if mb and m2 > mb["m2"]:
        ms = sorted([m for m in MBS if (not cpu or m["socket"] == cpu["socket"]) and m["m2"] >= m2],
                    key=lambda m: m["price"])[:2]
        out.append(("✘", "M.2 接口",
                    f"有 {m2} 块 M.2 硬盘，主板 {mb['name']} 只有 {mb['m2']} 个 M.2 接口",
                    ("换主板：" + _bnames(ms)) if ms else "减少 M.2 硬盘，或加 PCIe 转接卡"))

    if mb and sticks > mb["dimm"]:
        ms = sorted([m for m in MBS if (not cpu or m["socket"] == cpu["socket"]) and m["dimm"] >= sticks],
                    key=lambda m: m["price"])[:2]
        fix = "把 {0} 根换成 2 根大容量的".format(sticks) if sticks > 2 else "换主板"
        if ms:
            fix = "换主板：" + _bnames(ms) + "；或者把 {0} 根换成 2 根大容量的".format(sticks)
        out.append(("✘", "内存插槽",
                    f"一共 {sticks} 根内存，主板 {mb['name']} 只有 {mb['dimm']} 个内存插槽", fix))

    if cooler and case and cooler["height"] > case["max_cooler"]:
        ok = sorted([k for k in COOLERS if k["height"] <= case["max_cooler"]
                     and (not cpu or k["max_tdp"] >= cpu["tdp"])], key=lambda k: k["price"])[:2]
        out.append(("✘", "散热高度",
                    f"散热器 {cooler['name']} 高 {cooler['height']}mm，机箱 {case['name']} 限高 {case['max_cooler']}mm，盖不上侧板",
                    ("换散热：" + "、".join(f"{k['name']}（高 {k['height']}mm，¥{k['price']}）" for k in ok)) if ok else "换机箱或改用 240 水冷"))

    if cooler and cpu and cooler["max_tdp"] < cpu["tdp"]:
        ok = sorted([k for k in COOLERS if k["max_tdp"] >= cpu["tdp"]], key=lambda k: k["price"])[:2]
        out.append(("⚠", "散热能力",
                    f"CPU {cpu['name']} 峰值 {cpu['tdp']}W，散热器 {cooler['name']} 只压 {cooler['max_tdp']}W，会降频",
                    ("换散热：" + "、".join(f"{k['name']}（压 {k['max_tdp']}W，¥{k['price']}）" for k in ok)) if ok else "换更强的散热"))

    for c, hint in (("内存", "补内存"), ("硬盘", "补硬盘"), ("机箱", "补机箱"), ("散热", "补散热")):
        if not P.get(c):
            out.append(("⚠", "缺" + c, f"配置单里没写{c}", hint))
    if not P.get("显卡"):
        out.append(("⚠", "缺显卡", "配置单里没写显卡（纯核显办公机可以忽略）", "不加也行，用核显"))
    return out


# ---------------------------------------------------------------- 读配置单

def sheet_rows(ws):
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    hrow, cols = None, {}
    for i, r in enumerate(rows[:20]):
        cells = [str(c or "") for c in r]
        if any("型号" in c for c in cells) and any(("类别" in c or "配件" in c) for c in cells):
            hrow = i
            for j, c in enumerate(cells):
                c = c.replace(" ", "")
                if "型号" in c and "model" not in cols:
                    cols["model"] = j
                elif ("类别" in c or "配件" in c) and "cat" not in cols:
                    cols["cat"] = j
                elif ("参数" in c or "规格" in c) and "spec" not in cols:
                    cols["spec"] = j
                elif ("价格" in c or "单价" in c) and "price" not in cols:
                    cols["price"] = j
                elif "数量" in c and "qty" not in cols:
                    cols["qty"] = j
            break
    if hrow is None or "model" not in cols:
        return None
    out = []
    for r in rows[hrow + 1:]:
        def cell(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None
        model = str(cell("model") or "").strip()
        catraw = str(cell("cat") or "").strip()
        if not model:
            continue
        if any(w in catraw for w in ("合计", "总价", "小计")):
            continue
        cat = cat_of(catraw) or cat_of(model)
        price = cell("price")
        try:
            price = float(price) if price not in (None, "") else None
        except (TypeError, ValueError):
            price = None
        qty = cell("qty")
        try:
            qty = int(float(qty)) if qty not in (None, "") else 1
        except (TypeError, ValueError):
            qty = 1
        found_cat, item = find_item(cat, model)
        out.append(dict(cat_raw=catraw, cat=cat, model=model, spec=str(cell("spec") or ""),
                        price=price, qty=max(qty, 1), item=item, item_cat=found_cat))
    return out


def summarize(rows):
    P, total, unknown = {}, 0.0, []
    m2, sticks = 0, 0
    for r in rows:
        price = r["price"] if r["price"] is not None else (r["item"]["price"] if r["item"] else 0)
        total += price * r["qty"]
        if not r["item"]:
            unknown.append(r["model"])
            continue
        cat = r["item_cat"]
        if cat not in P:
            P[cat] = r["item"]
        if cat == "内存":
            sticks += r["item"]["sticks"] * r["qty"]
        if cat == "硬盘" and r["item"]["m2"]:
            m2 += r["qty"]
    if sticks:
        P["_sticks"] = sticks
    if m2:
        P["_m2"] = m2
    return P, total, unknown


# ---------------------------------------------------------------- Word / Excel 工具

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.2)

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
        f.line_spacing = 1.35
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


def _style(ws, head, rows, widths, start=1, money_cols=(), bold_last=False):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    thin = Side(style="thin", color="D0D0D0")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    for j, h in enumerate(head, 1):
        c = ws.cell(start, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E8EEF7")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bd
    for i, r in enumerate(rows, start + 1):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            c.border = bd
            if j in money_cols:
                c.number_format = "#,##0"
        if bold_last and i == start + len(rows):
            for j in range(1, len(head) + 1):
                ws.cell(i, j).font = Font(bold=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(start + 1, 1)


# ---------------------------------------------------------------- build

def _psu_extra(picks, part, cat):
    """换了某个件之后电源要跟着换的话，多花多少钱；返回 (差价, 新电源名)"""
    test = dict(picks)
    test[cat] = part
    psu = picks.get("电源")
    if not psu or psu["watt"] >= psu_need(test):
        return 0, ""
    ok = [p for p in PSUS if p["watt"] >= psu_need(test)]
    if not ok:
        return None, ""
    p2 = min(ok, key=lambda p: p["price"])
    return p2["price"] - psu["price"], p2["name"]


def _upgrades(picks):
    lines = []
    gpu, cpu = picks.get("显卡"), picks.get("CPU")
    case, mb = picks.get("机箱"), picks.get("主板")
    if gpu and case and gpu["tdp"] > 0:
        nxt = [g for g in GPUS if g["tdp"] > 0 and g["score"] > gpu["score"]
               and g["length"] <= case["max_gpu"]]
        if nxt:
            n = min(nxt, key=lambda g: g["price"])
            extra, pname = _psu_extra(picks, n, "显卡")
            if extra is not None:
                tail = f"，电源一起换 {pname}" if pname else ""
                lines.append(f"再加约 ¥{n['price'] - gpu['price'] + extra:,} 显卡换 {n['name']}"
                             f"{tail}，性能分 {gpu['score']} → {n['score']}")
    if cpu and mb:
        nxt = [c for c in CPUS if c["socket"] == mb["socket"] and c["score"] > cpu["score"]
               and c["tdp"] <= mb["cpu_max"]]
        if nxt:
            n = min(nxt, key=lambda c: c["price"])
            extra, pname = _psu_extra(picks, n, "CPU")
            if extra is not None:
                tail = f"，电源一起换 {pname}" if pname else ""
                lines.append(f"再加约 ¥{n['price'] - cpu['price'] + extra:,} CPU 换 {n['name']}（{n['spec']}）{tail}")
    if not lines:
        lines.append("这一档已经接近预算上限，再加钱只能整体换一档。")
    return lines


def build_xlsx(out, tiers, budget, use):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    head = ["档位", "总价（元）", "预算占比", "整机峰值功耗（W）", "建议电源", "性能分", "性价比（分/千元）", "说明"]
    rows = [[t["name"], t["total"], f"{t['total'] / budget * 100:.0f}%", t["peak"],
             f"≥{t['need']}W", round(t["perf"], 1), float(t["cp"]),
             t["note"] if t["note"] != USE_NOTE[use] else ""] for t in tiers]
    _style(ws, head, rows, [10, 12, 10, 18, 10, 9, 18, 46], money_cols=(2,))
    for t in tiers:
        w = wb.create_sheet(t["name"])
        head = ["类别/配件", "型号", "参数", "价格", "数量", "小计"]
        rows = [[c, t["picks"][c]["name"], spec(c, t["picks"][c]), t["picks"][c]["price"], 1,
                 t["picks"][c]["price"]] for c in CATS if c in t["picks"]]
        rows.append(["合计", "", "", "", "", t["total"]])
        _style(w, head, rows, [12, 34, 40, 10, 8, 10], money_cols=(4, 6), bold_last=True)
    wb.save(str(out))


def build_docx(out, tiers, budget, use):
    d = Doc()
    d.p("装机清单", 20, "黑体", True, center=True, after=2)
    d.p(f"预算 {budget:,} 元　｜　用途：{use}　｜　三档配置", 9.5, color=(110, 110, 110), center=True, after=4)
    d.p(USE_NOTE[use], 10, center=True, after=8)
    d.p("型号参数和价格以厂商页面、电商实时价为准，脚本内置的只是常见型号和参考价；下单前逐件核对一次。",
        9, color=(120, 120, 120), center=True, after=10)

    d.h("一、三档对比")
    rows = [[t["name"], money(t["total"]), f"{t['peak']}W", f"≥{t['need']}W",
             round(t["perf"], 1), t["cp"]] for t in tiers]
    d.table(["档位", "总价", "峰值功耗", "建议电源", "性能分", "性价比"], rows, [2.6, 2.4, 2.6, 2.4, 2.2, 2.6])
    d.hint("性价比 = 性能分 ÷ 总价 × 1000，越高越划算；性能分按用途加权，办公看 CPU，游戏看显卡。"
           + POWER_NOTE)

    secs = ["二", "三", "四"]
    for i, t in enumerate(tiers):
        d.h(f"{secs[i]}、{t['name']}（{money(t['total'])}，预算的 {t['total'] / budget * 100:.0f}%）")
        rows = [[c, t["picks"][c]["name"], spec(c, t["picks"][c]), money(t["picks"][c]["price"]), 1]
                for c in CATS if c in t["picks"]]
        d.table(["类别", "型号", "参数", "单价", "数量"], rows, [2.0, 4.6, 5.4, 2.2, 1.4])
        d.p(f"整机峰值约 {t['peak']}W，建议额定 {t['need']}W 电源；性能分 {t['perf']:.1f}，性价比 {t['cp']}。", 10, after=2)
        issues = t["issues"]
        if issues:
            d.p("兼容性：" + "；".join(f"{lv} {n}" for lv, n, _, _ in issues), 10)
        else:
            d.p("兼容性：8 项检查全过——插槽、内存代数、显卡长度、电源功率、M.2 数量、内存插槽、散热高度和散热能力都对得上。", 10)
        d.p("替换建议：", 10, "黑体", True, before=2, after=1)
        for line in _upgrades(t["picks"]):
            d.p("· " + line, 10, after=1)
        d.p("· 想省钱：显卡或 CPU 降一档，总价能再低几百，损失主要在游戏高画质和长时间渲染。", 10, after=6)

    d.h("五、下单和装机提醒")
    for t in [
        "内存要成对插 2、4 槽（主板说明书标 A2/B2），单根插错槽会掉双通道性能。",
        "M.2 硬盘优先插靠近 CPU 的那条槽，速度最快；第二条槽有的主板会和 SATA 口共用通道。",
        "电源按「峰值 ×1.5」选，是给瞬时功耗和几年后的老化留余量；杂牌标 600W 实际带不动 4070 这一级。",
        "显卡长度、散热高度、机箱限高这三个数，下单前拿卷尺在机箱里量一遍最稳。",
        "价格是会变的参考价，装机前把这份清单发给店家核一次现货和保修。",
    ]:
        d.p("· " + t, 10, after=2)
    d.hint("本清单由本机脚本生成：不联网、不调模型，只按内置参数表算；型号参数以厂商页面为准。")
    d.save(out)


def cmd_build(a):
    try:
        budget = int(round(float(a.budget)))
    except (TypeError, ValueError):
        raise hk.UserError("预算要写数字，比如 --budget 6000")
    if budget <= 0:
        raise hk.UserError("预算要大于 0")
    use = (a.use or "办公").strip()
    if use not in USES:
        raise hk.UserError(f"用途只认：{'、'.join(USES)}；比如 --use 游戏")
    floor_cost = min_cost(use)
    if budget < floor_cost:
        raise hk.UserError(f"「{use}」最便宜也要 {floor_cost:,} 元，现在只有 {budget:,} 元；"
                           f"要么加预算，要么改成「办公」用途再跑。")
    prev = None
    tiers = []
    for name, factor in TIERS:
        cap = max(floor_cost, min(budget, int(round(budget * factor * 1.03 / 10.0) * 10)))
        picks, P = best_build(use, cap)
        total = sum(p["price"] for p in picks.values())
        note = USE_NOTE[use]
        key = {c: p["name"] for c, p in picks.items()}
        if prev is not None and key == prev:
            note = "和上一档一样：这个用途再加钱也换不来明显提升，差价建议留给显示器、键鼠"
        prev = key
        tiers.append(dict(
            name=name, picks=picks, total=total, peak=peak(P), need=psu_need(P),
            perf=perf(P, use), cp=f"{perf(P, use) / total * 1000:.1f}",
            issues=run_checks(P), note=note,
        ))

    base = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(base / "配置单.xlsx")
    doc = hk.new_path(base / "装机清单.docx")
    build_xlsx(xls, tiers, budget, use)
    build_docx(doc, tiers, budget, use)

    print(f"预算 {budget:,} 元 · 用途「{use}」 · 三档配置（本机算，不联网）")
    print(USE_NOTE[use] + "\n")
    for t in tiers:
        print(f"【{t['name']}】总价 {money(t['total'])}（预算的 {t['total'] / budget * 100:.0f}%）"
              f"｜峰值功耗 {t['peak']}W｜建议电源 ≥{t['need']}W｜性能分 {t['perf']:.1f}｜性价比 {t['cp']} 分/千元")
        rows = [[c, t["picks"][c]["name"], spec(c, t["picks"][c]), money(t["picks"][c]["price"])]
                for c in CATS if c in t["picks"]]
        print_table(["类别", "型号", "参数", "价格"], rows)
        if t["issues"]:
            for lv, n, what, _ in t["issues"]:
                print(f"  {lv} {n}：{what}")
        else:
            print("  兼容性：8 项全过")
        print()
    print(f"已存：{xls}")
    print(f"已存：{doc}")
    print("下一步：check 配置单.xlsx 可以复核对三档的兼容性；想改预算就重跑 build。")
    return 0


# ---------------------------------------------------------------- check

def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx")
    from openpyxl import load_workbook
    wb = load_workbook(str(f), data_only=True, read_only=True)
    sheets = []
    for ws in wb.worksheets:
        if a.sheet and a.sheet != ws.title:
            continue
        rows = sheet_rows(ws)
        if rows:
            sheets.append((ws.title, rows))
    wb.close()
    if not sheets:
        raise hk.UserError("没找到配置单：表里要有「类别/配件」和「型号」两列（第一行往下的 20 行内）")

    base = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    doc_out = hk.new_path(base / "兼容性核对.docx")
    d = Doc()
    d.p("兼容性核对", 20, "黑体", True, center=True, after=2)
    d.p(f"配置单：{f.name}　｜　{len(sheets)} 张表", 9.5, color=(110, 110, 110), center=True, after=10)
    all_issues = []

    for title, rows in sheets:
        P, total, unknown = summarize(rows)
        issues = run_checks(P)
        n_bad = sum(1 for i in issues if i[0] == "✘")
        n_warn = sum(1 for i in issues if i[0] == "⚠")
        print(f"【工作表：{title}】读到 {len(rows)} 项配件，合计 {money(total)}；"
              f"整机峰值功耗约 {peak(P)}W，建议电源 ≥{psu_need(P)}W")
        if unknown:
            print("  ⚠ 这些型号不在内置参数表里，跳过了它们的兼容判断：" + "、".join(unknown))
            print("     （峰值功耗只按认出的配件估算，没认出的型号可能让功耗偏低，电源自己往上留余量）")
        if issues:
            for lv, n, what, fix in issues:
                print(f"  {lv} {n}：{what}")
                if fix:
                    print(f"     建议：{fix}")
        else:
            print("  ✔ 8 项检查全过：插槽、内存代数、显卡长度、电源功率、M.2 数量、内存插槽、散热高度、散热能力")
        concl = (f"{n_bad} 处装不上、{n_warn} 条要留意。" if (n_bad or n_warn) else "没有发现不兼容。")
        print(f"  结论：{concl}")

        idx = len(all_issues)
        all_issues.append((title, total, peak(P), psu_need(P), issues, unknown, concl))

        d.h(f"{'一二三四五六七八九十'[idx]}、{title}")
        d.table(["项目", "数值"],
                [["配件件数", f"{len(rows)} 项"], ["总价", money(total)],
                 ["整机峰值功耗", f"{peak(P)}W"], ["建议电源", f"≥{psu_need(P)}W"],
                 ["读到但没认出的型号", "、".join(unknown) if unknown else "无"]],
                [4.0, 12.0])
        if issues:
            d.p("问题清单", 11, "黑体", True, before=4)
            d.table(["级别", "检查项", "情况", "建议"],
                    [[lv, n, what, fix] for lv, n, what, fix in issues], [1.2, 2.4, 7.4, 5.2])
            d.hint("✘ 是装不上或点不亮，必须改；⚠ 是能用但有风险或漏项。")
        else:
            d.p("8 项检查全过：CPU 插槽、内存代数、显卡长度、电源功率、M.2 数量、内存插槽、散热高度、散热能力。", 10)
        d.p("结论：" + concl, 11, "黑体", True, before=4)

    d.h(f"{'一二三四五六七八九十'[len(all_issues)]}、怎么用这份结果")
    want = sum(1 for _, _, _, _, iss, _, _ in all_issues if any(i[0] == "✘" for i in iss))
    for t in [
        "先把 ✘ 全部改掉再下单：插槽和内存代数错了装不上，电源小了会重启，显卡长了塞不进机箱。",
        "⚠ 可以不改，但要心里有数：散热压不住会降频，缺项会导致漏买。",
        "替换建议给的是内置表里对得上的型号和参考价，下单前以厂商页面和店家的现货为准。",
        "改完再跑一次 check，直到 ✘ 清零。",
    ]:
        d.p("· " + t, 10, after=2)
    d.hint("本核对在本机完成：不联网、不调模型，只读你指定的这一个文件；型号参数以厂商页面为准。")
    d.save(doc_out)

    print()
    print(f"已存：{doc_out}")
    print(f"小结：{want} 张表里有硬伤，改完再跑一次 check。")
    return 0


# ---------------------------------------------------------------- sample

SAMPLE = [
    ["类别/配件", "型号", "参数", "价格", "数量"],
    ["CPU", "Intel i5-12400F", "6核12线程 65W", 749, 1],
    ["主板", "技嘉 B650M AORUS ELITE AX", "AM5 DDR5", 1099, 1],
    ["内存", "金百达 16G DDR5 6000", "DDR5 16G", 299, 2],
    ["显卡", "技嘉 RTX 4070 Ti SUPER 16G", "16G 长 336mm", 6299, 1],
    ["硬盘", "致态 TiPlus7100 1T", "1TB M.2 NVMe", 429, 1],
    ["电源", "振华 冰山金蝶 650W", "额定 650W 金牌", 399, 1],
    ["机箱", "先马 趣造", "M-ATX 显卡限长 300mm", 199, 1],
    ["散热", "利民 PA120 SE", "双塔 高 155mm", 169, 1],
]


def cmd_sample(a):
    from openpyxl import Workbook
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "配置示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "配置单"
    _style(ws, SAMPLE[0], SAMPLE[1:], [12, 34, 26, 10, 8], money_cols=(4,))
    ws.freeze_panes = None
    wb.save(str(out))
    print(f"已造好示例配置单：{out}")
    print("这份表里故意留了 2 处不兼容：")
    print("  · CPU i5-12400F 是 LGA1700 插槽，主板 B650M 是 AM5 插槽，装不上")
    print("  · 显卡长 336mm，机箱「先马 趣造」显卡限长 300mm，塞不进去")
    print("其余 6 项（内存代数、电源功率、M.2 数量、内存插槽、散热高度、散热能力）都是过的。")
    print("\n接着跑：check 配置示例.xlsx")
    return 0


# ---------------------------------------------------------------- doctor

def doctor():
    print(f"Python {sys.version.split()[0]}（{sys.platform}）")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读配置单、能写配置单表格")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写装机清单和核对报告")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print(f"内置参数表：CPU {len(CPUS)} 款、主板 {len(MBS)} 块、内存 {len(RAMS)} 套、显卡 {len(GPUS) - 1} 张、"
          f"硬盘 {len(SSDS)} 块、电源 {len(PSUS)} 个、机箱 {len(CASES)} 个、散热 {len(COOLERS)} 个")
    print("这个技能在本机运行：不联网、不用 Key、不上传配置单，也不调模型；型号参数以厂商页面为准。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


# ---------------------------------------------------------------- main

def main(argv=None):
    p = argparse.ArgumentParser(prog="zj.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("build", help="按预算和用途出三档配置单")
    c.add_argument("--budget", type=float, required=True, help="整机预算（元）")
    c.add_argument("--use", default="办公", help="用途：办公、游戏、剪辑、设计")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="核对配置单的兼容性，出问题清单和替换建议")
    c.add_argument("file")
    c.add_argument("--sheet", help="只查这一张工作表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造一份带 2 处不兼容的示例配置单")
    c.add_argument("--out", help="输出文件名（默认 配置示例.xlsx）")
    return hk.run(p, {"build": cmd_build, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
