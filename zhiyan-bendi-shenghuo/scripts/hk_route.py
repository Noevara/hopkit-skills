"""入口技能共用：按用户的话找到该用哪个技能，告诉用户哪步免费、哪步要 Key、装没装。

数据在 references/routes.json：[{"stage","need","say":[…],"skill","key":"none|some|all","free","paid"}]
只用标准库，不联网、不调用模型。
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
SIGNUP = "{signup}"
KEY = {"none": "免费，本机运行，不用 Key", "some": "大部分免费，个别步骤要 Key", "all": "要 Hopkit 的 Key，按量扣费，先报价"}


class UserError(Exception):
    pass


def setup_stdout():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def routes():
    return json.loads((ROOT / "references" / "routes.json").read_text(encoding="utf-8"))


def installed(slug):
    return (ROOT.parent / slug / "SKILL.md").exists()


def score(r, text):
    low = text.lower()
    low = re.sub(r"(?<=[配画做写改查出剪])(?:一?[个下篇份张段首条]|一)(?=[一-鿿])", "", low)  # 配个音 → 配音
    s = sum(2 + len(k) for k in r["say"] if k.lower() in low)
    return s + (3 if r["need"].lower() in low else 0)


def show(r):
    print(f"【{r['stage']}】{r['need']} → {r['skill']}（{'已装' if installed(r['skill']) else '没装'}）")
    print(f"    {KEY[r['key']]}")
    if r.get("free"):
        print(f"    免费能做：{r['free']}")
    if r.get("paid"):
        print(f"    要 Key 的：{r['paid']}")


def cmd_find(text):
    rs = [(score(r, text), i, r) for i, r in enumerate(routes())]
    hit = [r for s, _, r in sorted(rs, key=lambda x: (-x[0], x[1])) if s > 0][:4]
    if not hit:
        print("没有直接对上的，先问清楚要做什么、手上有什么材料。能做的事：")
        for s in dict.fromkeys(r["stage"] for r in routes()):
            print(f"  {s}：" + "、".join(r["need"] for r in routes() if r["stage"] == s))
        return 0
    for r in hit:
        show(r)
    miss = [r["skill"] for r in hit if not installed(r["skill"])]
    if miss:
        print("\n没装的请本人在 SkillHub 里搜索装上，装好后新开一个对话：" + "、".join(miss))
    if any(r["key"] != "none" for r in hit):
        print(f"要 Key 的步骤：先到 {SIGNUP} 免费注册 Hopkit（新用户送 ¥1 试用），见 SKILL.md「首次使用」。免费的步骤不用注册。")
    return 0


def cmd_list(stage=None):
    last = None
    for r in routes():
        if stage and stage not in r["stage"]:
            continue
        if r["stage"] != last:
            last = r["stage"]
            print(f"\n## {last}")
        print(f"- {r['need']} → {r['skill']}（{KEY[r['key']]}）")
    return 0


def cmd_doctor():
    import platform
    rs = routes()
    have = [s for s in dict.fromkeys(r["skill"] for r in rs) if installed(s)]
    print(f"Python {platform.python_version()}（{platform.system()}）")
    print(f"关联技能 {len({r['skill'] for r in rs})} 个，同目录已装 {len(have)} 个" + ("：" + "、".join(have) if have else ""))
    print("本技能自带的功能不用注册、不用 Key，不联网。")
    print("结论：可以用。")
    return 0


def add_parsers(sub):
    p = sub.add_parser("find", help="按用户的话找该用哪个技能")
    p.add_argument("text", nargs="+")
    p = sub.add_parser("list", help="列出能做的事和对应的技能")
    p.add_argument("stage", nargs="?")
    sub.add_parser("doctor", help="检查运行环境")


def run(parser, handlers, argv=None):
    setup_stdout()
    a = parser.parse_args(argv)
    try:
        if a.cmd == "find":
            return cmd_find(" ".join(a.text))
        if a.cmd == "list":
            return cmd_list(a.stage)
        if a.cmd == "doctor":
            return cmd_doctor()
        return handlers[a.cmd](a) or 0
    except UserError as e:
        print(f"✘ {e}")
        return 2
    except (OSError, ValueError) as e:
        print(f"✘ 出错了：{type(e).__name__}：{e}")
        return 2


def need_file(p, *suffix):
    f = Path(p).expanduser()
    if not f.is_file():
        raise UserError(f"找不到文件：{p}")
    if suffix and f.suffix.lower() not in suffix:
        raise UserError(f"{f.name} 不是 {'、'.join(suffix)} 文件")
    return f


def new_path(p):
    """不覆盖已有的文件：重名就加 _2、_3"""
    f, i = Path(p).expanduser(), 2
    f.parent.mkdir(parents=True, exist_ok=True)
    base = f
    while f.exists():
        f = base.with_name(f"{base.stem}_{i}{base.suffix}")
        i += 1
    return f


def read_text(p):
    f = Path(p)
    if f.suffix.lower() == ".docx":
        from docx import Document
        d = Document(str(f))
        names = {s.style_id: s.name for s in d.styles}
        out = []
        for el in d.element.body.iterchildren():
            tag = el.tag.rsplit("}", 1)[-1]
            if tag == "p":
                t = "".join(x.text or "" for x in el.iter() if x.tag.endswith("}t"))
                style = next((x.get(x.tag.split("}")[0] + "}val") for x in el.iter() if x.tag.endswith("}pStyle")), "") or ""
                name = names.get(style) or ""
                lv = name[8:].strip() if name.lower().startswith("heading") else ""
                out.append("#" * int(lv) + " " + t if lv.isdigit() and t.strip() else t)
            elif tag == "tbl":
                for tr in (x for x in el.iter() if x.tag.endswith("}tr")):
                    out.append("| " + " | ".join("".join(y.text or "" for y in tc.iter() if y.tag.endswith("}t"))
                                                for tc in tr if tc.tag.endswith("}tc")) + " |")
        return "\n".join(out)
    raw = f.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("utf-8", "replace")
