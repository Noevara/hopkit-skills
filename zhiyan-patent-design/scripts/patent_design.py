"""外观防侵权检索：把同一个产品的 1～10 张图发给 Hopkit 的专利服务，以图搜外观设计专利、逐件打分，
前几件写相似点、不同点和规避建议，出外观防侵权检索简报（Word）和风险表。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  check               检索一次。每次约 ¥20，约 3～4 分钟；费用超过 ¥10，先停下等用户同意后加 --confirm
"""

from __future__ import annotations

import argparse
import base64
import io
import json
import re
import sys
from datetime import date
from pathlib import Path

import zhiyan_cost
import zy_patent as zp
from zy_patent import UserError, cell

zp.UA = "zhiyan-patent-design/1.0"
MODEL = "patent-design"
PRICE = 20.0
IMAGE_EXTS = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif", ".tif", ".tiff")
MAX_IMAGES = 10
EDGE = 1600          # 统一转成长边不超过 1600 的 JPG 再发（服务每张限 4 MB）
COUNTRIES = {"CN": "中国", "US": "美国", "EP": "欧洲", "JP": "日本", "KR": "韩国", "WO": "PCT"}
NOTE = ("外观防侵权检索是以图搜图加 AI 对比得出的风险参考，范围以专利数据库收录的外观设计专利为准，不保证穷尽；"
        "相似度和风险高低是程序判断，不是专利代理师或律师出具的侵权分析。产品上市、出口前请找专业人士复核。")


def collect(paths: list[str]) -> list[Path]:
    out: list[Path] = []
    for raw in paths:
        p = Path(raw).expanduser().resolve()
        if p.is_dir():
            out += sorted(x for x in p.iterdir() if x.is_file() and x.suffix.lower() in IMAGE_EXTS)
        elif p.is_file():
            if p.suffix.lower() not in IMAGE_EXTS:
                raise UserError(f"「{p.name}」不是图片，请给 JPG、PNG 或 WEBP")
            out.append(p)
        else:
            raise UserError(f"找不到「{raw}」。请告诉 Codex 图片的准确位置")
    out = list(dict.fromkeys(out))
    if not out:
        raise UserError("没有找到产品图片：--image 后面写图片文件或放图片的文件夹")
    if len(out) > MAX_IMAGES:
        raise UserError(f"给了 {len(out)} 张图，最多 {MAX_IMAGES} 张。请挑同一个产品最能看清外观的几个角度")
    return out


def to_jpeg(path: Path) -> bytes:
    """任意格式的图片 → 长边不超过 EDGE 的 JPG（透明背景铺白）。"""
    from PIL import Image, ImageOps
    try:
        im = Image.open(path)
        im = ImageOps.exif_transpose(im)
    except Exception:
        raise UserError(f"「{path.name}」打不开，请换成 JPG 或 PNG") from None
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    im = im.convert("RGB")
    im.thumbnail((EDGE, EDGE))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=88)
    return buf.getvalue()


def risk_line(res: dict) -> str:
    r = (res.get("stats") or {}).get("risk") or {}
    return f"高风险 {r.get('高', 0)} 件、中风险 {r.get('中', 0)} 件、低风险 {r.get('低', 0)} 件"


def table_md(res: dict, src: str) -> str:
    cands = res.get("candidates") or []
    where = "、".join(COUNTRIES.get(c, c) for c in res.get("countries") or []) or "不限"
    lines = [f"# 外观防侵权检索风险表：{res.get('title', '')}", "",
             f"检索日期 {date.today().isoformat()}；范围：{where}。",
             f"以图搜到外观设计专利 {(res.get('stats') or {}).get('found', 0)} 件：{risk_line(res)}。"
             f"下面是最相似的 {len(cands)} 件。", ""]
    if res.get("loc"):
        lines += [f"产品所属的外观设计分类（洛迦诺分类）：{'；'.join(res['loc'])}", ""]
    lines += ["| 序号 | 公开号 | 名称 | 权利人 | 公开日 | 风险 | 相似度 |", "|---|---|---|---|---|---|---|"]
    lines += [f"| {c.get('n')} | {cell(c.get('pn')) or '—'} | {cell(c.get('title')) or '—'} | {cell(c.get('applicant')) or '—'} | "
              f"{c.get('pbd') or '—'} | {c.get('risk') or '—'} | {float(c.get('score') or 0):.2f} |" for c in cands]
    lines.append("")
    for c in cands:
        if not (c.get("similar") or c.get("difference") or c.get("suggestion")):
            continue
        lines += [f"### {c.get('n')}. {cell(c.get('pn'))} {cell(c.get('title'))}（{c.get('risk')}风险）", ""]
        for k, name in (("similar", "相似点"), ("difference", "不同点"), ("suggestion", "规避建议")):
            if c.get(k):
                lines += [f"**{name}**：{c[k]}", ""]
    lines += ["---", "", f"产品图片：{src}", "", NOTE, ""]
    return "\n".join(lines)


def cmd_doctor(a) -> int:
    return zp.doctor({MODEL: ("外观防侵权检索", PRICE)},
                     (("requests", "requests", "调用专利服务"), ("PIL", "Pillow", "整理产品图片")))


def cmd_check(a) -> int:
    imgs = collect(a.image)
    country = [c for c in re.split(r"[,，\s]+", (a.country or "CN").upper()) if c]
    if not country or any(c not in COUNTRIES for c in country):
        names = "、".join(f"{k}（{v}）" for k, v in COUNTRIES.items())
        raise UserError(f"--country 只能从这些里选：{names}，多个用逗号隔开")
    country = list(dict.fromkeys(country))
    desc = " ".join((a.description or "").split())
    if len(desc) > 300:
        raise UserError(f"产品说明有 {len(desc)} 字，最多 300 字：写产品是什么、用在哪里就够了")
    data = [base64.b64encode(to_jpeg(p)).decode() for p in imgs]
    spec: dict = {"images": data, "lang": a.lang, "country": country}
    if desc:
        spec["description"] = desc
    if a.title:
        spec["title"] = a.title.strip()[:60]
    out_dir = Path(a.out).expanduser().resolve() if a.out else imgs[0].parent

    print(f"产品图 {len(imgs)} 张：{'、'.join(p.name for p in imgs)}；范围：{'、'.join(COUNTRIES[c] for c in country)}")
    print(f"费用：每次约 {zhiyan_cost.money(PRICE)}（按次计费，从 Hopkit 余额扣；服务报错、没检索到不扣费）")
    print("产品图会发给 Hopkit 的专利服务处理。还没公开的新品外观，请自己权衡要不要发。")
    key, _ = zp.resolve_key()
    before = zhiyan_cost.account(zp.BASE_URL, key)
    if not zhiyan_cost.check(PRICE, a.confirm, before):
        return 0
    if before and before["balance"] < PRICE:
        raise UserError("余额不够检索一次，请先到 Hopkit 控制台充值")

    print("开始检索：以图搜外观设计专利、逐件打分对比、出简报，约 3～4 分钟，请耐心等待，不要中断……", flush=True)
    res = zp.call(MODEL, spec, key, timeout=600)
    report = res.pop("report", None) or {}
    base = zp.safe_name(a.title or res.get("title") or imgs[0].stem)
    out_dir.mkdir(parents=True, exist_ok=True)
    files = []
    if report.get("base64"):
        p = zp.unique(out_dir / f"{base}-外观防侵权检索简报.docx")
        p.write_bytes(base64.b64decode(report["base64"]))
        files.append(p)
    p = zp.unique(out_dir / f"{base}-外观风险表.md")
    p.write_text(table_md(res, "、".join(x.name for x in imgs)), encoding="utf-8")
    files.append(p)
    p = zp.unique(out_dir / f"{base}-检索结果.json")
    p.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    files.append(p)

    cands = res.get("candidates") or []
    print(f"\n检索完成：以图搜到外观设计专利 {(res.get('stats') or {}).get('found', 0)} 件：{risk_line(res)}。")
    top = [c for c in cands if c.get("risk") in ("高", "中")] or cands
    for c in top[:5]:
        who = f"（{c['applicant']}）" if c.get("applicant") else ""
        print(f"  {c.get('risk')}风险 {c.get('pn')} {c.get('title') or ''}{who}，相似度 {float(c.get('score') or 0):.2f}")
    if cands and not any(c.get("risk") == "高" for c in cands):
        print("  没有判为高风险的外观设计专利。")
    print("生成的文件：")
    for f in files:
        print(f"  {f}")
    zp.report_cost(key, PRICE)
    print(NOTE)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="外观防侵权检索（按次从 Hopkit 余额扣费）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境、密钥和专利服务")
    c = sub.add_parser("check", help="以图搜外观设计专利，约 ¥20 / 次")
    c.add_argument("--image", nargs="+", required=True, help="产品图片或放图片的文件夹，同一个产品 1～10 张")
    c.add_argument("--description", help="产品说明（可选，300 字以内）：是什么产品、用在哪里")
    c.add_argument("--country", default="CN", help="要上市或出口的国家和地区：CN US EP JP KR WO，多个用逗号隔开，默认 CN")
    c.add_argument("--lang", choices=["cn", "en"], default="cn", help="简报语言，默认中文")
    c.add_argument("--title", help="产品名称，用在报告和文件名里")
    c.add_argument("--out", help="结果放哪个文件夹，默认放在第一张图旁边")
    c.add_argument("--confirm", action="store_true", help="程序停下请用户确认费用时，用户同意后加上")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "check": cmd_check}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 2
    except KeyboardInterrupt:
        print("已中断。已经提交的话可能已扣费，请到 Hopkit 控制台「使用日志」查看。")
        return 3


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
