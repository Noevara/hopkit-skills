"""读题目材料：Word、md、txt、文字版 PDF 在本机读；照片和扫描页交给识别服务读，先报费用。读出来的文字打码后写成一个 md。

调用方式（技能脚本里）：
    import zy_qread as qr
    code = qr.read(paths, out, names=["小明"], confirm=False, no_ocr=False,
                   own={"错题本.json", ...}, md_name="错题素材.md", tool="hw_tool.py",
                   next_step="下一步：……")
返回退出码：0 读完，2 有没读的，3 有识别失败的（原命令再跑一次），4 识别费用要先确认（没扣费）。
读不了时抛 ReadError。测试里把 qr.ocr_image 换成假的。
"""
from __future__ import annotations

import hashlib
import io
import json
import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zhiyan_cost  # noqa: E402
import zy_privacy as zp  # noqa: E402
import zy_spend  # noqa: E402

MAP_NAME, PROGRESS = "对照表_请勿发给AI.json", "识别进度.json"
MODEL = os.environ.get("ZHIYAN_OCR_MODEL", "gpt-5.6-terra")
PRICE_LO, PRICE_HI = 0.01, 0.03
WORKERS = 4
MAX_SIDE = 2048

TEXT_EXT = {".docx", ".md", ".markdown", ".txt", ".pptx", ".xlsx", ".csv"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
NO_EXT = {
    ".doc": "老版 Word（.doc）请用 Word 或 WPS 另存为 .docx", ".wps": "WPS 文字请另存为 .docx",
    ".heic": "苹果手机的 HEIC 照片请先转成 JPG（相册里分享时选「最兼容」，或截个图）",
    ".zip": "压缩包请先自己解压", ".rar": "压缩包请先自己解压", ".7z": "压缩包请先自己解压",
}

OCR_PROMPT = """这是试卷、练习册、作业或错题的照片 / 扫描件。只输出一个 JSON 对象，不要输出别的文字，不要加代码块：
{"题目": [{"题号": "", "题型": "选择|判断|填空|简答|计算|应用|证明|阅读|作文|其他",
  "题干": "照抄原文；公式写成 LaTeX，用 $…$ 包起来，JSON 里反斜杠要写两个（\\\\frac）；图写成【图：简要描述】",
  "选项": ["只写选项内容，不写 A."], "作答": "手写的作答，没有就空着", "批改": "对|错|半对|没批改",
  "印着的答案": "", "解析": "印着的解析"}],
 "不是题目": false}
照抄，看不清的写【看不清】，不要猜，不要自己解题，不要补答案。不要写姓名、学校、班级、学号、考号这类个人信息。
如果图片里没有题目，只输出 {"不是题目": true}。"""


class ReadError(Exception):
    pass

# ---------------------------------------------------------------- 打码：姓名、学校、班级、学号、考号

_ID = re.compile(r"(准考证号|考生号|考生编号|考号|考场号|试场号|座位号|学籍号|学号|报名号|报名序号|身份证号码?)\s*[:：]?\s*([A-Za-z0-9]{4,24})")
_NAME = re.compile(r"(考生姓名|学生姓名|姓名|考生|学生)(\s*[:：]\s*|\s+)([一-鿿·]{2,5})(?=[\s，,。；;、]|$)")
_LABELED = re.compile(r"(学校|校名|就读学校|班级|班别)(\s*[:：]\s*)([^\s，,。；;、:：]{1,20})")
# 「杭州市学军小学」「人大附中」「育才实验学校」：前面这几个字说明不是校名的一部分（「上小学」「人教版小学数学」「这所学校」）
_STOP = "在的是了到去上读和与及就念我你他她们这那该本各全好所个版级年考进从于为给对把被叫"
_SCHOOL = re.compile(rf"(?:(?![{_STOP}])[一-鿿]){{2,14}}?(?:第[一二三四五六七八九十\d]{{1,3}})?"
                     r"(?:实验学校|外国语学校|小学|中学|附小|附中|学校|一中|二中|三中)(?:[一-鿿]{1,4}校区)?")
_CLASS = re.compile(r"(?:[一二三四五六七八九]|[1-9]|初[一二三]|高[一二三])\s*年级\s*[（(]?\s*[\d一二三四五六七八九十]{1,2}\s*[）)]?\s*班|"
                    r"(?:初[一二三]|高[一二三]|[一二三四五六七八九])\s*[（(]\s*\d{1,2}\s*[）)]\s*班?|"
                    r"(?:初[一二三]|高[一二三])\s*\d{1,2}\s*班")


def mask_ids(mk, s: str) -> str:
    """考号、学号，「姓名：张三」后面的名字，学校、班级，换成代号。"""
    s = str(s or "")
    s = _ID.sub(lambda m: f"{m[1]}：{mk.code('学号' if '学' in m[1] else '考号', m[2])}", s)
    s = _NAME.sub(lambda m: f"{m[1]}{m[2]}{mk.code('姓名', m[3])}", s)
    s = _LABELED.sub(lambda m: f"{m[1]}{m[2]}{mk.code('学校' if '校' in m[1] else '班级', m[3])}"
                     if not m[3].startswith("〔") else m[0], s)
    s = _CLASS.sub(lambda m: mk.code("班级", re.sub(r"\s+", "", m[0])), s)
    return _SCHOOL.sub(lambda m: mk.code("学校", m[0]), s)


def mtext(mk, s: str) -> str:
    return mk.text(mask_ids(mk, s))


# 文件名里常带人名：「孙晓梅的试卷.jpg」「错题_王小明.pdf」。文件名没有上下文，按「姓 + 1～2 字 + 的／分隔符」打码，宁可多打
_FN_NAME = re.compile(rf"(?:^|(?<=[_\-－—\s（(〕]))([{zp._SURNAMES}][㐀-鿿]{{1,2}})(?=的|[_\-－—\s（(〔]|$)")


def fname(mk, name: str) -> str:
    p = Path(name)
    stem = _FN_NAME.sub(lambda m: mk.code("姓名", m[1]), mask_ids(mk, p.stem))
    return mk.text(stem) + p.suffix

# ---------------------------------------------------------------- 图片和识别


def meaningful(s: str) -> int:
    return len(re.findall(r"[一-鿿0-9A-Za-z]", s or ""))


def file_md5(path: Path) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _jpeg(im) -> tuple[bytes, str]:
    from PIL import Image
    if im.mode not in ("RGB", "L"):
        bg = Image.new("RGB", im.size, "white")
        im = im.convert("RGBA")
        bg.paste(im, mask=im.split()[-1])
        im = bg
    if max(im.size) > MAX_SIDE:
        im.thumbnail((MAX_SIDE, MAX_SIDE), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    im.convert("RGB").save(buf, "JPEG", quality=90)
    return buf.getvalue(), "image/jpeg"


def prepare(path: Path, page: int) -> tuple[bytes, str]:
    """照片转正方向、长边缩到 2048、转 JPEG；扫描版 PDF 的某一页先渲染成图片。原文件不动。"""
    if path.suffix.lower() == ".pdf":
        import pypdfium2 as pdfium
        doc = pdfium.PdfDocument(str(path))
        try:
            pg = doc[page]
            im = pg.render(scale=2).to_pil()
            pg.close()
        finally:
            doc.close()
        return _jpeg(im)
    from PIL import Image, ImageOps
    with Image.open(path) as im:
        if page:
            im.seek(page)
        return _jpeg(ImageOps.exif_transpose(im))


_TEX_NRTBF = set(
    "ne neq nabla neg not notin nu ni nexists newline rho right rightarrow rangle rfloor rceil rm times to tau "
    "theta tan tanh tfrac text textbf textrm tilde triangle top therefore beta bar binom begin bmatrix boldsymbol "
    "bot because big bigcup bigcap bigl bigr bf frac forall flat".split())
_BS = re.compile(r'\\\\|\\(u[0-9a-fA-F]{4}|["/]|[A-Za-z]+|.)', re.S)


def loads_tex(s: str):
    """识别服务把 LaTeX 写进 JSON 时常常不转义（\\frac、\\sqrt），json.loads 会报错或把 \\frac 读成换页符 + rac。
    逐个反斜杠判断：是公式命令就补成 \\\\，是 \\n \\t 这类转义就留着。"""
    def fix(m):
        tok = m[1]
        if tok is None or tok in ('"', "/") or re.fullmatch(r"u[0-9a-fA-F]{4}", tok):
            return m[0]
        if tok.isalpha():
            if len(tok) == 1 and tok in "nrtbf":
                return m[0]
            if tok[0] in "nrtbf" and tok not in _TEX_NRTBF:
                return m[0]          # \n 后面紧跟英文，例如 \nThe
        return "\\" + m[0]
    return json.loads(_BS.sub(fix, s))


def ocr_image(data: bytes, mime: str, key: str, prompt: str = OCR_PROMPT) -> dict:
    """调识别服务读一张图里的题目，返回 JSON。测试里会替换成假的。"""
    import base64
    payload = {"model": MODEL, "max_tokens": 4096, "temperature": 0, "messages": [{"role": "user", "content": [
        {"type": "image_url", "image_url": {"url": f"data:{mime};base64," + base64.b64encode(data).decode()}},
        {"type": "text", "text": prompt}]}]}
    err: Exception | None = None
    bad = 0
    for wait in (0, 3, 10):
        if wait:
            time.sleep(wait)
        try:
            r = zy_spend._post("/chat/completions", payload, key, 180)
            text = (((r.get("choices") or [{}])[0].get("message") or {}).get("content") or "")
            if isinstance(text, list):
                text = "".join(x.get("text", "") for x in text if isinstance(x, dict))
            m = re.search(r"\{.*\}", text, re.S)
            if not m:
                raise ValueError("识别结果不是 JSON")
            return loads_tex(m[0])
        except zy_spend.SpendError as e:
            err = e
            if re.search(r"401|余额|413|429", str(e)):
                break
        except ValueError as e:
            # 格式不对每次都扣费，只重试一次
            err = ValueError(f"识别结果格式不对（{e}）")
            bad += 1
            if bad >= 2:
                break
    raise RuntimeError(str(err) if err else "识别失败")


HINT = "照片会上传到识别服务；姓名、学校、班级最好拍之前遮住或裁掉，不想上传可以加 --no-ocr 跳过。"


def run_ocr(plan: list[dict], out: Path, confirm: bool, no_ocr: bool, progress: str = PROGRESS, prompt: str = OCR_PROMPT,
            hint: str = HINT, ask_first: bool = False):
    """返回（{key: 结果}，[(条目, 原因)]，状态）。状态 stop 表示要先确认费用（没扣费）。
    ask_first：不管多少钱，没加 --confirm 都先停下（用户同意上传后再跑）。"""
    done: dict = {}
    pf = out / progress
    if pf.exists():
        try:
            done = json.loads(pf.read_text(encoding="utf-8"))
        except ValueError:
            done = {}
    todo = [p for p in plan if p["key"] not in done]
    failed: list = []
    if plan:
        print(f"有 {len(plan)} 张是照片或扫描页，要用识别服务读" + (f"（其中 {len(plan) - len(todo)} 张识别过，不再扣费）"
                                                     if len(todo) < len(plan) else "") + "。")
    if todo and no_ocr:
        n = len(todo)
        print(f"加了 --no-ocr，这 {n} 张先不识别（没上传、没扣费），列在「没读的」里。"
              f"要识别的话预计费用：{n} 张 × 约 ¥{PRICE_LO:.2f}～¥{PRICE_HI:.2f} = 约 ¥{n * PRICE_LO:.2f}～¥{n * PRICE_HI:.2f}，"
              "会上传到识别服务；用户同意后去掉 --no-ocr 再跑。")
        return done, [(p, "照片或扫描页，没识别（加了 --no-ocr）") for p in todo], "ok"
    if todo and ask_first and not confirm:
        n = len(todo)
        print(f"预计费用：{n} 张 × 约 ¥{PRICE_LO:.2f}～¥{PRICE_HI:.2f} = 约 ¥{n * PRICE_LO:.2f}～¥{n * PRICE_HI:.2f}（从余额扣，按图片大小略有不同）")
        print(hint)
        print("先停下：还没有上传，也没有扣费。照下面这段问用户，前后不另加理由、不贴文件链接：")
        print(f"「有 {n} 张照片要上传到识别服务读，约 ¥{n * PRICE_LO:.2f}～¥{n * PRICE_HI:.2f}，从余额扣。"
              "上传前请遮住或裁掉姓名、病历号、条码。同意上传吗？不想上传的话，也可以照着报告把指标打字给我。」")
        print("用户同意后，原命令加 --confirm 重新运行。")
        return done, [], "stop"
    key = zy_spend.resolve_key() if todo else None
    if todo and not key:
        print("找不到模型服务的密钥，照片和扫描页先不识别。设置环境变量 ZHIYAN_API_KEY 后原命令再跑一次。")
        return done, [(p, "照片或扫描页，没找到密钥，没识别") for p in todo], "ok"
    if todo:
        n = len(todo)
        print(f"预计费用：{n} 张 × 约 ¥{PRICE_LO:.2f}～¥{PRICE_HI:.2f} = 约 ¥{n * PRICE_LO:.2f}～¥{n * PRICE_HI:.2f}"
              "（从余额扣，按图片大小略有不同）")
        print(hint)
        before = zhiyan_cost.account(zy_spend.BASE_URL, key)
        if not zhiyan_cost.check(n * PRICE_HI, confirm, before):
            return done, [], "stop"
        out.mkdir(parents=True, exist_ok=True)
        print(f"开始识别，每张约 10～30 秒，同时识别 {WORKERS} 张：")

        def work(p):
            return ocr_image(*prepare(p["src"], p["page"]), key, prompt)
        k = 0
        with ThreadPoolExecutor(WORKERS) as ex:
            futs = {ex.submit(work, p): p for p in todo}
            for fu in as_completed(futs):
                k += 1
                p = futs[fu]
                try:
                    res = fu.result()
                except Exception as e:  # noqa: BLE001
                    failed.append((p, f"识别失败：{e}"))
                    print(f"  [{k}/{n}] ✗ {e}")
                    continue
                done[p["key"]] = res
                pf.write_text(json.dumps(done, ensure_ascii=False, indent=1), encoding="utf-8")
                print(f"  [{k}/{n}] ✓")
        cost = zhiyan_cost.spent(zy_spend.BASE_URL, key, before, expect=len(failed) < n)
        if cost is not None and cost > 3 * n * PRICE_HI:
            print(f"识别这段时间账户余额少了约 {zhiyan_cost.money(cost)}，比预估多，多半是同一时间还有别的对话在扣费；"
                  "这次识别准确的花费在控制台的使用日志里看。")
        elif cost is not None and cost >= 0.005:
            print(f"这次识别实际花费约 {zhiyan_cost.money(cost)}。")
        elif cost is not None and len(failed) < n:
            print("这次识别实际花费不到 ¥0.01（记账有几秒延迟，准确数字在控制台的使用日志里看）。")
        if failed:
            print(f"有 {len(failed)} 张识别失败，没扣费的不用管；原命令再跑一次只补这几张，识别好的不重复扣费。")
    return done, failed, "ok"


def ocr_md(d: dict, mk) -> tuple[list[str], int]:
    if not isinstance(d, dict) or d.get("不是题目") or not isinstance(d.get("题目"), list):
        return [], 0
    out, n = [], 0
    for k, q in enumerate(d["题目"], 1):
        if not isinstance(q, dict) or not str(q.get("题干") or "").strip():
            continue
        n += 1
        out.append(f"#### 第 {mtext(mk, str(q.get('题号') or k))} 题（{q.get('题型') or '题型没认出'}）")
        out.append("")
        out.append(mtext(mk, str(q["题干"])))
        for j, o in enumerate(q.get("选项") or []):
            out.append(f"- {'ABCDEFGH'[j] if j < 8 else j + 1}. {mtext(mk, str(o))}")
        for f in ("作答", "批改", "印着的答案", "解析"):
            v = str(q.get(f) or "").strip()
            if v:
                out.append(f"- {f}：{mtext(mk, v)}")
        out.append("")
    return out, n

# ---------------------------------------------------------------- 读文件


def collect_files(paths, out: Path, own=()) -> list[Path]:
    """输出文件夹在要读的文件夹里面的，跳过整个输出文件夹；两个是同一个文件夹的，只跳过脚本自己写的文件。"""
    own = set(own) | {MAP_NAME, PROGRESS}
    o = out.resolve()
    files = []
    for p in paths:
        P = Path(p).expanduser()
        if P.is_dir():
            same = P.resolve() == o
            files += sorted(x for x in P.rglob("*") if x.is_file() and not x.name.startswith((".", "~$"))
                            and not (x.name in own and x.resolve().parent == o)
                            and (same or o not in x.resolve().parents))
        elif P.is_file():
            files.append(P)
        else:
            raise ReadError(f"找不到：{P.name}")
    if not files:
        raise ReadError("没有要读的文件")
    return files


def _table(head, rows) -> list[str]:
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    out += ["| " + " | ".join(str(x).replace("|", "／").replace("\n", " ") for x in r) + " |" for r in rows]
    return out


def read(paths, out: Path, *, names=(), confirm=False, no_ocr=False, own=(), md_name="错题素材.md",
         title="错题素材（已打码）", tool="脚本", next_step="", prompt=OCR_PROMPT) -> int:
    import zy_life as zl
    out = Path(out)
    mk = zl.Masker(list(names))
    own = set(own) | {md_name}
    files = collect_files(paths, out, own)
    parts: list = []          # (文件序号, 页, 种类, 内容)
    info, skipped, plan = [], [], []
    for fi, f in enumerate(files, 1):
        ext = f.suffix.lower()
        shown = fname(mk, f.name)
        if ext in NO_EXT:
            skipped.append((shown, NO_EXT[ext]))
            continue
        if ext in IMG_EXT:
            plan.append({"src": f, "page": 0, "key": f"{file_md5(f)}:0", "fi": fi, "shown": shown})
            info.append([shown, "照片（识别）", "见下"])
            continue
        if ext == ".pdf":
            import pypdfium2 as pdfium
            try:
                doc = pdfium.PdfDocument(str(f))
            except Exception:  # noqa: BLE001
                skipped.append((shown, "PDF 打不开（可能有密码或文件损坏）"))
                continue
            text_pages = ocr_pages = 0
            md5 = file_md5(f)
            try:
                for i in range(len(doc)):
                    pg = doc[i]
                    tp = pg.get_textpage()
                    t = tp.get_text_range() or ""
                    tp.close()
                    pg.close()
                    if meaningful(t) >= 20:
                        parts.append((fi, i + 1, "text", mtext(mk, t.replace("\r\n", "\n").replace("\r", "\n"))))
                        text_pages += 1
                    else:
                        plan.append({"src": f, "page": i, "key": f"{md5}:{i}", "fi": fi, "shown": shown})
                        ocr_pages += 1
            finally:
                doc.close()
            info.append([shown, "PDF", f"文字 {text_pages} 页" + (f"，扫描 {ocr_pages} 页（识别）" if ocr_pages else "")])
            continue
        if ext in TEXT_EXT:
            try:
                doc = zp.read_doc(f)
            except zp.Unsupported as e:
                skipped.append((shown, str(e)))
                continue
            except Exception as e:  # noqa: BLE001
                skipped.append((shown, f"打不开（{type(e).__name__}）"))
                continue
            for u in doc.units:
                if not u.marks_only:
                    u.text = mask_ids(mk, u.text)
            parts.append((fi, 0, "text", zl.doc_markdown(doc, mk)))
            info.append([shown, {"docx": "Word", "pptx": "PPT", "xlsx": "Excel", "csv": "表格"}.get(doc.ftype, "文字"), "全文"])
            continue
        skipped.append((shown, "不认识的文件类型（支持 Word、PDF、md、txt、照片）"))
    done, failed, state = run_ocr(plan, out, confirm, no_ocr, PROGRESS, prompt)
    if state == "stop":
        return 4
    nq = 0
    for p in plan:
        if p["key"] not in done:
            continue
        lines, n = ocr_md(done[p["key"]], mk)
        pdf = p["src"].suffix.lower() == ".pdf"
        if not n:
            skipped.append((p["shown"] + (f" 第 {p['page'] + 1} 页" if pdf else ""), "识别后看不像题目"))
            continue
        nq += n
        parts.append((p["fi"], p["page"] + 1 if pdf else 0, "ocr", "\n".join(lines)))
    for p, why in failed:
        skipped.append((p["shown"] + (f" 第 {p['page'] + 1} 页" if p["src"].suffix.lower() == ".pdf" else ""), why))
    ocr_failed = any("识别失败" in w for _, w in failed)
    if not parts:
        for s, why in skipped:
            print(f"  ✗ {s}：{why}")
        if ocr_failed:
            return 3
        raise ReadError("一份也没读出来（原因见上）")
    md = [f"# {title}", "",
          f"本文件由 {tool} 生成：Word、PDF 的文字在本机读，照片和扫描页交给识别服务读；"
          "姓名、学校、班级、学号、考号、电话这类换成了〔…〕代号。识别可能有错字，公式和图以原题为准。", ""]
    if next_step:
        md += [next_step, ""]
    md += ["## 读了哪些文件", ""] + _table(["文件", "认成", "读出"], info)
    if skipped:
        md += ["", "## 没读的", ""] + [f"- {s}：{why}" for s, why in skipped]
    for fi in sorted({p[0] for p in parts}):
        md += ["", f"## {fname(mk, files[fi - 1].name)}", ""]
        for _, page, kind, content in sorted((p for p in parts if p[0] == fi), key=lambda p: p[1]):
            if page:
                md += [f"### 第 {page} 页" + ("（识别）" if kind == "ocr" else ""), ""]
            elif kind == "ocr":
                md += ["### 识别结果", ""]
            md.append(content.strip())
            md.append("")
    out.mkdir(parents=True, exist_ok=True)
    (out / md_name).write_text("\n".join(md) + "\n", encoding="utf-8")
    mp = mk.mapping()
    mpath = out / MAP_NAME
    if mp:
        old = {}
        if mpath.exists():
            try:
                old = json.loads(mpath.read_text(encoding="utf-8"))
            except ValueError:
                old = {}
        mpath.write_text(json.dumps({**old, **mp}, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"读了 {len(info)} 个文件" + (f"，识别出 {nq} 道题" if nq else "")
          + (f"；{len(skipped)} 个没读，原因在 {md_name} 里" if skipped else "") + "。")
    print(f"打码 {sum(mk.count.values())} 处" + (f"（{'、'.join(f'{k} {v}' for k, v in mk.count.items())}）" if mk.count else "")
          + f"。写到 {out / md_name}（AI 只读这个，不读 {MAP_NAME}、{PROGRESS}）")
    if ocr_failed:
        return 3
    return 2 if skipped else 0
