"""读材料：访谈稿（docx / txt / md）按段编号并认出说话人；问卷（xlsx / csv）取开放题那一列；扫描可能的个人信息。"""

from __future__ import annotations

import csv
import hashlib
import re
from collections import Counter
from pathlib import Path


class UserError(Exception):
    pass


DOC_SUFFIX = {".docx", ".txt", ".md"}
TABLE_SUFFIX = {".xlsx", ".xlsm", ".csv"}
SKIP_HINT = {
    ".doc": "旧版 Word（.doc），请在 Word / WPS 里另存为 .docx",
    ".pdf": "PDF 不处理，请把访谈稿另存为 Word（.docx）或纯文本（.txt）",
    ".wps": "WPS 文字格式，请另存为 .docx",
    ".rtf": "请另存为 .docx 或 .txt",
    ".xls": "旧版 Excel（.xls），请另存为 .xlsx",
    ".mp3": "音频文件，请先转成文字稿",
    ".m4a": "音频文件，请先转成文字稿",
    ".wav": "音频文件，请先转成文字稿",
    ".mp4": "视频文件，请先转成文字稿",
}

INTERVIEWER = {"访谈者", "访谈人", "采访者", "采访人", "访问者", "访员", "研究者", "研究人员", "主持人", "提问者", "调查员",
               "记者", "问", "q", "i", "interviewer", "moderator", "researcher"}

_LABEL = re.compile(r"^\s*([^\s：:，。,.!?！？「」“”\"'（）()]{1,12}?)\s*[：:]\s*(.*)$", re.S)
_CJK = re.compile(r"[㐀-鿿]")


def md5_of(path: Path) -> str:
    return hashlib.md5(path.read_bytes()).hexdigest()


def read_text_file(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise UserError(f"{path.name} 的文字编码无法识别，请用记事本或 Word 另存为 UTF-8 编码的 .txt")


def _join(a: str, b: str) -> str:
    if not a:
        return b
    if _CJK.search(a[-1:]) or _CJK.search(b[:1]):
        return a + b
    return a + " " + b


def _docx_paragraphs(path: Path) -> list[str]:
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    try:
        doc = Document(str(path))
    except Exception as e:
        raise UserError(f"{path.name} 打不开（{type(e).__name__}），文件可能损坏，或正在 Word 里编辑未保存") from e
    out = []
    for el in doc.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            t = Paragraph(el, doc).text.strip()
            if t:
                out.append(t)
        elif tag == "tbl":
            for row in Table(el, doc).rows:
                cells = [c.text.strip() for c in row.cells]
                cells = [c for i, c in enumerate(cells) if c and c not in cells[:i]]
                if not cells:
                    continue
                # 两列表格「说话人 | 内容」按「说话人：内容」处理
                if len(cells) == 2 and len(cells[0]) <= 10 and not _LABEL.match(cells[1]):
                    out.append(f"{cells[0]}：{cells[1]}")
                else:
                    out.append(" ".join(cells))
    return out


def _text_paragraphs(text: str) -> list[str]:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    has_blank = any(not ln.strip() for ln in lines[1:-1])
    out, cur = [], ""
    for ln in lines:
        s = ln.strip()
        if not s:
            if cur:
                out.append(cur)
            cur = ""
            continue
        if not has_blank or _LABEL.match(s) or not cur:
            if cur:
                out.append(cur)
            cur = s
        else:
            cur = _join(cur, s)
    if cur:
        out.append(cur)
    return out


def read_paragraphs(path: Path) -> list[str]:
    suf = path.suffix.lower()
    if suf == ".docx":
        return _docx_paragraphs(path)
    return _text_paragraphs(read_text_file(path))


def label_speakers(paras: list[str], interviewer: set[str]) -> tuple[list[dict], list[str]]:
    """每段：段号、说话人、角色（访谈者 / 受访者 / 无）、正文。返回 (段落, 出现过的说话人)。"""
    cands = Counter()
    for p in paras:
        m = _LABEL.match(p)
        if m:
            cands[m.group(1)] += 1
    known = {k.lower() for k in INTERVIEWER | interviewer}
    labels = {k for k, n in cands.items() if n >= 2 or k.lower() in known or k in ("受访者", "被访者", "答", "A")}
    units, speaker = [], ""
    for i, p in enumerate(paras, 1):
        m = _LABEL.match(p)
        if m and m.group(1) in labels:
            speaker = m.group(1)
        if not labels:
            role = "受访者"
        elif not speaker:
            role = "无"
        elif speaker.lower() in known:
            role = "访谈者"
        else:
            role = "受访者"
        units.append({"段": i, "说话人": speaker, "角色": role, "文本": p})
    return units, sorted(labels, key=lambda k: -cands[k])


def scan_folder(folder: Path, skip: list[Path]) -> tuple[list[Path], list[tuple[str, str]]]:
    docs, others = [], []
    for p in sorted(folder.rglob("*")):
        if not p.is_file() or any(s == p or s in p.parents for s in skip):
            continue
        if p.name.startswith((".", "~$")):
            continue
        rel = str(p.relative_to(folder))
        suf = p.suffix.lower()
        if suf in DOC_SUFFIX:
            docs.append(p)
        elif suf in TABLE_SUFFIX:
            others.append((rel, "这是表格文件。问卷开放题请单独处理：extract 后面直接写这个文件，再加 --column 列名"))
        else:
            others.append((rel, SKIP_HINT.get(suf, "不是访谈稿格式（只处理 .docx、.txt、.md）")))
    return docs, others


# ---------- 问卷 ----------

def _col_index(letter: str) -> int:
    n = 0
    for c in letter.upper():
        n = n * 26 + ord(c) - 64
    return n - 1


def read_table(path: Path, sheet: str | None = None) -> tuple[list[str], list[tuple[int, list]]]:
    """返回 (表头, [(Excel 行号, 各列值)])。"""
    suf = path.suffix.lower()
    if suf == ".xls":
        raise UserError("不支持旧版 .xls，请在 Excel 里另存为 .xlsx")
    if suf in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
        except Exception as e:
            raise UserError(f"{path.name} 打不开（{type(e).__name__}），文件可能损坏") from e
        if sheet and sheet not in wb.sheetnames:
            raise UserError(f"Excel 里没有工作表「{sheet}」，现有：{'、'.join(wb.sheetnames)}")
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = [(i, list(r)) for i, r in enumerate(ws.iter_rows(values_only=True), 1)]
        wb.close()
    elif suf == ".csv":
        text = read_text_file(path)
        rows = [(i, r) for i, r in enumerate(csv.reader(text.splitlines()), 1)]
    else:
        raise UserError(f"不支持 {suf} 文件，问卷请用 .xlsx 或 .csv")
    rows = [(i, r) for i, r in rows if any(str(v).strip() for v in r if v is not None)]
    if len(rows) < 2:
        raise UserError(f"{path.name} 里没有数据（至少要有一行表头和一行回答）")
    head = [str(v).strip() if v is not None else "" for v in rows[0][1]]
    return head, rows[1:]


def pick_column(head: list[str], rows: list, want: str | None, what: str) -> int:
    if want:
        w = want.strip()
        if w in head:
            return head.index(w)
        hits = [i for i, h in enumerate(head) if w in h]
        if len(hits) == 1:
            return hits[0]
        if re.fullmatch(r"[A-Za-z]{1,2}", w) and _col_index(w) < len(head):
            return _col_index(w)
        raise UserError(f"找不到{what}「{w}」。表头有：" + "；".join(f"{_letter(i)} 列「{h}」" for i, h in enumerate(head)))
    return -1


def guess_text_column(head: list[str], rows: list) -> list[int]:
    out = []
    for j in range(len(head)):
        vals = [str(r[j]).strip() for _, r in rows if j < len(r) and r[j] is not None and str(r[j]).strip()]
        if not vals:
            continue
        avg = sum(len(v) for v in vals) / len(vals)
        if avg >= 8 and len(set(vals)) / len(vals) > 0.2:
            out.append(j)
    return out


def _letter(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


letter = _letter


# ---------- 个人信息扫描 ----------

_SURNAMES = ("王李张刘陈杨黄赵吴周徐孙马朱胡郭林罗梁宋郑谢韩唐冯董萧程曹袁邓许傅沈曾彭吕苏卢蒋蔡贾丁魏薛叶阎余潘杜戴夏钟汪田"
             "任姜范石姚谭廖邹熊陆郝孔崔邱秦江史顾侯邵孟龙万段雷钱汤尹黎易武乔贺赖龚文庞樊兰殷施陶洪翟安颜倪严牛温芦季俞章鲁葛伍韦申尤毕聂焦"
             "柴车侯岳齐沿梅莫庄辛管祝左涂谷祁时舒耿牟卜詹关苗凌费纪靳盛童欧甄项曲成游阳裴席卫查屈鲍覃霍翁隋植甘景薄单包司柏宁柯阮桂闵解强"
             "柳岑揭祖")
_GENERIC = ("一所", "一个", "这所", "那所", "本科", "研究生", "重点", "普通", "国外", "海外", "外地", "本地", "老家", "别的", "其他",
            "附属", "教学", "省级", "市级", "县级", "综合", "一流", "名牌", "双一流", "好的", "所有", "不同", "各个", "很多", "原来",
            "以前", "现在", "目标", "理想", "其它", "某")
_PII = [
    ("手机号", re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")),
    ("电话", re.compile(r"(?<!\d)0\d{2,3}-?\d{7,8}(?!\d)")),
    ("邮箱", re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")),
    ("身份证号", re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)")),
    ("微信号 / QQ", re.compile(r"(?:微信号?|QQ号?|qq号?)\s*[:：是为]?\s*[A-Za-z0-9_-]{5,}")),
    ("姓氏 + 称呼", re.compile(rf"(?<![我你他她们的和与向对给跟找叫让被把这那])[{_SURNAMES}]"
                           r"(?:老师|教授|博导|导师|院长|主任|书记|师兄|师姐|师弟|师妹|医生|主任|总|同学|博士|老板)(?![们])")),
    ("学校 / 单位名称", re.compile(r"大学|医院|研究所|研究院|中学|小学|科学院")),
]


_NOT_NAME = set("大校好的个所进去在到上读考了是这那本该每各全整哪什们和与跟从回来要想些也都就还说能跑我你他她")


def pii_scan(text: str) -> list[tuple[str, str]]:
    hits = []
    for kind, rx in _PII:
        for m in rx.finditer(text or ""):
            s = m.group(0)
            if kind == "学校 / 单位名称":
                pre = re.search(r"[㐀-鿿]*$", text[max(0, m.start() - 4):m.start()]).group(0)
                if len(pre) < 2 or pre[-1] in _NOT_NAME or any(pre.endswith(g) for g in _GENERIC):
                    continue
                s = pre + s
            hits.append((kind, s))
    return hits
