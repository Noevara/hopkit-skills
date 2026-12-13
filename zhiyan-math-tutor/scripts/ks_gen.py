"""小学数学题型：每个函数按年级出一道题，返回 (题目, 答案)。
题目、答案可以是字符串、数，或片段列表（字符串和 ("f", 分子, 分母) 分数）。"""
from __future__ import annotations

import ast
import re
from decimal import Decimal
from fractions import Fraction as Fr
from math import gcd

TR = str.maketrans("０１２３４５６７８９＋－−—×＊÷／＝（）．［］Ｘｘ[]", "0123456789+---**//=().()xx()")
FRAC = re.compile(r"(?<![\d.])(\d+)\s*[/／]\s*(\d+)(?![\d.])")
MIXED = re.compile(r"(\d+)\s*又\s*(\d+)\s*[/／]\s*(\d+)")


def prep(s, var=False):
    """写法统一成能算的式子：分数加括号，×÷ 换成 */，方程里补上省略的乘号"""
    s = MIXED.sub(r"(\1+\2/\3)", s.strip())
    s = FRAC.sub(r"(\1/\2)", s).translate(TR).replace(" ", "").replace("　", "")
    if var:
        s = re.sub(r"(\d|\))(?=[x(])", r"\1*", s)
        s = re.sub(r"x(?=[\d(])", "x*", s)
    else:
        s = s.replace("x", "*")
    return s


OPS = {ast.Add: lambda a, b: a + b, ast.Sub: lambda a, b: a - b, ast.Mult: lambda a, b: a * b,
       ast.Div: lambda a, b: a / b}


def ev(s, x=None):
    if len(s) > 200:
        raise ValueError("算式太长")
    try:
        node = ast.parse(s, mode="eval").body
    except SyntaxError:
        raise ValueError(f"看不懂的算式：{s}") from None

    def f(n):
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)) and not isinstance(n.value, bool):
            return Fr(str(n.value))
        if isinstance(n, ast.Name) and n.id == "x" and x is not None:
            return Fr(x)
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.USub, ast.UAdd)):
            v = f(n.operand)
            return -v if isinstance(n.op, ast.USub) else v
        if isinstance(n, ast.BinOp) and type(n.op) in OPS:
            a, b = f(n.left), f(n.right)
            if isinstance(n.op, ast.Div) and b == 0:
                raise ValueError("除数是 0")
            return OPS[type(n.op)](a, b)
        raise ValueError(f"看不懂的算式：{s}")
    return f(node)


def num(x):
    x = Fr(x)
    if x.denominator == 1:
        return str(x.numerator)
    d = x.denominator
    while d % 2 == 0:
        d //= 2
    while d % 5 == 0:
        d //= 5
    if d != 1:
        return f"{x.numerator}/{x.denominator}"
    s = format(Decimal(x.numerator) / Decimal(x.denominator), "f")
    return s.rstrip("0").rstrip(".")


def frac(x):
    x = Fr(x)
    return [str(x.numerator)] if x.denominator == 1 else [("f", x.numerator, x.denominator)]


def dec(R, lo, hi, p):
    while True:
        v = Fr(R.randint(max(1, lo * 10 ** p), (hi + 1) * 10 ** p - 1), 10 ** p)
        if v.denominator != 1:
            return v


def proper(R, lo=2, hi=12):
    d = R.randint(lo, hi)
    a = R.choice([i for i in range(1, d) if gcd(i, d) == 1])
    return Fr(a, d)


def g_add10(R, g):
    if R.random() < .5:
        a = R.randint(1, 9)
        b = R.randint(1, 10 - a)
        return f"{a}+{b}=", a + b
    a = R.randint(2, 10)
    b = R.randint(1, a)
    return f"{a}-{b}=", a - b


def g_add20(R, g):
    r = R.random()
    if r < .4:
        a, b = R.randint(2, 9), R.randint(2, 9)
        while a + b <= 10:
            a, b = R.randint(2, 9), R.randint(2, 9)
        return f"{a}+{b}=", a + b
    if r < .8:
        c, b = R.randint(11, 18), R.randint(2, 9)
        while c % 10 >= b:
            c, b = R.randint(11, 18), R.randint(2, 9)
        return f"{c}-{b}=", c - b
    a = R.randint(11, 18)
    if R.random() < .5:
        b = R.randint(1, 19 - a)
        return f"{a}+{b}=", a + b
    b = R.randint(1, a % 10 or 1)
    return f"{a}-{b}=", a - b


def g_add100(R, g):
    if R.random() < .2:
        a, b = 10 * R.randint(1, 8), 0
        b = 10 * R.randint(1, 10 - a // 10)
        return (f"{a}+{b}=", a + b) if R.random() < .5 else (f"{a + b}-{b}=", a)
    if R.random() < .5:
        a = R.randint(10, 89)
        b = R.randint(2, 9) if R.random() < .4 else R.randint(10, 100 - a)
        return f"{a}+{b}=", a + b
    a = R.randint(20, 99)
    b = R.randint(2, 9) if R.random() < .4 else R.randint(10, a - 1)
    return f"{a}-{b}=", a - b


def g_fill(R, g):
    t = R.randrange(4 if g >= 2 else 2)
    if t == 0:
        a, x = R.randint(2, 9), R.randint(2, 9)
        return f"{a}+□={a + x}", x
    if t == 1:
        a, b = R.randint(2, 9), R.randint(1, 9)
        return f"□-{a}={b}", a + b
    a, x = R.randint(2, 9), R.randint(2, 9)
    return (f"{a}×□={a * x}", x) if t == 2 else (f"□÷{a}={x}", a * x)


def g_mul(R, g):
    a, b = R.randint(2, 9), R.randint(1, 9)
    return (f"{a}×{b}=", a * b) if R.random() < .5 else (f"{b}×{a}=", a * b)


def g_div(R, g):
    a, b = R.randint(1, 9), R.randint(2, 9)
    return f"{a * b}÷{b}=", a


def g_rem(R, g):
    b = R.randint(2, 9)
    q, r = R.randint(1, 9), R.randint(1, b - 1)
    return f"{b * q + r}÷{b}=", f"{q}……{r}"


def g_oral(R, g):
    t = R.randrange(7 if g >= 4 else 5)
    if t == 0:
        a, b = R.choice([10, 100]) * R.randint(2, 9), R.randint(2, 9)
        return f"{a}×{b}=", a * b
    if t == 1:
        a, b = R.randint(11, 49), R.randint(2, 4)
        return f"{a}×{b}=", a * b
    if t == 2:
        b, q = R.randint(2, 9), R.randint(1, 9) * R.choice([10, 100])
        return f"{b * q}÷{b}=", q
    if t == 3:
        b, q = R.randint(2, 4), R.randint(11, 33)
        return f"{b * q}÷{b}=", q
    if t == 4:
        a, b = R.randint(11, 30), 10 * R.randint(2, 5)
        return f"{a}×{b}=", a * b
    if t == 5:
        b, q = 10 * R.randint(2, 9), R.randint(2, 9)
        return f"{b * q}÷{b}=", q
    a, b = R.randint(11, 25), R.randint(11, 15)
    return f"{a}×{b}=", a * b


def g_vadd(R, g):
    lo, hi = (100, 999) if g <= 3 else (1000, 9999)
    if R.random() < .5:
        a, b = R.randint(lo, hi), R.randint(lo, hi)
        return f"{a}+{b}=", a + b
    a = R.randint(lo * 3, hi)
    b = R.randint(lo, a - 1)
    return f"{a}-{b}=", a - b


def g_vmul(R, g):
    if g >= 5 and R.random() < .5:
        a, b = dec(R, 1, 9, 2), dec(R, 1, 9, 1)
        return f"{num(a)}×{num(b)}=", a * b
    if g <= 3:
        a, b = (R.randint(102, 989), R.randint(2, 9)) if R.random() < .5 else (R.randint(12, 99), R.randint(12, 99))
    else:
        a, b = R.randint(102, 989), R.randint(12, 99)
    return f"{a}×{b}=", a * b


def g_vdiv(R, g):
    if g >= 5:
        if R.random() < .5:
            b, q = R.randint(2, 9), dec(R, 1, 9, 2)
        else:
            b, q = dec(R, 1, 9, 1), dec(R, 1, 9, 1)
        return f"{num(b * q)}÷{num(b)}=", q
    for _ in range(100):
        if g <= 3:
            b = R.randint(2, 9)
            q = R.randint(12, 999 // b)
        else:
            b = R.randint(12, 89)
            q = R.randint(2, 999 // b)
        r = 0 if R.random() < .5 else R.randint(1, b - 1)
        n = b * q + r
        if 100 <= n <= 999:
            return f"{n}÷{b}=", f"{q}……{r}" if r else q
    return "96÷4=", 24


def g_step(R, g):
    def s():
        return R.randint(2, 9) if g <= 3 else R.randint(2, 35)

    def m():
        return R.randint(10, 99) if g <= 3 else R.randint(100, 999)
    for _ in range(200):
        t = R.randrange(12)
        if t == 0:
            q = f"{m()}+{s()}×{s()}"
        elif t == 1:
            b, c = s(), s()
            q = f"{b * c + m()}-{b}×{c}"
        elif t == 2:
            q = f"({m()}+{m()})×{s()}"
        elif t == 3:
            a, b = sorted((m(), m()))
            q = f"({b + 1}-{a})×{s()}"
        elif t == 4:
            a, b = s(), s()
            q = f"{a}×{b}-{R.randint(1, a * b - 1)}" if a * b > 1 else ""
        elif t == 5:
            b = s()
            q = f"{b * s()}÷{b}+{m()}"
        elif t == 6:
            b = s()
            q = f"{b * s()}÷{b}×{s()}"
        elif t == 7:
            c, k = s(), s()
            a = R.randint(1, c * k - 1)
            q = f"({a}+{c * k - a})÷{c}"
        elif t == 8:
            b, c = s(), s()
            q = f"{b + c + m()}-({b}+{c})"
        elif t == 9:
            c, d = s(), s()
            q = f"{s()}×({c + d}-{c})"
        elif t == 10:
            d, c = s(), R.randint(1, 20)
            q = f"{d * s()}÷({c + d}-{c})"
        else:
            a, b = m(), m()
            q = f"{a}+{b}-{R.randint(1, a + b - 1)}"
        if not q:
            continue
        v = ev(prep(q))
        if v.denominator == 1 and v >= 0:
            return q, v
    return "36+4×5", 56


def g_easy(R, g):
    t = R.randrange(7)
    a = R.randint(12, 99)
    if t == 0:
        q = R.choice([f"25×{a}×4", f"4×{a}×25", f"125×{a}×8", f"8×{a}×125"])
    elif t == 1:
        S = R.choice([10, 100])
        b = R.randint(1, S - 1)
        q = f"{a}×{b}+{a}×{S - b}"
    elif t == 2:
        c = R.randint(1, 60)
        q = f"{a}×{c + 100}-{a}×{c}"
    elif t == 3:
        q = R.choice([f"{a}×99+{a}", f"{a}×101-{a}", f"{a}×99", f"{a}×101", f"{R.randint(101, 105)}×{a}"])
    elif t == 4:
        x = R.randint(101, 899)
        b = R.randint(11, 89)
        q = f"{x}+{b}+{100 - b}"
    elif t == 5:
        x = R.randint(301, 999)
        b = R.randint(11, 89)
        q = f"{x}-{b}-{100 - b}"
    else:
        k = R.choice([25, 125])
        q = f"{k * 4 if k == 25 else k * 8}×{a}÷{4 if k == 25 else 8}" if R.random() < .3 else f"{k}×{a * (4 if k == 25 else 8)}"
    return q, ev(prep(q))


def g_dadd(R, g):
    p, hi = (1, 9) if g <= 3 else (2, 99)
    a, b = dec(R, 0, hi, p), dec(R, 0, hi, p)
    if R.random() < .5:
        return f"{num(a)}+{num(b)}=", a + b
    a, b = max(a, b), min(a, b)
    return f"{num(a)}-{num(b)}=", a - b


def g_dmd(R, g):
    t = R.randrange(6)
    if t == 0:
        a, b = dec(R, 0, 0, 1), R.randint(2, 9)
        return f"{num(a)}×{b}=", a * b
    if t == 1:
        a, b = dec(R, 0, 0, 1), dec(R, 0, 0, 1)
        return f"{num(a)}×{num(b)}=", a * b
    if t == 2:
        a, k = dec(R, 0, 99, 1), R.choice([10, 100, 1000])
        return (f"{num(a)}×{k}=", a * k) if R.random() < .5 else (f"{num(a)}÷{k}=", a / k)
    if t == 3:
        b, q = R.randint(2, 9), dec(R, 0, 9, 1)
        return f"{num(b * q)}÷{b}=", q
    if t == 4:
        b, q = dec(R, 0, 0, 1), R.randint(2, 9)
        return f"{num(b * q)}÷{num(b)}=", q
    a, b = dec(R, 1, 9, 1), R.randint(2, 5)
    return f"{num(a)}×{b}=", a * b


def g_fsame(R, g):
    d = R.randint(3, 12)
    if R.random() < .5:
        a = R.randint(1, d - 2)
        b = R.randint(1, d - a)
        s = a + b
        ans = ["1"] if s == d else ([("f", s, d)] if g <= 4 else frac(Fr(s, d)))
        return [("f", a, d), " + ", ("f", b, d), " ="], ans
    if R.random() < .3:
        b = R.randint(1, d - 1)
        ans = [("f", d - b, d)] if g <= 4 else frac(Fr(d - b, d))
        return ["1 - ", ("f", b, d), " ="], ans
    a = R.randint(2, d - 1)
    b = R.randint(1, a - 1)
    ans = [("f", a - b, d)] if g <= 4 else frac(Fr(a - b, d))
    return [("f", a, d), " - ", ("f", b, d), " ="], ans


def _ft(x):
    return ("f", x.numerator, x.denominator)


def g_fdiff(R, g):
    while True:
        a, b = proper(R), proper(R)
        if a.denominator != b.denominator and a.denominator * b.denominator // gcd(a.denominator, b.denominator) <= 40:
            break
    if R.random() < .5:
        return [_ft(a), " + ", _ft(b), " ="], frac(a + b)
    a, b = max(a, b), min(a, b)
    return [_ft(a), " - ", _ft(b), " ="], frac(a - b)


def g_fmd(R, g):
    t = R.randrange(5)
    a, b = proper(R, 2, 10), proper(R, 2, 10)
    k = R.randint(2, 12)
    if t == 0:
        return [_ft(a), " × ", _ft(b), " ="], frac(a * b)
    if t == 1:
        return [str(k), " × ", _ft(a), " ="], frac(k * a)
    if t == 2:
        return [_ft(a), " ÷ ", _ft(b), " ="], frac(a / b)
    if t == 3:
        return [_ft(a), " ÷ ", str(k), " ="], frac(a / k)
    return [str(k), " ÷ ", _ft(a), " ="], frac(k / a)


def g_eq(R, g):
    x = R.randint(2, 20)
    a, b = R.randint(2, 9), R.randint(1, 30)
    t = R.randrange(9)
    if t == 0:
        q = f"x+{b}={x + b}"
    elif t == 1:
        q = f"x-{b}={x - b}" if x > b else f"x-{x - 1}=1"
    elif t == 2:
        q = f"{a}x={a * x}"
    elif t == 3:
        q = f"x÷{a}={x}"
        x = a * x
    elif t == 4:
        q = f"{a}x+{b}={a * x + b}"
    elif t == 5:
        q = f"{a}x-{b}={a * x - b}" if a * x > b else f"{a}x-1={a * x - 1}"
    elif t == 6:
        q = f"{a}(x+{b})={a * (x + b)}"
    elif t == 7:
        c = R.randint(1, 9)
        q = f"{a}x+{c}x={(a + c) * x}"
    else:
        xv, bv = dec(R, 0, 9, 1), dec(R, 0, 9, 1)
        q = f"x+{num(bv)}={num(xv + bv)}"
        x = xv
    return q, f"x={num(x)}"


UNITS = [  # 大单位, 小单位, 进率, 几年级开始
    ("元", "角", 10, 2), ("米", "厘米", 100, 2), ("时", "分", 60, 2),
    ("分米", "厘米", 10, 3), ("厘米", "毫米", 10, 3), ("米", "分米", 10, 3), ("千米", "米", 1000, 3),
    ("千克", "克", 1000, 3), ("吨", "千克", 1000, 3), ("分", "秒", 60, 3),
    ("平方米", "平方分米", 100, 3), ("平方分米", "平方厘米", 100, 3),
    ("公顷", "平方米", 10000, 4), ("平方千米", "公顷", 100, 4),
    ("立方米", "立方分米", 1000, 5), ("立方分米", "立方厘米", 1000, 5), ("升", "毫升", 1000, 5),
]
BLANK = "（　　）"


def g_unit(R, g):
    big, small, r, _ = R.choice([u for u in UNITS if u[3] <= max(g, 2)])
    t = R.randrange(5 if g >= 4 else 3)
    k = R.randint(2, 9)
    if t == 0:
        return f"{k}{big}={BLANK}{small}", k * r
    if t == 1 and r != 60:
        return f"{k * r}{small}={BLANK}{big}", k
    if t in (1, 2):
        m = R.randint(1, r - 1) if r <= 100 else R.randint(1, 9) * r // 10
        return f"{k}{big}{m}{small}={BLANK}{small}", k * r + m
    if r == 60:
        x = Fr(R.randint(1, 3)) + Fr(R.choice([1, 2, 3]), 4)
        return f"{num(x)}{big}={BLANK}{small}", x * 60
    if t == 3:
        x = dec(R, 0, 9, 1 if r <= 10 else 2)
        return f"{num(x)}{big}={BLANK}{small}", x * r
    n = R.randint(1, r * 9)
    while n % r == 0:
        n = R.randint(1, r * 9)
    return f"{n}{small}={BLANK}{big}", Fr(n, r)


# 名字: (函数, 版式, 从几年级, 说明)
TYPES = {
    "10以内加减": (g_add10, "oral", 1, "一年级上"),
    "20以内加减": (g_add20, "oral", 1, "进位加、退位减为主"),
    "100以内加减": (g_add100, "oral", 1, "整十数、两位数加减"),
    "填数": (g_fill, "oral", 1, "8+□=15 这类"),
    "表内乘法": (g_mul, "oral", 2, "乘法口诀"),
    "表内除法": (g_div, "oral", 2, "用口诀求商"),
    "有余数除法": (g_rem, "oral", 2, "答案写成 商……余数"),
    "口算乘除": (g_oral, "oral", 3, "整十整百乘除、两位数乘除一位数，四年级加除以整十数"),
    "竖式加减": (g_vadd, "vert", 2, "三位数，四年级起四位数"),
    "竖式乘法": (g_vmul, "vert", 3, "三位数乘一位数、两位数乘两位数，四年级三位数乘两位数，五年级小数"),
    "竖式除法": (g_vdiv, "vert", 3, "除数一位数，四年级两位数，五年级小数"),
    "脱式计算": (g_step, "step", 2, "两步、三步混合运算，带括号"),
    "简便计算": (g_easy, "step", 4, "乘法分配律、结合律、凑整"),
    "小数加减": (g_dadd, "oral", 3, "三年级一位小数，四年级两位小数"),
    "小数乘除": (g_dmd, "oral", 5, "口算"),
    "同分母分数": (g_fsame, "frac", 3, "加减"),
    "异分母分数": (g_fdiff, "frac", 5, "加减，答案约分"),
    "分数乘除": (g_fmd, "frac", 6, "答案约分"),
    "解方程": (g_eq, "eq", 5, "一元一次"),
    "单位换算": (g_unit, "wide", 2, "长度、质量、时间、面积、体积、人民币，按年级"),
}
ALIAS = {"口算": None, "加减": None, "乘法口诀": "表内乘法", "乘法": "表内乘法", "除法": "表内除法",
         "余数": "有余数除法", "竖式": "竖式乘法", "脱式": "脱式计算", "混合运算": "脱式计算", "简算": "简便计算",
         "小数": "小数加减", "分数": "异分母分数", "方程": "解方程", "换算": "单位换算", "10以内": "10以内加减",
         "20以内": "20以内加减", "100以内": "100以内加减", "填空": "填数"}
DEFAULT = {1: ["20以内加减"], 2: ["100以内加减", "表内乘法", "表内除法"], 3: ["口算乘除", "有余数除法"],
           4: ["口算乘除", "小数加减"], 5: ["小数乘除", "小数加减"], 6: ["分数乘除", "异分母分数"]}
ADDSUB = {1: "20以内加减", 2: "100以内加减", 3: "竖式加减", 4: "小数加减", 5: "小数加减", 6: "异分母分数"}
