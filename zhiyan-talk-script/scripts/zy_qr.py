"""最小的二维码生成（纯标准库）：字节模式、纠错等级 M、版本 1–10，够放一个局域网网址。

照 ISO/IEC 18004 写，算法结构参考 Nayuki 的 QR Code generator（MIT）。只给 talk-script 的 serve 用。
"""
from __future__ import annotations

# 版本 → (每块纠错字数, [每块数据字数…])，纠错等级 M
BLOCKS_M = {
    1: (10, [16]),
    2: (16, [28]),
    3: (26, [44]),
    4: (18, [32, 32]),
    5: (24, [43, 43]),
    6: (16, [27, 27, 27, 27]),
    7: (18, [31, 31, 31, 31]),
    8: (22, [38, 38, 39, 39]),
    9: (22, [36, 36, 36, 37, 37]),
    10: (26, [43, 43, 43, 43, 44]),
}
ALIGN = {1: [], 2: [6, 18], 3: [6, 22], 4: [6, 26], 5: [6, 30], 6: [6, 34],
         7: [6, 22, 38], 8: [6, 24, 42], 9: [6, 26, 46], 10: [6, 28, 50]}
ECL_M_BITS = 0


def _gf_mul(x: int, y: int) -> int:
    z = 0
    for i in reversed(range(8)):
        z = (z << 1) ^ ((z >> 7) * 0x11D)
        z ^= ((y >> i) & 1) * x
    return z


def _rs_divisor(degree: int) -> list[int]:
    res = [0] * (degree - 1) + [1]
    root = 1
    for _ in range(degree):
        for j in range(len(res)):
            res[j] = _gf_mul(res[j], root)
            if j + 1 < len(res):
                res[j] ^= res[j + 1]
        root = _gf_mul(root, 0x02)
    return res


def _rs_remainder(data: list[int], div: list[int]) -> list[int]:
    res = [0] * len(div)
    for b in data:
        f = b ^ res.pop(0)
        res.append(0)
        for i, c in enumerate(div):
            res[i] ^= _gf_mul(c, f)
    return res


def _codewords(data: bytes, ver: int) -> list[int]:
    ec_len, blocks = BLOCKS_M[ver]
    cap = sum(blocks)
    bits: list[int] = []

    def put(val: int, n: int) -> None:
        bits.extend((val >> i) & 1 for i in reversed(range(n)))

    put(0b0100, 4)
    put(len(data), 8 if ver <= 9 else 16)
    for b in data:
        put(b, 8)
    put(0, min(4, cap * 8 - len(bits)))
    put(0, (-len(bits)) % 8)
    words = [int("".join(map(str, bits[i:i + 8])), 2) for i in range(0, len(bits), 8)]
    pad = 0xEC
    while len(words) < cap:
        words.append(pad)
        pad ^= 0xEC ^ 0x11
    div = _rs_divisor(ec_len)
    datas, eccs, k = [], [], 0
    for n in blocks:
        d = words[k:k + n]
        k += n
        datas.append(d)
        eccs.append(_rs_remainder(d, div))
    out = []
    for i in range(max(blocks)):
        out += [d[i] for d in datas if i < len(d)]
    for i in range(ec_len):
        out += [e[i] for e in eccs]
    return out


def _mask_fn(m: int):
    return [
        lambda x, y: (x + y) % 2 == 0,
        lambda x, y: y % 2 == 0,
        lambda x, y: x % 3 == 0,
        lambda x, y: (x + y) % 3 == 0,
        lambda x, y: (x // 3 + y // 2) % 2 == 0,
        lambda x, y: x * y % 2 + x * y % 3 == 0,
        lambda x, y: (x * y % 2 + x * y % 3) % 2 == 0,
        lambda x, y: ((x + y) % 2 + x * y % 3) % 2 == 0,
    ][m]


class _QR:
    def __init__(self, ver: int):
        self.ver = ver
        self.size = ver * 4 + 17
        self.mod = [[False] * self.size for _ in range(self.size)]
        self.fn = [[False] * self.size for _ in range(self.size)]

    def setf(self, x: int, y: int, dark: bool) -> None:
        self.mod[y][x] = dark
        self.fn[y][x] = True

    def draw_function(self) -> None:
        n = self.size
        for i in range(n):
            self.setf(6, i, i % 2 == 0)
            self.setf(i, 6, i % 2 == 0)
        for cx, cy in ((3, 3), (n - 4, 3), (3, n - 4)):
            for dy in range(-4, 5):
                for dx in range(-4, 5):
                    x, y = cx + dx, cy + dy
                    if 0 <= x < n and 0 <= y < n:
                        self.setf(x, y, max(abs(dx), abs(dy)) not in (2, 4))
        pos = ALIGN[self.ver]
        last = len(pos) - 1
        for i, a in enumerate(pos):
            for j, b in enumerate(pos):
                if (i, j) in ((0, 0), (0, last), (last, 0)):
                    continue
                for dy in range(-2, 3):
                    for dx in range(-2, 3):
                        self.setf(a + dx, b + dy, max(abs(dx), abs(dy)) != 1)
        self.draw_format(0)
        if self.ver >= 7:
            rem = self.ver
            for _ in range(12):
                rem = (rem << 1) ^ ((rem >> 11) * 0x1F25)
            bits = self.ver << 12 | rem
            for i in range(18):
                bit = (bits >> i) & 1 == 1
                a, b = n - 11 + i % 3, i // 3
                self.setf(a, b, bit)
                self.setf(b, a, bit)

    def draw_format(self, mask: int) -> None:
        n = self.size
        data = ECL_M_BITS << 3 | mask
        rem = data
        for _ in range(10):
            rem = (rem << 1) ^ ((rem >> 9) * 0x537)
        bits = (data << 10 | rem) ^ 0x5412
        b = lambda i: (bits >> i) & 1 == 1  # noqa: E731
        for i in range(6):
            self.setf(8, i, b(i))
        self.setf(8, 7, b(6))
        self.setf(8, 8, b(7))
        self.setf(7, 8, b(8))
        for i in range(9, 15):
            self.setf(14 - i, 8, b(i))
        for i in range(8):
            self.setf(n - 1 - i, 8, b(i))
        for i in range(8, 15):
            self.setf(8, n - 15 + i, b(i))
        self.setf(8, n - 8, True)

    def draw_codewords(self, words: list[int]) -> None:
        n, i, total = self.size, 0, len(words) * 8
        right = n - 1
        while right >= 1:
            if right == 6:
                right = 5
            for vert in range(n):
                for j in range(2):
                    x = right - j
                    up = ((right + 1) & 2) == 0
                    y = n - 1 - vert if up else vert
                    if not self.fn[y][x] and i < total:
                        self.mod[y][x] = (words[i >> 3] >> (7 - (i & 7))) & 1 == 1
                        i += 1
            right -= 2

    def apply_mask(self, m: int) -> None:
        f = _mask_fn(m)
        for y in range(self.size):
            for x in range(self.size):
                if not self.fn[y][x] and f(x, y):
                    self.mod[y][x] = not self.mod[y][x]

    def penalty(self) -> int:
        n, mod, score = self.size, self.mod, 0
        lines = [row for row in mod] + [[mod[y][x] for y in range(n)] for x in range(n)]
        pat1 = [True, False, True, True, True, False, True]
        for ln in lines:
            run, prev = 0, None
            for v in ln:
                if v == prev:
                    run += 1
                else:
                    if run >= 5:
                        score += 3 + run - 5
                    run, prev = 1, v
            if run >= 5:
                score += 3 + run - 5
            padded = [False] * 4 + ln + [False] * 4
            light = [False] * 4
            for k in range(4, len(padded) - 6):
                if padded[k:k + 7] == pat1 and (padded[k - 4:k] == light or padded[k + 7:k + 11] == light):
                    score += 40
        for y in range(n - 1):
            for x in range(n - 1):
                c = mod[y][x]
                if c == mod[y][x + 1] == mod[y + 1][x] == mod[y + 1][x + 1]:
                    score += 3
        dark = sum(v for row in mod for v in row)
        k = abs(dark * 20 - n * n * 10) // (n * n)
        return score + k * 10


def encode(text: str, mask: int | None = None) -> list[list[bool]]:
    """返回模块矩阵（True = 黑），不含四周留白。"""
    data = text.encode("utf-8")
    for ver in range(1, 11):
        cc = 8 if ver <= 9 else 16
        if 4 + cc + len(data) * 8 <= sum(BLOCKS_M[ver][1]) * 8:
            break
    else:
        raise ValueError("网址太长，放不进二维码")
    words = _codewords(data, ver)
    best, best_score = None, None
    for m in ([mask] if mask is not None else range(8)):
        q = _QR(ver)
        q.draw_function()
        q.draw_codewords(words)
        q.apply_mask(m)
        q.draw_format(m)
        s = q.penalty()
        if best_score is None or s < best_score:
            best, best_score = q, s
    return best.mod


def svg(text: str, scale: int = 8, border: int = 4) -> str:
    m = encode(text)
    n = len(m) + border * 2
    path = "".join(f"M{x + border},{y + border}h1v1h-1z" for y, row in enumerate(m) for x, v in enumerate(row) if v)
    return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {n} {n}" width="{n * scale}" height="{n * scale}" '
            f'shape-rendering="crispEdges"><rect width="100%" height="100%" fill="#fff"/>'
            f'<path d="{path}" fill="#000"/></svg>')


def text_art(text: str, border: int = 2) -> str:
    """终端里用半格字符画的二维码（白底黑码，深色终端也能扫）。"""
    m = encode(text)
    n = len(m)
    g = lambda x, y: 0 <= x < n and 0 <= y < n and m[y][x]  # noqa: E731
    rows = []
    for y in range(-border, n + border, 2):
        rows.append("".join(
            {(False, False): "█", (True, False): "▄", (False, True): "▀", (True, True): " "}[(g(x, y), g(x, y + 1))]
            for x in range(-border, n + border)))
    return "\n".join(rows)
