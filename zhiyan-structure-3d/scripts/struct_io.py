"""读结构文件，统一成一套中立的数据。

读得进来：PDB、mmCIF/PDBx、STL、OBJ。
读进来之后不管原来什么格式，都是同一套字段，后面的绘图代码不用管文件类型。
"""

import os
import numpy as np

# 范德华半径（Å），用来算球的大小和判断两个原子挨没挨着
VDW = {
    "H": 1.20, "C": 1.70, "N": 1.55, "O": 1.52, "F": 1.47, "P": 1.80,
    "S": 1.80, "CL": 1.75, "BR": 1.85, "I": 1.98, "B": 1.92, "SE": 1.90,
    "SI": 2.10, "NA": 2.27, "MG": 1.73, "K": 2.75, "CA": 2.31, "ZN": 1.39,
    "FE": 1.94, "MN": 1.79, "CU": 1.40, "NI": 1.63, "CO": 1.70, "MO": 2.10,
    "W": 2.10, "AU": 1.66, "AG": 1.72, "PT": 1.75, "CD": 1.58, "HG": 1.55,
    "PB": 2.02, "SN": 2.17, "AL": 1.84, "TI": 2.00, "V": 2.00, "CR": 2.00,
}
DEFAULT_VDW = 1.70

# 共价半径（Å），判断成键用：两个原子距离小于两者共价半径之和的 1.2 倍就算成键
COVALENT = {
    "H": 0.31, "C": 0.76, "N": 0.71, "O": 0.66, "F": 0.57, "P": 1.07,
    "S": 1.05, "CL": 1.02, "BR": 1.20, "I": 1.39, "B": 0.84, "SE": 1.20,
    "SI": 1.11, "NA": 1.66, "MG": 1.41, "K": 2.03, "CA": 1.76, "ZN": 1.22,
    "FE": 1.32, "MN": 1.39, "CU": 1.32, "NI": 1.24, "CO": 1.26, "MO": 1.54,
    "PB": 1.46, "SN": 1.39, "AL": 1.21, "TI": 1.60, "CD": 1.44,
}
DEFAULT_COVALENT = 0.76


class StructureError(Exception):
    """结构文件读不了、或者里面没有能画的原子。"""


class Structure:
    """一个结构：原子坐标 + 元素 + 成键 + 链 + 二级结构 + 残基归属。

    字段都是平行的数组，长度等于原子数：
      coords (N,3) float64 Å；element 元素符号大写；chain 链名；
      residue 残基号；resname 残基名；atomname 原子名；hetero 是否为配体/溶剂。
    bonds 是 (M,2) 的整数索引对。
    """

    def __init__(self, coords, elements, chains=None, residues=None, resnames=None,
                 atomnames=None, hetero=None, bonds=None, ss=None, title="", source=""):
        self.coords = np.asarray(coords, dtype=float).reshape(-1, 3)
        self.elements = list(elements)
        n = len(self.elements)
        self.chains = list(chains) if chains is not None else ["A"] * n
        self.residues = list(residues) if residues is not None else [0] * n
        self.resnames = list(resnames) if resnames is not None else ["UNK"] * n
        self.atomnames = list(atomnames) if atomnames is not None else ["X"] * n
        self.hetero = list(hetero) if hetero is not None else [False] * n
        self.bonds = np.asarray(bonds, dtype=int).reshape(-1, 2) if bonds is not None and len(bonds) else np.zeros((0, 2), dtype=int)
        self.ss = list(ss) if ss is not None else ["-"] * n
        self.title = title
        self.source = source
        self.kind = "atoms"

    def __len__(self):
        return len(self.elements)

    @property
    def center(self):
        return self.coords.mean(axis=0) if len(self) else np.zeros(3)

    @property
    def extent(self):
        if not len(self):
            return np.zeros(3)
        return self.coords.max(axis=0) - self.coords.min(axis=0)

    def has_hydrogens(self):
        return any(e == "H" for e in self.elements)

    def without_hydrogens(self):
        keep = np.array([e != "H" for e in self.elements])
        return self.select(keep)

    def select(self, mask):
        """留一部分原子，成键关系跟着重新编号。"""
        mask = np.asarray(mask, dtype=bool)
        idx = np.nonzero(mask)[0]
        remap = {int(old): i for i, old in enumerate(idx)}
        bonds = [(remap[int(a)], remap[int(b)]) for a, b in self.bonds
                 if int(a) in remap and int(b) in remap]
        return Structure(
            self.coords[mask], [self.elements[i] for i in idx],
            [self.chains[i] for i in idx], [self.residues[i] for i in idx],
            [self.resnames[i] for i in idx], [self.atomnames[i] for i in idx],
            [self.hetero[i] for i in idx], bonds, [self.ss[i] for i in idx],
            self.title, self.source)

    def chains_present(self):
        seen = []
        for c in self.chains:
            if c not in seen:
                seen.append(c)
        return seen

    def elements_present(self):
        seen = []
        for e in self.elements:
            if e not in seen:
                seen.append(e)
        return seen


class Mesh:
    """一个三角网格：顶点 + 三角形 + 可选的每面颜色。"""

    def __init__(self, vertices, faces, name="", source="", colors=None):
        self.vertices = np.asarray(vertices, dtype=float).reshape(-1, 3)
        self.faces = np.asarray(faces, dtype=int).reshape(-1, 3)
        self.name = name
        self.source = source
        self.colors = colors
        self.kind = "mesh"

    def __len__(self):
        return len(self.faces)

    @property
    def center(self):
        return self.vertices.mean(axis=0) if len(self.vertices) else np.zeros(3)

    @property
    def extent(self):
        if not len(self.vertices):
            return np.zeros(3)
        return self.vertices.max(axis=0) - self.vertices.min(axis=0)


# ---------------------------------------------------------------- 元素判断


def guess_element(atom_name, element_field="", resname=""):
    """PDB 里元素列经常是空的或写错的，只能从原子名猜。"""
    e = (element_field or "").strip()
    if len(e) == 2 and e.upper() in COVALENT:
        return e.upper()
    if len(e) == 1 and e.upper() in COVALENT:
        return e.upper()
    name = (atom_name or "").strip()
    # 离子和金属常写在残基名里
    rn = (resname or "").strip().upper()
    if rn in COVALENT and rn not in ("HOH", "WAT", "DOD"):
        # HOH 的 O、氨基酸残基名不是元素，这里只认单质名的离子
        if len(rn) <= 2:
            return rn
    if not name:
        return "C"
    # 去掉前面的数字（如 1HG1）和后面的空格
    i = 0
    while i < len(name) and name[i].isdigit():
        i += 1
    name = name[i:]
    if not name:
        return "C"
    two = name[:2].upper()
    if two in COVALENT and two not in ("CA", "CD", "CE", "CG", "CB", "CZ", "CH", "ND", "NE", "NZ", "NH", "OG", "OD", "OE", "OH", "SD", "SG"):
        return two
    one = name[0].upper()
    return one if one in COVALENT else "C"


# ---------------------------------------------------------------- 读 PDB


def read_pdb(path):
    coords, elements, chains, residues, resnames, atomnames, hetero = ([] for _ in range(7))
    conect = []
    helix_ranges, sheet_ranges = [], []
    title = ""
    serials = {}
    model_seen = False
    altloc_kept = set()

    with open(path, "r", errors="ignore") as f:
        for line in f:
            rec = line[:6]

            if rec == "TITLE ":
                title += line[10:].strip() + " "

            elif rec == "HELIX ":
                try:
                    helix_ranges.append((line[19], int(line[21:25]), line[31], int(line[33:37])))
                except ValueError:
                    pass

            elif rec == "SHEET ":
                try:
                    sheet_ranges.append((line[21], int(line[22:26]), line[32], int(line[33:37])))
                except ValueError:
                    pass

            elif rec in ("ATOM  ", "HETATM"):
                if line[16] not in (" ", "A") and line[16] != "":
                    # 一个残基的备选构象只留 A，不然同一个原子会画两遍
                    continue
                if rec == "ATOM  " and line[16] == "A":
                    pass
                alt = line[16]
                try:
                    x, y, z = float(line[30:38]), float(line[38:46]), float(line[46:54])
                except ValueError:
                    continue
                name = line[12:16]
                resname = line[17:20]
                chain = line[21]
                try:
                    resseq = int(line[22:26])
                except ValueError:
                    resseq = 0
                if alt in (" ", "A"):
                    key = (chain, resseq, name.strip(), line[26])
                    if key in altloc_kept:
                        continue
                    altloc_kept.add(key)
                elem = guess_element(name, line[76:78], resname)
                serials[line[6:11].strip()] = len(coords)
                coords.append((x, y, z))
                elements.append(elem)
                chains.append(chain or "A")
                residues.append(resseq)
                resnames.append(resname.strip())
                atomnames.append(name.strip())
                hetero.append(rec == "HETATM")

            elif rec == "CONECT":
                parts = line[6:].split()
                if parts:
                    a = parts[0]
                    for b in parts[1:]:
                        if a in serials and b in serials:
                            conect.append((serials[a], serials[b]))

            elif rec == "ENDMDL":
                model_seen = True
                break

    if not coords:
        raise StructureError(f"{os.path.basename(path)} 里没有找到 ATOM / HETATM 记录。")

    ss = _assign_ss(chains, residues, resnames, atomnames, helix_ranges, sheet_ranges)

    bonds = list(conect)
    if not bonds:
        bonds = infer_bonds(np.array(coords), elements)
    else:
        # CONECT 常常只写了金属配位，主链的键还得自己补
        have = {tuple(sorted(b)) for b in bonds}
        for a, b in infer_bonds(np.array(coords), elements):
            if tuple(sorted((int(a), int(b)))) not in have:
                bonds.append((int(a), int(b)))

    return Structure(coords, elements, chains, residues, resnames, atomnames,
                     hetero, bonds, ss, title.strip(), os.path.basename(path))


def _assign_ss(chains, residues, resnames, atomnames, helix_ranges, sheet_ranges):
    """标二级结构：优先用 PDB 里的 HELIX/SHEET 记录，没有就按主链几何判。"""
    ss = ["-"] * len(chains)

    def in_range(rng, ch, res):
        c0, r0, c1, r1 = rng
        if c0 != ch and c0 != " ":
            return False
        lo, hi = (r0, r1) if r0 <= r1 else (r1, r0)
        return lo <= res <= hi

    marked = False
    for i, (ch, res) in enumerate(zip(chains, residues)):
        if any(in_range(r, ch, res) for r in helix_ranges):
            ss[i] = "H"
            marked = True
        elif any(in_range(r, ch, res) for r in sheet_ranges):
            ss[i] = "E"
            marked = True

    if not marked:
        ss = _guess_ss_from_geometry(chains, residues, resnames, atomnames)
    return ss


def _guess_ss_from_geometry(chains, residues, resnames, atomnames):
    """没有 HELIX/SHEET 记录时，用 CA–CA(i, i+4) 距离判螺旋、CA(i)–CA(i+2) 判折叠。"""
    ss = ["-"] * len(chains)
    ca = {}
    for i, (ch, res, rn, an) in enumerate(zip(chains, residues, resnames, atomnames)):
        if an == "CA" and rn not in ("HOH", "WAT"):
            ca[(ch, res)] = i
    for i, (ch, res, rn, an) in enumerate(zip(chains, residues, resnames, atomnames)):
        if an != "CA":
            continue
        four = ca.get((ch, res + 4))
        if four is not None:
            ss[i] = "H"
    return ss


def infer_bonds(coords, elements, max_neighbors=4):
    """按距离判断成键：小于共价半径之和的 1.2 倍就算键。"""
    n = len(coords)
    if n == 0:
        return []
    radii = np.array([COVALENT.get(e, DEFAULT_COVALENT) for e in elements])
    bonds = []
    # 分批算距离矩阵，避免上千个原子时一次开一个 N×N 的大矩阵
    step = max(1, int(4_000_000 / max(n, 1)))
    for start in range(0, n, step):
        stop = min(n, start + step)
        block = coords[start:stop]
        d = np.linalg.norm(block[:, None, :] - coords[None, :, :], axis=2)
        cutoff = (radii[start:stop, None] + radii[None, :]) * 1.2
        close = np.nonzero((d > 0.1) & (d < cutoff))
        for a, b in zip(close[0], close[1]):
            i, j = start + int(a), int(b)
            if i < j:
                bonds.append((i, j))
    if not bonds:
        return []
    bonds = np.array(bonds, dtype=int)
    d = np.linalg.norm(coords[bonds[:, 0]] - coords[bonds[:, 1]], axis=1)
    order = np.argsort(d)
    return [(int(bonds[k, 0]), int(bonds[k, 1])) for k in order]


# ---------------------------------------------------------------- 读 mmCIF


def _cif_ss_ranges(path):
    """从 mmCIF 里取 HELIX / SHEET 区段和标题，返回 (helix_ranges, sheet_ranges, title)。

    biopython 会把 _struct_conf 读成普通残基、丢掉二级结构标记，
    所以这里自己读一遍表头。用 auth 编号（和 PDB 的残基号一致）。
    """
    try:
        from Bio.PDB.MMCIF2Dict import MMCIF2Dict
    except ImportError:
        return [], [], ""
    try:
        d = MMCIF2Dict(path)
    except Exception:
        return [], [], ""

    def ranges(prefix):
        keys = ("beg_auth_asym_id", "beg_auth_seq_id", "end_auth_asym_id",
                "end_auth_seq_id")
        cols = [d.get(f"{prefix}.{k}") for k in keys]
        if any(c is None for c in cols):
            return []
        cols = [c if isinstance(c, list) else [c] for c in cols]
        n = min(len(c) for c in cols)
        out = []
        for i in range(n):
            try:
                out.append((cols[0][i], int(cols[1][i]), cols[2][i], int(cols[3][i])))
            except (ValueError, TypeError):
                continue
        return out

    t = d.get("_struct.title") or ""
    if isinstance(t, list):
        t = t[0] if t else ""
    return ranges("_struct_conf"), ranges("_struct_sheet_range"), str(t).strip()


def read_cif(path):
    try:
        from Bio.PDB import MMCIFParser
    except ImportError as e:
        raise StructureError("读 mmCIF 需要 biopython，请重新运行安装。") from e

    parser = MMCIFParser(QUIET=True)
    try:
        model = parser.get_structure("s", path)[0]
    except Exception as e:
        raise StructureError(f"{os.path.basename(path)} 解析失败：{e}") from e

    coords, elements, chains, residues, resnames, atomnames, hetero = ([] for _ in range(7))
    serial = {}
    ss = []
    for chain in model:
        for residue in chain:
            hetflag, resseq, icode = residue.get_id()
            rn = residue.get_resname().strip()
            for atom in residue:
                name = atom.get_name().strip()
                elem = guess_element(name, atom.element or "", rn)
                serial[(chain.id, resseq, icode, name)] = len(coords)
                coords.append(tuple(float(v) for v in atom.get_coord()))
                elements.append(elem)
                chains.append(chain.id)
                residues.append(resseq)
                resnames.append(rn)
                atomnames.append(name)
                hetero.append(hetflag.strip() != "")
                ss.append("-")

    if not coords:
        raise StructureError(f"{os.path.basename(path)} 里没有找到原子。")

    helix_ranges, sheet_ranges, title = _cif_ss_ranges(path)
    if helix_ranges or sheet_ranges:
        ss = _assign_ss(chains, residues, resnames, atomnames, helix_ranges, sheet_ranges)
    else:
        ss = _guess_ss_from_geometry(chains, residues, resnames, atomnames)
    bonds = infer_bonds(np.array(coords), elements)
    return Structure(coords, elements, chains, residues, resnames, atomnames,
                     hetero, bonds, ss, title, os.path.basename(path))


# ---------------------------------------------------------------- 读网格


def read_stl(path):
    try:
        import trimesh
    except ImportError as e:
        raise StructureError("读 STL / OBJ 需要 trimesh，请重新运行安装。") from e
    try:
        m = trimesh.load(path, force="mesh")
    except Exception as e:
        raise StructureError(f"{os.path.basename(path)} 读取失败：{e}") from e
    faces = np.asarray(m.faces, dtype=int)
    verts = np.asarray(m.vertices, dtype=float)
    if len(verts) == 0 or len(faces) == 0:
        raise StructureError(f"{os.path.basename(path)} 里没有三角形。")
    return Mesh(verts, faces, os.path.splitext(os.path.basename(path))[0],
                os.path.basename(path))


def read_obj(path):
    return read_stl(path)


READERS = {
    ".pdb": read_pdb, ".ent": read_pdb,
    ".cif": read_cif, ".mmcif": read_cif, ".pdbx": read_cif,
    ".stl": read_stl, ".obj": read_obj,
}


def read_any(path):
    if not os.path.exists(path):
        raise StructureError(f"找不到文件：{path}")
    ext = os.path.splitext(path)[1].lower()
    if ext in (".gz", ".zip"):
        raise StructureError("压缩过的结构文件请先解压再用。")
    reader = READERS.get(ext)
    if reader is None:
        raise StructureError(
            f"不认识 {ext or '这种'} 格式。能读的是："
            + "、".join(sorted(set(READERS))))
    return reader(path)
