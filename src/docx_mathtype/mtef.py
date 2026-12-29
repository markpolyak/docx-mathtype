"""Формулы Equation 3.0 (формат MTEF v3): разбор записей, стили знаков, отладка.

LibreOffice записывает все знаки формулы стилем «переменная» (Times New Roman), в том числе минус
(U+2212) и греческие буквы. MathType 6.8 при открытии такой формулы не находит этих знаков в
кодировке Times New Roman и рисует «◆?». Equation Editor ставит операторы стилем «символ»
(шрифт Symbol), греческие — стилями «греческие строчные/прописные». Правка формул целиком —
mtef_tree.fix(); здесь — константы формата, таблицы стилей и отладочные команды:

  python -m docx_mathtype.mtef stats файл.doc     — стили и знаки во всех формулах .doc
  python -m docx_mathtype.mtef dump  файл.doc N   — дерево записей формулы N

Формат — «MTEF v.3» (Design Science): заголовок OLE 28 байт, затем версия 3, платформа, продукт,
версия, подверсия и записи. Тег записи: младшие 4 бита — тип, старшие — флаги.
"""
import difflib
import struct
import sys
import zipfile
from collections import Counter
from pathlib import Path

from lxml import etree

from .cfb import CFB

END, LINE, CHAR, TMPL, PILE, MATRIX, EMBELL, RULER, FONT, SIZE = range(10)
MATRIX_VALIGN = 1  # вертикальное выравнивание матрицы: 0 — верх, 1 — центр (проверено), 2 — ломает формулу
XF_LMOVE, XF_AUTO, XF_EMBELL, XF_NULL, XF_RULER, XF_LSPACE = 8, 1, 2, 1, 2, 4

# стили (typeface) Equation Editor
FN = {1: "текст", 2: "функция", 3: "переменная", 4: "греч. строчн.", 5: "греч. прописн.",
      6: "символ", 7: "вектор", 8: "число", 11: "MT Extra"}
FN_FUNCTION, FN_LCGREEK, FN_UCGREEK, FN_SYMBOL, FN_VECTOR = 2, 4, 5, 6, 7

# знаки, которые Equation Editor набирает стилем «символ»
SYMBOL_CHARS = set(map(ord, "−+=<>±×·÷≤≥≠≈∼∝∞∂∇∑∏∫∈∉⊂⊆∪∩→←↔⇒⇔∀∃∅′″…⋯∣°√¬∧∨⋅"))

# знаки, которых нет ни в Times New Roman, ни в Symbol: (стиль, код), при которых MathType 6.8
# показывает их без «◆?» (проверено в MathType 6.8)
FN_MTEXTRA = 11
REMAP = {
    0x2113: (FN_MTEXTRA, 0x2113),  # ℓ
    0x27E8: (FN_SYMBOL, 0x2329),   # ⟨
    0x27E9: (FN_SYMBOL, 0x232A),   # ⟩
    0x2225: (FN_MTEXTRA, 0x2225),  # ∥
    0x2016: (FN_MTEXTRA, 0x2225),  # ‖ — тем же знаком
    0x22EE: (FN_MTEXTRA, 0x22EE),  # ⋮
    0x22F1: (FN_MTEXTRA, 0x22F1),  # ⋱
    0x226A: (FN_MTEXTRA, 0x226A),  # ≪
    0x226B: (FN_MTEXTRA, 0x226B),  # ≫
    0x211D: (FN_MTEXTRA, 0x211D),  # ℝ (контурная)
}


class Parser:
    def __init__(self, data):
        self.d, self.p = data, 0
        self.chars = []  # (смещение байта стиля, стиль, код знака)
        self.matrices = []  # смещения байта вертикального выравнивания матриц

    def byte(self):
        b = self.d[self.p]
        self.p += 1
        return b

    def nudge(self, tag):
        if tag >> 4 & XF_LMOVE:
            dx, dy = self.byte(), self.byte()
            if dx == 128 and dy == 128:
                self.p += 4

    def objects(self, depth=0, out=None):
        """Список записей до END."""
        while True:
            tag = self.byte()
            typ, opt = tag & 0x0F, tag >> 4
            if typ == END:
                return
            if typ == LINE:
                self.nudge(tag)
                if opt & XF_LSPACE:
                    self.p += 1
                if opt & XF_RULER:
                    self.ruler()
                if out is not None:
                    out.append((depth, "LINE" + (" (пусто)" if opt & XF_NULL else "")))
                if not opt & XF_NULL:
                    self.objects(depth + 1, out)
            elif typ == CHAR:
                self.nudge(tag)
                tf = self.p
                face = self.byte() - 128
                ch, = struct.unpack_from("<H", self.d, self.p)
                self.p += 2
                self.chars.append((tf, face, ch))
                if out is not None:
                    out.append((depth, f"CHAR {FN.get(face, face)} {chr(ch)!r} U+{ch:04X}"))
                if opt & XF_EMBELL:
                    self.objects(depth + 1, out)
            elif typ == TMPL:
                self.nudge(tag)
                sel, var, _ = self.byte(), self.byte(), self.byte()
                if out is not None:
                    out.append((depth, f"TMPL {sel}/{var}"))
                self.objects(depth + 1, out)
            elif typ == PILE:
                self.nudge(tag)
                self.p += 2
                if opt & XF_RULER:
                    self.ruler()
                if out is not None:
                    out.append((depth, "PILE"))
                self.objects(depth + 1, out)
            elif typ == MATRIX:
                self.nudge(tag)
                self.matrices.append(self.p)  # смещение байта valign
                self.p += 3
                rows, cols = self.byte(), self.byte()
                self.p += ((rows + 1) * 2 + 7) // 8 + ((cols + 1) * 2 + 7) // 8
                if out is not None:
                    out.append((depth, f"MATRIX {rows}×{cols}"))
                self.objects(depth + 1, out)
            elif typ == EMBELL:
                self.nudge(tag)
                e = self.byte()
                if out is not None:
                    out.append((depth, f"EMBELL {e}"))
            elif typ == RULER:
                self.p -= 1
                self.ruler()
            elif typ == FONT:
                tf, st = self.byte(), self.byte()
                e = self.d.index(b"\0", self.p)
                name = self.d[self.p:e].decode("latin-1")
                self.p = e + 1
                if out is not None:
                    out.append((depth, f"FONT {tf - 128} {st} {name}"))
            elif typ == SIZE:
                ls = self.byte()
                if ls == 101:
                    self.p += 2
                elif ls == 100:
                    self.p += 3
                else:
                    self.p += 1
            elif 10 <= typ <= 14:
                pass
            else:
                raise ValueError(f"неизвестная запись {tag:#x} в позиции {self.p - 1}")

    def ruler(self):
        self.byte()  # тег RULER
        n = self.byte()
        self.p += 3 * n

    def parse(self, out=None):
        if self.d[0] != 3:
            raise ValueError(f"не MTEF v3: версия {self.d[0]}")
        self.p = 5
        while self.p < len(self.d):
            self.objects(0, out)
        return self


def overwrite(cfb, path, data):
    """Записать поток той же длины поверх старого — и большой, и из мини-секторов."""
    e = cfb.dirs[cfb.find(path)]
    if len(data) != e["size"]:
        raise ValueError(f"{path}: длина потока изменилась")
    if e["size"] >= cfb.cutoff:
        cfb.overwrite(path, data)
        return
    chain = cfb._chain(cfb.dirs[0]["start"])  # секторы самого мини-потока
    s, k = e["start"], 0
    while s < 0xFFFFFFFA:
        off = s * cfb.mss
        o = (chain[off // cfb.ss] + 1) * cfb.ss + off % cfb.ss
        chunk = data[k * cfb.mss:(k + 1) * cfb.mss]
        cfb.b[o:o + len(chunk)] = chunk
        s, k = cfb.minifat[s], k + 1


def streams(cfb):
    pool = cfb.find("ObjectPool")
    for o in cfb.children(pool):
        names = [cfb.dirs[i]["name"] for i in cfb.children(o)]
        if "Equation Native" in names:
            yield f"ObjectPool/{cfb.dirs[o]['name']}/Equation Native"


def omml_formulas(docx):
    """Формулы .docx по порядку: для каждой — список (знак, начертание m:sty: i, p, b, bi)."""
    m = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    root = etree.fromstring(zipfile.ZipFile(docx).read("word/document.xml"))
    out = []
    for om in root.iter(f"{{{m}}}oMath"):
        seq = []
        for r in om.iter(f"{{{m}}}r"):
            sty = r.find(f"{{{m}}}rPr/{{{m}}}sty")
            st = sty.get(f"{{{m}}}val") if sty is not None else "i"
            seq += [(c, st) for t in r.iter(f"{{{m}}}t") for c in (t.text or "")]
        out.append(seq)
    return out


def is_latin(ch):
    return 0x41 <= ch <= 0x5A or 0x61 <= ch <= 0x7A


def wanted_face(face, ch, sty):
    """Стиль Equation Editor для знака; sty — начертание в исходной формуле (None — неизвестно)."""
    if face in (1, 3, 8) and ch in SYMBOL_CHARS:
        return FN_SYMBOL
    if sty in ("b", "bi") and (is_latin(ch) or 0x30 <= ch <= 0x39):
        return FN_VECTOR          # векторы и матрицы — прямой полужирный
    if sty == "p" and face == 3 and is_latin(ch):
        return FN_FUNCTION        # прямые: T транспонирования, ln, exp, arg min, MSE…
    if face == 3 and (0x3B1 <= ch <= 0x3C9 or ch in (0x3D1, 0x3D5, 0x3F5)):
        return FN_LCGREEK
    if face == 3 and 0x391 <= ch <= 0x3A9:
        return FN_UCGREEK
    return face


def align(src, chars):
    """Начертание из исходной формулы для каждого знака MTEF (по совпадающим участкам)."""
    a = "".join(c for c, _ in src)
    b = "".join(chr(c) for _, _, c in chars)
    sty = [None] * len(chars)
    for i, j, n in difflib.SequenceMatcher(None, a, b, autojunk=False).get_matching_blocks():
        for k in range(n):
            sty[j + k] = src[i + k][1]
    return sty


def main():
    cmd, path = sys.argv[1], Path(sys.argv[2])
    cfb = CFB(str(path))
    # LibreOffice записывает объекты от последней формулы к первой
    paths = sorted(streams(cfb), reverse=True)
    if cmd == "dump":
        n = int(sys.argv[3])
        out = []
        Parser(cfb.read(paths[n])[28:]).parse(out)
        for depth, s in out:
            print("  " * depth + s)
        return
    src = omml_formulas(path.with_suffix(".docx")) if cmd == "fix" else None
    if src is not None and len(src) != len(paths):
        sys.exit(f"mtef: формул в .docx {len(src)}, объектов в .doc {len(paths)}")
    stats, changed, bad = Counter(), Counter(), 0
    for n, sp in enumerate(paths):
        raw = bytearray(cfb.read(sp))
        try:
            ps = Parser(bytes(raw[28:])).parse()
        except (ValueError, IndexError, struct.error) as e:
            bad += 1
            print(f"{sp}: {e}")
            continue
        stys = align(src[n], ps.chars) if src else [None] * len(ps.chars)
        for (tf, face, ch), sty in zip(ps.chars, stys):
            stats[(FN.get(face, face), chr(ch))] += 1
            if ch in REMAP:
                new, code = REMAP[ch]
                if cmd == "fix":
                    raw[28 + tf + 1:28 + tf + 3] = code.to_bytes(2, "little")
            else:
                new = wanted_face(face, ch, sty)
            if cmd == "fix" and new != face:
                raw[28 + tf] = new + 128
                changed[FN[new]] += 1
        # LibreOffice выравнивает матрицу по верхней строке (0); буква и «=» перед ней
        # должны стоять по центру матрицы (1)
        for o in ps.matrices:
            if cmd == "fix" and raw[28 + o] != MATRIX_VALIGN:
                raw[28 + o] = MATRIX_VALIGN
                changed["матрица по центру"] += 1
        if cmd == "fix":
            overwrite(cfb, sp, bytes(raw))
    if cmd == "stats":
        by_face = Counter()
        for (f, c), k in stats.items():
            by_face[f] += k
        print(f"формул {len(paths)}, не разобрано {bad}")
        for f, k in by_face.most_common():
            chars = "".join(sorted(c for (ff, c) in stats if ff == f))
            print(f"  {f:15} {k:5}  {chars}")
    else:
        cfb.save()
        print(f"{path.name}: формул {len(paths)}, не разобрано {bad}, исправлено стилей знаков: "
              + ", ".join(f"{f} {k}" for f, k in changed.most_common()))


if __name__ == "__main__":
    main()
