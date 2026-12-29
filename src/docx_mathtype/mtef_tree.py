"""Данные формулы Equation 3.0 (MTEF v3) как дерево записей: разбор, правка, обратная запись.

mtef.py правит байты на месте и не может менять длину данных. Здесь формула разбирается
в дерево и записывается заново, поэтому можно вставлять записи: объявления шрифтов (FONT),
пробелы. Описание формата — «MTEF v.3» (Design Science; копия: rtf2latex2e.sourceforge.net/MTEF3.html).

  fix(native, src) → native   — все правки одной формулы; src — знаки исходной формулы OMML
                                 (знак, m:sty, m:scr, надстрочный знак), см. omml_formulas()
"""
import difflib
import struct
import zipfile

from lxml import etree

from . import mtef
from .mtef import (CHAR, EMBELL, END, FONT, LINE, MATRIX, PILE, RULER, SIZE, TMPL,
                  XF_EMBELL, XF_LMOVE, XF_LSPACE, XF_NULL, XF_RULER)

HDR = 28  # заголовок OLE перед данными MTEF в потоке Equation Native

# Вертикальное выравнивание матрицы: 0 — по первой строке, 1 — по средней строке,
# 2 — по последней, 3 — по центру (MTEF v3). LibreOffice пишет 0. MathType 6.8 (проверено):
# 1 — по центру, 2 ломает формулу, 3 — по верхней строке и ломает шрифты формулы.
MATRIX_VALIGN = 1

# Шрифты, объявляемые записями FONT: номер (в знаке — стиль 128 − номер), начертание, имя.
# Начертание: 1 — полужирный, 2 — курсив (проверено в MathType 6.8).
# Знак в таком шрифте — код MathType (MTCode: Юникод + своя частная область), а не позиция
# в шрифте: коды Symbol ('q' вместо θ) и буквы A–Z для Euclid MathType 6.8 показывает ромбиком.
FONT_BOLD_GREEK = (1, 1, "Symbol")  # полужирные греческие (векторы θ) — шрифтом Symbol полужирный
FONT_SCRIPT = (2, 0, "Euclid Math One")      # рукописные ℒ, ℳ, ℱ (\mathcal); ставится с MathType
FONT_BB = (3, 0, "Euclid Math Two")          # контурные (\mathbb), кроме ℝ и др. из MT Extra
# рукописные прописные, у которых есть свой код в Юникоде (ℒ = U+2112 …); остальные не переводятся
SCRIPT_CODES = {"B": 0x212C, "E": 0x2130, "F": 0x2131, "H": 0x210B, "I": 0x2110,
                "L": 0x2112, "M": 0x2133, "R": 0x211B}
BB_BASE = 0xF080  # контурные A–Z в MTCode
SCRIPT_BASE = 0xF100  # рукописные A–Z в MTCode (у которых нет своего кода в Юникоде: 𝒟, 𝒩 …)
# надстрочные знаки (m:acc в OMML) → украшения MTEF v3; LibreOffice их теряет.
# Черта 17 проверена в MathType 6.8 (mtef_manual.bar), шапка 9 и тильда 8 — по спецификации MTEF.
ACCENTS = {"\u0302": 9, "^": 9, "\u02c6": 9, "\u0303": 8, "~": 8, "\u02dc": 8,
           "\u203e": 17, "\u0304": 17, "\u00af": 17, "\u0305": 17,
           "\u0307": 2, "\u02d9": 2, "\u0308": 3, "\u00a8": 3, "\u20db": 4,  # точки: ẋ, ẍ
           "\u20d7": 11, "\u20d6": 12, "\u20e1": 13}                        # стрелки
INVISIBLE = range(0x2061, 0x2065)  # невидимые знаки Word (применение функции и т. п.)

SPACE = 0x20
# пробелы из TeX, которые LibreOffice теряет: \quad (U+2001) и тонкий (U+2009, \,)
SPACES = {" ": 4, " ": 1, " ": 4, " ": 2}

# греческие буквы → коды в шрифте Symbol (таблица Юникода SYMBOL.TXT)
SYMBOL_GREEK = {
    **{chr(0x3B1 + i): c for i, c in enumerate("abgdezhqiklmnxoprVstufcyw")},
    **{chr(0x391 + i): c for i, c in enumerate("ABGDEZHQIKLMNXOPR\0STUFCYW")},
    "ϕ": "j", "ϑ": "J", "ϖ": "v", "ε": "e", "ϵ": "e",
}
SYMBOL_GREEK.pop("΢", None)  # нет прописной конечной сигмы


class Rec:
    """Запись MTEF. head — байты после тега до списка потомков; kids — список записей или None."""
    __slots__ = ("typ", "opt", "nudge", "head", "kids", "face", "ch", "depth")

    def __init__(self, typ, opt=0, nudge=b"", head=b"", kids=None, face=None, ch=None, depth=0):
        self.typ, self.opt, self.nudge, self.head, self.kids = typ, opt, nudge, head, kids
        self.face, self.ch, self.depth = face, ch, depth

    @classmethod
    def char(cls, face, ch, depth):
        return cls(CHAR, face=face, ch=ch, depth=depth)


class Tree:
    def __init__(self, data):
        self.d, self.p = data, 0
        self.chars = []  # (запись, список-родитель)
        self.header = data[:5]
        if data[0] != 3:
            raise ValueError(f"не MTEF v3: версия {data[0]}")
        self.p = 5
        self.top = []
        while self.p < len(self.d):
            self.top.append(self.objects(0))

    def byte(self):
        b = self.d[self.p]
        self.p += 1
        return b

    def take(self, n):
        b = self.d[self.p:self.p + n]
        self.p += n
        return b

    def nudge(self, opt):
        if not opt & XF_LMOVE:
            return b""
        start = self.p
        dx, dy = self.byte(), self.byte()
        if dx == 128 and dy == 128:
            self.p += 4
        return self.d[start:self.p]

    def ruler(self):
        start = self.p
        self.byte()  # тег RULER
        n = self.byte()
        self.p += 3 * n
        return self.d[start:self.p]

    def objects(self, depth):
        out = []
        while True:
            tag = self.byte()
            typ, opt = tag & 0x0F, tag >> 4
            if typ == END:
                return out
            nd = self.nudge(opt) if typ not in (RULER, FONT, SIZE) and typ < 10 else b""
            if typ == LINE:
                if opt & XF_LSPACE:
                    raise ValueError("LINE с межстрочным интервалом не поддерживается")
                head = self.ruler() if opt & XF_RULER else b""
                kids = None if opt & XF_NULL else self.objects(depth + 1)
                out.append(Rec(LINE, opt, nd, head, kids, depth=depth))
            elif typ == CHAR:
                face = self.byte() - 128
                ch, = struct.unpack("<H", self.take(2))
                r = Rec(CHAR, opt, nd, face=face, ch=ch, depth=depth)
                if opt & XF_EMBELL:
                    r.kids = self.objects(depth + 1)
                out.append(r)
                self.chars.append((r, out))
            elif typ == TMPL:
                head = self.take(3)
                out.append(Rec(TMPL, opt, nd, head, self.objects(depth + 1), depth=depth))
            elif typ == PILE:
                head = self.take(2) + (self.ruler() if opt & XF_RULER else b"")
                out.append(Rec(PILE, opt, nd, head, self.objects(depth + 1), depth=depth))
            elif typ == MATRIX:
                fixed = self.take(5)
                rows, cols = fixed[3], fixed[4]
                parts = self.take(((rows + 1) * 2 + 7) // 8 + ((cols + 1) * 2 + 7) // 8)
                out.append(Rec(MATRIX, opt, nd, fixed + parts, self.objects(depth + 1), depth=depth))
            elif typ == EMBELL:  # коды украшений и END (так пишет LibreOffice)
                e = self.d.index(b"\0", self.p)
                out.append(Rec(EMBELL, opt, nd, self.take(e + 1 - self.p), depth=depth))
            elif typ == RULER:
                self.p -= 1
                out.append(Rec(RULER, 0, b"", self.ruler()[1:], depth=depth))
            elif typ == FONT:
                e = self.d.index(b"\0", self.p + 2)
                out.append(Rec(FONT, opt, b"", self.take(e + 1 - self.p), depth=depth))
            elif typ == SIZE:
                start = self.p
                ls = self.byte()
                self.p += 2 if ls in (100, 101) else 1
                if ls == 100:
                    self.p += 1
                out.append(Rec(SIZE, opt, b"", self.d[start:self.p], depth=depth))
            elif 10 <= typ <= 14:
                out.append(Rec(typ, opt, depth=depth))
            else:
                raise ValueError(f"неизвестная запись {tag:#x} в позиции {self.p - 1}")

    # ---------------------------------------------------------------- запись

    @staticmethod
    def _rec(r):
        tag = bytes([r.typ | r.opt << 4])
        if r.typ == CHAR:
            body = r.nudge + bytes([(r.face + 128) & 0xFF]) + struct.pack("<H", r.ch)
            return tag + body + (Tree._list(r.kids) if r.opt & XF_EMBELL else b"")
        if r.typ == RULER:
            return tag + r.head
        body = tag + r.nudge + r.head
        if r.typ == LINE and r.opt & XF_NULL:
            return body
        if r.typ in (LINE, TMPL, PILE, MATRIX):
            return body + Tree._list(r.kids)
        return body

    @staticmethod
    def _list(recs):
        return b"".join(Tree._rec(r) for r in recs) + b"\0"

    def tobytes(self):
        return self.header + b"".join(self._list(lst) for lst in self.top)

    def iter(self, recs=None):
        for lst in ([recs] if recs is not None else self.top):
            for r in lst:
                yield r
                if r.kids:
                    yield from self.iter(r.kids)


# ---------------------------------------------------------------- исходные формулы

def omml_formulas(docx):
    """Формулы .docx по порядку: для каждой — список (знак, m:sty, m:scr, надстрочный знак)."""
    m = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    root = etree.fromstring(zipfile.ZipFile(docx).read("word/document.xml"))
    return [omml_chars(om) for om in root.iter(f"{{{m}}}oMath")]


def omml_chars(om):
    m = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    seq = []
    for r in om.iter(f"{{{m}}}r"):
        sty = r.find(f"{{{m}}}rPr/{{{m}}}sty")
        scr = r.find(f"{{{m}}}rPr/{{{m}}}scr")
        st = sty.get(f"{{{m}}}val") if sty is not None else "i"
        sc = scr.get(f"{{{m}}}val") if scr is not None else None
        # надстрочный знак: ближайший m:acc, в основании (m:e) которого стоит прогон
        acc, node = None, r
        while node is not None and node is not om:
            par = node.getparent()
            if node.tag == f"{{{m}}}e" and par is not None and par.tag == f"{{{m}}}acc":
                ch = par.find(f"{{{m}}}accPr/{{{m}}}chr")
                acc = ch.get(f"{{{m}}}val") if ch is not None else "\u0302"
                break
            node = par
        chars = [c for t in r.iter(f"{{{m}}}t") for c in (t.text or "")]
        # украшение — у последнего знака основания (проверено для основания из одной буквы)
        seq += [(c, st, sc, acc if k == len(chars) - 1 else None) for k, c in enumerate(chars)]
    return seq


# ---------------------------------------------------------------- правки

def fix(native, src):
    tree = Tree(native[HDR:])
    chars = tree.chars
    a = "".join(c for c, _, _, _ in src)
    b = "".join(chr(r.ch) for r, _ in chars)
    info = [None] * len(chars)  # (m:sty, m:scr, надстрочный знак) исходного знака
    fonts = set()
    inserts = []  # (индекс знака MTEF, после него?, число пробелов)
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op == "equal":
            for k in range(i2 - i1):
                info[j1 + k] = src[i1 + k][1:]
        elif op == "replace" and a[i1:i2] == "\\" and b[j1:j2] == "{":
            info[j1] = ("bs", None, None)  # LibreOffice пишет \setminus как «{»
        if op in ("delete", "replace"):  # знаки исходной формулы, которых нет в MTEF
            n = sum(SPACES.get(c, 0) for c in a[i1:i2])
            if n:
                inserts.append((j1, n))

    # знаки, которые выравнивание не сопоставило (LibreOffice пишет тело суммы раньше пределов,
    # а в OMML знака суммы нет): по порядку, к первому несопоставленному такому же знаку
    used = {j for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False)
            .get_opcodes() if op == "equal" for j in range(i1, i2)}
    free = [j for j, inf in enumerate(info) if inf is None]
    for i, (c, sty, scr, acc) in enumerate(src):
        if i in used:
            continue
        j = next((j for j in free if b[j] == c), None)
        if j is not None:
            info[j] = (sty, scr, acc)
            free.remove(j)

    for (r, _), inf in zip(chars, info):
        sty, scr, acc = inf if inf else (None, None, None)
        if acc in ACCENTS and not (r.opt & XF_EMBELL):
            # запись EMBELL: код украшения и END, затем END списка (как в mtef_manual.bar)
            r.opt |= XF_EMBELL
            r.kids = [Rec(EMBELL, head=bytes([ACCENTS[acc], 0]))]
        if sty == "bs":
            r.face, r.ch = 1, ord("\\")
            continue
        c = chr(r.ch)
        if scr == "script" and c in SCRIPT_CODES:
            r.face, r.ch = -FONT_SCRIPT[0], SCRIPT_CODES[c]
            fonts.add(FONT_SCRIPT)
            continue
        if scr == "script" and "A" <= c <= "Z":
            r.face, r.ch = -FONT_SCRIPT[0], SCRIPT_BASE + ord(c) - ord("A")
            fonts.add(FONT_SCRIPT)
            continue
        if scr == "script" and c == "l":
            r.face, r.ch = mtef.REMAP[0x2113]  # ℓ — MT Extra
            continue
        if 0x400 <= r.ch < 0x500:
            r.face = 1  # кириллица — стилем «текст» (прямым), так проверено в MathType
            continue
        if scr == "double-struck" and c == "R":
            r.face, r.ch = mtef.REMAP[0x211D]  # ℝ — MT Extra, проверено
            continue
        if scr == "double-struck" and "A" <= c <= "Z":
            r.face, r.ch = -FONT_BB[0], BB_BASE + ord(c) - ord("A")
            fonts.add(FONT_BB)
            continue
        if sty in ("b", "bi") and c in SYMBOL_GREEK and SYMBOL_GREEK[c] != "\0":
            r.face = -FONT_BOLD_GREEK[0]  # код знака — Юникод, как есть
            fonts.add(FONT_BOLD_GREEK)
            continue
        if r.ch in mtef.REMAP:
            r.face, r.ch = mtef.REMAP[r.ch]
        elif r.face > 0:
            r.face = mtef.wanted_face(r.face, r.ch, sty)

    # дефис с клавиатуры в формуле Word — минус; дефис внутри слова остаётся
    text = [chr(r.ch) for r, _ in chars]
    for j, (r, _) in enumerate(chars):
        if text[j] == "-" and not ("".join(text[max(j - 2, 0):j]).isalpha() and j > 1
                                   and "".join(text[j + 1:j + 3]).isalpha()):
            r.face, r.ch = mtef.FN_SYMBOL, 0x2212

    # пробелы: в список с меньшей вложенностью — после предыдущего знака или перед следующим
    for j, n in sorted(inserts, reverse=True):
        prev = chars[j - 1] if j > 0 else None
        nxt = chars[j] if j < len(chars) else None
        if prev and (not nxt or prev[0].depth <= nxt[0].depth):
            rec, lst = prev
            pos = next(i for i, x in enumerate(lst) if x is rec) + 1
        else:
            rec, lst = nxt
            pos = next(i for i, x in enumerate(lst) if x is rec)
        for _ in range(n):
            lst.insert(pos, Rec.char(1, SPACE, rec.depth))

    for r in tree.iter():
        if r.typ == MATRIX:
            r.head = bytes([MATRIX_VALIGN]) + r.head[1:]

    # система уравнений (m:eqArr → PILE): «&» — точка выравнивания Word, LibreOffice пишет её
    # знаком. Знак убирается, строки выравниваются по знаку отношения (PILE, выравнивание 4)
    for r in list(tree.iter()):
        if r.typ == PILE and _drop_amp(r.kids):
            r.head = bytes([PILE_RELATIONAL]) + r.head[1:]

    for r, lst in chars:
        if r.ch in INVISIBLE:
            lst[:] = [x for x in lst if x is not r]

    # объявления шрифтов — в начало первого списка записей
    for num, style, name in sorted(fonts):
        tree.top[0].insert(0, Rec(FONT, 0, b"", bytes([num, style]) + name.encode("latin-1") + b"\0"))
    return with_header(native, tree.tobytes())


PILE_RELATIONAL = 4  # выравнивание строк PILE по знаку отношения (MTEF v3)


def _drop_amp(recs):
    """Убрать знаки «&» из списков записей (рекурсивно, кроме вложенных PILE); True — убрано."""
    dropped = False
    for r in list(recs or ()):
        if r.typ == CHAR and r.ch == ord("&"):
            recs.remove(r)
            dropped = True
        elif r.kids and r.typ != PILE:
            dropped |= _drop_amp(r.kids)
    return dropped


def with_header(native, mtef_data):
    """Заголовок EQNOLEFILEHDR (28 байт) хранит длину данных MTEF по смещению 8."""
    hdr = bytearray(native[:HDR])
    struct.pack_into("<I", hdr, 8, len(mtef_data))
    return bytes(hdr) + mtef_data
