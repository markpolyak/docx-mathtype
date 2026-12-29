"""Ядро: .docx с формулами Word (OMML) → тот же .docx с объектами Equation 3.0 (MathType).

Остальное содержимое документа не меняется. Шаги:

  1. формулы основного текста и сносок собираются по порядку; выделенная формула Word — это
     m:oMathPara с одной или несколькими m:oMath;
  2. временный .docx только из этих формул (по одной на абзац) отдаётся
       • LibreOffice — он записывает формулы объектами Equation 3.0 (libreoffice.py);
       • pandoc — TeX каждой формулы для картинки (если TeX не передан готовым списком);
  3. данные каждой формулы исправляются (mtef_tree.fix: стили знаков, полужирные греческие,
     рукописные и контурные буквы, надстрочные знаки, пробелы, матрицы) и упаковываются
     в контейнер OLE (olecfb.py);
  4. картинка формулы набирается xelatex по TeX шрифтом и кеглем документа (render.py);
  5. на место формулы Word встаёт объект Word: картинка + формула Equation.3; формула в строке
     опущена на свою глубину, чтобы стоять на базовой линии.

  convert(src, out, tex=None, hook=None, font=None, size=None) → Report
"""
import copy
import json
import re
import subprocess
import tempfile
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

from . import libreoffice, mtef_tree, olecfb, render
from .cfb import CFB

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
REL_OLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
REL_IMG = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"

# части документа, в которых ищутся формулы (колонтитулы и надписи — пока нет)
PARTS = ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml")
# функции, которые pandoc записывает командами TeX (\\sin, \\max …) — их буквы уже прямые
OPERATORS = set("arccos arcsin arctan arg cos cosh cot coth csc deg det dim exp gcd hom inf ker lg "
                "lim liminf limsup ln log max min Pr sec sin sinh sup tan tanh".split())
MARK = "⟦{}⟧"  # метка абзаца во временном .docx: ⟦k⟧ — номер формулы

SHAPETYPE = (
    f'<v:shapetype xmlns:v="{V}" xmlns:o="{O}" id="_x0000_t75" coordsize="21600,21600" '
    'o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
    '<v:stroke joinstyle="miter"/><v:formulas>'
    + "".join(f'<v:f eqn="{e}"/>' for e in (
        "if lineDrawn pixelLineWidth 0", "sum @0 1 0", "sum 0 0 @1", "prod @2 1 2",
        "prod @3 21600 pixelWidth", "prod @3 21600 pixelHeight", "sum @0 0 1",
        "prod @6 1 2", "prod @7 21600 pixelWidth", "sum @8 21600 0",
        "prod @7 21600 pixelHeight", "sum @10 21600 0"))
    + '</v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
    '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>')


def q(ns, tag):
    return f"{{{ns}}}{tag}"


@dataclass
class Formula:
    part: str
    om: etree._Element
    display: bool                      # внутри m:oMathPara (выделенная формула Word)
    tex: str | None = None
    done: bool = False


@dataclass
class Report:
    total: int = 0
    converted: int = 0
    skipped: list = field(default_factory=list)   # (номер, причина) — формула осталась формулой Word
    mismatched: list = field(default_factory=list)  # номера: знаки объекта не похожи на исходные
    left: int = 0                                  # формул Word в документе после замены

    def __str__(self):
        s = f"формул {self.total}, объектов Equation 3.0 {self.converted}, формул Word осталось {self.left}"
        if self.skipped:
            s += "\nостались формулами Word: " + "; ".join(f"№{k + 1} — {why}" for k, why in self.skipped)
        if self.mismatched:
            s += "\nпроверьте в MathType (знаки объекта не совпали с исходными): " + \
                 ", ".join(f"№{k + 1}" for k in self.mismatched)
        return s


def first_shape_id(roots):
    """Свободный номер фигуры _x0000_iN: в документе уже могут быть объекты (Visio, MathType)."""
    used = [int(n) for root in roots.values() for el in root.iter(q(V, "shape"))
            for n in re.findall(r"^_x0000_i(\d+)$", el.get("id") or "")]
    return max([1024, *used]) + 1


# элементы w:pPr, которые по схеме стоят после w:jc
AFTER_JC = {q(W, t) for t in ("textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
                              "divId", "cnfStyle", "rPr", "sectPr", "pPrChange")}


def align_display(para, mp):
    """Абзац только с выделенной формулой: выравнивание как у формулы Word (m:jc, обычно по центру)
    — Word не смотрит на выравнивание и красную строку самого абзаца."""
    mjc = mp.find(f"{q(M, 'oMathParaPr')}/{q(M, 'jc')}")
    val = {"left": "left", "right": "right"}.get(mjc.get(q(M, "val")) if mjc is not None else None, "center")
    ppr = para.find(q(W, "pPr"))
    if ppr is None:
        ppr = etree.Element(q(W, "pPr"))
        para.insert(0, ppr)
    jc = ppr.find(q(W, "jc"))
    if jc is None:
        jc = etree.Element(q(W, "jc"))
        after = next((el for el in ppr if el.tag in AFTER_JC), None)
        if after is not None:
            after.addprevious(jc)
        else:
            ppr.append(jc)
    jc.set(q(W, "val"), val)
    ind = ppr.find(q(W, "ind"))
    if ind is not None:
        for name in ("firstLine", "firstLineChars"):
            if ind.get(q(W, name)) is not None:
                ind.set(q(W, name), "0")


def ole_run(k, rid_img, rid_ole, w, h, d, prog_id, first, base=1025):
    """Фрагмент Word с объектом формулы: ширина w, высота над базовой линией h, глубина d (pt).
    Формула опускается на глубину — базовая линия совпадает с текстом."""
    shape_id = f"_x0000_i{base + k}"
    tot = h + d
    xml = (
        f'<w:r xmlns:w="{W}" xmlns:v="{V}" xmlns:o="{O}" xmlns:r="{R}">'
        f'<w:rPr><w:position w:val="{-round(d * 2)}"/></w:rPr>'
        f'<w:object w:dxaOrig="{round(w * 20)}" w:dyaOrig="{round(tot * 20)}">'
        + (SHAPETYPE if first else "")
        + f'<v:shape id="{shape_id}" type="#_x0000_t75" style="width:{w:.2f}pt;height:{tot:.2f}pt" o:ole="">'
        f'<v:imagedata r:id="{rid_img}" o:title=""/></v:shape>'
        f'<o:OLEObject Type="Embed" ProgID="{prog_id}" ShapeID="{shape_id}" DrawAspect="Content" '
        f'ObjectID="_{1500000000 + k}" r:id="{rid_ole}"/>'
        '</w:object></w:r>')
    return etree.fromstring(xml)


def rels_name(part):
    d, f = part.rsplit("/", 1)
    return f"{d}/_rels/{f}.rels"


def collect(parts, roots):
    out = []
    for part in PARTS:
        if part not in roots:
            continue
        for om in roots[part].iter(q(M, "oMath")):
            par = om.getparent()
            out.append(Formula(part, om, par is not None and par.tag == q(M, "oMathPara")))
    return out


def theme_font(parts, ref):
    """Шрифт темы: minorHAnsi → основной шрифт (minorFont), majorHAnsi → заголовков."""
    theme = next((n for n in parts if n.startswith("word/theme/") and n.endswith(".xml")), None)
    if theme is None:
        return None
    a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    kind = "majorFont" if ref.startswith("major") else "minorFont"
    el = etree.fromstring(parts[theme]).find(f".//{q(a, kind)}/{q(a, 'latin')}")
    return el.get("typeface") if el is not None and el.get("typeface") else None


def _default_style(st, child=None):
    """Стиль абзаца по умолчанию (w:default="1") или его дочерний элемент."""
    for s in st.iter(q(W, "style")):
        if s.get(q(W, "type")) == "paragraph" and s.get(q(W, "default")) in ("1", "true", "on"):
            return s if child is None else s.find(q(W, child))
    return None


def formula_sizes(parts, formulas, default):
    """Кегль каждой формулы: заданный у её знаков, иначе из стиля абзаца (с учётом basedOn),
    иначе default — кегль основного текста."""
    styles = {}
    if "word/styles.xml" in parts:
        for s in etree.fromstring(parts["word/styles.xml"]).iter(q(W, "style")):
            based, sz = s.find(q(W, "basedOn")), s.find(f"{q(W, 'rPr')}/{q(W, 'sz')}")
            styles[s.get(q(W, "styleId"))] = (based.get(q(W, "val")) if based is not None else None,
                                              int(sz.get(q(W, "val"))) / 2 if sz is not None else None)
    out = []
    for f in formulas:
        count = Counter()
        for r in f.om.iter(q(M, "r")):
            sz = r.find(f"{q(W, 'rPr')}/{q(W, 'sz')}")
            n = sum(len(t.text or "") for t in r.iter(q(M, "t")))
            count[int(sz.get(q(W, "val"))) / 2 if sz is not None else None] += n
        size = count.most_common(1)[0][0] if count else None
        para = next((a for a in f.om.iterancestors(q(W, "p"))), None)
        ps = para.find(f"{q(W, 'pPr')}/{q(W, 'pStyle')}") if para is not None else None
        name, seen = ps.get(q(W, "val")) if ps is not None else None, set()
        while size is None and name in styles and name not in seen:
            seen.add(name)
            name, size = styles[name]
        out.append(size or default)
    return out


def upright(tex, src):
    """Прямые буквы формулы Word (m:sty = p): pandoc их начертание теряет → \\mathrm{…}.
    Буквы TeX и исходной формулы (src — omml_chars) сопоставляются по порядку; если порядок
    не совпал, TeX возвращается без изменений."""
    letters = [(c, sty == "p" and not scr) for c, sty, scr, _ in src if c.isascii() and c.isalpha()]
    out, i, styled, depth = [], 0, [], 0
    for tok in re.findall(r"\\(?:begin|end)\{[^{}]*\}|\\[A-Za-z]+|\\.|[A-Za-z]|[^A-Za-z\\]", tex, re.S):
        if re.fullmatch(r"[A-Za-z]", tok):
            if i >= len(letters) or letters[i][0] != tok:
                return tex
            if letters[i][1] and not styled:
                tok = "\\mathrm{" + tok + "}"
            i += 1
        elif re.fullmatch(r"\\[A-Za-z]+", tok):
            name = tok[1:]
            if "".join(c for c, _ in letters[i:i + len(name)]) == name and name in OPERATORS:
                i += len(name)
        elif tok == "{":
            depth += 1
            if out and re.fullmatch(r"\\(math[a-z]+|text[a-z]*|boldsymbol|operatorname|mbox)", out[-1]):
                styled.append(depth)
        elif tok == "}":
            if styled and styled[-1] == depth:
                styled.pop()
            depth -= 1
        out.append(tok)
    if i != len(letters):
        return tex
    return re.sub(r"(?:\\mathrm\{[A-Za-z]\}){2,}",
                  lambda m: "\\mathrm{" + re.sub(r"\\mathrm\{(.)\}", r"\1", m[0]) + "}", "".join(out))


def doc_font(parts):
    """Шрифт и кегль основного текста: стиль абзаца по умолчанию («Обычный»; его styleId в русском
    Word — «a», «a1»…), иначе docDefaults; None — не найдено."""
    if "word/styles.xml" not in parts:
        return None, None
    st = etree.fromstring(parts["word/styles.xml"])
    font = size = None
    for rpr in (st.find(f"{q(W, 'docDefaults')}/{q(W, 'rPrDefault')}/{q(W, 'rPr')}"),
                _default_style(st, "rPr")):
        if rpr is None:
            continue
        f = rpr.find(q(W, "rFonts"))
        if f is not None and f.get(q(W, "ascii")):
            font = f.get(q(W, "ascii"))
        elif f is not None and f.get(q(W, "asciiTheme")):
            font = theme_font(parts, f.get(q(W, "asciiTheme"))) or font
        s = rpr.find(q(W, "sz"))
        if s is not None and s.get(q(W, "val")):
            size = int(s.get(q(W, "val"))) / 2
    return font, size


def split_styled_runs(om):
    """Прогон рукописных или контурных букв со знаками («𝒟={(») — на два: буквы и остальное.
    Иначе LibreOffice теряет всё, что стоит после таких скобок."""
    for r in list(om.iter(q(M, "r"))):
        scr, ts = r.find(f"{q(M, 'rPr')}/{q(M, 'scr')}"), r.findall(q(M, "t"))
        if scr is None or len(ts) != 1:
            continue
        chunks = re.findall(r"[^\W_]+|[\W_]+", ts[0].text or "")
        if len(chunks) < 2:
            continue
        for chunk in chunks:
            new = copy.deepcopy(r)
            new.tail = None
            new.find(q(M, "t")).text = chunk
            if not chunk[0].isalnum():
                rpr = new.find(q(M, "rPr"))
                rpr.remove(rpr.find(q(M, "scr")))
            r.addprevious(new)
        r.getparent().remove(r)


def formulas_docx(parts, roots, formulas, path):
    """Временный .docx: по одной формуле на абзац (с меткой ⟦k⟧), стили — исходного документа.
    Свойства абзаца берутся у абзаца исходной формулы (стиль и шрифт знака абзаца)."""
    src = roots["word/document.xml"]
    root = etree.Element(src.tag, nsmap=src.nsmap)
    body = etree.SubElement(root, q(W, "body"))
    for k, f in enumerate(formulas):
        p = etree.SubElement(body, q(W, "p"))
        para = next((a for a in f.om.iterancestors(q(W, "p"))), None)
        ppr = para.find(q(W, "pPr")) if para is not None else None
        if ppr is not None:
            new = etree.SubElement(p, q(W, "pPr"))
            for tag in ("pStyle", "rPr"):
                el = ppr.find(q(W, tag))
                if el is not None:
                    new.append(copy.deepcopy(el))
        r = etree.SubElement(p, q(W, "r"))
        etree.SubElement(r, q(W, "t")).text = MARK.format(k) + " "
        om = copy.deepcopy(f.om)
        split_styled_runs(om)
        if f.display:
            mp = etree.SubElement(p, q(M, "oMathPara"))
            mp.append(om)
        else:
            p.append(om)
    out = dict(parts)
    out["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                                              standalone=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in out.items():
            z.writestr(n, data)


def tex_from_pandoc(docx, n):
    """TeX формул временного .docx: формула k — в абзаце с меткой ⟦k⟧; None — pandoc не смог."""
    r = subprocess.run(["pandoc", "-f", "docx", "-t", "json", str(docx)],
                       capture_output=True, encoding="utf-8", check=True)
    doc = json.loads(r.stdout)
    tex = [None] * n

    def inlines(blocks):
        for b in blocks:
            if b["t"] in ("Para", "Plain"):
                yield b["c"]
            elif b["t"] == "Header":  # формула в заголовке
                yield b["c"][2]
            elif b["t"] == "Div":
                yield from inlines(b["c"][1])

    for inl in inlines(doc["blocks"]):
        k = None
        for x in inl:
            if x["t"] == "Str":
                m = re.fullmatch(r"⟦(\d+)⟧", x["c"])
                if m:
                    k = int(m.group(1))
            elif x["t"] == "Math" and k is not None and k < n and tex[k] is None:
                kind, text = x["c"][0]["t"], x["c"][1]
                tex[k] = ("\\displaystyle " if kind == "DisplayMath" else "") + text.strip()
    return tex


def similar(native, src):
    """Доля совпадающих знаков объекта и исходной формулы (проверка порядка объектов)."""
    import difflib
    try:
        chars = mtef_tree.Tree(native[mtef_tree.HDR:]).chars
    except Exception:  # noqa: BLE001 — разбор не удался: проверку пропускаем
        return 1.0
    a = "".join(c for c, *_ in src)
    b = "".join(chr(r.ch) for r, _ in chars)
    if not a and not b:
        return 1.0
    return difflib.SequenceMatcher(None, a, b, autojunk=False).ratio()


def free_index(names, pattern):
    """Первый свободный номер для имён вида pattern.format(n) среди существующих частей."""
    n = 1
    while pattern.format(n) in names:
        n += 1
    return n


def convert(src, out, tex=None, hook=None, font=None, size=None, math_font=render.MATH_FONT,
            drop_update_fields=False, workdir=None, log=print):
    """tex — готовый список TeX формул в порядке документа (иначе — pandoc по OMML);
    hook(k, tex, native, om) → native или None — своя сборка данных формулы (иначе mtef_tree.fix);
    drop_update_fields — убрать w:updateFields: Word не спросит об обновлении полей при открытии."""
    with zipfile.ZipFile(src) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    roots = {p: etree.fromstring(parts[p]) for p in PARTS if p in parts}
    formulas = collect(parts, roots)
    rep = Report(total=len(formulas))
    if not formulas:
        Path(out).write_bytes(Path(src).read_bytes())
        return rep

    dfont, dsize = doc_font(parts)
    font = font or dfont or render.FONT
    sizes = [size] * len(formulas) if size else formula_sizes(parts, formulas, dsize or render.SIZE)
    shape_base = first_shape_id(roots)

    with tempfile.TemporaryDirectory(dir=workdir) as tmp:
        tmp = Path(tmp)
        only = tmp / "formulas.docx"
        formulas_docx(parts, roots, formulas, only)
        if tex is not None:
            if len(tex) != len(formulas):
                raise RuntimeError(f"формул в документе {len(formulas)}, TeX в списке {len(tex)}")
        else:
            tex = [t and upright(t, mtef_tree.omml_chars(f.om))
                   for f, t in zip(formulas, tex_from_pandoc(only, len(formulas)))]
        for f, t in zip(formulas, tex):
            f.tex = t

        log(f"LibreOffice: {len(formulas)} формул → Equation 3.0")
        cfb = CFB(str(libreoffice.to_doc(only, tmp)))
        storages = libreoffice.equation_storages(cfb)
        if len(storages) != len(formulas):
            raise RuntimeError(f"формул {len(formulas)}, объектов Equation 3.0 от LibreOffice {len(storages)}")

        if font != render.FONT and not render.font_ok(font, tmp / "render"):
            log(f"шрифт «{font}» не найден xelatex — картинки шрифтом {render.FONT}")
            font = render.FONT
        log(f"xelatex: картинки формул ({font}, {math_font}, "
            + ", ".join(f"{s:g}" for s in sorted(set(sizes))) + " пт)")
        previews = render.render([f.tex for f in formulas], tmp / "render", font, math_font, sizes)
        lost = render.missing_chars(tmp / "render")
        if lost:
            log("ВНИМАНИЕ: на картинках нет знаков (их нет в шрифтах): " + " ".join(lost))

        names = set(parts)
        n_ole = free_index(names, "word/embeddings/oleObject{}.bin") - 1
        n_img = free_index(names, "word/media/eq{}.png") - 1
        rels = {}
        first_in_part = set()
        objects = {}  # k → run с объектом
        for k, (f, sp, (png, w, h, d)) in enumerate(zip(formulas, storages, previews)):
            if png is None:
                rep.skipped.append((k, "нет TeX" if f.tex is None else "xelatex не набрал TeX"))
                continue
            streams, clsid = olecfb.storage_streams(cfb, sp)
            native = streams["Equation Native"]
            src_chars = mtef_tree.omml_chars(f.om)
            new = hook(k, f.tex, native, f.om) if hook else None
            if new is None:
                new = mtef_tree.fix(native, src_chars)
            if similar(native, src_chars) < 0.5 or any(
                    acc and acc not in mtef_tree.ACCENTS for *_, acc in src_chars):
                rep.mismatched.append(k)
            streams["Equation Native"] = new
            prog_id = libreoffice.ole_class(streams["\x01CompObj"])
            n_ole += 1
            n_img += 1
            ole_name, img_name = f"embeddings/oleObject{n_ole}.bin", f"media/eq{n_img}.png"
            parts["word/" + ole_name] = olecfb.write_cfb(streams, clsid)
            parts["word/" + img_name] = png.read_bytes()
            rn = rels_name(f.part)
            if rn not in rels:
                rels[rn] = (etree.fromstring(parts[rn]) if rn in parts
                            else etree.Element(q(PKG, "Relationships"), nsmap={None: PKG}))
            base = "" if f.part.count("/") == 1 else "../"
            rid_ole, rid_img = f"rIdEqOle{n_ole}", f"rIdEqImg{n_img}"
            etree.SubElement(rels[rn], q(PKG, "Relationship"), Id=rid_ole, Type=REL_OLE, Target=base + ole_name)
            etree.SubElement(rels[rn], q(PKG, "Relationship"), Id=rid_img, Type=REL_IMG, Target=base + img_name)
            objects[k] = ole_run(k, rid_img, rid_ole, w, h, d, prog_id, f.part not in first_in_part, shape_base)
            first_in_part.add(f.part)

        # замена: формула в строке — на месте m:oMath; выделенная — весь m:oMathPara (строки
        # формулы через разрыв строки), абзац только с формулой — по центру
        by_om = {id(f.om): k for k, f in enumerate(formulas)}
        for k, f in enumerate(formulas):
            if k not in objects or f.done:
                continue
            if not f.display:
                f.om.addprevious(objects[k])
                f.om.getparent().remove(f.om)
                f.done = True
                continue
            mp = f.om.getparent()
            members = [by_om[id(om)] for om in mp.iter(q(M, "oMath"))]
            if any(j not in objects for j in members):
                for j in members:
                    if j not in objects:
                        continue
                    rep.skipped.append((j, "в выделенной формуле есть строка, которую не удалось конвертировать"))
                    del objects[j]
                continue
            for i, j in enumerate(members):
                if i:
                    br = etree.Element(q(W, "r"))
                    etree.SubElement(br, q(W, "br"))
                    mp.addprevious(br)
                mp.addprevious(objects[j])
                formulas[j].done = True
            para = mp.getparent()
            mp.getparent().remove(mp)
            if para is not None and para.tag == q(W, "p") and not "".join(para.itertext()).strip():
                align_display(para, mp)
        rep.converted = sum(1 for f in formulas if f.done)

    for part in {f.part for f in formulas if f.done}:  # остальные части — байт в байт как были
        parts[part] = etree.tostring(roots[part], xml_declaration=True, encoding="UTF-8", standalone=True)
    for rn, root in rels.items():
        parts[rn] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    if drop_update_fields and "word/settings.xml" in parts:
        parts["word/settings.xml"] = re.sub(rb"<w:updateFields[^>]*/>", b"", parts["word/settings.xml"])
    ct = etree.fromstring(parts["[Content_Types].xml"])
    have = {e.get("Extension") for e in ct.findall(q(CT, "Default"))}
    for ext, typ in (("bin", "application/vnd.openxmlformats-officedocument.oleObject"),
                     ("png", "image/png")):
        if ext not in have:
            etree.SubElement(ct, q(CT, "Default"), Extension=ext, ContentType=typ)
    parts["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8",
                                                  standalone=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)
    rep.left = sum(len(re.findall(rb"<m:oMath[ >]", parts[p])) for p in PARTS if p in parts)
    rep.skipped.sort()
    return rep
