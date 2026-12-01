"""Тесты docx-mathtype. Интеграционные (LibreOffice, pandoc, xelatex) пропускаются без них."""
import copy
import re
import shutil
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from docx_mathtype import convert, mtef_tree, pandoc
from docx_mathtype.cfb import CFB
from docx_mathtype.render import normalize

DATA = Path(__file__).with_name("data")
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
TOOLS = all(shutil.which(t) for t in ("pandoc", "xelatex", "pdftoppm")) and (
    shutil.which("soffice") or Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").is_file())
integration = pytest.mark.skipif(not TOOLS, reason="нужны LibreOffice, pandoc, xelatex, pdftoppm")


def test_normalize_environments():
    t = normalize("\\displaystyle \\begin{equation}\n x = 1. \\label{eq:a}\n\\end{equation}")
    assert t == "\\displaystyle \n x = 1."
    t = normalize("\\begin{align}\n a &= 1, \\nonumber \\\\\n b &= 2.\n\\end{align}")
    assert t.startswith("\\begin{aligned}") and t.endswith("\\end{aligned}") and "nonumber" not in t


def test_normalize_keeps_plain_tex():
    for t in ("\\notin A", "\\mathbb{E}(\\xi)", "\\begin{pmatrix} 1 \\\\ 2 \\end{pmatrix}"):
        assert normalize(t) == t


def objects(docx):
    """(часть, данные Equation Native) всех объектов формул .docx."""
    z = zipfile.ZipFile(docx)
    out = []
    for n in sorted(z.namelist()):
        if n.startswith("word/embeddings/oleObject"):
            p = Path(docx).with_suffix(f".{Path(n).stem}.bin")
            p.write_bytes(z.read(n))
            out.append((n, CFB(str(p)).read("Equation Native")))
            p.unlink()
    return out


def omml_left(docx):
    z = zipfile.ZipFile(docx)
    return sum(len(re.findall(rb"<m:oMath[ >]", z.read(p)))
               for p in ("word/document.xml", "word/footnotes.xml") if p in z.namelist())


@integration
def test_markdown(tmp_path):
    omml = tmp_path / "md_omml.docx"
    tex = pandoc.to_docx(DATA / "sample.md", omml)
    assert len(tex) == 9
    rep = convert(omml, tmp_path / "md.docx", tex=tex, log=lambda s: None)
    assert (rep.total, rep.converted, rep.left, rep.skipped) == (9, 9, 0, [])
    objs = objects(tmp_path / "md.docx")
    assert len(objs) == 9
    for _, native in objs:  # данные разбираются и снова записываются без потерь
        tree = mtef_tree.Tree(native[mtef_tree.HDR:])
        assert mtef_tree.with_header(native, tree.tobytes()) == native
    # формула в сноске: связь объекта — в связях сносок
    z = zipfile.ZipFile(tmp_path / "md.docx")
    assert b"oleObject" in z.read("word/_rels/footnotes.xml.rels")
    assert omml_left(tmp_path / "md.docx") == 0


@integration
def test_latex(tmp_path):
    omml = tmp_path / "tex_omml.docx"
    tex = pandoc.to_docx(DATA / "sample.tex", omml)
    rep = convert(omml, tmp_path / "tex.docx", tex=tex, log=lambda s: None)
    assert (rep.total, rep.converted, rep.left, rep.skipped) == (5, 5, 0, [])
    # система уравнений: знаков «&» в данных нет
    for _, native in objects(tmp_path / "tex.docx"):
        chars = "".join(chr(r.ch) for r, _ in mtef_tree.Tree(native[mtef_tree.HDR:]).chars)
        assert "&" not in chars


@integration
def test_word_two_line_display_tex_from_pandoc(tmp_path):
    """Документ Word без готового TeX; выделенная формула из двух строк."""
    omml = tmp_path / "omml.docx"
    pandoc.to_docx(DATA / "sample.md", omml)
    z = zipfile.ZipFile(omml)
    parts = {n: z.read(n) for n in z.namelist()}
    root = etree.fromstring(parts["word/document.xml"])
    mp = next(root.iter(f"{{{M}}}oMathPara"))
    mp.append(copy.deepcopy(mp.find(f"{{{M}}}oMath")))
    parts["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    art = tmp_path / "article.docx"
    with zipfile.ZipFile(art, "w") as o:
        for n, d in parts.items():
            o.writestr(n, d)
    rep = convert(art, tmp_path / "article_mt.docx", log=lambda s: None)
    assert (rep.total, rep.converted, rep.left, rep.skipped) == (10, 10, 0, [])
    doc = zipfile.ZipFile(tmp_path / "article_mt.docx").read("word/document.xml")
    assert doc.count(b"<w:br/>") >= 1
