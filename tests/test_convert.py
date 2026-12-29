"""Тесты docx-mathtype. Интеграционные (LibreOffice, pandoc, xelatex) пропускаются без них."""
import copy
import re
import shutil
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from docx_mathtype import convert, libreoffice, mtef_tree, pandoc
from docx_mathtype.cfb import CFB
from docx_mathtype.convert import align_display, doc_font, first_shape_id, upright
from docx_mathtype.render import decimal_commas, fix_text, normalize, styled_greek

DATA = Path(__file__).with_name("data")
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def has_libreoffice():
    try:
        return bool(libreoffice.soffice())
    except RuntimeError:
        return False


TOOLS = all(shutil.which(t) for t in ("pandoc", "xelatex", "pdftoppm")) and has_libreoffice()
integration = pytest.mark.skipif(not TOOLS, reason="нужны LibreOffice, pandoc, xelatex, pdftoppm")


def test_normalize_environments():
    t = normalize("\\displaystyle \\begin{equation}\n x = 1. \\label{eq:a}\n\\end{equation}")
    assert t == "\\displaystyle \n x = 1."
    t = normalize("\\begin{align}\n a &= 1, \\nonumber \\\\\n b &= 2.\n\\end{align}")
    assert t.startswith("\\begin{aligned}") and t.endswith("\\end{aligned}") and "nonumber" not in t


def test_normalize_keeps_plain_tex():
    for t in ("\\notin A", "\\mathbb{E}(\\xi)", "\\begin{pmatrix} 1 \\\\ 2 \\end{pmatrix}"):
        assert normalize(t) == t


def test_decimal_commas():
    assert decimal_commas("0,9z - 0,75z^{2}") == "0{,}9z - 0{,}75z^{2}"
    assert decimal_commas("0,3{(x - 0,5)}^{2}") == "0{,}3{(x - 0{,}5)}^{2}"
    for t in ("x \\in \\lbrack 0,1\\rbrack", "[0, 1]", "(1,2)", "x_{1,2}",
              "n = 1,2,3", "0{,}5", "C(d,k)", "\\left[ 0,1 \\right]"):
        assert decimal_commas(t) == t


def test_decimal_comma_before_punctuation():
    assert decimal_commas("0,8335,\\ \\ RMSE") == "0{,}8335,\\ \\ RMSE"
    for t in ("n = 1,2,\\ldots", "n = 1,2, 3", "n = 1,2,\\ 3"):
        assert decimal_commas(t) == t


def test_fix_text():
    assert fix_text("X_{d,март\\ldots сентябрь}") == "X_{d,\\text{март}\\ldots \\text{сентябрь}}"
    assert fix_text("0,3\\ т/га") == "0,3\\ \\text{т/га}"
    assert fix_text("\\text{район}(x)") == "\\text{район}(x)"
    assert fix_text("\\text{d∈D}") == "\\text{d}∈\\text{D}"


def test_styled_greek():
    assert styled_greek("\\mathbf{\\theta}^{*} + \\mathbf{x}") == "\\symbfup{\\theta}^{*} + \\mathbf{x}"
    assert styled_greek("\\mathit{\\omega}") == "\\symit{\\omega}"


def src(*runs):
    return [(c, sty, scr, None) for text, sty, scr in runs for c in text]


def test_upright():
    assert upright("\\Delta NDVI_{goal} + x", src(("Δ", "i", None), ("NDVI", "p", None),
                   ("goal", "p", None), ("x", "i", None))) == "\\Delta \\mathrm{NDVI}_{\\mathrm{goal}} + x"
    assert upright("\\min(M,x)", src(("min", "p", None), ("M", "p", None), ("x", "i", None))) \
        == "\\min(\\mathrm{M},x)"
    # уже оформленное и рукописное не трогается; порядок букв не совпал — TeX без изменений
    assert upright("\\mathcal{l}\\text{MSE}", src(("l", "p", "script"), ("MSE", "p", None))) \
        == "\\mathcal{l}\\text{MSE}"
    assert upright("ab", src(("ba", "p", None))) == "ab"


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def test_doc_font_localized_style_id():
    styles = (f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Cambria"/>'
              '<w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>'
              '<w:style w:type="paragraph" w:default="1" w:styleId="a1"><w:rPr>'
              '<w:rFonts w:ascii="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style></w:styles>')
    assert doc_font({"word/styles.xml": styles.encode()}) == ("Times New Roman", 12.0)


def test_soffice_windows_folder(tmp_path, monkeypatch):
    exe = tmp_path / "LibreOffice" / "program" / "soffice.exe"
    exe.parent.mkdir(parents=True)
    exe.write_bytes(b"")
    monkeypatch.delenv("SOFFICE", raising=False)
    monkeypatch.setenv("ProgramFiles", str(tmp_path))
    assert str(exe) in list(libreoffice.candidates())
    monkeypatch.setattr(libreoffice, "candidates", lambda: iter([None, "нет-такой-программы", str(exe)]))
    assert libreoffice.soffice() == str(exe)


def test_first_shape_id():
    v = "urn:schemas-microsoft-com:vml"
    root = etree.fromstring(f'<a xmlns:v="{v}"><v:shape id="_x0000_i1240"/><v:shape id="Рисунок"/></a>')
    assert first_shape_id({"d": root}) == 1241
    assert first_shape_id({}) == 1025


def test_align_display():
    para = etree.fromstring(f'<w:p xmlns:w="{W}"><w:pPr><w:ind w:firstLine="709"/><w:rPr/></w:pPr></w:p>')
    mp = etree.fromstring(f'<m:oMathPara xmlns:m="{M}"/>')
    align_display(para, mp)
    assert [el.tag.split("}")[1] for el in para[0]] == ["ind", "jc", "rPr"]  # порядок схемы
    assert para[0][0].get(f"{{{W}}}firstLine") == "0" and para[0][1].get(f"{{{W}}}val") == "center"
    para = etree.fromstring(f'<w:p xmlns:w="{W}"><w:pPr><w:jc w:val="both"/></w:pPr></w:p>')
    align_display(para, mp)
    assert para[0][0].get(f"{{{W}}}val") == "center"


def script_formula(tmp_path):
    """Документ Word: формула со знаками 𝒟, ℓ и кириллицей в заголовке, кегль знаков 9 пт."""
    omml = tmp_path / "h_omml.docx"
    pandoc.to_docx(DATA / "sample.md", omml)
    z = zipfile.ZipFile(omml)
    parts = {n: z.read(n) for n in z.namelist()}
    run = ('<m:r><m:rPr>{0}<m:sty m:val="{1}"/></m:rPr><w:rPr><w:sz w:val="18"/></w:rPr><m:t>{2}</m:t></m:r>')
    scr = '<m:scr m:val="script"/>'
    body = run.format(scr, "p", "D={(") + run.format("", "i", "x-1)") + run.format("", "i", "}=") + run.format(scr, "p", "l") + \
        run.format("", "p", "+") + run.format("", "i", "март")
    parts["word/document.xml"] = (
        f'<w:document xmlns:w="{W}" xmlns:m="{M}"><w:body><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
        f'<m:oMath>{body}</m:oMath></w:p></w:body></w:document>').encode()
    out = tmp_path / "h.docx"
    with zipfile.ZipFile(out, "w") as o:
        for n, d in parts.items():
            o.writestr(n, d)
    return out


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


@pytest.mark.skipif(not shutil.which("pandoc"), reason="нужен pandoc")
def test_formula_in_figure_caption(tmp_path):
    """Подпись рисунка у pandoc хранится дважды (подпись и описание картинки) — формула одна."""
    png = zipfile.ZipFile(DATA.parent.parent / "examples" / "пример_mt.docx").read("word/media/eq1.png")
    (tmp_path / "p.png").write_bytes(png)
    md = tmp_path / "f.md"
    md.write_text("Текст $a$.\n\n![Кривая $x^2$](p.png)\n\nСтрока ![рис. $y$](p.png) и $b$.\n", encoding="utf-8")
    tex = pandoc.to_docx(md, tmp_path / "f.docx")
    assert tex == ["a", "x^2", "b"]
    assert omml_left(tmp_path / "f.docx") == 3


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
    log = []
    rep = convert(art, tmp_path / "article_mt.docx", log=log.append)
    assert not any("ВНИМАНИЕ" in x for x in log)  # на картинках есть все знаки, в том числе θ
    assert (rep.total, rep.converted, rep.left, rep.skipped) == (10, 10, 0, [])
    doc = zipfile.ZipFile(tmp_path / "article_mt.docx").read("word/document.xml")
    assert doc.count(b"<w:br/>") >= 1


@integration
def test_script_cyrillic_heading(tmp_path):
    log = []
    rep = convert(script_formula(tmp_path), tmp_path / "h_mt.docx", log=log.append)
    assert (rep.converted, rep.left, rep.skipped) == (2, 0, [])  # вторая — в сноске образца
    assert not any("ВНИМАНИЕ" in x for x in log) and any(" 9, " in x for x in log)
    chars = {r.ch: r.face for _, native in objects(tmp_path / "h_mt.docx")
             for r, _ in mtef_tree.Tree(native[mtef_tree.HDR:]).chars}
    assert chars[mtef_tree.SCRIPT_BASE + 3] == -mtef_tree.FONT_SCRIPT[0]  # 𝒟
    assert chars[0x2113] == 11                                            # ℓ — MT Extra
    assert all(chars[ord(c)] == 1 for c in "март")
    assert chars[ord("x")] == 3 and 0x2212 in chars and ord("-") not in chars  # после 𝒟={( не потеряно


@integration
def test_dot_function_norm(tmp_path):
    """Точка над буквой, невидимый знак применения функции, норма ‖x‖."""
    omml = script_formula(tmp_path)
    z = zipfile.ZipFile(omml)
    parts = {n: z.read(n) for n in z.namelist()}
    r = "<m:r><m:t>%s</m:t></m:r>"
    parts["word/document.xml"] = (
        f'<w:document xmlns:w="{W}" xmlns:m="{M}"><w:body><w:p><m:oMath><m:acc><m:accPr><m:chr m:val="\u0307"/>'
        f'</m:accPr><m:e>{r % "ω"}</m:e></m:acc>{r % "=sin\u2061x+‖y‖"}</m:oMath></w:p></w:body></w:document>').encode()
    parts.pop("word/footnotes.xml", None)
    with zipfile.ZipFile(tmp_path / "f.docx", "w") as o:
        for n, d in parts.items():
            o.writestr(n, d)
    rep = convert(tmp_path / "f.docx", tmp_path / "f_mt.docx", log=lambda s: None)
    assert (rep.converted, rep.mismatched) == (1, [])
    (_, native), = objects(tmp_path / "f_mt.docx")
    recs = [r for r, _ in mtef_tree.Tree(native[mtef_tree.HDR:]).chars]
    assert next(r for r in recs if r.ch == ord("ω")).kids[0].head[0] == 2
    assert not any(r.ch in mtef_tree.INVISIBLE for r in recs)
    assert [r.face for r in recs if r.ch == 0x2225] == [11, 11]
