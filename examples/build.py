"""Пример для проверки в Word и MathType: пример.md → пример_mt.docx.

Markdown → pandoc → .docx с формулами Word; первой выделенной формуле добавляется вторая строка
(так выглядит многострочная формула, набранная в Word); затем формулы → Equation 3.0.

  python examples/build.py      (из корня репозитория; нужны LibreOffice, pandoc, xelatex)
"""
import copy
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "src"))
from docx_mathtype import convert, pandoc  # noqa: E402

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

with tempfile.TemporaryDirectory() as tmp:
    omml = Path(tmp) / "omml.docx"
    pandoc.to_docx(HERE / "пример.md", omml)
    z = zipfile.ZipFile(omml)
    parts = {n: z.read(n) for n in z.namelist()}
    root = etree.fromstring(parts["word/document.xml"])
    mp = next(root.iter(f"{{{M}}}oMathPara"))
    mp.append(copy.deepcopy(mp.find(f"{{{M}}}oMath")))
    parts["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                                                standalone=True)
    word = Path(tmp) / "word.docx"
    with zipfile.ZipFile(word, "w", zipfile.ZIP_DEFLATED) as o:
        for n, d in parts.items():
            o.writestr(n, d)
    # TeX — из формул Word (pandoc), как для настоящего документа Word
    print(convert(word, HERE / "пример_mt.docx", drop_update_fields=True))
