"""Командная строка:

  python -m docx_mathtype статья.docx              → статья_mt.docx
  python -m docx_mathtype статья.tex  -o статья.docx [--reference-doc образец.docx]
  python -m docx_mathtype заметки.md  --pandoc-arg=--toc
  python -m docx_mathtype документ.docx --tex формулы.json --hook свои_формулы.py --size 14

Вход .docx — формулы Word (OMML) заменяются объектами Equation 3.0; остальное не меняется.
Вход .md или .tex сначала переводится pandoc в .docx с формулами Word.
"""
import argparse
import importlib.util
import json
import sys
import tempfile
from pathlib import Path

from . import pandoc, render
from .convert import convert


def load_hook(path):
    spec = importlib.util.spec_from_file_location("docx_mathtype_hook", path)
    mod = importlib.util.module_from_spec(spec)
    sys.path.insert(0, str(Path(path).resolve().parent))
    spec.loader.exec_module(mod)
    return mod.hook


def main(argv=None):
    ap = argparse.ArgumentParser(prog="docx_mathtype",
                                 description="Формулы Word → объекты Equation 3.0 (MathType)")
    ap.add_argument("input", help=".docx, .md или .tex")
    ap.add_argument("-o", "--output", help="итоговый .docx (по умолчанию <имя>_mt.docx)")
    ap.add_argument("--tex", help="JSON-список TeX формул в порядке документа (для картинок)")
    ap.add_argument("--hook", help="файл .py с функцией hook(k, tex, native, om) → данные формулы или None")
    ap.add_argument("--font", help="шрифт текста на картинках (по умолчанию — из стиля Normal)")
    ap.add_argument("--math-font", default=render.MATH_FONT, help="математический шрифт (STIX Two Math)")
    ap.add_argument("--size", type=float, help="кегль, пт (по умолчанию — из стиля Normal)")
    ap.add_argument("--reference-doc", help="образец стилей для pandoc (вход .md/.tex)")
    ap.add_argument("--pandoc-arg", action="append", default=[], help="доп. аргумент pandoc (повторяемый)")
    ap.add_argument("--keep-omml", help="сохранить промежуточный .docx с формулами Word (вход .md/.tex)")
    a = ap.parse_args(argv)
    for stream in (sys.stdout, sys.stderr):  # знак, которого нет в кодировке консоли, — не ошибка
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")

    src = Path(a.input)
    out = Path(a.output) if a.output else src.with_name(src.stem + "_mt.docx")
    tex = json.loads(Path(a.tex).read_text(encoding="utf-8")) if a.tex else None
    hook = load_hook(a.hook) if a.hook else None
    log = lambda s: print(s, file=sys.stderr)  # noqa: E731

    with tempfile.TemporaryDirectory() as tmp:
        if src.suffix.lower() == ".docx":
            docx = src
        else:
            docx = Path(a.keep_omml) if a.keep_omml else Path(tmp) / (src.stem + "_omml.docx")
            log(f"pandoc: {src.name} → .docx с формулами Word")
            listed = pandoc.to_docx(src, docx, reference_doc=a.reference_doc, extra=a.pandoc_arg)
            if tex is None:
                tex = listed
        try:
            rep = convert(docx, out, tex=tex, hook=hook, font=a.font, size=a.size,
                          math_font=a.math_font, log=log)
        except RuntimeError as e:
            if tex is not None and "TeX в списке" in str(e) and not a.tex:
                log(f"{e}; TeX беру из формул Word (pandoc)")
                rep = convert(docx, out, tex=None, hook=hook, font=a.font, size=a.size,
                              math_font=a.math_font, log=log)
            else:
                raise
    print(f"{out}: {rep}")
    return 0 if not rep.skipped and not rep.left else 1


if __name__ == "__main__":
    sys.exit(main())
