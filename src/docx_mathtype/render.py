"""Картинки формул для объектов Equation 3.0: TeX → PNG и размеры.

Объект формулы в Word показывает сохранённую картинку; картинки, которые рисует LibreOffice,
теряют полужирный и прямой шрифт. Здесь каждая формула набирается xelatex на отдельной
странице точно по своим размерам (без пакетов preview/standalone) шрифтом и кеглем документа.
Глубина (часть ниже базовой линии) нужна, чтобы формула в строке стояла на базовой линии текста.

  render(tex_list, workdir, font=…, math_font=…, size=…) → [(png | None, ширина, высота, глубина), …]

Формулы набираются одним запуском xelatex. Если он падает, каждая формула набирается отдельно:
у формул, которые набрать не удалось, вместо картинки None (вызывающий решает, что делать).
"""
import re
import subprocess
from pathlib import Path

DPI = 600
PAD = 0.5  # pt по краям, чтобы сглаживание не обрезалось

FONT = "Times New Roman"
MATH_FONT = "STIX Two Math"
SIZE = 14.0

PREAMBLE = r"""\documentclass{article}
\usepackage{amsmath}
\usepackage{fontspec}
\usepackage{unicode-math}
\setmainfont{@FONT@}
\setmathfont{@MATHFONT@}
\renewcommand{\boldsymbol}[1]{\symbfup{#1}}
\pagestyle{empty}
\hoffset=-1in \voffset=-1in
\newwrite\dims
\immediate\openout\dims=\jobname.dims
\newcommand{\formula}[1]{%
  \setbox0=\hbox{\kern@PAD@pt#1\kern@PAD@pt}%
  \immediate\write\dims{\the\wd0,\the\ht0,\the\dp0}%
  \pdfpagewidth=\wd0 \pdfpageheight=\dimexpr\ht0+\dp0+@PAD2@pt\relax
  \shipout\vbox{\kern@PAD@pt\box0}}
\begin{document}
\fontsize{@SIZE@}{@LEAD@}\selectfont
"""


def pt(s):
    return float(s.strip().replace("pt", ""))


def _fmt(x):
    return f"{x:g}"


# окружения LaTeX, которые pandoc оставляет в TeX выделенной формулы: внутри $…$ их нет —
# заменяются аналогами для математического режима; метки и отказ от номера убираются
ENVS = {"equation": None, "equation*": None, "displaymath": None,
        "align": "aligned", "align*": "aligned", "flalign": "aligned", "flalign*": "aligned",
        "eqnarray": "aligned", "eqnarray*": "aligned",
        "gather": "gathered", "gather*": "gathered", "multline": "gathered", "multline*": "gathered"}


LATEX_ONLY = re.compile(r"\\(label|tag\*?)\{[^{}]*\}|\\(nonumber|notag)(?![A-Za-z])|\\(begin|end)\{("
                        + "|".join(re.escape(e) for e in ENVS) + r")\}")


def normalize(tex):
    """TeX выделенной формулы из LaTeX-документа → набираемый внутри $…$.
    Формулу без окружений, меток и \\nonumber возвращает без изменений."""
    if not LATEX_ONLY.search(tex):
        return tex
    t = re.sub(r"\\(label|tag\*?)\{[^{}]*\}|\\(nonumber|notag)(?![A-Za-z])", "", tex)
    for env, repl in ENVS.items():
        e = re.escape(env)
        t = re.sub(r"\\begin\{" + e + r"\}", "" if repl is None else r"\\begin{" + repl + "}", t)
        t = re.sub(r"\\end\{" + e + r"\}", "" if repl is None else r"\\end{" + repl + "}", t)
    return t.strip()


def _source(tex_list, font, math_font, size):
    pre = (PREAMBLE.replace("@FONT@", font).replace("@MATHFONT@", math_font)
           .replace("@PAD2@", _fmt(2 * PAD)).replace("@PAD@", _fmt(PAD))
           .replace("@SIZE@", _fmt(size)).replace("@LEAD@", _fmt(round(size * 1.2))))
    body = []
    for t in tex_list:
        display = t.startswith("\\displaystyle ")
        t = normalize(t)
        body.append("\\formula{$%s%s$}" % ("" if display else "\\textstyle ", t))
    return pre + "\n".join(body) + "\n\\end{document}\n"


def _run(tex_list, work, font, math_font, size, name="eqs"):
    """Набрать формулы одним файлом: [(png, w, h, d)] или None, если xelatex упал."""
    src = work / f"{name}.tex"
    src.write_text(_source(tex_list, font, math_font, size), encoding="utf-8")
    r = subprocess.run(["xelatex", "-interaction=nonstopmode", "-halt-on-error", src.name],
                       cwd=work, capture_output=True, text=True)
    if r.returncode != 0:
        return None
    dims = [tuple(map(pt, line.split(",")))
            for line in (work / f"{name}.dims").read_text().splitlines()]
    if len(dims) != len(tex_list):
        raise RuntimeError(f"render: формул {len(tex_list)}, размеров {len(dims)}")
    for old in work.glob(f"{name}-*.png"):
        old.unlink()
    subprocess.run(["pdftoppm", "-r", str(DPI), "-png", f"{name}.pdf", name], cwd=work, check=True)
    pngs = sorted(work.glob(f"{name}-*.png"))
    if len(pngs) != len(tex_list):
        raise RuntimeError(f"render: формул {len(tex_list)}, картинок {len(pngs)}")
    # по краям добавлено PAD; высота страницы = высота + глубина + 2·PAD
    return [(p, w, h + PAD, d + PAD) for p, (w, h, d) in zip(pngs, dims)]


def font_ok(font, work: Path):
    """Есть ли шрифт у xelatex (шрифт документа Word может быть не установлен: Aptos, Calibri)."""
    work = Path(work)
    work.mkdir(parents=True, exist_ok=True)
    src = work / "fontcheck.tex"
    src.write_text("\\documentclass{article}\\usepackage{fontspec}\\setmainfont{%s}"
                   "\\begin{document}x\\end{document}\n" % font, encoding="utf-8")
    r = subprocess.run(["xelatex", "-interaction=nonstopmode", "-halt-on-error", src.name],
                       cwd=work, capture_output=True, text=True)
    return r.returncode == 0


def render(tex_list, work: Path, font=FONT, math_font=MATH_FONT, size=SIZE):
    """tex_list — TeX формул; None — формулы без TeX (картинки не будет)."""
    work = Path(work)
    work.mkdir(parents=True, exist_ok=True)
    out = [(None, 0.0, 0.0, 0.0)] * len(tex_list)
    todo = [(k, t) for k, t in enumerate(tex_list) if t is not None]
    if not todo:
        return out
    res = _run([t for _, t in todo], work, font, math_font, size)
    if res is not None:
        for (k, _), r in zip(todo, res):
            out[k] = r
        return out
    # какая-то формула не набирается — по одной, чтобы найти её и набрать остальные
    for k, t in todo:
        res = _run([t], work, font, math_font, size, name=f"eq{k:04d}")
        if res is not None:
            out[k] = res[0]
    return out
