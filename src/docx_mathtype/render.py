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


# число с одной запятой между цифрами: 0,5 · 12,75
# (запятая сразу после числа — знак препинания, если дальше не продолжается перечисление)
NUM_COMMA = re.compile(r"(?<![\d,])(\d+),(\d+)(?!\d|,(?:\s|\\ )*(?:\d|\\[lc]?dots))")
# пара чисел в скобках или в индексе — не десятичная дробь: [0,1] · (1,2) · x_{1,2}
OPEN = re.compile(r"(\[|\(|\\lbrack|\\left[\[(]|[_^]\{)\s*$")
CLOSE = re.compile(r"^\s*(\]|\)|\\rbrack|\\right[\])]|\})")


def decimal_commas(tex):
    """Десятичная запятая: 0,5 → 0{,}5, иначе TeX ставит после запятой пробел («0, 5»).
    Не трогает пары в скобках ([0,1], (1,2)), индексы (x_{1,2}) и перечисления (1,2,3)."""
    def sub(mo):
        if OPEN.search(tex[:mo.start()]) and CLOSE.search(tex[mo.end():]):
            return mo.group(0)
        return mo.group(1) + "{,}" + mo.group(2)
    return NUM_COMMA.sub(sub, tex)


CYR = re.compile(r"[А-Яа-яЁё]+(?:[/-][А-Яа-яЁё]+)*")
TEXT_GROUP = re.compile(r"\\(?:text|textit|textbf|textrm|mbox)\{[^{}]*\}")
# знаки, которых нет в текстовых шрифтах, внутри \text{…} — в математический режим
TEXT_SYMBOL = re.compile(r"[∀∃∈∉∑∏∫√∞∝≈≠≤≥≪≫⊂⊆∪∩∅∇∂→←↔⇒⇔‖∥⟨⟩⌊⌋⌈⌉×÷±·⋅−<>=+]|(?<![A-Za-zА-Яа-яЁё]{2})(?<![А-Яа-яЁё])-(?![A-Za-zА-Яа-яЁё]{2}|[А-Яа-яЁё])")


def fix_text(tex):
    """Кириллица вне \\text{…} → \\text{…} (в математическом шрифте её нет); математические
    знаки внутри \\text{…} (обычный текст в формуле Word) → наружу."""
    out, pos = [], 0
    for mo in TEXT_GROUP.finditer(tex):
        out.append(CYR.sub(lambda c: "\\text{" + c[0] + "}", tex[pos:mo.start()]))
        out.append(TEXT_SYMBOL.sub(lambda c: "}" + c[0] + mo[0][:mo[0].index("{") + 1], mo[0]))
        pos = mo.end()
    out.append(CYR.sub(lambda c: "\\text{" + c[0] + "}", tex[pos:]))
    return "".join(out)


# греческие и другие знаки-команды в \\mathbf{…}, \\mathit{…}: в текстовом шрифте их нет
STYLED_COMMAND = re.compile(r"\\math(bf|it)\{([^{}]*(?:\\[A-Za-z]|[Α-Ωα-ω])[^{}]*)\}")


def styled_greek(tex):
    """\\mathbf{\\theta} (так pandoc записывает полужирную θ из Word) → \\symbfup{\\theta}:
    знак берётся из математического шрифта."""
    return STYLED_COMMAND.sub(
        lambda m: ("\\symbfup{" if m[1] == "bf" else "\\symit{") + m[2] + "}", tex)


def _source(tex_list, font, math_font, sizes):
    pre = (PREAMBLE.replace("@FONT@", font).replace("@MATHFONT@", math_font)
           .replace("@PAD2@", _fmt(2 * PAD)).replace("@PAD@", _fmt(PAD))
           .replace("@SIZE@", _fmt(sizes[0])).replace("@LEAD@", _fmt(round(sizes[0] * 1.2))))
    body, cur = [], sizes[0]
    for t, size in zip(tex_list, sizes):
        if size != cur:
            body.append("\\fontsize{%s}{%s}\\selectfont" % (_fmt(size), _fmt(round(size * 1.2))))
            cur = size
        display = t.startswith("\\displaystyle ")
        t = styled_greek(fix_text(decimal_commas(normalize(t))))
        body.append("\\formula{$%s%s$}" % ("" if display else "\\textstyle ", t))
    return pre + "\n".join(body) + "\n\\end{document}\n"


def _run(tex_list, work, font, math_font, sizes, name="eqs"):
    """Набрать формулы одним файлом: [(png, w, h, d)] или None, если xelatex упал."""
    src = work / f"{name}.tex"
    src.write_text(_source(tex_list, font, math_font, sizes), encoding="utf-8")
    r = subprocess.run(["xelatex", "-interaction=nonstopmode", "-halt-on-error", src.name],
                       cwd=work, capture_output=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        return None
    dims = [tuple(map(pt, line.split(",")))
            for line in (work / f"{name}.dims").read_text(encoding="utf-8").splitlines()]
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
                       cwd=work, capture_output=True, encoding="utf-8", errors="replace")
    return r.returncode == 0


def missing_chars(work: Path):
    """Знаки, которых не нашлось в шрифтах (на картинке их нет), — по журналам xelatex."""
    out = set()
    for log in Path(work).glob("eq*.log"):
        text = log.read_text(encoding="utf-8", errors="replace").replace("\n", "")
        out |= set(re.findall(r"Missing character: There is no (\S)", text))
    return sorted(out)


def render(tex_list, work: Path, font=FONT, math_font=MATH_FONT, size=SIZE):
    """tex_list — TeX формул; None — формулы без TeX (картинки не будет).
    size — кегль: число или список по формулам."""
    sizes = list(size) if isinstance(size, (list, tuple)) else [size] * len(tex_list)
    work = Path(work)
    work.mkdir(parents=True, exist_ok=True)
    out = [(None, 0.0, 0.0, 0.0)] * len(tex_list)
    todo = [(k, t) for k, t in enumerate(tex_list) if t is not None]
    if not todo:
        return out
    res = _run([t for _, t in todo], work, font, math_font, [sizes[k] for k, _ in todo])
    if res is not None:
        for (k, _), r in zip(todo, res):
            out[k] = r
        return out
    # какая-то формула не набирается — по одной, чтобы найти её и набрать остальные
    for k, t in todo:
        res = _run([t], work, font, math_font, [sizes[k]], name=f"eq{k:04d}")
        if res is not None:
            out[k] = res[0]
    return out
