"""Входы Markdown и LaTeX: pandoc → .docx с формулами Word (OMML) + TeX тех же формул.

Pandoc переводит формулы TeX в формулы Word. Lua-фильтр collect.lua (последним в цепочке)
записывает TeX формул в порядке документа: по нему рисуются картинки — точнее, чем по TeX,
восстановленному из OMML. Если число формул в .docx не совпадёт со списком (например, свой
фильтр пользователя превратил формулу во что-то другое), список не используется.

  to_docx(src, out, fmt=None, reference_doc=None, extra=()) → список TeX
"""
import json
import subprocess
import tempfile
from pathlib import Path

COLLECT = Path(__file__).with_name("collect.lua")
FORMATS = {".md": "markdown", ".markdown": "markdown", ".tex": "latex", ".latex": "latex"}


def to_docx(src, out, fmt=None, reference_doc=None, extra=()):
    src = Path(src).resolve()
    fmt = fmt or FORMATS.get(src.suffix.lower())
    if not fmt:
        raise ValueError(f"{src.name}: неизвестный формат (ожидается .md или .tex)")
    with tempfile.TemporaryDirectory() as tmp:
        lst = Path(tmp) / "tex.json"
        cmd = ["pandoc", "-f", fmt, str(src), "-o", str(Path(out).resolve()),
               "--resource-path", str(src.parent), *extra,
               "--lua-filter", str(COLLECT), "-M", f"docx-mathtype-collect={lst}"]
        if reference_doc:
            cmd += ["--reference-doc", str(Path(reference_doc).resolve())]
        subprocess.run(cmd, check=True, cwd=src.parent)
        return json.loads(lst.read_text(encoding="utf-8")) if lst.is_file() else None
