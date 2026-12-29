"""Одна конвертация в отдельном процессе: python job.py вход.docx выход.docx отчёт.json

Отдельный процесс нужен, чтобы app.py мог прервать зависшую конвертацию вместе с LibreOffice
и xelatex, а сбой на испорченном файле не задел сам сервис.
"""
import json
import os
import sys
import zipfile
from pathlib import Path

MAX_UNPACKED = 150 * 2**20  # всего после распаковки: защита от «zip-бомб»
MAX_PARTS = 5000


class BadFile(Exception):
    """Файл не подходит; текст показывается пользователю."""


def check(path):
    try:
        with zipfile.ZipFile(path) as z:
            items = z.infolist()
            names = {i.filename for i in items}
            if "word/document.xml" not in names or "[Content_Types].xml" not in names:
                raise BadFile("Это не документ Word (.docx).")
            if len(items) > MAX_PARTS or sum(i.file_size for i in items) > MAX_UNPACKED:
                raise BadFile("Документ слишком большой после распаковки.")
            for i in items:
                if i.flag_bits & 1:
                    raise BadFile("Документ зашифрован.")
                # в .docx объявлений DTD не бывает (запрещены стандартом OPC), а через них
                # можно читать файлы сервера и исчерпать память
                if i.filename.lower().endswith((".xml", ".rels")):
                    data = z.read(i).replace(b"\0", b"")  # \0 — UTF-16
                    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
                        raise BadFile("В документе недопустимая разметка XML (DTD).")
    except (zipfile.BadZipFile, NotImplementedError, EOFError):
        raise BadFile("Файл повреждён, защищён паролем или это не .docx. Файл .doc сначала "
                      "сохраните в Word как .docx.") from None


def main(src, out, report):
    try:  # при нехватке памяти ядро должно остановить конвертацию, а не сервис
        Path("/proc/self/oom_score_adj").write_text("500")
    except OSError:
        pass
    log = []
    try:
        check(src)
        from docx_mathtype import convert
        rep = convert(src, out, font=os.environ.get("FONT") or "Times New Roman", log=log.append)
        res = {"total": rep.total, "converted": rep.converted, "left": rep.left,
               "skipped": [[k + 1, why] for k, why in rep.skipped],
               "mismatched": [k + 1 for k in rep.mismatched],
               "warnings": [s for s in log if s.startswith("ВНИМАНИЕ")]}
    except BadFile as e:
        res = {"error": str(e)}
    Path(report).write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main(*sys.argv[1:])
