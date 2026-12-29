"""LibreOffice: формулы Word (OMML) → объекты Equation 3.0 в .doc.

LibreOffice при сохранении в формат Word 97 записывает каждую формулу объектом Equation 3.0
(их открывает MathType). Из такого .doc берутся только данные формул; сам .doc в дело не идёт:
его таблицы Word для Windows считает повреждёнными, а картинки формул теряют полужирный шрифт.

  to_doc(docx, outdir) → .doc
  equation_storages(cfb) → пути хранилищ объектов в порядке формул документа
  ole_class(compobj) → ProgID объекта («Equation.3»)
"""
import os
import shutil
import struct
import subprocess
from pathlib import Path


def candidates():
    """Где искать LibreOffice: SOFFICE, PATH, обычные папки установки macOS и Windows."""
    yield os.environ.get("SOFFICE")
    yield from ("soffice", "libreoffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice")
    for var in ("ProgramFiles", "ProgramW6432", "ProgramFiles(x86)"):
        if os.environ.get(var):
            yield str(Path(os.environ[var]) / "LibreOffice" / "program" / "soffice.exe")


def soffice():
    for name in candidates():
        if name and (shutil.which(name) or Path(name).is_file()):
            return shutil.which(name) or name
    raise RuntimeError("не найден LibreOffice (soffice); путь можно задать переменной SOFFICE")


def to_doc(docx: Path, outdir: Path) -> Path:
    """Отдельный профиль LibreOffice: не мешает открытому LibreOffice пользователя."""
    profile = Path(outdir) / "lo-profile"
    subprocess.run([soffice(), f"-env:UserInstallation={profile.resolve().as_uri()}", "--headless",
                    "--convert-to", "doc:MS Word 97", "--outdir", str(outdir), str(docx)],
                   check=True, capture_output=True)
    out = Path(outdir) / (Path(docx).stem + ".doc")
    if not out.is_file():
        raise RuntimeError(f"LibreOffice не создал {out.name}")
    return out


def equation_storages(cfb):
    """Хранилища ObjectPool/_N с потоком Equation Native. LibreOffice записывает объекты
    от последней формулы к первой, поэтому порядок документа — обратный по имени."""
    pool = cfb.find("ObjectPool")
    names = []
    for o in cfb.children(pool):
        kids = [cfb.dirs[i]["name"] for i in cfb.children(o)]
        if "Equation Native" in kids:
            names.append(f"ObjectPool/{cfb.dirs[o]['name']}")
    return sorted(names, reverse=True)


def _lpstr(b, o):
    """Строка с длиной (CompObj): возвращает (строка, новое смещение)."""
    n, = struct.unpack_from("<I", b, o)
    return b[o + 4:o + 4 + n].split(b"\0")[0].decode("latin-1"), o + 4 + n


def ole_class(compobj: bytes) -> str:
    """ProgID объекта из потока \\x01CompObj (MS-OLEDS 2.3.8)."""
    _, o = _lpstr(compobj, 28)                      # AnsiUserType
    marker, = struct.unpack_from("<I", compobj, o)  # AnsiClipboardFormat
    if marker in (0xFFFFFFFF, 0xFFFFFFFE):
        o += 8
    elif marker == 0:
        o += 4
    else:
        _, o = _lpstr(compobj, o)
    prog, _ = _lpstr(compobj, o)
    return prog
