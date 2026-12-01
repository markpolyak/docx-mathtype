"""Запись OLE Compound File (MS-CFB, версия 3) — контейнер объекта формулы для .docx.

Объект Equation 3.0 в .docx лежит в word/embeddings/oleObjectN.bin: корневое хранилище
с классом Equation.3 и потоками \\x01Ole, \\x01CompObj, Equation Native (и \\x03ObjInfo).
Потоки берутся из .doc, который сделал LibreOffice; Equation Native можно заменить
(данные формулы другой длины — то, чего не умеет запись поверх потока в cfb.py).

  write_cfb(streams: dict[name → bytes], clsid: bytes) → bytes
  storage_streams(cfb, path) → (streams, clsid)  — потоки и класс хранилища из .doc
"""
import struct

SECTOR, MINI, CUTOFF = 512, 64, 4096
FREE, ENDCHAIN, FATSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF


def _key(name):
    # порядок имён в дереве каталога: сначала по длине, затем без учёта регистра
    return (len(name), name.upper())


def _tree(idx_sorted):
    """Сбалансированное двоичное дерево: (корень, {индекс: (левый, правый)})."""
    links = {}

    def build(items):
        if not items:
            return NOSTREAM
        m = len(items) // 2
        left, right = build(items[:m]), build(items[m + 1:])
        links[items[m]] = (left, right)
        return items[m]

    return build(idx_sorted), links


def _dir_entry(name, typ, left, right, child, clsid, start, size):
    e = bytearray(128)
    n = (name + "\0").encode("utf-16le")
    e[:len(n)] = n
    struct.pack_into("<HBB", e, 64, len(n), typ, 1)  # 1 — «чёрный» узел
    struct.pack_into("<III", e, 68, left, right, child)
    e[80:96] = clsid
    struct.pack_into("<IQ", e, 116, start, size)
    return bytes(e)


def write_cfb(streams, clsid=bytes(16)):
    names = sorted(streams, key=_key)
    # мини-поток: потоки короче CUTOFF, по 64 байта
    mini, minifat, mstart = bytearray(), [], {}
    big = []
    for nm in names:
        data = streams[nm]
        if len(data) < CUTOFF:
            n = max(1, -(-len(data) // MINI)) if data else 0
            mstart[nm] = len(mini) // MINI if n else ENDCHAIN
            for k in range(n):
                minifat.append(len(minifat) + 1 if k < n - 1 else ENDCHAIN)
            mini += data.ljust(n * MINI, b"\0")
        else:
            big.append(nm)

    def nsec(nbytes):
        return -(-nbytes // SECTOR)

    ndir = nsec(128 * (len(names) + 1))
    nminifat = nsec(4 * len(minifat))
    nmini = nsec(len(mini))
    nbig = {nm: nsec(len(streams[nm])) for nm in big}
    data_secs = ndir + nminifat + nmini + sum(nbig.values())
    nfat = 1
    while nfat * SECTOR // 4 < nfat + data_secs:
        nfat += 1
    if nfat > 109:
        raise ValueError("olecfb: файл слишком большой для заголовка без DIFAT")

    fat = [FATSECT] * nfat
    def chain(n):
        start = len(fat)
        for k in range(n):
            fat.append(start + k + 1 if k < n - 1 else ENDCHAIN)
        return start if n else ENDCHAIN
    dir_start = chain(ndir)
    minifat_start = chain(nminifat)
    mini_start = chain(nmini)
    big_start = {nm: chain(nbig[nm]) for nm in big}
    fat += [FREE] * (nfat * SECTOR // 4 - len(fat))

    # каталог: 0 — корень, затем потоки
    order = {nm: i + 1 for i, nm in enumerate(names)}
    root_child, links = _tree([order[nm] for nm in names])
    entries = [_dir_entry("Root Entry", 5, NOSTREAM, NOSTREAM, root_child, clsid,
                          mini_start if mini else ENDCHAIN, len(mini))]
    for nm in names:
        l, r = links[order[nm]]
        start = big_start[nm] if nm in big_start else mstart[nm]
        entries.append(_dir_entry(nm, 2, l, r, NOSTREAM, bytes(16), start, len(streams[nm])))
    dirbytes = b"".join(entries).ljust(ndir * SECTOR, b"\0")
    # пустые записи каталога: левый/правый/потомок = NOSTREAM
    dirbytes = bytearray(dirbytes)
    for i in range(len(entries), ndir * SECTOR // 128):
        struct.pack_into("<III", dirbytes, i * 128 + 68, NOSTREAM, NOSTREAM, NOSTREAM)

    hdr = bytearray(SECTOR)
    hdr[:8] = bytes.fromhex("d0cf11e0a1b11ae1")
    struct.pack_into("<HHHHH", hdr, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<I", hdr, 44, nfat)
    struct.pack_into("<I", hdr, 48, dir_start)
    struct.pack_into("<I", hdr, 56, CUTOFF)
    struct.pack_into("<II", hdr, 60, minifat_start if nminifat else ENDCHAIN, nminifat)
    struct.pack_into("<II", hdr, 68, ENDCHAIN, 0)
    difat = list(range(nfat)) + [FREE] * (109 - nfat)
    struct.pack_into("<109I", hdr, 76, *difat)

    out = bytearray(hdr)
    out += struct.pack("<%dI" % len(fat), *fat)
    out += dirbytes
    out += struct.pack("<%dI" % len(minifat), *minifat).ljust(nminifat * SECTOR, b"\xff")
    out += bytes(mini).ljust(nmini * SECTOR, b"\0")
    for nm in big:
        out += streams[nm].ljust(nbig[nm] * SECTOR, b"\0")
    return bytes(out)


def storage_streams(cfb, path):
    """Потоки хранилища path (например, ObjectPool/_123) и его класс (CLSID) из .doc."""
    idx = cfb.find(path)
    streams = {}
    for i in cfb.children(idx):
        e = cfb.dirs[i]
        if e["type"] == 2:
            streams[e["name"]] = cfb.read(f"{path}/{e['name']}")
    dir_start, = struct.unpack_from("<I", cfb.b, 48)
    raw = cfb._chain_bytes(dir_start)
    clsid = raw[idx * 128 + 80:idx * 128 + 96]
    return streams, bytes(clsid)
