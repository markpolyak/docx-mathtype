"""Минимальный доступ к OLE Compound File (.doc): чтение потоков и запись поверх
потока без изменения его длины. Нужен, чтобы не ставить пакет olefile."""
import struct

END = 0xFFFFFFFA  # номера секторов ≥ этого значения — служебные (конец цепочки и т. п.)


class CFB:
    def __init__(self, path):
        self.path = path
        self.b = b = bytearray(open(path, "rb").read())
        if b[:8] != bytes.fromhex("d0cf11e0a1b11ae1"):
            raise ValueError(f"{path}: не OLE-файл")
        self.ss = 1 << struct.unpack_from("<H", b, 30)[0]
        self.mss = 1 << struct.unpack_from("<H", b, 32)[0]
        nfat, = struct.unpack_from("<I", b, 44)
        dir_start, = struct.unpack_from("<I", b, 48)
        self.cutoff, = struct.unpack_from("<I", b, 56)
        minifat_start, = struct.unpack_from("<I", b, 60)
        difat_start, ndifat = struct.unpack_from("<II", b, 68)
        difat = list(struct.unpack_from("<109I", b, 76))
        s = difat_start
        for _ in range(ndifat):
            vals = struct.unpack("<%dI" % (self.ss // 4), self._sector(s))
            difat += vals[:-1]
            s = vals[-1]
        self.fat = []
        for s in difat[:nfat]:
            self.fat += struct.unpack("<%dI" % (self.ss // 4), self._sector(s))
        self.dirs = []
        d = self._chain_bytes(dir_start)
        for i in range(0, len(d), 128):
            e = d[i:i + 128]
            nl, = struct.unpack_from("<H", e, 64)
            l, r, c = struct.unpack_from("<III", e, 68)
            start, size = struct.unpack_from("<IQ", e, 116)
            self.dirs.append(dict(name=e[:max(nl - 2, 0)].decode("utf-16le"), type=e[66],
                                  left=l, right=r, child=c, start=start, size=size & 0xFFFFFFFF))
        self.ministream = self._chain_bytes(self.dirs[0]["start"])
        self.minifat = []
        if minifat_start < END:
            mf = self._chain_bytes(minifat_start)
            self.minifat = list(struct.unpack("<%dI" % (len(mf) // 4), mf))

    def _sector(self, s):
        o = (s + 1) * self.ss
        return bytes(self.b[o:o + self.ss])

    def _chain(self, s):
        out = []
        while s < END:
            out.append(s)
            s = self.fat[s]
        return out

    def _chain_bytes(self, s):
        return b"".join(self._sector(x) for x in self._chain(s))

    def children(self, idx=0):
        res = []

        def walk(i):
            if i == 0xFFFFFFFF:
                return
            walk(self.dirs[i]["left"]); res.append(i); walk(self.dirs[i]["right"])
        walk(self.dirs[idx]["child"])
        return res

    def find(self, path):
        idx = 0
        for part in path.split("/"):
            idx = next(i for i in self.children(idx) if self.dirs[i]["name"] == part)
        return idx

    def read(self, path):
        e = self.dirs[self.find(path)]
        if e["size"] < self.cutoff:
            out, s = [], e["start"]
            while s < END:
                out.append(self.ministream[s * self.mss:(s + 1) * self.mss])
                s = self.minifat[s]
            return b"".join(out)[:e["size"]]
        return self._chain_bytes(e["start"])[:e["size"]]

    def overwrite(self, path, data):
        """Записать поток той же длины поверх старого (только обычные, не мини-сектора)."""
        e = self.dirs[self.find(path)]
        if len(data) != e["size"] or e["size"] < self.cutoff:
            raise ValueError("можно перезаписать только большой поток той же длины")
        for k, s in enumerate(self._chain(e["start"])):
            chunk = data[k * self.ss:(k + 1) * self.ss]
            o = (s + 1) * self.ss
            self.b[o:o + len(chunk)] = chunk

    def save(self, path=None):
        open(path or self.path, "wb").write(self.b)
