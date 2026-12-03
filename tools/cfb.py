"""最小的 OLE 复合文件（CFB）读取器，只用来读取 MathType 对象里的 "Equation Native" 流。"""
import struct

ENDOFCHAIN = 0xFFFFFFFE
FREESECT = 0xFFFFFFFF


class CFB:
    def __init__(self, data):
        if data[:8] != bytes.fromhex("d0cf11e0a1b11ae1"):
            raise ValueError("不是 OLE 复合文件")
        self.data = data
        self.ssz = 1 << struct.unpack_from("<H", data, 0x1E)[0]
        self.mssz = 1 << struct.unpack_from("<H", data, 0x20)[0]
        dir_start, = struct.unpack_from("<I", data, 0x30)
        self.cutoff, minifat_start, n_minifat, difat_start, n_difat = struct.unpack_from("<IIIII", data, 0x38)

        difat = list(struct.unpack_from("<109I", data, 0x4C))
        sec = difat_start
        for _ in range(n_difat):
            if sec in (ENDOFCHAIN, FREESECT):
                break
            vals = struct.unpack_from(f"<{self.ssz // 4}I", self._sector(sec))
            difat += vals[:-1]
            sec = vals[-1]
        self.fat = []
        for s in difat:
            if s in (ENDOFCHAIN, FREESECT):
                continue
            self.fat += struct.unpack_from(f"<{self.ssz // 4}I", self._sector(s))

        self.minifat = []
        if n_minifat:
            raw = self._chain(minifat_start)
            self.minifat = list(struct.unpack_from(f"<{len(raw) // 4}I", raw))

        raw = self._chain(dir_start)
        self.entries = []
        for off in range(0, len(raw), 128):
            e = raw[off:off + 128]
            nlen, = struct.unpack_from("<H", e, 64)
            name = e[:max(nlen - 2, 0)].decode("utf-16-le", "ignore")
            etype = e[66]
            start, size = struct.unpack_from("<II", e, 116)
            self.entries.append((name, etype, start, size))
        root = self.entries[0]
        self.ministream = self._chain(root[2]) if root[2] not in (ENDOFCHAIN, FREESECT) else b""

    def _sector(self, n):
        off = (n + 1) * self.ssz
        return self.data[off:off + self.ssz]

    def _chain(self, start):
        out, sec, seen = [], start, set()
        while sec not in (ENDOFCHAIN, FREESECT) and sec < len(self.fat) and sec not in seen:
            seen.add(sec)
            out.append(self._sector(sec))
            sec = self.fat[sec]
        return b"".join(out)

    def _minichain(self, start):
        out, sec, seen = [], start, set()
        while sec not in (ENDOFCHAIN, FREESECT) and sec < len(self.minifat) and sec not in seen:
            seen.add(sec)
            off = sec * self.mssz
            out.append(self.ministream[off:off + self.mssz])
            sec = self.minifat[sec]
        return b"".join(out)

    def stream(self, name):
        for ename, etype, start, size in self.entries:
            if etype == 2 and ename == name:
                raw = self._minichain(start) if size < self.cutoff else self._chain(start)
                return raw[:size]
        raise KeyError(name)
