"""Minimal legacy .xls (CFB + BIFF8) reader — read-only, no external deps.

Supports: BOUNDSHEET, SST(+CONTINUE), LABELSST, LABEL, NUMBER, RK, MULRK,
FORMULA(cached value), FORMAT/XF date detection, MERGEDCELLS.
"""
import struct, re

def u16(b, o): return struct.unpack_from('<H', b, o)[0]
def u32(b, o): return struct.unpack_from('<I', b, o)[0]
def i32(b, o): return struct.unpack_from('<i', b, o)[0]

class CFB:
    def __init__(self, path):
        with open(path, 'rb') as f:
            self.d = f.read()
        d = self.d
        if d[:8] != b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
            raise ValueError('not a CFB file')
        self.ssz = 1 << u16(d, 0x1E)
        self.mssz = 1 << u16(d, 0x20)
        self.nfat = u32(d, 0x2C)
        self.dir_start = u32(d, 0x30)
        self.cutoff = u32(d, 0x38)
        self.minifat_start = u32(d, 0x3C)
        self.nminifat = u32(d, 0x40)
        self.difat_start = u32(d, 0x44)
        self.ndifat = u32(d, 0x48)
        self._fat()
        self._dir()
        self._ministream()

    def sector(self, i):
        off = (i + 1) * self.ssz
        return self.d[off:off + self.ssz]

    def _fat(self):
        d = self.d
        fat_secs = [u32(d, 0x4C + 4 * i) for i in range(109)]
        sec = self.difat_start
        n = 0
        per = self.ssz // 4 - 1
        while sec not in (0xFFFFFFFE, 0xFFFFFFFF) and n < self.ndifat + 2:
            s = self.sector(sec)
            fat_secs += [u32(s, 4 * i) for i in range(per)]
            sec = u32(s, 4 * per)
            n += 1
        fat = []
        for fs in fat_secs:
            if fs >= 0xFFFFFFFA:
                continue
            s = self.sector(fs)
            fat += [u32(s, 4 * i) for i in range(self.ssz // 4)]
        self.fat = fat

    def chain(self, start, fat):
        out, sec, guard = [], start, 0
        while sec < 0xFFFFFFFA and guard < 200000:
            out.append(sec)
            if sec >= len(fat):
                break
            sec = fat[sec]
            guard += 1
        return out

    def _dir(self):
        raw = b''.join(self.sector(s) for s in self.chain(self.dir_start, self.fat))
        self.entries = []
        for i in range(0, len(raw), 128):
            e = raw[i:i + 128]
            if len(e) < 128:
                break
            nlen = u16(e, 0x40)
            name = e[:max(0, nlen - 2)].decode('utf-16-le', 'ignore')
            typ = e[0x42]
            start = u32(e, 0x74)
            size = struct.unpack_from('<Q', e, 0x78)[0]
            self.entries.append({'name': name, 'type': typ, 'start': start, 'size': size})

    def _ministream(self):
        root = self.entries[0]
        self.ministream = b''.join(self.sector(s) for s in self.chain(root['start'], self.fat))
        if self.minifat_start >= 0xFFFFFFFA or self.nminifat == 0:
            self.minifat = []
        else:
            raw = b''.join(self.sector(s) for s in self.chain(self.minifat_start, self.fat))
            self.minifat = [u32(raw, 4 * i) for i in range(len(raw) // 4)]

    def stream(self, name):
        for e in self.entries:
            if e['type'] == 2 and e['name'].lower() == name.lower():
                if e['size'] < self.cutoff:
                    secs = self.chain(e['start'], self.minifat)
                    data = b''.join(self.ministream[s * self.mssz:(s + 1) * self.mssz] for s in secs)
                else:
                    data = b''.join(self.sector(s) for s in self.chain(e['start'], self.fat))
                return data[:e['size']]
        raise KeyError(name)


class Seg:
    """Reader across a record plus its CONTINUE segments."""
    def __init__(self, segs):
        self.segs, self.i, self.p = segs, 0, 0
    def _avail(self):
        return len(self.segs[self.i]) - self.p if self.i < len(self.segs) else 0
    def _next(self):
        self.i += 1
        self.p = 0
        return self.i < len(self.segs)
    def read(self, n):
        out = b''
        while n > 0:
            if self._avail() <= 0:
                if not self._next():
                    break
            take = min(n, self._avail())
            out += self.segs[self.i][self.p:self.p + take]
            self.p += take
            n -= take
        return out

def parse_sst(segs):
    r = Seg(segs)
    r.read(8)
    n = u32(segs[0], 4)
    strs = []
    for _ in range(n):
        if r._avail() < 2 and not r._next():
            break
        cch = struct.unpack('<H', r.read(2))[0]
        grbit = r.read(1)[0]
        rich = grbit & 0x08
        far = grbit & 0x04
        nrun = struct.unpack('<H', r.read(2))[0] if rich else 0
        cbext = struct.unpack('<i', r.read(4))[0] if far else 0
        chars, got = [], 0
        wide = grbit & 0x01
        while got < cch:
            if r._avail() <= 0:
                if not r._next():
                    break
                wide = r.read(1)[0] & 0x01
                continue
            step = 2 if wide else 1
            can = min(cch - got, r._avail() // step)
            if can <= 0:
                r._next()
                wide = r.read(1)[0] & 0x01
                continue
            buf = r.read(can * step)
            chars.append(buf.decode('utf-16-le') if wide else buf.decode('latin-1'))
            got += can
        if nrun:
            r.read(4 * nrun)
        if cbext and cbext > 0:
            r.read(cbext)
        strs.append(''.join(chars))
    return strs

DATE_RE = re.compile(r'[ymdhs]', re.I)

def parse(path, max_row=None, need_layout=True):
    wb = CFB(path).stream('Workbook')
    # ---- globals: SST / XF / FORMAT / BOUNDSHEET ----
    sst, xfs, fmts, sheets = {}, [], {}, []
    pos, n = 0, len(wb)
    while pos + 4 <= n:
        rid, rlen = u16(wb, pos), u16(wb, pos + 2)
        payload = wb[pos + 4:pos + 4 + rlen]
        nxt = pos + 4 + rlen
        if rid == 0x0085:  # BOUNDSHEET
            off = u32(payload, 0)
            cch = payload[6]
            flags = payload[7]
            name = payload[8:8 + cch * 2].decode('utf-16-le', 'ignore') if flags & 1 else payload[8:8 + cch].decode('latin-1')
            sheets.append({'name': name, 'offset': off})
        elif rid == 0x00FC:  # SST + CONTINUEs
            segs = [payload]
            p2 = nxt
            while p2 + 4 <= n and u16(wb, p2) == 0x003C:
                segs.append(wb[p2 + 4:p2 + 4 + u16(wb, p2 + 2)])
                p2 += 4 + u16(wb, p2 + 2)
            sst = parse_sst(segs)
            nxt = p2
        elif rid == 0x00E0:  # XF
            xfs.append(u16(payload, 2))
        elif rid == 0x041E:  # FORMAT
            ifmt = u16(payload, 0)
            cch = u16(payload, 2)
            flags = payload[4]
            fmts[ifmt] = payload[5:5 + cch * 2].decode('utf-16-le', 'ignore') if flags & 1 else payload[5:5 + cch].decode('latin-1')
        elif rid == 0x000A and pos > 0:  # EOF of globals
            break
        pos = nxt

    def is_date_xf(xf):
        if xf >= len(xfs):
            return False
        code = fmts.get(xfs[xf], '')
        return bool(code) and bool(DATE_RE.search(code)) and '%' not in code

    # ---- sheets ----
    out = {}
    for sh in sheets:
        cells = {}
        merges = []
        colw = {}
        rowh = {}
        pending_formula_str = None
        pos = sh['offset']
        end = n
        if pos + 4 > n:
            continue
        while pos + 4 <= end:
            rid, rlen = u16(wb, pos), u16(wb, pos + 2)
            p = wb[pos + 4:pos + 4 + rlen]
            nxt = pos + 4 + rlen
            if rid == 0x000A:
                break
            elif rid == 0x00FD and len(p) >= 10:  # LABELSST
                r, c, xf, isst = u16(p, 0), u16(p, 2), u16(p, 4), u32(p, 6)
                if max_row is None or r < max_row:
                    cells[(r, c)] = sst[isst] if isst < len(sst) else ''
            elif rid == 0x0204 and len(p) >= 8:  # LABEL
                r, c = u16(p, 0), u16(p, 2)
                if max_row is None or r < max_row:
                    cch = u16(p, 6)
                    flags = p[8]
                    cells[(r, c)] = p[9:9 + cch * 2].decode('utf-16-le', 'ignore') if flags & 1 else p[9:9 + cch].decode('latin-1')
            elif rid == 0x0203 and len(p) >= 14:  # NUMBER
                r, c, xf = u16(p, 0), u16(p, 2), u16(p, 4)
                if max_row is None or r < max_row:
                    v = struct.unpack_from('<d', p, 6)[0]
                    cells[(r, c)] = v
            elif rid == 0x027E and len(p) >= 10:  # RK
                r, c, xf = u16(p, 0), u16(p, 2), u16(p, 4)
                if max_row is None or r < max_row:
                    cells[(r, c)] = rk(u32(p, 6))
            elif rid == 0x00BD:  # MULRK
                r, c0 = u16(p, 0), u16(p, 2)
                if max_row is None or r < max_row:
                    k = 4
                    c = c0
                    while k + 6 <= len(p) - 2:
                        cells[(r, c)] = rk(u32(p, k + 2))
                        c += 1
                        k += 6
            elif rid == 0x0006 and len(p) >= 20:  # FORMULA
                r, c, xf = u16(p, 0), u16(p, 2), u16(p, 4)
                if max_row is None or r < max_row:
                    if u16(p, 12) == 0xFFFF:
                        t = p[6]
                        if t == 0:
                            pending_formula_str = (r, c)
                        elif t == 1:
                            cells[(r, c)] = bool(p[8])
                        elif t == 2:
                            cells[(r, c)] = '#ERR'
                        else:
                            cells[(r, c)] = ''
                    else:
                        v = struct.unpack_from('<d', p, 6)[0]
                        cells[(r, c)] = v
                else:
                    pending_formula_str = None
            elif rid == 0x0207 and pending_formula_str:  # STRING result
                cch = u16(p, 0)
                flags = p[2]
                cells[pending_formula_str] = p[3:3 + cch * 2].decode('utf-16-le', 'ignore') if flags & 1 else p[3:3 + cch].decode('latin-1')
                pending_formula_str = None
            elif need_layout and rid == 0x007D and len(p) >= 8:  # COLINFO
                c0, c1 = u16(p, 0), u16(p, 2)
                w = u16(p, 4) / 256.0
                for cc in range(c0, min(c1, c0 + 255) + 1):
                    colw[cc] = max(colw.get(cc, 0), w)
            elif need_layout and rid == 0x0208 and len(p) >= 8:  # ROW
                rw = u16(p, 0); h = u16(p, 6) / 20.0
                if (max_row is None or rw < max_row) and h > 0:
                    rowh[rw] = h
            elif need_layout and rid == 0x00E5 and len(p) >= 2:  # MERGEDCELLS
                m = u16(p, 0)
                for i in range(m):
                    o = 2 + i * 8
                    if o + 8 <= len(p):
                        merges.append((u16(p, o), u16(p, o + 4), u16(p, o + 2), u16(p, o + 6)))
            pos = nxt
        out[sh['name']] = {'cells': cells, 'merges': merges, 'colw': colw, 'rowh': rowh,
                           'maxrow': max((k[0] for k in cells), default=-1),
                           'maxcol': max((k[1] for k in cells), default=-1)}
    return out


def rk(v):
    fx100 = v & 1
    fint = v & 2
    if fint:
        n = v >> 2
        if n & 0x20000000:
            n -= 0x40000000
        x = float(n)
    else:
        x = struct.unpack('<d', struct.pack('<Q', (v & 0xFFFFFFFC) << 32))[0]
    return x / 100.0 if fx100 else x


if __name__ == '__main__':
    import sys
    wbk = parse(sys.argv[1])
    lim = int(sys.argv[2]) if len(sys.argv) > 2 else 12
    for name, sh in wbk.items():
        print(f'\n=== {name} rows={sh["maxrow"]+1} cols={sh["maxcol"]+1} merges={len(sh["merges"])} ===')
        shown = 0
        for r in range(sh['maxrow'] + 1):
            row = [(c, sh['cells'][(r, c)]) for c in range(sh['maxcol'] + 1) if (r, c) in sh['cells']]
            if not row:
                continue
            print(f'{r+1:>4}: ' + ' | '.join(f'{v!r}' for c, v in row[:14]))
            shown += 1
            if shown >= lim:
                break
