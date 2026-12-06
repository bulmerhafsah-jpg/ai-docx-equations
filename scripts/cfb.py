# -*- coding: utf-8 -*-
"""最小 CFB(OLE 复合文档) 读写。只支持「所有流都走 mini stream」这一种形态。"""
import struct

FREE = 0xFFFFFFFF
ENDC = 0xFFFFFFFE
FATS = 0xFFFFFFFD

# ---------------- 读 ----------------
def cfb_read(data):
    assert data[:8] == bytes.fromhex('d0cf11e0a1b11ae1'), 'not a CFB'
    ssz = 1 << struct.unpack_from('<H', data, 30)[0]
    msz = 1 << struct.unpack_from('<H', data, 32)[0]
    nfat = struct.unpack_from('<I', data, 44)[0]
    dirfirst = struct.unpack_from('<I', data, 48)[0]
    minicut = struct.unpack_from('<I', data, 56)[0]
    minifat_first = struct.unpack_from('<I', data, 60)[0]
    difat = list(struct.unpack_from('<109I', data, 76))

    def sect(n):
        off = 512 + n * ssz
        return data[off:off + ssz]

    fat = []
    for s in difat[:nfat]:
        if s >= FREE - 1:
            break
        fat += list(struct.unpack('<%dI' % (ssz // 4), sect(s)))

    def chain(start):
        out, s = [], start
        while s < FREE - 1 and len(out) < 200000:
            out.append(s)
            s = fat[s]
        return out

    def read_stream(start, size):
        return b''.join(sect(s) for s in chain(start))[:size]

    dirdata = b''.join(sect(s) for s in chain(dirfirst))
    entries = []
    for i in range(len(dirdata) // 128):
        e = dirdata[i * 128:(i + 1) * 128]
        nlen = struct.unpack_from('<H', e, 64)[0]
        name = e[:max(0, nlen - 2)].decode('utf-16-le', 'ignore')
        entries.append(dict(name=name, type=e[66], start=struct.unpack_from('<I', e, 116)[0],
                            size=struct.unpack_from('<Q', e, 120)[0]))

    root = entries[0]
    mini_stream = read_stream(root['start'], root['size']) if root['size'] else b''

    minifat = []
    if minifat_first < FREE - 1:
        mf = b''.join(sect(s) for s in chain(minifat_first))
        minifat = list(struct.unpack('<%dI' % (len(mf) // 4), mf))

    def mini_chain(start):
        out, s = [], start
        while s < FREE - 1:
            if s >= len(minifat):
                break
            out.append(s)
            s = minifat[s]
        return out

    streams = {}
    for e in entries[1:]:
        if e['type'] != 2:
            continue
        if e['size'] < minicut:
            buf = b''.join(mini_stream[s * msz:(s + 1) * msz] for s in mini_chain(e['start']))
            streams[e['name']] = buf[:e['size']]
        else:
            streams[e['name']] = read_stream(e['start'], e['size'])
    return streams, root

# ---------------- 写 ----------------
def cfb_write(streams, order=None):
    names = order or list(streams.keys())
    ssz, msz = 512, 64

    mini = bytearray()
    starts = {}
    for n in names:
        starts[n] = len(mini) // msz
        mini += streams[n]
        mini += b'\x00' * ((-len(mini)) % msz)
    nmini = len(mini) // msz

    # 目录项
    ents = []
    root = bytearray(128)
    nm = 'Root Entry'.encode('utf-16-le') + b'\x00\x00'
    root[:len(nm)] = nm
    struct.pack_into('<H', root, 64, len(nm))
    root[66] = 5
    root[67] = 1
    struct.pack_into('<I', root, 68, FREE)
    struct.pack_into('<I', root, 72, FREE)
    struct.pack_into('<I', root, 76, 1)
    ents.append(bytes(root))
    for i, n in enumerate(names):
        e = bytearray(128)
        e_nm = n.encode('utf-16-le') + b'\x00\x00'
        e[:len(e_nm)] = e_nm
        struct.pack_into('<H', e, 64, len(e_nm))
        e[66] = 2
        e[67] = 1
        struct.pack_into('<I', e, 68, FREE)
        struct.pack_into('<I', e, 72, (i + 2) if i + 1 < len(names) else FREE)
        struct.pack_into('<I', e, 76, FREE)
        struct.pack_into('<I', e, 116, starts[n])
        struct.pack_into('<Q', e, 120, len(streams[n]))
        ents.append(bytes(e))
    ndir = max(1, (len(ents) + 3) // 4)
    ents += [bytes(128)] * (ndir * 4 - len(ents))
    dirdata = b''.join(ents)

    minifat = []
    for n in names:
        cnt = (len(streams[n]) + msz - 1) // msz
        s0 = starts[n]
        for k in range(cnt):
            minifat.append(s0 + k + 1 if k + 1 < cnt else ENDC)
    while len(minifat) % 128:
        minifat.append(FREE)
    mfdata = struct.pack('<%dI' % len(minifat), *minifat)
    nmf = max(1, len(mfdata) // ssz * ssz // ssz) if minifat else 0
    nmf = (len(mfdata) + ssz - 1) // ssz if minifat else 0
    mfdata = mfdata.ljust(nmf * ssz, b'\xff')

    # 迭代求 FAT 扇区数
    nfat = 1
    for _ in range(10):
        dir_first = nfat
        mf_first = dir_first + ndir
        mini_first = mf_first + nmf
        total = mini_first + nmini
        need = max(1, (total + 127) // 128)
        if need == nfat:
            break
        nfat = need

    fat = [FREE] * (nfat * 128)
    def mark(start, count):
        for k in range(count):
            fat[start + k] = start + k + 1 if k + 1 < count else ENDC
    for k in range(nfat):
        fat[k] = FATS
    mark(dir_first, ndir)
    if nmf:
        mark(mf_first, nmf)
    if nmini:
        mark(mini_first, nmini)

    hdr = bytearray(512)
    hdr[:8] = bytes.fromhex('d0cf11e0a1b11ae1')
    struct.pack_into('<H', hdr, 24, 0x003E)
    struct.pack_into('<H', hdr, 26, 3)
    struct.pack_into('<H', hdr, 28, 0xFFFE)
    struct.pack_into('<H', hdr, 30, 9)
    struct.pack_into('<H', hdr, 32, 6)
    struct.pack_into('<I', hdr, 44, nfat)
    struct.pack_into('<I', hdr, 48, dir_first)
    struct.pack_into('<I', hdr, 56, 4096)
    struct.pack_into('<I', hdr, 60, mf_first if nmf else ENDC)
    struct.pack_into('<I', hdr, 64, nmf)
    struct.pack_into('<I', hdr, 68, ENDC)
    dif = [k for k in range(nfat)] + [FREE] * (109 - nfat)
    struct.pack_into('<109I', hdr, 76, *dif)

    out = bytearray(hdr)
    out += struct.pack('<%dI' % len(fat), *fat)
    out += dirdata
    if nmf:
        out += mfdata
    out += mini
    # 修 root 的 start/size（mini stream 是普通扇区链）
    if nmini:
        struct.pack_into('<I', out, 512 + nfat * ssz + 116, mini_first)
        struct.pack_into('<Q', out, 512 + nfat * ssz + 120, len(mini))
    return bytes(out)
