"""Prepare a disposable Word 97 file for LibreOffice's read-only PDF export."""
import os
import re
import shutil
import struct
import sys
import zlib

import olefile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_layout import grayscale_png


def compact_scans(data):
    # Word 97 inline PICF + OfficeArtSpContainer + FBSE + compressed EMF.
    # Only rewrite a complete, self-contained, single-reference picture.
    total = count = 0
    for match in re.finditer(b"\x40\x3d\x1a\xf0", data):
        i = match.start()
        pic = i - 168
        if pic < 0 or i+58 > len(data) or data[pic+4:pic+8] != b"D\0d\0":
            continue
        size = u32(data, i+4)
        end = i+8+size
        if (size <= 50 or end > len(data) or u32(data, pic) != end-pic or
                data[i-44:i-40] != b"\x22\x00\x07\xf0" or u32(data, i-40) != size+44 or
                data[i-36:i-34] != b"\x02\x04" or data[i-34:i-18] != data[i+8:i+24] or
                u32(data, i-16) != size+8 or u32(data, i-12) != 1 or u32(data, i-8) != i-100 or
                u32(data, i+52) != size-50 or data[i+56:i+58] != b"\0\xfe"):
            continue
        length = u32(data, i+24)
        if not 1024**2 < length <= 42*1024**2:
            continue
        total += length
        if total > 100*1024**2:
            break
        decoder = zlib.decompressobj()
        try:
            raw = decoder.decompress(data[i+58:end], length+1)
        except zlib.error:
            continue
        if not decoder.eof or len(raw) != length or decoder.unused_data:
            continue
        png = grayscale_png(raw)
        del raw
        if not png or len(png)+17 > size:
            continue
        # The remaining space is outside the new PICF. No stream offset moves.
        n = len(png)+17
        struct.pack_into("<I", data, pic, 176+n)
        struct.pack_into("<HHIBB", data, i-44, 0x62, 0xf007, n+44, 6, 6)
        struct.pack_into("<I", data, i-16, n+8)
        struct.pack_into("<HHI", data, i, 0x6e00, 0xf01e, n)
        data[i+24:i+8+n] = b"\xff" + png
        count += 1
    return count


def u32(data, pos):
    return struct.unpack_from("<I", data, pos)[0]


def fib_range(word, table, index):
    # MS-DOC FibRgFcLcb97, after the fixed Word 97 FIB fields.
    start, size = struct.unpack_from("<II", word, 154 + 8 * index)
    if start + size > len(table):
        raise ValueError("Invalid table range")
    return table[start:start + size]


def fix_anchors(records, depth=0):
    """Isolate the unused OOXML copy from OfficeArt positioning properties."""
    if depth > 24:
        raise ValueError("Nested drawing containers")
    pos = fixed = 0
    while pos + 8 <= len(records):
        ver, kind, size = struct.unpack_from("<HHI", records, pos)
        start = pos + 8
        pos = start + size
        if pos > len(records):
            raise ValueError("Invalid OfficeArt length")
        body = records[start:pos]
        if kind in (0xf002, 0xf003, 0xf004) and ver & 15 == 15:
            fixed += fix_anchors(body, depth + 1)
        if kind != 0xf122 or ver & 15 != 3:
            continue
        # Writer 7.4 scans beyond the property array into complex data in
        # UDefProp. A chance 0x038F in a ZIP payload overrides the X anchor.
        count = ver >> 4
        if not 0 < count <= 128 or size < 6 * count + 8:
            continue
        props = list(struct.iter_unpack("<HI", body[:6 * count]))
        complex_props = [(key, val) for key, val in props if key & 0x8000]
        if complex_props != [(0x83a9, size - 6 * count)] or body[6*count:6*count+4] != b"PK\x03\x04":
            continue
        if not any(key in (0x38f, 0x390, 0x391, 0x392)
                   for key, _ in struct.iter_unpack("<HI", body[6 * count:size // 6 * 6])):
            continue
        # Retain native shapes, dimensions and anchors. Skip the auxiliary
        # copy as a separate unknown record without changing any offsets.
        simple = [(key, val) for key, val in props if key < 0x8000]
        length = 6 * len(simple)
        struct.pack_into("<HHI", records, start - 8, len(simple) * 16 + 3, kind, length)
        for i, prop in enumerate(simple):
            struct.pack_into("<HI", body, 6 * i, *prop)
        struct.pack_into("<HHI", body, length, 0, 0xffff, size - length - 8)
        fixed += 1
    return fixed


def fix_drawings(word, table):
    drawings = fib_range(word, table, 50)
    if len(drawings) < 8 or drawings[2:4] != b"\x00\xf0":
        return 0
    # OfficeArtContent starts with a DggContainer, then a label per drawing.
    pos = 8 + u32(drawings, 4)
    fixed = 0
    while pos + 9 <= len(drawings) and drawings[pos] in (0, 1):
        end = pos + 9 + u32(drawings, pos + 5)
        fixed += fix_anchors(drawings[pos+1:end])
        pos = end
    return fixed


def valid_preview(data, pic):
    if pic + 68 > len(data) or data[pic+4:pic+8] != b"D\0d\0":
        return False
    end = pic + u32(data, pic)
    if end > len(data) or end - pic > 262144:
        return False
    wmf = data.find(b"\x60\x21\x1b\xf0", pic + 68, min(end, pic + 512))
    if wmf < 0 or wmf + 58 >= end or wmf + 8 + u32(data, wmf+4) != end:
        return False
    length = u32(data, wmf + 24)
    if not 18 < length <= 262144 or data[wmf+56:wmf+58] != b"\0\xfe":
        return False
    try:
        decoder = zlib.decompressobj()
        raw = decoder.decompress(data[wmf+58:end], length+1)
        return decoder.eof and len(raw) == length and raw[:4] in (b"\x01\0\x09\0", b"\x02\0\x09\0")
    except zlib.error:
        return False


def equation_previews(word, table, data):
    # Each embedded Equation.3 field has an OLE identifier at the separator
    # and a separate inline picture at the result. Keep the latter only when
    # Word actually stored a vector preview. Never change the user's file.
    bte = fib_range(word, table, 12)
    if len(bte) < 12 or (len(bte) - 4) % 8:
        return 0
    n = (len(bte) - 4) // 8
    if n > len(word) // 512:
        return 0
    offsets = set()
    pending = None
    for (page,) in struct.iter_unpack("<I", bte[4 * (n + 1):]):
        base = page * 512
        block = word[base:base+512]
        count = block[511]
        if count > 101:
            raise ValueError("Invalid character run count")
        for i in range(count):
            a, b = struct.unpack_from("<II", block, i * 4)
            p = block[4 * (count + 1) + i] * 2
            if not p or b != a + 2 or b > len(word):
                pending = None
                continue
            run = block[p+1:p+1+block[p]]
            if run[:2] != b"\x03\x6a":
                pending = None
                continue
            if pending and pending[0] == a and word[a:b+2] == b"\x01\0\x15\0":
                pic = u32(run, 2)
                if valid_preview(data, pic):
                    offsets.add(pending[1])
            pending = None
            if word[a:b] != b"\x14\0" or run[6:9] != b"\x0a\x08\x01":
                continue
            field = bytes(word[max(0, a-80):a]).decode("utf-16le", errors="replace")
            if not re.search(r"\x13\s*EMBED\s+Equation\.3\s*$", field, re.I):
                continue
            # Only fixed-size character properties are supported here.
            pos = 0
            while pos + 2 <= len(run):
                prop = struct.unpack_from("<H", run, pos)[0]
                if prop == 0x0856 and run[pos+2] == 1:
                    pending = (b, (base+p+1+8, base+p+1+pos+2))
                    break
                width = (1, 1, 2, 4, 2, 2, 0, 3)[prop >> 13]
                if not width:
                    break
                pos += 2 + width
    for ole, obj in offsets:
        word[ole] = word[obj] = 0
    return len(offsets)


def prepare(source, target):
    if os.path.exists(target):
        raise ValueError("Output must be a new file")
    shutil.copyfile(source, target)
    with olefile.OleFileIO(target, write_mode=True) as doc:
        word = memoryview(bytearray(doc.openstream("WordDocument").read()))
        if word[:2] != b"\xec\xa5" or word[11] & 0x81 or word[32:34] != b"\x0e\0" or word[62:64] != b"\x16\0":
            raise ValueError("Unsupported Word file")
        table_name = "1Table" if word[11] & 2 else "0Table"
        table = memoryview(bytearray(doc.openstream(table_name).read()))
        drawings = fix_drawings(word, table)
        if drawings:
            doc.write_stream(table_name, bytes(table))
        objects = doc.exists("ObjectPool")
        previews = scans = 0
        if doc.exists("Data"):
            data = bytearray(doc.openstream("Data").read())
            scans = compact_scans(data)
            if scans:
                doc.write_stream("Data", bytes(data))
            if objects:
                previews = equation_previews(word, table, data)
            if previews:
                doc.write_stream("WordDocument", bytes(word))
        return drawings, previews, objects, scans


if __name__ == "__main__":
    if sys.platform == "linux":
        import resource
        resource.setrlimit(resource.RLIMIT_AS, (160 * 1024**2, 160 * 1024**2))
    print(*prepare(*sys.argv[1:]))
