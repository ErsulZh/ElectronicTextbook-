"""Use existing print graphics in a disposable OOXML copy for PDF export."""
import re
import struct
import sys
import zlib
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED, ZIP_STORED

REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"r": REL, "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "o": "urn:schemas-microsoft-com:office:office", "v": "urn:schemas-microsoft-com:vml",
      "w10": "urn:schemas-microsoft-com:office:word", "w14": "http://schemas.microsoft.com/office/word/2010/wordml"}
DOC = "word/document.xml"
RELS = "word/_rels/document.xml.rels"
MB = 1024 * 1024


def png_chunk(tag, data):
    return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data))


def grayscale_png(emf):
    # Only EMF_HEADER + one opaque, unscaled SRCCOPY DIB + EMF_EOF.
    # Real vector art, masks, transforms and colour images stay untouched.
    if len(emf) < 248 or emf[40:44] != b" EMF":
        return None
    _, _, left, top, right, bottom = struct.unpack_from("<6i", emf)
    width, height = right + 1, bottom + 1
    if not (1 <= width <= 16000 and 1 <= height <= 16000):
        return None
    if (left, top) != (0, 0) or struct.unpack_from("<II", emf) != (1, 108):
        return None
    size = len(emf) - 248
    if struct.unpack_from("<II", emf, 48) != (len(emf), 3) or struct.unpack_from("<II", emf, len(emf)-20) != (14, 20):
        return None
    if struct.unpack_from("<20i", emf, 108) != (
            81, size+120, 0, 0, right, bottom, 0, 0, 0, 0, width, height,
            80, 40, 120, size, 0, 0xcc0020, width, height):
        return None
    header, w, h, planes, bits, compression = struct.unpack_from("<IiiHHI", emf, 188)
    if (header, h, planes, bits, compression) != (40, height, 1, 32, 0) or not 0 <= width-w < 4 or w <= 0 or size != 4*w*h:
        return None
    # BMP rows are bottom-up. Keep the complete raster at native resolution.
    raw = bytearray()
    digits = bytes.maketrans(b"\x00\xff", b"01")
    stride = (w+7)//8
    for y in reversed(range(h)):
        p = 228 + y*w*4
        row = emf[p:p+w*4]
        gray = row[::4]
        if gray != row[1::4] or gray != row[2::4] or row[3::4] != b"\xff"*w:
            return None
        if gray.count(0) + gray.count(255) != w:
            return None
        raw.append(0)
        bits = int(gray.translate(digits), 2) << (stride*8-w)
        raw.extend(bits.to_bytes(stride, "big"))
    ihdr = struct.pack(">IIBBBBB", w, h, 1, 0, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + png_chunk(b"IHDR", ihdr)
            + png_chunk(b"IDAT", zlib.compress(raw, 5)) + png_chunk(b"IEND", b""))


def valid_wmf(data):
    return (len(data) >= 46 and data[:4] == b"\xd7\xcd\xc6\x9a"
            and data[22:26] in (b"\x01\0\x09\0", b"\x02\0\x09\0")
            and struct.unpack_from("<I", data, 28)[0]*2 + 22 == len(data)
            and data[-6:] == b"\x03\0\0\0\0\0")


def optimize(source, target):
    with ZipFile(source) as z:
        names = set(z.namelist())
        if (len(names) != len(z.infolist()) or len(names) > 2000 or
                sum(i.file_size for i in z.infolist()) > 100*MB or
                not {DOC, RELS, "[Content_Types].xml"} <= names or
                z.getinfo(DOC).file_size > 12*MB or z.getinfo(RELS).file_size > 2*MB):
            return 0, 0
        if not any(n.lower().endswith((".wmf", ".emf")) for n in names):
            return 0, 0
        xml, rels = z.read(DOC), z.read(RELS)
        if b"<!DOCTYPE" in xml or b"<!DOCTYPE" in rels:
            return 0, 0
        images = {}
        replacements = {}
        for rel in ET.fromstring(rels):
            dest = rel.get("Target", "")
            if rel.get("Type") != REL + "/image" or rel.get("TargetMode", "Internal") != "Internal":
                continue
            if not re.fullmatch(r"media/[A-Za-z0-9_.-]+", dest) or "word/" + dest not in names:
                continue
            images[rel.get("Id")] = "word/" + dest
        # Leave shared graphics alone if another part might reference them.
        shared = any(z.getinfo(n).file_size > MB or b'.emf' in z.read(n).lower()
                     for n in names if n != RELS and n.endswith('.rels'))
        if not shared and z.getinfo("[Content_Types].xml").file_size < MB and b'Extension="png" ContentType="image/png"' in z.read("[Content_Types].xml"):
            for name in set(images.values()):
                if name.endswith(".emf") and MB < z.getinfo(name).file_size <= 42*MB:
                    png = grayscale_png(z.read(name))
                    if png:
                        dest = name[5:].encode()
                        new = dest + b".png"
                        if "word/" + new.decode() in names:
                            continue
                        key = b'Target="' + dest + b'"'
                        if key in rels and rels.count(dest) == rels.count(key):
                            rels = rels.replace(key, b'Target="' + new + b'"')
                            replacements["word/" + new.decode()] = png
        # Preserve all original relationships, vector shapes and fallback parts.
        # Only replace a single embedded Equation.3 with its own verified image.
        count = 0
        wrapper = ("<root " + " ".join('xmlns:%s="%s"' % p for p in NS.items()) + ">").encode()

        def equation(match):
            nonlocal count
            block = match[0]
            if len(block) > 16384 or b'ProgID="Equation.3"' not in block:
                return block
            try:
                obj = ET.fromstring(wrapper + block + b"</root>")[0]
            except ET.ParseError:
                return block
            ole = obj.find("o:OLEObject", NS)
            shape = obj.find("v:shape", NS)
            image = obj.find("v:shape/v:imagedata", NS)
            if (ole is None or shape is None or image is None or ole.get("Type") != "Embed" or
                    ole.get("ProgID") != "Equation.3" or ole.get("ShapeID") != shape.get("id") or
                    len(obj.findall("v:shape", NS)) != 1 or len(obj.findall("o:OLEObject", NS)) != 1):
                return block
            name = images.get(image.get("{%s}id" % REL), "")
            if not name.endswith(".wmf") or z.getinfo(name).file_size > 262144 or not valid_wmf(z.read(name)):
                return block
            body = re.sub(rb'<o:OLEObject\s[^<>]*/>', b'', block[block.index(b'>')+1:-11])
            if b"OLEObject" in body:
                return block
            count += 1
            return b"<w:pict>" + body.replace(b' o:ole=""', b'') + b"</w:pict>"

        if b'ProgID="Equation.3"' in xml:
            xml = re.sub(rb'<w:object\b.{0,16384}?</w:object>', equation, xml, flags=re.S)
        if not count and not replacements:
            return 0, 0
        with ZipFile(target, "x", compression=ZIP_DEFLATED, compresslevel=1) as out:
            for info in z.infolist():
                name = info.filename
                if name in (DOC, RELS):
                    out.writestr(name, xml if name == DOC else rels)
                elif name + ".png" not in replacements:
                    with z.open(info) as src, out.open(name, "w") as dst:
                        while chunk := src.read(128*1024):
                            dst.write(chunk)
            for name, data in replacements.items():
                out.writestr(name, data, compress_type=ZIP_STORED)
        return count, len(replacements)


if __name__ == "__main__":
    if sys.platform == "linux":
        import resource
        resource.setrlimit(resource.RLIMIT_AS, (160*MB, 160*MB))
    print(*optimize(*sys.argv[1:]))
