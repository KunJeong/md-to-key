"""Settings of a saved Keynote document that Keynote's PowerPoint import cannot set.

A .key file is a zip of IWA archives. An IWA file is a series of chunks, each a 0 byte, a 3-byte little-endian
length, and Snappy-compressed data. The data is a series of objects, each a varint length, an ArchiveInfo message
that lists the types and lengths of its messages, and the messages themselves, in protobuf encoding.

Keynote attaches a connection line to the edge of each object it joins. The line's archive holds an outset for each
end, the space between that end and the object, which only this file can set.
"""
from __future__ import annotations

import pathlib
import re
import struct
import zipfile

CONNECTION_LINE = 3009  # message type of a connection line in Keynote's registry
NAME = 8  # field of a drawable that holds the name an object has in Keynote


def varint(buf, pos: int) -> tuple[int, int]:
    result = shift = 0
    while True:
        b = buf[pos]
        result |= (b & 0x7F) << shift
        pos += 1
        if not b & 0x80:
            return result, pos
        shift += 7


def snappy_decompress(data: bytes) -> bytes:
    length, pos = varint(data, 0)
    out = bytearray()
    while pos < len(data):
        tag = data[pos]
        pos += 1
        if tag & 3 == 0:  # literal
            n = tag >> 2
            if n >= 60:
                n = int.from_bytes(data[pos:pos + n - 59], "little")
                pos += (tag >> 2) - 59
            out += data[pos:pos + n + 1]
            pos += n + 1
            continue
        if tag & 3 == 1:
            n, offset = ((tag >> 2) & 7) + 4, ((tag >> 5) << 8) | data[pos]
            pos += 1
        elif tag & 3 == 2:
            n, offset = (tag >> 2) + 1, int.from_bytes(data[pos:pos + 2], "little")
            pos += 2
        else:
            n, offset = (tag >> 2) + 1, int.from_bytes(data[pos:pos + 4], "little")
            pos += 4
        for _ in range(n):
            out.append(out[-offset])
    if len(out) != length:
        raise ValueError("a Snappy block ends before its stated length")
    return bytes(out)


def snappy_literal(data: bytes) -> bytes:
    """DATA as a Snappy block made of literals only, which every Snappy reader accepts."""
    out = bytearray()
    n = len(data)
    while True:
        out.append((n & 0x7F) | (0x80 if n >> 7 else 0))
        n >>= 7
        if not n:
            break
    for k in range(0, len(data), 65536):
        chunk = data[k:k + 65536]
        size = len(chunk) - 1
        out += bytes([size << 2]) if size < 60 else bytes([60 << 2, size]) if size < 256 else \
            bytes([61 << 2]) + size.to_bytes(2, "little")
        out += chunk
    return bytes(out)


def read_iwa(raw: bytes) -> bytearray:
    pos, out = 0, bytearray()
    while pos < len(raw):
        if raw[pos] != 0:
            raise ValueError("an IWA chunk does not start with 0")
        n = int.from_bytes(raw[pos + 1:pos + 4], "little")
        out += snappy_decompress(raw[pos + 4:pos + 4 + n])
        pos += 4 + n
    return out


def write_iwa(data: bytes) -> bytes:
    out = bytearray()
    for k in range(0, len(data), 65536):
        block = snappy_literal(data[k:k + 65536])
        out += b"\x00" + len(block).to_bytes(3, "little") + block
    return bytes(out)


def fields(buf, start: int = 0, end: int | None = None):
    """The protobuf fields in BUF[START:END] as (number, wire type, value start, value end), with offsets into BUF."""
    pos, end = start, len(buf) if end is None else end
    while pos < end:
        key, pos = varint(buf, pos)
        number, wire = key >> 3, key & 7
        if wire == 0:
            _, after = varint(buf, pos)
            yield number, wire, pos, after
        elif wire == 1:
            yield number, wire, pos, pos + 8
            after = pos + 8
        elif wire == 2:
            n, pos = varint(buf, pos)
            yield number, wire, pos, pos + n
            after = pos + n
        elif wire == 5:
            yield number, wire, pos, pos + 4
            after = pos + 4
        else:
            raise ValueError(f"protobuf wire type {wire} is not supported")
        pos = after


def field(buf, start: int, end: int, number: int, wire: int):
    """The value span of the first field NUMBER in BUF[START:END] with wire type WIRE, or None."""
    return next(((s, e) for n, w, s, e in fields(buf, start, end) if n == number and w == wire), None)


def messages(data: bytearray):
    """The (type, start, end) of every message in the decompressed IWA DATA."""
    pos = 0
    while pos < len(data):
        n, pos = varint(data, pos)
        info_end = pos + n
        infos = [(s, e) for number, wire, s, e in fields(data, pos, info_end) if number == 2 and wire == 2]
        pos = info_end
        for s, e in infos:
            kind = field(data, s, e, 1, 0)
            length = field(data, s, e, 3, 0)
            typ = varint(data, kind[0])[0] if kind else None
            size = varint(data, length[0])[0] if length else 0
            yield typ, pos, pos + size
            pos += size


def set_outsets(data: bytearray, outsets: dict[str, float]) -> int:
    """Set in DATA, the decompressed IWA file of one slide, both outsets of each connection line whose name OUTSETS
    maps to an outset, and return how many lines changed. The outsets are fixed-size floats, so no length changes."""
    count = 0
    for typ, start, end in messages(data):
        if typ != CONNECTION_LINE:
            continue
        # connection line -> 1 shape -> 1 drawable -> 8 name, and shape -> 3 path source -> 7 connection line path
        shape = field(data, start, end, 1, 2)
        drawable = field(data, *shape, 1, 2) if shape else None
        name = field(data, *drawable, NAME, 2) if drawable else None
        source = field(data, *shape, 3, 2) if shape else None
        path = field(data, *source, 7, 2) if source else None
        if not (name and path):
            continue
        outset = outsets.get(bytes(data[name[0]:name[1]]).decode("utf-8", "replace"))
        if outset is None:
            continue
        for number in (3, 4):  # outset from the start object, outset to the end object
            span = field(data, *path, number, 5)
            if span:
                data[span[0]:span[1]] = struct.pack("<f", outset)
                count += 1
    return count // 2


def set_connection_outsets(key: pathlib.Path, outsets: dict[tuple[int, str], float]) -> int:
    """Give each connection line of the saved document KEY that OUTSETS maps by slide number and name to an outset
    that space between its ends and its objects, and return how many lines changed. Each slide's IWA file holds the
    title md-to-key names `md-to-key slide N`, which tells its slide. A document saved as a package is left alone."""
    if not zipfile.is_zipfile(key):
        return 0
    with zipfile.ZipFile(key) as src:
        items = [(info, src.read(info.filename)) for info in src.infolist()]
    count = 0
    rewritten = []
    for info, raw in items:
        if info.filename.endswith(".iwa") and info.filename.startswith("Index/Slide"):
            data = read_iwa(raw)
            slide = re.search(rb"md-to-key slide (\d+)", data)
            here = {name: gap for (n, name), gap in outsets.items() if slide and n == int(slide.group(1))}
            changed = set_outsets(data, here) if here else 0
            if changed:
                raw = write_iwa(bytes(data))
                count += changed
        rewritten.append((info, raw))
    if count:
        temporary = key.with_suffix(".key.tmp")
        with zipfile.ZipFile(temporary, "w") as out:
            for info, raw in rewritten:
                out.writestr(info, raw)
        temporary.replace(key)
    return count
