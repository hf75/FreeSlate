"""Build the PDF CMap resource from Adobe mapping data. Uses Python 3.10+ and local inputs.

Pass a directory containing these two checkouts as the only argument.
https://github.com/adobe-type-tools/cmap-resources   f5cf3bca7fdfeaceb77aa82847e974f2306c20b4
https://github.com/adobe-type-tools/mapping-resources-pdf   2dd5e53fb74a01718b9dfd448a0d1cce6fff2aa5

The Adobe BSD license is reproduced in src/FreeSlate/Pdf/PdfFonts-NOTICE.txt.
ISO 32000-1 Table 118, ISO 32000-2 Table 116, plus the three published
Unicode encodings for Adobe-KR-9 and reverse Unicode mappings for all five
collections. No PostScript execution.
"""
from pathlib import Path
import re
import struct
import sys
import zlib

FAMILIES = {
    "GB1-6": "GB-EUC GBpc-EUC GBK-EUC GBKp-EUC GBK2K UniGB-UCS2 UniGB-UTF16",
    "CNS1-7": "B5pc HKscs-B5 ETen-B5 ETenms-B5 CNS-EUC UniCNS-UCS2 UniCNS-UTF16",
    "Japan1-7": "83pv-RKSJ-H 90ms-RKSJ 90msp-RKSJ 90pv-RKSJ-H Add-RKSJ EUC Ext-RKSJ H V UniJIS-UCS2 UniJIS-UCS2-HW UniJIS-UTF16",
    "KR-9": "UniAKR-UTF8-H UniAKR-UTF16-H UniAKR-UTF32-H",
    "Korea1-2": "KSC-EUC KSCms-UHC KSCms-UHC-HW KSCpc-EUC-H UniKS-UCS2 UniKS-UTF16",
}


def string(text):
    """Short BinaryReader.ReadString field."""
    data = text.encode("utf-8")
    assert len(data) < 128
    return bytes([len(data)]) + data


def parsed(source):
    for count, kind, body in re.findall(r"(\d+) begin(\w+)\s+(.*?)end\2", source, re.S):
        lines = body.strip().splitlines()
        assert len(lines) == int(count)
        for line in lines:
            fields = re.findall(r"<[0-9a-fA-F]+>|\d+", line.partition("%")[0])
            assert len(fields) == (3 if kind.endswith("range") and kind != "codespacerange" else 2)
            width = (len(fields[0]) - 2) // 2
            start = int(fields[0][1:-1], 16)
            end = int(fields[1][1:-1], 16) if kind.endswith("range") else start
            yield kind, width, start, end, fields[-1]


def encoding(source, collection):
    use = re.search(r"^/(\S+)\s+usecmap", source, re.M)
    data = string(collection) + string(use[1] if use else "")
    spaces, ranges = [], []
    for kind, width, start, end, target in parsed(source):
        if kind == "codespacerange":
            spaces.append(struct.pack("<BII", width, start, end))
        elif kind in ("cidchar", "cidrange"):
            ranges.append((width, start, end, int(target)))
        else:
            assert kind == "notdefrange"
            # Keep fallback ranges separate so a local character mapping
            # overrides an inherited notdef. Its CID does not increment.
            ranges.append((width | 128, start, end, int(target)))
    ranges.sort()
    for a, b in zip(ranges, ranges[1:]):
        assert a[0] != b[0] or a[2] < b[1]
    data += bytes([len(spaces)]) + b"".join(spaces)
    data += struct.pack("<I", len(ranges))
    return data + b"".join(struct.pack("<BIIH", *r) for r in ranges)


def unicode_table(source):
    chars = {}
    for kind, width, start, end, target in parsed(source):
        if kind == "codespacerange":
            continue
        assert kind in ("bfchar", "bfrange") and width == 2
        value = bytes.fromhex(target[1:-1])
        for cid in range(start, end + 1):
            code = int.from_bytes(value, "big") + cid - start
            chars[cid] = code.to_bytes(len(value), "big").decode("utf-16-be")
    count = max(chars) + 1
    return struct.pack("<I", count) + b"".join(string(chars.get(i, "")) for i in range(count))


def records(root):
    for family, prefixes in FAMILIES.items():
        folder = root / "cmap-resources" / ("Adobe-" + family) / "CMap"
        collection = family.partition("-")[0]
        for prefix in prefixes.split():
            names = [prefix] if len(prefix) == 1 or prefix.endswith("-H") else [prefix + "-H", prefix + "-V"]
            for name in names:
                yield name, encoding((folder / name).read_text(encoding="ascii"), collection)
        name = "Adobe-" + collection + "-UCS2"
        yield name, unicode_table((root / "mapping-resources-pdf" / "pdf2unicode" / name).read_text(encoding="ascii"))


if __name__ == "__main__":
    output = Path(__file__).resolve().parents[2] / "src/FreeSlate/Resources/PdfCMaps.bin"
    data = bytearray()
    for name, record in records(Path(sys.argv[1])):
        compressed = zlib.compress(record, 9)
        data += string(name) + struct.pack("<I", len(compressed)) + compressed
    output.write_bytes(data)
    print(f"{output.name} ({len(data)} bytes)")
