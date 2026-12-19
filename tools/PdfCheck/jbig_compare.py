"""Compare PDF JBIG2 decoding with the ITU-T T.88 Annex K reconstructions.

Supply the original ITU archive. Only the data subarchive is opened. Do not
redistribute the test images or run the bundled example programs.
"""
import argparse
import io
import json
from pathlib import Path
import struct
import subprocess
import tempfile
import zipfile

from PIL import Image, ImageChops
import test_pdf as core


def read_packets(data):
    """Split the Annex K sequential files into PDF globals and page segments."""
    if data[:8] != b"\x97JB2\r\n\x1a\n" or not data[8] & 1:
        raise ValueError("Expected sequential T.88 file")
    pos = 9 if data[8] & 2 else 13
    pages = {}
    while pos < len(data):
        start = pos
        num, flags, count = struct.unpack_from(">IBB", data, pos)
        pos += 5
        count >>= 5
        if count == 7:
            count = struct.unpack_from(">I", data, pos)[0] & 0x1fffffff
            pos += 4 + (count + 8) // 8
        else:
            pos += 1
        pos += count * (1 if num <= 256 else 2 if num <= 65536 else 4)
        width = 4 if flags & 64 else 1
        page = int.from_bytes(data[pos:pos + width], "big")
        header = data[start:pos] + int(bool(page)).to_bytes(width, "big")
        pos += width
        length = struct.unpack_from(">I", data, pos)[0]
        if pos + 4 + length > len(data):
            raise ValueError("Unexpected packet length")
        kind = flags & 63
        if kind not in (49, 51):
            pages.setdefault(page, []).append((kind, header + data[pos:pos + 4 + length]))
        pos += 4 + length
    return pages


def embed(width, height, packets, number):
    image = b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /BitsPerComponent 1 "
    image += b"/Width %d /Height %d /Filter /JBIG2Decode" % (width, height)
    extra = {2: core.PAGES.replace(b"120 90", b"%d %d" % (width, height)),
             3: core.PAGE.replace(b"/Contents", b"/Resources << /XObject << /I 5 0 R >> >> /Contents")}
    if 0 in packets:
        image += b" /DecodeParms << /JBIG2Globals 6 0 R >>"
        extra[6] = core.stream(b"".join(v for k, v in packets[0]))
    extra[5] = core.stream(b"".join(v for k, v in packets[number]), image)
    pdf = core.pdf(b"q %d 0 0 %d 0 0 cm /I Do Q" % (width, height), extra).replace(b"%PDF-1.7", b"%PDF-2.0")


    return pdf.replace(b"/Root 1 0 R", b"/Root 1 0 R /ID [<12ab34cd12ab34cd12ab34cd12ab34cd><12ab34cd12ab34cd12ab34cd12ab34cd>]")


def compare(packets, page, case, variant, expected, out, error=None):
    """Report a rejection separately from a pixel comparison. No image fallback."""
    width, height = expected.size
    source = out / "input.pdf"
    source.write_bytes(embed(width, height, packets, page))
    run = subprocess.run([*core.CHECK, "validate", source], capture_output=True, timeout=60)
    issues = sorted({v["Code"] for v in json.loads(run.stdout)["Issues"]})
    run = subprocess.run([*core.CHECK, "render", source, out, "72", "1"],
                         capture_output=True, timeout=60)
    result = dict(case=case, variant=variant, issues=issues, passed=False)
    if error:
        # TT8 uses colour, and must not silently produce a monochrome page.
        rejected = (run.returncode != 0 and b"Invalid JBIG2" in run.stderr if error == "ImagePayload"
                    else not run.returncode and "JBIG2 colour" in str(json.loads(run.stdout)["Warnings"]))
        result.update(expected=error, passed=bool(error in issues and rejected))
        return result
    run.check_returncode()
    warnings = json.loads(run.stdout)["Warnings"]
    with Image.open(out / "page-1.png") as actual:
        if actual.size != expected.size:
            raise ValueError(f"{case} rendered at a different size")
        delta = ImageChops.difference(expected, actual.convert("RGB"))
        r, g, b = delta.split()
        difference = width * height - ImageChops.lighter(ImageChops.lighter(r, g), b).histogram()[0]
    result.update(pixels=width * height, different=difference,
                  passed=not difference and not issues and not warnings)
    return result


def examples(samples, name, out):
    packets = read_packets(samples.read(name))
    number = int(Path(name).stem.split("_TT")[-1])
    for page in sorted(set(packets) - {0}):
        case = f"{Path(name).stem}_TT{page - 1:02}"
        with Image.open(io.BytesIO(samples.read(Path(name).with_name(case + ".bmp").as_posix()))) as bmp:
            expected = bmp.convert("RGB")
        first = number == 1 and page == 1
        missing = 2 <= number <= 7
        error = "jbig2.color" if number == 8 else "ImagePayload" if first or missing else None
        yield compare(packets, page, case, "original", expected, out, error)
        if first:
            # The TT1 file starts its ID table with 11 00. T.88 Annex H
            # offset 009B assigns codes to run lengths 1 and 2, not 0 and 1.
            kind, original = packets[page][2]
            assert kind == 7 and original[38:40] == b"\x11\x00"
            corrected = list(packets[page])
            corrected[2] = kind, original[:38] + b"\x01\x10" + original[40:]
            yield compare({**packets, page: corrected}, page, case, "annex-H-table", expected, out)
        if missing:
            # The TT2–TT7 text segments encode five instances but refer to
            # no symbol dictionary. Check the independent generic region by
            # dropping both the text and its dictionary, then removing just
            # its declared rectangle from the expected bitmap.
            text = next(v for k, v in packets[page] if k == 7)
            assert text[5] >> 5 == 0 and int.from_bytes(text[30:34], "big") == 5
            w, h, x, y = struct.unpack_from(">IIII", text, 11)
            expected.paste("white", (x, y, x + w, y + h))
            generic = [packet for packet in packets[page] if packet[0] in (48, 39)]
            assert len(generic) == 2
            yield compare({page: generic}, page, case, "generic-only", expected, out)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive", type=Path)
    args = parser.parse_args()
    outcomes = []
    with zipfile.ZipFile(args.archive) as itu, tempfile.TemporaryDirectory() as output:
        data = itu.read("Software/JBIG2_ConformanceData-A20180829.zip")
        with zipfile.ZipFile(io.BytesIO(data)) as samples:
            for name in sorted(samples.namelist()):
                if name.endswith(".jb2"):
                    for case in examples(samples, name, Path(output)):
                        print(json.dumps(case))
                        outcomes.append(case["passed"])
    return 0 if all(outcomes) and len(outcomes) == 19 else 1


if __name__ == "__main__":
    raise SystemExit(main())
