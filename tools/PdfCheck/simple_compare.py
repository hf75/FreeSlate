"""Independent PDF simple font evidence. Uses ReportLab and FontTools, never a system font file as output."""
from collections import Counter
import json
from pathlib import Path
import subprocess
import sys
import tempfile

import fontTools
from fontTools import agl
import reportlab
from reportlab.pdfbase import _fontdata as reference

import test_pdf as core


def cases():
    for enc in reference.encodings:
        if enc == "PDFDocEncoding":
            continue
        base = {"SymbolEncoding":"Symbol","ZapfDingbatsEncoding":"ZapfDingbats"}.get(enc,"Helvetica")
        options = "" if enc in ("SymbolEncoding","ZapfDingbatsEncoding","StandardEncoding") else "/Encoding /"+enc
        yield enc, base, options, list(reference.encodings[enc]), "encoding"
    for base in reference.standardFonts:
        names = sorted(reference.widthsByFontGlyph[base])
        for i in range(0,len(names),256):
            seq = names[i:i+256]
            yield base,base,"/Encoding << /Differences [0 /"+ " /".join(seq)+"] >>",seq,"metric"
    names = sorted(agl.LEGACY_AGL2UV)
    for i in range(0,len(names),256):
        seq = names[i:i+256]
        yield "AGL","Helvetica","/Encoding << /Differences [0 /"+" /".join(seq)+"] >>",seq,"name"


def render(entries):
    objects = {}
    resources = []
    data = bytearray()
    for i,(_,base,options,names,_) in enumerate(entries):
        font = f"<< /Type /Font /Subtype /Type1 /BaseFont /{base} {options} >>".encode()
        key = f"/F{i}"
        objects[i+5] = font
        resources.append(f"{key} {i+5} 0 R")
        hexbytes = (bytes(range(len(names)))+bytes(1)).hex()
        data.extend(f"BT {key} 10 Tf 3 Tr 0 30 Td <{hexbytes}> Tj ET\n".encode())
    objects[3] = core.PAGE[:-2] + b"/Resources << /Font << "+ " ".join(resources).encode()+b" >> >> >>"
    return capture(core.pdf(bytes(data),objects))


def capture(document):
    with tempfile.TemporaryDirectory() as work:
        root = Path(work)
        pdf = root/"test.pdf"
        pdf.write_bytes(document)
        run = subprocess.run([*core.CHECK,"render",pdf,root,"72","1"],capture_output=True,timeout=120)
        if run.returncode:
            raise RuntimeError(run.stderr.decode())
        return json.loads((root/"page-1.json").read_bytes())["Glyphs"]


def installed(paths,checks,failures):
    """Compare local, embedding-permitted files without persisting the temporary PDF."""
    from fontTools.ttLib import TTFont
    for path in paths:
        path = Path(path)
        with TTFont(path) as tt:
            if "OS/2" in tt and tt["OS/2"].fsType & 0x202:
                raise ValueError(f"{path.name} does not permit outline embedding")
            symbolic = tt["cmap"].getcmap(3,1) is None
            cmap = tt["cmap"].getcmap(3,0 if symbolic else 1).cmap
            glyphs = tt.getReverseGlyphMap()
            units = tt["head"].unitsPerEm
            font = b"<< /Type /Font /Subtype /TrueType /BaseFont /Local /FontDescriptor 6 0 R /Encoding "
            desc = b"<< /Type /FontDescriptor /Flags 32 /FontFile2 7 0 R >>"
            if symbolic:
                desc = desc.replace(b"/Flags 32",b"/Flags 4")
            extra = {6:desc,7:core.stream(path.read_bytes())}
            # post format 3 has no names. FontTools synthesizes them in its glyph order.
            names = sorted(n for n in getattr(tt["post"],"extraNames",[]) if n in glyphs
                           and n.isascii() and n.isalnum() and len(n) < 70 and not agl.toUnicode(n))
            for enc in (["symbol"] if symbolic else ["WinAnsiEncoding","MacRomanEncoding","custom"]):
                if enc == "symbol":
                    seq = sorted((c & 255,n) for c,n in cmap.items() if c >> 8 in (0,0xf0,0xf1,0xf2))
                    encoding = b"<< /BaseEncoding /WinAnsiEncoding /Differences [65 /.notdef /A] >>"
                elif enc == "custom":
                    if not names:
                        continue
                    seq = list(enumerate(names[:256]))
                    encoding = ("<< /BaseEncoding /WinAnsiEncoding /Differences [0 /" +
                                " /".join(n for _,n in seq)+"] >>").encode()
                else:
                    seq = [(c,n) for c,n in enumerate(reference.encodings[enc]) if n]
                    encoding = b"/"+enc.encode()
                data = bytes(c for c,n in seq)+bytes(1)
                extra[3] = core.PAGE[:-2] + b"/Resources << /Font << /F 5 0 R >> >> >>"
                extra[5] = font+encoding+b" >>"
                page = capture(core.pdf(b"BT /F 10 Tf 3 Tr 0 30 Td <"+data.hex().encode()+b"> Tj ET",extra))
                assert len(page)==len(seq)+1
                for i,(code,n) in enumerate(seq):
                    uni = agl.toUnicode(n)
                    resolved = n if symbolic else cmap.get(ord(uni)) if len(uni)==1 else None
                    if resolved is None and n not in glyphs:
                        continue  # no unambiguous Unicode or post identity in the reference
                    resolved = resolved or n
                    want = glyphs[resolved]
                    got = page[i]["Id"]
                    checks["truetype-"+enc] += 1
                    if got != want:
                        failures.append(dict(kind=enc,case=path.name,code=code,name=n,want=want,got=got))
                    wantwidth = tt["hmtx"][resolved][0]*1000/units
                    gotwidth = (page[i+1]["X"]-page[i]["X"])*100
                    checks["hmtx"] += 1
                    if abs(gotwidth-wantwidth)>1e-4:
                        failures.append(dict(kind="hmtx",case=path.name,code=code,name=n,want=wantwidth,got=gotwidth))


def measure(paths=()):
    entries = list(cases())
    glyphs = render(entries)
    offset = 0
    checks = Counter()
    failures = []
    for label,base,_,names,kind in entries:
        for i,name in enumerate(names):
            current = glyphs[offset+i]
            if kind == "metric":
                want = reference.widthsByFontGlyph[base][name]
                got = round((glyphs[offset+i+1]["X"]-current["X"])*100,6)
            else:
                want = agl.toUnicode(name or ".notdef",isZapfDingbats=base=="ZapfDingbats")
                got = current["Text"]
            checks[kind] += 1
            if got != want:
                failures.append(dict(kind=kind,case=label,code=i,name=name,want=want,got=got))
        offset += len(names)+1
    assert offset==len(glyphs)
    installed(paths,checks,failures)
    return dict(installed=[Path(p).name for p in paths],fontTools=fontTools.__version__, reportLab=reportlab.Version, checks=checks,
                fonts=len(reference.standardFonts), mismatches=failures)


if __name__=="__main__":
    result = measure(sys.argv[2:])
    Path(sys.argv[1]).write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    print(result["checks"],len(result["mismatches"]),"mismatches",ascii(result["mismatches"][:4]))
    sys.exit(bool(result["mismatches"]))
