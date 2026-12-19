"""Independent plate comparison with a MuPDF CMYK device and active spot inks."""
import argparse
import json
from pathlib import Path
import random
import subprocess
import tempfile

import pymupdf as mu
from pymupdf import mupdf as m
from PIL import Image

from test_plates import BARS, SPOT, PROCESS, core, doc, proof


def reference(data, scale):
    with mu.open(stream=data, filetype="pdf") as source:
        page = source[0]
        obj = page.this
        seps = m.fz_page_separations(obj)
        # A null separation set disables MuPDF's overprint simulation,
        # even on a CMYK device with pure process colours.
        if m.fz_count_separations(seps) == 0:
            seps = m.fz_new_separations(1)
        names = list(PROCESS)
        for i in range(m.fz_count_separations(seps)):
            names.append(m.fz_separation_name(seps,i))
            m.fz_set_separation_behavior(seps,i,m.FZ_SEPARATION_SPOT)
        pix = m.fz_new_pixmap_from_page_with_separations(obj, m.fz_scale(scale,scale),
                                                        m.fz_device_cmyk(), seps, 0)
        raw = bytes(m.fz_pixmap_samples_memoryview(pix))
        assert m.fz_pixmap_components(pix) == len(names)
        return {name: raw[i::len(names)] for i,name in enumerate(names)}


def fixtures():
    randomizer = random.Random(2731)
    def components():
        return b" ".join(b"%.8f" % randomizer.random() for _ in PROCESS)
    def patches():
        return b"\n".join(components()+b" k %d %d 10 10 re f" % (x,y)
                          for y in range(0,90,10) for x in range(0,120,10))
    grid = patches()
    yield "grid", proof(grid), 1
    yield "spot", proof(grid+b"\n/Spot cs .4 scn 10 20 80 50 re f .75 scn 20 10 20 80 re f", extra=SPOT), 1
    yield "overprint", proof(grid+b"\n/OP gs 0 .6 .8 0 k 0 0 100 90 re f "
                             b"/Spot cs .35 scn 10 10 80 60 re f .12 scn 60 0 60 40 re f",BARS,SPOT), 1
    yield "stroking", proof(grid+b"\n/OP gs 0 0 .85 .6 K 6 w 8 8 60 60 re S", BARS), 1
    yield "blend", proof(grid+b"\n/H gs .15 .9 .52 .32 k 0 0 90 60 re f "
                         b"/M gs .8 .3 .1 .4 k 10 30 100 60 re f",
                         b"/H << /ca .45 >> /M << /BM /Multiply /ca .7 >>"), 3
    image = core.stream(randomizer.randbytes(12*9*4),
                        b"/Type /XObject /Subtype /Image /ColorSpace /DeviceCMYK /Width 12 /Height 9 /BitsPerComponent 8")
    yield "image", proof(grid+b"\n120 0 0 90 0 0 cm /I Do",extra=b"/XObject << /I 5 0 R >>",objects={5:image}), 1
    # Mixed process and spot names in an NChannel space. Alternate colours
    # are deliberately different from both printed tints.
    sep = SPOT.split(b"/Spot ",1)[1][:-3]
    mixed = (b"/ColorSpace << /D [/DeviceN [/Cyan /RedInk] /DeviceCMYK 6 0 R "
             b"<< /Subtype /NChannel /Colorants << /RedInk " + sep + b" >> "
             b"/Process << /ColorSpace /DeviceCMYK /Components [/Cyan /Magenta /Yellow /Black] >> >>] >>")
    fn = core.stream(b"{ pop pop .3 .2 .1 0 }", b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1 0 1]")
    mixed_grid = b"/D cs\n" + b"\n".join(b"%.8f %.8f scn %d %d 10 10 re f" %
        (randomizer.random(), randomizer.random(), x, y) for y in range(0,90,10) for x in range(0,120,10))
    for op in (False,True):
        yield ("devicen-overprint" if op else "devicen"), proof(
            grid+(b"\n/OP gs " if op else b"\n")+mixed_grid, BARS, mixed, {6:fn,5:b"null"}), 1
    mixed_space = mixed.split(b"/D ",1)[1][:-3]
    im = core.stream(randomizer.randbytes(12*9*2),
                     b"/Type /XObject /Subtype /Image /ColorSpace "+mixed_space+b" /Width 12 /Height 9 /BitsPerComponent 8")
    yield "devicen-image", proof(grid+b"\n120 0 0 90 0 0 cm /I Do", extra=mixed+b" /XObject << /I 5 0 R >>",
                                 objects={5:im,6:fn}), 1
    axial = (b"<< /ShadingType 2 /ColorSpace "+mixed_space+b" /Coords [0 0 120 0] "
             b"/Function << /FunctionType 2 /Domain [0 1] /C0 [0 1] /C1 [1 0] /N 1 >> >>")
    yield "devicen-gradient", proof(b"/S sh",extra=mixed+b" /Shading << /S 5 0 R >>",objects={5:axial,6:fn}), 3
    for isolated in (False,True):
        gs = b"/ExtGState << /M << /ca .45 >> >>"
        group = (b"/Group << /S /Transparency " +
                 (b"/I true /CS /DeviceCMYK" if isolated else b"") + b" >>")
        form = core.stream(b"/M gs /D cs .8 .6 scn 10 10 80 50 re f .4 .8 scn 40 30 70 50 re f",
                           b"/Subtype /Form /BBox [0 0 120 90] /Resources << "+mixed+gs+b" >> "+group)
        yield "devicen-group-%d" % isolated, proof(grid+b"\n/F Do",extra=mixed+b" /XObject << /F 5 0 R >>",
                                                   objects={5:form,6:fn}), 3
    for isolated, knockout in ((False,False),(True,False),(True,True),(False,True)):
        group = (b"/Group << /S /Transparency /I " + str(isolated).lower().encode() + b" /K " +
                 str(knockout).lower().encode() + (b" /CS /DeviceCMYK" if isolated else b"") + b" >>")
        form = core.stream(b".6 .3 .1 .8 k 10 10 80 50 re f /Half gs .2 .8 .4 .1 k 40 30 70 50 re f",
                           b"/Subtype /Form /BBox [0 0 120 90] /Resources << /ExtGState << /Half << /ca .5 >> >> >> "+group)
        yield "group-%d%d" % (isolated, knockout), proof(grid+b"\n/F Do",extra=b"/XObject << /F 5 0 R >>",objects={5:form}), 3


def compare():
    cases = []
    with tempfile.TemporaryDirectory() as work:
        source = Path(work)/"test.pdf"
        for name,data,tolerance in fixtures():
            source.write_bytes(data)
            for scale in (1,2):
                channels = reference(data, scale)
                for ink,expected in channels.items():
                    target = Path(work)/f"proof-{len(cases)}.png"
                    result = subprocess.run([*core.CHECK,"plate",source,"1",ink,str(72*scale),target],
                                            capture_output=True, timeout=30)
                    if result.returncode:
                        raise ValueError(name, ink, result.stderr)
                    with Image.open(target) as plane:
                        values = plane.convert("L").tobytes()
                    assert len(values) == len(expected)
                    diffs = [abs(255-g-e) for g,e in zip(values,expected)]
                    maxerr = max(diffs)
                    i = diffs.index(maxerr)
                    cases.append(dict(name=name,scale=scale,colorant=ink,count=len(values),maximum=maxerr,
                                      mae=sum(diffs)/len(values),outside=sum(d>tolerance for d in diffs),
                                      tolerance=tolerance,extreme=[expected[i],255-values[i],i%(120*scale),i//(120*scale)]))
    return dict(pymupdf=mu.VersionBind,cases=cases)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path,required=True)
    file = cli.parse_args().out
    results = compare()
    file.write_text(json.dumps(results,indent=2)+"\n", encoding="utf-8")
    failures = [r for r in results["cases"] if r["outside"]]
    print(len(results["cases"]),"plates,",sum(c["count"] for c in results["cases"]),"samples,",
          len(failures),"outside tolerance",sorted(set(r["name"] for r in failures)))
    raise SystemExit(int(bool(failures)))
