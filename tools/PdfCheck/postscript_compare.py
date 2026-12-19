"""Independent Level 3 check. The interpreter receives only locally generated jobs."""
import argparse
import json
from pathlib import Path
import subprocess
import sys
import zlib

from PIL import Image,ImageChops

import test_pdf as core
import test_document as doc
from test_postscript import TestPostScript,blended,marks,pages
from test_prepress import sheet,SPOTS
from test_validation import base


def ramps():
    rows = bytearray()
    for i in range(32):
        for x in range(256):
            row = ([(x,0,0),(0,x,0),(0,0,x),(x,x,x),
                    (x,255-x,(3*x)%256),(255,x,0),(x,0,255),(0,255,x)])[i//4]
            rows.extend(row)
    return base(b"q 256 0 0 32 0 0 cm /A Do Q",{
        2:core.PAGES.replace(b"120 90",b"256 32"),
        3:doc.page(b"/Resources << /XObject << /A 5 0 R >> >>"),
        5:core.stream(zlib.compress(rows),b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB "
                      b"/Width 256 /Height 32 /BitsPerComponent 8 /Interpolate false /Filter /FlateDecode")},True)


def cie():
    return base(b"/C cs 0.3 0.8 0.1 sc 0 0 120 90 re f /G gs 0.8 0.1 0.2 sc 0 0 60 90 re f",{
        3:doc.page(b"/Resources << /ColorSpace << /C 5 0 R >> /ExtGState << /G << /ca .75 >> >> >> "
                   b"/Group << /S /Transparency /CS 5 0 R >>"),
        5:b"[/CalRGB << /WhitePoint [.95047 1 1.08883] /Gamma [2.2 2.2 2.2] "
          b"/Matrix [.4124 .2126 .0193 .3576 .7152 .1192 .1805 .0722 .9505] >>]"})


def compare(interpreter,case,data,options,dpi):
    sample = TestPostScript()
    sample.setUp()
    try:
        originals = sample.write(data,Dpi=dpi,**options)
        job = sample.out/"job.ps"
        job.write_bytes(sample.ps)
        result = subprocess.run([interpreter,"-q","-dSAFER","-dNOPAUSE","-dBATCH","-sDEVICE=png16m",
                                 f"-r{dpi}","-sOutputFile=paint-%03d.png","job.ps"],
                                capture_output=True,timeout=60,cwd=sample.out)
        if result.returncode:
            raise RuntimeError((result.stdout+result.stderr)[:1500].decode("utf-8","replace"))
        outputs = sorted(sample.out.glob("paint-*.png"))
        if len(outputs)!=len(originals):
            raise ValueError(f"{case} wrong page count")
        for idx,(page,expected,path) in enumerate(zip(sample.report,originals,outputs,strict=True)):
            with Image.open(path) as actual:
                # The writer oversamples partial edge pixels. Ghostscript
                # rounds PageSize to device pixels. Cropped test pages are
                # uniformly painted, so no resampling tolerance is needed.
                if abs(page["Width"]*dpi/72-actual.width)>.501 or abs(page["Height"]*dpi/72-actual.height)>.501:
                    raise ValueError(f"{case} wrong page dimensions {actual.size}")
                box = (0,0,min(actual.width,expected.width),min(actual.height,expected.height))
                diff = ImageChops.difference(actual.convert("RGB").crop(box),expected.crop(box))
                hist = diff.histogram()
                samples = sum(hist)
                error = sum((i%256)*v for i,v in enumerate(hist))
                worst = max(i%256 for i,v in enumerate(hist) if v)
                yield dict(case=case,dpi=dpi,occurrence=idx+1,width=actual.width,height=actual.height,
                           samples=samples,absoluteError=error,maximum=worst,
                           above3=sum(v for i,v in enumerate(hist) if i%256>3))
    finally:
        sample.doCleanups()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--gs",type=Path,required=True,help="Local Ghostscript console executable")
    parser.add_argument("--out",type=Path,required=True)
    opt = parser.parse_args()
    interpreter = opt.gs.resolve(strict=True)
    version = subprocess.check_output([interpreter,"--version"],timeout=20).decode().strip()
    cases = [("1.7-alpha",blended(),{}),("2.0-alpha",blended(True),{}),("CalRGB",cie(),{}),
             ("ramps",ramps(),{}),("annotations",marks(),{}),("rotated",pages(),{"Pages":[2,1,2]})]
    rose = sheet(b"/Rose cs 1 scn 0 0 120 90 re f",SPOTS)
    cases.extend([("alternate",rose,{}),("spot",rose,{"SpotColors":{"Rose":0x0080ff}}),
                  ("process",rose,{"SpotColors":{}})])
    rows = []
    for dpi in (72,144,288):
        for k,data,options in cases:
            rows.extend(compare(interpreter,k,data,options,dpi))
    summary = dict(ghostscript=version,jobs=len(cases)*3,pages=len(rows),samples=sum(r["samples"] for r in rows),
                   maximum=max(r["maximum"] for r in rows),absoluteError=sum(r["absoluteError"] for r in rows),
                   above3=sum(r["above3"] for r in rows))
    opt.out.write_text(json.dumps({**summary,"details":rows},indent=2)+"\n",encoding="utf-8")
    print(summary)
    return int(summary["above3"]!=0)


if __name__=="__main__":
    sys.exit(main())
