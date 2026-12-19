"""Independent colour and PDF function checks for static export."""
from argparse import ArgumentParser
from bisect import bisect_right
from collections import Counter
import json
import math
from pathlib import Path
import struct
import subprocess
import tempfile

import numpy as np
from PIL import Image
import pymupdf as mu
import pypdf

import test_pdf as core
from test_document import page
from test_validation import base


def ramp(start, end, exponent):
    return (b"<< /FunctionType 2 /Domain [0 1] /N "+str(exponent).encode()+
            b" /C0 ["+start+b"] /C1 ["+end+b"] >>")


def source(curve, radial, modern):
    fn = ramp(b"1 0 0",b"0 0 1",curve if curve!="step" else 1)
    if curve=="step":
        fn = (b"<< /FunctionType 3 /Domain [0 1] /Bounds [0.37] /Functions [" + fn +
              ramp(b"0 1 0",b"1 0 0",1) + b"] /Encode [0 1 0 1] >>")
    axes = b"/ShadingType 3 /Coords [256 48 0 256 48 256]" if radial else b"/ShadingType 2 /Coords [0 0 512 0]"
    return base(b"/S sh", {3:page(b"/MediaBox [0 0 512 96] /Resources << /Shading << /S 5 0 R >> >>"),
                           5:b"<< /ColorSpace /DeviceRGB /Extend [true true] "+axes+b" /Function 6 0 R >>",6:fn},
                v20=modern)


def target(curve,t):
    if curve=="step":
        if t>=.37:
            v = (t-.37)/.63
            return v,1-v,0
        v = t/.37
    else:
        v = t**curve
    return 1-v,0,v


def compile_function(fn, counts):
    kind = fn["/FunctionType"]
    counts[str(kind)] += 1
    domain = list(map(float,fn["/Domain"]))
    if kind==2:
        a,b = list(map(float,fn["/C0"])),list(map(float,fn["/C1"]))
        power = float(fn["/N"])
        return lambda t: [x+(y-x)*t**power for x,y in zip(a,b,strict=True)]
    if kind==0:
        n, = fn["/Size"]
        if fn["/BitsPerSample"]!=16 or fn.get("/Order",1)!=1:
            raise ValueError("Unexpected sampled function encoding")
        decode = list(map(float,fn["/Decode"]))
        table = [[decode[2*j]+(decode[2*j+1]-decode[2*j])*c/65535 for j,c in enumerate(sample)]
                 for sample in struct.iter_unpack(">HHH",fn.get_data())]
        if len(table)!=n:
            raise ValueError("Wrong number of samples")
        def sampled(t):
            r = t*(n-1)
            lo,hi = math.floor(r),math.ceil(r)
            return [a+(b-a)*(r-lo) for a,b in zip(table[lo],table[hi],strict=True)]
        return sampled
    if kind!=3:
        raise ValueError("Unexpected export function")
    bounds = list(map(float,fn["/Bounds"]))
    encode = list(map(float,fn["/Encode"]))
    edges = [domain[0],*bounds,domain[1]]
    children = [compile_function(item.get_object(),counts) for item in fn["/Functions"]]
    if len(children)>256 or len(bounds)+1!=len(children) or len(encode)!=2*len(children):
        raise ValueError("Non-portable interval table")
    def stitched(t):
        k = bisect_right(bounds,t)
        if edges[k]==edges[k+1]:
            return children[k](encode[k*2])
        factor = (t-edges[k])/(edges[k+1]-edges[k])
        a,b = encode[k*2:k*2+2]
        return children[k](a+(b-a)*factor)
    return stitched


def render(path, dpi):
    with mu.open(path) as doc:
        mu.TOOLS.mupdf_warnings(reset=True)
        pix = doc[0].get_pixmap(dpi=dpi,alpha=False)
        fast = np.frombuffer(pix.samples,dtype=np.uint8).reshape((pix.height,pix.width,3)).copy()
        if mu.TOOLS.mupdf_warnings(reset=True):
            raise ValueError("MuPDF rendering issue")
    result = subprocess.run(["pdftoppm","-singlefile","-r",str(dpi),"-png",path,path.with_suffix("")],
                            timeout=30,capture_output=True,check=True)
    if result.stderr:
        raise ValueError(result.stderr[:240])
    with Image.open(path.with_suffix(".png")) as png:
        second = np.asarray(png.convert("RGB"))
    return {"mupdf":fast,"poppler":second}


def compare(work):
    counts,errors,functions = Counter(),Counter(),Counter()
    for modern in (False,True):
        for radial in (False,True):
            for curve in (1,2,0.5,"step"):
                name = str(curve)
                original = work/"source.pdf"
                original.write_bytes(source(curve,radial,modern))
                exported = work/f"copy-{counts['copies']}.pdf"
                subprocess.run([*core.CHECK,"static-copy",original,exported,*(["--pdf20"] if modern else [])],
                               timeout=60,check=True,capture_output=True)
                counts["copies"] += 1
                read = pypdf.PdfReader(exported,strict=True)
                pattern, = read.pages[0]["/Resources"]["/Pattern"].values()
                shading = pattern.get_object()["/Shading"]
                evaluator = compile_function(shading["/Function"],functions)
                for i in range(4097):
                    t = i/4096
                    expected = target(curve,t)
                    actual = evaluator(t)
                    difference = max(abs(a-b) for a,b in zip(expected,actual,strict=True))*255
                    errors["function-"+name] = max(errors["function-"+name], difference)
                    counts["functionInputs"] += 1
                for dpi in (72,144):
                    reference,actual = render(original,dpi),render(exported,dpi)
                    for engine,a in reference.items():
                        b = actual[engine]
                        diff = np.abs(a.astype(np.int16)-b).max(axis=-1)
                        counts["pixels-"+engine] += diff.size
                        counts["above4-"+engine] += int(np.count_nonzero(diff>4))
                        errors[engine+"-"+name] = max(errors[engine+"-"+name],int(diff.max()))
                        counts["sum-"+engine] += int(diff.sum())
                        if curve=="step":
                            y,x = np.indices(diff.shape)
                            radius = np.hypot(x+.5-diff.shape[1]/2,y+.5-diff.shape[0]/2) if radial else x+.5
                            far = np.abs(radius-(.37*(256 if radial else 512))*dpi/72)>3
                            errors[engine+"-step-interior"] = max(errors[engine+"-step-interior"],int(diff[far].max()))
                            counts["stepInteriorAbove4-"+engine] += int(np.count_nonzero(diff[far]>4))
    return dict(counts=counts,functionCounts=functions,maxErrors=errors,mu=mu.VersionBind,pypdf=pypdf.__version__,
                poppler=subprocess.run(["pdftoppm","-v"],capture_output=True,check=True).stderr.decode().splitlines()[0])


if __name__=="__main__":
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as work:
        result = compare(Path(work))
    print(json.dumps(result))
    args.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    if max(result["maxErrors"].values()) > 1:
        raise SystemExit("Gradient differs by more than one 8-bit channel value")
