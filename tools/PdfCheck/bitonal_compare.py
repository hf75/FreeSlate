"""Compare synthetic, lossless CCITT and JBIG2 PDF XObjects with Ghostscript."""
import argparse
import json
from pathlib import Path
import random
import subprocess
from tempfile import TemporaryDirectory

from PIL import Image
import test_pdf as core
import test_jbig_writing as jb
import test_fax_writing as fax
from test_stream_writing import TestStreamWriting


def package(modern,frames):
    objects = {}
    kids = []
    for i,(width,height,codec,params,data) in enumerate(frames):
        page = 3+3*i
        kids.append(b"%d 0 R" % page)
        objects[page] = (b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 %d %d] /Contents %d 0 R "
                         b"/Resources << /XObject << /S %d 0 R >> >> >>" % (width,height,page+1,page+2))
        objects[page+1] = core.stream(b"q %d 0 0 %d 0 0 cm /S Do Q" % (width,height))
        attrs = (b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /BitsPerComponent 1 "
                 b"/Width %d /Height %d /Filter /%sDecode " % (width,height,codec.encode()))
        if params:
            attrs += b"/DecodeParms << /Columns %d /Rows %d /K %d /EndOfLine %s >>" % (
                width,height,params["/K"],b"true" if params["/K"]>=0 else b"false")
        objects[page+2] = core.stream(data,attrs)
    objects[2] = b"<< /Type /Pages /Kids [ "+b" ".join(kids)+b" ] /Count %d >>" % len(kids)
    return core.pdf(extra=objects).replace(b"%PDF-1.7",b"%PDF-2.0" if modern else b"%PDF-1.7",1)


def compare(interpreter,modern):
    sources = {}
    labels = {}
    rng = random.Random(7467)
    for w,h in ((13,16),(15,29),(24,17),(25,32),(128,45),(257,131),(512,513),
                (1279,1023),(1728,192),(2049,8),(2559,317),(4096,240)):
        stride = (w+7)//8
        data = bytearray(rng.randbytes(stride*h))
        for i in range(0,h,4):
            data[i*stride:(i+1)*stride] = bytes([i%255])*stride
        for i in range(stride-1,len(data),stride):
            data[i] |= (1<<((-w)%8))-1
        for k in (None,0,2,4,-1):
            name = f"w{w}k{k}"
            labels[name] = (w,h,"JBIG2" if k is None else "CCITTFax")
            sources[name] = (jb.encoded(bytes(data),w) if k is None
                             else fax.encoded(bytes(data),w,k,endOfLine=k>=0))
    case = TestStreamWriting()
    case.setUp()
    try:
        streams = case.write(modern,sources)
    finally:
        case.doCleanups()
    frames = [(*labels[key],streams[key][1],streams[key][0]) for key in sources]
    result = {}
    with TemporaryDirectory() as tmp:
        job = Path(tmp)/"scans.pdf"
        job.write_bytes(package(modern,frames))
        run = subprocess.run([interpreter,"-q","-dSAFER","-dBATCH","-dNOPAUSE","-sDEVICE=pnggray",
                              "-r72","-sOutputFile=scan-%d.png","scans.pdf"],cwd=tmp,
                             timeout=120,capture_output=True,check=True)
        if run.stderr: print(run.stderr.decode(errors="replace")[:400])
        for page,(key,(raw,_)) in enumerate(sources.items(),1):
            w,h,codec = labels[key]
            with Image.open(Path(tmp)/f"scan-{page}.png") as image:
                assert image.size==(w,h), (key,image.size)
                expected = Image.frombytes("1",(w,h),raw).convert("L").tobytes()
                actual = image.convert("L").tobytes()
                delta = sum(a!=b for a,b in zip(actual,expected,strict=True))
                entry = result.setdefault(codec,dict(pages=0,pixels=0,different=0,failures=[]))
                entry["pages"]+=1
                entry["pixels"]+=w*h
                entry["different"]+=delta
                if delta: entry["failures"].append([key,delta])
    return result


if __name__=="__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--gs",type=Path,required=True)
    parser.add_argument("--out",type=Path,required=True)
    args = parser.parse_args()
    tool = args.gs.resolve(strict=True)
    results = {v:compare(tool,v=="2.0") for v in ("1.7","2.0")}
    results["version"] = subprocess.check_output([tool,"--version"],text=True).strip()
    print(json.dumps(results))
    args.out.write_text(json.dumps(results,indent=2)+"\n",encoding="utf-8")
    raise SystemExit(any(r["different"] for v in ("1.7","2.0") for r in results[v].values()))
