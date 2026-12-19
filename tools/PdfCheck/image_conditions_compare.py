"""Independent codecs, COS readers and geometry checks for unused image XObjects."""
import argparse
from collections import Counter
import hashlib
import io
import json
from pathlib import Path
import random
import subprocess
import tempfile

import PIL
from PIL import Image, features
import pymupdf as mu
import pypdf
from shapely.geometry import LineString, box
import shapely
import test_pdf as core
from test_image_samples import image, hidden


def proxy(second,i):
    if second:
        crop=[i%9,i%11,64 if i%2==0 else 65,32]
        return core.stream(b"",b"/Subtype /Form /BBox [0 0 1 1] /Resources << >> "
                           b"/OPI << /2.0 << /Version 2.0 /F (proof) /Size [64 32] /CropRect "+
                           str(crop).replace(",","").encode()+b" >> >>")
    # Translate, skew or reflect. In half the cases perturb one vertex.
    x,y,a,b=i-30,i%7,(-1 if i%3==0 else 1)*(1+i%19),1+i%31
    pts=[x,y,x+2,y+b,x+2+a,y+b,x+a,y+i%2]
    attrs=(b"/OPI << /1.3 << /Version 1.3 /F (full) /Size [40 30] /CropRect [0 0 40 30] "
           b"/Position "+str(pts).replace(",","").encode()+b" >> >>")
    return image(b"\0",extra=attrs)


def run():
    totals=Counter()
    rng=random.Random(926041)
    versions=dict(pillow=PIL.__version__,openjpeg=features.version("jpg_2000"),jpeg=features.version("jpg"),
                  pymupdf=mu.VersionBind,pypdf=pypdf.__version__,shapely=shapely.__version__)
    with tempfile.TemporaryDirectory() as working:
        source=Path(working)/"unused.pdf"

        def native(doc,expected):
            source.write_bytes(doc)
            proc=subprocess.run([*core.CHECK,"validate",source],capture_output=True,timeout=60)
            report=json.loads(proc.stdout)
            assert proc.returncode==int(bool(expected)) and report["OmittedIssues"]==0 and not report["Recovered"]
            actual=Counter((i["ObjectNumber"],i["Code"]) for i in report["Issues"] if i["Severity"]!="Warning")
            assert actual==expected,(list((actual-expected).items())[:12],list((expected-actual).items())[:12])
            assert source.read_bytes()==doc
            totals["cases"]+=1
            totals["violations"]+=sum(actual.values())
            return report["Images"]

        for modern in (False,True):
            for second in (False,True):
                pdf=hidden(modern,*[proxy(second,i) for i in range(128)])
                reader=pypdf.PdfReader(io.BytesIO(pdf))
                with mu.open(stream=pdf,filetype="pdf") as check:
                    expected=Counter()
                    for i in range(5,133):
                        version="/2.0" if second else "/1.3"
                        data=reader.get_object(i)["/OPI"][version]
                        field="CropRect" if second else "Position"
                        values=[int(v) for v in data["/"+field]]
                        t,raw=check.xref_get_key(i,"OPI"+version+"/"+field)
                        assert t=="array" and values==list(map(int,raw[1:-1].split()))
                        if second:
                            shape=box(0,0,*data["/Size"])
                            valid=shape.covers(box(*values))
                            reason="opi.crop"
                        else:
                            pts=list(zip(values[::2],values[1::2]))
                            first=LineString(pts[::2]).interpolate(0.5,normalized=True)
                            last=LineString(pts[1::2]).interpolate(0.5,normalized=True)
                            valid=first.distance(last)<1e-10
                            reason="opi.position"
                        if not valid:
                            expected[i,reason]+=1
                        totals["opi20" if second else "opi13"]+=1
                native(pdf,expected)
            for jpeg in (True,False):
                frames=[]
                for i in range(96):
                    w,h=8+i%17,8+i%11
                    channels=3 if i&2 else 1
                    bitmap=Image.frombytes("RGB" if channels==3 else "L",(w,h),rng.randbytes(w*h*channels))
                    out=io.BytesIO()
                    if jpeg:
                        bitmap.save(out,format="JPEG",progressive=bool(i&4),quality=89)
                    else:
                        bitmap.save(out,format="JPEG2000",irreversible=False)
                    entries=b"/Filter /DCTDecode" if jpeg else b"/Filter /JPXDecode"
                    if not jpeg:
                        entries+=b" /Mask ["+b"0 %d "%(256 if i&8 else 255)*channels+b"]"
                    frames.append(image(out.getvalue(),w+(i&1),h,b"/DeviceRGB" if channels==3 else b"/DeviceGray",
                                        8 if jpeg else (16 if i&4 else 1),entries))
                pdf=hidden(modern,*frames)
                reader=pypdf.PdfReader(io.BytesIO(pdf))
                expected=Counter()
                with mu.open(stream=pdf,filetype="pdf") as check:
                    for i in range(5,5+len(frames)):
                        obj=reader.get_object(i)
                        codestream=check.xref_stream_raw(i)
                        assert hashlib.sha256(obj.get_data()).digest()==hashlib.sha256(codestream).digest()
                        with Image.open(io.BytesIO(codestream)) as picture:
                            picture.load()
                            if picture.size!=(obj["/Width"],obj["/Height"]):
                                expected[i,"DctDimensions" if jpeg else "JpxDimensions"]+=1
                            if not jpeg:
                                assert picture.mode in ("L","RGB")
                                if max(obj["/Mask"])>255:
                                    expected[i,"image.keyRange"]+=1
                                totals["colourKeys"]+=1
                            totals["jpeg" if jpeg else "jpeg2000"]+=1
                stats=native(pdf,expected)
                assert stats["Jpeg" if jpeg else "Jpeg2000"]==len(frames) and not stats["Unverified"]
    return dict(counts=totals,versions=versions)


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    args=parser.parse_args()
    result=run()
    args.out.write_text(json.dumps(result,indent=2)+"\n")
    print(result)
