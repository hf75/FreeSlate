"""Independent Annex F/G producer and raster comparison.

Uses pikepdf/libqpdf for generated files and PyMuPDF as the raster reference.
No external documents or network are needed for this comparison.
"""
import argparse
from collections import Counter
import itertools
import io
import json
from pathlib import Path
import subprocess
import tempfile

import pikepdf as qpdf
import pymupdf
from PIL import Image

from test_linear_layout import layout
import test_pdf as core


def produce(count,edition,streams,compressed,shared):
    buf=io.BytesIO()
    with qpdf.Pdf.new() as pdf:
        def form(commands):
            d=pdf.make_stream(commands)
            d.Type=qpdf.Name.XObject
            d.Subtype=qpdf.Name.Form
            d.BBox=[0,0,120,90]
            d.Resources=qpdf.Dictionary()
            return d
        bar=form(b"1 0 1 rg 0 10 120 18 re f")
        col=form(b"0 1 1 rg 4 18 18 36 re f")
        for i in range(count):
            page=pdf.add_blank_page(page_size=(120,90))
            color = [b"0 0 1",b"1 0 0",b"0 1 0",b"1 1 0"][i%4]
            paint = color+b" rg 0 0 120 90 re f "
            if shared:
                resource=qpdf.Dictionary(Bar=bar)
                paint+=b"/Bar Do "
                if i:
                    resource.Col=col
                    paint+=b"/Col Do "
                page.Resources=qpdf.Dictionary(XObject=resource)
            paint+=b"0 g %d 40 15 20 re f "%((i*19)%100)
            page.Contents=pdf.make_stream(paint+b" "*(700+67*i))
            page.User=pdf.make_indirect(qpdf.Dictionary(N=i))
        pdf.save(buf,linearize=True,compress_streams=compressed,force_version=edition,
                 object_stream_mode=qpdf.ObjectStreamMode.generate if streams else qpdf.ObjectStreamMode.disable)
    return buf.getvalue()


def reference(doc):
    with qpdf.Pdf.open(io.BytesIO(doc),attempt_recovery=False) as pdf:
        ok=pdf.check_linearization()
        return dict(pages=len(pdf.pages),verified=ok,warnings=len(pdf.get_warnings()))


def sample(data,order,progressive):
    record=reference(data)
    with tempfile.TemporaryDirectory() as work:
        root=Path(work)
        pdf=root/"source.pdf"
        pdf.write_bytes(data)
        cmd=[*core.CHECK,"preview-session",pdf,root,",".join(map(str,order))]
        if progressive:
            cmd+=["--progress"]
        p=subprocess.run(cmd,capture_output=True,timeout=60)
        if p.returncode:
            return dict(record,error=p.returncode,message=p.stderr.decode(errors="replace")[:200])
        report=json.loads(p.stdout)
        last=0
        for request in sorted(report["Reads"],key=lambda x:x["Offset"]):
            if last>request["Offset"]:
                return dict(record,error="duplicate read")
            last=request["Offset"]+request["Length"]
        with pymupdf.open(stream=data,filetype="pdf") as control:
            if control.is_repaired or control.page_count!=record["pages"]:
                return dict(record,error="reference repair")
            for n,item in zip(order,report["Results"],strict=True):
                with Image.open(root/item["Image"]) as frame:
                    if n!=item["Number"] or frame.convert("RGB").tobytes()!=control[n-1].get_pixmap().samples:
                        return dict(record,error="raster",page=n)
        if report["Results"][-1]["BytesRead"]!=report["Results"][-2]["BytesRead"]:
            return dict(record,error="reread")
        result=subprocess.run([*core.CHECK,"validate",pdf],capture_output=True,timeout=60)
        validation=json.loads(result.stdout)
        if validation["RevisionCount"]!=1 or validation["Recovered"] or validation["PagesExamined"]!=record["pages"]:
            return dict(record,error="revision or recovery")
        return dict(record,compared=len(order),bytes=len(data),read=report["BytesRead"],
                    diagnostics=sorted({x["Code"] for x in validation["Issues"]}))


def compare(counts=(1,3,7,33)):
    for i,(count,edition,streams,compressed,shared) in enumerate(itertools.product(counts,("1.7","2.0"),(False,True),(False,True),(False,True))):
        settings=dict(count=count,edition=edition,streams=streams,compressed=compressed,shared=shared)
        test=produce(**settings)
        order=[count,1,(count+1)//2,1,count]
        yield dict(settings,progressive=i%3!=0,**sample(test,order,i%3!=0))
    for modern in [False,True]:
        for order in ["between","after"]+(["before"] if modern else []):
            for indirect in [False,True]:
                data=layout(modern=modern,order=order,marker=None,zero=True,indirect=indirect)
                yield dict(edition="2.0" if modern else "1.7",order=order,indirect=indirect,
                           **sample(data,[2,3,1,2],True))


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("out",type=Path)
    args=parser.parse_args()
    with args.out.open("w",encoding="utf-8") as file:
        rows=[]
        for row in compare():
            print(json.dumps(row),file=file,flush=True)
            rows.append(row)
    bad=[x for x in rows if "error" in x or not x["verified"]]
    codes=Counter(k for x in rows for k in x.get("diagnostics",[]))
    print(qpdf.__version__,qpdf.__libqpdf_version__,pymupdf.VersionBind,
          len(rows),sum(x.get("compared",0) for x in rows),"failures",len(bad),codes)
    if bad:
        print(bad[:2])
        raise SystemExit(1)


if __name__=="__main__":
    main()
