"""Independent XFA pagination and field ink using PDFium on generated inputs only.

Use the 64-bit PDFium build with XFA enabled. No public document-loading
entry point is provided. Templates contain no scripts, file links or URLs.
"""
import argparse
import ctypes as ct
import json
from itertools import product
from pathlib import Path
import subprocess
import tempfile

from PIL import Image

import test_pdf as core
from test_xfa_layout import xdp
from test_xfa import form, compressed

P,I,C=ct.c_void_p,ct.c_int,ct.c_char_p
API = [
    ("FPDF_InitLibraryWithConfig",None,P),("FPDF_DestroyLibrary",None),
    ("FPDF_LoadMemDocument64",P,C,ct.c_size_t,C),("FPDF_GetFormType",I,P),
    ("FPDFDOC_InitFormFillEnvironment",P,P,P),("FPDF_LoadXFA",I,P),
    ("FPDF_GetLastError",ct.c_ulong),("FPDF_GetPageCount",I,P),("FPDF_LoadPage",P,P,I),
    ("FPDF_GetPageWidthF",ct.c_float,P),("FPDF_GetPageHeightF",ct.c_float,P),
    ("FPDF_ClosePage",None,P),("FPDFDOC_ExitFormFillEnvironment",None,P),("FPDF_CloseDocument",None,P),
    ("FPDFBitmap_Create",P,I,I,I),("FPDFBitmap_GetBuffer",P,P),
    ("FPDFBitmap_FillRect",I,P,I,I,I,I,ct.c_ulong),("FPDF_RenderPageBitmap",None,P,P,I,I,I,I,I,I),
    ("FPDF_FFLDraw",None,P,P,P,I,I,I,I,I,I),("FPDFBitmap_Destroy",None,P),
    ("FORM_OnAfterLoadPage",None,P,P),("FORM_OnBeforeClosePage",None,P,P)
]


def sample(count,modern,cols=1,step=20):
    config=b'<config xmlns="http://www.xfa.org/schema/xci/3.0/"><acrobat><acrobat7><dynamicRender>required</dynamicRender></acrobat7></acrobat></config>'
    template=b'''<subform name="form" layout="tb">
      <pageSet><pageArea name="one"><medium short="160pt" long="220pt"/>'''
    for j in range(cols):
        template+=b'<contentArea w="70pt" h="200pt" x="%dpt" y="10pt"/>'%(10+j*70)
    template+=b'''</pageArea></pageSet>
      <subform name="row" layout="tb"><occur min="1" max="-1"/>
        <field name="first" w="70pt" h="%dpt"><ui><textEdit/></ui><font typeface="Courier" size="10pt"/>
          <para vAlign="middle"/>
        </field>
      </subform>
    </subform>'''%step
    source=b"<form>"+b"".join(b"<row><first>Item%02d</first></row>"%i for i in range(count))+b"</form>"
    xml=xdp(template,source).replace(b"<template ",config+b"<template ")
    pdf=core.pdf(b"q Q",{1:form(b"5 0 R").replace(b"/AcroForm",b"/NeedsRendering true /AcroForm"),5:compressed(xml)})
    return pdf.replace(b"%PDF-1.7",b"%PDF-2.0") if modern else pdf


def reference(p,pdf):
    # Version 2 FPDF_FORMFILLINFO has a version followed by 15 callbacks,
    # m_pJsPlatform and the XFA controls. No host capabilities are provided.
    assert ct.sizeof(P)==8
    info=(P*128)()
    platform=(P*64)()
    platform[0]=3
    info[16]=ct.addressof(platform)
    info[0]=2
    doc=p.FPDF_LoadMemDocument64(pdf,len(pdf),None)
    assert doc and p.FPDF_GetFormType(doc)==2
    env=p.FPDFDOC_InitFormFillEnvironment(doc,ct.byref(info))
    try:
        if not env or not p.FPDF_LoadXFA(doc):
            raise ValueError(f"PDFium could not load XFA ({p.FPDF_GetLastError()})")
        for i in range(p.FPDF_GetPageCount(doc)):
            page=p.FPDF_LoadPage(doc,i)
            assert page
            p.FORM_OnAfterLoadPage(page,env)
            w,h=round(p.FPDF_GetPageWidthF(page)*2),round(p.FPDF_GetPageHeightF(page)*2)
            assert (w,h)==(320,440)
            bitmap=p.FPDFBitmap_Create(w,h,0)
            try:
                p.FPDFBitmap_FillRect(bitmap,0,0,w,h,0xffffffff)
                p.FPDF_RenderPageBitmap(bitmap,page,0,0,w,h,0,1)
                p.FPDF_FFLDraw(env,bitmap,page,0,0,w,h,0,1)
                raw = ct.string_at(p.FPDFBitmap_GetBuffer(bitmap),w*h*4)
                yield Image.frombytes("RGB",(w,h),raw,"raw","BGRX")
            finally:
                p.FPDFBitmap_Destroy(bitmap)
                p.FORM_OnBeforeClosePage(page,env)
                p.FPDF_ClosePage(page)
    finally:
        if env: p.FPDFDOC_ExitFormFillEnvironment(env)
        p.FPDF_CloseDocument(doc)


def boxes(image,cols,step):
    ink = image.convert("L").point(lambda x: 255 if x<160 else 0)
    out=[]
    for col in range(cols):
        for row in range(200//step):
            x=20+140*col
            y=20+step*row*2
            box=ink.crop((x,y,x+140,y+2*step)).getbbox()
            if box:
                l,t,r,b=box
                out.append((x+l,y+t,x+r,y+b))
    return out


def compare(p,work,save):
    result=[]
    for modern,cols,step,count in product([False,True],[1,2],[20,25],[1,9,10,11,24]):
        source=work/"input.pdf"
        data = sample(count,modern,cols,step)
        source.write_bytes(data)
        edit="Change"
        if save:
            filled=work/("result%d.pdf"%len(result))
            subprocess.run([*core.CHECK,"save-form",source,filled,"--set","form[0].row[0].first[0]",edit],
                           capture_output=True,timeout=60,check=True)
            data=filled.read_bytes()
            source=filled
        pages=list(reference(p,data))
        command = [*core.CHECK,"render",source,work,"144"]
        observed=json.loads(subprocess.run(command,capture_output=True,check=True,timeout=60).stdout)
        actual,expected=[],[]
        sizes=True
        strings=[]
        for i,page in enumerate(pages,1):
            expected.extend([[i,*box] for box in boxes(page,cols,step)])
        for i in range(1,observed["PageCount"]+1):
            with Image.open(work/f"page-{i}.png") as page:
                sizes &= page.size==(320,440)
                actual.extend([[i,*box] for box in boxes(page,cols,step)])
            strings.extend(json.loads((work/f"page-{i}.json").read_bytes())["Text"].splitlines())
        worst=max((abs(a-b) for t,u in zip(expected,actual) for a,b in zip(t[1:],u[1:])),default=0)
        same_order=[s[0] for s in expected]==[s[0] for s in actual]
        result.append(dict(modern=modern,cols=cols,step=step,count=count,
                           referencePages=len(pages),actualPages=observed["PageCount"],
                           reference=expected,observed=actual,maxCoordinateError=worst,
                           match=sizes and same_order and worst<=6 and len(actual)==count and
                           len(pages)==observed["PageCount"] and strings==[
                               edit if i==0 and save else "Item%02d"%i for i in range(count)]))
    return result


if __name__ == "__main__":
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--pdfium",required=True,type=Path)
    cli.add_argument("--out",required=True,type=Path)
    cli.add_argument("--save",action="store_true")
    args=cli.parse_args()
    dll=ct.CDLL(str(args.pdfium.resolve()))
    for key,rt,*params in API:
        f=getattr(dll,key)
        f.restype=rt
        f.argtypes=params
    # FPDF_LIBRARY_CONFIG v3, null optional entries.
    config=(P*12)()
    config[0]=3
    dll.FPDF_InitLibraryWithConfig(ct.byref(config))
    try:
        with tempfile.TemporaryDirectory() as work:
            cases=compare(dll,Path(work),args.save)
    finally:
        dll.FPDF_DestroyLibrary()
    args.out.write_text(json.dumps(cases,indent=2)+"\n",encoding="utf-8")
    n=sum(not c["match"] for c in cases)
    print(len(cases),"cases,",sum(c["referencePages"] for c in cases),"pages,",
          sum(len(c["reference"]) for c in cases),"labels,",n,"differences")
    raise SystemExit(int(n!=0))
