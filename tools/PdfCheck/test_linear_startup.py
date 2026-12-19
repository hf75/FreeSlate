"""Annex F.3.5. Move real startup objects independently of page and hint order."""
from io import BytesIO
import json
import os
import struct
import subprocess
import unittest

from pypdf import PdfWriter, PdfReader
from pypdf.generic import DecodedStreamObject, NameObject, NumberObject

import test_pdf as core
import test_validation as diag
from test_file_syntax import IDS
from test_linear_layout import obj
from test_linearization_hints import column


def startup(modern,*,packed=False,fault="",protected=False):
    # Three low objects are a page tree and the two AcroForm dependencies.
    # An optional fourth moves the protection dictionary into the tail.
    def written(value):
        out=BytesIO()
        value.write_to_stream(out)
        return out.getvalue()
    late=protected and fault=="late"
    high=4+int(late)+int(packed)
    root=high+1+int(packed)
    crypto=4 if late else root+1
    group=root+1+int(protected and not late)
    page=group+(1 if packed else 4)
    prefs=page+2 if packed else group
    hint=group+(7 if packed else 6)
    size=hint+1
    identity=IDS
    def stream(i,data,extra=b""):
        if protected:
            item=DecodedStreamObject()
            item.set_data(data)
            data=writer._encryption.encrypt_object(item,i,0).get_data()
        return obj(i,core.stream(data,extra))
    if protected:
        # pypdf owns protection and stream encoding. No private algorithms
        # are implemented here. All credentials are synthetic fixture values.
        writer=PdfWriter()
        writer.add_blank_page(120,90)
        writer.encrypt("view","owner",algorithm="AES-256" if modern else "AES-128")
        # Store pypdf's all-permitted 32-bit mask in signed PDF notation.
        entry=writer._encrypt_entry
        if entry["/P"]>0x7fffffff:entry[NameObject("/P")]=NumberObject(entry["/P"]-2**32)
        protection=obj(crypto,written(entry))
        identity=b"/Encrypt %d 0 R /ID "%crypto+written(writer._ID)

    opening=obj(page,b"<< /Type /Page /Parent 1 0 R /Resources << >> "
               b"/MediaBox [0 0 120 90] /Contents %d 0 R >>"%(page+1))
    program=stream(page+1,core.RED)
    page_bytes=len(opening)+len(program)
    tree=obj(1,b"<< /Type /Pages /Count 1 /Kids [%d 0 R] >>"%page)
    fields=obj(2,b"[]")+obj(3,b"0")
    viewer=b"/ViewerPreferences %d 0 R"%prefs
    if fault=="foreign":viewer=b"/XXPrivate %d 0 R"%prefs
    if fault=="internal":viewer=b"/ViewerPreferences << >>"
    body=obj(root,b"<< /Type /Catalog /Pages 1 0 R "+viewer+
             b" /PageMode %d 0 R /OpenAction %d 0 R /AcroForm %d 0 R >>"%(prefs+1,prefs+2,prefs+3))
    mode=b"/UseNone"
    form=b"<< /Fields 2 0 R /SigFlags 3 0 R >>"
    if fault=="internal": form=b"<< /Fields %d 0 R /SigFlags 3 0 R /XXPrivate 2 0 R >>"%prefs
    parts=[b"[]" if fault=="internal" else b"<< >>",mode,b"[%d 0 R /Fit]"%page,form]
    positions=[0]*size
    total=main=pointer=boundary=length=0
    for _ in range(5):
        data=bytearray(core.HEADER.replace(b"1.7",b"2.0") if modern else core.HEADER)
        def put(i,raw):
            positions[i]=len(data)
            data.extend(raw)
        def classic(first,stop):
            return b"".join(b"%010d 00000 n \n"%positions[i] for i in range(first,stop))
        def directory(i,first,stop,extra=b""):
            positions[i]=len(data)
            attrs=b"/Type /XRef /Size %d /W [1 4 2] /Index [%d %d] "%(stop,first,stop-first)
            def row(n):
                if n==0:return (0,0,65535)
                if prefs<=n<prefs+4:return (2,group,n-prefs)
                return (1,positions[n],0)
            rows=b"".join(struct.pack(">BIH",*row(n)) for n in range(first,stop))
            put(i,obj(i,core.stream(rows,attrs+extra)))
        params=b"<< /Linearized 1 /L %010d /H [%010d %010d] /O %d /E %010d /N 1 /T %010d >>"%(
                total,positions[hint],length,page,boundary,pointer)
        put(high,obj(high,params))
        front=len(data)
        extra=b"/Root %d 0 R /Prev %010d "%(root,main)+identity
        if packed:directory(high+1,high,size,extra)
        else:
            data+=b"xref\n%d %d\n"%(high,size-high)+classic(high,size)
            data+=b"trailer\n<< /Size %d "%size+extra+b" >>\n"
        data+=b"startxref\n0\n%%EOF\n"
        put(root,body)
        if protected and not late:put(crypto,protection)
        if packed:
            directory_bytes=bytearray()
            values=bytearray()
            for i,part in enumerate(parts,prefs):
                directory_bytes+=b"%d %d "%(i,len(values))
                values+=part+b" "
            put(group,stream(group,bytes(directory_bytes+values),
                             b"/Type /ObjStm /N 4 /First %d"%len(directory_bytes)))
        else:
            for i,part in enumerate(parts,prefs):put(i,obj(i,part))
        first=len(data)
        page_hint=struct.pack(">IIHIHIHIHHHHH",2,first,0,page_bytes,0,len(opening),0,len(program),0,1,1,0,1)
        page_hint+=column(1,[0])
        shared=struct.pack(">IIIIHIH",0,0,2,2,0,0,16)+column(16,[len(opening),len(program)])+column(1,[0,0])
        tail=struct.pack(">IIIIIH",2,first+page_bytes+len(tree),2,len(fields),0,0)
        attrs=b"/S %d /V %d"%(len(page_hint),len(page_hint)+len(shared))
        primary=stream(hint,page_hint+shared+tail,attrs)
        length=len(primary)
        put(hint,primary)
        put(page,opening)
        put(page+1,program)
        boundary=len(data)
        put(1,tree)
        put(2,obj(2,b"[]"))
        put(3,obj(3,b"0"))
        if late:put(crypto,protection)
        main=len(data)
        if packed:
            pointer=main
            directory(high-1,0,high)
        else:
            data+=b"xref\n0 %d\n"%high
            pointer=len(data)-1
            data+=b"0000000000 65535 f \n"+classic(1,high)
            data+=b"trailer\n<< /Size %d >>\n"%high
        data+=b"startxref\n%d\n%%%%EOF\n"%front
        total=len(data)
    return bytes(data),prefs,crypto


class TestLinearStartup(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=diag.TestValidation.validate

    def test_linearized_startup_ownership_and_form_children(self):
        for modern in (False,True):
            for packed in (False,True):
                data,_,_=startup(modern,packed=packed)
                self.validate(data)
                for fault in ("foreign","internal"):
                    data,prefs,_=startup(modern,packed=packed,fault=fault)
                    issue=self.validate(data,"LinearStartupExtra")["LinearStartupExtra"]
                    self.assertEqual((issue["Clause"],issue["ObjectNumber"]),("F.3.5",prefs))

    def test_linearized_protection_dictionary_stays_in_startup(self):
        for modern in (False,True):
            for fault in ("","late"):
                data,_,security=startup(modern,protected=True,fault=fault)
                self.source.write_bytes(data)
                proc=subprocess.run([*core.CHECK,"validate",self.source],capture_output=True,timeout=45,
                                    env={**os.environ,"FREESLATE_PDF_PASSWORD":"view"})
                self.assertEqual(self.source.read_bytes(),data)
                self.assertEqual(proc.returncode,int(bool(fault)),proc.stdout[:320])
                report=json.loads(proc.stdout)
                self.assertTrue(report["Completed"])
                self.assertEqual(report["PagesExamined"],1)
                issues=[(i["Clause"],i["Code"],i["ObjectNumber"]) for i in report["Issues"]]
                self.assertEqual(issues,[("F.3.5","LinearStartupObject",security)] if fault else [])
                reader=PdfReader(BytesIO(data),strict=True,password="view")
                self.assertEqual(reader.pages[0].get_contents().get_data(),core.RED)
