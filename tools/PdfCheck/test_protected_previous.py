"""Resolve an encrypted local Prev member with ordinary, explicitly supplied credentials."""
import io
import json
import os
import struct
import subprocess
import unittest
import zlib

import pypdf
from pypdf.generic import DecodedStreamObject
import pymupdf as mu

import test_pdf as core
import test_document as doc
from test_rotation_revision import startxref


def hybrid(*,indirect=True,local=True,options="plain",technology="AES-128",value=None):
    """Two revisions, with every previous-section input in the newest revision."""
    writer=pypdf.PdfWriter()
    writer.add_blank_page(120,90)
    writer.encrypt("reader","owner",algorithm=technology)
    def serialize(value):
        stream=io.BytesIO()
        value.write_to_stream(stream)
        return stream.getvalue()
    def protect(number,data):
        stream=DecodedStreamObject()
        stream.set_data(data)
        return writer._encryption.encrypt_object(stream,number,0)._data

    # Serialize the permissions word as the signed integer required in PDF.
    # pypdf 6 writes the identical 32 bits as an unsigned decimal by default.
    settings=serialize(writer._encrypt_entry).replace(b"/P 4294967292",b"/P -4")
    encryption=b"5 0 R" if indirect else settings
    ids=serialize(writer._ID)
    trail=b"/Root 1 0 R /Encrypt "+encryption+b" /ID "+ids
    objects={1:core.CATALOG,2:core.PAGES,3:doc.page(b"/Resources << >>"),
             4:core.stream(protect(4,core.RED)),5:settings if indirect else b"42"}
    data,positions=core.objects(objects)
    initial=len(data)
    def rows(*numbers):
        return b"".join(b"%010d 00000 n \n"%positions[i] for i in numbers)
    data+=b"xref\n0 10\n0000000000 65535 f \n"+rows(1,2,3,4,5)+b"0000000000 65535 f \n"*4
    data+=b"trailer\n<< /Size 10 "+trail+b" >>\nstartxref\n%d\n%%%%EOF\n"%initial
    previous=bytes(data)
    def save(number,entry):
        positions[number]=len(data)
        data.extend(b"%d 0 obj\n"%number+entry+b"\nendobj\n")
    for number in (1,2,3): save(number,objects[number])
    save(4,core.stream(protect(4,b"0 1 0 rg 0 0 120 90 re f")))
    if indirect and local: save(5,settings)
    prefix=b"9 0 8 3 "
    plain=prefix+b"17 "+(str(initial).encode() if value is None else value)
    compressed=zlib.compress(plain)
    payload=compressed if options=="identity" else protect(6,compressed)
    attr=b"/Type /ObjStm /N 2 /First %d "%len(prefix)
    if options in ("explicit","identity"):
        decl=b"StdCF" if options=="explicit" else b"Identity"
        attr+=b"/Filter [/Crypt /FlateDecode] /DecodeParms [<< /Name /"+decl+b" >> null]"
    elif options in ("local","cycle","missing"):
        attr+=b"/Filter 10 0 R /DecodeParms 11 0 R"
        save(10,b"/FlateDecode")
        save(11,b"<< /Predictor "+dict(local=b"1",cycle=b"11 0 R",missing=b"99 0 R")[options]+b" >>")
    else:
        attr+=b"/Filter /FlateDecode"
    save(6,core.stream(payload,attr))
    xref=len(data)
    table=[(1,positions[6],0),(1,xref,0),(2,6,1),(2,6,0)]
    packet=b"".join(struct.pack(">BIH",*row) for row in table)
    header=b"/Size %d "%(12 if 11 in positions else 10)+trail
    save(7,core.stream(packet,b"/Type /XRef /W [1 4 2] /Index [6 4] "+header))
    latest=len(data)
    data+=b"xref\n1 4\n"+rows(1,2,3,4)
    if indirect and local: data+=b"5 1\n"+rows(5)
    if 11 in positions: data+=b"10 2\n"+rows(10,11)
    data+=b"trailer\n<< "+header+b" /Prev 8 0 R /XRefStm %d >>\n"%xref
    data+=b"startxref\n%d\n%%%%EOF\n"%latest
    return bytes(data),previous


class TestProtectedPrevious(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render

    def request(self,data,operation,*args,password="reader",status=0):
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,operation,self.source,*args],capture_output=True,timeout=40,
                            env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(proc.returncode,status,(proc.stderr[:260],proc.stdout[:790]))
        return json.loads(proc.stdout)

    def verify(self,**params):
        data,previous=hybrid(**params)
        report=self.request(data,"validate")
        self.assertFalse(report["Recovered"])
        self.assertEqual(report["RevisionCount"],2)
        history=self.request(data,"history","--validate",password="owner")
        self.assertEqual([x["ByteLength"] for x in history["Revisions"]],[len(previous),len(data)])
        self.assertEqual([x["CrossReferenceOffset"] for x in history["Revisions"]],
                         [startxref(previous),startxref(data)])
        self.assertEqual([x["Outcome"] for x in history["Validations"]],["NoViolationsDetected"]*2)
        self.assertEqual(self.render(data,"reader"),(0,255,0))
        self.assertEqual(self.render(previous,"owner"),(255,0,0))
        with mu.open(stream=previous,filetype="pdf") as check:
            self.assertTrue(check.authenticate("reader"))
            self.assertFalse(check.is_repaired)
            self.assertEqual(check[0].get_pixmap().pixel(40,40),(255,0,0))

    def test_authenticated_previous_integer_under_both_trailer_forms(self):
        for indirect in True,False:
            with self.subTest(indirect=indirect):
                self.verify(indirect=indirect)
        self.verify(technology="RC4-128")

    def test_protected_previous_filter_selection_before_member_lookup(self):
        for choice in ("local","explicit","identity"):
            with self.subTest(filters=choice):
                self.verify(options=choice)

    def test_protected_previous_requires_local_proof_and_a_valid_integer(self):
        for args in (dict(options="cycle"),dict(options="missing"),dict(value=b"12.0"),dict(value=b"3 0 R")):
            with self.subTest(**args):
                data,_=hybrid(**args)
                report=self.request(data,"validate",status=1)
                self.assertIn("TrailerOffset",[i["Code"] for i in report["Issues"]])
                self.assertFalse(report["Recovered"])
                self.assertEqual(report["RevisionCount"],1)
        data,_=hybrid(local=False)
        report=self.request(data,"validate",status=1)
        self.assertTrue({"TrailerOffset","EncryptionDictionary"}<={i["Code"] for i in report["Issues"]})
        self.assertFalse(report["Recovered"])
        data,_=hybrid()
        self.render(data,fail="password")
        self.render(data,password="unrelated",fail="password")

    def update(self,data,options,*,password="",failure=False):
        self.source.write_bytes(data)
        request=self.out/"previous.json"
        request.write_text(json.dumps(options),encoding="utf-8")
        target=self.out/("prior-%s.pdf"%len(list(self.out.iterdir())))
        proc=subprocess.run([*core.CHECK,"amend",self.source,target,request],timeout=45,capture_output=True,
                            env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(proc.returncode,2 if failure else 0,proc.stderr)
        if failure:
            self.assertFalse(target.exists())
            return
        return target.read_bytes()

    def test_write_classic_pdf17_indirect_previous_integer_and_read_both_spellings(self):
        from test_validation import base
        from test_incremental_copy import xref_table
        import re
        for data,password in ((base(),""),(hybrid()[1],"owner")):
            with self.subTest(encrypted=bool(password)):
                options=dict(LegacyIndirectPrevious=True,Pages=[dict(Page=1,Rotation=90)])
                saved=self.update(data,options,password=password)
                self.assertTrue(saved.startswith(data))
                offsets=xref_table(saved)
                trailer=saved[startxref(saved):]
                match=re.search(rb"/Prev (\d+) 0 R\b",trailer)
                self.assertIsNotNone(match)
                number=int(match[1])
                address,generation=offsets[number]
                self.assertEqual(generation,0)
                self.assertGreaterEqual(address,len(data))
                self.assertLess(address,startxref(saved))
                self.assertTrue(saved.startswith(b"%d 0 obj\n%d\nendobj\n"%(number,startxref(data)),address))
                report=self.request(saved,"validate",password=password)
                self.assertIn("IndirectPrevious",[a["Code"] for a in report["PortabilityAdvice"]])
                self.assertEqual(report["RevisionCount"],2)
                self.assertFalse(report["Recovered"])
                self.assertEqual(self.render(saved,password),(255,0,0))
                self.assertEqual(self.rgb.size,(90,120))
                with mu.open(stream=saved,filetype="pdf") as external:
                    if external.needs_pass: self.assertTrue(external.authenticate(password))
                    self.assertFalse(external.is_repaired)
                    self.assertEqual((external.version_count,external[0].rotation),(2,90))
                    self.assertEqual(external[0].get_pixmap().pixel(40,40),(255,0,0))
                regular=self.update(saved,dict(Pages=[dict(Page=1,Rotation=180)]),password=password)
                self.assertIn(b"/Prev %d /ID"%startxref(saved),regular[startxref(regular):])
                history=self.request(regular,"history","--validate",password=password)
                self.assertEqual([x["ByteLength"] for x in history["Revisions"]],list(map(len,(data,saved,regular))))
                self.assertEqual([x["Outcome"] for x in history["Validations"]],["NoViolationsDetected"]*3)

    def test_indirect_previous_cannot_be_requested_for_pdf20_or_stream_directories(self):
        from test_validation import base
        options=dict(LegacyIndirectPrevious=True,Pages=[dict(Page=1,Rotation=90)])
        for data,extra in ((base(v20=True),{}),(base(),dict(TargetVersion="2.0")),
                           (base(),dict(CompressObjects=True)),(core.compressed(),{})):
            self.update(data,{**options,**extra},failure=True)
        old=base()
        self.assertEqual(self.update(old,dict(LegacyIndirectPrevious=True)),old)
