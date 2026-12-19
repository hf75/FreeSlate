"""FDF structure, passive data exchange and offline submit action checks."""
import hashlib
import json
import os
import subprocess
import unittest
import zlib
from urllib.parse import parse_qsl
from xml.etree import ElementTree as ET

import test_pdf as core
import test_document as basic
from test_form_save import textbox
from test_more import widgets
from test_field_events import forms, field, choice


def fdf(entries=b"",objects=(),table=False,trailer=True):
    data = b"%FDF-1.2\r\n%\xc1\xc2\xc3\xc4\n"
    offsets=[]
    for i,raw in enumerate([b"<< /Version /2.0 /FDF << "+entries+b" >> >>",*objects],1):
        offsets.append(len(data))
        data += b"%d 0 obj\n"%i+raw+b"\nendobj\n"
    at=len(data)
    if table:
        data += b"xref\n0 %d\n0000000000 65535 f \n"%(len(offsets)+1)
        data += b"".join(b"%010d 00000 n \n"%n for n in offsets)
    if trailer:
        data+=b"trailer << /Root 1 0 R >>\n"
    if table:
        data+=b"startxref\n%d\n"%at
    return data+b"%%EOF\n"


def ship(tm=b"(send)",flags=28,fields=b"",charset=b""):
    return forms([
        b"<< /FT /Btn /Ff 65536 /T (order) /TM "+tm+b" /Subtype /Widget /Rect [20 10 100 50] "
        b"/A << /S /SubmitForm /F << /FS /URL /F (https://example.invalid/form) >> /Flags %d "%flags+fields+charset+b" >> >>",
        field("name","A&B",b"/TM (user)"),field("skip","PRIVATE",b"/Ff 4"),
        b"<< /FT /Tx /T (empty) >>",field("password","PRIVATE",b"/Ff 8192")
    ],widgets=b"5 0 R",modern=True)


class TestFdf(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = basic.TestDocument.inspect

    def read(self,data,error=None,embedded=False,password=None):
        path = self.out / "form.fdf"
        path.write_bytes(data)
        env=os.environ.copy()
        if password: env["FREESLATE_PDF_PASSWORD"]=password
        args= [*core.CHECK,"fdf",path]+(["0"] if embedded else [])
        proc=subprocess.run(args,capture_output=True,env=env,timeout=30)
        self.assertEqual(data,path.read_bytes())
        if error is not None:
            self.assertNotEqual(proc.returncode,0)
            self.assertIn(error,proc.stderr)
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertNotIn(b"PRIVATE",proc.stdout)
        return json.loads(proc.stdout)

    def send(self,data,flags,*args,error=None):
        self.source.write_bytes(data)
        path=self.out/f"sent-{len(list(self.out.glob('sent-*')))}"
        proc=subprocess.run([*core.CHECK,"submit",self.source,path,str(flags),*args],capture_output=True,timeout=30)
        self.assertEqual(self.source.read_bytes(),data)
        if error:
            self.assertNotEqual(proc.returncode,0)
            self.assertIn(error,proc.stderr)
            self.assertFalse(path.exists())
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.info=json.loads(proc.stdout)
        payload=path.read_bytes()
        self.assertEqual(len(payload),self.info["Length"])
        return payload

    def test_fdf_header_stream_boundaries_and_optional_table(self):
        value = b"A 5 0 obj\\ endstream\ntrailer\nword"
        encoded=core.stream(zlib.compress(value),b"/Filter /FlateDecode")
        for table,trailer in [(True,True),(False,True),(False,False)]:
            data=fdf(b"/Fields [2 0 R]",[b"<< /T (name) /V 3 0 R >>",encoded],table,trailer)
            parsed=self.read(data)
            self.assertEqual(parsed["Version"],"2.0")
            self.assertEqual(parsed["Fields"][0]["Values"],[value.decode()])
        self.read(data[:-7],b"end marker")
        self.read(data.replace(b"1.2",b"1.3",1),b"header")
        sample=fdf(table=True)
        self.read(sample.replace(b" n ",b" f "),b"cross-reference")

    def test_qualified_fields_flags_and_encoding(self):
        for codec,encoding,word in [("utf_8","utf8","Édit"),("Shift_JIS","cp932","収入"),("BigFive","cp950","姓名"),
                                    ("GBK","cp936","地址"),("UHC","cp949","한글"),("utf_16","utf-16be","إسم")]:
            def quoted(v):
                return b"<"+v.encode(encoding).hex().encode()+b">"
            data=fdf(b"/Encoding /"+codec.encode()+b" /Fields [<< /T "+quoted("item")+b" /Kids [2 0 R] >>]",
                     [b"<< /T "+quoted("a")+b" /V "+quoted(word)+b" /SetFf 9 /ClrFf 1 /F 4 /SetF 1 /ClrF 1 >>"])
            [entry]=self.read(data)["Fields"]
            self.assertEqual((entry["Name"],entry["Values"]),("item.a",[word]))
            self.assertEqual((entry["FieldFlags"]["Set"],entry["FieldFlags"]["Clear"]),(9,1))
            self.assertEqual((entry["WidgetFlags"]["Replace"],entry["WidgetFlags"]["Set"]),(4,0))

    def test_external_targets_pages_appearances_and_scripts_are_data(self):
        data=fdf(b"/Pages [<< /Templates [<< /TRef << /Name (Letter) /F (missing.pdf) >> "
                 b"/Fields [<< /T (button) /APRef << /N << /Name (Front) >> >> >>] >>] >>]"
                 b" /JavaScript << /Before (PRIVATE) >>")
        result=self.read(data)
        [template]=result["Pages"][0]["Templates"]
        self.assertEqual(template["Page"]["Name"],"Letter")
        self.assertTrue(template["Rename"])
        self.assertTrue(result["HasScripts"])
        self.assertEqual(template["Fields"][0]["AppearanceReferences"][0]["Name"],"Front")
        self.read(fdf(b"/Pages [] /Fields []"),b"cannot accompany")
        self.read(fdf(b"/Fields [2 0 R]",[b"<< /T (p) /Kids [2 0 R] >>"]),b"field tree")
        self.read(fdf(b"/Fields [<< /T (a) >> << /T (a) >>]"),b"duplicate")

    def test_named_pages_distinguish_templates(self):
        data=core.pdf(extra={
            1: basic.catalog(b"/Names << /Pages << /Names [(Cover) 3 0 R] >> /Templates << /Names [(Blank) 5 0 R] >> >> >>"),
            5:b"<< /Type /Template /MediaBox [0 0 120 90] /Resources << >> >>"})
        self.source.write_bytes(data)
        result=json.loads(subprocess.check_output([*core.CHECK,"named-pages",self.source],timeout=30))
        self.assertEqual([(i["Name"],i["Page"],i["Template"]) for i in result],[("Cover",1,False),("Blank",None,True)])

    def test_encrypted_embedded_legacy_fdf(self):
        from cryptography.hazmat.decrepit.ciphers.algorithms import ARC4
        from cryptography.hazmat.primitives.ciphers import Cipher
        original=fdf(b"/Status (nested)")
        pwd=b"sample"
        pad=bytes.fromhex("28bf4e5e4e758a4164004e56fffa01082e2e00b6d0683e802f0ca9fe6453697a")
        key=hashlib.md5((pwd+pad)[:32]).digest()[:5]
        encrypted=Cipher(ARC4(key),None).encryptor().update(original)
        data=fdf(b"/EmbeddedFDFs [<< /F (missing) /EF << /F 2 0 R >> >>]",
                 [core.stream(encrypted,b"/Type /EmbeddedFile /EncryptionRevision 1")])
        self.assertEqual(self.read(data)["EmbeddedCount"],1)
        self.read(data,b"password",True,"wrong")
        self.assertEqual(self.read(data,embedded=True,password="sample")["Status"],"nested")

    def test_roundtrip_fdf_preserves_nested_values_and_exclusions(self):
        target=self.out/"new.fdf"
        self.inspect(widgets(),"--set","order.name","Maë","--set","radio","Beta","--set","pin","PRIVATE",
                     "--set","color","g","--set","color","r","--fdf-out",target)
        data=target.read_bytes()
        self.assertTrue(data.startswith(b"%FDF-1.2"))
        self.assertNotIn(b"PRIVATE",data)
        fields={f["Name"]:f["Values"] for f in self.read(data)["Fields"]}
        self.assertNotIn("pin",fields)
        self.assertEqual(fields["order.name"],["Maë"])
        self.assertEqual(fields["color"],["g","r"])
        result=self.inspect(widgets(),"--fdf-in",target)
        self.assertEqual({f["Name"]:f["Values"] for f in result["Fields"] if f["Name"]!="pin"},fields)

    def test_submit_action_click_mapping_name_and_coordinates(self):
        for tm,prefix in [(b"(send)","send."),(b"( )","")]:
            data = self.send(ship(tm),"click", "25","51","--set","name","A&B +C")
            self.assertEqual(self.info["Method"],"GET")
            self.assertEqual(self.info["MediaType"],"application/x-www-form-urlencoded")
            self.assertEqual(parse_qsl(data.decode()),[("user","A&B +C"),(prefix+"x","5"),(prefix+"y","11")])
        data = self.send(ship(flags=4,fields=b"/Fields [6 0 R (skip)] ",charset=b"/CharSet (Shift-JIS)"),
                         "click","50","60","--set","name","氏名")
        self.assertEqual(self.info["Method"],"POST")
        self.assertEqual(parse_qsl(data.decode(),encoding="cp932"),[("user","氏名")])

    def test_missing_values_required_fields_and_selection_groups(self):
        self.assertEqual(self.send(ship(),6),b"user=A%26B&empty")
        self.assertEqual(self.send(ship(),5,"--fields","name"),b"")
        self.assertEqual(self.send(ship(),5),b"user=A%26B")
        self.assertEqual(self.send(widgets(),4,"--fields","order"),b"order.name=OLD")
        self.assertNotIn(b"order.name",self.send(widgets(),5,"--fields","order"))
        self.send(forms([b"<< /T (req) /FT /Tx /Ff 2 >>"]),4,error=b"required")
        for invalid in [8,16,68,132,264,288,1024,4096,10240,16384]:
            self.send(widgets(),invalid,error=b"flags")

    def test_xfdf_canonical_date_and_escaping(self):
        payload=self.send(ship(),32|512,"--date-field","name","--date-value","2026-03-04T16:07:08+02:00")
        self.assertEqual(self.info["MediaType"],"application/xfdf")
        nodes=ET.fromstring(payload).findall(".//{*}field")
        self.assertEqual(len(nodes),1)
        self.assertEqual(nodes[0].attrib["name"],"name")
        self.assertEqual(nodes[0].find("{*}value").text,"D:20260304140708Z")
        self.assertIn(b"A&amp;B",self.send(ship(),32))

    def test_fdf_select_user_annotations_and_exclude_file(self):
        data=forms([field("meter","2")],widgets=b"6 0 R 7 0 R 8 0 R",other={
            6:b"<< /Subtype /Text /T (Guest) /Contents (memo) /Rect [20 10 60 60] /P 3 0 R >>",
            7:b"<< /Subtype /Square /T (Author) /Contents (shape) /Rect [60 20 80 40] >>",
            8:b"<< /Subtype /Link /Rect [0 0 10 10] /Dest [3 0 R /Fit] >>"})
        base=self.send(data,128,"--file-name","drawing.pdf")
        self.assertEqual(self.info["MediaType"],"application/vnd.fdf")
        all_items=self.read(base)
        self.assertEqual(all_items["File"],"drawing.pdf")
        self.assertEqual([x["Type"] for x in all_items["Annotations"]],["Text","Square"])
        subset=self.read(self.send(data,128|1024|2048,"--user","Guest","--file-name","drawing.pdf"))
        self.assertIsNone(subset["File"])
        [a]=subset["Annotations"]
        self.assertEqual((a["Page"],a["Author"],a["Contents"]),(1,"Guest","memo"))
        self.send(data,128|1024,error=b"user name")

    def test_pdf_embedded_form_and_differences(self):
        original=textbox()
        whole=self.send(original,256,"--set","given","filled")
        self.assertEqual(self.info["MediaType"],"application/pdf")
        self.assertTrue(whole.startswith(original))
        self.assertEqual(self.inspect(whole)["Fields"][0]["Values"],["filled"])
        added=self.send(original,64|8192,"--set","given","filled")
        parsed=self.read(added)
        self.assertTrue(parsed["HasEmbeddedForm"] and parsed["HasDifferences"])
        self.assertIn(whole,added)
        self.assertGreaterEqual(added.count(whole[len(original):]),2)

    def test_file_selection_never_reads_the_pdf_supplied_path(self):
        data=forms([field("upload","C:/PRIVATE/f.txt",b"/Ff 1048576")])
        self.send(data,4,error=b"caller-supplied")
        payload=self.out/"approved.txt"
        payload.write_bytes(b"selected bytes")
        data=self.send(data,4,"--upload-field","upload","--upload-from",payload)
        self.assertTrue(self.info["MediaType"].startswith("multipart/form-data;"))
        self.assertIn(b'filename="approved.txt"',data)
        self.assertIn(b"selected bytes",data)
        self.assertNotIn(b"PRIVATE",data)

    def test_repeated_fdf_references_have_array_and_aggregate_limits(self):
        values = b"/Fields [ << /T (limit) /V [" + b"/On " * 65537 + b"] >> ]"
        self.read(fdf(values),error=b"bounded FDF array")
        fields = b"/Fields [" + b" ".join(b"<< /T (f%d) /Opt 2 0 R >>"%i for i in range(32)) + b"]"
        # Reuse a legal option array so only the aggregate budget is exceeded.
        self.read(fdf(fields,[b"["+b"(A) "*65536+b"]"]),error=b"bounded FDF array")
