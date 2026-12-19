"""Import and submit action boundaries. Only test-selected files are accessed."""
import json
import subprocess
import unittest
from urllib.parse import unquote_to_bytes

import test_pdf as core
import test_fdf as fdf
import test_document as basic
from test_field_events import forms,field


def source(modern,action=b"/S /ImportData /F << /Type /Filespec /F (https://example.invalid/ignore.fdf) >>"):
    return forms([field("given","old"),field("locked","unchanged",b"/Ff 1"),
                  field("password","PRIVATE",b"/Ff 8192")],widgets=b"8 0 R",modern=modern,
                 other={8:b"<< /Type /Annot /Subtype /Link /Rect [20 10 70 50] /A << "+action+b" >> >>"})


def button(modern,*,which=b"/Fields [5 0 R]",visible=True):
    event=(b"/A << /S /SubmitForm /F << /FS /URL /F (https://example.invalid/submission) >> "+which+b" >>")
    ap=b"/AP << /N 7 0 R /R 8 0 R /D 9 0 R >>" if visible else b""
    def appearance(red):
        return core.stream(red+b" 0 0 rg 0 0 30 25 re f",b"/Type /XObject /Subtype /Form /BBox [0 0 30 25] /Resources << >>")
    return forms([b"<< /FT /Btn /Ff 65536 /T (tap) /Subtype /Widget /Rect [20 10 100 50] "+ap+b" "+event+b" >>",
                  field("name","ok")],widgets=b"5 0 R",modern=modern,other={
                      7:appearance(b"0.8"),8:appearance(b"0.6"),9:appearance(b"0.4")})


class TestFormActionTransfer(unittest.TestCase):
    setUp=core.TestImport.setUp
    send=fdf.TestFdf.send
    read=fdf.TestFdf.read
    inspect=basic.TestDocument.inspect

    def apply(self,source,kind,values):
        self.source.write_bytes(source)
        data=self.out/"approved.data"
        data.write_bytes(values)
        proc=subprocess.run([*core.CHECK,"import-action",self.source,kind,data],capture_output=True,timeout=40)
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertEqual(data.read_bytes(),values)
        self.assertNotIn(b"PRIVATE",proc.stdout)
        self.assertNotIn(b"example.invalid",proc.stdout)
        info=json.loads(proc.stdout)
        self.assertEqual(info["Offered"],info["Deferred"])
        info["Fields"]={x["Name"]:x["Values"] for x in info["Fields"]}
        return info

    def test_import_action_deferred_and_local_inputs(self):
        for modern in (False,True):
            content=fdf.fdf(b"/Fields [<< /T (given) /V (updated) >>] /F (do-not-open.pdf)")
            for target in (b"(sample.fdf)",b"<< /F (sample.fdf) /UF (other.fdf) >>"):
                result=self.apply(source(modern,b"/S /ImportData /F "+target),"fdf",content)
                self.assertIsNone(result["Failure"])
                self.assertTrue(result["Offered"])
                self.assertFalse(result["Unchanged"])
                self.assertEqual(result["Fields"]["given"],["updated"])
            for action in (b"/S /ImportData",b"/S /ImportData /F 42",
                           b"/S /ImportData /F << /F /NotAString >>",b"/S /Named /N /LastPage"):
                result=self.apply(source(modern,action),"fdf",content)
                self.assertFalse(result["Offered"])
                self.assertTrue(result["Unchanged"])
            result=self.apply(source(modern),"blocked",content)
            self.assertFalse(result["Offered"])
            self.assertTrue(result["Unchanged"])

    def test_import_action_xfdf_and_host_format(self):
        xml=(b'<xfdf xmlns="http://ns.adobe.com/xfdf/"><fields><field name="given">'
             b'<value>new &amp; local</value></field></fields></xfdf>')
        for kind,data in (("xfdf",xml),("values",b'{"given":["new & local"]}')):
            info=self.apply(source(True),kind,data)
            self.assertTrue(info["Offered"])
            self.assertIsNone(info["Failure"])
            self.assertEqual(info["Fields"]["given"],["new & local"])
            old=self.apply(source(False),kind,data)
            self.assertTrue(old["Unchanged"])
            self.assertEqual(old["Failure"],"NotSupportedException")

    def test_import_action_failed_tail_is_atomic(self):
        for name in ("locked","password","unknown"):
            f=fdf.fdf(b"/Fields [<< /T (given) /V (a) >> << /T ("+name.encode()+b") /V (b) >>]")
            x=(b'<xfdf xmlns="http://ns.adobe.com/xfdf/"><fields><field name="given">'
               b'<value>a</value></field><field name="'+name.encode()+b'"><value>b</value></field></fields></xfdf>')
            for kind,data in (("values",json.dumps({"given":["a"],name:["b"]}).encode()),("fdf",f),("xfdf",x)):
                with self.subTest(kind=kind,field=name):
                    info=self.apply(source(True),kind,data)
                    self.assertTrue(info["Offered"])
                    self.assertIsNotNone(info["Failure"])
                    self.assertTrue(info["Unchanged"])
                    self.assertEqual(info["Fields"]["given"],["old"])
        for bad in (b'{"given":[null]}',b'{"given":null}',b'{"":["unexpected"]}'):
            info=self.apply(source(True),"values",bad)
            self.assertEqual(info["Failure"],"InvalidDataException")
            self.assertTrue(info["Unchanged"])

    def test_submit_container_precedence_and_requested_method(self):
        data=fdf.ship()
        for flags,method in ((256,"POST"),(260,"POST"),(268,"GET"),(268|2|512,"GET")):
            full=self.send(data,flags,"--fields","empty")
            self.assertEqual(full,data)
            self.assertEqual((self.info["MediaType"],self.info["Method"]),("application/pdf",method))
        self.assertEqual(self.send(data,32),self.send(data,36))
        self.assertEqual(self.info["MediaType"],"application/xfdf")
        self.assertEqual(self.send(fdf.ship(flags=268),"click","25","51"),fdf.ship(flags=268))
        self.assertEqual(self.info["Method"],"GET")

    def test_submit_selected_push_appearance_and_no_implicit_button(self):
        for modern in (False,True):
            packet=self.send(button(modern),"click","25","51")
            result=self.read(packet)
            tap,=result["Fields"]
            self.assertEqual(tap["Name"],"tap")
            self.assertIsNone(tap["Values"])
            self.assertEqual(tap["AppearanceStates"],["N","R","D"])
            for red in (b"0.8",b"0.6",b"0.4"):
                self.assertIn(red+b" 0 0 rg",packet)
            payload=self.send(button(modern,which=b""),"click","25","51")
            self.assertEqual([x["Name"] for x in self.read(payload)["Fields"]],["name"])
            self.assertNotIn(b"0.8 0 0 rg",payload)

    def test_submit_all_six_html_charsets_and_reserved_flags(self):
        for name,codec,value in (("utf-8","utf-8","ä水"),("UTF-16","utf-16-be","ä水"),
                                 ("Shift-JIS","cp932","日本"),("BigFive","cp950","資料"),
                                 ("GBK","cp936","汉字"),("UHC","cp949","한글")):
            form=fdf.ship(flags=4,charset=b"/CharSet ("+name.encode()+b")")
            body=self.send(form,"click","25","51","--set","name",value)
            self.assertEqual([unquote_to_bytes(item).decode(codec) for item in body.split(b"=")],["user",value])
        for flags in (-1,8,16,264,288,4096,10240,16384):
            self.send(fdf.ship(),flags,error=b"flags")
