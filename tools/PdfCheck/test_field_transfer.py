"""Caller-authorised FileSelect data and iterative FDF field paths."""
import hashlib
import subprocess
import unittest
from xml.etree import ElementTree as ET

import test_pdf as core
import test_document as doc
import test_fdf as fdf
from test_form_validation import form
from test_field_tree import chain
from test_field_events import field,forms


class TestFieldTransfer(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    send=fdf.TestFdf.send
    read=fdf.TestFdf.read

    def digest(self,name,expected=None):
        path=self.out/"form.fdf"
        before=path.read_bytes()
        p=subprocess.run([*core.CHECK,"fdf",path,"--field-sha256",name],capture_output=True,timeout=30)
        self.assertEqual(path.read_bytes(),before)
        if expected is None:
            self.assertNotEqual(p.returncode,0)
            self.assertIn(b"No local file",p.stderr)
            return
        self.assertEqual(p.returncode,0,p.stderr)
        self.assertEqual(p.stdout.strip().decode("ascii"),hashlib.sha256(expected).hexdigest().upper())

    def test_file_selection_fdf_and_xml_transports(self):
        payload=b"\x00\xff\nendstream\n8 0 obj\ntrailer\n%%EOF\n\x7f"
        path=self.out/"Freigabe-東京.bin"
        path.write_bytes(payload)
        upload=("--upload-field","upload","--upload-from",path)
        for modern in (False,True):
            source=forms([field("upload","C:/PRIVATE/path.txt",b"/Ff 1048576"),field("city","Paris")],
                         modern=modern)
            self.send(source,0,error=b"caller-supplied")
            self.send(source,12,*upload,error=b"POST")
            body=self.send(source,0,*upload)
            self.assertEqual(self.info["MediaType"],"application/fdf" if modern else "application/vnd.fdf")
            self.assertIn(payload,body)
            self.assertNotIn(b"PRIVATE",body)
            result=self.read(body)
            file,city=result["Fields"]
            self.assertEqual(file["FileValue"],dict(Name=path.name,Embedded=True))
            self.assertIsNone(file["Values"])
            self.assertEqual(city["Values"],["Paris"])
            self.digest("upload",payload)
            standalone=self.out/("fields-%d.fdf"%modern)
            self.inspect(source,"--fdf-out",standalone)
            self.assertEqual([x["Name"] for x in self.read(standalone.read_bytes())["Fields"]],["city"])
            for flags,supplied in [(32,()),(34,upload)]:
                xml=self.send(source,flags,*supplied)
                self.assertNotIn(payload,xml)
                self.assertEqual([(x.get("name"),x.findtext("{*}value")) for x in ET.fromstring(xml).findall(".//{*}field")],
                                 [("city","Paris")])
            self.assertEqual(path.read_bytes(),payload)

    def test_empty_file_and_external_specifications(self):
        path=self.out/"empty.bin"
        path.write_bytes(b"")
        source=form(b"/T (upload) /FT /Tx /Ff 1048578")
        self.send(source,0,error=b"required")
        data=self.send(source,0,"--upload-field","upload","--upload-from",path)
        self.assertTrue(self.read(data)["Fields"][0]["FileValue"]["Embedded"])
        self.digest("upload",b"")
        external=fdf.fdf(b"/Fields [<< /T (external) /V << /Type /Filespec /F (no-automatic-read.txt) >> >>]")
        item,=self.read(external)["Fields"]
        self.assertFalse(item["FileValue"]["Embedded"])
        self.digest("external")
        self.read(fdf.fdf(b"/Fields [<< /T (bad) /V << /Type /Catalog /F (test) >> >>]"),error=b"file selection")

    def test_long_form_exchange_and_ancestor_selection(self):
        for modern in (False,True):
            source,name=chain(modern,depth=2049)
            content=self.send(source,0,"--fields","row.x","--set",name,"edited")
            field,=self.read(content)["Fields"]
            self.assertEqual((field["Name"],field["Values"]),(name,["edited"]))
            for option,path in [("--fdf-in",self.out/"form.fdf"),("--xfdf-in",self.out/"data.xfdf")]:
                if option=="--xfdf-in":
                    path.write_bytes(self.send(source,32,"--fields",name,"--set",name,"edited"))
                current=self.inspect(source,option,path)
                self.assertEqual(current["Fields"][0]["Values"],["edited"])
            self.assertEqual(self.send(source,5,"--fields","row.x"),b"")

    def test_cyclic_fdf_after_long_prefix(self):
        fields=[b"<< /T (n) /Kids [%d 0 R] >>"%i for i in range(3,1204)]
        fields.append(b"<< /T (tail) /Kids [2 0 R] >>")
        self.read(fdf.fdf(b"/Fields [2 0 R]",fields),error=b"field tree")

    def test_long_template_field_and_separate_widget_owner(self):
        import test_fdf_templates as templates
        from test_form_validation import DEFAULTS
        from io import BytesIO
        from pypdf import PdfReader
        root=doc.catalog(b"/Names << /Pages << /Names [(Cover) 3 0 R] >> >> "
                         b"/AcroForm << /Fields [5 0 R] "+DEFAULTS+b">>")
        for modern in (False,True):
            source,name=chain(modern,depth=1031,extra={1:root},parent=modern)
            extra=templates.pages(templates.page(templates.template(name=b"Cover",rename=False)))
            data=templates.TestFdfTemplates.append(self,source,extra)
            opened=self.inspect(data)
            field,=opened["Fields"]
            self.assertEqual((opened["PageCount"],field["Name"],field["Values"],field["Pages"]),
                             (2,name,["alpha"],[1,2]))
            reader=PdfReader(BytesIO(data),strict=True)
            linked=reader.pages[1]["/Annots"][0].get_object()
            self.assertEqual(linked["/Parent"]["/T"],"value")
            self.assertEqual(linked["/Parent"]["/Parent"]["/T"],"x")
