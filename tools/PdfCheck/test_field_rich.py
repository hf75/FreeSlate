"""Rich field data across value, field and incremental output representations."""
import unittest
from xml.etree import ElementTree as ET
import json
import pymupdf as mu
import test_pdf as core
from test_form_validation import form
from test_form_save import textbox, TestFormSave as _Save

save = _Save.save
del _Save

XHTML = 'http://www.w3.org/1999/xhtml'
XFA = 'http://www.xfa.org/schema/xfa-data/1.0'
BODY = (f'<body xmlns="{XHTML}" xmlns:xfa="{XFA}" xfa:contentType="text/html" '
        f'xfa:APIVersion="Reader:1.10" xfa:spec="2.4"><p>A</p></body>')


class TestRichFieldData(unittest.TestCase):
    setUp = core.TestImport.setUp
    save = save

    def audit(self, data, *expected, limit=False):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode, (0, 1, 3), proc.stderr)
        report = json.loads(proc.stdout)
        self.assertFalse(report["Recovered"], report)
        found = {i["Code"][5:]: i["Severity"] for i in report["Issues"] if i["Code"].startswith("form.")}
        self.assertEqual(found, {code:"Limitation" if limit or code == "richExtension" else "Error" for code in expected}, report["Issues"])
        self.assertNotIn(b"hidden-sequence", proc.stdout)
        self.assertEqual(self.source.read_bytes(),data)


    def test_api_component_order_and_xfa_revisions(self):
        import subprocess
        pairs=[["Reader:5.2","Reader:5.13"],["R:3.1.0.0","R:03.01"],
               ["R:3","R:2.1000"],["R:1."+"9"*400,"R:1.1"+"0"*400],
               ["R:0.00.01","R:0"],["R:2","S:1"],["R:1..2","R:1.2"],
               ["R:1.","R:1"],["Bad Name:1","Bad Name:2"],["R:0","R:0.00"]]
        proc=subprocess.run([*core.CHECK,"rich-versions"],
                            input="".join(json.dumps(p)+"\n" for p in pairs).encode(),
                            capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertEqual([json.loads(s) for s in proc.stdout.splitlines()],
                         [-1,0,1,-1,1,None,None,None,None,0])
        for version,wanted,wrong in [("1.5","2.0","2.4"),("1.6","2.2","2.0"),("1.7","2.4","2.2")]:
            def doc(spec):
                rich=BODY.replace("2.4",spec).encode()
                data=form(b"/FT /Tx /Ff 33554432 /DS (font:10pt Courier) /V (A) /RV 6 0 R",
                          {6:core.stream(rich)})
                return data.replace(b"%PDF-1.7",b"%PDF-"+version.encode(),1)
            self.audit(doc(wanted))
            self.audit(doc("XFA "+wanted))
            self.audit(doc(wrong),"richMetadata")
            data=textbox(more=b"/Ff 33554432").replace(b"%PDF-1.7",b"%PDF-"+version.encode(),1)
            output=self.save(data,"--set","given","New")
            with mu.open(stream=output,filetype="pdf") as out:
                root=ET.fromstring(out.xref_get_key(5,"RV")[1])
                self.assertEqual(root.get(f"{{{XFA}}}spec"),wanted)
                self.assertEqual(out.xref_get_key(5,"V"),("string","New"))

    def test_default_style_and_local_font_precedence(self):
        from test_form_validation import WIDGET
        for modern in (False,True):
            body=BODY.replace("<p>A</p>",'<p>Wi<span style="color:#00aa00">i</span></p>')
            dr=(b"/DR << /Font << /F0 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> "
                b"/MyFont << /Type /Font /Subtype /Type1 /BaseFont /Courier >> >> >> "
                b"/DA (/F0 9 Tf 0 g) /NeedAppearances true")
            visible=WIDGET.replace(b"0 0 0 0",b"5 5 115 85")
            doc=form(b"/FT /Tx /Ff 33558528 /T (given) /V (Wii) /RV 6 0 R /Kids [7 0 R] "
                     b"/DS (font-size:10pt;font-family:MyFont,Helvetica;color:#0000aa)",
                     {6:core.stream(body.encode()),7:b"<< "+visible+b"/Parent 5 0 R >>"},
                     defaults=dr,annots=b"[7 0 R]",modern=modern)
            core.TestImport.render(self,doc)
            a,b,c=self.page["Glyphs"]
            self.assertEqual(self.page["Text"],"Wii")
            self.assertAlmostEqual(b["X"]-a["X"],6,places=3)
            self.assertAlmostEqual(c["X"]-b["X"],6,places=3)
            self.assertEqual(self.html.lower().count('fill="#0000aa"'),2)
            self.assertEqual(self.html.lower().count('fill="#00aa00"'),1)

    def test_required_legacy_xfa_attributes_and_style(self):
        def legacy(body=BODY, ds=b"/DS (font:12pt Helvetica)"):
            return form(b"/FT /Tx /Ff 33554432 /V (A) /RV 6 0 R " + ds, {6:core.stream(body.encode())})
        self.audit(legacy())
        self.audit(legacy(BODY.replace(XFA,XFA+"/")))
        self.audit(legacy(ds=b""), "richDefault")
        for a,b in (("text/html","text/css"), ("2.4","2.2"), ("Reader:1.10","Reader X:1.0"),
                    ("Reader:1.10","Reader:1..0")):
            self.audit(legacy(BODY.replace(a,b)), "richMetadata")
        self.audit(legacy(BODY.replace(XHTML,"urn:other")), "richBody", "richExtension")
        self.audit(legacy(ds=b"/DS /bad"), "richStyle")
        self.audit(legacy(ds=b"/DS (font:)"), "richStyle")
        self.audit(legacy(ds=b"/DS (font: 8pt 'a;b'; /* fallback */ text-align: left;)"))

    def test_rich_value_fragments_and_inert_xml(self):
        def rich(body):
            return form(b"/FT /Tx /Ff 33554432 /V (A) /RV <"+body.encode().hex().encode()+b">", modern=True)
        self.audit(rich(f'<p xmlns="{XHTML}" style="color:#ff0000">A</p>'))
        self.audit(rich("<body><p>hidden-sequence</body>"), "richXml")
        self.audit(rich("<!DOCTYPE x [<!ENTITY test SYSTEM 'file:///hidden-sequence'>]><body>&test;</body>"),
                   "richXml")
        self.audit(rich('<p style="font-size">A</p>'), "richStyle")
        self.audit(rich('<body><script>hidden-sequence</script></body>'), "richExtension", limit=True)
        self.audit(rich('<p onclick="hidden-sequence">A</p>'), "richExtension", limit=True)
        self.audit(form(b"/FT /Tx /Ff 33554432", modern=True))

    def test_plain_edit_keeps_rich_field_and_styles(self):
        for modern in (False, True):
            data = textbox(more=b"/Ff 33558528 /Q 2", modern=modern)
            revised = self.save(data, "--set", "given", "Line & <A>\nOne  two")
            self.audit(revised)
            with mu.open(stream=revised,filetype="pdf") as doc:
                self.assertEqual(doc.version_count,2)
                self.assertFalse(doc.is_repaired)
                root=ET.fromstring(doc.xref_get_key(5,"RV")[1])
                self.assertEqual(root.tag,f"{{{XHTML}}}body")
                self.assertEqual("".join(root.itertext()),"Line & <A>One  two")
                self.assertEqual(len(root.findall(f".//{{{XHTML}}}br")),1)
                if not modern:
                    self.assertEqual(root.get(f"{{{XFA}}}spec"),"2.4")
                    self.assertEqual(doc.xref_get_key(5,"DS")[1],"text-align:right")
            replaced = self.save(revised, "--rich", "given", "<body><p><b>Öl</b></p></body>")
            self.audit(replaced)
            with mu.open(stream=replaced, filetype="pdf") as doc:
                self.assertEqual(doc.xref_get_key(5,"V"),("string","Öl"))
                self.assertIn("Öl",doc[0].get_text())

    def test_rich_stream_threshold_and_non_ascii(self):
        data = textbox(more=b"/Ff 33558528 /DS (text-align:center)")
        # Keep the command line short enough on Windows.
        text = "a" + "&" * 6900 + "é"
        output = self.save(data, "--set", "given", text)
        self.audit(output)
        with mu.open(stream=output, filetype="pdf") as doc:
            self.assertEqual(doc.xref_get_key(5,"DS")[1],"text-align:center")
            kind,value=doc.xref_get_key(5,"RV")
            self.assertEqual(kind,"xref")
            root=ET.fromstring(doc.xref_stream(int(value.split()[0])))
            self.assertEqual("".join(root.itertext()),text)

    def test_explicit_zero_and_multiline_length_during_edit(self):
        for modern in (False, True):
            data = textbox(more=b"/MaxLen 0", modern=modern)
            self.save(data, "--set", "given", "x", error=b"MaxLen")
            data = textbox(more=b"/Ff 4096 /MaxLen 3", modern=modern)
            copy = self.save(data, "--set", "given", "A\r\nB")
            self.audit(copy)
            with mu.open(stream=copy, filetype="pdf") as doc:
                self.assertEqual(doc.xref_get_key(5,"V")[1].splitlines(),["A","B"])
            self.save(data, "--set", "given", "A\r\nBC", error=b"MaxLen")

    def test_rich_device_colours_and_plain_copy(self):
        from test_form_save import appearance
        for modern in (False,True):
            before=textbox(more=b"/Ff 33558528 /DS (font:10pt Helvetica)",modern=modern)
            rich='<body><p style="color:#ff0000">A<span style="color:rgb(0,0,255)">B</span></p></body>'
            saved=self.save(before,"--rich","given",rich)
            with mu.open(stream=saved,filetype="pdf") as out:
                obj,program=appearance(out)
                self.assertEqual(out.xref_get_key(5,"V"),("string","AB"))
                self.assertNotIn(b"ICCBased",program)
                self.assertIn(b"1 0 0 rg",program)
                self.assertIn(b"0 0 1 rg",program)
                self.assertEqual(out.xref_get_key(obj,"Resources/ColorSpace")[0],"null")
                spans=out[0].get_text("dict")["blocks"][0]["lines"][0]["spans"]
                self.assertEqual([(run["text"],run["color"]) for run in spans],[("A",0xff0000),("B",255)])
