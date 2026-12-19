"""FDF field revisions, separate from ordinary value-only import."""
import io
import json
import os
import subprocess
import unittest
from xml.etree import ElementTree as ET

import pymupdf as mu
from pypdf import PdfReader

import test_pdf as core
import test_document as basic
import test_fdf_templates as templates
from test_fdf import fdf
from test_field_events import forms, field, choice
from test_access_rights import encrypted


def request(attr,name=b"tap",objects=(),extra=b""):
    return fdf(b"/Fields [<< /T ("+name+b") "+attr+b" >>] "+extra,objects)


def button(modern,extra=b"",values=None):
    raw=b"<< /FT /Btn /Ff 65536 /T (tap) /Subtype /Widget /F 4 /Rect [20 10 100 50] "+extra+b" >>"
    return forms([raw,field("note","now",b"/DV (start)")],widgets=b"5 0 R",modern=modern,other=values)


def icon(color=b"1 0 0",matrix=b""):
    return core.stream(color+b" rg 10 20 20 10 re f",
                       b"/Type /XObject /Subtype /Form /BBox [10 20 30 30] /Resources << >> "+matrix)


def shared(modern):
    def widget(x):
        return (b"<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [0 %d 118 %d] /F 4 >>"%(x,x+30))
    return forms([b"<< /T (person) /Ff 4 /Kids [6 0 R] >>"],widgets=b"7 0 R 8 0 R",modern=modern,
                 other={6:b"<< /Parent 5 0 R /T (code) /FT /Tx /Kids [7 0 R 8 0 R] /V (A) >>",
                        7:widget(5),8:widget(50)})


class TestFdfFieldRevision(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=basic.TestDocument.inspect

    def apply(self,data,submission,*options,error=None,password=""):
        self.source.write_bytes(data)
        f=self.out/"request.fdf"
        f.write_bytes(submission)
        new=self.out/("fields-%d.pdf"%len(list(self.out.iterdir())))
        proc=subprocess.run([*core.CHECK,"fdf-fields",self.source,f,new,*options],capture_output=True,timeout=60,
                            env={**os.environ,"FREESLATE_PDF_PASSWORD":password})
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(f.read_bytes(),submission)
        if error is not None:
            self.assertEqual(proc.returncode,1,proc.stderr)
            self.assertFalse(new.exists())
            self.assertIn(error,proc.stderr)
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.applied=json.loads(proc.stdout)
        result=new.read_bytes()
        self.assertTrue(result.startswith(data))
        self.reader=PdfReader(io.BytesIO(result),strict=True,password=password or None)
        with mu.open(stream=result,filetype="pdf") as out:
            if out.needs_pass: self.assertTrue(out.authenticate(password))
            self.assertFalse(out.is_repaired)
            self.assertEqual(out.version_count,2)
            self.assertEqual(len(out),len(self.reader.pages))
        self.widget=self.reader.pages[0]["/Annots"][0].get_object()
        return result

    def pixels(self,result,*expect):
        self.render(result)
        with mu.open(stream=result,filetype="pdf") as doc:
            pix=doc[0].get_pixmap()
            for xy,rgb in expect:
                self.assertEqual(pix.pixel(*xy),rgb,xy)
                self.assertEqual(self.rgb.getpixel(xy),rgb,xy)

    def test_direct_and_indirect_fields_share_value_and_both_flag_sets(self):
        for modern in False,True:
            for leaf in (False,True):
                body=b"<< /T (code) /V (Edited) /SetFf 7 /ClrFf 6 /SetF 48 /ClrF 16 >>"
                raw=b"2 0 R" if leaf else body
                data=request(b"/Kids ["+raw+b"]",b"person",[body] if leaf else [])
                result=self.apply(shared(modern),data)
                self.assertEqual(self.applied,["person.code"])
                owner=self.widget["/Parent"]
                self.assertEqual((owner["/V"],owner["/Ff"]),("Edited",1))
                self.assertEqual(owner["/Parent"]["/Ff"],4)
                children=[i.get_object() for i in owner["/Kids"]]
                self.assertEqual([w["/F"] for w in children],[36,36])
                for child in children:
                    self.assertIn(b"BT",child["/AP"]["/N"].get_data())
                self.assertEqual(self.inspect(result)["Fields"][0]["Values"],["Edited"])

    def test_parent_flags_apply_even_without_a_terminal_update(self):
        for modern in False,True:
            self.apply(shared(modern),request(b"/SetFf 3 /ClrFf 2",b"person"))
            owner=self.widget["/Parent"]
            self.assertNotIn("/Ff",owner)
            self.assertEqual(owner["/Parent"]["/Ff"],5)
            self.assertEqual(owner["/V"],"A")
            self.apply(shared(modern),request(b"/SetFf 8192",b"person"),error=b"password")

    def test_absolute_flags_beat_set_and_clear_on_a_merged_widget(self):
        for modern in False,True:
            data=request(b"/F 4 /SetF 16 /ClrF 4 /Ff 65537 /SetFf 2 /ClrFf 1")
            self.apply(button(modern),data)
            self.assertEqual((self.widget["/Ff"],self.widget["/F"]),(65537,4))
            self.apply(button(modern),request(b"/SetF 24 /ClrF 12 /SetFf 6 /ClrFf 2"))
            self.assertEqual((self.widget["/Ff"],self.widget["/F"]),(65540,16))

    def test_fdf_value_only_works_without_a_temporary_revision(self):
        for modern in False,True:
            self.apply(shared(modern),request(b"/Kids [<< /T (code) /V (Only) >>]",b"person"))
            self.assertEqual(self.widget["/Parent"]["/V"],"Only")
            self.assertIn(b"BT",self.widget["/AP"]["/N"].get_data())

    def test_fdf_explicit_appearance_wins_and_reuses_form_resources(self):
        for modern in False,True:
            # One form shared by normal and down, another in rollover.
            attr=b"/AP << /N 2 0 R /D 2 0 R /R 3 0 R >> /APRef << /N 9 >> /IF << /FB true >>"
            result=self.apply(button(modern),request(attr,objects=[icon(),icon(b"0 1 0")]))
            ap=self.widget["/AP"]
            self.assertEqual(set(ap),{"/N","/R","/D"})
            def graphic(key):
                return next(iter(ap[key]["/Resources"]["/XObject"].values())).get_object()
            self.assertEqual(graphic("/N").indirect_reference,graphic("/D").indirect_reference)
            self.assertNotEqual(graphic("/N").indirect_reference,graphic("/R").indirect_reference)
            self.assertIn(b"0 1 0 rg",graphic("/R").get_data())
            self.assertEqual(self.widget["/MK"]["/IF"]["/S"],"/P")
            self.pixels(result,((21,41),(255,0,0)),((98,78),(255,0,0)),((10,20),(255,255,255)))

    def test_icon_fit_conditions_position_alignment_and_nonzero_matrix(self):
        red=(255,0,0)
        white=(255,255,255)
        for condition,points in ((b"/N /A [0 0]",[((22,78),red),((42,78),white),((22,68),white)]),
                                 (b"/B",[((22,78),white),((60,64),red),((60,66),white)]),
                                 (b"/S",[((22,78),red),((98,42),red)]),
                                 (b"/N /A [1 1]",[((98,42),red),((78,42),white),((98,52),white)])):
            part=b"/AP << /N 2 0 R >> /IF << /FB true /SW "+condition+b" >>"
            out=self.apply(button(True),request(part,objects=[icon()]))
            self.pixels(out,*points)
        for scale,edge in ((b"P",white),(b"A",red)):
            part=b"/AP << /N 2 0 R >> /IF << /FB true /S /"+scale+b" /A [0 0] >>"
            out=self.apply(button(False),request(part,objects=[icon(matrix=b"/Matrix [0 1 -1 0 13 40]")]))
            self.pixels(out,((22,77),red),((96,77),edge))

    def test_icon_full_bounds_and_replacing_only_the_fit(self):
        for modern in False,True:
            src=button(modern,b"/BS << /W 4 >> /MK << /BC [0 0 0] /I 7 0 R /TP 1 >>",{7:icon()})
            for flag,edge in ((b"false",(0,0,0)),(b"true",(255,0,0))):
                result=self.apply(src,request(b"/IF << /FB "+flag+b" /S /A >>"))
                self.pixels(result,((21,41),edge),((60,60),(255,0,0)))

    def test_approved_named_page_icons_and_rotation(self):
        green=(0,255,0)
        white=(255,255,255)
        for modern in False,True:
            donor=templates.source(modern)
            mapped=self.out/"supplied.pdf"
            mapped.write_bytes(donor)
            attrs=(b"/APRef << /N << /Name (Template) /F (external) >> "
                   b"/R << /Name (Cover) /F (external) >> >> /IF << /FB true >>")
            data=request(attrs)
            self.apply(button(modern),data,error=b"authorized document")
            self.apply(button(modern),data,"--source","External",mapped,error=b"authorized document")
            result=self.apply(button(modern),data,"--source","external",mapped)
            self.assertEqual(set(self.widget["/AP"]),{"/N","/R"})
            self.pixels(result,((60,58),green),((30,58),white),((35,58),green))
            self.assertEqual(mapped.read_bytes(),donor)
        raw=templates.source(True)
        # Rebuild the table after editing the hidden page dictionary.
        with mu.open(stream=raw,filetype="pdf") as donor:
            donor.xref_set_key(10,"Rotate","90")
            mapped.write_bytes(donor.tobytes())
        result=self.apply(button(True),data,"--source","external",mapped)
        self.pixels(result,((60,58),green),((40,58),white),((46,58),green))

    def test_sorted_choice_styles_preserve_text_and_do_not_become_exports(self):
        for modern in False,True:
            attrs=(b"/Opt [[(C)(/Helv 12 Tf 0 0 1 rg)] (A) [(B)(/Helv 17 Tf 1 0 0 rg)]] "
                   b"/SetFf 524288 /V (A)")
            result=self.apply(choice(flags=0,modern=modern),request(attrs,b"area"))
            self.assertEqual(self.widget["/Opt"],["A","B","C"])
            self.assertEqual(self.widget["/V"],"A")
            self.render(result)
            def colors(pixels):
                pixels=list(pixels)
                red=sum(1 for r,g,b in pixels if r>180 and b<100 and g<100)
                blue=sum(1 for r,g,b in pixels if r<100 and g<90 and b>210)
                self.assertGreater(red,5)
                self.assertGreater(blue,2)
            colors(self.rgb.crop((0,18,40,60)).getdata())
            with mu.open(stream=result,filetype="pdf") as doc:
                pix=doc[0].get_pixmap()
                colors(pix.pixel(x,y) for x in range(40) for y in range(18,60))
            self.assertEqual(self.inspect(result)["Fields"][0]["ExportValues"],["A","B","C"])

    def test_new_choice_options_clear_stale_index_and_style_combo_items(self):
        for modern in False,True:
            self.apply(choice(modern=modern),request(b"/Opt [(One) (Two)]",b"area"))
            self.assertFalse(self.widget.get("/V"))
            self.assertFalse(self.widget.get("/I"))
            styled=b"/Opt [(One) [(Two)(/Helv 21 Tf 1 0 0 rg)]] /V (Two)"
            result=self.apply(choice(modern=modern),request(styled,b"area"))
            self.render(result)
            self.assertGreater(sum(1 for r,g,b in self.rgb.getdata() if r>150 and g<100 and b<100),15)
            self.assertEqual(self.widget["/V"],"Two")

    def test_action_and_field_event_are_opt_in_and_keep_existing_triggers(self):
        for modern in False,True:
            src=button(modern,b"/AA << /X << /S /Named /N /LastPage >> >>")
            attr=(b"/A << /S /ResetForm /Fields [(note)] /Next [<< /S /Hide /T (tap) /H false >>] >> "
                  b"/AA << /E << /S /Named /N /FirstPage >> /V << /S /Named /N /LastPage >> >>")
            data=request(attr)
            self.apply(src,data,error=b"overrides")
            result=self.apply(src,data,"--local-actions")
            self.assertEqual(set(self.widget["/AA"]),{"/X","/E","/V"})
            self.assertEqual(self.widget["/A"]["/S"],"/ResetForm")
            def values(*commands):
                return {f["Name"]:f["Values"] for f in self.inspect(result,*commands)["Fields"]}
            self.assertEqual(values()["note"],["now"])
            self.assertEqual(values("--activate","1","0")["note"],["start"])

    def test_unknown_dangerous_or_cyclic_overrides_never_publish_bytes(self):
        src=button(True)
        for part,error in ((b"/A /not-a-dictionary",b"action dictionary"),(b"/AA 42",b"action dictionary"),
                           (b"/APRef << /R << /Name (template) >> >>",b"normal"),
                           (b"/AP << /N 2 0 R >>",b"Form XObject"),
                           (b"/SetFf 32768",b"button type"),(b"/AA << /O << /S /Named /N /FirstPage >> >>",b"trigger"),
                           (b"/A << /S /Named /N /Print >>",b"local"),
                           (b"/A << /S /Hide /T (missing) >>",b"Unknown"),
                           (b"/A << /S /Named /N /NextPage /Next << /S /URI /URI (file:///outside) >> >>",b"approved"),
                           (b"/A << /S /JavaScript /JS (never) >>",b"approved")):
            self.apply(src,request(part,objects=[core.stream(b"")]),"--local-actions",error=error)
        self.apply(choice(modern=True),request(b"/V (East)",b"area"),error=b"requires Opt")
        singular=icon(matrix=b"/Matrix [1 1 1 1 0 0]")
        self.apply(src,request(b"/AP << /N 2 0 R >>",objects=[singular]),error=b"geometry")
        loop=b"<< /S /Named /N /FirstPage /Next 2 0 R >>"
        self.apply(src,request(b"/A 2 0 R",objects=[loop]),"--local-actions",error=b"cyclic")
        self.apply(src,request(b"/F 4",extra=b"/ID [<01><02>]"),error=b"different PDF identifier")
        self.apply(src,request(b"/F 4"),"--cancel",error=b"canceled")
        self.apply(src,request(b"/Ff 0 /V (public)",b"missing"),error=b"Unknown")
        for flags in (8192,1048576):
            control=forms([field("secret","hidden",b"/Ff %d"%flags)])
            self.apply(control,request(b"/Ff 0 /V (public)",b"secret"),error=b"password")

    def test_encrypted_field_copies_need_permission_and_reopen(self):
        src=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_FORM,shared(False))
        data=request(b"/Kids [<< /T (code) /V (FreshFieldText) /SetFf 1 >>]",b"person")
        self.apply(src,data,password="reader",error=b"permissions")
        result=self.apply(src,data,password="owner")
        self.assertNotIn(b"FreshFieldText",result)
        self.assertEqual(self.widget["/Parent"]["/V"],"FreshFieldText")
        self.assertTrue(self.reader.is_encrypted)

    def test_rich_string_and_stream_contribute_plain_and_formatted_values(self):
        rich=b'<body xmlns="http://www.w3.org/1999/xhtml"><p><b>Typed</b> entry</p></body>'
        for modern in False,True:
            src=forms([field("value","before",b"/Ff 33554432 /Subtype /Widget /Rect [0 0 120 90]")],
                      widgets=b"5 0 R",modern=modern)
            for raw,objects in ((b"("+rich+b")",[]),(b"2 0 R",[core.stream(rich)])):
                data=request(b"/RV "+raw,b"value",objects)
                if not modern:
                    data=data.replace(b"/Version /2.0",b"/Version /1.7")
                self.apply(src,data)
                self.assertEqual(self.widget["/V"],"Typed entry")
                xml=ET.fromstring(str(self.widget["/RV"]))
                self.assertEqual(xml.tag,"{http://www.w3.org/1999/xhtml}body")
                self.assertEqual(xml.find(".//{http://www.w3.org/1999/xhtml}b").text,"Typed")
                self.assertEqual("".join(xml.itertext()),"Typed entry")
                if modern:
                    self.assertEqual(str(self.widget["/RV"]),rich.decode())
                else:
                    self.assertEqual(xml.get("{http://www.xfa.org/schema/xfa-data/1.0}contentType"),"text/html")
                self.assertIn(b"BT",self.widget["/AP"]["/N"].get_data())
