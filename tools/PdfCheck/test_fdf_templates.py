"""FDF templates, field naming, sharing and transactional composition."""
import io
import json
import os
import subprocess
import unittest

import pymupdf as mu
from pypdf import PdfReader

import test_pdf as core
import test_document as doc
from test_fdf import fdf
from test_form_save import DR, FONT
from test_validation import base


def page(*templates):
    return b"<< /Templates ["+b" ".join(templates)+b"] >>"


def pages(*items,more=b""):
    return fdf(b"/Pages ["+b" ".join(items)+b"] "+more)


def template(value=None,*,name=b"Template",key=b"given",file=None,rename=None,
             attrs=b"",fields=None,extra=b""):
    body = b"<< /TRef << /Name ("+name+b")"
    if file is not None:
        body += b" /F ("+file+b")"
    body += b" >> "
    if rename is not None:
        body += b"/Rename "+(b"true" if rename else b"false")
    if fields is None and (value is not None or attrs):
        values = b" /V ("+value+b")" if value is not None else b""
        fields = b"<< /T ("+key+b")"+values+b" "+attrs+b" >>"
    if fields is not None:
        body += b" /Fields ["+fields+b"]"
    return body+b" "+extra+b" >>"


def source(modern=False,*,template_name=b"Template",field_name=b"given",old=b"given",
           hidden=b"",extra=b"",content=b"0 1 0 rg 0 0 120 90 re f",font=b"Helvetica"):
    form = b"/AcroForm << /Fields [8 0 R] "+DR.replace(b"6 0 R",b"9 0 R")+b" >>"
    tree = b"/Names << /Pages << /Names [(Cover) 3 0 R] >> /Templates << /Names [("+template_name+b") 10 0 R] >> >>"
    def field(name,owner,word,rect,more=b""):
        return (b"<< /Type /Annot /Subtype /Widget /F 4 /FT /Tx /T ("+name+b") /V ("+
                word+b") /Rect ["+rect+b"] /P %d 0 R "%owner+more+b" >>")
    return base(core.RED,{
        1:doc.catalog(tree+form+extra),
        2:b"<< /Type /Pages /MediaBox [0 0 120 90] /Resources << >> /Kids [3 0 R 5 0 R 6 0 R 7 0 R] /Count 4 >>",
        3:doc.page(b"/Annots [8 0 R]"),5:core.PAGE,6:core.PAGE,7:core.PAGE,
        8:field(old,3,b"Old",b"4 41 114 66"),
        9:FONT.replace(b"Helvetica",font),
        10:b"<< /Type /Template /MediaBox [0 0 120 90] /Resources << >> /Annots [11 0 R] /Contents 12 0 R >>",
        11:field(field_name,10,b"Seed",b"4 14 114 39",hidden),
        12:core.stream(content)},modern)


def widgets(pdf,number):
    return [(widget.field_name,widget.field_value,widget.xref) for widget in pdf[number-1].widgets()]


class TestFdfTemplates(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect

    def append(self,data,request,*options,error=None,password=""):
        self.source.write_bytes(data)
        f = self.out/"request.fdf"
        f.write_bytes(request)
        new = self.out/("assembled-%d.pdf" % len(list(self.out.iterdir())))
        proc = subprocess.run([*core.CHECK,"fdf-pages",self.source,f,new,*options],capture_output=True,timeout=60,
                              env={**os.environ,"FREESLATE_PDF_PASSWORD":password})
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(f.read_bytes(),request)
        if error is not None:
            self.assertEqual(proc.returncode,1,proc.stderr)
            self.assertFalse(new.exists())
            self.assertIn(error,proc.stderr)
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.placements = json.loads(proc.stdout)
        result = new.read_bytes()
        self.assertTrue(result.startswith(data))
        self.reader = PdfReader(io.BytesIO(result),strict=True,password=password or None)
        with mu.open(stream=result,filetype="pdf") as out:
            if out.needs_pass: self.assertTrue(out.authenticate(password))
            self.assertFalse(out.is_repaired)
            self.assertEqual(out.version_count,2)
            self.assertEqual(len(out),len(self.reader.pages))
        return result

    def test_conflicts_get_page_template_and_zero_based_ordinal(self):
        for modern in False,True:
            request = pages(page(template(b"First"),template(b"Second",rename=True)),page(template(b"Third")))
            data = self.append(source(modern),request)
            names = ["P5.Template_0.given","P5.Template_1.given","P6.Template_0.given"]
            self.assertEqual([x["TargetName"] for x in self.placements],names)
            self.assertEqual([x["Ordinal"] for x in self.placements],[0,1,0])
            self.assertEqual([x["Page"] for x in self.placements],[5,5,6])
            fields = self.reader.get_fields()
            self.assertEqual([fields[x]["/V"] for x in ["given",*names]],["Old","First","Second","Third"])
            with mu.open(stream=data,filetype="pdf") as doc:
                self.assertEqual([(n,v) for n,v,i in widgets(doc,5)],list(zip(names[:2],["First","Second"])))
                self.assertEqual(widgets(doc,6)[0][:2],(names[2],"Third"))
                self.assertEqual(doc[4].get_pixmap().pixel(3,3),(0,255,0))
            info = self.inspect(data,"5")
            self.assertEqual(info["PageCount"],6)
            self.assertEqual({x["Name"] for x in info["Fields"]},{"given",*names})

    def test_disabled_rename_updates_all_widgets_for_the_same_name(self):
        for modern in False,True:
            request = pages(page(template(b"First",rename=False,attrs=b"/SetF 16")),
                            page(template(b"Final",rename=False,attrs=b"/SetFf 2 /ClrF 4")))
            data = self.append(source(modern),request)
            self.assertEqual([x["TargetName"] for x in self.placements],["given","given"])
            old = self.reader.trailer["/Root"]["/AcroForm"]["/Fields"][0].get_object()
            self.assertEqual((old["/T"],old["/V"],old["/Ff"]),("given","Final",2))
            self.assertNotIn("/Subtype",old)
            self.assertEqual(len(old["/Kids"]),3)
            for i,page_number in enumerate((1,5,6)):
                widget = old["/Kids"][i].get_object()
                self.assertEqual(widget["/F"],16)
                self.assertEqual(widget.raw_get("/Parent").idnum,8)
                self.assertEqual(widget.raw_get("/P"),self.reader.pages[page_number-1].indirect_reference)
                self.assertIn("/N",widget["/AP"])
            with mu.open(stream=data,filetype="pdf") as doc:
                self.assertEqual([widgets(doc,p)[0][1] for p in (1,5,6)],["Final"]*3)
                for p in (1,5,6):
                    self.assertIn("Final",doc[p-1].get_text())
            [shared] = self.inspect(data,"5")["Fields"]
            self.assertEqual((shared["Name"],shared["Values"],shared["Pages"]),("given",["Final"],[1,5,6]))

    def test_an_unused_name_stays_unchanged_and_prefixes_do_not_collide(self):
        original = source(field_name=b"part",old=b"P5",template_name=b"Item.A")
        item = template(b"Name",key=b"part",name=b"Item.A")
        data = self.append(original,pages(page(item,item)))
        names = ["part","P5_1.Item%2EA_1.part"]
        self.assertEqual([x["TargetName"] for x in self.placements],names)
        fields = self.reader.get_fields()
        for name in names:
            self.assertEqual(fields[name]["/V"],"Name")
        self.assertEqual(fields["P5"]["/V"],"Old")
        self.assertEqual(self.inspect(data,"5")["PageCount"],5)

    def test_field_selection_is_distinct_from_an_omitted_array(self):
        data = self.append(source(),pages(page(template(fields=b"")),page(template())))
        self.assertEqual([x["TargetName"] for x in self.placements],["P6.Template_0.given"])
        with mu.open(stream=data,filetype="pdf") as out:
            self.assertEqual(widgets(out,5),[])
            self.assertEqual(widgets(out,6)[0][1],"Seed")
            self.assertEqual(out[4].get_pixmap().pixel(3,3),(0,255,0))

    def test_external_mapping_is_explicit_and_resources_are_isolated(self):
        key = b"form.pdf"
        path = self.out/key.decode()
        external = source(font=b"Courier",content=b"0 0 1 rg 0 0 60 90 re f")
        path.write_bytes(external)
        request = pages(page(template(b"Here"),template(b"There",file=key)))
        original = source()
        self.append(original,request,error=b"authorized document")
        self.append(original,request,"--source","Form.pdf",path,error=b"authorized document")
        data = self.append(original,request,"--source","form.pdf",path)
        self.assertEqual(path.read_bytes(),external)
        form = self.reader.trailer["/Root"]["/AcroForm"]
        fonts = form["/DR"]["/Font"]
        self.assertEqual(fonts["/F"]["/BaseFont"],"/Helvetica")
        self.assertEqual(fonts["/Fdf1"]["/BaseFont"],"/Courier")
        self.assertIn("/Fdf1",self.reader.get_fields()["P5.Template_1.given"].indirect_reference.get_object()["/DA"])
        with mu.open(stream=data,filetype="pdf") as out:
            raster = out[4].get_pixmap()
            self.assertEqual(raster.pixel(5,5),(0,0,255))
            self.assertEqual(raster.pixel(86,5),(0,255,0))
            self.assertEqual([v for n,v,i in widgets(out,5)],["Here","There"])

    def test_visible_named_page_inherits_geometry_and_is_reusable(self):
        data = self.append(source(),pages(page(template(b"First",name=b"Cover")),
                                          page(template(b"Next",name=b"Cover"))))
        with mu.open(stream=data,filetype="pdf") as out:
            for n,value in [(1,"Old"),(5,"First"),(6,"Next")]:
                self.assertEqual(widgets(out,n)[0][1],value)
                self.assertEqual(out[n-1].get_pixmap().pixel(3,3),(255,0,0))
                self.assertEqual(tuple(out[n-1].rect),(0,0,120,90))
        with mu.open(stream=source(),filetype="pdf") as out:
            compressed = out.tobytes(use_objstms=1,deflate=True)
        other = self.append(compressed,pages(page(template(b"Stream"))))
        self.assertIn(b"/Type /XRef",other[len(compressed):])
        self.assertEqual(self.inspect(other,"5")["PageCount"],5)

    def test_external_template_can_supply_a_new_form(self):
        path = self.out/"manual.pdf"
        path.write_bytes(source())
        request = pages(page(template(b"One",file=b"named")))
        result = self.append(base(),request,"--source","named",path)
        self.assertEqual(self.reader.get_fields()["given"]["/V"],"One")
        self.assertEqual(self.inspect(result,"2")["Fields"][0]["Pages"],[2])

    def test_protected_copies_enforce_permissions_and_reopen(self):
        from test_access_rights import encrypted
        for method in mu.PDF_ENCRYPT_AES_128,mu.PDF_ENCRYPT_AES_256:
            protected = encrypted(method,mu.PDF_PERM_PRINT,source(modern=method==mu.PDF_ENCRYPT_AES_256))
            request = pages(page(template(b"ProtectedValue")))
            self.append(protected,request,error=b"permissions",password="reader")
            data = self.append(protected,request,password="owner")
            self.assertNotIn(b"ProtectedValue",data)
            self.assertNotIn(b"ProtectedValue".decode().encode("utf-16-be").hex().upper().encode(),data)
            with mu.open(stream=data,filetype="pdf") as out:
                self.assertTrue(out.needs_pass)
                self.assertTrue(out.authenticate("reader"))
                self.assertEqual(widgets(out,5)[0][1],"ProtectedValue")

    def test_unknown_or_unsafe_inputs_leave_no_output(self):
        original = source()
        self.append(original,pages(page(template(name=b"Nonexistent"))),error=b"Unknown FDF named page")
        self.append(original,pages(page(template(b"Wrong",key=b"noField"))),error=b"Unknown FDF template field")
        self.append(original,pages(page()),error=b"needs a template")
        self.append(original,pages(page(template()),more=b"/ID [<01><02>]"),error=b"different PDF identifier")
        self.append(original,pages(page(template())), "--cancel",error=b"canceled")
        self.append(original,pages(page(template(b"Forbidden",attrs=b"/SetFf 8192"))),error=b"password")
        self.append(original,pages(page(template(b"Right")),page(template(b"Not",attrs=b"/A << /S /Named /N /NextPage >>"))),
                    error=b"overrides")
        self.append(source(hidden=b"/MaxLen 2"),pages(page(template(b"Longer"))),error=b"MaxLen")
        self.append(source(hidden=b"/Ff 8192"),pages(page(template(b"Private"))),error=b"password")
        self.append(source(extra=b"/MarkInfo << /Marked true >>"),pages(page(template())),error=b"untagged")
