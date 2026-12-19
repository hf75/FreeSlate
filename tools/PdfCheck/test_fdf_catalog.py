"""FDF 1.2 envelopes and the effective 1.7/2.0 catalog, field and annotation types."""
import unittest

import test_pdf as core
import test_fdf
from test_fdf import fdf


def alternate(entries, objects=(), modern=True, table=False):
    data = fdf(entries,objects,table=table)
    return data if modern else data.replace(b"/Version /2.0",b"/Version /1.7",1)


class TestFdfCatalog(unittest.TestCase):
    setUp = core.TestImport.setUp
    read = test_fdf.TestFdf.read

    def test_fdf_catalog_version_trailer_index_and_identifier_types(self):
        for modern in (False,True):
            for table in (False,True):
                data = alternate(b"/F (source.pdf) /ID [<007f> <1234>]",modern=modern,table=table)
                info = self.read(data)
                self.assertEqual(info["Version"],"2.0" if modern else "1.7")
                self.assertEqual(info["Identifiers"],["007F","1234"])
                self.read(data.replace(b"/Version /",b"/Version  "),b"version")
                self.read(data.replace(b"1 0 R >>",b"1     >>"),b"root reference")
                if table:
                    self.read(data.replace(b"trailer",b"0 1\n0000000000 65535 f \ntrailer"),b"cross-reference")
                    self.read(data.replace(b"65535 f",b"65536 f"),b"cross-reference")
        for value in (b"[]",b"[<00>]",b"[<00> /B]"):
            self.read(fdf(b"/ID "+value),b"FDF")
        self.read(fdf().replace(b"/Version /2.0",b"/Version /1.0"),None)
        self.assertEqual(self.read(fdf().replace(b"/Version /2.0",b""))["Version"],"1.2")

    def test_fdf_status_target_scripts_and_local_differences(self):
        for modern in (False,True):
            data = alternate(b"/Status <8081A0> /Encoding /utf_8 /Target (Review) /Differences 2 0 R "
                b"/JavaScript << /Doc [/one (PRIVATE) /two 3 0 R] /Before (PRIVATE) "
                b"/After 3 0 R /AfterPermsReady (PRIVATE) >>", [core.stream(b"PRIVATE"),core.stream(b"PRIVATE")],modern)
            obj = self.read(data)
            self.assertEqual((obj["Status"],obj["Target"],obj["FieldEncoding"]),("•†€","Review","utf_8"))
            self.assertTrue(obj["HasDifferences"])
            self.assertEqual(obj["Scripts"],dict(DocumentCount=2,Before=True,After=True,AfterPermsReady=True))
        for value,error in ((b"/Status /tag",b"Status"),(b"/Status <9f>",b"Status"),
                            (b"/Encoding (utf_8)",b"encoding"),(b"/Target 1",b"Target"),
                            (b"/Differences << >>",b"differences"),(b"/Pages [] /Status (ok)",b"cannot accompany"),
                            (b"/JavaScript << /Doc [/odd] >>",b"script pairs"),
                            (b"/JavaScript << /Doc [/one 9] >>",b"script pair"),
                            (b"/JavaScript << /After /bad >>",b"script value")):
            self.read(fdf(value),error)

    def test_fdf_annotation_ordinal_and_allowed_subtypes(self):
        allowed = (b"Text",b"Square",b"Polygon",b"PolyLine",b"Ink",b"FileAttachment",b"Popup",b"Watermark")
        def annotation(kind,page):
            return b"<< /Subtype /"+kind+b" /Rect [0 0 2 3] /Page "+page+b" >>"
        for modern in (False,True):
            entries = b"/Annots [" + b" ".join(annotation(k,str(i).encode()) for i,k in enumerate(allowed)) + b"]"
            items = self.read(alternate(entries,modern=modern))["Annotations"]
            self.assertEqual([(i["Type"],i["Page"]) for i in items],[(v.decode(),i+1) for i,v in enumerate(allowed)])
            indirect = alternate(b"/Annots [<< /Subtype /Text /Page 2 0 R /Rect [0 0 1 1] >>]",[b"3"],modern)
            self.assertEqual(self.read(indirect)["Annotations"][0]["Page"],4)
            self.read(indirect.replace(b"obj\n3\n",b"obj\n3.0\n"),b"annotation page")
        for page in (b"-1",b"0.0",b"1.5",b"null",b"(1)",b"2147483647"):
            self.read(fdf(b"/Annots ["+annotation(b"Text",page)+b"]"),b"annotation page")
        self.read(fdf(b"/Annots [<< /Subtype /Text >>]"),b"annotation page")
        for kind in (b"Link",b"Movie",b"Widget",b"PrinterMark",b"Screen",b"TrapNet"):
            self.read(fdf(b"/Annots ["+annotation(kind,b"0")+b"]"),b"annotation subtype")

    def test_fdf_lexical_flags_field_names_and_option_appearances(self):
        for modern in (False,True):
            value = b"/Encoding /utf_8 /Fields [<< /T (town) /Opt [(Nice) [<4BC3B66C6E> (/F 9 Tf)]] /V (Nice) " \
                    b"/SetFf 3 /ClrFf 1 /F 2147483648 /SetF 0.0 >>]"
            item, = self.read(alternate(value,modern=modern))["Fields"]
            self.assertEqual(item["Options"],["Nice","Köln"])
            self.assertEqual(item["OptionDetails"][1]["AppearanceHex"],b"/F 9 Tf".hex().upper())
            self.assertEqual(item["WidgetFlags"]["Replace"],-2147483648)
            self.assertEqual(item["FieldFlags"]["Clear"],1)
        for value,error in ((b"/Ff 0.0",b"flags"),(b"/SetF 1.0",b"flags"),(b"/ClrFf -1.0",b"flags"),
                            (b"/Opt [/A]",b"choice option"),(b"/Opt [[(A) 2]]",b"choice option"),
                            (b"/Opt [[(A)]]",b"choice option")):
            self.read(fdf(b"/Fields [<< /T (x) "+value+b" >>]"),error)
        self.read(fdf(b"/Fields [<< /T (x.y) >>]"),b"field name")

    def test_fdf_icon_fit_and_local_appearance_before_external_reference(self):
        form = b"/Fields [<< /T (button) /AP << /N 2 0 R /R 2 0 R >> /APRef << /N 42 >> /IF "
        for modern in (False,True):
            data = alternate(form+b"<< /SW /B /S /P /A [0.2 1] /FB true >> >>]",[core.stream(b"q Q")],modern)
            item, = self.read(data)["Fields"]
            self.assertEqual(item["AppearanceStates"],["N","R"])
            self.assertEqual(item["AppearanceReferences"],[])
            self.assertEqual(item["IconFit"],dict(ScaleWhen="B",Scaling="P",Left=.2,Bottom=1,FitBounds=True))
            data = alternate(form+b"<< >> >>]",[core.stream(b"q Q")],modern)
            item, = self.read(data)["Fields"]
            self.assertEqual(item["IconFit"],dict(ScaleWhen="A",Scaling="P",Left=.5,Bottom=.5,FitBounds=False))
        for invalid in (b"/SW /X",b"/S /X",b"/A [1]",b"/A [0 1.1]",b"/A [null 1]"):
            self.read(fdf(form+b"<< "+invalid+b" >> >>]",[core.stream(b"")]),b"icon")
        for invalid in (b"/N << /On 2 0 R >>",b"/R 2 0 R"):
            self.read(fdf(b"/Fields [<< /T (button) /AP << "+invalid+b" >> >>]",[core.stream(b"")]),b"appearance")

    def test_fdf_page_and_template_boolean(self):
        for modern in (False,True):
            data = alternate(b"/Pages [<< /Info << /Label (Job) >> /Templates "
                             b"[<< /TRef << /Name (Cover) >> /Rename false >>] >>]",modern=modern)
            page, = self.read(data)["Pages"]
            self.assertTrue(page["HasPageInformation"])
            self.assertEqual(page["Information"],[dict(Key="Label",Kind="String",Value="Job")])
            self.assertFalse(page["Templates"][0]["Rename"])
            self.read(data.replace(b"/Rename false",b"/Rename 0"),b"Rename")
            self.read(data.replace(b"/Info << /Label (Job) >>",b"/Info /X"),b"dictionaries")

    def test_fdf_page_information_exposes_scalars_without_opening_streams(self):
        attrs=(b"/Pages [<< /Info << /Id 4 /Label 2 0 R /Print false /Class /Label /Box [0 0 20 20] "
               b"/Other << /Self 1 0 R >> /Private 3 0 R /Null null >> /Templates [<< /TRef << /Name (Cover) >> >>] >> "
               b"<< /Templates [<< /TRef << /Name (Next) >> >>] >>]")
        for modern in False,True:
            data=alternate(attrs,[b"(Page A)",core.stream(b"not encoded",b"/Filter /FlateDecode")],modern)
            first,second=self.read(data)["Pages"]
            props={x["Key"]:(x["Kind"],x["Value"]) for x in first["Information"]}
            self.assertEqual(props,dict(Id=("Integer","4"),Label=("String","Page A"),Print=("Boolean","false"),
                Class=("Name","Label"),Box=("Array",None),Other=("Dictionary",None),Private=("Stream",None)))
            self.assertFalse(second["HasPageInformation"])
            self.assertEqual(second["Information"],[])
