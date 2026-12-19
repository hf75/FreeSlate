"""ISO 32000 clauses 8.11, 12.5, 13.7 and 14.11. Passive annotation validation."""
import json
import unittest

import test_pdf as core
import test_document as doc
from test_annotation_validation import annot, document
from test_form_validation import FONT
from test_field_rich import BODY
from test_appearance_iso import paint
from test_media_validation import media

AP = b"/AP << /N 6 0 R >> "
PLAIN = b"/Subtype /Form /BBox [0 0 20 30] /Resources << >> "
NORMAL = core.stream(b"",PLAIN)
SPOT = (b"[/Separation /Spot /DeviceRGB << /FunctionType 2 /Domain [0 1] /C0 [1 1 1] "
        b"/C1 [0 0 1] /N 1 >>]")
MARK = b"/F 68 /MN /Crop /AS /First /AP << /N << /First 6 0 R /Other 7 0 R >> /R 8 0 R /D 7 0 R >>"
RES = {1:doc.catalog(b"/AcroForm << /Fields [] "+FONT+b" >>"),6:NORMAL}


def marks(style=b"(Grid)",colors=b"<< /Spot "+SPOT+b" >>",modern=False):
    return document(annot(b"PrinterMark",MARK),modern=modern,
                    more={6:core.stream(b"",PLAIN+b"/MarkStyle (Selected)"),
                          7:core.stream(b"",PLAIN+b"/MarkStyle "+style),
                          8:core.stream(b"",PLAIN+b"/Colorants "+colors)})


class TestAnnotationDetails(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect

    def audit(self, data, *expected, others=False):
        self.source.write_bytes(data)
        proc=core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode,(0,1,3),proc.stderr)
        report=json.loads(proc.stdout)
        self.assertFalse(report["Recovered"])
        failures={e["Code"] for e in report["Issues"] if e["Severity"]=="Error"}
        self.assertTrue(set(expected)<=failures,(failures,expected))
        if not others:
            self.assertEqual({key for key in failures if key.startswith("annotation.")},
                             {key for key in expected if key.startswith("annotation.")},failures)
        if expected: self.assertEqual(proc.returncode,1)
        self.assertEqual(data,self.source.read_bytes())
        return report

    def test_printer_mark_object_inventory(self):
        for modern in (False,True):
            data=marks(modern=modern)
            stats=self.audit(data)["Annotations"]
            self.assertEqual([stats[k] for k in ("PrinterMarks","NormalStreams","RolloverStreams","DownStreams",
                                                  "DistinctAppearances")],[1,2,1,1,3])
            item=self.inspect(data)["PrinterMarks"][0]
            self.assertEqual((item["Name"],item["State"],item["AnnotationIndex"]),("Crop","First",0))
            forms=item["Forms"]
            self.assertEqual([(i["Slot"],i["ObjectNumber"],i["Selected"]) for i in forms],
                             [("N",6,True),("N",7,False),("R",8,False),("D",7,False)])
            self.assertEqual([i["Style"] for i in forms],["Selected","Grid","","Grid"])
            self.assertEqual(forms[2]["Colorants"],["Spot"])

    def test_unselected_print_mark_form_and_tint(self):
        for modern in (False,True):
            bad=marks(b"/Hidden",b"<< /Different "+SPOT+b" >>",modern)
            issues=self.audit(bad,"annotation.markStyle","annotation.markSeparation")["Issues"]
            self.assertEqual({i["ObjectNumber"] for i in issues if i["Code"].startswith("annotation.mark")},{7,8})
            self.audit(marks(colors=b"[]",modern=modern),"annotation.markColorants")
            self.audit(marks(colors=b"<< /Spot "+SPOT.replace(b"[0 0 1]",b"[1]")+b" >>",modern=modern),
                       "color.tint.outputs")
            data=document(annot(b"PrinterMark", b"/F 68 /AP << /N 6 0 R /D 7 0 R >>"),
                          more={6:NORMAL,7:NORMAL},modern=modern)
            self.audit(data,"annotation.printState")

    def test_appearance_form_type_and_hidden_slots(self):
        for modern in (False,True):
            item=annot(b"Circle",b"/F 2 /AP << /N 6 0 R /D << /Idle 7 0 R /Other 8 0 R >> >> /AS /Idle")
            data=document(item,more={6:NORMAL,7:core.stream(b"",PLAIN+b"/FormType 1.0"),
                                     8:core.stream(b"",b"/BBox [0 0 1 1]")},modern=modern)
            report=self.audit(data,"annotation.appearanceForm")
            self.assertEqual(report["Annotations"]["DistinctAppearances"],3)
            self.assertEqual(report["Annotations"]["DownStreams"],2)
            self.audit(document(annot(b"Square",b"/AS (Off) "+AP),more={6:NORMAL},modern=modern),
                       "annotation.state")

    def test_overlay_form_and_rgb_fill(self):
        for modern in (False,True):
            item=annot(b"Redact",AP+b"/IC [0 0 .4] /OverlayText (AnnotationOnly) /DA (/F0 9 Tf)")
            report=self.audit(document(item,more=RES,modern=modern))
            self.assertEqual(report["Annotations"]["DefaultAppearances"],1)
            self.assertNotIn("AnnotationOnly",json.dumps(report))
            self.audit(document(annot(b"Redact",AP+b"/IC [.5]"),more=RES,modern=modern),"annotation.overlayColor")
            # With RO the PDF's overlay text and interior colour are not used.
            item=annot(b"Redact",AP+b"/RO 7 0 R /OverlayText (ignored) /IC [.5]")
            stats=self.audit(document(item,more={6:NORMAL,7:NORMAL},modern=modern))["Annotations"]
            self.assertEqual((stats["RedactionOverlays"],stats["DistinctAppearances"],stats["DefaultAppearances"]),(1,2,0))
            invalid=core.stream(b"",b"/Subtype /Image /BBox [0 0 1 2]")
            self.audit(document(item,more={6:NORMAL,7:invalid},modern=modern),"annotation.appearanceForm")
            bad=core.stream(b"q",PLAIN)
            report=self.audit(document(item,more={6:NORMAL,7:bad},modern=modern))
            self.assertTrue(any(i["Code"].startswith("content.") and i["ObjectNumber"]==7 for i in report["Issues"]))

    def test_default_appearance_validation_for_markup(self):
        for modern in (False,True):
            for subtype in (b"FreeText", b"Redact"):
                def example(code,extra=b""):
                    prefix=b"/OverlayText (protected-label) " if subtype==b"Redact" else b""
                    return document(annot(subtype,AP+prefix+extra+b" /DA <"+code.hex().encode()+b">"),more=RES,modern=modern)
                self.audit(example(b"/F0 0 Tf .9 g 1 0 0 1 2 3 Tm"))
                self.audit(example(b"/Missing 0 Tf"),"annotation.fontResource")
                self.audit(example(b"/F0 8 Tf 0 g BT ET"),"annotation.appearanceOperator")
                self.audit(example(b"/F0 8 Tf 0 1 rg"),"annotation.appearanceOperand")
                self.audit(example(b"/F0 9 Tf",b"/Q 1.0"),"annotation.alignment")

    def test_language_opacity_blend_and_effect(self):
        item=annot(b"Square",AP+b"/Lang (de-CH) /ca .8 /CA 1 /BM /Multiply /BE << /S /C /I 2 >>")
        self.audit(document(item,more=RES,modern=True))
        bad=annot(b"Square",AP+b"/Lang (bad_tag) /ca -.2 /CA 1.01 /BM /NoBlend /BE << /S /C /I 2.01 >>")
        self.audit(document(bad,more=RES,modern=True),"annotation.language","annotation.opacity",
                   "annotation.blend","annotation.borderEffect")
        self.audit(document(annot(b"Square",b"/BE << /S /S /I 3 >>")))
        self.audit(document(annot(b"Line",b"/L [1 2 3 4] /IT /PolygonCloud")),"annotation.intent")

    def test_rich_text_program_and_subordinate_attributes(self):
        markup=BODY.encode()
        data=document(annot(data=b"/RC ("+markup+b") /Popup 7 0 R"),
                      annot(data=b"/IRT 5 0 R /RT /Group /RC (ignored) /Popup 8 0 R"),
                      annot(b"Popup",b"/Parent 5 0 R"),annot(b"Popup",b"/Parent 6 0 R"))
        stats=self.audit(data)["Annotations"]
        self.assertEqual((stats["RichTexts"],stats["GroupMembers"],stats["Popups"]),(1,1,2))
        self.audit(document(annot(data=b"/RC (<body><b>Missing identity</b></body>)")),
                   "annotation.richBody","annotation.richMetadata")
        self.audit(document(annot(data=b"/RC 6 0 R"),more={6:core.stream(b"<!DOCTYPE body><body/>")}),
                   "annotation.richXml")
        self.audit(document(annot(b"FreeText",AP+b"/RC ("+markup+b") /DA (/F0 9 Tf) /DS (invalid)"),more=RES),
                   "annotation.richStyle")
        self.audit(document(annot(data=b"/RC (<p>One</p><p>Two</p>) "+AP),modern=True,more=RES))

    def test_independent_author_state_histories(self):
        def review(target,person=b"(Ada)",state=b"(Accepted)",rt=b""):
            return annot(data=b"/T "+person+b" /StateModel (Review) /State "+state+b" /IRT %d 0 R "%target+rt)
        for modern in (False,True):
            data=document(review(8,state=b"(Completed)"),review(7,b"(Kai)"),annot(),review(7),modern=modern)
            stats=self.audit(data)["Annotations"]
            self.assertEqual((stats["Replies"],stats["ReviewStates"]),(3,3))
            flag=annot(data=b"/T (Ada) /StateModel (Marked) /State (Unmarked) /IRT 5 0 R")
            self.audit(document(annot(),review(5),flag,modern=modern))
            self.audit(document(annot(),review(5),review(5,b"<feff004100640061>"),modern=modern),
                       "annotation.reviewHistory")
            self.audit(document(annot(),review(5,rt=b"/RT /Group"),modern=modern),"annotation.review")

    def test_screen_page_target_and_characteristics(self):
        for modern in (False,True):
            start={1:doc.catalog(b"/OpenAction << /S /Rendition /OP 2 /AN 5 0 R >>"),6:NORMAL}
            screen=b"/P 3 0 R /T (Display) "+AP
            self.audit(document(annot(b"Screen",screen+b"/MK << /R 90 /BC [1] /BG [] /I 6 0 R >>"),
                                more=start,modern=modern))
            self.audit(document(annot(b"Screen",AP),more=start,modern=modern),"annotation.screenPage")
            self.audit(document(annot(b"Screen",screen+b"/MK << /R 45 /BC [1 0] /I << >> >>"),
                                more=start,modern=modern),"annotation.screenRotate","annotation.screenColor","annotation.screenIcon")
            self.audit(document(annot(b"Screen",screen+b"/MK 6 0 R"),more=start,modern=modern),"annotation.screenStyle")

    def test_layer_membership_for_unpainted_annotations(self):
        group=b"<< /Type /OCG /Name (Example) >>"
        a=annot(b"Circle",b"/OC 6 0 R /F 2")
        self.audit(document(a,more={6:group}),"oc.annotation")
        cat=doc.catalog(b"/OCProperties << /OCGs [6 0 R] /D << /Order [6 0 R] >> >>")
        valid=self.audit(document(a,more={1:cat,6:group}))
        self.assertFalse(any(i["Code"]=="oc.annotation" for i in valid["Issues"]))
        invalid=annot(b"Circle",b"/OC << /Type /OCMD /OCGs [6 0 R] /P /X >>")
        self.audit(document(invalid,more={1:cat,6:group}),"oc.policy")

    def test_count_unknowns_and_repeated_references(self):
        data=core.pdf(extra={3:doc.page(b"/Resources << >> /Annots [5 0 R 5 0 R 6 0 R 7 0 R]"),
                             5:annot(b"ABCD_Secret",b"/F 1 /Contents (unreported-label)"),
                             6:annot(),7:annot(b"Link",b"/Dest [3 0 R /Fit]")})
        report=self.audit(data)
        stats=report["Annotations"]
        self.assertEqual([stats[k] for k in ("Entries","Annotations","RepeatedReferences","UnknownTypes")],[4,3,1,1])
        self.assertEqual(stats["Types"],{"Text":1,"Link":1})
        self.assertNotIn("ABCD_Secret",json.dumps(stats))
        self.assertNotIn("unreported-label",json.dumps(report))

    def test_projection_follows_visible_geometry(self):
        from test_artwork import art,DEFAULT,measurements,run
        from PIL import Image
        objs=measurements()
        objs[10]=objs[10].replace(b"/N 7 0 R",b"/N 15 0 R")
        objs[15]=paint(b"1 0 1")
        data=art((DEFAULT+b" /MA [9 0 R]",),other=b"10 0 R",extra=objs)
        paths=[self.out/f"projected-{i}.png" for i in range(5)]
        run(self.source,data,f"page:{paths[0]}","activate",f"page:{paths[1]}","visible:face:0",
            f"page:{paths[2]}","visible:face:1",f"page:{paths[3]}","deactivate",f"page:{paths[4]}")
        observed=[]
        for p in paths:
            with Image.open(p) as im:
                observed.append(im.convert("RGB").getpixel((7,82))==(255,0,255))
        self.assertEqual(observed,[False,True,False,True,False])
        self.assertEqual(self.source.read_bytes(),data)

    def test_projection_exdata_and_zero_area_appearance(self):
        for subtype in (b"/MarkupGeo",b"/Markup3D"):
            item=annot(b"Projection",AP+b"/ExData << /Type /ExData /Subtype "+subtype+b" >>",b"1 1 1 4")
            report=self.audit(document(item,more=RES,modern=True))
            self.assertNotIn("MissingAppearance",{i["Code"] for i in report["Issues"]})
        for bad in (b"/Subtype /MarkupGeo",b"/Type /ExData /Subtype /Absent",b"/Type /ExData"):
            self.audit(document(annot(b"Projection",b"/ExData << "+bad+b" >>"),modern=True),"annotation.externalData")
        self.audit(document(annot(b"Text",b"/ExData << /Type /ExData /Subtype /MarkupGeo >>")),
                   "annotation.externalData")

    def test_activation_scripts_and_media_stream_roles(self):
        # Script references are checked as data only, including the second
        # spelling of a file whose two embedded streams claim different types.
        begin=b"/Activation << /Configuration 13 0 R /View 17 0 R /Scripts [11 0 R] >>"
        report=self.audit(media(begin))
        self.assertFalse(any(i["Code"].startswith("media.") for i in report["Issues"]))
        self.audit(media(begin.replace(b"11 0 R",b"7 0 R")),"media.scriptKind")
        self.audit(media(other={15:b"<< /Subtype /Video /Asset 11 0 R >>"}),"media.assetKind")
        stream=core.stream(b"inert",b"/Type /EmbeddedFile /Subtype /TEXT#2FJAVASCRIPT")
        self.assertFalse(any(i["Code"].startswith("media.") for i in self.audit(
            media(begin,{12:stream}))["Issues"]))
        item=b"<< /Type /Filespec /F (a) /UF (a) /EF << /UF 8 0 R /F 10 0 R >> >>"
        self.audit(media(other={7:item}),"media.assetKind")

    def test_required_legacy_geometry_and_path_segments(self):
        for kind,old in ((b"Polygon",b"/Vertices"),(b"PolyLine",b"/Vertices"),(b"Ink",b"/InkList")):
            def fixture(path,base):
                return document(annot(kind,AP+b"/Path "+path+b" "+base),modern=True,more=RES)
            self.audit(fixture(b"[[0 0] [0 5 5 6 12 12] [4 8]]",old+b" []"))
            self.audit(fixture(b"[[0 1]]",b""),"annotation.coordinates")
            self.audit(fixture(b"[[0 1 2 3 4 5]]",old+b" []"),"annotation.path")
            self.audit(fixture(b"[[1 2] [2 3 4 5]]",old+b" []"),"annotation.path")

    def test_decoded_paragraphs_and_sound_popup(self):
        for modern in (False,True):
            def check(text,*expected):
                self.audit(document(annot(data=AP+b"/Contents "+text),modern=modern,more=RES),*expected)
            check(b"(a\\rb)")
            check(b"<feff010a000d0061>")
            check(b"(a\\nb)","annotation.paragraph")
            check(b"<feff0061000a0062>","annotation.paragraph")
            sound=annot(b"Sound",b"/Sound 7 0 R /Popup 6 0 R")
            self.audit(document(sound,annot(b"Popup",b"/Parent 5 0 R"),more={
                7:core.stream(b"\x01",b"/Type /Sound /R 11025")},modern=modern),"annotation.soundPopup")

    def test_rollover_never_replaces_print_mark_or_unknown_type(self):
        from test_appearance_iso import TestStoredAppearance
        for modern in (False,True):
            for subtype in (b"PrinterMark",b"ABCD_Other"):
                extra=b"/AS /Main /F 68 /AP << /N 6 0 R /R 7 0 R /D 8 0 R >>"
                data=document(annot(subtype,extra,b"10 10 110 80"),more={
                    6:paint(b"0 1 0"),7:paint(b"0 0 1"),8:paint(b"1 0 1")},modern=modern)
                for mode in ("Rollover","Down"):
                    TestStoredAppearance.mode(self,data,mode)
                    self.assertEqual(self.rgb.getpixel((60,45)),(0,255,0))

    def test_stamp_intents_and_icon_types(self):
        for intent in (b"Stamp",b"StampImage",b"StampSnapshot"):
            name = b"/Name /ABCD_Company " if intent==b"Stamp" else b""
            self.audit(document(annot(b"Stamp",AP+name+b"/IT /"+intent),modern=True,more=RES))
            if not name:
                self.audit(document(annot(b"Stamp",AP+b"/Name /Approved /IT /"+intent),modern=True,more=RES),
                           "annotation.stampName")
        self.audit(document(annot(b"Stamp",AP+b"/Name (icon) /IT /LineDimension"),modern=True,more=RES),
                   "annotation.icon","annotation.intent","annotation.stampName")
        self.audit(document(annot(b"Stamp",b"/Name /Approved")))

if __name__ == "__main__":
    unittest.main()
