"""Default layers for aggregation, deep Order paths and typed usage entries."""
import subprocess
import unittest

from PIL import Image

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_group_rules as groups
import test_reference_pages as reference


def states(modern, config=b"", definition=b"", more=b"", content=core.RED, other=None):
    return checks.base(b"/OC /F BDC "+content+b" EMC",{
        1:doc.catalog(b"/OCProperties << /OCGs [5 0 R] /D << "+config+b" >> /Configs ["+more+b"] >>"),
        3:doc.page(b"/Resources << /Properties << /F 5 0 R >> >>"),
        5:b"<< /Type /OCG /Name (Example) "+definition+b" >>",**(other or {})}, modern)


class TestLayerInitial(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate
    apply = reference.TestReferencePages.apply

    def test_initial_state_preview_and_reference_aggregation(self):
        for modern in (False,True):
            source = states(modern,
                b"/AS [<< /Event /View /OCGs [5 0 R] /Category [/View] >> "
                b"<< /Event /Print /OCGs [5 0 R] /Category [/Print] >>]",
                b"/Usage << /View << /ViewState /OFF >> /Print << /PrintState /OFF >> >>")
            self.validate(source)
            self.assertEqual(self.render(source),reference.WHITE)
            for printing in (False,True):
                output = self.out / f"initial-{modern}-{printing}.png"
                result = subprocess.run([*core.CHECK,"initial-layers",self.source,output,
                                         *(["--print"] if printing else [])],capture_output=True,timeout=40)
                self.assertEqual(result.returncode,0,result.stderr)
                with Image.open(output) as image:
                    self.assertEqual(image.convert("RGB").getpixel((12,50)),reference.RED)
            # Distinct from printing through an interactive viewer. An
            # aggregator must not apply AS rules to a PDF 1.7 graphic.
            host = reference.host(modern=modern)
            color = reference.WHITE if modern else reference.RED
            self.assertEqual(self.apply(host,source).getpixel((12,50)),color)
            self.assertNotIn("unavailable",self.warnings)
            saved = self.apply(host,source,True)
            self.validate(saved)
            self.assertEqual(self.render(saved),color)

    def test_typed_usage_entries_and_design_creator(self):
        for modern in (False,True):
            def usage(item):
                return states(modern,definition=b"/Intent /Design /Usage << "+item+b" >>")
            for bad in (b"/PageElement << >>",b"/PageElement << /Subtype /Body >>",
                        b"/User << /Type /Ind >>",b"/User << /Type /Ttl /Name [] >>",
                        b"/User << /Type /Org /Name [(Example) 2] >>"):
                self.validate(usage(bad),"oc.usage")
            for kind in (b"HF",b"FG",b"BG",b"L"):
                self.validate(usage(b"/PageElement << /Subtype /"+kind+b" >>"))
                codes = {x["Code"] for x in self.report["PortabilityAdvice"]}
                self.assertEqual("LayerCreator" in codes,modern)
            self.validate(usage(b"/CreatorInfo << /Creator (Test) /Subtype /Technical >>"))
            self.assertNotIn("LayerCreator",{x["Code"] for x in self.report["PortabilityAdvice"]})

    def test_layer_user_match_by_role(self):
        for modern in (False,True):
            for role,key in ((b"Ind","--layer-name"),(b"Ttl","--layer-title"),(b"Org","--layer-org")):
                data = states(modern,b"/AS [<< /Event /View /Category [/User] /OCGs [5 0 R] >>]",
                              b"/Usage << /User << /Type /"+role+b" /Name [(Other) (Example)] >> >>",
                              content=b"/Span << /ActualText (X) >> BDC EMC")
                self.validate(data)
                self.assertEqual(self.inspect(data,key,"Example")["LogicalText"],"X")
                self.assertEqual(self.inspect(data,key,"example")["LogicalText"],"")
                self.assertEqual(self.inspect(data)["LogicalText"],"")

    def test_deep_layer_order_shared_and_cycle(self):
        for modern in (False,True):
            depth = 512
            other = {6:b"[(Collection) 7 0 R]"}
            for i in range(7,7+depth):
                other[i]=b"[%d 0 R]"%(i+1) if i<6+depth else b"[5 0 R]"
            source = states(modern,b"/Order [6 0 R 6 0 R]",other=other)
            self.validate(source)
            entries = self.inspect(source)["LayerPanel"]
            self.assertEqual([(x["Label"],x["Depth"])for x in entries],
                             [("Collection",0),("Example",depth+1)]*2)
            other[6+depth] = b"[6 0 R]"
            self.validate(states(modern,b"/Order [6 0 R]",other=other),"oc.order")
            self.validate(states(modern,b"/Order [(unwrapped) 5 0 R]"),"oc.order")

    def test_null_layer_order_and_radio_group_inherit(self):
        for modern in (False,True):
            data = groups.example(modern,groups.marks(b"A",b"B"),
                config=b"/Order [6 0 R 5 0 R] /OFF [6 0 R] /RBGroups [[5 0 R 6 0 R]]",
                more=b"<< /Order 7 0 R /RBGroups 7 0 R >> << /Order [] /RBGroups [] >>")
            self.validate(data)
            info = self.inspect(data,"--config","1","--layer","1","on")
            self.assertEqual([x["LayerIndex"] for x in info["LayerPanel"]],[1,0])
            self.assertEqual(info["LogicalText"],"B")
            info = self.inspect(data,"--config","2","--layer","1","on")
            self.assertFalse(info["LayerPanel"])
            self.assertEqual(info["LogicalText"],"AB")

    def test_event_rules_are_scoped_and_conjunctive(self):
        for modern in (False,True):
            off = b"<< /Event /View /Category [/View] /OCGs [5 0 R] >>"
            on = b"<< /Event /View /Category [/Zoom] /OCGs [5 0 R] >>"
            unused = b"<< /Event /View /Category [/View] >>"
            definition = b"/Usage << /View << /ViewState /OFF >> /Zoom << /min 1 /max 2 >> >>"
            for items,color in ((off+on,reference.WHITE),(on+off,reference.WHITE),(unused,reference.RED)):
                data = states(modern,b"/AS ["+items+b"]",definition)
                self.validate(data)
                self.assertEqual(self.render(data),color)

    def test_hidden_text_advances_at_the_same_position(self):
        for modern in (False,True):
            def text(config):
                return checks.base(b"BT /F 20 Tf 6 40 Td /OC /A BDC [(A) 45 (V)] TJ EMC (B) Tj ET",{
                    1:doc.catalog(b"/OCProperties << /OCGs [5 0 R] /D << "+config+b" >> >>"),
                    3:doc.page(b"/Resources << /Properties << /A 5 0 R >> /Font << /F "
                               b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>"),
                    5:b"<< /Type /OCG /Name (Example) >>"},modern)
            self.render(text(b""))
            expected = self.page["Glyphs"][-1]
            self.assertGreater(expected["X"],20)
            self.render(text(b"/OFF [5 0 R]"))
            self.assertEqual(self.page["Text"],"B")
            self.assertEqual(self.page["Glyphs"],[expected])
