"""VisiblePages is local to a page program, including optional and nested content."""
import unittest
import zlib

import test_pdf as core
import test_document as doc
from test_type_extra import TYPE3, type3


def catalog(ids=b"5 0 R 6 0 R 7 0 R", mode=b"VisiblePages", extra=b""):
    return doc.catalog(b"/OCProperties << /OCGs [" + ids + b"] /D << /Order [" + ids +
                       b"] /ListMode /" + mode + b" " + extra + b" >> >>")


def group(title):
    return b"<< /Type /OCG /Name (" + title + b") >>"


PROPS = b"/Properties << /A 5 0 R /B 6 0 R /C 7 0 R >>"
GROUPS = {5: group(b"A"), 6: group(b"B"), 7: group(b"C")}
FORM = b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] "


class TestLayerUsage(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect

    def labels(self, data, *parameters):
        return [r["Label"] for r in self.inspect(data, *parameters)["LayerPanel"]]

    def test_visible_pages_shared_inherited_resources(self):
        def sample(mode):
            return core.pdf(b"/OC /A BDC EMC", {
                1: catalog(mode=mode, extra=b"/OFF [5 0 R]"),
                2: b"<< /Type /Pages /Count 2 /Kids [3 0 R 8 0 R] /MediaBox [0 0 120 90] /Resources << " +
                   PROPS + b" >> >>",
                **GROUPS, 8: b"<< /Type /Page /Parent 2 0 R /Contents 9 0 R >>",
                9: core.stream(b"/OC /B BDC EMC")})
        data = sample(b"VisiblePages")
        self.assertEqual(self.labels(data), ["A"])
        self.assertEqual(self.labels(data, "2"), ["B"])
        self.assertEqual(self.labels(data, "--layer", "0", "on"), ["A"])
        self.assertEqual(self.labels(sample(b"AllPages")), ["A", "B", "C"])

    def test_visible_pages_skips_comments_strings_and_inline_samples(self):
        fake = b"/OC /B BDC EMC"
        program = (b"%/OC /B BDC\n /Tag << /ActualText (" + fake + b") >> BDC EMC " +
                   b"BI /W %d /H 1 /BPC 8 /CS /G ID " % len(fake) + fake + b" EI /OC /A BDC EMC")
        source = core.pdf(program, {1: catalog(), **GROUPS, 3: doc.page(b"/Resources << " + PROPS + b" >>")})
        self.assertEqual(self.labels(source), ["A"])

    def test_visible_pages_split_contents_and_memberships(self):
        extra = (b"/Resources << /Properties << /A 5 0 R /B 6 0 R /C 7 0 R "
                 b"/X << /Type /OCMD /VE [/Or 5 0 R [/Not 7 0 R]] >> >> >>")
        source = core.pdf(b"/OC /X", {1: catalog(), **GROUPS, 3: doc.page(extra).replace(b"4 0 R", b"[4 0 R 8 0 R]"),
                                     8: core.stream(zlib.compress(b"BDC EMC"), b"/Filter /FlateDecode")})
        self.assertEqual(self.labels(source), ["A", "C"])

    def test_visible_pages_nested_form_scope(self):
        # Legacy 7.8.3 fallback refers to the page, even though both
        # enclosing forms have different definitions of /Item.
        def parent(group_id):
            return core.stream(b"/X Do", FORM + (b"/Resources << /Properties << /Item %d 0 R /Unused 7 0 R >> "
                                                   b"/XObject << /X 10 0 R >> >>" % group_id))
        def nested(page_names, local=b""):
            return core.pdf(b"/First Do /Second Do", {1: catalog(), **GROUPS,
                3: doc.page(b"/Resources << /XObject << /First 8 0 R /Second 9 0 R /Spare 11 0 R >> "
                            +page_names+b" >>"),
                8: parent(5), 9: parent(6), 10: core.stream(b"/OC /Item BDC EMC", FORM + local),
                11: core.stream(b"", FORM + b"/OC 7 0 R")})
        self.assertEqual(self.labels(nested(b"/Properties << /Item 5 0 R >>")), ["A"])
        self.assertEqual(self.labels(nested(b"/Properties << /Item 6 0 R >>")), ["B"])
        self.assertEqual(self.labels(nested(b"/Properties << /Item 7 0 R >>")), ["C"])
        self.assertEqual(self.labels(nested(b"/Properties << /Item 5 0 R >>",
                                            b" /Resources << /Properties << /Item 6 0 R >> >>")), ["B"])
        # Unresolvable ownership keeps every layer control available.
        self.assertEqual(self.labels(nested(b"")), ["A", "B", "C"])

    def test_visible_pages_soft_mask_and_tiling_programs(self):
        spec = (b"/Resources << /Pattern << /T 8 0 R >> /ExtGState << /M << /SMask << /S /Alpha /G 9 0 R >> >> >> >>")
        tile = b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 8 8] /XStep 8 /YStep 8"
        resources = b" /Resources << " + PROPS + b" >>"
        data = core.pdf(b"/M gs /Pattern cs /T scn", {1: catalog(), **GROUPS, 3: doc.page(spec),
                        8: core.stream(b"/OC /B BDC EMC", tile + resources),
                        9: core.stream(b"/OC /C BDC EMC", FORM + b"/Group << /S /Transparency >>" + resources)})
        self.assertEqual(self.labels(data), ["B", "C"])

    def test_visible_pages_type3_only_referenced_glyphs(self):
        font = TYPE3[:-2] + b"/Resources << /Properties << /A 8 0 R /B 9 0 R >> >> >>"
        for text, expected in [(b"(A) Tj", ["A"]), (b"[(B)] TJ", ["B"]), (b"[(A) 1 (B)] TJ", ["A", "B"])]:
            data = type3(b"BT /F 10 Tf " + text + b" ET", b"80 0 d0 /OC /A BDC EMC", b"80 0 d0 /OC /B BDC EMC",
                         font=font, extra={1: catalog(b"8 0 R 9 0 R"), 8: group(b"A"), 9: group(b"B")})
            self.assertEqual(self.labels(data), expected)

    def test_visible_pages_unions_spreads_and_deduplicates(self):
        data = spread()
        for pages, expected in (("1,2", ["A","B"]),("2,1,1",["A","B"]),("2,3",["B","C"]),
                                ("3,4",["C","D"]),("4",["D"])):
            self.assertEqual(self.labels(data,"--visible-pages",pages),expected)

    def test_visible_pages_annotation_appearance_states_and_icons(self):
        page = doc.page(b"/Resources << >> /Annots [8 0 R]")
        annotation = (b"<< /Subtype /Widget /Rect [20 20 70 60] /FT /Btn /Ff 65536 /T (Act) "
                      b"/AS /Press /AP << /N << /Press 9 0 R /Off 10 0 R >> /R 10 0 R /D 9 0 R >> "
                      b"/MK << /IX 11 0 R >> >>")
        def form(name):
            return core.stream(b"/OC /"+name+b" BDC 1 g 0 0 60 40 re f EMC",FORM+b" /Resources << "+PROPS+b" >>")
        for state in (b"/Press",b"/Off"):
            data = core.pdf(b"",{1:catalog(),**GROUPS,3:page,8:annotation.replace(b"/AS /Press",b"/AS "+state),
                                 9:form(b"A"),10:form(b"B"),11:form(b"C")})
            for mode in ("Normal","Rollover","Down"):
                self.assertEqual(self.labels(data,"--appearance","1","0",mode),["A","B","C"])

    def test_visible_pages_usage_actions_do_not_remove_layer_controls(self):
        trigger = (b"/AS [<< /Event /Print /Category [/Print] /OCGs [5 0 R] >> "
                   b"<< /Event /View /Category [/Zoom] /OCGs [6 0 R] >>] ")
        data = core.pdf(b"/OC /A BDC EMC /OC /B BDC EMC",{1:catalog(extra=trigger),
                        3:doc.page(b"/Resources << "+PROPS+b" >>"), **GROUPS,
                        5:group(b"A")[:-2]+b"/Usage << /Print << /PrintState /OFF >> >> >>",
                        6:group(b"B")[:-2]+b"/Usage << /Zoom << /min 1.5 >> >> >>"})
        def check(a,b,*args):
            info = self.inspect(data,*args)
            self.assertEqual([g["Visible"] for g in info["Layers"][:2]],[a,b])
            self.assertEqual([g["Label"] for g in info["LayerPanel"]],["A","B"])
        check(True,False,"--usage","View","--zoom","1")
        check(True,True,"--usage","View","--zoom","2")
        # 8.11.4.5 applies Print and Export on top of current View state.
        check(False,False,"--usage","Print")
        check(True,False,"--usage","Export")
        check(False,True,"--usage","Print","--zoom","2")
        check(True,True,"--usage","Export","--zoom","2")

    def test_visible_pages_alternate_image_and_hidden_child_layers(self):
        import test_optional_content_more as variants
        for modern in (False,True):
            data = variants.images(b"/OC 5 0 R",modern=modern,other=b"/OC 5 0 R")
            for usage in ("View","Print","Export"):
                for value in ("on","off"):
                    self.assertEqual(self.labels(data,"--usage",usage,"--layer","0",value),["Visible","Hidden"])

    def test_visible_pages_unsupported_program_keeps_author_order(self):
        def read(program):
            return self.inspect(core.pdf(program+b" /OC /A BDC EMC",
                                {1:catalog(),3:doc.page(b"/Resources << "+PROPS+b" >>"),**GROUPS}))
        for invalid in (b"/Ghost Do",b"/Unrecognised InvokeUnknown",b"/OC /Unknown BDC EMC"):
            info = read(invalid)
            self.assertEqual([e["Label"] for e in info["LayerPanel"]],["A","B","C"])
            self.assertTrue(any("Incomplete layer" in w for w in info["Warnings"]))
        info = read(b"BX /Ghost NewPrivateOperator EX")
        self.assertEqual([e["Label"] for e in info["LayerPanel"]],["A"])
        self.assertFalse(any("Incomplete layer" in w for w in info["Warnings"]))

    def test_visible_pages_postscript_is_not_a_pdf_program(self):
        data = core.pdf(b"/Opaque Do",{1:catalog(),3:doc.page(b"/Resources << "+PROPS+b" /XObject << /Opaque 8 0 R >> >>"),
                                      **GROUPS,8:core.stream(b"/OC /C BDC EMC",b"/Subtype /PS /OC 5 0 R")})
        self.assertEqual(self.labels(data),["A"])


def spread(layout=b"TwoColumnLeft", direction=b"L2R"):
    keys = b"5 0 R 6 0 R 7 0 R 8 0 R"
    page = b"<< /Type /Page /Parent 2 0 R /Contents %d 0 R >>"
    return core.pdf(b"/OC /A BDC 0 0 100 80 re f EMC", {
        1:catalog(keys)[:-2]+b"/PageLayout /"+layout+b" /ViewerPreferences << /Direction /"+direction+b" >> >>",
        2:b"<< /Type /Pages /Count 4 /Kids [3 0 R 9 0 R 10 0 R 11 0 R] /MediaBox [0 0 360 650] "
          b"/Resources << /Properties << /A 5 0 R /B 6 0 R /C 7 0 R /D 8 0 R >> >> >>",
        3:page%4,**GROUPS,8:group(b"D"),9:page%12,10:page%13,11:page%14,
        **{12+i:core.stream(b"/OC /"+bytes([c])+b" BDC 0 0 100 80 re f EMC") for i,c in enumerate(b"BCD")}})
