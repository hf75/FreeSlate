"""ISO 32000, collection naming, duplicate widths and embedded CMap inheritance."""
import unittest

import test_pdf as core
import test_cid_maps as cid
import test_fonts as fonts
import test_validation as checks
import test_text_dictionaries as text


def one_level(commands,modern,**kwargs):
    return cid.embedded((1,1),(2,2),enc=b"10 0 R",paint=False,modern=modern,
                        extra={10:cid.cmap(commands,**kwargs)})


class TestCidPrecedence(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate
    ids = cid.TestCidMaps.ids

    def advice(self,code):
        return [r for r in self.report["PortabilityAdvice"] if r["Code"]==code]

    def test_collection_issuer_format_and_unknown_registration(self):
        def doc(issuer,modern):
            return cid.doc(enc=b"/Identity-H",order=b"LocalCollection",reg=issuer,paint=False,
                           program=fonts.truetype(False),modern=modern,gids=b"/Identity")
        for value in (b"Local",b"AB_X",b"ABCDE!Free",b"ABCDEF_One"):
            self.validate(doc(value,False))
            self.validate(doc(value,True),"font.cidIssuer")
        self.validate(doc(b"ADBE_Example",True))
        self.validate(doc(b"ABCDE_Example",True))
        self.assertTrue(self.advice("CidIssuer"))

    def test_default_metric_type_depends_on_edition(self):
        child = text.CHILD.replace(b"/CIDToGIDMap /Identity ",b"").replace(b"(Identity)",b"(Japan1)")
        for modern in (False,True):
            for width in (b"-5",b"0",b"500",b"500.",b"500.125"):
                data = text.font(text.CID.replace(b"/Identity-V",b"/UniJIS-UTF16-V"),modern,
                                 {6:child+b"/DW "+width+b" /FontDescriptor 7 0 R >>",7:text.details(b"Sample")})
                self.validate(data,*(("font.defaults",) if b"." in width and not modern else ()))

    def test_first_horizontal_metrics_for_pdf20(self):
        for metrics in (b"/W [634 [800] 633 635 310]",b"/W [633 634 800 634 [310]]"):
            for modern in (False,True):
                for paint in (False,True):
                    data = cid.embedded((634,1),metrics=metrics,modern=modern,paint=paint)
                    self.validate(data,*(() if modern else ("font.cidWidth",)))
                    self.assertEqual(bool(self.advice("RepeatedCidMetric")),modern)
                    if paint:
                        self.assertEqual(self.ids(data),[1,1])
                        self.assertAlmostEqual(self.page["Glyphs"][1]["X"],56 if modern else 46.2,places=4)
        control = cid.embedded((634,1),metrics=b"/W [635 638 200 634 [800]]",modern=True)
        self.validate(control)
        self.assertFalse(self.advice("RepeatedCidMetric"))

    def test_vertical_metric_groups_and_composite_names(self):
        raw = cid.embedded((7887,2),enc=b"/UniJIS-UTF16-V",modern=True,
                           metrics=b"/W2 [7887 [-750 270 800] 7886 7887 -500 320 900]")
        self.validate(raw)
        self.assertTrue(self.advice("RepeatedCidMetric"))
        self.assertFalse(self.advice("CompositeFontName"))
        self.assertEqual(self.ids(raw),[2,2])
        self.assertEqual([(round(g["X"],2),round(g["Y"],2)) for g in self.page["Glyphs"]],
                         [(34.6,46),(34.6,61)])
        altered = raw.replace(b"/BaseFont /Fixture",b"/BaseFont /Another",1)
        self.validate(altered)
        self.assertTrue(self.advice("CompositeFontName"))

    def test_deep_cmap_inheritance_and_repeated_values(self):
        for modern in (False,True):
            parent = cid.cmap(cid.BASIC+b"1 begincidchar <41> 1 endcidchar",name=b"Root")
            objects = {10:parent}
            prior = b"Root"
            for index in range(11,1035):
                name = b"L%d"%index
                commands = b"/"+prior+b" usecmap"
                if index==1034:
                    commands += b" 1 begincidchar <42> 2 endcidchar"
                objects[index] = cid.cmap(commands,name=name,parent=b"%d 0 R"%(index-1))
                prior = name
            data = cid.embedded((1,1),(2,2),enc=b"1034 0 R",code=b"4142",extra=objects,modern=modern)
            self.validate(data)
            self.assertEqual(self.ids(data),[1,2])
            for code,expected in ((1,("font.cmapDelta",)),(2,())):
                leaf = cid.cmap(b"/Root usecmap 1 begincidchar <41> %d endcidchar"%code,parent=b"10 0 R")
                data = cid.embedded((1,1),(2,2),enc=b"11 0 R",code=b"41",
                                    extra={10:parent,11:leaf},modern=modern)
                self.validate(data,*expected)

    def test_cmap_envelope_integer_operands_and_codespace_order(self):
        for modern in (False,True):
            self.validate(one_level(cid.BASIC+b"0 usefont 1 begincidchar <41> 1 endcidchar",modern))
            for op,code in ((b"1 begincidchar <41> 1.0 endcidchar","font.cid"),
                            (b"0.0 usefont","font.cmapOperator"),(b"usefont","font.cmapOperator"),
                            (b"endbfchar","font.cmapBlock"),(b"begincmap","font.cmapEnvelope"),
                            (b"endcmap 1 begincidchar <41> 1 endcidchar","font.cmapEnvelope")):
                self.validate(one_level(cid.BASIC+op,modern),code)
            self.validate(one_level(b"1 begincidchar <41> 1 endcidchar "+cid.BASIC,modern),"font.cmapSpace")
            valid = one_level(cid.BASIC,modern)
            self.validate(valid.replace(b"begincmap",b"         "),"font.cmapEnvelope")
            self.validate(valid.replace(b"endcmap",b"       "),"font.cmapEnvelope")
            self.validate(valid.replace(b"/WMode 0 def",b"/WMode 1 def"),"font.cmapMode")
