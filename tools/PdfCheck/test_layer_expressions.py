"""Visibility expressions, intent namespace and private uses of the OC tag."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_group_rules as groups
import test_layer_usage as layers


def tree(modern=True, depth=1024, cycle=False):
    items = {
        1: layers.catalog(extra=b"/OFF [5 0 R]"), **layers.GROUPS,
        3: doc.page(b"/Resources << /Properties << /Test << /Type /OCMD /VE 8 0 R /P /AnyOn /OCGs [5 0 R] >> >> >>"),
        8: b"[/Not 9 0 R]",
    }
    for i in range(9,9+depth):
        child = b"%d 0 R" % (i+1) if i<8+depth else (b"8 0 R" if cycle else b"5 0 R")
        # A shared graph has linear size but exponentially many paths.
        items[i] = b"[/Or "+child+b" "+child+b"]"
    return checks.base(groups.marks(b"Test"),items,modern)


class TestLayerExpressions(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate

    def test_indirect_visibility_expression_graph(self):
        for modern in (False, True):
            data = tree(modern)
            self.validate(data)
            result = self.inspect(data)
            self.assertEqual(result["LogicalText"],"A")
            self.assertEqual([x["Label"] for x in result["LayerPanel"]],["A"])
            self.assertEqual(self.inspect(data,"--layer","0","on")["LogicalText"],"")
            self.validate(tree(modern,100,True),"oc.expression")

    def test_expression_namespace_and_compatibility(self):
        for modern in (False, True):
            for intent in (b"/Measure",b"/All",b"[/View /Unregistered]"):
                self.validate(groups.example(modern,b"",second=b"/Intent "+intent),"oc.definition")
            extra = groups.example(modern,b"",second=b"/Intent [/Design /ADBE_Measure]",
                                   more=b"<< /Intent /ADBE_Measure >>")
            self.validate(extra,*(() if modern else ("oc.definition","oc.intent")))
            member = b"/M << /Type /OCMD /VE [/Not 5 0 R] >>"
            data = groups.example(modern,groups.marks(b"M"),member)
            self.validate(data)
            self.assertTrue(any(x["Code"]=="LayerExpressionFallback" for x in self.report["PortabilityAdvice"]),self.report)
            self.assertEqual(self.inspect(data)["LogicalText"],"")

    def test_optional_content_uses_named_properties(self):
        for modern in (False, True):
            for tail in (b" BDC EMC",b" DP"):
                self.validate(groups.example(modern,b"/OC << /Type /OCMD >>"+tail),"content.layer.property")
            # A different application is allowed to use the same tag.
            data = groups.example(modern,b"/OC /Other BDC "+core.RED+b" EMC",
                                  b"/Other << /Type /Private /P /AnyOff /OCGs [5 0 R] >>")
            self.validate(data)
            self.assertEqual(self.render(data),(255,0,0))
            direct = groups.example(modern,b"/OC << /VE [/Not null] >> BDC "+core.RED+b" EMC")
            self.validate(direct)
            self.assertEqual(self.render(direct),(255,0,0))

    def test_nested_group_visibility_and_shared_memberships(self):
        for modern in (False, True):
            a = b"/OC /A BDC "
            b = b"/OC /B BDC "
            m = b"/Reverse << /Type /OCMD /OCGs 5 0 R /P /AnyOff >>"
            content = (a+groups.marks(b"B")+b" EMC "+b+groups.marks(b"A")+b" EMC "+
                       groups.marks(b"Reverse",b"A",b"Reverse"))
            for off,expected in [(b"", "AAB"),(b"5 0 R","AC"),(b"6 0 R","B"),(b"5 0 R 6 0 R","AC")]:
                data = groups.example(modern,content,m,b"/OFF ["+off+b"]")
                self.assertEqual(self.inspect(data)["LogicalText"],expected)

    def test_layer_nesting_recommendation(self):
        for modern in (False,True):
            for content,advice in ((b"/Span BMC /OC /A BDC EMC EMC /Span BMC /OC /A BDC EMC EMC",False),
                                   (b"/OC /A BDC /OC /B BDC EMC EMC /Span BMC EMC",False),
                                   (b"/OC /A BDC /Span BMC EMC EMC",True)):
                self.validate(groups.example(modern,content))
                self.assertEqual("LayerNesting" in {i["Code"] for i in self.report["PortabilityAdvice"]},advice)
