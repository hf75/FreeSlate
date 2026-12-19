"""Group registration, membership policies, application of intent and catalog fallback."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_optional_content_more as variants
import test_interaction_iso as interaction


def example(modern, content, definitions=b"", config=b"", groups=b"5 0 R 6 0 R",
            more=b"", second=b"", omitted=False):
    catalog = (b"" if omitted else
               b"/OCProperties << /OCGs [" + groups + b"] /D << " + config + b" >> /Configs [" + more + b"] >>")
    return checks.base(content,{
        1:doc.catalog(catalog),
        3:doc.page(b"/Resources << /Properties << /A 5 0 R /B 6 0 R " + definitions + b">> >>"),
        5:b"<< /Type /OCG /Name (First) >>",
        6:b"<< /Type /OCG /Name (Second) " + second + b" >>",
        7:b"null",
    },modern)


def marks(*keys):
    return b" ".join(b"/OC /%s BDC /Span << /ActualText (%c) >> BDC EMC EMC" % (key,65+i)
                     for i,key in enumerate(keys))


class TestGroupRules(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate
    custom = interaction.TestLayerInteraction.custom

    def test_group_register_and_configuration_disjointness(self):
        for modern in (False,True):
            self.validate(example(modern,marks(b"A",b"B"),groups=b"5 0 R"),"oc.unlisted")
            self.validate(example(modern,marks(b"A",b"B"),groups=b"5 0 R null 7 0 R 6 0 R"))
            data = example(modern,marks(b"A"),more=b"<< /ON [5 0 R] /OFF [5 0 R] >>")
            self.validate(data,*(["oc.conflict"] if modern else []))
            self.validate(example(modern,marks(b"A"),config=b"/ON [5 0 R null] /OFF [7 0 R 6 0 R]"))

    def test_absent_optional_content_properties_disable_membership_and_alternates(self):
        # If both groups were merely set to ON the AnyOff expression would hide the mark.
        member = b"/Hide << /Type /OCMD /OCGs [5 0 R 6 0 R] /P /AnyOff >>"
        content = b"/OC /Hide BDC " + core.RED + b" EMC"
        for modern in (False,True):
            self.assertEqual(self.render(example(modern,content,member)),variants.WHITE)
            missing = example(modern,content,member,omitted=True)
            self.validate(missing,"MissingOcProperties")
            self.assertEqual(self.render(missing),variants.RED)
            picture = variants.images(modern=modern).replace(b"/OCProperties",b"/ZZProperties")
            self.assertEqual(self.render(picture),variants.RED)
            self.custom(picture,"--usage","Print")
            self.assertEqual(self.rgb.getpixel((60,45)),variants.GREEN)

    def test_four_visibility_policies_expression_precedence_and_null_operands(self):
        def membership(policy,extra=b""):
            return b"/%s << /Type /OCMD /P /%s /OCGs [5 0 R null 6 0 R 7 0 R] %s >>" % (policy,policy,extra)
        properties = (b" ".join(membership(p) for p in (b"AllOn",b"AnyOn",b"AllOff",b"AnyOff"))
                      + b" /Ve << /Type /OCMD /P /AllOn /OCGs 6 0 R /VE [/And 5 0 R [/Not 6 0 R]] >>"
                      + b" /Empty << /Type /OCMD /P /AnyOff /OCGs [null 7 0 R] >>"
                      + b" /NoVe << /Type /OCMD /P /AnyOff /OCGs 5 0 R /VE 7 0 R >>")
        drawing = marks(b"AllOn",b"AnyOn",b"AllOff",b"AnyOff",b"Ve",b"Empty",b"NoVe")
        for modern in (False,True):
            for a,b in [(False,False),(False,True),(True,False),(True,True)]:
                off = (b"" if a else b"5 0 R ")+(b"" if b else b"6 0 R")
                data = example(modern,drawing,properties,b"/OFF [" + off + b"]")
                allowed = [a and b,a or b,not (a or b),not (a and b),a and not b,True,not a]
                expected = "".join(k for k,on in zip("ABCDEFG",allowed) if on)
                self.assertEqual(self.inspect(data)["LogicalText"],expected,(a,b))
                self.validate(data)

    def test_group_intent_intersection_all_and_empty(self):
        menu = (b"<< /Intent /All /BaseState /OFF >> "
                b"<< /Intent [] /BaseState /OFF >> "
                b"<< /Intent [/Design] /BaseState /OFF >>")
        for modern in (False,True):
            # PDF 1.7 limits group intents to View/Design. PDF 2.0
            # additionally accepts second-class names in a group.
            data = example(modern,marks(b"A",b"B"),config=b"/OFF [5 0 R 6 0 R]",
                           more=menu,second=b"/Intent [/Design /ADBE_Measure]" if modern else b"/Intent [/Design]")
            self.validate(data)
            for index,letters in enumerate(["B","","AB","A"]):
                self.assertEqual(self.inspect(data,"--config",str(index))["LogicalText"],letters)

    def test_hidden_mark_still_changes_color_and_clip_outside_sequence(self):
        drawing = (b"q /OC /A BDC 1 0 0 rg 10 5 100 80 re W n 0 0 120 90 re f "
                   b"0 0 1 rg EMC 0 0 60 90 re f Q")
        for modern in (False,True):
            data = example(modern,drawing,config=b"/OFF [5 0 R]")
            self.validate(data)
            self.render(data)
            self.assertEqual([self.rgb.getpixel((x,45)) for x in (4,20,90)],
                             [variants.WHITE,variants.BLUE,variants.WHITE])
