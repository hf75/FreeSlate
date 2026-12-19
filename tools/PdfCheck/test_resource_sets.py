"""Clauses 7.8.2 and 7.8.3. Definition shape and use by program and page."""
import unittest
import test_pdf as core
import test_document as doc
import test_validation as checks
from test_page_sources import bundle


def shared(modern,second,*,first=b"/One gs",inherited=False,resource=None,extra=None):
    if resource is None:
        resource=b"<< /ExtGState << /One << /LW 1 >> /Two << /LW 2 >> >> >>"
    local=b"" if inherited else b"/Resources 6 0 R"
    parent=b"/Resources 6 0 R" if inherited else b""
    return checks.base(first,{
        2:b"<< /Type /Pages /Kids [3 0 R 5 0 R] /MediaBox [0 0 120 90] /Count 2 "+parent+b" >>",
        3:doc.page(local),5:b"<< /Type /Page /Parent 2 0 R /Contents 7 0 R "+local+b" >>",
        6:resource,7:core.stream(second),**(extra or {})},modern)


class TestResourceSets(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate

    def advice(self,source):
        self.validate(source)
        rows=[r for r in self.report["PortabilityAdvice"] if r["Clause"]=="7.8.3"]
        self.assertTrue(all(r["Severity"]=="Advice" for r in rows))
        return {r["Code"]:(r["Page"],r["ObjectNumber"])for r in rows}

    def test_shared_sets_are_compared_per_page_and_category(self):
        for modern in (False,True):
            self.assertEqual(self.advice(shared(modern,b"/Two gs /One gs",first=b"/One gs /Two gs /Two gs")),{})
            self.assertEqual(self.advice(shared(modern,b"/Two gs",inherited=True)),
                {"InheritedPageResources":(1,3),"UnusedPageResource":(1,3),"SharedPageResourceSet":(2,5)}
                if modern else {})
            same=b"<< /ExtGState << /One << /LW 1 >> >> /Properties << /One << /ActualText (Hello) >> >> >>"
            self.assertEqual(self.advice(shared(modern,b"/Span /One BDC EMC",resource=same)),
                {"UnusedPageResource":(1,3),"SharedPageResourceSet":(2,5)} if modern else {})

    def test_implicit_colour_defaults_and_procsets_do_not_count_as_unused(self):
        resources=(b"<< /ColorSpace << /DefaultGray [/CalGray << /WhitePoint [.95 1 1.09] >>] "
                   b"/Sample /DeviceRGB >> /ProcSet [/PDF /ImageC] /ExtGState << /Gone null >> >>")
        program=b"/Sample cs 1 0 0 sc 0 0 120 90 re f"
        for modern in (False,True):
            source=shared(modern,program,first=program,resource=resources)
            self.assertEqual(self.advice(source),{})
            self.assertEqual(self.render(source),(255,0,0))
            resources2=b"<< /ColorSpace << /Sample /DeviceRGB >> >>"
            inline=b"BI /W 1 /H 1 /BPC 8 /CS /Sample "+(b"/L 3 " if modern else b"")+b"ID abc EI"
            self.assertEqual(self.advice(shared(modern,inline,first=program,resource=resources2)),{})

    def test_unused_property_lists_have_dictionary_shape(self):
        for modern in (False,True):
            for entry,code in ((b"/Properties 42","graphics.category"),(b"/Properties << /A /Name >>","graphics.resource"),
                               (b"/Properties << /A 5 0 R >>","graphics.resource")):
                data=checks.base(extra={3:doc.page(b"/Resources << "+entry+b" >>"),5:core.stream(b"")},v20=modern)
                self.validate(data,code)
                hidden=bundle(modern,resources=b"/Resources << "+entry.replace(b"5 0 R",b"4 0 R")+b" >>")
                self.validate(hidden,code)
            self.validate(checks.base(extra={5:b"<< /Resources << /Properties 42 >> >>"},v20=modern))

    def test_nested_form_uses_its_own_scope(self):
        for modern in (False,True):
            page_resources=b"<< /XObject << /F 8 0 R >> /ExtGState << /Local << /LW 2 >> >> >>"
            form=core.stream(b"/Local gs 1 0 0 rg 0 0 120 90 re f",
                b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources << /ExtGState << /Local << /LW 1 >> >> >>")
            data=shared(modern,b"/F Do",first=b"/F Do",resource=page_resources,extra={8:form})
            self.assertEqual(self.advice(data),{"UnusedPageResource":(1,3)} if modern else {})
            self.assertEqual(self.render(data),(255,0,0))
            data=shared(modern,b"/F Do",first=b"/F Do /Local gs",resource=page_resources,extra={8:form})
            self.assertEqual(self.advice(data),{"UnusedPageResource":(2,5),"SharedPageResourceSet":(2,5)}
                             if modern else {})

    def test_named_pattern_space_and_local_colour_aliases(self):
        for modern in (False,True):
            props=b"<< /ColorSpace << /PatternSpace /Pattern /Gray /DeviceGray /Primary /DeviceRGB /CM /DeviceCMYK >> >>"
            data=checks.base(b"/PatternSpace cs /Gray cs /Primary cs 1 0 0 sc 0 0 120 90 re f",{
                3:doc.page(b"/Resources "+props)},modern)
            # The CMYK alias is deliberately unselected. The other three
            # named spaces are selected by CS/cs, independently of paint.
            self.assertEqual(self.advice(data),{"UnusedPageResource":(1,3)} if modern else {})
            self.assertEqual(self.render(data),(255,0,0))
            alias=props.replace(b"/CM /DeviceCMYK",b"/CM /Primary")
            self.validate(checks.base(extra={3:doc.page(b"/Resources "+alias)},v20=modern),"color.family")
