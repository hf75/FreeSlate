"""A referenced page composites over its host without adding white paper."""
import unittest

import test_pdf as core
import test_document as doc
import test_reference_pages as refs
import test_validation as checks

GREEN,RED,BLACK=refs.GREEN,refs.RED,(0,0,0)
BOX=b"0 0 42 45 re f "


def host(modern,outer=False):
    group=b"/Group << /S /Transparency /I true >> " if outer else b""
    desc=(b"/Type /XObject /Subtype /Form /BBox [0 0 80 50] /Matrix [1 0 0 1 10 20] "+
          group+b"/Resources << >> /Ref << /F (external.pdf) /Page 0 >>")
    return checks.base(b"0 1 0 rg 0 0 120 90 re f /Link Do",
                       {3:doc.page(b"/Resources << /XObject << /Link 5 0 R >> >>"),
                        5:core.stream(core.RED,desc)},v20=modern)


def placed(modern,flags=b"",content=b"/M gs 1 0 0 rg "+BOX,extra=b"",objects=None):
    group=b"/Group << /S /Transparency "+flags+b" >> " if flags is not None else b""
    res=b"/Resources << /ExtGState << /M << /BM /Multiply >> /Z << /ca 0 >> >> "+extra+b" >>"
    return checks.base(content,{3:doc.page(group+res),**(objects or {})},v20=modern)


class TestPlacedGroups(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    compare=refs.TestReferencePages.compare
    apply=refs.TestReferencePages.apply
    validate=checks.TestValidation.validate

    def inner(self):
        return self.proxy["/Resources"]["/XObject"]["/PageContent"]

    def test_reference_isolation_differs_from_display_on_paper(self):
        for modern in (False,True):
            for attrs,expected in [(b"/I true",RED),(b"/I false",BLACK),(b"",BLACK),(None,BLACK)]:
                with self.subTest(modern=modern,attrs=attrs):
                    source=placed(modern,attrs)
                    self.render(source)
                    self.assertEqual(self.rgb.getpixel((20,60)),RED)
                    self.assertEqual(self.rgb.getpixel((78,60)),(255,255,255))
                    self.compare(host(modern),source,{(25,60):expected,(75,60):GREEN,(100,60):GREEN})
                    self.assertEqual(self.inner()["/Group"]["/S"],"/Transparency")

    def test_page_group_and_proxy_group_apply_independently(self):
        for modern in (False,True):
            # The proxy isolates even a non-isolated imported page from green.
            self.compare(host(modern,True),placed(modern,b"/I false"),{(25,60):RED,(65,60):GREEN})
            self.assertTrue(self.proxy["/Group"]["/I"].value)
            self.assertFalse(self.inner()["/Group"]["/I"].value)
            for knockout in (False,True):
                source=placed(modern,b"/I true /K "+(b"true" if knockout else b"false"),
                              b"1 0 0 rg "+BOX+b"/Z gs 0 0 1 rg 0 0 19 45 re f")
                self.compare(host(modern,True),source,{(22,60):GREEN if knockout else RED,(40,60):RED,(77,60):GREEN})
                self.assertEqual(self.inner()["/Group"]["/K"].value,knockout)

    def test_placed_group_only_keeps_own_colour_space_if_isolated(self):
        for modern in (False,True):
            for isolated in (False,True):
                flags=(b"/I true " if isolated else b"/I false ")+b"/CS 5 0 R"
                source=placed(modern,flags,b"1 0 0 rg "+BOX,objects={5:b"/DeviceGray"})
                self.compare(host(modern),source,{(72,60):GREEN})
                pixel=self.rgb.getpixel((25,60))
                if isolated:
                    self.assertEqual(len(set(pixel)),1)
                    self.assertAlmostEqual(pixel[0],.30*255,delta=.5)
                else:
                    self.assertEqual(pixel,RED)
                attrs=self.inner()["/Group"]
                self.assertEqual("/CS" in attrs,isolated)
                if isolated:
                    self.assertEqual(attrs["/CS"],"/DeviceGray")

    def test_invalid_page_group_keeps_old_proxy(self):
        for modern in (False,True):
            data=host(modern)
            bad=placed(modern,b"/I 1")
            self.assertEqual(self.apply(data,bad).getpixel((16,38)),RED)
            self.assertIn("unavailable",self.warnings)
            self.apply(data,bad,True,fail=b"reference page transparency group")
