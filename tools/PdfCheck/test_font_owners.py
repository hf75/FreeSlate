"""Versioned font names and descriptor ownership. EC3 issues 11 and 106."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_text_dictionaries as text
import test_glyph_programs as glyph


def simple(descriptor,modern,extra=None):
    return text.font(text.SIMPLE+b"/FirstChar 65 /LastChar 65 /Widths [667] /FontDescriptor "+descriptor,
                     modern,extra)


def child_font(descriptor,modern,extra=None,top=b""):
    child = text.CHILD.replace(b"/CIDToGIDMap /Identity ",b"").replace(b"(Identity)",b"(Japan1)")
    return text.font(text.CID.replace(b"/Identity-V", b"/UniJIS-UTF16-V")+b" "+top,modern,
                     {6:child+b"/FontDescriptor "+descriptor+b" >>",**(extra or {})})


def type_three(descriptor,modern,extra=None,tagged=False):
    objects = dict(extra or {})
    if tagged:
        objects.update({1:doc.catalog(b"/MarkInfo << /Marked true >> /StructTreeRoot 9 0 R /Lang (en)"),
                        9:b"<< /Type /StructTreeRoot /K 10 0 R >>",
                        10:b"<< /Type /StructElem /S /Document /P 9 0 R >>"})
        objects.setdefault(8,b"null")
    font = glyph.FONT[:-2]+b"/FontDescriptor "+descriptor+b" >>"
    return glyph.source(b"q Q",font=font,modern=modern,extra=objects)


class TestFontOwners(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def test_font_resource_name_in_pdf_10(self):
        def legacy(name=b"",alias=b"",version=b"1.0"):
            page = doc.page(b"/Resources << /Font << /F 5 0 R "+alias+b" >> >>")
            data = checks.base(b"q Q",{3:page,5:b"<< /Type /Font "+text.SIMPLE+name+b" >>"})
            return data.replace(b"%PDF-1.7",b"%PDF-"+version)
        self.validate(legacy(b"/Name /F"))
        self.validate(legacy(b"/Name /Alias",b"/Alias 5 0 R"))
        self.validate(legacy(), "font.resourceName")
        self.validate(legacy(b"/Name /Other"),"font.binding")
        self.validate(legacy(b"/Name (F)"),"font.resourceName")
        self.validate(legacy(version=b"1.1"))
        self.validate(legacy(b"/Name /Other",version=b"1.1"))

    def test_descriptor_owner_and_reference_form(self):
        for creator,name,number in ((simple,b"Helvetica",6),(type_three,b"Shapes",8),
                                    (child_font,b"Sample",7)):
            descriptor = text.details(name)
            with self.subTest(role=creator.__name__):
                self.validate(creator(descriptor,False),"font.directDescriptor")
                self.validate(creator(descriptor,True))
                for modern in (False,True):
                    self.validate(creator(b"%d 0 R"%number,modern,{number:descriptor}))
                malformed = descriptor.replace(b"/ItalicAngle 0",b"/ItalicAngle (0)")
                self.validate(creator(malformed,True),"font.descriptorEntries")

    def test_type_zero_cannot_own_the_child_descriptor(self):
        for modern in (False,True):
            for value in (b"7 0 R",text.details(b"Sample")):
                data = child_font(b"7 0 R",modern,{7:text.details(b"Sample")},b"/FontDescriptor "+value)
                self.validate(data,"font.compositeDescriptor")
            self.validate(child_font(b"7 0 R",modern,{7:text.details(b"Sample")},b"/FontDescriptor null"))

    def test_tagging_requires_a_type_three_descriptor(self):
        for modern in (False,True):
            self.validate(type_three(b"8 0 R",modern,{8:text.details(b"Shapes")},True))
            self.validate(type_three(b"null",modern,tagged=True),"font.glyphDescriptor")
        self.validate(type_three(text.details(b"Shapes"),True,tagged=True))
