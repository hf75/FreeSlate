"""ISO 32000 clauses 7.7.3.1 through 7.7.3.4. Exercise deep trees without recursion."""
import unittest
import test_pdf as core
import test_document as doc
import test_validation as checks


def nested(modern, depth=4096, *, count=1, tail=b"6 0 R", annotation=b"", repeated=False):
    first=11
    last=first+depth-1
    items={
        1:doc.catalog(b"/OpenAction [6 0 R /Fit]"),
        2:b"<< /Type /Pages /Kids [3 0 R 11 0 R 5 0 R] /Count 3 /MediaBox [0 0 120 90] /Resources << >> >>",
        3:core.PAGE,
        5:core.PAGE,
        6:b"<< /Type /Page /Parent %d 0 R /Contents 7 0 R /CropBox null /Rotate null /Resources null %s >>"%
          (last,b"/Annots [9 0 R 9 0 R]" if repeated else b"/Annots [9 0 R]"),
        7:core.stream(b"/Blue Do"),
        8:core.stream(b"0 0 1 rg 0 0 200 200 re f",
                      b"/Subtype /Form /BBox [0 0 200 200] /Resources << >>"),
        9:b"<< /Type /Annot /Subtype /Link /Rect [2 3 6 8] /Dest [5 0 R /Fit] /P 6 0 R "+annotation+b" >>",
        10:b"["+tail+b"]",
    }
    for i in range(first,last+1):
        parent=i-1 if i>first else 2
        kids=b"10 0 R" if i==last else b"[%d 0 R]"%(i+1)
        local=b""
        if i==first:local=b"/Rotate 90 /MediaBox [0 0 108 80] /Resources << /XObject << /Blue 8 0 R >> >>"
        if i==first+depth//2:local+=b"/CropBox [0 0 100 72]"
        items[i]=b"<< /Type /Pages /Parent %d 0 R /Kids %s /Count %d %s >>"%(
            parent,kids,count if i==last else 1,local)
    return checks.base(extra=items,v20=modern)


class TestPageDepth(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate

    def test_skewed_page_tree_and_local_siblings(self):
        for modern in (False,True):
            data=nested(modern)
            self.validate(data)
            self.assertEqual(self.report["PagesExamined"],3)
            self.assertEqual(self.report["ObjectsExamined"],4106)
            for page,size,rgb in ((1,(120,90),(255,0,0)),(2,(72,100),(0,0,255)),(3,(120,90),(255,0,0))):
                self.assertEqual(self.render(data,page=page),rgb)
                self.assertEqual(self.rgb.size,size)
            info=self.inspect(data,"2")
            self.assertEqual(info["PageCount"],3)
            self.assertEqual(info["Warnings"],[])

    def test_descendant_count_and_deep_annotation_are_checked(self):
        for modern in (False,True):
            data=nested(modern,512,count=2_000_000_000,annotation=b"/F 1024")
            issues=self.validate(data,"PageCount","annotation.flags")
            self.assertEqual(issues["PageCount"]["ObjectNumber"],522)
            self.assertEqual(issues["annotation.flags"]["Page"],2)
            self.assertEqual(issues["annotation.flags"]["ObjectNumber"],9)
            self.assertTrue(self.report["Completed"])

    def test_cycles_and_duplicate_leaves_stop_without_recursing(self):
        for tail in (b"3 0 R",b"11 0 R",b"2 0 R",b"522 0 R"):
            data=nested(True,512,tail=tail)
            issues=self.validate(data,"InvalidPageNode")
            self.assertIn("PageTreeUnavailable",issues)
            self.assertFalse(self.report["Completed"])

    def test_kids_in_corrected_pdf20_and_nullable_references(self):
        for tail,err in ((b"","EmptyPageKids"),(b"null","NullPageKid"),(b"2000 0 R","NullPageKid")):
            data=nested(True,16,tail=tail,count=0)
            self.validate(data,"PageCount",err)
            issues=self.validate(nested(False,16,tail=tail,count=0),"PageCount")
            self.assertNotIn(err,issues)

    def test_inheritance_is_limited_to_the_four_page_attributes(self):
        for modern in (False,True):
            branch=(b"<< /Type /Pages /Kids [3 0 R] /Count 1 /Resources << >> "
                    b"/Rotate 90 /MediaBox [0 0 120 90] /CropBox [8 4 118 79] /UserUnit 7 "
                    b"/BleedBox [2 3 19 29] /TrimBox [1 2 50 51] /ArtBox [6 7 11 12] /PZ 4 "
                    b"/Dur 10 /Trans << /S /Dissolve >> /Contents 4 0 R >>")
            leaf=b"<< /Type /Page /Parent 2 0 R >>"
            data=checks.base(extra={2:branch,3:leaf},v20=modern)
            self.validate(data)
            info=self.inspect(data)["Page"]
            self.assertEqual((info["Rotation"],info["UserUnit"]),(90,1))
            self.assertEqual(info["MediaBox"],[0,0,120,90])
            for box in ("CropBox","BleedBox","TrimBox","ArtBox"):
                self.assertEqual(info[box],[8,4,118,79])
            for field in ("Transition","DurationSeconds","PreferredZoom"):
                self.assertIsNone(info[field])
            self.assertEqual(self.render(data),(255,255,255))
            self.assertEqual(self.rgb.size,(75,110))
            broken=checks.base(extra={2:branch.replace(b"/Resources << >>",b""),3:leaf},v20=modern)
            self.validate(broken,"MissingResources")

    def test_page_and_template_empty_contents_array(self):
        for modern in (False,True):
            data=checks.base(extra={3:core.PAGE.replace(b"4 0 R",b"[] /Resources << >>")},v20=modern)
            self.validate(data,"content.array.empty")
            obj={1:doc.catalog(b"/Names << /Templates << /Names [(A) 5 0 R] >> >>"),
                 5:b"<< /Type /Template /MediaBox [0 0 100 80] /Resources << >> /Contents [] >>"}
            issues=self.validate(checks.base(extra=obj,v20=modern),"content.array.empty")
            self.assertEqual(issues["content.array.empty"]["ObjectNumber"],5)
