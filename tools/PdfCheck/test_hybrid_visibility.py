"""Visibility in the original classic view, ISO 32000-1 7.5.8.4."""
import struct
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_file_syntax import IDS
from test_revisions import update


def dual(modern=False,*,catalog=b"",page=b"/Resources << >>",value=b"(value)",retired=65535,
         root=False,earlier=True):
    # Object 7 alone is stored in a compressed slot. Object 5 is the
    # container and object 6 supplies the second view of this same save.
    trailer=b"/Root "+(b"7 0 R" if root else b"1 0 R")+(b" "+IDS if modern else b"")
    obj=core.stream(b"7 0 "+value,b"/Type /ObjStm /N 1 /First 4")
    data,pos=core.objects({1:doc.catalog(catalog),2:core.PAGES,3:doc.page(page),4:core.stream(core.RED),5:obj})
    pos[6]=len(data)
    rows=[(0,0,65535)]+[(1,pos[i],0) for i in range(1,7)]+[(2,5,0)]
    stream=b"".join(struct.pack(">BIH",*r) for r in rows)
    data+=b"6 0 obj\n"+core.stream(stream,b"/Type /XRef /Size 8 /W [1 4 2] "+trailer)+b"\nendobj\n"
    initial=len(data)
    data+=b"xref\n0 8\n%010d 65535 f \n"%(0 if retired==65535 else 7)
    for i in range(1,7):
        data+=b"0000000000 65535 f \n" if i==5 else b"%010d 00000 n \n"%pos[i]
    data+=b"0000000000 %05d f \n"%retired
    fields=b"trailer\n<< /Size 8 "+trailer
    if earlier:
        data+=fields+b" >>\nstartxref\n%d\n%%%%EOF\n"%initial
        next_section=len(data)
        data+=b"xref\n0 0\n"+fields+b" /Prev %d"%initial
    else:
        next_section=initial
        data+=fields
    data+=b" /XRefStm %d >>\nstartxref\n%d\n%%%%EOF\n"%(pos[6],next_section)
    return bytes(data).replace(b"%PDF-1.7",b"%PDF-2.0",1) if modern else bytes(data)


class TestHybridVisibility(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=doc.TestDocument.inspect
    validate=diag.TestValidation.validate

    def test_supplement_follows_an_initial_classic_table(self):
        for modern in (False,True):
            self.validate(dual(modern))
            self.validate(dual(modern,earlier=False),*([] if modern else ["HybridInitialSection"]))
            self.assertEqual(self.render(dual(modern)),(255,0,0))
        data=dual(catalog=b"/XXValue 7 0 R",retired=0)
        self.validate(data,"HybridPlaceholder")
        self.validate(dual(retired=0),"HybridPlaceholder")

    def test_optional_hidden_dictionary_is_not_an_array_member(self):
        for modern in (False,True):
            self.validate(dual(modern,catalog=b"/Outlines 7 0 R",value=b"<< /Type /Outlines >>"))
            self.validate(dual(modern,catalog=b"/XXData << /Local 7 0 R >>"))
            hidden=dual(modern,catalog=b"/XXData << /Local [7 0 R] >>")
            self.validate(hidden,*([] if modern else ["HybridHiddenRequired"]))
            self.assertEqual(self.render(hidden),(255,0,0))

    def test_visible_root_page_tree_and_resources(self):
        for args in (dict(page=b"/Resources 7 0 R",value=b"<< >>"),
                     dict(page=b"/Resources << /Font 7 0 R >>",value=b"<< >>"),
                     dict(page=b"/Resources << >> /MediaBox [0 0 7 0 R 90]",value=b"120")):
            with self.subTest(page=args["page"]):
                self.validate(dual(False,**args),"HybridHiddenRequired")
                self.validate(dual(True,**args))
        self.validate(dual(root=True,value=core.CATALOG),"HybridHiddenRequired")

    def test_hidden_font_or_visible_outline_descendant(self):
        font=b"<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>"
        data=dual(page=b"/Resources << /Font << /F1 7 0 R >> >>",value=font)
        self.validate(data,"HybridHiddenRequired")
        outline=b"/Outlines << /Type /Outlines /First 7 0 R /Last 7 0 R /Count 1 >>"
        self.validate(dual(catalog=outline,value=b"<< /Title (heading) >>"),"HybridHiddenRequired")

    def test_hidden_view_checked_again_after_a_plain_update(self):
        data=dual(catalog=b"/XXData [7 0 R]")
        self.validate(update(data,size=8),"PriorFileSyntax")
        self.assertIn("HybridHiddenRequired",{i["Code"] for r in self.report["HistoricalFiles"] for i in r["Issues"]})
