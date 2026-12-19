"""Control physical line detection separately from logical tagged text."""
import unittest
import test_pdf as core
import test_document as doc
from test_extraction import sample, pairs, SPACE, show


def lines(commands, left="a",right="b",modern=True,more=None,opening=b"",order=b"0"):
    items={3:doc.page(b"/Resources << /Font << /F 5 0 R >> >> /StructParents 0"),
           9:b"<< /Type /StructTreeRoot /K 10 0 R /ParentTree << /Nums [0 [11 0 R]] >> >>",
           10:b"<< /Type /StructElem /S /Document /P 9 0 R /K 11 0 R >>",
           11:b"<< /Type /StructElem /S /P /Pg 3 0 R /P 10 0 R /K "+order+b" >>",**(more or {})}
    tag=b"/StructTreeRoot 9 0 R /MarkInfo << /Marked true >> /Lang (en)"
    content=opening+b"/P << /MCID 0 >> BDC "+show(commands)+b" EMC"
    return sample(content,SPACE+pairs((65,left),(66,right)),modern,items,tagged=tag)


class TestTaggedFlow(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect

    def test_logical_word_boundaries_come_from_characters(self):
        for modern in (False,True):
            for value in ("sun","sun ","sun\u2002","sun\u00a0"):
                with self.subTest(modern=modern,value=value):
                    result=self.inspect(lines(b"(A) Tj T* (B) Tj",value,"light",modern),"--assistive")
                    self.assertEqual(result["Text"].splitlines(),[value,"light"])
                    self.assertEqual(result["MarkedContent"]["0"].splitlines(),[value,"light"])
                    self.assertEqual(result["LogicalText"],value+"light")
                    self.assertEqual(result["AssistiveContent"]["Text"],value+"light")

    def test_logical_soft_and_hard_hyphens_remain_distinct(self):
        for mark in ("\u00ad","-","\u2010"):
            result=self.inspect(lines(b"(A) Tj (B) '","tea"+mark,"cup"),"--assistive","--expand")
            self.assertEqual(result["LogicalText"],"tea"+mark+"cup")
            self.assertEqual(result["AssistiveContent"]["Text"],"tea"+mark+"cup")

    def test_mapped_and_replacement_line_endings_survive_logical_reflow(self):
        commands=(b"(A) Tj T* /Span << /Lang (fr) >> BDC (B) Tj EMC T* "
                  b"/Span << /ActualText <feff000d000a0059> >> BDC (B) Tj EMC")
        result=self.inspect(lines(commands,"X\n","ab"),"--assistive")
        self.assertEqual(result["LogicalText"],"X\nab\r\nY")
        fr=[(x["Start"],x["Length"]) for x in result["AssistiveContent"]["Languages"] if x["Language"]=="fr"]
        self.assertEqual(fr,[(2,2)])

    def test_clipped_and_nonpainting_text_is_part_of_tagged_content(self):
        source=lines(b"3 Tr (A) Tj 7 Tr (B) Tj",opening=b"0 0 1 1 re W n ")
        result=self.inspect(source,"--assistive")
        self.assertEqual((result["LogicalText"],result["AssistiveContent"]["Text"]),("ab","ab"))

    def test_structure_order_does_not_replace_physical_order(self):
        opening=b"/P << /MCID 1 >> BDC "+show(b"(B) Tj")+b" EMC "
        more={9:b"<< /Type /StructTreeRoot /K 10 0 R /ParentTree << /Nums [0 [11 0 R 11 0 R]] >> >>"}
        result=self.inspect(lines(b"(A) Tj",opening=opening,more=more,order=b"[0 1]"),"--assistive")
        self.assertEqual(result["Text"],"ba")
        self.assertEqual(result["LogicalText"],"ab")
        self.assertEqual(result["AssistiveContent"]["Text"],"ab")

    def test_show_string_and_reversed_code_boundaries(self):
        for modern in (False,True):
            for commands in (b"/ReversedChars BMC (BA) Tj T* (BA) Tj EMC",
                             b"/ReversedChars BMC [(BA) -8000 (BA)] TJ EMC",
                             b"(AB) Tj (AB) Tj"):
                self.assertEqual(self.inspect(lines(commands,"fi","a",modern))["LogicalText"],"fiafia")
