"""ISO 32000-2 Annex J. Compare parsed objects, not source spellings or rendered pictures."""
import json
import os
import subprocess
import unittest
import zlib

import pymupdf as mu
import test_pdf as core
from test_validation import base


def document(*items):
    return base(b"",dict(enumerate(items,5)),True)


def form(program,attrs=b""):
    return core.stream(program,b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources << >> "+attrs)


def image(program,attrs=b""):
    return core.stream(program,b"/Subtype /Image /ColorSpace /DeviceGray /Width 2 /Height 1 /BitsPerComponent 8 "+attrs)


class TestObjectComparison(unittest.TestCase):
    setUp = core.TestImport.setUp

    def compare(self,left,right,pairs=None,*flags,error=None,password=""):
        self.source.write_bytes(left)
        other = self.out/"right.pdf"
        other.write_bytes(right)
        proc = subprocess.run([*core.CHECK,"compare-objects",self.source,other,*flags],
                              input=json.dumps(pairs or [[5,5]]).encode(),capture_output=True,timeout=60,
                              env={**os.environ,"FREESLATE_PDF_PASSWORD":password})
        self.assertEqual(self.source.read_bytes(),left)
        self.assertEqual(other.read_bytes(),right)
        if error is not None:
            self.assertEqual(proc.returncode,1,proc.stderr)
            self.assertIn(error,proc.stderr)
            self.assertEqual(proc.stdout,b"")
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        return json.loads(proc.stdout)

    def cases(self,*cases):
        results = self.compare(document(*(x for x,y,d in cases)),document(*(y for x,y,d in cases)),
                               [[n,n] for n in range(5,5+len(cases))])
        for (x,y,reason),row in zip(cases,results,strict=True):
            self.assertEqual((row["Equal"],row["Difference"]),(reason is None,reason),(x[:45],y[:45],row))
            self.assertGreaterEqual(row["PairsExamined"],1)
            if reason is None: self.assertIsNone(row["Location"])
        return results

    def test_boolean_null_and_basic_types(self):
        self.cases((b"true",b"true",None),(b"false",b"true","Boolean"),(b"false",b"0","Type"),
                   (b"null",b"null",None),(b"null",b"false","Type"),(b"/A",b"(A)","Type"),
                   (b"[]",b"<<>>","Type"),(form(b""),b"<< /Length 0 >>","Type"))

    def test_integers_remain_exact_and_mixed_numbers_promote(self):
        self.cases((b"42",b"+00042",None),(b"42",b"42.00",None),(b".5",b"0.5000",None),
                   (b"-.0",b"0",None),(b"0.30000000000000004",b".3","Number"),
                   (b"9007199254740992",b"9007199254740993","Number"),
                   (b"9007199254740992.",b"9007199254740993",None),
                   (b"-1000000000000000000001",b"-1000000000000000000000","Number"),
                   (b"+0009007199254740993",b"9007199254740993",None))

    def test_literal_hex_octal_and_line_endings_compare_as_bytes(self):
        self.cases((b"(\\101\\n\\050\\051)",b"<41 0A 28 29>",None),
                   (b"(A\\\r\nBC\\\nD)",b"(ABCD)",None),
                   (b"(A\r\nB)",b"(A\\nB)",None),(b"(\\370\\000)",b"<F80>",None),
                   (b"<FEFF0041>",b"(A)","String"),(b"(a\\000)",b"(a)","String"))

    def test_name_escapes_and_case_are_significant(self):
        self.cases((b"/A#20B",b"/#41#20B",None),(b"/#C3#A4",b"/\xc3\xa4",None),
                   (b"/#23",b"/#23",None),(b"/#23",b"/#2F","Name"),(b"/A",b"/a","Name"))

    def test_arrays_preserve_order_and_null_positions(self):
        rows = self.cases((b"[1 true (A)]",b"[1.0 true <41>]",None),
                          (b"[1 2]",b"[2 1]","Number"),(b"[1 null]",b"[1]","ArrayLength"),
                          (b"[null 1]",b"[1 null]","Type"))
        self.assertEqual(rows[1]["Location"],"$[0]")

    def test_key_order_null_values_and_indirect_storage(self):
        left = document(b"<< /A 6 0 R /B [7 0 R] /C null /D 8 0 R /E 99 0 R >>",b"1",b"(hello)",b"null")
        right = document(b"false",b"<< /B [(hello)] /#41 1.0 >>",
                         b"<< /A 1 /B [(HELLO)] >>",b"<< /A 1 /B [(hello)] /X 1 >>")
        same,other,added,reverse = self.compare(left,right,[[5,6],[5,7],[5,8],[6,5]])
        self.assertTrue(same["Equal"])
        self.assertEqual((other["Location"],other["Difference"]),("$/B[0]","String"))
        self.assertEqual((added["Location"],added["Difference"]),("$/X","DictionaryKey"))
        self.assertEqual(reverse["Difference"],"Type")
        self.assertEqual(self.compare(right,left,[[8,5]])[0]["Difference"],"DictionaryKey")
        self.compare(left,right,[[30,5]],error=b"live object")

    def test_image_and_form_compare_unfiltered_data_and_dictionaries(self):
        attrs = b"/Filter /ASCIIHexDecode"
        lhs = document(image(b"ABCD>",attrs),form(b"q Q"),image(b"ABCD>",attrs+b" /Private null"))
        rhs = document(image(b"abcd>",attrs),form(b"q Q"),image(b"ABCE>",attrs),
                       image(b"\xab\xcd"),image(b"ABCD>",attrs+b" /Private true"))
        a,b,c,d,e,f = self.compare(lhs,rhs,[[5,5],[6,6],[5,7],[5,8],[5,9],[7,5]],"--xobjects")
        self.assertTrue(a["Equal"] and b["Equal"] and f["Equal"])
        self.assertEqual((c["StreamDataEqual"],c["Difference"]),(False,"StreamData"))
        self.assertTrue(d["StreamDataEqual"] and e["StreamDataEqual"])
        self.assertFalse(d["Equal"] or e["Equal"])
        self.assertEqual((e["Location"],e["Difference"]),("$/Private","DictionaryKey"))
        self.compare(lhs,rhs,[[4,4]],"--xobjects",error=b"XObject")

    def test_filter_cascade_is_decoded_before_comparison(self):
        payload = zlib.compress(b"q 0 0 1 rg 0 0 30 30 re f Q")
        attrs = b"/Filter [/ASCIIHexDecode /FlateDecode]"
        one = form(payload.hex().upper().encode()+b">",attrs)
        two = form(payload.hex().encode()+b">",attrs)
        [equal] = self.compare(document(one),document(two),None,"--xobjects")
        self.assertEqual((equal["Equal"],equal["StreamsCompared"]),(True,1))
        self.compare(document(form(b"bogus",b"/Filter /Bad")),document(two),None,"--xobjects",error=b"Bad")

    def test_same_picture_can_be_a_different_xobject(self):
        first,second = core.RED,core.RED.replace(b" ",b"\n")
        with mu.open(stream=base(first),filetype="pdf") as a, mu.open(stream=base(second),filetype="pdf") as b:
            self.assertEqual(a[0].get_pixmap().samples,b[0].get_pixmap().samples)
        [row] = self.compare(document(form(first)),document(form(second)),None,"--xobjects")
        self.assertEqual((row["Equal"],row["StreamDataEqual"],row["Difference"]),(False,False,"StreamData"))

    def test_cycles_and_distinct_pairings_are_bounded(self):
        left = document(b"<< /Kids [6 0 R 6 0 R] >>",b"<< /Parent 5 0 R /Value 1 >>")
        one = b"<< /Kids [6 0 R 7 0 R] >>"
        node = b"<< /Parent 5 0 R /Value 1 >>"
        right = document(one,node,node)
        [result] = self.compare(left,right)
        self.assertTrue(result["Equal"])
        self.assertLess(result["PairsExamined"],12)
        [changed] = self.compare(left,document(one,node,node.replace(b"Value 1",b"Value 2")))
        self.assertEqual((changed["Location"],changed["Difference"]),("$/Kids[1]/Value","Number"))
        self.compare(left,right,None,"--cancel",error=b"canceled")
        chain = document(*(b"<< /K %d 0 R >>"%i for i in range(6,2006)),b"<< /K 5 0 R >>")
        [deep] = self.compare(chain,chain)
        self.assertTrue(deep["Equal"])
        self.assertEqual(deep["PairsExamined"],2002)

    def test_comparison_respects_extraction_rights(self):
        from test_access_rights import encrypted
        blocked = encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_PRINT,base())
        self.compare(base(),blocked,[[4,4]],error=b"extraction",password="reader")
        self.compare(blocked,base(),[[4,4]],error=b"extraction",password="reader")
        [same] = self.compare(blocked,blocked,[[4,4]],password="owner")
        self.assertTrue(same["Equal"])
