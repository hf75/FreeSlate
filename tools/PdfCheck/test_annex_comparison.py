"""Annex J stream comparison through terminal codecs and filter chains."""
import io
import unittest
import zlib

from PIL import Image

import test_pdf as core
import test_object_comparison as compare


def jpeg(level,comment):
    # A two-byte JPEG comment changes neither samples nor dictionary length.
    file = io.BytesIO()
    Image.new("L",(2,1),level).save(file,"JPEG",quality=100)
    codestream = file.getvalue()
    return codestream[:2]+b"\xff\xfe\x00\x04"+comment+codestream[2:]


def encoded(pixels):
    # Distinct Deflate headers, identical predicted data and dictionary.
    attributes = b"/Filter /FlateDecode /DecodeParms << /Predictor 12 /Columns 2 >>"
    return [compare.image(zlib.compress(b"\x00"+pixels,n),attributes) for n in (1,9)]


class TestAnnexComparison(unittest.TestCase):
    setUp = core.TestImport.setUp
    compare = compare.TestObjectComparison.compare

    def test_comparison_decodes_terminal_samples(self):
        filters = b"/Filter /DCTDecode"
        left = compare.image(jpeg(128,b"aa"),filters)
        right = compare.image(jpeg(128,b"bb"),filters)
        dark = compare.image(jpeg(0,b"aa"),filters)
        self.assertNotEqual(left,right)
        self.assertEqual(len(left),len(right))
        other = compare.image(b"\x80\x80")
        a,b,c = self.compare(compare.document(left),compare.document(right,dark,other),
                             [[5,5],[5,6],[5,7]],"--xobjects")
        self.assertTrue(a["Equal"] and a["StreamDataEqual"])
        self.assertFalse(b["Equal"] or b["StreamDataEqual"])
        self.assertTrue(c["StreamDataEqual"])
        self.assertFalse(c["Equal"])

    def test_comparison_unpacks_predictors_and_indirect_filters(self):
        left,right = encoded(b"\x03\xff")
        self.assertNotEqual(left,right)
        self.assertEqual(len(left),len(right))
        indirect = right.replace(b"/FlateDecode",b"6 0 R")
        a,b = self.compare(compare.document(left),compare.document(indirect,b"/FlateDecode",right),
                           [[5,5],[5,7]],"--xobjects")
        for item in (a,b):
            self.assertTrue(item["Equal"])
            self.assertEqual(item["StreamsCompared"],1)
