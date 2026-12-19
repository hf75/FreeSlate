"""Empty arrays and references in arrays, ISO 32000-1/-2 clause 7.3.6."""
import unittest

import test_pdf as core
import test_object_comparison as compare_api
import test_validation as diag


class TestArrayObjects(unittest.TestCase):
    setUp=core.TestImport.setUp
    compare=compare_api.TestObjectComparison.compare
    validate=diag.TestValidation.validate

    def test_empty_nested_arrays_and_stream_references(self):
        for modern in False,True:
            def data(*items):
                return diag.base(b"",dict(enumerate(items,5)),modern)
            left=data(b"[]",b"[ []  7 0 R (B) 5 0 R ]",core.stream(b"abc"))
            right=data(b"[ % empty\n ]",b"[ 5 0 R  8 0 R 7 0 R [] ]",b"<42>",core.stream(b"abc"),b"[null]")
            self.validate(left)
            self.validate(right)
            empty,indirect,other=self.compare(left,right,[[5,5],[6,6],[5,9]])
            self.assertTrue(empty["Equal"])
            self.assertEqual((indirect["Equal"],indirect["StreamsCompared"]),(True,1))
            self.assertEqual((other["Equal"],other["Difference"]),(False,"ArrayLength"))
            self.validate(data(b"["+core.stream(b"abc")+b"]"),"ArrayValue")


if __name__=="__main__":
    unittest.main()
