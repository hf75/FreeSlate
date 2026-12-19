"""Record layout independent of painting and of mesh tessellation."""
import unittest

import test_pdf as core
import test_validation
from test_graphics_resources import resource, MESH
from test_shading import pack


def example(kind,stream,flag=8,modern=True):
    entries = b"/ShadingType %d " % kind + MESH
    entries += b"/VerticesPerRow 3" if kind==5 else b"/BitsPerFlag %d" % flag
    return resource(core.stream(stream,entries),b"Shading",modern)


class TestMeshRecords(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = test_validation.TestValidation.validate

    def test_freeform_ignored_flags_and_incomplete_triangles(self):
        for modern in (False,True):
            # One complete triangle followed by use of each edge.
            triangle = b"\xfc"+bytes(3)+b"\xff"+bytes(3)+b"\x03"+bytes(3)
            self.validate(example(4,triangle+b"\xfd"+bytes(3)+b"\xfe"+bytes(3),modern=modern))
            for invalid,key in ((triangle[:7],"vertex"),(triangle[:8],"triangle"),(triangle+bytes(4),"triangle"),
                                (triangle+b"\xff"+bytes(3),"edge"),(b"\x02"+triangle[1:],"edge")):
                found = self.validate(example(4,invalid,modern=modern),"shading."+key)
                self.assertEqual(found["shading."+key]["Clause"],"8.7.4.5.5")

    def test_lattice_row_length_and_truncated_sample(self):
        for modern in (False,True):
            self.validate(example(5,bytes(18),modern=modern))
            self.validate(example(5,bytes(15),modern=modern),"shading.row")
            self.validate(example(5,bytes(16),modern=modern),"shading.vertex")

    def test_patch_stream_has_complete_first_patch_and_continuations(self):
        for kind in (6,7):
            points = 12 if kind==6 else 16
            for flag in (2,4,8):
                first = [(0,flag),(0,(2*points+4)*8)]
                more = [(3,flag),(0,(2*(points-4)+2)*8)]
                for data in (pack(*first),pack(*first,*more),pack(*first)+pack(*more)):
                    self.validate(example(kind,data,flag))
                for data in (b"",pack(*first)[:-1],pack(*more),pack(*first,*more)[:-2]):
                    self.validate(example(kind,data,flag),"shading.patch")


if __name__ == "__main__":
    unittest.main()
