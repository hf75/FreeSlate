"""Annex F.4 cross-checks for non-page groups and logical numbering."""
import re
import struct
import unittest

import test_pdf as core
import test_validation as diag
import test_linearization_hints as hints
from test_linear_session import article


def table(data,key):
    primary = int(re.search(rb"/H \[(\d+)",data)[1])
    start = data.index(b"stream\n",primary)+len(b"stream\n")
    offset = int(re.search(rb"/"+key+rb" (\d+)",data[primary:start])[1])
    return start+offset


class TestLinearAuxiliary(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    call = hints.TestLinearizedHints.call

    def test_linearized_thumbnail_logical_order(self):
        for modern in (False,True):
            # The opening page is the second logical page. The thumbnail
            # table always uses the document's ordinary page numbering.
            data = bytearray(hints.linear(split=False,modern=modern))
            position = table(data,b"T")+struct.calcsize(">IIIHIHIHIIII")
            for skipped in range(3):
                data[position] = skipped<<6
                self.source.write_bytes(data)
                images = self.call("hints")["Thumbnails"]
                self.assertEqual([i["Page"] for i in images],[skipped+1])
            data[position] = 3<<6
            self.source.write_bytes(data)
            self.call("hints",status=1)
            struct.pack_into(">I",data,table(data,b"T")+8,0)
            self.source.write_bytes(data)
            self.call("hints",status=1)

    def test_linearized_auxiliary_group_boundaries(self):
        for modern in (False,True):
            data = bytearray(article(modern=modern))
            self.validate(data)
            # The article group spans only one object but now claims two.
            struct.pack_into(">I",data,table(data,b"A")+8,2)
            problem = self.validate(data,"LinearGroupObject")["LinearGroupObject"]
            self.assertEqual(problem["Clause"],"F.4.5" if modern else "F.4.4")

    def test_linearized_auxiliary_targets(self):
        # The low-level table decoder uses otherwise valid ranges. These
        # deliberately lack an actual thumbnail or refer to a different
        # stream than the one in the indicated embedded group.
        for modern in (False,True):
            data = bytearray(hints.linear(split=False,modern=modern))
            entry = table(data,b"B")+struct.calcsize(">IIIHHHH")
            self.assertEqual(data[entry]>>5,5)
            data[entry] = 4<<5
            issues = self.validate(data,"LinearThumbnailHint","LinearEmbeddedHint")
            self.assertEqual(issues["LinearThumbnailHint"]["Clause"],"F.4.4" if modern else "F.4.3")
            self.assertEqual(issues["LinearEmbeddedHint"]["Clause"],"F.4.7" if modern else "F.4.6")
            data[entry] = 5<<5
            # Reuse the extended C column as an R group. A rendition must
            # leave hinting the attachment stream to the B table.
            data = data.replace(b"/C ",b"/R ",1)
            self.validate(data,"LinearRenditionHint")
