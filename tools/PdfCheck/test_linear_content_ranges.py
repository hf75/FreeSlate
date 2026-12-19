"""Annex F.4. Validate the referenced objects as well as table bounds."""
import re
import struct
import unittest

import test_pdf as core
import test_validation as diag
from test_linear_attachments import attached
import test_linear_layout as layouts
from test_linear_layout import layout
from test_linear_session import article


def packet(data):
    start=int(re.search(rb"/H \[(\d+)",data[:512])[1])
    payload=data.index(b"\nstream\n",start)+8
    shared=int(re.search(rb"/S (\d+)",data[start:payload])[1])
    return payload,shared


def change(data,offset,width,index,value):
    raw=bytearray(data)
    for position in range(width):
        byte,bit=divmod(index*width+position,8)
        mask=128>>bit
        if value&(1<<(width-position-1)):
            raw[offset+byte]|=mask
        else:
            raw[offset+byte]&=~mask
    return bytes(raw)


class TestLinearContentRanges(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=diag.TestValidation.validate
    preview=layouts.TestLinearLayout.preview

    def test_linearized_hint_content_stream_offsets_and_overhead(self):
        for modern in (False,True):
            source=attached(modern)
            at,_=packet(source)
            offset=struct.unpack_from(">I",source,at+16)[0]
            length=struct.unpack_from(">I",source,at+22)[0]
            clause="F.4.2" if modern else "F.4.1"
            for field,value,code in ((16,offset-1,"LinearContentOffset"),
                                     (22,length-2,"LinearContentLength")):
                edited=change(source,at+field,32,0,value)
                issue=self.validate(edited,code)[code]
                self.assertEqual((issue["Clause"],issue["ObjectNumber"]),(clause,9))
            # The trailing LF after endobj can be outside the object length.
            self.validate(change(source,at+22,32,0,length-1))

    def test_linearized_hint_whole_page_overfetch_retains_a_readable_page(self):
        for modern in (False,True):
            source=layout(modern=modern)
            at,shared=packet(source)
            # Last two columns are three 16-bit offsets and three lengths.
            start=at+shared-12
            body=struct.unpack_from(">H",source,start)[0]
            size=struct.unpack_from(">H",source,start+6)[0]
            changed=change(change(source,start,16,0,0),start+6,16,0,body+size)
            entry=self.validate(changed,"LinearWholePageContent")["LinearWholePageContent"]
            self.assertEqual(entry["ObjectNumber"],9)
            self.assertFalse(self.report["Recovered"])
            self.assertEqual(self.report["PagesExamined"],3)
            self.assertEqual(self.preview(changed)["Number"],2)

    def test_linearized_hint_split_contents_excludes_the_deferred_image(self):
        for modern in (False,True):
            source=article(modern,outline=True)
            at,shared=packet(source)
            self.validate(source)
            # The first logical page is the second physical group. Its two
            # consecutive content objects are immediately followed by an image.
            first=source.index(b"\n4 0 obj\n")+1
            second=source.index(b"\n5 0 obj\n")+1
            last=source.index(b"\n6 0 obj\n")+1
            for length in (second-first,last-first+3):
                edited=change(source,at+shared-7,18,1,length)
                issue=self.validate(edited,"LinearContentLength")["LinearContentLength"]
                self.assertEqual(issue["ObjectNumber"],1)

    def test_linearized_shared_table_covers_all_opening_objects(self):
        for modern in (False,True):
            source=attached(modern)
            at,shared=packet(source)
            # The only opening group starts at the right address and spans
            # both objects. Under-report just its object count by one.
            position=at+shared+struct.calcsize(">IIIIHIH")+1
            self.assertEqual(source[position],128)
            short=change(source,position,1,0,0)
            issue=self.validate(short,"LinearOpeningCoverage")["LinearOpeningCoverage"]
            self.assertEqual((issue["Clause"],issue["ObjectNumber"]),
                             ("F.4.3" if modern else "F.4.2",9))
