"""Independent RFC 4013 and Unicode 3.2 check of synthetic scalar sequences."""
import hashlib
import json
import stringprep as sp
import struct
import subprocess
import unittest
from unicodedata import ucd_3_2_0

import test_pdf as core


def reference():
    prohibited=(sp.in_table_c12,sp.in_table_c21,sp.in_table_c22,sp.in_table_c3,
                sp.in_table_c4,sp.in_table_c5,sp.in_table_c6,sp.in_table_c7,sp.in_table_c8,sp.in_table_c9)
    def profile(text):
        mapped="".join(" " if sp.in_table_c12(c) else c for c in text if not sp.in_table_b1(c))
        norm=ucd_3_2_0.normalize("NFKC",mapped)
        if any(f(c) for c in norm for f in prohibited):return None
        if any(map(sp.in_table_d1,norm)) and (not sp.in_table_d1(norm[0]) or
                    not sp.in_table_d1(norm[-1]) or any(map(sp.in_table_d2,norm))):return None
        return norm

    stride=4096
    counts=dict(stride=stride,checkedStrings=0,prohibited=0,queryOnly=0,removed=0,blocks=[])
    for start in range(0,0x110000,stride):
        block=hashlib.sha256()
        for value in range(start,start+stride):
            if 0xd800<=value<=0xdfff:continue
            c=chr(value)
            sequences=(c,) if sp.in_table_a1(c) else (c,"A"+c,"\u0627"+c+"\u0627","\u0627"+c)
            for s in sequences:
                counts["checkedStrings"]+=1
                result=profile(s)
                if result is None:
                    counts["prohibited"]+=1
                    block.update(struct.pack("<i",-1))
                    continue
                encoded=result.encode()
                size=len(encoded)
                if any(map(sp.in_table_a1,result)):
                    counts["queryOnly"]+=1
                    size=-size-2
                elif not encoded:
                    counts["removed"]+=1
                block.update(struct.pack("<i",size))
                block.update(encoded)
        counts["blocks"].append(block.hexdigest().upper())
    return counts


class TestUnicodeProfile(unittest.TestCase):
    def test_unicode_32_profile_and_bidirectional_contexts(self):
        expected=reference()
        actual=json.loads(subprocess.check_output([*core.CHECK,"unicode-profile"],timeout=240))
        blocks=expected.pop("blocks")
        results=actual.pop("blocks")
        self.assertEqual(len(blocks),len(results))
        differences=["U+%04X"%(i*expected["stride"]) for i,(a,b) in enumerate(zip(blocks,results)) if a!=b]
        self.assertEqual(differences,[])
        self.assertEqual(expected,actual)
