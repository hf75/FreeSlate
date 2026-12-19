"""TrueType hint table presence, original table comparison and vertical advances."""
import json
import struct
import subprocess
import unittest

import test_pdf as core
import test_programs as face
import test_validation as diag
import test_cid_maps as cid
import test_fonts as fonts


def hinted(instructions=b"",composite=b"",**changes):
    shape=(struct.pack(">hhhhhHH",1,0,0,600,700,2,len(instructions))+instructions+
           b"\x31\x21\x01"+struct.pack(">hhh",600,-300,700))
    parts=face.tables(face.drawn_tt(shape=shape,flags=0x102,variant=bytes(2),
                        extra=struct.pack(">H",len(composite))+composite))
    for k,v in changes.items():
        parts[k.encode().ljust(4)]=v
    return face.pack(parts)


class TestTrueTypeTables(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=diag.TestValidation.validate

    def test_control_value_and_function_references(self):
        for modern in False,True:
            for location in ("instructions","composite","prep"):
                access={location:b"\xb0\x00\x45\x21"}
                self.validate(face.simple(hinted(**access),modern=modern),"font.sfnt")
                self.validate(face.simple(hinted(**access,cvt=b"\0\x01"),modern=modern))
                call={location:b"\xb0\x00\x2b"}
                self.validate(face.simple(hinted(**call),modern=modern),"font.sfnt")
                self.validate(face.simple(hinted(**call,fpgm=b"\xb0\x00\x2c\x2d"),modern=modern))
            self.validate(face.simple(hinted(cvt=b"\0"),modern=modern),"font.sfnt")

    def test_push_boundaries_and_conditional_dependencies(self):
        # Four instruction families. Their operands include bytes that,
        # as opcodes, would need function definitions and control values.
        cases=(b"\x40\2\x45\x2b",b"\x41\1\x2b\x45",b"\xb1\x45\x2b",b"\xb8\x2b\x45")
        for payload in cases:
            self.validate(face.simple(hinted(payload)))
            self.validate(face.simple(hinted(payload[:-1])),"font.sfnt")
        self.validate(face.simple(hinted(b"\x40")),"font.sfnt")
        # A missing definition must not mask unrelated width errors.
        self.validate(face.simple(hinted(b"\xb0\x00\x2b"),widths=b"500 800"),"font.sfnt","font.programWidth")
        self.validate(face.simple(hinted(b"\xb0\x00\x58\xb0\x00\x45\x59")))
        self.assertIn("TrueTypeHints",{a["Code"] for a in self.report["PortabilityAdvice"]})

    def test_compare_required_source_tables_and_rewritten_subset(self):
        source=hinted(cvt=b"\0\1",prep=b"\x00",fpgm=b"\xb0\x00\x2c\x2d")
        original=self.out/"source.ttf"
        original.write_bytes(source)

        def compare(parts,number="7",error=False):
            self.source.write_bytes(face.simple(face.pack(parts)))
            result=subprocess.run([*core.CHECK,"font-retention",self.source,number,original],
                                  capture_output=True,timeout=20)
            self.assertEqual(result.returncode,2 if error else 0,result.stderr)
            if not error:
                return json.loads(result.stdout)
        parts=face.tables(source)
        self.assertEqual(compare(parts),[])
        del parts[b"post"]
        del parts[b"cmap"]
        parts[b"cvt "]=b"\0\x02"
        self.assertEqual(compare(parts),[])
        for tag in (b"prep",b"fpgm",b"cvt ",b"loca",b"glyf",b"head",b"hmtx",b"hhea",b"maxp"):
            self.assertEqual(compare({k:v for k,v in parts.items() if k!=tag}),[tag.decode()])
        compare(parts,"5",True)
        original.write_bytes(face.opentype())
        compare(parts,error=True)

    def test_vertical_advances_come_from_pdf_only(self):
        normal=face.tables(fonts.truetype(False))
        # Deliberately conflicting vertical origins and advances.
        altered={**normal,b"vhea":struct.pack(">Ihh26xH",65536,700,-200,3),
                 b"vmtx":struct.pack(">Hh",380,80)*3}
        for modern in False,True:
            for metrics,delta in ((b"",20),(b"/DW2 [700 -650]",13),(b"/W2 [1 2 -750 200 710]",15)):
                for parts in (normal,altered):
                    data=cid.doc(enc=b"/Identity-V",code=b"00010002",order=b"Identity",supp=0,modern=modern,
                                 metrics=metrics,program=face.pack(parts),gids=b"/Identity")
                    self.validate(data)
                    self.render(data)
                    points=[(g["X"],g["Y"]) for g in self.page["Glyphs"]]
                    self.assertEqual(len(points),2)
                    self.assertAlmostEqual(points[1][1]-points[0][1],delta)
                    if parts is normal:
                        expected=points
                    else:
                        self.assertEqual(points,expected)


if __name__=="__main__":
    unittest.main()
