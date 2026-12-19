"""TrueType BaseFont derivation from OpenType name ID 6 or the original host face."""
import json
import struct
import subprocess
import unittest

import test_fonts as fonts
import test_pdf as core
import test_programs as programs
import test_validation as checks


def naming(*rows,version=0):
    entries = bytearray()
    strings = bytearray()
    for platform,encoding,lang,key,value in rows:
        encoded = value.encode("ascii" if platform==1 else "utf-16-be")
        entries += struct.pack(">6H",platform,encoding,lang,key,len(encoded),len(strings))
        strings += encoded
    if version==1:
        tag = "de-DE".encode("utf-16-be")
        entries += struct.pack(">3H",1,len(tag),len(strings))
        strings += tag
    return struct.pack(">3H",version,len(rows),6+len(entries))+entries+strings


def program(table):
    pieces = programs.tables(fonts.truetype())
    pieces[b"name"] = table
    return programs.pack(pieces)


class TestTrueTypeNames(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def choose(self,data,expected,*fallback):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK,"font-name",self.source,*fallback],capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,0 if expected is not None else 2,proc.stderr)
        if expected is not None:
            self.assertEqual(json.loads(proc.stdout),expected)
        self.assertEqual(self.source.read_bytes(),data)

    def test_platform_names_and_host_fallback(self):
        tables = [
            naming((1,0,0,6,"ShapePS")),
            naming((3,1,0x409,6,"ShapePS")),
            naming((0,3,0x8000,6,"ShapePS"),version=1),
            naming((1,0,0,6,"Other"),(3,10,0x409,6,"ShapePS")),
        ]
        for table in tables:
            self.choose(program(table),"ShapePS","Other Face")
        for raw in (fonts.truetype(),program(naming((3,1,0x409,4,"Full Name")))):
            self.choose(raw,"HostFace","Host Face")
            self.choose(raw,"日本書体","日 本 書体")
            self.choose(raw,None)

    def test_pdf_name_matches_record_by_edition(self):
        raw = program(naming((1,0,0,6,"ShapePS"),(3,1,0x409,6,"Shapes")))
        for fmt in ({},{"fmt":b"FontFile3","entries":b"/Subtype /OpenType"}):
            for modern in (False,True):
                for name in (b"Shapes",b"ShapePS",b"ABCDEF+Shapes",b"ABCDEF+ShapePS"):
                    self.validate(programs.simple(raw,name=name,modern=modern,**fmt))
                    self.assertNotIn("TrueTypeName",{n["Code"] for n in self.report["PortabilityAdvice"]})
                self.validate(programs.simple(raw,name=b"Other",modern=modern,**fmt),
                              *(() if modern else ("font.trueTypeName",)))
                if modern:
                    self.assertIn("TrueTypeName",{n["Code"] for n in self.report["PortabilityAdvice"]})
        self.validate(programs.simple(fonts.truetype(),name=b"Face#20Name"),"font.trueTypeName")

    def test_name_table_record_bounds_and_postscript_bytes(self):
        good = naming((3,1,0x409,6,"A"*63))
        self.choose(program(good),"A"*63)
        for invalid in ("A"*64,"Bad%Name","Not A Name","/Def","Bad\u0123Name"):
            self.choose(program(naming((3,1,0x409,6,invalid))),"Other","Other")
        for bad in (good[:5], good[:-1], good[:4]+b"\0\0"+good[6:],good[:16]+b"\xff\xff"+good[18:],
                    b"\0\1"+good[2:]):
            self.choose(program(bad),None,"Other")
            self.validate(programs.simple(program(bad)),"font.sfnt")
