"""Selection and cross-checks for output conditions in both PDF editions."""
import hashlib
import json
import struct
import subprocess
import unittest

from PIL import Image

import test_pdf as core
import test_icc as icc
import test_plates as printing
import test_document as doc
from cxf_examples import cxf
from test_icc_destination import ink_destination
from test_validation import base

BLACK = b"0 0 0 0 k 0 0 120 90 re f"
BOX = b" 0 0 120 90 re f"
LABEL = b"/OutputConditionIdentifier (CGATS TR 001) "


def entry(extra=b"", label=LABEL):
    return b"<< /Type /OutputIntent /S /GTS_PDFX " + label + extra + b" >>"


def direct(ref):
    return entry(b"/DestOutputProfile %d 0 R" % ref)


def material(l):
    return core.stream(icc.profile(b"CMYK",b"Lab ",{b"A2B0":icc.legacy_lut(16,lambda *ink:l)}), b"/N 4")


def example(catalog=b"",local=b"",objects=None,content=BLACK,modern=True,space=b""):
    def intents(data):
        return b"/OutputIntents ["+data+b"]" if data else b""
    return base(content,{1:doc.catalog(intents(catalog)), 3:doc.page(intents(local)+b" /Resources << "+space+b" >>"),
                         **(objects or {})},v20=modern)


class TestOutputIntents(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    plate = printing.TestPlateRendering.plate

    def audit(self, data, *wanted):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode,(0,1,3),proc.stderr)
        report = json.loads(proc.stdout)
        issues = {i["Code"].removeprefix("intent.") for i in report["Issues"] if i["Code"].startswith("intent.")}
        self.assertEqual(issues,set(wanted),report)
        return report

    def sample(self,data,i):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK,"render",self.source,self.out,"72","--output-intent",str(i)],
                              capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,0,proc.stderr)
        with Image.open(self.out/"page-1.png") as plane:
            return plane.convert("RGB").getpixel((32,28))

    def test_select_multitarget_page_and_resource_priority(self):
        objects = {5:material(0),6:material(.5),7:material(1)}
        conditions = direct(6)+b" "+direct(7)
        data = example(direct(5),conditions,objects)
        self.audit(data)
        self.assertEqual(self.render(data),(119,)*3)
        info = self.inspect(data)["OutputIntents"]
        self.assertEqual([(i["Index"],i["PageSpecific"],i["HasEmbeddedProfile"]) for i in info],
                         [(0,True,True),(1,True,True)])
        self.assertEqual(self.sample(data,1),(255,)*3)
        for i in range(2):
            pinned = example(direct(5),conditions,objects,space=b"/ColorSpace << /DefaultCMYK [/ICCBased 5 0 R] >>")
            self.assertEqual(self.sample(pinned,i),(0,)*3)
        for modern in (False,True):
            catalog = example(conditions,objects=objects,modern=modern)
            self.assertEqual(self.sample(catalog,1),(255,)*3)
            self.assertFalse(self.inspect(catalog)["OutputIntents"][0]["PageSpecific"])

    def test_missing_page_profile_does_not_inherit_different_condition(self):
        data = example(direct(5),entry(),{5:material(0)},b".4 .3 .7 .4 k"+BOX)
        sample = self.render(data)
        for v,want in zip(sample,(51,77,0)):
            self.assertAlmostEqual(v,want,delta=1)
        self.assertIn("DeviceCMYK converted without output profile",self.info["Warnings"])
        self.plate(data,"Cyan","--output-intent","0",reject="no usable local profile")

    def test_embedded_intent_can_drive_plates_and_preserve_matching_components(self):
        objects = {5:core.stream(ink_destination(.75),b"/N 4")}
        data = example(direct(5),objects=objects,content=b"1 0 0 rg 0 0 60 90 re f .12 .4 .8 0 k 60 0 60 90 re f")
        cyan = self.plate(data,"Cyan","--output-intent","0")
        self.assertEqual([255-cyan.getpixel((x,30)) for x in (20,90)],[191,31])
        self.plate(data,"Cyan","--output-intent","2",reject="index")

    def test_profile_reference_identity_and_colorant_table(self):
        labels = (b"Cyan", b"Magenta", b"Yellow", b"Black")
        clrt = (b"clrt"+bytes(4)+struct.pack(">I",4)+b"".join(k.ljust(38,b"\0") for k in labels))
        raw = icc.profile(b"CMYK",b"Lab ",{b"A2B0":icc.legacy_lut(16,lambda *ink:.5),b"clrt":clrt})
        locations = (b"/URLs [<< /FS /URL /F (https://example.invalid/profile.icc) >> "
                     b"<< /Type /Filespec /FS /URL /F (https://example.invalid/local.icc) "
                     b"/UF (https://example.invalid/local.icc) /EF << /F 5 0 R >> >>] ")
        digest = hashlib.md5(raw).hexdigest().encode()
        hint = (b"/ICCVersion <04000000> /ProfileCS (CMYK) /CheckSum <"+digest+
                b"> /ColorantTable [/Cyan /Magenta /Yellow /Black]")
        def ref(spec):
            return example(entry(b"/DestOutputProfileRef << "+locations+spec+b" >>"),
                           objects={5:core.stream(raw,b"/Type /EmbeddedFile")})
        self.audit(ref(hint))
        self.assertEqual(self.render(ref(hint)),(119,)*3)
        for old,new in [(b"04000000",b"02000000"),(b"(CMYK)",b"(RGB )"),(digest,b"0"*32)]:
            data = ref(hint.replace(old,new))
            self.audit(data,"mismatch")
            self.assertEqual(self.render(data),(255,)*3)
        self.audit(ref(hint.replace(b"/Black",b"/Gray")),"order")

    def test_output_intent_conditions_and_reference_types(self):
        self.audit(example(entry(label=b"")),"condition")
        self.audit(example(entry(label=b"/OutputConditionIdentifier (Custom)")),"custom")
        self.audit(example(direct(5),objects={5:core.stream(icc.swapped_rgb(), b"/N 1")}), "channels")
        self.audit(example(direct(5),objects={5:core.stream(icc.swapped_rgb(), b"/N 3.0")}), "channels")
        bad = entry(b"/DestOutputProfileRef << /URLs [42] /ColorantTable [1] /ProfileCS (RGB) /CheckSum (bad) >>")
        self.audit(example(bad),"descriptor","location","colorants")
        self.audit(example(bad,modern=False),"descriptor","location","colorants","edition")

    def test_output_intent_spectral_matches_and_conflicts(self):
        def case(names, properties=b""):
            xml = cxf([name.decode() for name in names])
            return example(entry(b"/SpectralData << /Red 5 0 R /Blue 5 0 R >> "+properties),
                           objects={5:core.stream(xml)})
        self.audit(case([b"Red",b"Blue"]))
        self.audit(case([b"Red"]),"spectral")
        self.audit(case([b"Red",b"Red",b"Blue"]),"spectral")
        self.audit(case([b"Red",b"Blue"],b"/MixingHints << /DotGain << >> /Solidities << /Red .7 >> "
                        b"/PrintingOrder [/Red /Blue] >>"),"gain","conflict")

    def test_icc_profile_level_by_edition_and_later_alternate(self):
        for modern,want in ((False,"4.2"),(True,"4.3")):
            data = example(modern=modern)
            self.assertEqual(self.inspect(data)["IccVersion"],want)
            raw = bytearray(icc.swapped_rgb())
            def use():
                return example(modern=modern,objects={5:core.stream(bytes(raw),b"/N 3 /Alternate /DeviceRGB")},
                              content=b"/C cs 1 0 0 scn"+BOX,space=b"/ColorSpace << /C [/ICCBased 5 0 R] >>")
            raw[9] = 0x40
            self.assertEqual(self.render(use()),(0,0,255))
            raw[8] = 5
            self.assertEqual(self.render(use()),(255,0,0))
            self.assertTrue(any("alternate" in w for w in self.info["Warnings"]))
            raw[10] = 0x22
            self.assertIn("color.icc.version",{i["Code"] for i in self.audit(use())["Issues"]})
