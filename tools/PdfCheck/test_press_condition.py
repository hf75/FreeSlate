"""Output condition references and caller-supplied local metadata in 14.11.5."""
from hashlib import md5
import json
import struct
import subprocess
import unittest

import test_pdf as core
import test_icc as icc
import test_output_intents as outputs
from cxf_examples import cxf

URL = b"<< /FS /URL /F (https://example.invalid/press%20profile.icc) >>"
FILE = b"/Type /Filespec /FS /URL /F (https://example.invalid/profile.icc) "
SCHEMA = b"""<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema"
 targetNamespace="http://colorexchangeformat.com/CxF3-core">
 <xs:element name="CxF">
  <xs:complexType>
   <xs:sequence><xs:any processContents="skip" maxOccurs="unbounded"/></xs:sequence>
   <xs:attribute name="LocalField" type="xs:integer" use="required"/>
  </xs:complexType>
 </xs:element>
</xs:schema>"""


def reference(fields=b"", locations=URL):
    return outputs.entry(b"/DestOutputProfileRef << /URLs [" + locations + b"] " + fields + b" >>")


def local_reference(raw, name, extra=b""):
    spec = b"<< " + FILE + b"/UF (https://example.invalid/profile.icc) /EF << /F 5 0 R >> >>"
    return outputs.example(reference(b"/ProfileName " + name + extra, spec),
                           objects={5: core.stream(raw, b"/Type /EmbeddedFile")})


def mluc(records, stride=12):
    head = b"mluc" + bytes(4) + struct.pack(">II", len(records), stride)
    body = b""
    for locale, text in records:
        raw = text.encode("utf-16-be")
        offset = 16 + len(records) * stride + len(body)
        head += struct.pack(">4sII", locale, len(raw), offset) + bytes(stride - 12)
        body += raw
    return head + body


def text(value):
    return b"<feff" + value.encode("utf-16-be").hex().encode() + b">"


class TestPressCondition(unittest.TestCase):
    setUp = core.TestImport.setUp
    audit = outputs.TestOutputIntents.audit

    def inspect(self, data, *options, fail=False):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "press-condition", self.source, "1", "0", *options],
                              capture_output=True, timeout=60)
        self.assertEqual(self.source.read_bytes(), data)
        if fail:
            self.assertNotEqual(proc.returncode, 0)
            return
        self.assertEqual(proc.returncode, 0, proc.stderr)
        return json.loads(proc.stdout)

    def test_corrected_location_requires_url_specification_and_ascii_f(self):
        self.audit(outputs.example(reference()))
        self.audit(outputs.example(reference(locations=URL + b" << /FS /URL /F (ftp://a.invalid/f) >>")))
        for location in (b"", b"(https://raw.invalid/)", b"<< /F (https://f.invalid/) >>",
                         b"<< /FS /URL /UF (https://f.invalid/) >>", b"<< /FS /URL /F (relative) >>",
                         b"<< /FS /URL /F (https://a.invalid/%XX) >>", b"<< /FS /URL /F <feff0061> >>",
                         b"<< /FS /Unix /F (https://f.invalid/) >>"):
            self.audit(outputs.example(reference(locations=location)), "location")
        # A local copy can coexist with the URL. A local file specification
        # on its own does not satisfy the correction to Table 402.
        legacy = b"<< /Type /Filespec /F (local.icc) /UF (local.icc) /EF << /F 5 0 R >> >>"
        data = outputs.example(reference(locations=URL + b" " + legacy),
                               objects={5: core.stream(icc.swapped_rgb(), b"/Type /EmbeddedFile")})
        self.audit(data, "location")

    def test_production_data_uses_registry_decision_and_page_preference(self):
        for modern in (False, True):
            registered = outputs.example(outputs.entry(), modern=modern)
            case = self.inspect(registered)
            self.assertTrue(case["Registered"])
            self.assertFalse(case["Unlisted"])
            self.assertEqual(case["DisplayLabel"], "CGATS TR 001")
            label = b"/OutputConditionIdentifier (MyPress) /OutputCondition (Coated stock) "
            custom = outputs.entry(b"/Info (Proof press) /DestOutputProfile 5 0 R", label)
            data = outputs.example(custom, objects={5: outputs.material(.5)}, modern=modern)
            self.audit(data)
            condition = self.inspect(data)
            self.assertEqual(condition["DisplayLabel"], "Coated stock")
            self.assertTrue(condition["Unlisted"])
        local = self.inspect(outputs.example(outputs.entry(), outputs.entry(label=label)))
        self.assertTrue(local["PageSpecific"])
        self.assertFalse(local["Unlisted"])
        self.assertEqual(local["Identifier"], "MyPress")
        self.audit(outputs.example(outputs.entry(label=b"/OutputConditionIdentifier (  )")), "condition")
        self.audit(outputs.example(outputs.entry(b"/Info () /DestOutputProfile 5 0 R",
                     b"/OutputConditionIdentifier (Custom)"), objects={5: outputs.material(.5)}), "custom")

    def test_profile_description_legacy_and_unicode_locales(self):
        for level in (2, 4):
            raw = icc.profile(b"RGB ", b"XYZ ", {}, version=level)
            self.audit(local_reference(raw, b"(Test profile)"))
            self.audit(local_reference(raw, b"(test profile)"), "name")
        label = "Platte " + chr(0x03a9)
        localized = mluc([(b"enUS", "Plate"), (b"deDE", label)], 16)
        raw = icc.profile(b"RGB ", b"XYZ ", {b"desc": localized})
        self.audit(local_reference(raw, text(label)))
        self.audit(local_reference(raw, b"(Plate)"))
        self.audit(outputs.example(reference(b"/ProfileName /Name")), "descriptor")
        corrupt = localized[:24] + b"\xff" * 4 + localized[28:]
        self.audit(local_reference(icc.profile(b"RGB ", b"XYZ ", {b"desc": corrupt}), b"(Plate)"), "name")
        legacy = b"desc" + bytes(4) + struct.pack(">I", 6) + b"Plate\0" + bytes(4)
        legacy += struct.pack(">I", len(label) + 1) + label.encode("utf-16-be") + bytes(72)
        self.audit(local_reference(icc.profile(b"RGB ", b"XYZ ", {b"desc": legacy}, 2), text(label)))

    def test_supplied_profile_identity_without_url_retrieval(self):
        raw = icc.swapped_rgb()
        path = self.out / "press.icc"
        path.write_bytes(raw)
        digest = md5(raw).hexdigest().encode()
        hint = b"/CheckSum <" + digest + b"> /ICCVersion <04000000> /ProfileCS (RGB ) /ProfileName (Test profile)"
        data = outputs.example(reference(hint))
        info = self.inspect(data, "--profile", path, "--bind")
        self.assertTrue(info["Comparison"]["Matches"] and info["Detached"])
        self.assertEqual(info["Comparison"]["ColorSpace"], "RGB ")
        self.assertEqual(info["Bound"]["Components"], 3)
        broken = hint.replace(digest, b"0" * 32).replace(b"(RGB )", b"(CMYK)").replace(b"Test", b"test")
        other = outputs.example(reference(broken))
        self.assertEqual(self.inspect(other, "--profile", path)["Comparison"]["Mismatches"],
                         ["ProfileCS", "CheckSum", "ProfileName"])
        self.inspect(other, "--profile", path, "--bind", fail=True)
        self.assertEqual(path.read_bytes(), raw)

    def test_n_channel_reference_compares_colourant_order_without_iccbased_restriction(self):
        names = [b"Cyan", b"Magenta", b"Yellow", b"Black", b"Orange"]
        clrt = b"clrt" + bytes(4) + struct.pack(">I", len(names)) + b"".join(n.ljust(38, b"\0") for n in names)
        raw = icc.profile(b"5CLR", b"Lab ", {b"clrt": clrt})
        path = self.out / "five.icc"
        path.write_bytes(raw)
        hint = b"/ColorantTable [/" + b" /".join(names) + b"] /ProfileCS (5CLR)"
        for changed in (False, True):
            data = outputs.example(reference(hint.replace(b"/Black /Orange", b"/Orange /Black") if changed else hint))
            comparison = self.inspect(data, "--profile", path)["Comparison"]
            self.assertEqual(comparison["Mismatches"], ["ColorantTable"] if changed else [])
            self.assertEqual(comparison["ColorSpace"], "5CLR")

    def test_utf8_ink_names_and_caller_schema_are_both_checked(self):
        path = self.out / "local.xsd"
        path.write_bytes(SCHEMA)
        def record(name, value=b"2"):
            return cxf([name]).replace(b"<cx:CxF ", b'<cx:CxF LocalField="' + value + b'" ')
        def example(value):
            xml = record("Caf\u00e9")
            other = record("Gray", value)
            return outputs.example(outputs.entry(b"/SpectralData << /Caf#C3#A9 5 0 R /Gray 6 0 R >>"),
                                   objects={5: core.stream(xml), 6: core.stream(other)})
        self.audit(example(b"2"))
        self.assertEqual(self.inspect(example(b"2"), "--schema", path)["InvalidSpectra"], [])
        self.assertEqual(self.inspect(example(b"missing"), "--schema", path)["InvalidSpectra"], ["Gray"])

    def test_mixing_hints_validate_standalone_order_and_solidities(self):
        for hints in (b"/Solidities false", b"/Solidities << /Default 0.1 >>", b"/PrintingOrder 12",
                      b"/PrintingOrder [1 /Blue]", b"/Solidities << /Blue 2 >> /PrintingOrder [/Blue]"):
            self.audit(outputs.example(outputs.entry(b"/MixingHints << " + hints + b" >>")), "solidity")
        valid = b"/MixingHints << /Solidities << /Default .2 /Blue .5 >> /PrintingOrder [/Blue /Extra] >>"
        self.audit(outputs.example(outputs.entry(valid)))
