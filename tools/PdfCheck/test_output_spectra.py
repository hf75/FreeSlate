"""CxF/X-4 measurement resolution in PDF 2.0 output intents, 14.11.5."""
import unittest

import test_pdf as core
import test_output_intents as outputs
import test_press_condition as conditions
from cxf_examples import cxf

# Separate local schemas exercise the cross-namespace validator. These
# deliberately check a private print-process convention in the second file.
CORE_SCHEMA = b"""<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema"
 targetNamespace="http://colorexchangeformat.com/CxF3-core" elementFormDefault="qualified">
 <xs:element name="CxF">
  <xs:complexType><xs:sequence>
   <xs:element name="FileInformation">
    <xs:complexType><xs:sequence>
     <xs:any processContents="skip" maxOccurs="unbounded"/>
    </xs:sequence></xs:complexType>
   </xs:element>
   <xs:element name="Resources">
    <xs:complexType><xs:sequence>
     <xs:any processContents="skip" maxOccurs="unbounded"/>
    </xs:sequence></xs:complexType>
   </xs:element>
   <xs:element name="CustomResources">
    <xs:complexType><xs:sequence>
     <xs:any namespace="##other" maxOccurs="unbounded" processContents="strict"/>
    </xs:sequence></xs:complexType>
   </xs:element>
  </xs:sequence></xs:complexType>
 </xs:element>
</xs:schema>"""
INK_SCHEMA = b"""<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema"
 targetNamespace="http://colorexchangeformat.com/CxF3-SpotInkCharacterisation">
 <xs:element name="SpotInkCharacterisation">
  <xs:complexType><xs:sequence><xs:any processContents="skip" maxOccurs="unbounded"/></xs:sequence>
   <xs:attribute name="PrintProcess" type="xs:string" fixed="InkJet" use="required"/>
   <xs:anyAttribute processContents="skip"/>
  </xs:complexType>
 </xs:element>
</xs:schema>"""


def document(xml, key=b"Red", *, attributes=b"", page=None):
    entry = outputs.entry(b"/SpectralData << /" + key + b" 5 0 R >>")
    objects = {5: core.stream(xml, attributes)}
    if page is not None:
        objects[6] = core.stream(page)
        return outputs.example(entry, outputs.entry(b"/SpectralData << /Blue 6 0 R >>"), objects)
    return outputs.example(entry, objects=objects)


class TestOutputSpectra(unittest.TestCase):
    setUp = core.TestImport.setUp
    audit = outputs.TestOutputIntents.audit
    inspect = conditions.TestPressCondition.inspect

    def test_patch_coverage_and_wavelengths(self):
        for black, tints, suffix in [(False, (100,), "b"), (False, (0, 100), "b"),
                                     (False, (0, 45, 100), "a"), (True, (0, 46, 100), "")]:
            data = document(cxf(black=black, tints=tints))
            self.audit(data)
            ink, = self.inspect(data, "--spectra")["Spectra"]
            self.assertEqual((ink["Name"], ink["Level"], ink["SubstrateType"], ink["SubstrateName"]),
                             ("Red", "CxF/X-4" + suffix, "Paper", "Proof"))
            patches = ink["Measurements"]
            self.assertEqual([x["Tint"] for x in patches], list(tints) * (1 + int(black)))
            for patch in patches:
                self.assertEqual((patch["StartWavelength"], patch["Increment"], len(patch["Samples"])), (380, 10, 36))
                self.assertEqual((patch["Illumination"], patch["Backing"]), ("M1_Daylight", "White"))
            if black:
                base, dark = patches[0], patches[3]
                self.assertEqual(base["ObjectId"], dark["ObjectId"])
                self.assertEqual((base["SpectrumName"], base["Samples"][0]), (None, 0.86))
                self.assertEqual((dark["SpectrumName"], dark["Samples"][0]), ("Over", 0.08))

    def test_independent_objects_named_reference_utf8_and_page_scope(self):
        page = cxf(("Blue", "Extra"), separate=True).replace(b'ColorSpecification="Day"',
                                                               b'ColorSpecification="Day" StartWL="390"', 1)
        data = document(cxf(), page=page)
        self.audit(data)
        item, = self.inspect(data, "--spectra")["Spectra"]
        first, *_, last = item["Measurements"]
        self.assertEqual((item["Name"], first["StartWavelength"], last["StartWavelength"]), ("Blue", 390, 380))
        self.assertEqual((last["Background"], last["SpectrumName"], last["ObjectId"]), ("Process_Black", None, "A0_2_B"))
        data = document(cxf(["Caf\u00e9"]), key=b"Caf#c3#a9")
        self.audit(data)
        self.assertEqual(self.inspect(data, "--spectra")["Spectra"][0]["Name"], "Caf\u00e9")

    def test_namespace_lookalikes_and_external_entities(self):
        xml = cxf()
        for bad in (b'<CxF><SpotInkCharacterisation SpotInkName="Red"/></CxF>',
                    xml.replace(b"CxF3-core", b"CxF3-other"),
                    xml.replace(b"CxF3-SpotInkCharacterisation", b"spoof"),
                    xml.replace(b"cx:CustomResources", b"cx:Unrelated"),
                    xml.replace(b"cx:FileInformation", b"cx:Information"),
                    b'<!DOCTYPE dummy [<!ENTITY load SYSTEM "file:///unavailable">]>' + xml,
                    xml + b"extra", xml[:-10]):
            self.audit(document(bad), "spectral")
        self.audit(document(xml, attributes=b"/F (ignored.xml)"), "spectral")
        invalid = document(xml.replace(b"cx:CustomResources", b"cx:Wrong"))
        self.assertEqual(self.inspect(invalid, "--spectra")["Spectra"], [])

    def test_dangling_ambiguous_measurements_and_bad_conditions(self):
        for old, new in [(b'ObjectRef="A0_1"', b'ObjectRef="None"'),
                         (b'Name="Over"', b'Name="Else"'),
                         (b'Name="Over"', b''),
                         (b'ColorSpecification="Day"', b'ColorSpecification="Moon"'),
                         (b'Id="A0_1"', b'Id="A0_2"'),
                         (b'Id="A0_1"', b'Id="0"'),
                         (b'TintLevel="50"', b'TintLevel="0"'),
                         (b'TintLevel="0"', b'TintLevel="101"'),
                         (b'TintLevel="50"', b'TintLevel="NaN"'),
                         (b'TintLevel="50"', b'TintLevel="60"'),
                         (b'TintLevel="100"', b'TintLevel="95"'),
                         (b'Background="Substrate"', b'Background="Other"'),
                         (b'SubstrateType="Paper"', b''),
                         (b'Spectrum_Reflectance', b'Spectrum_Transmittance'),
                         (b'StartWL="380"', b'StartWL="410"'),
                         (b'Increment="10"', b'Increment="0"'),
                         (b'2026-03-15', b'2026-03-60'),
                         (b'45</cx:IlluminationAngle>', b'NaN</cx:IlluminationAngle>')]:
            with self.subTest(old=old, new=new):
                xml = cxf()
                self.assertIn(old, xml)
                self.audit(document(xml.replace(old, new, 1)), "spectral")
        self.audit(document(cxf(second="M2_UVExcluded")), "spectral")
        self.audit(document(cxf(second="M1_Daylight")))
        self.audit(document(cxf(black=False, tints=(0, 10, 50))), "spectral")
        self.audit(document(cxf(tints=(0, 100))), "spectral")

    def test_reflectance_bounds_and_preservation(self):
        xml = cxf()
        for value in (b"3", b"-.1", b"NaN", b"-INF", b"invalid"):
            self.audit(document(xml.replace(b"0.860", value, 1)), "spectral")
        good = document(xml.replace(b"0.860 0.862", b"-.001\t \r\n1.017", 1))
        self.audit(good)
        item, = self.inspect(good, "--spectra")["Spectra"]
        self.assertEqual(item["Measurements"][0]["Samples"][:2], [-.001, 1.017])

    def test_multiple_local_schema_files_and_reference_checks(self):
        one, two = self.out / "core.xsd", self.out / "ink.xsd"
        one.write_bytes(CORE_SCHEMA)
        two.write_bytes(INK_SCHEMA)
        options = ("--schema", one, "--schema", two)
        good = cxf()
        self.assertEqual(self.inspect(document(good), *options)["InvalidSpectra"], [])
        self.assertEqual(self.inspect(document(good), "--schema", one)["InvalidSpectra"], ["Red"])
        process = good.replace(b'PrintProcess="InkJet"', b'PrintProcess="Other"')
        self.audit(document(process))
        self.assertEqual(self.inspect(document(process), *options)["InvalidSpectra"], ["Red"])
        missing = good.replace(b'ObjectRef="A0_2"', b'ObjectRef="Lost"', 1)
        self.assertEqual(self.inspect(document(missing), *options)["InvalidSpectra"], ["Red"])
