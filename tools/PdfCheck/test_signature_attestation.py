"""Catalog Legal declarations, independent inventories and certification writes."""
import unittest

import test_pdf as core
import test_signature_changes as change
from test_signature_writing import ProviderFixtures, blank


def catalog(extra):
    return change.catalog(extra, fields=b"5 0 R 6 0 R 7 0 R 8 0 R", permission=b"")


class TestLegalAttestation(ProviderFixtures, unittest.TestCase):
    def test_writer_certification_attestation_and_seed(self):
        for modern in (False, True):
            root = catalog(b"/OpenAction << /S /URI /URI (https://example.invalid/local) >>")
            seed = b"<< /Type /SV /Ff 16 /LegalAttestation [(Reviewed)] >>"
            data = blank(modern, first=b"/SV 9 0 R", objects={1: root, 9: seed})
            self.sign(data, CertificationLevel=2, LegalAttestation="Other", reject="InvalidOperationException")
            self.assertFalse(self.called)
            signed = self.sign(data, CertificationLevel=2, LegalAttestation="Reviewed")
            self.validate(signed)
            record = self.inspect(signed)["LegalAttestation"]
            self.assertEqual(record["Text"], "Reviewed")
            self.assertEqual(record["Declared"], {"URIActions": 1, "NonEmbeddedFonts": 1})
            self.assertEqual(record["Differences"], [])
            self.sign(blank(modern), LegalAttestation="Other", reject="ArgumentException")
            self.assertFalse(self.called)
        source = blank(objects={1: catalog(b"/Legal 9 0 R"),
                                9: b"<< /Attestation (Existing) /NonEmbeddedFonts 1 >>"})
        original = self.sign(source, CertificationLevel=3)
        self.assertEqual(self.inspect(original)["LegalAttestation"]["Text"], "Existing")
        updated = self.sign(source, CertificationLevel=3, LegalAttestation="New")
        self.assertEqual(self.inspect(updated)["LegalAttestation"]["Text"], "New")

    def test_catalog_legal_inventory_and_shared_counts(self):
        # The inventory reads reachable dictionary entries without running
        # any action, loading external streams or decoding the test images.
        actions = ["JavaScript", "Launch", "URI", "Movie", "Sound", "Hide", "GoToR"]
        for modern in (False, True):
            root = catalog(b"/Legal << >> /TEST.Examples [9 0 R 9 0 R 10 0 R 11 0 R 12 0 R]")
            graph = (b"<< /Actions [" + b" ".join(b"<< /Type /Action /S /" + action.encode() + b" >>"
                                                   for action in actions) +
                     b"] /State << /Type /ExtGState /OP true /HT /Default /TR /Identity"
                     b" /UCR /Default /BG /Default /FL 1 >> /Group << /Type /OCG >>"
                     b" /Mark << /Type /Annot >> /Face << /Type /Font /Subtype /TrueType >> >>")
            objects = {1: root, 9: graph,
                       10: core.stream(b"", b"/Type /XObject /Subtype /Image /Alternates [<< >>]"),
                       11: core.stream(b"", b"/Type /XObject /Subtype /Form /Ref << >> /OPI << >>"),
                       12: core.stream(b"", b"/F (offline)")}
            row = self.inspect(blank(modern, objects=objects))["LegalAttestation"]
            expected = {key + "Actions": 1 for key in ["JavaScript", "Launch", "URI", "Movie", "Sound",
                                                        "HideAnnotation", "GoToRemote"]}
            expected.update({"DevDepGS_" + key: 1 for key in ("OP", "HT", "TR", "UCR", "BG", "FL")})
            expected.update(AlternateImages=1, ExternalStreams=1, TrueTypeFonts=1, ExternalRefXobjects=1,
                            ExternalOPIdicts=1, NonEmbeddedFonts=2, Annotations=1)
            self.assertEqual(row["Observed"], expected)
            self.assertEqual(set(row["Differences"]), set(expected) | {"OptionalContent"})
            self.assertTrue(row["ObservedOptionalContent"])

    def test_legal_inventory_shared_deep_graph(self):
        for modern in (False, True):
            items = {1: catalog(b"/Legal << /URIActions 1 /NonEmbeddedFonts 1 >> /TEST.Graph 9 0 R")}
            for number in range(9, 306):
                items[number] = b"<< /Next %d 0 R >>" % (number + 1)
            items[306] = b"<< /S /URI /URI (https://example.invalid) /Next 9 0 R >>"
            row = self.inspect(blank(modern, objects=items))["LegalAttestation"]
            self.assertEqual(row["Differences"], [])
            self.assertEqual(row["Observed"]["URIActions"], 1)


if __name__ == "__main__":
    unittest.main()
