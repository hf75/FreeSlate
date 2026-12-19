"""DER containers for the two distinct revocation archive attributes."""
import unittest

from test_ocsp import status
from test_timestamp import der, oid, seq, integer
from test_timestamp_policy import OfflineTrust
from test_signature_algorithms import CADES


def adobe(*parts):
    return seq(oid("2a864886f72f010108"), der(0x31, seq(*parts)))


def etsi(*parts):
    return lambda signature: der(0xa1, seq(oid("2a864886f70d0109100218"), der(0x31, seq(*parts))))


class TestArchivedStatus(OfflineTrust, unittest.TestCase):
    def test_signed_adobe_other_revocation_values(self):
        first = seq(oid("2a0304"), der(4, b"opaque"))
        second = seq(oid("2a0305"), der(4, b""))
        for modern in [False, True]:
            attribute = adobe(der(0xa2, seq(first, second)))
            data = self.document(signed_extra=[attribute], modern=modern)
            row = self.trust(data, "--embedded-evidence", "true")
            self.assertEqual(row["Signature"]["Integrity"], "Match")
            self.assertEqual(row["Signature"]["OtherRevocationTypes"], ["1.2.3.4", "1.2.3.5"])
            self.assertEqual(row["Revocation"], "NotChecked")
        for bad in [seq(oid("2a0304")), seq(oid("2a0304"), integer(1)), seq(integer(1), der(4, b"")),
                    seq(oid("2a0304"), der(4, b"test"), integer(1))]:
            data = self.document(signed_extra=[adobe(der(0xa2, seq(bad)))])
            self.assertEqual(self.inspect(data)["Signatures"][0]["Integrity"], "Malformed")
        data = self.document(unsigned=lambda signature: der(0xa1, adobe(der(0xa2, seq(first)))))
        self.assertEqual(self.inspect(data)["Signatures"][0]["Integrity"], "Malformed")

    def test_archived_ocsp_container_type_and_combined_status(self):
        basic = status(self.author, self.issuer, bare=True)
        complete = status(self.author, self.issuer)
        certs = der(0xa0, seq(self.lists[0]))
        for modern in [False, True]:
            for response in [complete, basic]:
                data = self.document(signed_extra=[adobe(certs, der(0xa1, seq(response)))], modern=modern)
                if response == basic:
                    self.assertEqual(self.inspect(data)["Signatures"][0]["Integrity"], "Malformed")
                else:
                    self.assertEqual(self.trust(data)["Revocation"], "NotChecked")
                    self.assertEqual(self.trust(data, "--embedded-evidence", "true")["Revocation"], "Good")
        for response in [complete, basic]:
            values = etsi(certs, der(0xa1, seq(response)), der(0xa2, seq(oid("2a0304"), integer(1))))
            data = self.document(unsigned=values)
            if response == complete:
                self.assertEqual(self.inspect(data)["Signatures"][0]["Integrity"], "Malformed")
            else:
                self.assertEqual(self.trust(data, "--embedded-evidence", "true")["Revocation"], "Good")

    def test_pades_requires_complete_status_even_without_policy(self):
        data = self.document(kind=CADES)
        for material, expected in [([], "NotChecked"), (self.lists[:1], "Unknown")]:
            row = self.trust(data, crls=material, code=3)
            self.assertEqual((row["Chain"], row["Revocation"]), ("Valid", expected))
            self.assertEqual(row["PolicyStatus"], "NotChecked")
            self.assertIn("PadesRevocationIncomplete", row["Findings"])
        self.assertEqual(self.trust(data, crls=self.lists)["PolicyStatus"], "Satisfied")
