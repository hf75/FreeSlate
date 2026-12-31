"""ISO 32000-2 deprecation exceptions and additional typed controls."""
import unittest

import pymupdf as mu
from cryptography.hazmat.primitives.asymmetric import rsa
import test_access_rights as access
import test_cid_maps as cid
import test_fonts as fonts
from test_standard_types import paired
import test_deprecation_policy as policy
import test_linked_editions as linked
import test_output_security as protected
import test_pdf as core
import test_recipient_output as recipients
import test_signature_changes as change
import test_signature_algorithms as algorithms
import test_static_properties as static
from test_editions import example
from test_signature_writing import blank
from test_timestamp_policy import OfflineTrust
from test_web_capture import captured


class TestDeprecationWriter(unittest.TestCase):
    setUp = core.TestImport.setUp
    compare = policy.TestDeprecationPolicy.compare
    audit = linked.TestLinkedEditions.audit
    deprecated = linked.TestLinkedEditions.deprecated
    write = protected.TestProtectedOutput.write
    write_recipients = recipients.TestRecipientOutput.write
    credentials = recipients.TestRecipientOutput.credentials
    metadata = static.TestVisualProperties.metadata

    def accepted(self, data, expected, password=None):
        ordinary, strict = self.compare(data, "rotate", password)
        for actual in (ordinary, strict):
            self.assertEqual(actual["status"], "written", actual)
            self.assertEqual(actual["RevisionCount"], 2)
            self.assertEqual(actual["deprecated"], expected)
            self.assertGreater(actual["Length"], len(data))

    def test_deprecation_writer_generated_password_copy(self):
        for version in ("1.7", "2.0"):
            data = self.write(version)
            encryption = protected.settings(data)
            self.assertNotIn("/Length", encryption)
            self.assertEqual(encryption["/CF"]["/StdCF"]["/Length"], 32 if version == "2.0" else 16)
            self.accepted(data, ["CryptFilter/Length"] if version == "2.0" else [], "ExampleOwner")

    def test_deprecation_writer_generated_recipient_copy(self):
        pair = recipients.typed_pair(None, 901)
        for modern in (False, True):
            data = self.write_recipients([recipients.recipient(pair, recipients.ALL, full=True)], modern)
            encryption = recipients.settings(data)
            self.assertNotIn("/Length", encryption)
            self.assertEqual(encryption["/CF"]["/DefaultCryptFilter"]["/Length"], 256 if modern else 128)
            with self.credentials(pair):
                self.accepted(data, ["CryptFilterPublicKey/Length"] if modern else [])

    def test_deprecation_writer_mandatory_filter_checks(self):
        data = self.write("2.0")
        original = b"/AuthEvent /DocOpen\n/Length 32"
        self.assertIn(original, data)
        for replacement in (b"/AuthEvent /DocOpen\n/Length 31", b"/AuthEvent /DocOpen\n          "):
            self.assertEqual(len(replacement), len(original))
            ordinary, strict = self.compare(data.replace(original, replacement), "copy", "ExampleOwner")
            # The fault was there before. Only the strict policy asks for a file without any.
            self.assertEqual(ordinary["status"], "written", ordinary)
            self.assertEqual((strict["status"], strict["Length"]), ("InvalidDataException", 0), strict)
            self.assertIn("CryptFilterLength", strict["Message"])

    def test_deprecation_writer_obsolete_encryption_length(self):
        data = access.encrypted(mu.PDF_ENCRYPT_AES_256, mu.PDF_PERM_ACCESSIBILITY, example(b"2.0"))
        self.assertIn("/Length", protected.settings(data))
        ordinary, strict = self.compare(data, "copy", "owner")
        self.assertEqual(ordinary["status"], "written", ordinary)
        self.assertIn("EncryptionStandard/Length", ordinary["deprecated"])
        self.assertEqual((strict["status"], strict["Length"]), ("InvalidDataException", 0))
        self.assertIn("EncryptionStandard/Length", strict["Message"])

    def test_deprecation_writer_generated_properties(self):
        for modern in (False, True):
            self.metadata(modern, dict(title="Document", author="Tester", producer="Writer",
                                       modified="2025-02-01T14:00:00Z"))
            data = (self.out / ("new-%d.pdf" % int(modern))).read_bytes()
            self.accepted(data, [])

    def test_deprecation_writer_image_identifier_ec3(self):
        for modern in (False, True):
            self.audit(captured(modern))
            self.assertEqual(self.report["Outcome"], "NoViolationsDetected")
            found = self.deprecated()
            image = ("XObjectImage", "ID", None)
            self.assertEqual(image in found, modern)
            if modern:
                self.assertEqual((found[image]["FirstObject"], found[image]["Occurrences"]), (11, 2))
                self.assertEqual(found["PageObject", "ID", None]["Occurrences"], 2)
        self.audit(example(b"2.0", b"/Private << /ID (private) /Subtype /Image >>"))
        self.assertFalse(self.deprecated())

    def test_deprecation_writer_legacy_character_collections(self):
        for modern in (False, True):
            for ordering, supplement in ((b"Japan2", 0), (b"Korea1", 2), (b"Japan1", 7), (b"KR", 9)):
                raw = cid.doc(enc=b"/Identity-H", modern=modern, order=ordering, supp=supplement, paint=False,
                              program=fonts.truetype(include_cmap=False), gids=b"/Identity")
                self.audit(raw)
                self.assertEqual(self.report["Outcome"], "NoViolationsDetected")
                retired = modern and ordering in (b"Japan2", b"Korea1")
                self.assertEqual(("CIDSystemInfo", "Ordering", ordering.decode()) in self.deprecated(), retired)
                ordinary, strict = self.compare(raw, "copy")
                self.assertEqual(ordinary["status"], "written", ordinary)
                self.assertEqual(strict["status"], "InvalidDataException" if retired else "written", strict)
        other = cid.doc(enc=b"/Identity-H", modern=True, order=b"Japan2", reg=b"Other", supp=0,
                        paint=False, program=fonts.truetype(include_cmap=False), gids=b"/Identity")
        self.audit(other)
        self.assertNotIn(("CIDSystemInfo", "Ordering", "Japan2"), self.deprecated())

    def test_deprecation_writer_grouped_links(self):
        for modern in (False, True):
            raw = paired(modern, b"Link", b"Link")
            ordinary, strict = self.compare(raw, "copy")
            self.assertEqual(ordinary["status"], "written", ordinary)
            self.assertEqual(strict["status"], "InvalidDataException" if modern else "written", strict)
            if modern:
                self.assertIn("GroupedLinks", strict["Message"])
                self.assertEqual(strict["Length"], 0)

    def test_deprecation_writer_legal_counts(self):
        retired = ["MovieActions", "SoundActions", "ExternalOPIdicts"]
        legal = b"/Legal << /URIActions 0 /JavaScriptActions 0 /MovieActions 0 /SoundActions 0 /ExternalOPIdicts 0 >>"
        for version in (b"1.7", b"2.0"):
            ordinary, strict = self.compare(example(version, legal), "copy")
            self.assertEqual(ordinary["status"], "written", ordinary)
            self.assertCountEqual(ordinary["deprecated"],
                                  ["LegalAttestation/" + key for key in retired] if version == b"2.0" else [])
            self.assertEqual(strict["status"], "InvalidDataException" if version == b"2.0" else "written")
        self.accepted(example(b"2.0", b"/Legal << /URIActions 0 /JavaScriptActions 0 >>"), [])


class TestDeprecationSignatures(OfflineTrust, unittest.TestCase):
    audit = linked.TestLinkedEditions.audit
    deprecated = linked.TestLinkedEditions.deprecated
    compare = policy.TestDeprecationPolicy.compare

    def test_deprecation_writer_field_digest_ec3(self):
        for modern in (False, True):
            for digest in (b"", b"/DigestMethod /SHA256"):
                entries = {5: b"<< /T (approval) /FT /Sig /V 6 0 R /Lock 10 0 R >>", 10: b"<< /Action /All >>"}
                raw = change.initial(self.author, 0, modern=modern, objects=entries,
                                     custom=change.ref(b"FieldMDP", b"/Action /All", digest=digest))
                self.audit(raw)
                self.assertEqual(self.report["Outcome"], "NoViolationsDetected")
                self.assertEqual(("SignatureReferenceFieldMDP", "DigestMethod", None) in self.deprecated(),
                                 modern and bool(digest))

    def test_deprecation_writer_detached_signature_algorithm(self):
        key = rsa.generate_private_key(65537, 2048)
        for modern in (False, True):
            for digest in ("sha1", "sha256"):
                data = algorithms.signed(key, digest, algorithms.DETACHED, modern=modern)
                ordinary, strict = self.compare(data, "copy")
                self.assertEqual(ordinary["status"], "written", ordinary)
                self.assertNotIn("Signature/SubFilter", ordinary["deprecated"])
                if modern and digest == "sha1":
                    self.assertEqual((strict["status"], strict["Length"]), ("InvalidDataException", 0))
                    self.assertIn("DeprecatedSignature", strict["Message"])
                else:
                    self.assertEqual(strict["status"], "written", strict)

    def test_deprecation_writer_subfilter_and_seed_ec3(self):
        key = rsa.generate_private_key(65537, 2048)
        for modern in (False, True):
            for kind in (algorithms.SHA1, algorithms.PKCS1, algorithms.DETACHED):
                data = algorithms.signed(key, "sha1" if kind != algorithms.DETACHED else "sha256", kind, modern=modern)
                self.audit(data)
                expected = modern and kind != algorithms.DETACHED
                self.assertEqual(("Signature", "SubFilter", kind.decode()) in self.deprecated(), expected)
                seed = b"<< /Type /SV /SubFilter [/" + kind + b"] >>"
                self.audit(blank(modern, first=b"/SV 9 0 R", objects={9: seed}))
                self.assertEqual(("ArrayOfSignatureSubFilterNames", "*", kind.decode()) in self.deprecated(), expected)
                self.assertEqual(self.report["Outcome"], "NoViolationsDetected")
