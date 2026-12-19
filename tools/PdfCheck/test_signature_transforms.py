"""Edition-specific modification rules and explicitly trusted usage rights."""
import hashlib
import unittest

import test_pdf as core
import test_pdf_trust as pki
import test_signature_changes as change
import test_validation as checks
from test_timestamp_policy import OfflineTrust


class TestSignatureTransforms(OfflineTrust, unittest.TestCase):
    validate = checks.TestValidation.validate
    changes = change.TestSignedChanges.changes

    def test_docmdp_permission_type_and_default(self):
        for modern in (False, True):
            data = change.initial(self.author, custom=change.ref(b"DocMDP", b""), modern=modern)
            self.validate(data)
            self.assertEqual(self.inspect(data)["SignatureRestrictions"]["EffectivePermission"], 2)
            typed = change.initial(self.author, custom=change.ref(b"DocMDP", b"/P 2.0"), modern=modern)
            if modern:
                self.validate(typed, "SignaturePermission")
            else:
                self.validate(typed)
        self.validate(change.initial(self.author, custom=change.ref(b"DocMDP", b"/P 4")), "SignaturePermission")

    def test_fieldmdp_names_and_independent_parameters(self):
        self.validate(change.initial(self.author, params=b"/Action /Include /Fields [(order.qty)]"))
        for name in (b"qty", b".order", b"order..qty", b"order."):
            params = b"/Action /Include /Fields [(" + name + b")]"
            self.validate(change.initial(self.author, params=params), "FieldMDPName")
        ref = (b"<< /Type /SigRef /TransformMethod /FieldMDP /Data 1 0 R"
               b" /TransformParams 10 0 R /DigestMethod /SHA256 >>")
        same = {5: b"<< /T (approval) /FT /Sig /V 6 0 R /Lock 10 0 R >>",
                10: b"<< /Action /All /V /1.2 >>"}
        for modern in (False, True):
            self.validate(change.initial(self.author, 0, modern=modern, objects=same, custom=ref),
                          "FieldMDPParameters")
            separate = same.copy()
            separate[10] = b"<< /Action /All >>"
            self.validate(change.initial(self.author, 0, modern=modern, objects=separate,
                                         custom=change.ref(b"FieldMDP", b"/Action /All")))

    def test_docmdp_renewal_only_and_mixed_revisions(self):
        certified = change.initial(self.author, 2)
        archive = {1: change.catalog(b"/DSS 10 0 R"), 10: b"<< /Type /DSS /Certs [11 0 R] >>",
                   11: core.stream(self.issuer[0].public_bytes(pki.DER))}
        fill = {9: change.TX.replace(b"one", b"four")}
        separate = change.append(change.append(certified, archive), fill)
        self.changes(separate, "Permitted", "DSS", "Form.FillIn")
        combined = change.append(certified, {**archive, **fill})
        report = self.changes(combined, "Forbidden", "DSS", "Form.FillIn")
        self.assertEqual([x["Kind"] for x in report["Changes"] if not x["Permitted"]], ["DSS"])
        self.validate(combined, "SignatureChangeForbidden")

    def test_docmdp_renewal_under_signed_lock(self):
        params = b"/Action /Include /Fields [(order)]"
        controls = {5: b"<< /T (approval) /FT /Sig /V 6 0 R /Lock 10 0 R >>",
                    10: b"<< /Type /SigFieldLock " + params + b" /P 1 >>"}
        signed = change.initial(self.author, 3, params=params, objects=controls)
        self.assertEqual(self.inspect(signed)["SignatureRestrictions"]["EffectivePermission"], 1)
        renewal = {1: change.catalog(b"/DSS 11 0 R", fields=change.BASE_FIELDS + b" 13 0 R"),
                   11: b"<< /Type /DSS /Certs [12 0 R] >>", 12: core.stream(self.issuer[0].public_bytes(pki.DER)),
                   13: b"<< /FT /Sig /T (clock) /V 14 0 R >>", 14: change.signature(timestamp=True)}
        archived = change.seal(change.append(signed, renewal), self.tsa, timestamp=True)
        self.changes(archived, "Permitted", "DSS", "DocumentTimestamp")
        self.validate(archived)
        ordinary = change.append(archived, {8: change.OTHER.replace(b"two", b"four")})
        self.changes(ordinary, "Forbidden", "DSS", "DocumentTimestamp", "Form.FillIn")

    def test_usage_rights_legacy_permission_key_and_handler(self):
        old = {1: change.catalog(fields=b"7 0 R 8 0 R", permission=b"/UR 6 0 R")}
        operations = b"/Form [/Online /BarcodePlaintext] /Annots [/Online /SummaryView]"
        self.validate(change.initial(self.author, modern=False, usage=operations))
        self.validate(change.initial(self.author, modern=False, usage=operations, objects=old), "UsageRightsKey")
        grant = change.ref(b"UR", b"/Form [/FillIn]", version=b"2.2")
        invalid = {6: change.signature(grant).replace(b"/Filter /Adobe.PPKLite", b"")}
        document = change.initial(self.author, usage=b"/Form [/FillIn]", objects=invalid)
        self.validate(document, "UsageRightsSignature", "SignatureFilter")
        self.assertIsNone(self.grant(document)["UsagePermission"])

    def grant(self, data):
        pin = hashlib.sha256(self.author[0].public_bytes(pki.DER)).hexdigest()
        return self.trust(data, "--usage-rights-signer", pin, crls=self.lists)

    def test_usage_rights_save_scope_and_unknown_version(self):
        for modern, entries, save, signing in (
            (True, b"/Form [/FillIn] /P true", False, False),
            (False, b"/Form [/FillIn] /P true", True, True),
            (False, b"/Form [/FillIn] /P false", False, False),
            (True, b"/Annots [/Import]", True, True),
            (True, b"/Document [/FullSave] /Form [/Export]", True, True),
            (True, b"/Signature [/Modify]", False, True),
            (False, b"/Signature [/Modify] /P true", False, True)):
            source = change.initial(self.author, usage=entries, modern=modern)
            row = self.grant(source)["UsagePermission"]
            self.assertEqual((row["MaySave"], row["MaySaveWhileSigning"]), (save, signing))
            self.assertEqual(row["RestrictToGrants"], b"/P true" in entries)
        bad = change.initial(self.author, usage=b"/Form [/FillIn]",
                             custom=change.ref(b"UR", b"/Form [/FillIn]", version=b"4.2"))
        self.validate(bad, "TransformVersion")
        self.assertIsNone(self.grant(bad)["UsagePermission"])
        self.assertEqual(self.grant(bad)["RecognizedUsageRights"], [])


if __name__ == "__main__":
    unittest.main()
