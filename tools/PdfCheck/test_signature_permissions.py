"""Independent permissions, ordinary edits and signature-field changes."""
import hashlib
import unittest

import test_pdf_trust as pki
import test_pades as profile
import test_signature_changes as change
from test_signature_writing import ProviderFixtures, blank


class TestPermissionHandlers(ProviderFixtures, unittest.TestCase):
    issues = profile.TestPades.issues

    def test_permissions_exactly_one_docmdp_in_reference_array(self):
        for modern in [False, True]:
            lock = b"<< /Type /SigFieldLock /Action /Include /Fields [(cost)] >>"
            original = blank(modern, first=b"/Lock 9 0 R", objects={9: lock})
            signed = self.sign(original, CertificationLevel=2)
            self.validate(signed)
            items = self.inspect(signed)
            rules = items["SignatureRestrictions"]["Transforms"]
            self.assertCountEqual([row["Method"] for row in rules], ["DocMDP", "FieldMDP"])
            self.assertNotIn("cost", items["EditableFields"])
            one = change.ref(b"DocMDP", b"/P 2")
            fields = change.ref(b"FieldMDP", b"/Action /All")
            for malformed in [b"", fields, one+one, one+fields+one]:
                data = change.initial(self.author, custom=malformed, modern=modern)
                self.validate(data, "DocMDPReference")
                self.assertEqual(self.inspect(data)["EditableFields"], [])

    def permission_file(self, entries, modern, handler=b""):
        fields = b"7 0 R 8 0 R 10 0 R"
        catalog = change.catalog(fields=fields, permission=b"/UR3 6 0 R " + handler)
        catalog = catalog.replace(b"/Fields [", b"/SigFlags 3 /Fields [")
        return change.initial(self.author, modern=modern, usage=entries,
                              objects={1:catalog, 10:b"<< /FT /Sig /T (receipt) >>"})

    def test_permissions_restrict_fill_and_sign_independently(self):
        for modern in [False, True]:
            sign = self.permission_file(b"/Signature [/Modify] /P true", modern)
            self.assertEqual(self.inspect(sign)["EditableFields"], [])
            signed = self.sign(sign, field="receipt")
            self.changes(signed, "Permitted", "Signature.Modify")
            fill = self.permission_file(b"/Form [/FillIn] /P true", modern)
            self.assertCountEqual(self.inspect(fill)["EditableFields"], ["order.qty", "cost"])
            self.sign(fill, field="receipt", reject="UnauthorizedAccessException")
            self.assertFalse(self.called)
            unrestricted = self.permission_file(b"/Signature [/Modify] /P false", modern)
            self.assertIn("cost", self.inspect(unrestricted)["EditableFields"])

    def test_permissions_unknown_handler_cannot_authorize(self):
        pin = hashlib.sha256(self.author[0].public_bytes(pki.DER)).hexdigest()
        for modern in [False, True]:
            grant = b"/Document [/FullSave] /Form [/FillIn] /Signature [/Modify]"
            unresolved = self.permission_file(grant, modern, b"/TEST_Extra << /P true >>")
            self.assertEqual(self.issues(unresolved)["PermissionHandlerUnavailable"], "Limitation")
            self.assertEqual(self.inspect(unresolved)["EditableFields"], [])
            row = self.trust(unresolved, "--usage-rights-signer", pin, crls=self.lists)
            self.assertEqual(row["Chain"], "Valid")
            self.assertIsNone(row["UsagePermission"])
            self.sign(unresolved, field="receipt", reject="UnauthorizedAccessException")
            self.assertFalse(self.called)
            empty = self.permission_file(grant, modern, b"/TEST_Extra null")
            self.validate(empty)
            self.assertIn("cost", self.inspect(empty)["EditableFields"])
