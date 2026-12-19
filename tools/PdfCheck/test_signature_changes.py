"""Independent signatures over real incremental saves with transform controls."""
import hashlib
import json
import re
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_pdf_trust as pki
from test_timestamp_policy import OfflineTrust, ON_TIME
from test_signature_algorithms import wrapper, DETACHED, TSA
from test_dss import append

SLOTS = b"0 0000000000 0000000000 0000000000"
GAP = b"<" + b"0"*8192 + b">"
BASE_FIELDS = b"5 0 R 7 0 R 8 0 R"
TX = b"<< /T (qty) /FT /Tx /Parent 7 0 R /V (one) >>"
OTHER = b"<< /T (cost) /FT /Tx /V (two) >>"
PAGE = doc.page(b"/Resources << >>")
BLUE = core.stream(b"0 0 1 rg 0 0 120 90 re f")


def catalog(extra=b"", fields=BASE_FIELDS, permission=b"/DocMDP 6 0 R"):
    form = (b"/AcroForm << /Fields [" + fields + b"] /DA (/Helv 12 Tf 0 g) "
            b"/DR << /Font << /Helv << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> >> ")
    return doc.catalog(form + (b"/Perms << " + permission + b" >> " if permission else b"") + extra)


def signature(refs=b"", timestamp=False):
    role = (b"/Type /DocTimeStamp /SubFilter /ETSI.RFC3161" if timestamp else
            b"/Type /Sig /SubFilter /adbe.pkcs7.detached")
    return (b"<< " + role + b" /Filter /Adobe.PPKLite " + (b"/Reference [" + refs + b"] " if refs else b"") +
            b"/ByteRange [" + SLOTS + b"] /Contents " + GAP + b" >>")


def seal(unsigned, author, timestamp=False):
    before, after = unsigned.rsplit(GAP, 1)
    before = before.replace(SLOTS, b"0 %010d %010d %010d" % (len(before), len(before)+len(GAP), len(after)))
    cms = wrapper(author[1], author[0], before+after, "sha256", TSA if timestamp else DETACHED, time=ON_TIME)
    assert 2*len(cms) < len(GAP)-2
    return before + b"<" + cms.hex().encode().ljust(len(GAP)-2, b"0") + b">" + after


def ref(method, params, *, version=b"1.2", data=b"/Data 1 0 R", digest=b"/DigestMethod /SHA256"):
    return (b"<< /Type /SigRef /TransformMethod /" + method + b" " + data + b" " + digest +
            b" /TransformParams << /Type /TransformParams /V /" + version + b" " + params + b" >> >>")


def initial(author, p=2, *, lock=b"", params=b"", modern=True, usage=b"", custom=None, extra=b"", objects=None):
    references = ref(b"DocMDP", b"/P %d" % p) if p else b""
    if params:
        references += ref(b"FieldMDP", params)
    fields = BASE_FIELDS
    permission = b"/DocMDP 6 0 R" if p else b""
    if usage:
        references = ref(b"UR", usage, version=b"2.2")
        fields = b"7 0 R 8 0 R"
        permission = b"/UR3 6 0 R"
    items = {
        1: catalog(extra, fields, permission),
        5: b"<< /T (author) /FT /Sig /V 6 0 R " + (b"/Lock << " + lock + b" >>" if lock else b"") + b" >>",
        6: signature(custom if custom is not None else references),
        7: b"<< /T (order) /Kids [9 0 R] >>", 8: OTHER, 9: TX}
    if usage:
        items[5] = b"null"
    items.update(objects or {})
    return seal(checks.base(extra=items, v20=modern), author)


def approve(data, signer, *, timestamp=False, lock=b"", refs=b"", extra=b"", field=b"next", previous=BASE_FIELDS):
    number = int(re.findall(rb"/Size (\d+)", data)[-1])
    fields = previous + b" %d 0 R" % number
    entries = {
        1: catalog(extra, fields),
        number: b"<< /FT /Sig /T (" + field + b") /V %d 0 R " % (number+1) + lock + b" >>",
        number+1: signature(refs, timestamp)}
    return seal(append(data, entries), signer, timestamp)


class TestSignedChanges(OfflineTrust, unittest.TestCase):
    validate = checks.TestValidation.validate

    def changes(self, data, status, *kinds):
        self.source.write_bytes(data)
        command = [*core.CHECK, "changes", self.source]
        process = subprocess.run(command, capture_output=True, timeout=30)
        self.assertEqual(process.returncode, {"NotVerified": 3, "Forbidden": 1}.get(status, 0),
                         process.stdout or process.stderr)
        result = json.loads(process.stdout)
        self.assertEqual(result["Status"], status, result)
        self.assertCountEqual([c["Kind"] for c in result["Changes"]], kinds, result)
        self.assertEqual(data, self.source.read_bytes())
        return result

    def test_docmdp_level_and_permanent_history(self):
        for modern in (False, True):
            for level in (1, 2, 3):
                data = initial(self.author, level, modern=modern)
                self.changes(data, "Unchanged")
                filled = append(data, {9: TX.replace(b"one", b"four")})
                report = self.changes(filled, "Forbidden" if level == 1 else "Permitted", "Form.FillIn")
                change, = report["Changes"]
                self.assertEqual(change["Field"], "order.qty")
                self.assertEqual(change["Permitted"], level > 1)
                self.assertEqual(report["Transforms"][0]["PermissionLevel"], level)
                amended = append(data, {4: BLUE})
                restored = append(amended, {4: core.stream(core.RED)})
                report = self.changes(restored, "Forbidden", "Page", "Page")
                self.assertEqual([x["Revision"] for x in report["Changes"]], [2, 3])
        self.validate(restored, "SignatureChangeForbidden")

    def test_docmdp_annotation_create_modify_and_delete(self):
        annotation = b"<< /Type /Annot /Subtype /Text /Rect [2 3 8 9] /P 3 0 R /Contents (note) >>"
        for level in (2, 3):
            data = initial(self.author, level)
            add = append(data, {3: doc.page(b"/Resources << >> /Annots [10 0 R]"), 10: annotation})
            change = append(add, {10: annotation.replace(b"note", b"new")})
            delete = append(change, {3: PAGE})
            self.changes(delete, "Forbidden" if level == 2 else "Permitted",
                         "Annots.Create", "Annots.Modify", "Annots.Delete")
            self.changes(append(data, {3: doc.page(b"/Resources << >> /Rotate 90")}), "Forbidden", "Page")

    def test_fieldmdp_hierarchy_all_include_exclude(self):
        for action, denied in [(b"/All", (True, True)), (b"/Include /Fields [(order)]", (True, False)),
                               (b"/Exclude /Fields [(order)]", (False, True))]:
            params = b"/Action " + action
            data = initial(self.author, 3, params=params, lock=params)
            for (name, obj, value), blocked in zip([("order.qty", 9, TX), ("cost", 8, OTHER)], denied):
                change = append(data, {obj: value.replace(b"/V (", b"/V (new-")})
                report = self.changes(change, "Forbidden" if blocked else "Permitted", "Form.FillIn")
                self.assertEqual(len(report["Transforms"]), 2)
                if blocked:
                    self.assertEqual(report["Changes"][0]["Restrictions"][0]["Method"], "FieldMDP")
                else:
                    self.inspect(data, "--set", name, "updated")
        # A field-only signature restricts only the designated fields.
        data = initial(self.author, 0, params=b"/Action /Include /Fields [(order.qty)]")
        self.changes(append(data, {4: BLUE}), "Permitted", "Page")
        self.changes(append(data, {9: TX.replace(b"one", b"five")}), "Forbidden", "Form.FillIn")

    def test_signed_lock_tightens_subsequent_approvals(self):
        data = initial(self.author, 3)
        params = b"/Action /Include /Fields [(order)]"
        next_save = approve(data, self.author, lock=b"/Lock << " + params + b" /P 2 >>",
                            refs=ref(b"FieldMDP", params))
        self.changes(next_save, "Permitted", "Signature.Modify")
        controls = self.inspect(next_save)["SignatureRestrictions"]
        self.assertEqual(controls["EffectivePermission"], 2)
        qty = append(next_save, {9: TX.replace(b"one", b"four")})
        self.changes(qty, "Forbidden", "Signature.Modify", "Form.FillIn")
        amount = append(next_save, {8: OTHER.replace(b"two", b"five")})
        self.changes(amount, "Permitted", "Signature.Modify", "Form.FillIn")
        blocked = approve(initial(self.author, 1), self.author)
        self.changes(blocked, "Forbidden", "Signature.Modify")

    def test_docmdp_renewal_evidence_exception_by_edition(self):
        for modern in (False, True):
            data = initial(self.author, 1, modern=modern)
            extra = b"/DSS 10 0 R"
            archived = append(data, {1: catalog(extra), 10: b"<< /Type /DSS /Certs [11 0 R] >>",
                                     11: core.stream(self.issuer[0].public_bytes(pki.DER))})
            stamped = approve(archived, self.tsa, timestamp=True, extra=extra)
            self.changes(stamped, "Permitted" if modern else "Forbidden", "DSS", "DocumentTimestamp")
            self.changes(append(archived, {10: b"<< /Type /DSS >>"}), "Forbidden", "DSS", "DSS.Invalid")
        invalid = approve(data, self.tsa, timestamp=True, lock=b"/Rect [0 0 15 10]")
        self.changes(invalid, "Forbidden", "Form.Add")

    def test_docmdp_page_template_spawn_and_parent_controls(self):
        entries = b"/Names << /Templates << /Names [(letter) 10 0 R] >> >>"
        template = b"<< /Type /Template /Resources << >> /Contents 4 0 R >>"
        pages = core.PAGES.replace(b"[3 0 R]", b"[3 0 R 11 0 R]").replace(b"/Count 1", b"/Count 2")
        for p in (1, 2):
            data = initial(self.author, p, extra=entries, objects={10: template})
            self.changes(append(data, {2: pages, 11: PAGE}), "Permitted" if p == 2 else "Forbidden",
                         "Form.SpawnTemplate")
            self.changes(append(data, {2: pages, 11: doc.page(b"/Resources << >> /Rotate 90")}),
                         "Forbidden", "Page.Add")
            self.changes(append(data, {2: core.PAGES.replace(b"120", b"122")}), "Forbidden", "PageTree")

    def test_docmdp_detect_removed_replaced_and_unreferenced(self):
        data = initial(self.author, 1)
        stripped = append(data, {1: catalog(fields=b"7 0 R 8 0 R", permission=b"")})
        self.changes(stripped, "Forbidden", "Document", "Signature.Removed", "Form.Delete")
        self.validate(stripped, "SignatureChangeForbidden", "SignatureRemoved")
        missing = append(data, {1: catalog(permission=b"")})
        self.changes(missing, "Forbidden", "Document")
        self.changes(append(data, {10: b"(hidden)"}), "Forbidden", "Unreferenced")
        self.changes(append(data, {4: core.stream(core.RED)}), "Unchanged")
        self.changes(data.replace(core.RED, core.RED.replace(b"1 0 0", b"0 1 0")), "NotVerified")

    def test_docmdp_shared_appearance_does_not_authorize_page_edits(self):
        widget = OTHER[:-2] + b" /Type /Annot /Subtype /Widget /Rect [2 3 8 9] /P 3 0 R /AP << /N 4 0 R >> >>"
        data = initial(self.author, 3, objects={8: widget, 3: doc.page(b"/Resources << >> /Annots [8 0 R]")})
        self.changes(append(data, {4: BLUE}), "Forbidden", "Page", "Form.Appearance")
        self.changes(append(data, {4: BLUE, 8: widget.replace(b"two", b"three")}),
                     "Forbidden", "Page", "Form.FillIn")
        self.changes(append(data, {8: widget.replace(b"two", b"three")}), "Permitted", "Form.FillIn")
        self.changes(append(data, {8: widget.replace(b"2 3 8 9", b"2 3 90 90")}), "Forbidden", "Form.Structure")

    def test_signature_transform_diagnostics_and_field_lock_agreement(self):
        for method, params, expected in [
            (b"DocMDP", b"/P 0", "SignaturePermission"), (b"FieldMDP", b"/Action /Include", "FieldMDPFields"),
            (b"FieldMDP", b"/Action /Never", "FieldMDPAction"), (b"MadeUp", b"", "TransformMethod")]:
            self.validate(initial(self.author, custom=ref(method, params)), expected)
        # EC3 #117 corrects table 256. Omitting the obsolete reference digest is valid.
        self.validate(initial(self.author, custom=ref(b"DocMDP", b"", digest=b"")))
        self.validate(initial(self.author, custom=ref(b"DocMDP", b"", version=b"2.3")), "TransformVersion")
        self.validate(initial(self.author, custom=ref(b"FieldMDP", b"/Action /All", data=b"")), "FieldMDPData")
        self.validate(initial(self.author, params=b"/Action /All", lock=b"/Action /Exclude /Fields [(order)]"),
                      "FieldMDPLock")
        self.validate(initial(self.author, custom=ref(b"DocMDP", b"")*2), "CertificationOrder")
        self.validate(initial(self.author, objects={1: catalog(fields=b"7 0 R 8 0 R")}), "CertificationField")
        self.validate(initial(self.author, usage=b"/Form [/Forbidden]"), "UsageRightsNames")
        self.validate(initial(self.author, usage=b"/P /true"), "UsageRightsParameters")

    def test_usage_rights_transform_local_scope(self):
        data = initial(self.author, usage=b"/Form [/FillIn] /P true")
        control, = self.inspect(data)["SignatureRestrictions"]["Transforms"]
        self.assertFalse(control["Enforced"])
        self.assertEqual(control["UsageRights"], ["Form.FillIn"])
        self.changes(append(data, {8: OTHER.replace(b"two", b"four")}), "Permitted", "Form.FillIn")
        self.changes(append(data, {4: BLUE}), "Forbidden", "Page")
        data = initial(self.author, usage=b"/Annots [/Copy /Create] /P true")
        self.assertIn("Document.FullSave", self.inspect(data)["SignatureRestrictions"]["Transforms"][0]["UsageRights"])
        self.changes(append(data, {8: OTHER.replace(b"two", b"four")}), "Forbidden", "Form.FillIn")
        data = initial(self.author, usage=b"/Form [/FillIn] /P false")
        self.changes(append(data, {4: BLUE}), "Permitted", "Page")

    def test_usage_rights_require_explicit_authority_and_valid_history(self):
        data = initial(self.author, usage=b"/Form [/FillIn] /P true")
        pin = hashlib.sha256(self.author[0].public_bytes(pki.DER)).hexdigest()
        option = "--usage-rights-signer"
        self.assertEqual(self.trust(data, crls=self.lists)["RecognizedUsageRights"], [])
        self.assertEqual(self.trust(data, option, "aa"*32, crls=self.lists)["RecognizedUsageRights"], [])
        self.assertEqual(self.trust(data, option, pin)["RecognizedUsageRights"], [])
        self.trust(data, option, "aa", crls=self.lists, code=2)
        filled = append(data, {8: OTHER.replace(b"two", b"four")})
        forbidden = append(filled, {4: BLUE})
        for item, rights in ((data, ["Form.FillIn"]), (filled, ["Form.FillIn"]), (forbidden, [])):
            row = self.trust(item, option, pin, crls=self.lists)
            self.assertEqual(row["RecognizedUsageRights"], rights)
            self.assertEqual(row["Signature"]["Integrity"], "Match")

    def test_signature_edit_guards_survive_removal(self):
        for level, allowed in ((1, []), (2, ["cost"])):
            params = b"/Action /Include /Fields [(order)]"
            data = initial(self.author, level, params=params, lock=params)
            stripped = append(data, {1: catalog(fields=b"7 0 R 8 0 R", permission=b"")})
            for item in (data, stripped):
                row = self.inspect(item)
                self.assertEqual(row["EditableFields"], allowed)
                self.assertEqual(row["SignatureRestrictions"]["EffectivePermission"], level)
                self.assertEqual(len(row["SignatureRestrictions"]["Transforms"]), 2)
                if allowed:
                    self.inspect(item, "--set", "cost", "new")

    def test_docmdp_detection_without_edit_enforcement(self):
        data = initial(self.author, p=0, custom=ref(b"DocMDP", b"/P 1"))
        item = self.inspect(data)
        self.assertIsNone(item["SignatureRestrictions"]["EffectivePermission"])
        self.assertIn("cost", item["EditableFields"])
        self.changes(append(data, {4: BLUE}), "Forbidden", "Page")
        modified = append(initial(self.author, 1), {1: catalog().replace(b"/Fields", b"/NeedAppearances true /Fields")})
        self.changes(modified, "Forbidden", "Metadata")
        reordered = append(initial(self.author, 2), {1: catalog(fields=b"5 0 R 8 0 R 7 0 R")})
        self.changes(reordered, "Forbidden", "Form.Order")

    def test_signed_legal_attestation_counts_and_author_text(self):
        record = (b"/Legal << /URIActions 1 /Annotations 1 /DevDepGS_HT 1 /DevDepGS_OP 1 "
                  b"/NonEmbeddedFonts 1 /OptionalContent false /Attestation (A reference) >>")
        resources = b"/Resources << /ExtGState << /Ink << /HT /Default /OP true >> >> >> /Annots [10 0 R]"
        ann = b"<< /Type /Annot /Subtype /Link /Rect [1 2 3 4] /A << /S /URI /URI (https://example.invalid/) >> >>"
        for modern in (False, True):
            data = initial(self.author, 2, extra=record, objects={3: doc.page(resources), 10: ann}, modern=modern)
            row = self.inspect(data)["LegalAttestation"]
            self.assertEqual(row["Text"], "A reference")
            self.assertEqual(row["Differences"], [])
            self.assertEqual(row["Observed"]["URIActions"], 1)
            updated = append(data, {1: catalog(record.replace(b"URIActions 1", b"URIActions 0"))})
            self.assertIn("URIActions", self.inspect(updated)["LegalAttestation"]["Differences"])
            self.changes(updated, "Forbidden", "Document")
        for value, code in [(b"/Annotations -1", "LegalCount"), (b"/URIActions 0.1", "LegalCount"),
                            (b"/OptionalContent 1", "LegalOptionalContent"), (b"/Attestation true", "LegalText")]:
            self.validate(initial(self.author, extra=b"/Legal << " + value + b" >>"), code)
        self.validate(initial(self.author, extra=b"/Legal (wrong)"), "LegalDictionary")
