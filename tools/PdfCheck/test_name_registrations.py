"""7.3.7, Annex E and 14.6.1. Synthetic registrations, never sent to any registry."""
import json
import subprocess
import unittest

import test_pdf as core
import test_validation as checks
import test_tagged_reading as tagged
from test_editions import example


class TestNameRegistration(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def audit(self, source, registrations=None, status=0, incomplete=None):
        self.source.write_bytes(source)
        args = []
        if registrations is not None:
            path = self.out / "local.json"
            path.write_bytes(registrations if isinstance(registrations, bytes)
                             else json.dumps(registrations).encode("ascii"))
            args = ["--registered-names", path]
        run = subprocess.run([*core.CHECK, "validate", self.source, *args], capture_output=True, timeout=30)
        self.assertEqual(self.source.read_bytes(), source)
        self.assertEqual(run.returncode, status, run.stderr or run.stdout[-490:])
        if status == 2:
            self.assertFalse(run.stdout)
            self.assertNotIn(b"Confidential", run.stderr)
            return
        self.report = json.loads(run.stdout)
        self.assertEqual(self.report["Completed"], status != 3)
        if status == 3:
            self.assertEqual([row["Code"] for row in self.report["Issues"]], incomplete or ["UnverifiedExtension"])
        self.assertNotIn(b"Confidential", run.stdout)
        return {i["Code"] for i in self.report["PortabilityAdvice"]}

    def counts(self, context="PrivateType"):
        return {r["Basis"]: r["Occurrences"] for r in self.report["NameRegistrationChecks"]
                if r["Context"] == context}

    def test_registration_nested_types_aliases_and_cycles(self):
        for version in (b"1.7", b"2.0"):
            # 6 is an open resource name directory, also referenced by 5.
            # Its Type and Subtype keys are resource names.
            source = example(version, b"/XXData [5 0 R 5 0 R]",
                b"/Resources << /ExtGState 6 0 R >>", {
                    5: b"<< /Type /Page /Again 5 0 R /Back 1 0 R /Alias 6 0 R "
                       b"/Nested [<< /Type /XXPrivate >> [8 0 R] << /Type /pdfa_Entry >>] >>",
                    6: b"<< /Type 7 0 R /Subtype 7 0 R >>", 7: b"<< /Type /ExtGState /ca 1 >>",
                    8: core.stream(b"payload", b"/Type 9 0 R /Subtype /Anything"),
                    9: b"/Confidential#80Type"}, b"/Type gs /Subtype gs " + core.RED)
            self.assertIn("PrivateTypeUnverified", self.audit(source))
            expected = {"Standard": 1, "Private": 1, "PublicListing": 1, "Unverified": 1}
            self.assertEqual(self.counts(), expected)
            self.assertIn("PrivateTypeUnverified", self.audit(source, {"DictionaryTypes": ["Confidential\x80type"]}))
            self.assertNotIn("PrivateTypeUnverified", self.audit(source, {"DictionaryTypes": ["Confidential\x80Type"]}))
            del expected["Unverified"]
            self.assertEqual(self.counts(), {**expected, "CallerName": 1})

    def test_registration_page_piece_arrays_and_invalid_selectors(self):
        for version in (b"1.7", b"2.0"):
            for name, code in ((b"Type", "DictionaryType"), (b"Subtype", "DictionarySubtype")):
                data = example(version, page=b"/Resources << >> /LastModified (D:20250101) "
                    b"/PieceInfo << /pdfa_Editor << /LastModified (D:20250101) /Private [5 0 R] >> >>",
                    extra={5: b"<< /Nested 6 0 R >>", 6: b"<< /" + name + b" 7 0 R >>", 7: b"(Confidential)"})
                self.audit(data, {"DictionaryTypes": ["Confidential"]}, 1)
                issue, = (i for i in self.report["Issues"] if i["Code"] == code)
                self.assertEqual((issue["Clause"], issue["ObjectNumber"], issue["Page"]), ("7.3.7", 6, 1))

    def test_registration_prefix_and_extension_declaration(self):
        for version in (b"1.7", b"2.0"):
            url = b" /URL (https://example.invalid)" if version == b"2.0" else b""
            catalog = b"/Extensions << /Jx#E91 << /BaseVersion /" + version + b" /ExtensionLevel 1" + url + \
                      b" >> >> /Jx#E91_Config << /Type /Jx#E91_Confidential /Child << /Type /Jx#E91:Other >> >>"
            source = example(version, catalog)
            self.assertIn("PrivateTypeUnverified", self.audit(source, status=3))
            self.assertEqual(self.report["ExtensionChecks"][0]["Registration"], "Unverified")
            self.assertEqual(self.counts(), {"Unverified": 2})
            advice = self.audit(source, {"DeveloperPrefixes": ["Jxé1"]}, 3)
            check, = self.report["ExtensionChecks"]
            developer, = self.report["DeveloperNames"]
            self.assertEqual((check["Registration"], developer["Registration"], developer["Declared"]),
                             ("CallerPrefix", "CallerPrefix", True))
            self.assertEqual(self.counts(), {"CallerPrefix": 2} if version == b"2.0" else
                             {"CallerPrefix": 1, "Unverified": 1})
            self.assertEqual("PrivateTypeUnverified" in advice, version == b"1.7")

    def test_registration_legacy_tag_scope_and_document_roles(self):
        both = b"/ConfidentialTag MP /Artifact MP /Qz59_A MP /pdfa_B BMC EMC"
        source = example(catalog=b"/XXData << /Type /ConfidentialTag >>", content=both)
        self.assertIn("MarkedTagName", self.audit(source))
        self.assertEqual(self.counts("LegacyMarkedTag"), {"Standard": 1, "Unverified": 2, "PublicListing": 1})
        values = {"LegacyMarkedTags": ["ConfidentialTag"], "DeveloperPrefixes": ["Qz59"]}
        advice = self.audit(source, values)
        self.assertIn("PrivateTypeUnverified", advice)
        self.assertNotIn("MarkedTagName", advice)
        self.assertEqual(self.counts("LegacyMarkedTag"),
                         {"Standard": 1, "CallerName": 1, "CallerPrefix": 1, "PublicListing": 1})
        advice = self.audit(source, {"DictionaryTypes": ["ConfidentialTag"], "DeveloperPrefixes": ["Qz59"]})
        self.assertIn("MarkedTagName", advice)
        self.assertNotIn("PrivateTypeUnverified", advice)
        self.assertIn("MarkedTagName", self.audit(example(b"2.0", content=both), values))
        self.assertEqual(self.counts("LegacyMarkedTag"), {})
        mapped = tagged.simple(b"/Revision << /MCID 0 >> BDC 1 1 2 2 re f EMC",
                               role=b"Revision", root=b"/RoleMap << /Revision /P >>", modern=False)
        self.audit(mapped, values)
        self.assertEqual(self.counts("LegacyMarkedTag"), {"DocumentRole": 1})

    def test_registration_input_bounds_and_reserved_names(self):
        source = example()
        for value in ({"DictionaryTypes": ["XXConfidential"]}, {"DeveloperPrefixes": ["XX01"]},
                      {"DeveloperPrefixes": ["abcde"]}, {"DictionaryTypes": [""]},
                      {"LegacyMarkedTags": ["Bad\0Tag"]}, {"LegacyMarkedTags": ["Ā"]},
                      {"DictionaryTypes": ["Confidential", "Confidential"]},
                      {"DictionaryTypes": [str(n) for n in range(4097)]},
                      {"DictionaryTypes": ["q" * (1 + 2**20)]}, {"NotAList": []},
                      b'{"DictionaryTypes":[],"DictionaryTypes":["Confidential"]}', b"{}" + b" " * (2**21)):
            with self.subTest(value=str(value)[:45]):
                self.audit(source, value, 2)

    def test_strict_registration_missing_proof_is_distinct_from_denial(self):
        for version in (b"1.7", b"2.0"):
            source = example(version, b"/XXData << /Type /Confidential /Child << /Type /Catalog >> >>")
            strict = {"RequireEvidence": True}
            self.audit(source, strict, 3, ["DictionaryRegistrationUnknown"])
            self.assertEqual(self.counts(), {"Unverified": 1, "Standard": 1})
            self.audit(source, dict(strict, DictionaryTypes=["Confidential"]))
            self.assertEqual(self.counts()["CallerName"], 1)
            self.audit(source, dict(strict, DeniedDictionaryTypes=["Confidential"]), 1)
            self.assertEqual(self.counts()["CallerDenied"], 1)
            self.assertEqual([(i["Clause"],i["Code"]) for i in self.report["Issues"]],
                             [("7.3.7","DictionaryRegistrationDenied")])
            self.audit(source, dict(strict, DeniedDictionaryTypes=["Confidential"],
                                     DictionaryTypes=["Confidential"]), 2)
            self.audit(source, {"DeniedDictionaryTypes":["Confidential", "Confidential"]}, 2)
            self.audit(source, {"DeniedDictionaryTypes":["Confidential\u0100"]}, 2)

    def test_registration_negative_evidence_is_exact_and_role_specific(self):
        name = "pdfa_Confidential"
        content = b"/pdfa_Confidential MP /pdfa_Approved MP /Artifact MP"
        source = example(catalog=b"/XXData << /Type /pdfa_Confidential >>", content=content)
        self.audit(source, {"RequireEvidence": True, "DeniedLegacyMarkedTags":[name]}, 1)
        self.assertEqual(self.counts(), {"PublicListing": 1})
        self.assertEqual(self.counts("LegacyMarkedTag"),
                         {"PublicListing": 1, "CallerDenied": 1, "Standard": 1})
        self.assertEqual([(i["Clause"],i["Code"]) for i in self.report["Issues"]],
                         [("14.6.1","MarkedTagRegistrationDenied")])
        self.audit(source, {"DeniedDictionaryTypes":[name], "LegacyMarkedTags":[name]}, 1)
        self.assertEqual(self.counts("LegacyMarkedTag")["CallerName"], 1)
        self.audit(source, {"DeniedLegacyMarkedTags":[name], "LegacyMarkedTags":[name]}, 2)
        self.audit(example(b"2.0", content=content), {"RequireEvidence": True, "DeniedLegacyMarkedTags":[name]})
        self.assertEqual(self.counts("LegacyMarkedTag"), {})
        self.audit(example(content=b"/Confidential MP"), {"RequireEvidence":True}, 3,
                   ["MarkedTagRegistrationUnknown"])
        self.assertEqual(self.counts("LegacyMarkedTag"), {"Unverified":1})

    def test_strict_registration_never_promotes_local_roles_to_registry_proof(self):
        mapped = tagged.simple(b"/Confidential << /MCID 0 >> BDC 1 1 2 2 re f EMC",
                               role=b"Confidential", root=b"/RoleMap << /Confidential /P >>", modern=False)
        self.audit(mapped, {"RequireEvidence":True}, 3, ["MarkedTagRegistrationUnknown"])
        self.assertEqual(self.counts("LegacyMarkedTag"), {"DocumentRole":1})
        self.audit(mapped, {"RequireEvidence":True, "LegacyMarkedTags":["Confidential"]})
        self.assertEqual(self.counts("LegacyMarkedTag"), {"CallerName":1})
        self.audit(example(catalog=b"/XXData << /Type /XXPrivate >>"), {"RequireEvidence":True}, 3,
                   ["DictionaryRegistrationUnknown"])
        self.assertEqual(self.counts(), {"Private":1})
