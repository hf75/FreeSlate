"""ISO 32000-1/-2 7.3.7, Annex E and the legacy 14.6.1 registration obligation."""
import hashlib
import json
from pathlib import Path
import struct
import subprocess
import unittest

import test_pdf as core
import test_document as doc
from test_editions import example
import test_file_syntax as syntax
import test_name_registrations as registrations
from test_program_calls import pattern
from test_program_resources import form
from test_revisions import update
import test_tagged_reading as tagged

EDITIONS = (b"1.7", b"2.0")
INDEX = Path(__file__).resolve().parents[2] / "catalog/format/pdf/developer-prefixes.json"


def assign(number, usage, *path):
    return {"ObjectNumber": number, "Usage": usage, "Path": list(path)}


def bind(data, *assignments, **options):
    return dict(options, SourceSha256=hashlib.sha256(data).hexdigest(),
                DictionaryRoles=assignments)


def escaped(name):
    return b"/" + b"".join(b"#%02X" % byte for byte in name.encode("latin-1"))


def unreadable_member(encoding, linked=False):
    # 7 depends on a malformed or unsupported object stream. 6 is an
    # independent readable dictionary with its own registration decision.
    stream = core.stream(b"7 0 << /Type /First >>", b"/Type /ObjStm /N 1 /First 4 /Filter /" + encoding)
    catalog = doc.catalog(b"/XXBroken 7 0 R") if linked else core.CATALOG
    data, offsets = core.objects({1: catalog, 2: core.PAGES, 3: doc.page(b"/Resources << >>"),
                                 4: core.stream(core.RED), 5: stream, 6: b"<< /Type /Confidential >>"})
    offsets[8] = len(data)
    rows = [(0, 0, 65535), *((1, offsets[i], 0) for i in range(1, 7)), (2, 5, 0), (1, offsets[8], 0)]
    table = b"".join(struct.pack(">BIH", *row) for row in rows)
    data += b"8 0 obj\n" + core.stream(table, b"/Type /XRef /Size 9 /Root 1 0 R /W [1 4 2]")
    return bytes(data + b"\nendobj\nstartxref\n%d\n%%%%EOF\n" % offsets[8])


class TestRegistrationClosure(unittest.TestCase):
    setUp = core.TestImport.setUp
    audit = registrations.TestNameRegistration.audit
    counts = registrations.TestNameRegistration.counts

    def test_registration_standard_key_contexts(self):
        labels = ["MarkInfo", "ViewerPreferences", "ParentTree"]
        strict = {"RequireExactNames": True, "InspectAllTypes": True, "DeniedDictionaryTypes": labels}
        for modern in (False, True):
            for indirect in (False, True):
                mark = b"<< /Ty#70e /Mark#49nfo /Marked true >>"
                view = b"<< /Type /ViewerPreferences /HideMenubar true >>"
                selector = 11 if indirect else 8
                tree = b"<< /Type %d 0 R /Nums [0 [7 0 R]] >>" % selector
                more = {selector: b"/Parent#54ree"}
                if indirect:
                    more.update({8: mark, 9: view, 10: tree})
                    mark, view, tree = b"8 0 R", b"9 0 R", b"10 0 R"
                more[1] = doc.catalog(b"/StructTreeRoot 5 0 R /Lang (en) /Mark#49nfo " + mark +
                                      b" /ViewerPreferenc#65s " + view)
                more[5] = b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree " + tree + b" >>"
                data = tagged.simple(modern=modern, more=more)
                self.audit(data, strict)
                self.assertEqual(self.counts("TypeCandidate"), {"StandardKey": 3})
                self.assertFalse(self.counts())

    def test_registration_standard_key_identity_and_maps(self):
        strict = {"RequireExactNames": True, "InspectAllTypes": True}
        for version in EDITIONS:
            for other in (b"/Page", b"/ViewerPreferences", b"/markInfo", b"/Confidential", b"1"):
                data = example(version, b"/MarkInfo << /Type " + other + b" /Marked false >>")
                self.audit(data, strict, 3, ["DictionaryRoleUnknown"])
                self.assertEqual(self.counts("TypeCandidate"), {"UnknownRole": 1})
            data = example(version, b"/MarkInfo 5 0 R /ViewerPreferences 5 0 R",
                           extra={5: b"<< /Type /MarkInfo /Marked false >>"})
            self.audit(data, strict, 3, ["DictionaryRoleConflict"])
            self.assertEqual(self.counts("TypeCandidate"), {"AmbiguousRole": 1})
            data = example(version, b"/MarkInfo 5 0 R",
                           page=b"/Resources << /ExtGState << /Type 6 0 R >> >>",
                           extra={5: b"<< /Type /MarkInfo /Marked false >>", 6: b"<< /Type /ExtGState >>"},
                           content=b"/Type gs")
            self.audit(data, bind(data, assign(5, "TypeSelector"), **strict))
            self.assertEqual(self.counts("TypeCandidate"), {"StandardKey": 1})
            self.audit(data, bind(data, assign(5, "NameMap"), **strict), 3, ["DictionaryRoleConflict"])
            self.audit(data, bind(data, assign(3, "NameMap", "Resources", "ExtGState"), **strict))
            self.assertEqual(self.counts("TypeCandidate"), {"StandardKey": 1})

    def test_registration_standard_key_is_not_global(self):
        strict = {"RequireExactNames": True, "InspectAllTypes": True}
        for version in EDITIONS:
            data = example(version, b"/XXData [<< /Type /MarkInfo >> << /Type /ViewerPreferences >>]",
                           extra={5: b"<< /Type /ParentTree /Nums [] >>"})
            self.audit(data, strict, 3, ["DictionaryRegistrationUnknown", "DictionaryRoleUnknown"])
            self.assertEqual(self.counts(), {"Unverified": 2})
            self.assertEqual(self.counts("TypeCandidate"), {"UnknownRole": 1})
            root = b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree 8 0 R >>"
            tree = b"<< /Type /ParentTree /Kids [9 0 R] >>"
            child = b"<< /Type /ParentTree /Limits [0 0] /Nums [0 [7 0 R]] >>"
            data = tagged.simple(modern=version==b"2.0", more={5: root, 8: tree, 9: child})
            self.audit(data, strict, 3, ["DictionaryRoleUnknown"])
            self.assertEqual(self.report["Issues"][0]["ObjectNumber"], 9)
            self.assertEqual(self.counts("TypeCandidate"), {"StandardKey": 1, "UnknownRole": 1})

    def test_registration_legacy_clipping_tags(self):
        # Part 1, 14.6.3 names the outer sequence and individual clipped
        # lines. The illustrative ClippedText label has no such definition.
        body = b"/Clip BMC /P#67f BMC EMC EMC /Pgf MP"
        strict = {"RequireExactNames": True, "DeniedLegacyMarkedTags": ["Clip", "Pgf"]}
        self.audit(example(content=body), strict)
        self.assertEqual(self.counts("LegacyMarkedTag"), {"Standard": 3})
        self.audit(example(content=body + b" /ClippedText MP /pgf MP"), strict, 3,
                   ["MarkedTagRegistrationUnknown"])
        self.assertEqual(self.counts("LegacyMarkedTag"), {"Standard": 3, "Unverified": 2})
        advice = self.audit(example(b"2.0", content=body), strict)
        self.assertIn("MarkedTagName", advice)
        self.assertEqual(self.counts("LegacyMarkedTag"), {})

    def test_registration_observed_legacy_labels_are_not_proof(self):
        body = b"/PlacedGraphic BMC EMC /TouchUp_TextEdit MP /PlacedPDF << >> DP"
        strict = {"RequireExactNames": True, "InspectAllTypes": True}
        self.audit(example(content=body), strict, 3, ["MarkedTagRegistrationUnknown"])
        self.assertEqual(self.counts("LegacyMarkedTag"), {"Unverified": 3})
        for label in (b"Title", b"Subtitle"):
            data = tagged.simple(b"/" + label + b" << /MCID 0 >> BDC 1 1 2 2 re f EMC",
                                 role=label, root=b"/RoleMap << /" + label + b" /P >>", modern=False)
            self.audit(data, strict, 3, ["MarkedTagRegistrationUnknown"])
            self.assertEqual(self.counts("LegacyMarkedTag"), {"DocumentRole": 1})

    def test_registration_public_prefixes_in_types_and_all_mark_operators(self):
        prefixes = json.loads(INDEX.read_bytes())["prefixes"]
        self.assertEqual(len(prefixes), len(set(prefixes)))
        self.assertGreater(len(prefixes), 100)
        for version in EDITIONS:
            separator = "_" if version == b"1.7" else ":"
            names = [p + separator + "Test" for p in prefixes]
            catalog = b"/XXData [" + b" ".join(b"<< /Type " + escaped(n) + b" >>" for n in names) + b"]"
            body = b" ".join(escaped(n) + op for n in names
                             for op in (b" MP", b" << >> DP", b" BMC EMC", b" << >> BDC EMC"))
            data = example(version, catalog, content=body)
            self.audit(data, {"RequireEvidence": True})
            self.assertEqual(self.counts(), {"PublicListing": len(names)})
            self.assertEqual(self.counts("LegacyMarkedTag"),
                             {"PublicListing": len(names)*4} if version == b"1.7" else {})
            self.audit(data, {"RequireExactNames": True, "DictionaryTypes": names,
                              "LegacyMarkedTags": names, "InspectAllTypes": True})
            self.assertEqual(self.counts(), {"CallerName": len(names)})
            self.assertEqual(self.counts("LegacyMarkedTag"),
                             {"CallerName": len(names)*4} if version == b"1.7" else {})

    def test_registration_unclassified_owner_needs_a_role(self):
        for version in EDITIONS:
            data = example(version, b"/Older#2FKey [<< /Type /Confidential >> << /Type /Confidential >>]")
            denied = {"DeniedDictionaryTypes": ["Confidential"], "RequireExactNames": True}
            # Legacy behavior remains available for an application with a
            # complete set of PrivateDataKeys and no generic discovery.
            self.audit(data, denied)
            self.assertEqual(self.counts(), {})
            self.audit(data, dict(denied, InspectAllTypes=True), 3, ["DictionaryRoleUnknown"])
            self.assertEqual(self.counts("TypeCandidate"), {"UnknownRole": 2})
            self.assertEqual(self.report["Issues"][0]["ObjectNumber"], 1)
            first = assign(1, "NameMap", "Older/Key", "0")
            second = assign(1, "TypeSelector", "Older/Key", "1")
            self.audit(data, bind(data, first, second, **denied), 1)
            self.assertEqual(self.counts(), {"CallerDenied": 1})
            self.assertEqual(self.counts("TypeCandidate"), {"NameMap": 1})
            self.assertEqual([x["Code"] for x in self.report["Issues"]], ["DictionaryRegistrationDenied"])
            self.audit(data, bind(data, first, second, RequireExactNames=True, DictionaryTypes=["Confidential"]))
            self.assertEqual(self.counts(), {"CallerName": 1})

    def test_registration_unlinked_containers_and_edges(self):
        for version in EDITIONS:
            data = example(version, b"/Older 5 0 R /Again 5 0 R", extra={
                5: b"<< /Payload [ << /Type 6 0 R >> ] /Loop 5 0 R >>",
                6: b"/Confidential#23x",
                7: core.stream(b"/Type /Ignored", b"/Type /Confidential#23x"),
                8: b"[ << /Type null >> << /Type /Confidential#23x >> ]",
                9: b"<< /Type /PageName /Subtype 12 >>"})
            strict = {"InspectAllTypes": True, "RequireExactNames": True}
            self.audit(data, strict, 3, ["DictionaryRoleUnknown"]*4)
            self.assertCountEqual([row["ObjectNumber"] for row in self.report["Issues"]], [5, 7, 8, 9])
            self.assertEqual(self.counts("TypeCandidate"), {"UnknownRole": 4})
            assigned = [assign(5, "TypeSelector", "Payload", "0"), assign(7, "TypeSelector"),
                        assign(8, "TypeSelector", "1"), assign(9, "NameMap")]
            self.audit(data, bind(data, *assigned, DictionaryTypes=["Confidential#x"], **strict))
            self.assertEqual(self.counts(), {"CallerName": 3})
            self.assertEqual(self.counts("TypeCandidate"), {"NameMap": 1})
            self.audit(data, bind(data, *assigned, DeniedDictionaryTypes=["Confidential#x"], **strict), 1)
            self.assertEqual(self.counts(), {"CallerDenied": 3})
            self.assertCountEqual([row["ObjectNumber"] for row in self.report["Issues"]], [5, 7, 8])

    def test_registration_current_object_identity(self):
        deny = {"RequireExactNames": True, "DeniedDictionaryTypes": ["Confidential"]}
        for modern in (False, True):
            # Object 7 is in an object stream. The record for 8 was freed
            # and the page has no reference to either member.
            value = b"<< /Type /Confidential >> "
            packed = syntax.packed(modern, prefix=b"7 0 8 %d " % len(value),
                                   values=value+b"90", stale=True)
            self.audit(packed, bind(packed, assign(7, "TypeSelector"), **deny), 1)
            self.assertEqual(self.counts(), {"CallerDenied": 1})
            self.assertEqual(self.report["Issues"][0]["ObjectNumber"], 7)
            self.audit(packed, bind(packed, assign(8, "TypeSelector")), 3,
                       ["DictionaryRoleUnavailable", "DictionaryRoleUnknown"])
        data = example(extra={5: b"6 0 R", 6: b"<< /Type /Confidential >>"})
        self.audit(data, dict(deny, InspectAllTypes=True), 3, ["DictionaryRoleUnknown"])
        self.assertEqual(self.counts("TypeCandidate"), {"UnknownRole": 1})
        self.assertEqual(self.report["Issues"][0]["ObjectNumber"], 6)
        old = bind(data, assign(6, "TypeSelector"), **deny)
        self.audit(data, old, 1)
        revised = update(data, 6, b"<< /Type /Catalog >>", size=7)
        self.audit(revised, old, 3, ["RegistrationSourceMismatch"])
        self.audit(revised, bind(revised, assign(6, "TypeSelector"), **deny))
        self.assertEqual(self.counts(), {"Standard": 1})

    def test_registration_tags_in_unused_and_detached_programs(self):
        for linked in (False, True):
            resources = (b"/Resources << /XObject << /F 5 0 R >> /Pattern << /P 6 0 R >> >>"
                         if linked else b"/Resources << >>")
            data = example(page=resources, content=b"% /Confidential MP\n",
                           extra={5: form(b"/Confidential MP"), 6: pattern(b"/Confidential BMC EMC")})
            self.audit(data, bind(data, RequireEvidence=True, DeniedLegacyMarkedTags=["Confidential"]), 1)
            self.assertEqual(self.counts("LegacyMarkedTag"), {"CallerDenied": 2})
            self.assertCountEqual([(e["Clause"],e["ObjectNumber"]) for e in self.report["Issues"]],
                                  [("14.6.1", 5), ("14.6.1", 6)])
            self.audit(data, bind(data, RequireExactNames=True, LegacyMarkedTags=["Confidential"]))
            self.assertEqual(self.counts("LegacyMarkedTag"), {"CallerName": 2})

    def test_registration_missing_object_stream_is_incomplete(self):
        for encoding, linked in ((b"FlateDecode", False), (b"Unknown", False), (b"FlateDecode", True)):
            data = unreadable_member(encoding, linked)
            self.source.write_bytes(data)
            roles = (assign(7, "TypeSelector"), assign(6, "TypeSelector"))
            evidence = bind(data, *roles, RequireExactNames=True, DeniedDictionaryTypes=["Confidential"])
            path = self.out / "local.json"
            path.write_text(json.dumps(evidence), encoding="ascii")
            run = subprocess.run([*core.CHECK, "validate", self.source, "--registered-names", path],
                                 capture_output=True, timeout=60)
            self.assertEqual(self.source.read_bytes(), data)
            self.assertEqual(run.returncode, 1)
            self.assertNotIn(b"Confidential", run.stdout + run.stderr)
            report = json.loads(run.stdout)
            self.assertEqual(report["Outcome"], "ViolationsFound")
            self.assertFalse(report["Completed"])
            findings = {(i["Code"], i["ObjectNumber"], i["Severity"]) for i in report["Issues"]}
            if linked:
                # The unreadable member interrupts the initial schema walk,
                # before dictionary role assignments can safely be applied.
                self.assertIn(("DictionaryInspectionIncomplete", 1, "Limitation"), findings)
                continue
            self.assertIn(("RegistrationObjectUnreadable", 7, "Limitation"), findings)
            self.assertIn(("DictionaryRoleUnavailable", 7, "Limitation"), findings)
            self.assertIn(("DictionaryRegistrationDenied", 6, "Error"), findings)

    def test_registration_unclassified_value_and_role_are_independent(self):
        for version in EDITIONS:
            data = example(version, extra={5: b"<< /Type /pdfa_Confidential >>"})
            self.audit(data, {"InspectAllTypes": True, "RequireEvidence": True})
            self.assertEqual(self.counts("TypeCandidate"), {"PublicListing": 1})
            strict = {"InspectAllTypes": True, "RequireExactNames": True}
            self.audit(data, strict, 3, ["DictionaryRoleUnknown"])
            self.audit(data, bind(data, assign(5, "TypeSelector"), **strict), 3,
                       ["DictionaryRegistrationUnknown"])
            self.audit(data, bind(data, assign(5, "NameMap"), **strict))
            self.assertEqual(self.counts("TypeCandidate"), {"NameMap": 1})
            self.audit(data, dict(strict, DictionaryTypes=["pdfa_Confidential"]))
            self.assertEqual(self.counts("TypeCandidate"), {"CallerName": 1})
            invalid = example(version, extra={5: b"<< /Type 1 >>"})
            self.audit(invalid, strict, 3, ["DictionaryRoleUnknown"])
            self.audit(invalid, bind(invalid, assign(5, "TypeSelector"), **strict), 1)
            self.assertEqual([x["Code"] for x in self.report["Issues"]], ["DictionaryType"])
            self.audit(invalid, bind(invalid, assign(5, "NameMap"), **strict))

    def test_registration_document_binding_covers_tags_types_and_roles(self):
        data = example(catalog=b"/XXData << /Type /Confidential >>", content=b"/Confidential MP")
        evidence = bind(data, DictionaryTypes=["Confidential"], LegacyMarkedTags=["Confidential"],
                        RequireExactNames=True)
        self.audit(data, evidence)
        self.assertEqual(self.counts("LegacyMarkedTag"), {"CallerName": 1})
        self.assertEqual(self.counts(), {"CallerName": 1})
        # A harmless content whitespace change, with valid new stream
        # length and index entries, still identifies a different document.
        updated = example(catalog=b"/XXData << /Type /Confidential >>", content=b"/Confidential MP ")
        self.audit(updated, evidence, 3, ["RegistrationSourceMismatch", "DictionaryRegistrationUnknown",
                                         "MarkedTagRegistrationUnknown"])
        self.assertEqual(self.counts(), {"Unverified": 1})
        self.assertEqual(self.counts("LegacyMarkedTag"), {"Unverified": 1})
        stale = bind(data, DeniedDictionaryTypes=["Confidential"], DeniedLegacyMarkedTags=["Confidential"])
        self.audit(updated, stale, 3, ["RegistrationSourceMismatch"])
        self.assertEqual(self.counts(), {"Unverified": 1})

    def test_registration_roles_cannot_override_identified_dictionaries(self):
        data = example(b"1.7", b"/XXData 5 0 R", page=b"/Resources << /ExtGState 6 0 R >>",
                       extra={5: b"<< /Type /Confidential >>", 6: b"<< /Type 7 0 R >>",
                              7: b"<< /Type /ExtGState /ca 1 >>"}, content=b"/Type gs")
        strict = {"InspectAllTypes": True, "RequireExactNames": True, "DictionaryTypes": ["Confidential"]}
        self.audit(data, strict)
        self.assertEqual(self.counts(), {"CallerName": 1})
        for conflict in (assign(1, "NameMap"), assign(5, "NameMap"), assign(6, "TypeSelector")):
            self.audit(data, bind(data, conflict, **strict), 3, ["DictionaryRoleConflict"])
            self.assertEqual(self.counts(), {"CallerName": 1})
        for missing in (assign(88, "TypeSelector"), assign(1, "TypeSelector", "XXData"),
                        assign(6, "NameMap", "Missing"), assign(4, "NameMap")):
            self.audit(data, bind(data, missing, **strict), 3, ["DictionaryRoleUnavailable"])
        self.audit(data, bind(data, assign(6, "NameMap"), assign(5, "TypeSelector"), **strict))
        self.assertEqual(self.counts(), {"CallerName": 1})

    def test_registration_binding_includes_enclosing_prefix(self):
        body = example(b"2.0", extra={5: b"<< /Type /Confidential >>"})
        prefixed = b"enclosing bytes\n" + body
        role = assign(5, "TypeSelector")
        proof = bind(prefixed, role, RequireExactNames=True, DictionaryTypes=["Confidential"])
        self.audit(prefixed, proof)
        self.assertEqual(self.counts(), {"CallerName": 1})
        for different in (body, b"Enclosing bytes\n" + body):
            self.audit(different, proof, 3, ["RegistrationSourceMismatch", "DictionaryRoleUnknown"])
            self.assertEqual(self.counts("TypeCandidate"), {"UnknownRole": 1})

    def test_registration_location_bounds_and_duplicates(self):
        data = example()
        good = assign(6, "NameMap")
        for bad in ({"SourceSha256": "0"*63}, {"SourceSha256": "0"*63+"Z"},
                    {"DictionaryRoles": [good]}, bind(data, good, good),
                    bind(data, good, assign(6, "TypeSelector")), bind(data, assign(0, "TypeSelector")),
                    bind(data, assign(-1, "TypeSelector")), bind(data, assign(6, "Other")),
                    bind(data, assign(6, "NameMap", "bad\x00key")),
                    bind(data, assign(6, "NameMap", "Ā")), bind(data, assign(6, "NameMap", *["X"]*65)),
                    bind(data, assign(6, "NameMap", "z"*(2**20+1))),
                    bind(data, *[assign(i, "NameMap") for i in range(1, 4098)])):
            self.audit(data, bad, 2)
