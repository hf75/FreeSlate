"""Semantics of direct dictionary keys, typed entries and resource identifiers."""
import json
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_object_comparison as compare_tests


class TestDictionaryEntries(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate
    compare = compare_tests.TestObjectComparison.compare
    render = core.TestImport.render

    def test_dictionary_keys_direct_values_flexible(self):
        for modern in (False,True):
            def pdf(item):
                return checks.base(extra={5:item,6:b"/Key",7:b"true",8:b"null"},v20=modern)
            left = pdf(b"<< /Value [true << /N 7 0 R >> null []] /X 8 0 R /Y 400 0 R /Z null /Empty << >> >>")
            right = pdf(b"<< /Empty << >> /V#61lue [7 0 R << /N true >> null []] >>")
            self.validate(left)
            result, = self.compare(left,right,[[5,5]])
            self.assertTrue(result["Equal"])
            for key in (b"6 0 R",b"(Key)",b"123",b"<4B6579>"):
                with self.subTest(key=key):
                    issue = self.validate(pdf(b"<< "+key+b" /Value >>"),"DictionaryKey")
                    self.assertEqual((issue["DictionaryKey"]["Clause"],issue["DictionaryKey"]["ObjectNumber"]),
                                     ("7.3.7",5))
            self.validate(pdf(b"<< /#4Bey 8 0 R /Key true >>"),"DuplicateKey")

    def test_implementation_limit_counts_null_entries(self):
        prefix = b"<< "+b"".join(b"/k%d null " % i for i in range(65536))
        self.validate(checks.base(extra={5:prefix+b">>"},v20=True))
        data = checks.base(extra={5:prefix+b"/extra true >>"},v20=True)
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=60)
        info = json.loads(proc.stdout)
        self.assertEqual(info["Outcome"],"Incomplete")
        self.assertIn(("ProcessingLimit","Limitation"),{(i["Code"],i["Severity"]) for i in info["Issues"]})

    def test_type_and_subtype_entries_in_private_payloads(self):
        for modern in (False,True):
            def pdf(payload,more=None):
                return checks.base(extra={1:doc.catalog(b"/XXPayload 5 0 R"),5:b"<< "+payload+b" >>",
                                          **(more or {})},v20=modern)
            for raw in (b"/Type null /Subtype 101 0 R",b"/Type /Page",b"/Type /pdfa_Example",
                        b"/Type /XXPrivate /Subtype /Thing",b"/Type 6 0 R"):
                self.validate(pdf(raw,{6:b"/pdfa_Example"}))
                self.assertNotIn("PrivateTypeUnverified",{e["Code"] for e in self.report["PortabilityAdvice"]})
            self.validate(pdf(b"/Type /ConfidentialVendorType"))
            note, = self.report["PortabilityAdvice"]
            self.assertEqual((note["Code"],note["ObjectNumber"],note["Clause"]),("PrivateTypeUnverified",5,"7.3.7"))
            self.assertNotIn("ConfidentialVendorType",json.dumps(self.report))
            failures = self.validate(pdf(b"/Type 6 0 R /Subtype false",{6:b"(Font)"}),
                                     "DictionaryType","DictionarySubtype")
            self.assertEqual(failures["DictionaryType"]["ObjectNumber"],5)

    def test_standard_role_selectors_and_open_resource_names(self):
        for modern in (False,True):
            # In a resource directory, Type and Subtype are just arbitrary keys.
            other = {3:doc.page(b"/Resources << /ExtGState << /Type 5 0 R /Subtype 5 0 R >> >>"),
                     5:b"<< /Type 6 0 R /CA 1 /ca 1 >>",6:b"/ExtGState"}
            program = b"/Type gs /Subtype gs "+core.RED
            data = checks.base(program,other,modern)
            self.validate(data)
            self.assertEqual(self.render(data),(255,0,0))
            for bad in (b"/Font",b"false",b"(ExtGState)"):
                test = checks.base(program,{**other,6:bad},modern)
                issue = self.validate(test,"DictionaryType")
                self.assertEqual((issue["DictionaryType"]["Clause"],issue["DictionaryType"]["ObjectNumber"]),
                                 ("7.3.7",5))
            self.validate(checks.base(program,{**other,6:b"null"},modern))
