"""Exact external evidence, additional private roots and marked property lists."""
import unittest

import test_pdf as core
import test_name_registrations as registrations
from test_editions import example


class TestRegistrationEvidence(unittest.TestCase):
    setUp=core.TestImport.setUp
    audit=registrations.TestNameRegistration.audit
    counts=registrations.TestNameRegistration.counts

    def issues(self):
        return [(r["Code"],r["Page"],r["ObjectNumber"]) for r in self.report["Issues"]]

    def test_registration_exact_prefix_is_distinct_from_scoped_proof(self):
        kinds=["pdfa_Confidential","Jxé1_Confidential"]
        for version in (b"1.7",b"2.0"):
            legacy=version==b"1.7"
            source=example(version,b"/XXPayload [<< /Type /pdfa_Confidential >> "
                b"<< /Type /Jx#E91_Confidential >> << /Type /Page >>]",
                content=b"/pdfa_Confidential MP /Jx#E91_Confidential BMC EMC /Artifact MP")
            prefixes={"DeveloperPrefixes":["Jxé1"],"RequireEvidence":True}
            self.audit(source,prefixes)
            expected={"PublicListing":1,"CallerPrefix":1,"Standard":1}
            self.assertEqual(self.counts(),expected)
            self.assertEqual(self.counts("LegacyMarkedTag"),expected if legacy else {})
            policy=dict(prefixes,RequireExactNames=True)
            missing=["DictionaryRegistrationUnknown"]+["MarkedTagRegistrationUnknown"]*legacy
            self.audit(source,policy,3,missing)
            self.assertEqual(self.counts(),expected)
            if legacy:
                self.audit(source,dict(policy,DictionaryTypes=kinds),3,missing[1:])
                self.assertEqual(self.issues(),[("MarkedTagRegistrationUnknown",1,4)])
            self.audit(source,dict(policy,DictionaryTypes=kinds,LegacyMarkedTags=kinds))
            self.assertEqual(self.counts(),{"CallerName":2,"Standard":1})
            self.audit(source,dict(policy,DictionaryTypes=[kinds[1]],DeniedDictionaryTypes=[kinds[0]],
                                   LegacyMarkedTags=kinds),1)
            self.assertEqual(self.issues(),[("DictionaryRegistrationDenied",None,1)])
            self.assertEqual(self.counts(),{"CallerDenied":1,"CallerName":1,"Standard":1})

    def test_registration_private_payload_key_is_not_evidence(self):
        for version in (b"1.7",b"2.0"):
            source=example(version,b"/Older#2FKey 5 0 R",
                b"/Resources << /ExtGState << /Older#2FKey 8 0 R >> >>",{
                    5:b"[6 0 R 6 0 R]",6:b"<< /Type 7 0 R /Loop 5 0 R /Subtype /ConfidentialSub >>",
                    7:b"/Confidential#23x#E9",8:b"<< /Type /ExtGState /ca 1 >>"},
                b"/Older#2FKey gs "+core.RED)
            self.audit(source,{"PrivateDataKeys":["Older#2FKey"],"RequireExactNames":True})
            self.assertFalse(self.counts())
            options={"PrivateDataKeys":["Older/Key"],"RequireExactNames":True}
            for different in ("Confidential#23xé","Confidential#xÃ©","Confidential#Xé"):
                self.audit(source,dict(options,DictionaryTypes=[different]),3,["DictionaryRegistrationUnknown"])
                self.assertEqual(self.issues(),[("DictionaryRegistrationUnknown",None,6)])
            self.audit(source,dict(options,DictionaryTypes=["Confidential#xé"],
                                   DeniedDictionaryTypes=["ConfidentialSub"]))
            self.assertEqual(self.counts(),{"CallerName":1})
            for invalid in (["Confidential","Confidential"],["\0"],["Ā"],["XXPrivate"]):
                self.audit(source,{"PrivateDataKeys":invalid},2)

    def test_registration_named_property_values_and_piece_data(self):
        for version in (b"1.7",b"2.0"):
            # Type and Subtype are resource identifiers in the open map.
            # Its two entries refer to one property list with nested data.
            source=example(version,page=b"/Resources << /Properties << /Type 5 0 R /Subtype 5 0 R >> >> "
                b"/LastModified (D:20250101) /PieceInfo << /pdfa_Tool << /LastModified (D:20250101) "
                b"/Extra [<< /Type /ConfidentialPiece >>] >> >>",extra={
                    5:b"<< /Type /ConfidentialList /Subtype /ConfidentialSub /Nested [6 0 R] >>",
                    6:b"<< /Type /ConfidentialNested /Subtype 7 0 R >>",7:b"/Other"},
                content=b"/Span /Type DP /Span /Subtype BDC EMC "+core.RED)
            options={"RequireExactNames":True,"DictionaryTypes":["ConfidentialPiece","ConfidentialList"]}
            self.audit(source,options,3,["DictionaryRegistrationUnknown"])
            self.assertEqual(self.issues(),[("DictionaryRegistrationUnknown",1,6)])
            self.assertEqual(self.counts(),{"CallerName":2,"Unverified":1})
            self.audit(source,dict(options,DeniedDictionaryTypes=["ConfidentialNested"]),1)
            self.assertEqual(self.issues(),[("DictionaryRegistrationDenied",1,6)])
            options["DictionaryTypes"].append("ConfidentialNested")
            self.audit(source,options)
            self.assertEqual(self.counts(),{"CallerName":3})

    def test_registration_inline_property_selectors_and_artifacts(self):
        for version in (b"1.7",b"2.0"):
            source=example(version,content=(
                b"/Span << /Type /ConfidentialList /Subtype /ConfidentialSub >> DP "
                b"/Span << /Child [<< /Type /ConfidentialNested >>] >> BDC EMC "
                b"/Artifact << /Type /Pagination /Subtype /Header >> BDC EMC "
                b"/Artifact << /Type /Layout >> BDC EMC "
                b"/Artifact << /Type /Background /BBox [0 0 1 1] >> BDC EMC "+core.RED))
            options={"RequireExactNames":True,"DictionaryTypes":["ConfidentialList"]}
            self.audit(source,options,3,["DictionaryRegistrationUnknown"])
            self.assertEqual(self.issues(),[("DictionaryRegistrationUnknown",1,4)])
            self.assertEqual(self.counts(),{"Standard":3,"CallerName":1,"Unverified":1})
            self.audit(source,dict(options,DeniedDictionaryTypes=["ConfidentialNested"]),1)
            self.assertEqual(self.issues(),[("DictionaryRegistrationDenied",1,4)])
            options["DictionaryTypes"].append("ConfidentialNested")
            self.audit(source,dict(options,DeniedDictionaryTypes=["ConfidentialSub"]))
            for key in ("Type","Subtype"):
                invalid=example(version,content=b"/Span << /Nested [<< /"+key.encode()+b" (Confidential) >>] >> DP")
                self.audit(invalid,options,1)
                self.assertEqual(self.issues(),[("Dictionary"+key,1,4)])

    def test_registration_legacy_tag_exact_bytes_and_owner(self):
        content=b"/Confidential#2F#80 MP /Confidential#2F#80 << >> DP /Confidential#2F#80 BMC EMC "
        content+=b"/Confidential#2F#80 << >> BDC EMC"
        options={"RequireExactNames":True,"LegacyMarkedTags":["Confidential/\x80"]}
        self.audit(example(content=content),options)
        self.assertEqual(self.counts("LegacyMarkedTag"),{"CallerName":4})
        self.audit(example(content=content),{"RequireExactNames":True,"LegacyMarkedTags":["Confidential#2F#80"]},
                   3,["MarkedTagRegistrationUnknown"])
        self.assertEqual(self.issues(),[("MarkedTagRegistrationUnknown",1,4)])
        self.assertEqual(self.counts("LegacyMarkedTag"),{"Unverified":4})
        denial={"DeniedLegacyMarkedTags":["Confidential/\x80"]}
        self.audit(example(content=content),denial,1)
        self.assertEqual(self.issues(),[("MarkedTagRegistrationDenied",1,4)])
        self.assertEqual(self.counts("LegacyMarkedTag"),{"CallerDenied":4})
        self.audit(example(b"2.0",content=content),denial)
        self.assertFalse(self.counts("LegacyMarkedTag"))

    def test_registration_negative_record_cannot_revoke_standard_names(self):
        names={"RequireExactNames":True,"DeniedDictionaryTypes":["DSS","Page"],
               "DeniedLegacyMarkedTags":["Artifact"]}
        catalog=b"/XXPayload [<< /Type /Page >> << /Type /DSS >>]"
        old=example(b"1.7",catalog,content=b"/Artifact MP")
        self.audit(old,{"RequireExactNames":True},3,["DictionaryRegistrationUnknown"])
        self.assertEqual(self.counts(),{"Standard":1,"KnownProfile":1})
        self.audit(old,names,1)
        self.assertEqual(self.counts(),{"Standard":1,"CallerDenied":1})
        self.assertEqual(self.counts("LegacyMarkedTag"),{"Standard":1})
        self.audit(example(b"2.0",catalog),names)
        self.assertEqual(self.counts(),{"Standard":2})

    def test_registration_owner_follows_split_contents(self):
        page=b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents [4 0 R 5 0 R] >>"
        data=example(extra={3:page,5:core.stream(b"/Confidential << /Type /Confidential >> DP")},
                     content=b"/Artifact MP ")
        self.audit(data,{"DeniedLegacyMarkedTags":["Confidential"],"DeniedDictionaryTypes":["Confidential"]},1)
        self.assertCountEqual(self.issues(),[("MarkedTagRegistrationDenied",1,5),("DictionaryRegistrationDenied",1,5)])
        self.assertEqual(self.counts("LegacyMarkedTag"),{"CallerDenied":1,"Standard":1})
        self.audit(data,{"RequireExactNames":True,"LegacyMarkedTags":["Confidential"],
                         "DictionaryTypes":["Confidential"]})
