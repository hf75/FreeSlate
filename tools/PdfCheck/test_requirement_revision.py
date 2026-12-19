"""Checked document requirement declarations on separate, independently reopened revisions."""
import json
import os
import subprocess
import unittest

import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_view_events as events
import test_requirements as req
import test_incremental_copy as save
from test_access_rights import encrypted
from test_security_iso import standard,secure,aes_stream


JS=dict(Kind="JS",ScriptName="guard")
NONE=dict(Kind="NoOp")
ENABLE=dict(Kind="EnableJavaScripts")
EXTENSION=dict(Prefix="VEND",BaseVersion="2.0",ExtensionLevel=3,InArray=True,
               DocumentationUrl="https://example.invalid/v3",ExtensionRevision="Edition A")


def source(names=b"(guard) 5 0 R (user) 6 0 R",more=b"",extra=None):
    return checks.base(extra={1:doc.catalog(b"/Names << /JavaScript << /Names ["+names+b"] >> >> "+more),
        5:b"<< /S /JavaScript /JS (PRIVATE) >>",6:b"<< /S /JavaScript /JS (ok) >>",**(extra or {})},v20=True)


class TestRequirementRevision(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    assess=req.TestRequirements.assess
    replay=events.TestActivity.replay
    amend=save.TestIncrementalCopy.amend
    read=save.TestIncrementalCopy.read
    validate=save.TestIncrementalCopy.validate

    def test_write_legacy_requirement_and_explicit_removal(self):
        old=checks.base()
        changes={"Requirements":[ENABLE]}
        saved=self.amend(old,changes)
        item,=self.read(saved).root_object["/Requirements"]
        self.assertEqual(item,{"/Type":"/Requirement","/S":"/EnableJavaScripts"})
        result=self.assess(saved)
        self.assertEqual((result["TotalPenalty"],result["Results"][0]["Support"]),(0,"Disabled"))
        self.assertEqual(self.render(saved),(255,0,0))
        removed=self.amend(saved,{"Requirements":[]})
        self.assertNotIn("/Requirements",self.read(removed).root_object)
        self.assertFalse(self.assess(removed)["Results"])
        self.assertTrue(removed.startswith(saved))
        self.assertEqual(self.amend(old,{"Requirements":[]}),old)
        self.amend(old.replace(b"%PDF-1.7",b"%PDF-1.6"),changes,fail=True)
        for item in (dict(Kind="OCInteract"),dict(**ENABLE,Penalty=0),dict(**ENABLE,Version="1.7"),
                     dict(**ENABLE,Handlers=[]),dict(**ENABLE,Handlers=[NONE])):
            self.amend(old,{"Requirements":[item]},fail=True)

    def test_requirement_action_names_and_noop_survive_one_combined_update(self):
        edits=[dict(Kind="OCInteract",Handlers=[JS],Version="2.0"),
               dict(Kind="Markup",Handlers=[NONE,dict(Kind="JS")],Penalty=0)]
        data=source()
        result=self.amend(data,dict(Requirements=edits,Pages=[dict(Page=1,Rotation=90)],CompressObjects=True))
        parsed=self.read(result)
        one,two=parsed.root_object["/Requirements"]
        self.assertEqual(one["/V"],"/2.0")
        self.assertNotIn("/Penalty",one)
        self.assertEqual(one["/RH"],{"/Type":"/ReqHandler","/S":"/JS","/Script":"guard"})
        self.assertEqual(two["/Penalty"],0)
        self.assertEqual([x["/S"] for x in two["/RH"]],["/NoOp","/JS"])
        self.assertNotIn("/Script",two["/RH"][1])
        self.assertEqual(parsed.pages[0].rotation,90)
        self.assertNotIn(b"PRIVATE",result[len(data):])
        self.replay(data,"view:1",allow="JavaScript")
        self.assertEqual([a["ScriptLength"] for a in self.received],[7,2])
        self.replay(result,"view:1",allow="JavaScript")
        self.assertEqual([a["ScriptLength"] for a in self.received],[2])
        self.assertEqual(self.assess(result)["TotalPenalty"],0)

    def test_upgrade_technology_versions_extensions_and_author_penalty(self):
        changes=[dict(Kind="PRC",Version="1.2.3",Penalty=1),dict(Kind="VEND_Tool",Extension=EXTENSION,Penalty=100),
                 dict(Kind="Navigation",Version="3.0",Penalty=0)]
        result=self.amend(checks.base(),dict(TargetVersion="2.0",Requirements=changes))
        root=self.read(result).root_object
        self.assertEqual(root["/Version"],"/2.0")
        self.assertEqual(root["/Requirements"][0]["/V"],"/1.2.3")
        version=root["/Requirements"][1]["/V"]
        self.assertEqual(list(version),["/VEND"])
        entry,=version["/VEND"]
        self.assertEqual([entry[k] for k in ("/BaseVersion","/ExtensionLevel","/ExtensionRevision","/URL")],
                         ["/2.0",3,"Edition A",EXTENSION["DocumentationUrl"]])
        self.assertNotIn("/Extensions",root)
        assessment=self.assess(result,3)
        self.assertEqual([i["AppliedPenalty"] for i in assessment["Results"]],[1,100,0])
        self.assertFalse(assessment["CanPresent"])
        self.render(result,fail="presentation penalty")
        report=self.validate(result)
        self.assertEqual({i["Code"] for i in report["Issues"]},{"DocumentRequirement","DocumentPresentation"})
        self.assertEqual(report["Outcome"],"Incomplete")

    def test_invalid_profiles_names_and_weights_do_not_publish_any_changes(self):
        invalid=[dict(Kind="Future"),dict(Kind=""),dict(Kind="Encryption"),dict(Kind="Action",Penalty=-1),
                 dict(Kind="Action",Penalty=101),dict(Kind="Action",Version="2.0.0"),
                 dict(Kind="PRC",Version="1.7"),dict(Kind="U3D",Extension=EXTENSION),
                 dict(Kind="Action",Version="2.0",Extension=EXTENSION),
                 dict(Kind="Action",Extension={**EXTENSION,"Prefix":"BAD"}),
                 dict(Kind="Action",Extension={**EXTENSION,"DocumentationUrl":"file with spaces"}),
                 dict(Kind="Action",Handlers=[dict(Kind="NoOp",ScriptName="guard")]),
                 dict(Kind="Markup",Handlers=[dict(Kind="JS",ScriptName="Guard")]),
                 dict(Kind="Markup",Handlers=[dict(Kind="Trigger")]),
                 dict(Kind="DigSig",SignatureProfileIndex=0)]
        for item in invalid:
            with self.subTest(entry=item):
                self.amend(source(),dict(Requirements=[ENABLE,item],Pages=[dict(Page=1,Rotation=90)]),fail=True)
        change=dict(Requirements=[dict(Kind="OCInteract",Handlers=[JS])])
        for docdata in (source(b"(guard) 5 0 R <FEFF00670075006100720064> 6 0 R"),
                        source(extra={5:b"<< /S /Named /N /LastPage >>"}),
                        source(extra={5:b"<< /S /JavaScript /JS 5 >>"})):
            self.amend(docdata,change,fail=True)

    def test_existing_signature_requirement_profile_and_unrelated_entries(self):
        original=req.declarations(b"<< /S /DigSigValidation /DigSig << /Type /Sig /Filter /VEND_Handler "
                                  b"/Contents <0123> /SubFilter /VEND_Format >> /Penalty 0 >>")
        same=self.amend(original,dict(Requirements=[dict(Kind="DigSigMDP",SignatureProfileIndex=0,Penalty=5),
                                                    dict(Kind="DigSig",SignatureProfileIndex=0,Penalty=7)]))
        first,second=self.read(same).root_object["/Requirements"]
        self.assertEqual(first.raw_get("/DigSig").idnum,second.raw_get("/DigSig").idnum)
        self.assertEqual(first["/DigSig"]["/Filter"],"/VEND_Handler")
        self.assertEqual(first["/DigSig"]["/Contents"].original_bytes,b"\x01#")
        self.assertEqual(self.assess(same)["TotalPenalty"],12)
        for item in (dict(Kind="Markup",SignatureProfileIndex=0),dict(Kind="DigSigMDP",SignatureProfileIndex=-1)):
            self.amend(original,dict(Requirements=[item]),fail=True)
        for kind,body,code in ((b"Encryption",b"/Encrypt << /Filter /VEND_Handler >>","RequirementEncryption"),
                              (b"Encryption",b"/Encrypt << /Filter /Standard /V 5.0 >>","RequirementEncryption"),
                              (b"DigSig",b"/DigSig << /Filter /VEND_Handler >>","RequirementSignature"),
                              (b"Action",b"/DigSig << /Filter /VEND_Handler /Contents <41> >>","RequirementSignature")):
            report=self.validate(req.declarations(b"<< /S /"+kind+b" "+body+b" >>"))
            self.assertIn(code,[i["Code"] for i in report["Issues"]])

    def test_current_encryption_reference_and_owner_permissions(self):
        direct=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_PRINT|mu.PDF_PERM_ACCESSIBILITY,checks.base(v20=True))
        settings,key=standard("reader",permissions=-4&~mu.PDF_PERM_MODIFY)
        indirect=secure(aes_stream(key,core.RED),{5:settings})
        change=dict(Requirements=[dict(Kind="Encryption"),dict(Kind="Encryption",Penalty=1)])
        for raw in (direct,indirect):
            with self.subTest(direct=raw is direct):
                self.amend(raw,change,fail=True,password="reader")
                saved=self.amend(raw,change,password="owner")
                reopened=self.read(saved,"reader")
                self.assertTrue(reopened.is_encrypted)
                entry,second=reopened.root_object["/Requirements"]
                self.assertEqual(entry.raw_get("/Encrypt").idnum,second.raw_get("/Encrypt").idnum)
                if raw is indirect:
                    self.assertEqual(entry.raw_get("/Encrypt").idnum,reopened.trailer.raw_get("/Encrypt").idnum)
                self.assertEqual(entry["/Encrypt"],reopened.trailer["/Encrypt"])
                self.assertEqual(self.validate(saved,"owner")["Outcome"],"NoViolationsDetected")
                self.source.write_bytes(saved)
                proc=subprocess.run([*core.CHECK,"requirements",self.source],capture_output=True,timeout=30,
                                    env=dict(os.environ,FREESLATE_PDF_PASSWORD="reader"))
                self.assertEqual(proc.returncode,0,proc.stderr)
                results=json.loads(proc.stdout)["Results"]
                self.assertEqual([(r["Support"],r["AppliedPenalty"]) for r in results],[("Supported",0)]*2)
