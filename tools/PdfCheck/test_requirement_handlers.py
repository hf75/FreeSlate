"""Document requirements preflight. Programs are delivered only to a recording sink."""
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_associated as associated
import test_attachment_validation as links
import test_editions as editions
import test_field_events as fields
import test_fdf_envelope as hooks
import test_view_events as events
import test_requirements as req


SCRIPT=b"<< /Type /ReqHandler /S /JS /Script (guard) >>"
NAMES=b"/Names << /JavaScript << /Names [(a) 5 0 R (guard) 6 0 R (user) 7 0 R] >> >>"
CHECKED=b"<< /Type /Requirement /S /OCInteract /RH "+SCRIPT+b" >>"
BLOCKED=b"<< /S /EnableJavaScripts >> << /S /VEND_Only /Penalty 1 >>"


def event_doc(requirements,*,names=NAMES,catalog=b"",extra=None,modern=True):
    return checks.base(extra={
        1:doc.catalog(b"/Requirements ["+requirements+b"] "+names+b" "+catalog),
        3:doc.page(b"/Resources << >> /Annots [8 0 R]"),
        5:b"<< /S /JavaScript /JS (one) >>",
        6:b"<< /S /JavaScript /JS (PRIVATE) >>",
        7:b"<< /S /JavaScript /JS (user) >>",
        8:b"<< /Type /Annot /Subtype /Link /Rect [20 10 60 50] /A 6 0 R >>",
        **(extra or {})},v20=modern)


class TestRequirementHandlers(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=doc.TestDocument.inspect
    findings=associated.TestAssociated.findings
    edits=fields.TestFieldEvents.edits
    assess=req.TestRequirements.assess
    replay=events.TestActivity.replay
    audit=editions.TestEditions.audit

    def test_handler_suppression_precedes_document_open_callbacks(self):
        for kind,support,penalty in ((b"OCInteract","Supported",0),(b"EnableJavaScripts","Disabled",100),
                                     (b"Markup","Partial",100)):
            with self.subTest(kind=kind):
                data=event_doc(CHECKED.replace(b"OCInteract",kind),catalog=b"/OpenAction [3 0 R /Fit]")
                info=self.assess(data)
                result,=info["Results"]
                self.assertEqual((result["Support"],result["CanCheck"],result["AppliedPenalty"]),
                                 (support,True,penalty))
                self.assertNotIn("guard",json.dumps(info))
                first,second=self.replay(data,"view:0","view:1",allow="JavaScript")
                self.assertEqual([x["Trigger"] for x in first["Events"]],["JavaScript","JavaScript","OpenAction"])
                self.assertFalse(second["Events"])
                self.assertEqual([x["ScriptLength"] for x in self.received],[3,4])
                self.assertEqual(len(self.offered),2)
                self.replay(data,"view:1")
                self.assertEqual((self.offered,self.received),([],[]))

    def test_handler_text_matches_without_decoding_suppressed_program(self):
        utf16=b"<FEFF"+("guard".encode("utf-16-be").hex().encode())+b">"
        entries=b"[<< /S /NoOp >> "+SCRIPT.replace(b"(guard)",utf16)+b" << /S /JS /Script (a) >>]"
        data=event_doc(CHECKED.replace(SCRIPT,entries),extra={
            6:b"<< /S /JavaScript /JS 9 0 R /Next 6 0 R >>",
            9:core.stream(b"invalid",b"/Filter /FlateDecode")})
        self.replay(data,"view:1",allow="JavaScript")
        self.assertEqual([x["ScriptLength"] for x in self.received],[4])
        self.assertEqual(self.assess(data)["Results"][0]["Requirement"]["Handlers"],["NoOp","JS","JS"])
        self.replay(event_doc(CHECKED.replace(b"(guard)",b"(GUARD)")),"view:1",allow="JavaScript")
        self.assertEqual([x["ScriptLength"] for x in self.received],[3,7,4])

    def test_noop_unknown_handlers_and_uncheckable_requirements(self):
        for declaration,can_check in ((CHECKED.replace(b"OCInteract",b"VEND_Future"),False),
                                      (CHECKED.replace(SCRIPT,b"<< /S /NoOp >>"),True),
                                      (CHECKED.replace(SCRIPT,b"<< /S /JS >>"),True),
                                      (CHECKED.replace(SCRIPT,b"<< /S /VEND_New /Script (guard) >>"),True),
                                      (CHECKED.replace(b"/RH",b"/V << /VEND << /BaseVersion /2.0 "
                                                       b"/ExtensionLevel 2 /URL (https://example.invalid/v2) >> >> /RH"),False)):
            data=event_doc(declaration)
            with self.subTest(key=declaration):
                self.assertEqual(self.assess(data)["Results"][0]["CanCheck"],can_check)
                self.replay(data,"view:1",allow="JavaScript")
                self.assertEqual([x["ScriptLength"] for x in self.received],[3,7,4])
                self.assertNotIn("RequirementScript",self.findings(data))
        legacy=event_doc(b"<< /S /EnableJavaScripts >>",modern=False)
        self.replay(legacy,"view:1",allow="JavaScript")
        self.assertEqual([x["ScriptLength"] for x in self.received],[3,7,4])
        self.assertEqual(self.assess(legacy)["TotalPenalty"],0)
        self.assertIn("RequirementLegacyHandler",self.findings(event_doc(
            CHECKED.replace(b"OCInteract",b"EnableJavaScripts"),modern=False)))

    def test_indirect_handler_alias_next_and_annotation_stay_suppressed(self):
        names=NAMES.replace(b"(guard)",b"(also) 6 0 R (guard)")
        data=event_doc(CHECKED,names=names,catalog=b"/OpenAction << /S /Named /N /FirstPage /Next [6 0 R 7 0 R] >>")
        opened,act=self.replay(data,"view:1","act:1:0:A",allow="JavaScript")
        last=opened["Events"][-1]["Action"]
        self.assertEqual(last["Applied"],["Named","JavaScript"])
        self.assertEqual(last["Blocked"],["JavaScript"])
        self.assertEqual((act["Applied"],act["Blocked"]),([],["JavaScript"]))
        self.assertEqual([x["ScriptLength"] for x in self.received],[3,4,4])
        self.assertEqual([x["Trigger"] for x in self.offered],["JavaScript","JavaScript","Next"])

    def test_penalty_101_stops_interaction_before_any_script_or_destination(self):
        for command in ("view:1","view:0","doc:OpenAction","act:1:0:A"):
            for action in (b"/OpenAction [3 0 R /Fit]",b"/OpenAction 6 0 R"):
                data=event_doc(BLOCKED,catalog=action,extra={6:b"<< /S /JavaScript /JS 33 /Next 6 0 R >>"})
                self.replay(data,command,allow="JavaScript",failure=b"presentation penalty")
        accepted=event_doc(BLOCKED.replace(b"Penalty 1",b"Penalty 0"),catalog=b"/OpenAction [3 0 R /Fit]")
        self.assertEqual(self.assess(accepted)["TotalPenalty"],100)
        self.replay(accepted,"view:0",allow="JavaScript")
        self.assertEqual([x["ScriptLength"] for x in self.received],[3,7,4])
        self.assertEqual(self.render(accepted),(255,0,0))

    def test_requirements_before_acroform_and_fdf_callbacks(self):
        def form(declaration):
            extra={1:doc.catalog(b"/Requirements ["+declaration+b"] /AcroForm << /Fields [5 0 R] "
                                 b"/DA (/Helv 12 Tf 0 g) >> /Names << /JavaScript << /Names [(guard) 6 0 R] >> >>"),
                   5:fields.field("given","old",F=b"6 0 R"),
                   6:fields.script('AFPercent_Format(2,1)')}
            return checks.base(extra=extra,v20=True)
        for requirement,enabled in ((CHECKED,False),(CHECKED.replace(b"OCInteract",b"VEND_Future"),True)):
            f,[event]=self.edits(form(requirement),"--edit","given","2")
            self.assertEqual(event["Accepted"],True)
            self.assertEqual((len(event["Applied"]),len(event["Blocked"])),(int(enabled),int(not enabled)))
            self.assertEqual(f["given"]["FormattedValue"] is not None,enabled)
        data=form(BLOCKED)
        self.source.write_bytes(data)
        f=self.out/"request.fdf"
        f.write_bytes(hooks.wrapper(b"/Before (PRIVATE)"))
        proc=subprocess.run([*core.CHECK,"fdf-hooks",self.source,f,"approve"],capture_output=True,timeout=40)
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertEqual(json.loads(proc.stdout),{"Offered":[],"Phases":[],"Current":"edited","Failure":"NotSupportedException"})
        self.assertEqual(self.source.read_bytes(),data)
        proc=subprocess.run([*core.CHECK,"inspect",self.source,"--edit","given","2"],capture_output=True,timeout=40)
        self.assertEqual(proc.returncode,1)
        self.assertIn(b"presentation penalty",proc.stderr)

    def test_named_target_and_handler_diagnostics_hide_private_data(self):
        for handler,expected in ((b"<< /S /JS /Script (missing-private) >>","RequirementTarget"),
                                 (b"<< /S /JS /Script /guard >>","RequirementScript"),
                                 (b"<< /S /NoOp /Script (guard) >>","RequirementScript"),
                                 (b"<< /S /JS /Type /Other >>","RequirementHandler"),
                                 (b"<< /Type /ReqHandler >>","RequirementHandler"),
                                 (b"[false]","RequirementHandler")):
            data=req.declarations(CHECKED.replace(SCRIPT,handler))
            self.assertIn(expected,self.audit(data,1))
            self.assertNotIn("missing-private",json.dumps(self.report))
        missing=event_doc(CHECKED,extra={6:b"<< /S /Named /N /FirstPage >>"})
        self.assertIn("RequirementTarget",self.findings(missing))

    def test_requirement_versions_check_vendor_entries_and_technology_levels(self):
        value=b"<< /Type /DeveloperExtensions /BaseVersion /2.0 /ExtensionLevel 0 /URL (https://example.invalid/a) >>"
        for raw in (value,b"["+value+b"]"):
            good=req.declarations(b"<< /S /OCInteract /V << /VEND "+raw+b" >> /Penalty 0 >>")
            self.assertEqual(self.audit(good,3),{"DocumentRequirement"})
            self.assertEqual(self.assess(good)["Results"][0]["Support"],"UnverifiedExtension")
        for version in (b"<< /ABC "+value+b" >>",b"<< /Type "+value+b" >>",
                        b"<< /VEND ["+value+b" /bad] >>",b"<< /VEND "+value+b" /ISO_ "+value+b" >>",
                        b"<< /VEND "+value.replace(b"/2.0",b"/9.9")+b" >>"):
            self.assertIn("RequirementVersion",self.findings(req.declarations(
                b"<< /S /OCInteract /V "+version+b" >>")))
        missing=req.declarations(b"<< /S /OCInteract /V << /VEND << /BaseVersion /2.0 /ExtensionLevel 2 >> >> >>")
        self.assertIn("ExtensionUrl",self.findings(missing))
        for kind in (b"U3D",b"PRC"):
            key=b"<< /S /"+kind+b" /V "
            self.assertNotIn("RequirementVersion",self.findings(req.declarations(key+b"/1.12.3 >>")))
            for bad in (b"/1.2",b"/1.2.a",b"/1.2.3.4",b"<< /VEND "+value+b" >>"):
                self.assertIn("RequirementVersion",self.findings(req.declarations(key+bad+b" >>")))

    def test_wrapper_advice_and_declared_capability_matrix(self):
        collection=b"<< /S /Collection /Penalty 10 >>"
        encryption=b"<< /S /Encryption /Encrypt << /Filter /VEND_Handler /V 5 >> /Penalty 0 >>"
        other=b"<< /S /Attachment /Penalty 0 >>"
        for entries in (collection,encryption,collection+encryption,other):
            data=links.member(b"/AFRelationship /EncryptedPayload /EP << /Subtype /Example >>",
                              associated.attachment(b"example",b"/Params << /ModDate (D:20240501) >>"),
                              config=b"/AF [5 0 R] /Collection << /D (key) /View /H >> /Requirements ["+entries+b"]")
            self.assertEqual(self.audit(data,3),{"DocumentRequirement"})
            notes=[a for a in self.report["PortabilityAdvice"] if a["Code"]=="WrapperRequirement"]
            self.assertEqual(len(notes),int(entries!=other))
        keys=("OCInteract OCAutoStates AcroFormInteract Navigation Markup 3DMarkup Multimedia U3D PRC Action "
              "EnableJavaScripts Attachment AttachmentEditing Collection CollectionEditing DigSigValidation DigSig "
              "DigSigMDP RichMedia Geospatial2D Geospatial3D DPartInteract SeparationSimulation Transitions Encryption").split()
        raw=b" ".join(b"<< /S /"+k.encode("ascii")+b" /Penalty 2 "+(b"/Encrypt << /Filter /VEND_Handler /V 5 >>" if k=="Encryption" else b"")+b">>"
                      for k in keys)
        assessment=self.assess(req.declarations(raw))
        self.assertEqual([x["Requirement"]["Kind"] for x in assessment["Results"]],keys)
        self.assertEqual(assessment["TotalPenalty"],2*(len(keys)-1))
        for item in assessment["Results"]:
            k=item["Requirement"]["Kind"]
            self.assertEqual(item["Support"],{"OCInteract":"Supported","Encryption":"Unverified",
                                              "EnableJavaScripts":"Disabled"}.get(k,"Partial"))
            self.assertEqual(item["CanCheck"],k!="Encryption")
