"""12.6.1–3. Heap-based action order, policy, cancellation and event ownership."""
import io
import unittest
import pypdf

import test_pdf as core
import test_navigation_validation as nav
import test_validation as checks
import test_view_events as events
import test_pointer as pointer
import test_field_events as edits
import test_document as doc
from test_appearance_iso import paint

FIRST=b"<< /S /Named /N /FirstPage >>"


class TestActionWalk(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    replay=events.TestActivity.replay
    simulate=pointer.TestPointer.simulate
    validate=checks.TestValidation.validate
    edits=edits.TestFieldEvents.edits

    def test_long_action_sequence_is_complete(self):
        for v20 in (False,True):
            actions={i:b"<< /S /Named /N /FirstPage /Next %d 0 R >>"%(i+1) for i in range(5,2053)}
            actions[2053]=b"<< /S /GoTo /D [3 0 R /FitH 74] >>"
            data=nav.pdf(b"/OpenAction 5 0 R",extra=actions,v20=v20)
            self.validate(data)
            row=self.inspect(data)["OpenAction"]
            self.assertTrue(row["Truncated"])
            flat=row["FlatActions"]
            self.assertEqual(len(flat),2049)
            cursor=pypdf.PdfReader(io.BytesIO(data),strict=True).root_object["/OpenAction"]
            for i,element in enumerate(flat):
                self.assertEqual((element["Parent"],element["Depth"]),(i-1,i))
                self.assertEqual(element["Action"]["Type"],cursor["/S"][1:])
                cursor=cursor["/Next"] if "/Next" in cursor else None
            self.assertIsNone(cursor)
            result,=self.replay(data,"doc:OpenAction")
            self.assertEqual(result["Applied"],["Named"]*2048+["GoTo"])
            self.assertEqual(result["Destination"]["Top"],74)

    def test_denial_prunes_one_occurrence_and_cancellation_rolls_back(self):
        extra={5:b"<< /S /Hide /T 8 0 R /Next [6 0 R 7 0 R 7 0 R] >>",
               6:b"<< /S /JavaScript /JS (PRIVATE) /Next 7 0 R >>",7:FIRST,
               8:b"<< /Subtype /Text /Rect [1 1 11 11] /AP << /N 9 0 R >> >>",9:paint(b"0 1 0")}
        for v20 in (False,True):
            data=nav.pdf(b"/OpenAction 5 0 R",b"/Annots [8 0 R]",extra,v20)
            self.validate(data)
            denied,=self.replay(data,"doc:OpenAction")
            self.assertEqual(denied["Applied"],["Hide","Named","Named"])
            self.assertEqual(denied["Blocked"],["JavaScript"])
            stopped,completed=self.replay(data,"abort:OpenAction","doc:OpenAction",allow="JavaScript")
            self.assertTrue(stopped["Cancelled"])
            self.assertEqual(self.states[0]["hidden"],[])
            self.assertTrue(self.states[1]["hidden"][0]["Hidden"])
            self.assertEqual(completed["Applied"],["Hide","JavaScript","Named","Named","Named"])
            self.assertEqual([x["Trigger"] for x in self.offered],["Next","Next"])

    def test_null_dest_event_and_successor(self):
        for v20 in (False,True):
            data=nav.pdf(b"/OpenAction 8 0 R /AA << /WC 8 0 R >>",
                b"/Annots [5 0 R] /AA << /O 8 0 R >>",{
                    5:b"<< /Subtype /Link /Rect [5 5 42 23] /Dest 8 0 R /AP << /N 6 0 R >> "
                      b"/A 7 0 R /AA << /E 8 0 R /PI 8 0 R >> >>",
                    6:paint(b"1 0 0"),7:b"<< /S /Named /N /FirstPage /Next 8 0 R >>",8:b"null"},v20)
            self.validate(data)
            self.assertEqual(self.inspect(data)["PageActions"][0]["Type"],"Named")
            opened,closed=self.replay(data,"view:1","close")
            self.assertEqual(opened["Events"]+closed["Events"],[])
            self.simulate(data,[("Move",0),("Activate",0)])
            self.assertEqual(self.events[0]["Events"],[])
            self.assertEqual(self.events[1]["Destination"]["Page"],1)

    def test_field_calculation_chain_and_late_rejection(self):
        from test_field_events import field,forms,script
        for v20 in (False,True):
            for maximum in (100,10):
                checks={i:script("AFRange_Validate(true,1,true,100)",b"/Next %d 0 R"%(i+1)) for i in range(6,262)}
                checks[262]=script(f"AFRange_Validate(true,1,true,{maximum})")
                source=forms([field("amount","3",V=b"6 0 R")],other=checks,modern=v20)
                fields,[change]=self.edits(source,"--edit","amount","20")
                self.assertEqual(change["Accepted"],maximum==100)
                self.assertEqual(len(change["Applied"]),257)
                self.assertEqual(fields["amount"]["Values"],["20" if maximum==100 else "3"])


    def test_document_lifecycle_scripts_declared_and_ordered(self):
        names=("WS","DS","WP","DP","WC")
        steps=["doc:"+key for key in names]
        actions=b" ".join(b"/"+key.encode()+b" << /S /JavaScript /JS (PRIVATE) >>" for key in names)
        for v20 in (False,True):
            source=nav.pdf(b"/AA << "+actions+b" >>",v20=v20)
            self.validate(source)
            blocked=self.replay(source,*steps)
            self.assertEqual(self.received,[])
            for row in blocked:
                self.assertEqual(row["Blocked"],["JavaScript"])
            allowed=self.replay(source,*steps,allow="JavaScript")
            self.assertEqual([x["Trigger"] for x in self.offered],list(names))
            self.assertEqual([x["ScriptLength"] for x in self.received],[7]*5)
            for row in allowed:
                self.assertEqual(row["Applied"],["JavaScript"])
