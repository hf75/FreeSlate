"""12.5.3 flags, 12.5.6.2 groups and 12.5.6.3 state histories."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_annex_updates as revisions
from test_annex_updates import change,notes
from test_note_revision import note
from test_appearance_iso import paint


def grouped(modern,*,primary=0,member=0,with_popup=True):
    shared=b"/AP << /N 9 0 R >> /P 3 0 R "
    popup=b"/Popup 7 0 R " if with_popup else b"/Popup 10 0 R "
    refs=b"6 0 R 5 0 R "+(b"7 0 R " if with_popup else b"")+b"8 0 R"
    return checks.base(b"",extra={
        3:doc.page(b"/Resources << >> /Annots ["+refs+b"]"),
        5:b"<< /Type /Annot /Subtype /Text /Rect [5 5 25 25] /Contents (First) /IRT 10 0 R "
          b"/M (Yesterday) /T (Ada) /NM (main) /F %d "%primary+popup+shared+b" >>",
        6:b"<< /Type /Annot /Subtype /Square /Rect [40 5 60 25] /Contents (Hidden) /IRT 5 0 R "
          b"/RT /Group /NM (child) /M (Ignored) /F %d "%member+shared+b" >>",
        7:b"<< /Type /Annot /Subtype /Popup /Rect [10 10 110 75] /Parent 5 0 R /M (Popup) >>" if with_popup else b"null",
        8:b"<< /Type /Annot /Subtype /Text /Rect [74 4 95 25] /NM (other) /State 10 0 R /P 10 0 R "
          b"/Contents (Unaffected) /Popup 10 0 R /AP << /N 9 0 R >> >>",
        9:paint(b"0 1 0"),10:b"null"},v20=modern)


class TestCommentUnits(unittest.TestCase):
    setUp=core.TestImport.setUp
    amend=revisions.TestAnnexUpdates.amend
    validate=checks.TestValidation.validate
    inspect=doc.TestDocument.inspect

    def test_edit_by_group_member(self):
        for modern in (False,True):
            source=grouped(modern)
            self.validate(source)
            changed=self.inspect(source)["AnnotationModifications"]
            self.assertEqual([x["Modified"] for x in changed],["Yesterday"]*3)
            self.assertEqual([x["Subtype"] for x in changed],["Square","Text","Popup"])
            result=self.amend(source,dict(NoteChanges=[change(0,"Edited",ExpectedName="child")]))
            self.validate(result)
            annotations=notes(result)
            self.assertEqual([x[0] for x in annotations],[6,5,7,8])
            self.assertEqual([x[2]["/Contents"] for x in annotations if "/Contents" in x[2]],
                             ["Hidden","Edited","Unaffected"])
            updated=self.inspect(result)["AnnotationModifications"]
            self.assertEqual([x["Modified"] for x in updated],[updated[1]["Modified"]]*3)
            self.assertNotEqual(updated[0]["Modified"],"Yesterday")
            self.amend(source,dict(NoteChanges=[change(0,"x"),change(1,"y")]),fail=True)
            self.amend(source,dict(NoteChanges=[change(0,"x",ExpectedName="main")]),fail=True)

    def test_remove_group_and_popup(self):
        for modern in (False,True):
            for slot in (0,1):
                source=grouped(modern,member=512,with_popup=slot==0)
                data=self.amend(source,dict(NoteChanges=[change(slot)]))
                self.validate(data)
                remaining=notes(data)
                self.assertEqual([n for n,_,d in remaining],[8])
                self.assertEqual(remaining[0][2]["/Contents"],"Unaffected")
            for flag,remove in ((512,False),(128,True),(64,False),(64,True)):
                self.amend(grouped(modern,member=flag),
                           dict(NoteChanges=[change(1,None if remove else "changed")]),fail=True)
            # A position lock does not prevent replacement of the shared text.
            self.amend(grouped(modern,primary=128,member=128),dict(NoteChanges=[change(0,"OK")]))

    def test_group_replies_and_state_history(self):
        for modern in (False,True):
            source=grouped(modern)
            result=self.amend(source,dict(Notes=[note("Reply",ReplyTo=0),
                note("",State="Accepted",ReplyTo=1),note("",State="Completed",ReplyTo=0)]))
            self.validate(result)
            items=notes(result)
            self.assertEqual([d.raw_get("/IRT").idnum for _,_,d in items[-3:]],[5,5,items[-2][0]])
            self.amend(result,dict(NoteChanges=[change(0)]),fail=True)
            self.amend(source,dict(Notes=[note("Reply",ReplyTo=0)],NoteChanges=[change(1)]),fail=True)
            # Null indirect references on the ungrouped note do not turn it into a state marker.
            result=self.amend(source,dict(NoteChanges=[change(3,"After")]))
            self.assertEqual(notes(result)[3][2]["/Contents"],"After")
