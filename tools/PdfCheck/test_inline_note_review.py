"""Edition-independent annotation list requirements when revising older inline records."""
import unittest
from pypdf.generic import IndirectObject
import test_note_revision as notes
from test_note_revision import note
from test_comment_threads import annot
import test_document as doc
import test_validation as checks
import test_pdf as core


def page(modern):
    link=annot(b"Link",b"/Dest [3 0 R /Fit] /Border [0 0 0]")
    text=annot(data=b"/Contents (Old) /T (Ada) /NM (note-2) /Private (unchanged) /AP << /N 5 0 R >>")
    brush=core.stream(b"0 1 0 rg 0 0 1 1 re f",b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>")
    return checks.base(extra={3:doc.page(b"/Resources << >> /Annots ["+link+text+b"]"),5:brush},v20=modern)


class TestInlineNoteReview(unittest.TestCase):
    setUp=notes.TestNoteRevision.setUp
    read=notes.TestNoteRevision.read
    amend=notes.TestNoteRevision.amend
    validate=checks.TestValidation.validate
    comments=notes.TestNoteRevision.comments

    def test_change_and_reply_share_the_promoted_target(self):
        for modern in (False,True):
            source=page(modern)
            self.validate(source,"DirectAnnotation")
            request=dict(Notes=[note("Reply",ReplyTo=1),note("Another",ReplyTo=1)],
                         NoteChanges=[dict(Page=1,Index=1,ExpectedName="note-2",Contents="Revised")])
            saved=self.amend(source,request)
            self.validate(saved)
            refs=self.read(saved).pages[0]["/Annots"]
            self.assertTrue(all(isinstance(r,IndirectObject) for r in refs))
            self.assertEqual(len({r.idnum for r in refs}),4)
            self.assertEqual(refs[0].get_object()["/Dest"][0].idnum,3)
            self.assertTrue(all(r.get_object().raw_get("/IRT")==refs[1] for r in refs[2:]))
            self.assertEqual(refs[1].get_object()["/Contents"],"Revised")
            self.assertEqual(refs[1].get_object()["/Private"],"unchanged")
            self.assertEqual([x["Content"] for x in self.comments(saved)[0]["Messages"]],["Revised","Reply","Another"])
            request["NoteChanges"]=[dict(Page=1,Index=1,Delete=True)]
            self.amend(source,request,fail=True)

    def test_deletion_promotes_surviving_inline_sibling(self):
        for modern in (False,True):
            saved=self.amend(page(modern),dict(NoteChanges=[dict(Page=1,Index=1,Delete=True)]))
            self.validate(saved)
            sibling,=self.read(saved).pages[0]["/Annots"]
            self.assertIsInstance(sibling,IndirectObject)
            self.assertEqual(sibling.get_object()["/Subtype"],"/Link")
