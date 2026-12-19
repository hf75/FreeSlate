"""12.5.6.14–15. Activate an annotation without opening any supplied path."""
import unittest
import test_pdf as core
import test_pointer as pointer
import test_document as doc
import test_comment_threads as discussions
import test_validation as checks
from test_appearance_iso import paint,modern
from test_annotations import annotations


def attachment_source(v20=True):
    def item(rect,title):
        return (b"/Subtype /FileAttachment /Rect ["+rect+b"] /FS 7 0 R /Name /PushPin "
                b"/AP << /N 9 0 R >> /Contents "+title)
    data=annotations(item(b"15 10 35 30",b"(First drawing)"),item(b"70 10 90 30",b"(Second drawing)"),
        page=b"/Resources << >>",more={
            7:b"<< /Type /Filespec /F (untrusted.bin) /UF (untrusted.bin) /Desc (Global label) "
              b"/EF << /F 8 0 R /UF 8 0 R >> >>",
            8:core.stream(b"embedded content",b"/Type /EmbeddedFile /Subtype /application#2Foctet-stream"),
            9:paint(b"0 1 0")})
    return modern(data) if v20 else data


class TestAttachmentInput(unittest.TestCase):
    setUp=core.TestImport.setUp
    simulate=pointer.TestPointer.simulate
    shown=discussions.TestCommentThreads.shown
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate

    def test_select_stream_by_annotation(self):
        for v20 in (False,True):
            source=attachment_source(v20)
            self.validate(source)
            self.simulate(source,[("Press",0),("Release",1),("Press",0),("Release",0),("Activate",1)])
            self.assertTrue(all(x["Attachment"] is None for x in self.events[:3]))
            self.assertEqual([x["Attachment"] for x in self.events[-2:]],[
                dict(Description="First drawing",AttachmentIndices=[0]),
                dict(Description="Second drawing",AttachmentIndices=[0])])
            self.assertTrue(all(x["Uri"] is None for x in self.events))
            self.assertEqual(self.inspect(source)["Attachments"][0]["Info"]["Description"],"Global label")

    def test_popup_null_and_explicit_parent(self):
        for v20 in (False,True):
            for parent,contents,expected,date in (
                (b"5 0 R",b"(Ignored)","Primary","Yesterday"),
                (b"7 0 R",b"(Independent)","Independent","Today"),
                (b"7 0 R",b"7 0 R","Primary","Today")):
                data=annotations(b"/Subtype /Text /Rect [2 3 21 21] /Popup 6 0 R /M (Yesterday) "
                    b"/Contents (Primary) /AP << /N 8 0 R >>",
                    b"/Subtype /Popup /Rect [5 5 115 85] /Open true /Parent "+parent+
                    b" /Contents "+contents+b" /M (Today)",page=b"/Resources << >>",more={7:b"null",8:paint(b"0 1 0")})
                if v20: data=modern(data)
                # Validate the same references with the popup initially closed.
                # Painting the synthetic comment may substitute a system font.
                self.validate(data.replace(b"/Open true",b"/Open null"))
                self.shown(data)
                self.assertEqual(self.page["Text"],expected)
                self.assertEqual(self.inspect(data)["AnnotationModifications"][1]["Modified"],date)
