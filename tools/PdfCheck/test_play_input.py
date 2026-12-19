"""12.5.6.16–17. Explicit activation binds to the document's own media array."""
import unittest
import test_pdf as core
import test_validation as checks
import test_pointer as pointer
from test_annotations import annotations
from test_appearance_iso import modern, paint


def playable(v20=True):
    entries=[b"/Subtype /Text /Rect [1 1 4 4] /AP << /N 15 0 R >>",
             b"/Subtype /Sound /Rect [5 5 25 25] /Contents (Greeting) /Sound 12 0 R /AP << /N 15 0 R >>"]
    for i,control in enumerate((b"/A false",b"/A true",b"",b"/A << /Mode /Repeat >>",b"/A 16 0 R")):
        x=30+i*16
        entries.append(b"/Subtype /Movie /Rect [%d 5 %d 21] /T (Clip) "%(x,x+14)+
            b"/Movie << /F 13 0 R >> /AP << /N 15 0 R >> "+control)
    data=annotations(*entries,page=b"/Resources << >>",more={
        12:core.stream(b"\x80\x7f"*110,b"/Type /Sound /R 11025"),
        13:b"<< /Type /Filespec /F (clip.mov) /UF (clip.mov) /EF << /F 14 0 R /UF 14 0 R >> >>",
        14:core.stream(b"payload is not decoded on selection",b"/Type /EmbeddedFile /Subtype /video#2Fquicktime"),
        15:paint(b"0 1 0"),16:b"null"})
    return modern(data) if v20 else data


class TestPlayInput(unittest.TestCase):
    setUp=core.TestImport.setUp
    simulate=pointer.TestPointer.simulate
    validate=checks.TestValidation.validate

    def test_select_sound_on_matched_click(self):
        for v20 in (False,True):
            source=playable(v20)
            self.simulate(source,[("Move",1),("Press",1),("Release",2),("Focus",1),
                                  ("Press",1),("Release",1),("Activate",1)])
            self.assertEqual([x["MediaIndex"] for x in self.events],[None]*5+[0,0])
            self.assertTrue(all(x["Uri"] is None and x["Attachment"] is None for x in self.events))
            self.assertNotIn("Greeting",self.page["Text"])

    def test_movie_activation_boolean_or_dictionary(self):
        for v20 in (False,True):
            source=playable(v20)
            self.simulate(source,[("Activate",i) for i in range(2,7)])
            self.assertEqual([x["MediaIndex"] for x in self.events],[None,2,3,4,5])
            self.assertTrue(all(not x["Events"] for x in self.events))
            self.assertTrue(all(x["Uri"] is None for x in self.events))

    def test_hidden_or_locked_source_cannot_launch(self):
        for v20 in (False,True):
            source=playable(v20).replace(b"/Contents (Greeting)",b"/F 2 /T (Greeting)  ").replace(
                b"/T (Clip) ",b"/F 64     ")
            self.simulate(source,[("Activate",i) for i in range(1,7)])
            self.assertTrue(all(x["MediaIndex"] is None for x in self.events))
