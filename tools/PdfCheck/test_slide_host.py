"""13.5. Explicit widget invocation, with a recording host and no script engine."""
import base64
import unittest

import test_pdf as core
from test_associated import attachment, spec, version2
from test_document import catalog, page
from test_media_resources import IMAGE
from test_playback import inspect


def widget(modern=True,subtype=b"Widget",root=b"start",grant=True,trigger=b"A",external=False):
    script=b"(user_click)" if grant else b"12 0 R"
    action=b"<< /S /JavaScript /JS "+script+b" >>"
    event=b"/A "+action if trigger==b"A" else b"/AA << /"+trigger+b" "+action+b" >>"
    entries={1:catalog(b"/Names << /AlternatePresentations << /Names [(Deck) 6 0 R] >> >> "
                       b"/AcroForm << /Fields [5 0 R] >>"),
             3:page(b"/Resources << >> /Annots [5 0 R]"),
             5:b"<< /Type /Annot /Subtype /"+subtype+b" /Rect [20 20 80 50] /FT /Btn /Ff 65536 "
               b"/T (launch) /AP << /N 7 0 R >> "+event+b" >>",
             6:b"<< /Type /SlideShow /Subtype /Embedded /StartResource ("+root+b") "
               b"/Resources << /Names [(../file) 8 0 R (image) 10 0 R (start) 11 0 R] >> >>",
             7:core.stream(b"0 1 0 rg 0 0 1 1 re f",b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>"),
             8:spec(b"aux",9),9:attachment(b"local asset"),10:IMAGE,
             11:b"<< /Type /Filespec /F (external) >>" if external else spec(b"root",13),
             12:core.stream(b"never_execute()",b"/Filter /NeverDecode"),13:attachment(b"start content")}
    return version2(entries) if modern else core.pdf(b"",entries)


class TestSlideHost(unittest.TestCase):
    setUp=core.TestImport.setUp
    check=inspect

    def test_slide_host_user_widget_selection_and_resource_scope(self):
        for modern in (False,True):
            for trigger in ("A","D","U"):
                slide=dict(Trigger=trigger,Name="Deck",Grant=True,Resources=["../file"],Picture="image")
                report=self.check(widget(modern,trigger=trigger.encode()),Slide=slide)
                self.assertEqual(report["Applied"],["JavaScript"])
                self.assertEqual((report["asked"],report["selected"],report["started"]),(1,1,1))
                self.assertTrue(report["closed"] and report["marker"])
                self.assertEqual([base64.b64decode(v) for v in report["reads"]],[b"start content",b"local asset"])
                self.assertEqual(report["scene"],[1,1])
        slide=dict(Name="Deck",Grant=True)
        self.assertEqual(self.check(widget(root=b"image"),Slide=slide)["scene"],[1,1])
        self.check(widget(),Slide={**slide,"Resources":["file"]},fail=True)

    def test_slide_host_denial_before_decoding_and_blocked_events(self):
        denied=self.check(widget(grant=False),Slide=dict(Grant=False,Name="Deck"))
        self.assertEqual((denied["asked"],denied["selected"],denied["started"]),(1,0,0))
        self.assertEqual(denied["Blocked"],["JavaScript"])
        for data,name in [(widget(),"deck"),(widget(external=True),"Deck"),(widget(),None)]:
            missing=self.check(data,Slide=dict(Grant=True,Name=name))
            self.assertEqual((missing["selected"],missing["started"]),(1,0))
        self.check(widget(subtype=b"Link"),Slide=dict(Grant=True,Name="Deck"),fail=True)
        self.check(widget(trigger=b"PO"),Slide=dict(Trigger="PO",Grant=True,Name="Deck"),fail=True)
