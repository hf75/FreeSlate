"""12.6.4.8–18 in PDF 2.0 and the equivalent PDF 1.7 operations."""
import unittest
import test_pdf as core
import test_document as doc
import test_navigation_validation as nav
import test_validation as checks
import test_view_events as events
from test_appearance_iso import paint

POINT=":1:0:25.75:22.125"
FALLBACK=b"/S /Rendition /OP 2 /AN 5 0 R /JS (PRIVATE)"


def screen(action,modern,owner=b"/P 3 0 R",listed=True):
    return nav.pdf(b"/OpenAction << "+action+b" >>",b"/Annots [5 0 R]" if listed else b"",{
        5:b"<< /Subtype /Screen /F 2 /Rect [2 3 6 8] /AP << /N 6 0 R >> "+owner+b" >>",6:paint(b"0 1 0")},modern)


def rich(arguments,instance=b"6",content=b"6"):
    return nav.pdf(b"/OpenAction << /S /RichMediaExecute /TA 5 0 R /TI "+instance+
        b" 0 R /CMD << /Type /RichMediaCommand /C (Play) /A "+arguments+b" >> >>",b"/Annots [5 0 R]",{
        5:b"<< /Subtype /RichMedia /RichMediaContent << /Configurations [<< /Instances ["+content+b" 0 R] >>] >> >>",
        6:b"<< /Type /RichMediaInstance >>",7:b"<< /Type /RichMediaInstance >>"},True)


class TestActionEffects(unittest.TestCase):
    setUp=core.TestImport.setUp
    replay=events.TestActivity.replay
    validate=checks.TestValidation.validate

    def test_intermediate_transition_sees_prior_operations_only(self):
        for modern in (False,True):
            source=nav.pdf(b"/OCProperties << /OCGs [5 0 R] /D << /Order [5 0 R] >> >> /OpenAction "
                b"<< /S /SetOCGState /State [/OFF 5 0 R] /Next [<< /S /Trans /Trans << /S /Wipe /D 1 >> >>"
                b" << /S /SetOCGState /State [/ON 5 0 R] >> << /S /Trans /Trans << /S /Dissolve /D .5 >> >>"
                b" << /S /SetOCGState /State [/Toggle 5 0 R] >>] >>",extra={
                3:doc.page(b"/Resources << /Properties << /layer 5 0 R >> >>"),
                4:core.stream(core.RED+b" /OC /layer BDC 0 0 1 rg 0 0 120 90 re f EMC"),
                5:b"<< /Type /OCG /Name (Blue) >>"},v20=modern)
            self.validate(source)
            result,frames=self.replay(source,"doc:OpenAction","capture")
            self.assertEqual(result["Applied"],["SetOCGState","Trans","SetOCGState","Trans","SetOCGState"])
            self.assertEqual([(x["Style"],x["page"],x["layers"],x["pixel"]) for x in frames],
                [("Wipe",1,[False],0xffff0000),("Dissolve",1,[True],0xff0000ff)])
            self.assertEqual(self.states[-1]["layers"],[False])

    def test_map_follows_release_action_and_each_successor(self):
        url=b"/S /URI /URI (../map#anchor) /IsMap true"
        for modern in (False,True):
            source=nav.pdf(b"/URI << /Base (https://example.invalid/a/b) >> /OpenAction << "+url+
                b" >>",b"/Annots [5 0 R]",{
                5:b"<< /Subtype /Link /Rect [10 10 110 80] /AP << /N 6 0 R >> /AA << /U << "+url+
                    b" /Next << "+url+b" >> >> /E << "+url+b" >> >> >>",6:paint(b"1 0 0")},modern)
            self.validate(source)
            self.replay(source,"doc:OpenAction","pointer:Press"+POINT,"pointer:Release"+POINT,allow="URI")
            plain=len("https://example.invalid/map#anchor")
            click=plain+len("?16,12")
            self.assertEqual([(x["Action"]["Trigger"],x["AddressLength"]) for x in self.received],
                [("OpenAction",plain),("E",plain),("U",click),("Next",click)])

    def test_sound_repeat_presence_overrides_sync(self):
        fields=b"/S /Sound /Sound 5 0 R /Synchronous true "
        for modern in (False,True):
            source=nav.action(fields+b"/Next [<< "+fields+b"/Repeat false >> << "+fields+b"/Repeat true >>]",
                {5:core.stream(b"\x00\x01",b"/R 11025")},modern)
            self.validate(source)
            self.replay(source,"doc:OpenAction",allow="Sound")
            self.assertEqual([(x["Media"]["Synchronous"],x["Media"]["Repeat"]) for x in self.received],
                [(True,False),(False,False),(False,True)])

    def test_hidden_rendition_must_still_belong_to_page(self):
        for modern in (False,True):
            source=screen(FALLBACK,modern)
            self.validate(source)
            self.replay(source,"doc:OpenAction",allow="Rendition")
            self.assertEqual(self.received[0]["Media"]["Operation"],"Pause")
            self.assertIsNone(self.received[0]["ScriptLength"])
            for altered in (screen(FALLBACK,modern,owner=b""),screen(FALLBACK,modern,listed=False)):
                blocked,=self.replay(altered,"doc:OpenAction",allow="Rendition,JavaScript")
                self.assertEqual(blocked["Blocked"],["Rendition"])
                self.assertEqual(self.received,[])

    def test_script_only_rendition_requires_second_consent(self):
        for modern in (False,True):
            source=nav.action(b"/S /Rendition /JS (PRIVATE)",v20=modern)
            self.validate(source)
            blocked,=self.replay(source,"doc:OpenAction",allow="Rendition")
            self.assertEqual(blocked["Blocked"],["Rendition"])
            self.assertEqual(self.received,[])
            self.replay(source,"doc:OpenAction",allow="Rendition,JavaScript")
            self.assertEqual(self.received[0]["ScriptLength"],7)

    def test_rich_command_typed_values_and_target_membership(self):
        for value,expected in [(b"true",[True]),(b"[0 .25 false (x)]",[0,.25,False,"x"])]:
            self.replay(rich(value),"doc:OpenAction",allow="RichMediaExecute")
            self.assertEqual(self.received[0]["Media"]["Arguments"],expected)
        for data in (rich(b"[null]"),rich(b"[[2]]"),rich(b"/foo"),rich(b"1",b"7")):
            blocked,=self.replay(data,"doc:OpenAction",allow="RichMediaExecute")
            self.assertEqual(blocked["Blocked"],["RichMediaExecute"])
            self.assertEqual(self.received,[])

    def test_action_uri_uses_original_address(self):
        from urllib.parse import quote
        for modern in (False,True):
            source=nav.action(b"/S /URI /URI (../chapter?id=2#mark)",v20=modern)
            denied,_,_,ok=self.replay(source,"doc:OpenAction","address:"+quote("https://example.invalid/a/b/input.pdf"),
                "doc:OpenAction","matches:URI:"+quote("https://example.invalid/a/chapter?id=2#mark"),allow="URI")
            self.assertEqual(denied["Blocked"],["URI"])
            self.assertTrue(ok)
            self.assertEqual(len(self.received),1)
            self.replay(source,"address:"+quote("file:///C:/a/b.pdf"),failure=b"Expected an absolute HTTP")

    def test_legacy_script_encodings_and_consent(self):
        from urllib.parse import quote
        for data,expected in [(b"PRIVATE\x80","PRIVATE\u2022"),(b"\xfe\xff"+'PRIVATE\u03b1'.encode("utf-16-be"),"PRIVATE\u03b1")]:
            for ref in (False,True):
                body=b"5 0 R" if ref else b"<"+data.hex().encode()+b">"
                source=nav.action(b"/S /JavaScript /JS "+body,{5:core.stream(data)} if ref else {})
                refused,=self.replay(source,"doc:OpenAction",allow="URI")
                self.assertEqual(refused["Blocked"],["JavaScript"])
                self.assertEqual(self.received,[])
                _,ok=self.replay(source,"doc:OpenAction","matches:JavaScript:"+quote(expected),allow="JavaScript")
                self.assertTrue(ok)

    def test_rendition_idle_controls_and_unavailable_player(self):
        from test_playback import inspect,screen,mr
        controls=(b"/AA << /D << /S /Rendition /OP 2 /AN 5 0 R >> "
                  b"/E << /S /Rendition /OP 3 /AN 5 0 R >> >>")
        source=screen(mr(),extra=controls)
        report=inspect(self,source,"act:1:0:D","act:1:0:E","act:1:0:A","act:1:0:E","act:1:0:D","act:1:0:D")
        rows=report["history"]
        self.assertEqual([x["which"] for x in rows],[-1,-1,0,0,0,0])
        self.assertEqual([x["items"][0]["State"] for x in rows[2:]],["Playing","Playing","Paused","Paused"])
        self.assertTrue(all(not x["outcome"]["Blocked"] for x in rows))
        unavailable=inspect(self,source,"act:1:0:A",Reject=[0])["history"][0]
        self.assertEqual(unavailable["which"],-1)
        self.assertEqual(unavailable["outcome"]["Blocked"],["Rendition"])
