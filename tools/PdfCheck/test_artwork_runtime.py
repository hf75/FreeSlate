"""13.6.1 to 13.6.3. Opt-in 3D runtime with synthetic node updates."""
import unittest
import zlib

import test_pdf as core
from test_artwork import art, run, model


def scripted(activation=b"L",deactivation=b"U",modern=True,stream=None,shared=False,moving=False):
    data=b"\x00\x01\x02\xff"
    entries=b"/3DA << /AIS /"+activation+b" /DIS /"+deactivation+b" >>"
    extra={9:stream or core.stream(zlib.compress(data),b"/Filter /FlateDecode")}
    if shared:
        entries+=b" /3DD 10 0 R"
        extra[10]=b"<< /Type /3DRef /3DD 6 0 R >>"
        extra[11]=(b"<< /Type /Annot /Subtype /3D /Rect [20 10 115 85] /3DD 10 0 R "
                   b"/AP << /N 7 0 R >> /3DA << /AIS /L /DIS /U >> >>")
    return art(entries=entries,stream=b"/OnInstantiate 9 0 R"+(b" /AN << /Subtype /Linear /PC 1 >>" if moving else b""),
               data=model(motion=moving),modern=modern,extra=extra,other=b"11 0 R" if shared else b"")


class TestArtworkRuntime(unittest.TestCase):
    setUp=core.TestImport.setUp

    def trace(self,data,*steps):
        return run(self.source,data,*steps)["log"]

    def test_artwork_runtime_explicit_grant_precedes_local_program(self):
        for modern in (False,True):
            source=scripted(modern=modern,stream=core.stream(b"never_execute()",b"/Filter /NeverDecode"))
            untouched=self.trace(source,"activate","time:2")[-1]
            self.assertEqual((untouched["Status"],untouched["script"]),("I",None))
            denied=self.trace(source,"runtime:deny","activate","time:2")[-1]
            self.assertEqual((denied["Status"],denied["script"]["Asked"],denied["script"]["Created"]),("I",1,0))
            run(self.source,source,"runtime:yes","activate",fail=True)
            external=scripted(modern=modern,stream=core.stream(b"\x00\x01\x02\xff",b"/F (untrusted.js)"))
            run(self.source,external,"runtime:yes","activate",fail=True)
            run(self.source,scripted(),"runtime:reenter","activate",fail=True)

    def test_artwork_runtime_initial_live_and_uninstantiated_states(self):
        source=scripted(activation=b"I",deactivation=b"I")
        rows=self.trace(source,"runtime:yes","activate","time:3","play","time:2","pause",
                        "time:0","deactivate","activate","dispose")
        self.assertEqual([x["Status"] for x in rows[2:]],["I","I","L","L","I","I","I","I","U"])
        self.assertEqual(rows[2]["poses"][-1]["Opacity"],.35)
        self.assertEqual(rows[3]["script"]["Frames"],0)
        self.assertTrue(rows[4]["ScriptPlaying"])
        self.assertFalse(rows[5]["poses"][-1]["Visible"])
        self.assertFalse(rows[7]["poses"][-1]["Visible"])
        self.assertEqual(rows[-1]["script"],dict(Asked=1,Created=1,Frames=1,Released=1))
        rows=self.trace(scripted(modern=False),"runtime:yes","activate","time:2","deactivate","activate")
        self.assertEqual(rows[-2]["Status"],"U")
        self.assertEqual(rows[-1]["script"],dict(Asked=2,Created=2,Frames=1,Released=1))
        self.assertTrue(rows[-1]["poses"][-1]["Visible"])
        static=self.trace(scripted(),"runtime:static","activate","play","time:1")[-1]
        self.assertEqual((static["Status"],static["script"]["Frames"]),("I",0))

    def test_artwork_runtime_shared_context_and_inactive_live_tick(self):
        rows=self.trace(scripted(shared=True),"runtime:yes","activate","open:1","runtime:same","activate",
                        "time:2","open:0","deactivate","open:1","deactivate")
        self.assertEqual(rows[5]["script"]["Created"],1)
        self.assertFalse(rows[7]["poses"][-1]["Visible"])
        self.assertEqual((rows[8]["Status"],rows[-1]["Status"]),("L","U"))
        self.assertEqual(rows[-1]["script"]["Released"],1)
        rows=self.trace(scripted(deactivation=b"L"),"runtime:yes","activate","deactivate","script:2","activate")
        self.assertFalse(rows[4]["Active"])
        self.assertEqual(rows[4]["Status"],"L")
        self.assertFalse(rows[5]["poses"][-1]["Visible"])
        self.assertEqual(rows[5]["script"]["Created"],1)

    def test_artwork_runtime_rejects_bad_frames_and_keeps_script_after_keyframes(self):
        rows=self.trace(scripted(),"runtime:invalid","activate","reject-frame")
        self.assertTrue(rows[-1]["value"])
        self.assertEqual(rows[-1]["nodes"],rows[-2]["nodes"])
        self.assertEqual(rows[-1]["poses"],rows[-2]["poses"])
        rows=self.trace(scripted(moving=True),"runtime:yes","activate","time:3","time:4")
        self.assertTrue(rows[2]["Playing"])
        self.assertFalse(rows[3]["Playing"])
        self.assertTrue(rows[4]["ScriptPlaying"])
        self.assertEqual((rows[4]["Status"],rows[4]["script"]["Frames"]),("L",2))
