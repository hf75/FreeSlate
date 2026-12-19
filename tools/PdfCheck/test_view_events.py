"""Actions, event order and transitions. Every external request terminates at the recording sink."""
import json
import subprocess
import unittest

from PIL import Image

import test_pdf as core
from test_navigation import two_pages
from test_appearance_iso import RED, GREEN, BLUE


def resources(extra=b""):
    return b"/Resources << >> " + extra


def activity():
    event = b"<< /S /Named /N /FirstPage >>"
    more = b"/AA << " + b" ".join(b"/"+k+b" "+event for k in b"PO PC PV PI".split()) + b" >> "
    js = b"<< /S /JavaScript /JS (PRIVATE) >>"
    pa = b"/AA << /O " + event + b"/C "+event+b">> "
    return two_pages(b"/OpenAction [3 0 R /Fit] /AA << /WC "+js+b" >>",
                     pa + b"/Annots [6 0 R]",{
        5:core.PAGE[:-2] + pa + b"/Annots [7 0 R] >>",
        6:b"<< /Subtype /Text /F 2 /Rect [20 20 80 80] " + more+b">>",
        7:b"<< /Subtype /Text /F 32 /Rect [20 20 80 80] " + more+b">>"})


def presentation(page2=b"", *, pages=b"", next_action=b"", loop=False):
    layer = b"/OCProperties << /OCGs [9 0 R] /D << /BaseState /OFF >> >>"
    default = b"/S /SetOCGState /State [/ON 9 0 R]"
    na = next_action or b"/S /Trans /Trans << /S /Dissolve /D .4 >> /Next << /S /SetOCGState /State [/OFF 9 0 R] >>"
    return two_pages(layer, b"/PresSteps 6 0 R /Dur 10 "+pages,{
        5:core.PAGE[:-2]+b"/Trans << /S /Wipe /Di 270 /D 1.5 >> " + page2 + b" >>",
        6:b"<< /Type /NavNode /Next 7 0 R /NA << "+default+b" >> >>",
        7:b"<< /Type /NavNode /Dur 3 /Prev 6 0 R /Next 8 0 R /NA << "+na+b" >> /PA << "+default+b" >> >>",
        8:b"<< /Type /NavNode /Prev 7 0 R /PA << "+default+b" >> >>",
        9:b"<< /Type /OCG /Name (Bullet) >>",
        **({6:b"<< /NA << /S /GoTo /D [5 0 R /Fit] >> >>",
            5:core.PAGE[:-2]+b"/PresSteps 10 0 R >>",10:b"<< /NA << /S /GoTo /D [3 0 R /Fit] >> >>"} if loop else {})})


def transition(style, before=core.RED, after=b"0 1 0 rg 0 0 120 90 re f"):
    return two_pages(b"",resources(),{
        4:core.stream(before),
        5:b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 6 0 R /Trans << /S /"+style+b" >> >>",
        6:core.stream(after)})


class TestActivity(unittest.TestCase):
    setUp = core.TestImport.setUp

    def replay(self,data,*steps,allow="-",failure=None):
        self.source.write_bytes(data)
        proc = core.probe("replay",self.source,allow,*steps,timeout=30)
        self.assertEqual(self.source.read_bytes(),data)
        if failure is not None:
            self.assertNotEqual(proc.returncode,0)
            self.assertIn(failure,proc.stderr)
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertNotIn(b"PRIVATE",proc.stdout)
        info = json.loads(proc.stdout)
        self.offered = info["offered"]
        self.received = info["received"]
        self.states = info["states"]
        return [s["outcome"] for s in self.states]

    def test_catalog_page_annotation_order_and_visible_spreads(self):
        items = self.replay(activity(),"view:0:1,2,2","view:1:2,1","view:2:1,2","view:2:2","close")
        events = [[(e["Trigger"],e["Page"]) for e in item["Events"]] for item in items]
        self.assertEqual(events,[
            [("OpenAction",1),("O",1),("PO",1),("PV",1),("PV",2)],[],
            [("PC",1),("C",1),("O",2),("PO",2)],[("PI",1)],
            [("PI",2),("PC",2),("C",2),("WC",2)]])
        self.assertEqual(items[0]["VisiblePages"],[1,2])
        self.assertEqual(items[-1]["Events"][-1]["Action"]["Blocked"],["JavaScript"])

    def test_document_initializers_obey_policy_once_in_tree_order(self):
        tree = b"/Names << /JavaScript << /Kids [6 0 R 7 0 R] >> >> /OpenAction [5 0 R /Fit]"
        a = b"<< /Names [(a) << /S /JavaScript /JS (PRIVATE) >>] >>"
        b = b"<< /Names [(b) << /S /JavaScript /JS 8 0 R >>] >>"
        data = two_pages(tree,b"",{6:a,7:b,8:core.stream(b"abc")})
        opened,again = self.replay(data,"view:0","view:1",allow="JavaScript")
        self.assertEqual([x["Trigger"] for x in opened["Events"]],["JavaScript","JavaScript","OpenAction"])
        self.assertEqual([x["ScriptLength"] for x in self.received],[7,3])
        self.assertEqual(opened["CurrentPage"],2)
        self.assertEqual(again["Events"],[])
        [blocked] = self.replay(data,"view:0",allow="URI")
        self.assertEqual(self.received,[])
        self.assertEqual(blocked["Events"][0]["Action"]["Blocked"],["JavaScript"])
        [local] = self.replay(data,"view:0")
        self.assertEqual([x["Trigger"] for x in local["Events"]],["OpenAction"])
        for kids in [b"7 0 R 6 0 R",b"6 0 R 6 0 R"]:
            self.replay(two_pages(tree.replace(b"6 0 R 7 0 R",kids),b"",{6:a,7:b,8:core.stream(b"abc")}),
                        "view:0",allow="JavaScript",failure=b"name tree")

    def test_host_gate_blocks_program_and_descendants(self):
        data = two_pages(b"/OpenAction << /S /JavaScript /JS (PRIVATE) /Next << /S /Named /N /LastPage >> >>",b"")
        for gate in ["-","URI","JavaScript"]:
            [item] = self.replay(data,"doc:OpenAction",allow=gate)
            if gate == "JavaScript":
                self.assertEqual(self.received[0]["ScriptLength"],7)
                self.assertEqual(item["Destination"]["Page"],2)
            else:
                self.assertEqual(item["Blocked"],["JavaScript"])
                self.assertEqual(self.received,[])
                self.assertIsNone(item["Destination"])
        self.assertEqual(self.offered[0]["Trigger"],"OpenAction")

    def test_remote_and_embedded_go_to_target_details(self):
        dst = b"/OpenAction << /S /GoToR /F (PRIVATE) /NewWindow true /D [4 /XYZ 5 null 2] /SD [(id) /Fit] "
        data = two_pages(dst+b"/Next << /S /GoToE /T << /R /P /T << /R /C /P 3 /A 2 >> >> /D /loc >> >>",b"")
        [item] = self.replay(data,"doc:OpenAction",allow="GoToR,GoToE")
        self.assertIsNone(item["Destination"])
        self.assertEqual(item["Applied"],["GoToR","GoToE"])
        remote, nested = self.received
        self.assertEqual(remote["FileLength"],7)
        self.assertTrue(remote["NewWindow"])
        self.assertEqual((remote["Destination"]["Page"],remote["Destination"]["Zoom"]),(5,2))
        self.assertEqual(remote["StructureId"],"aWQ=")
        self.assertEqual(nested["Action"]["Trigger"],"Next")
        self.assertEqual(nested["DestinationName"],"loc")
        self.assertTrue(nested["LegacyName"])
        self.assertEqual([x["Relation"] for x in nested["Targets"]],["P","C"])
        self.assertEqual(nested["Targets"][1]["PageIndex"],3)
        self.assertEqual(nested["Targets"][1]["AnnotationIndex"],2)

    def test_disjoint_host_capabilities_do_not_grant_script_access(self):
        data = two_pages(b"/OpenAction << /S /Launch /Win << /F (PRIVATE) /O (print) /P (PRIVATE) >> /Next ["
            b"<< /S /Rendition /OP 2 /AN 6 0 R /JS (PRIVATE) >> << /S /URI /URI (https://example.invalid/) >>"
            b"<< /S /SubmitForm /F << /FS /URL /F (https://example.invalid/) >> /Flags 4 /Fields [(x)] >>"
            b"<< /S /ImportData /F (PRIVATE) >> << /S /Thread /F (PRIVATE) /D 3 /B 2 >>] >>",
            b"/Annots [6 0 R]",{6:b"<< /Subtype /Screen /P 3 0 R /Rect [2 3 6 8] >>"})
        [item] = self.replay(data,"doc:OpenAction",allow="Launch,Rendition,URI,ImportData,SubmitForm,Thread")
        self.assertEqual(len(item["Applied"]),6)
        launch,media,uri,submit,imported,thread = self.received
        self.assertEqual(launch["Platforms"],[dict(Platform="Win",Operation="print",HasParameters=True)])
        self.assertIsNone(media["ScriptLength"])
        self.assertEqual(media["Media"]["Operation"],"Pause")
        self.assertEqual(media["Media"]["TargetObject"],6)
        self.assertIn("JavaScript",[x["Type"] for x in self.offered])
        self.assertGreater(uri["AddressLength"],0)
        self.assertEqual((submit["Fields"],submit["Flags"]),(["x"],4))
        self.assertEqual(imported["FileLength"],7)
        self.assertEqual((thread["Index"],thread["BeadIndex"]),(3,2))

    def test_media_movement_sound_and_command_arguments(self):
        data = two_pages(b"/OpenAction << /S /Sound /Sound 9 0 R /Volume -.5 /Synchronous true /Repeat true /Next ["
            b"<< /S /Movie /Operation /Stop /T (title) >> << /S /GoTo3DView /TA 6 0 R /V 1 >> "
            b"<< /S /RichMediaExecute /TA 7 0 R /TI 8 0 R /CMD << /C (Play) /A [1 (ok) true] >> >>] >>",
            b"/Annots [6 0 R 7 0 R]",{6:b"<< /Subtype /3D >>",7:b"<< /Subtype /RichMedia /RichMediaContent << /Configurations [<< /Instances [8 0 R] >>] >> >>",
              8:b"<< /Type /RichMediaInstance >>",9:core.stream(b"abc",b"/R 8000")})
        self.replay(data,"doc:OpenAction",allow="Sound,Movie,GoTo3DView,RichMediaExecute")
        audio,movie,view,command = [x["Media"] for x in self.received]
        self.assertEqual(audio["Volume"],-.5)
        self.assertTrue(audio["Repeat"])
        self.assertFalse(audio["Synchronous"])
        self.assertEqual((movie["Title"],movie["Operation"]),("title","Stop"))
        self.assertEqual((view["ViewIndex"],view["TargetObject"]),(1,6))
        self.assertEqual((command["InstanceObject"],command["Arguments"]),(8,[1,"ok",True]))

    def test_primary_nodes_transitions_timers_and_layer_restore(self):
        frames = self.replay(presentation(),"start:1","wait:2.99","wait:.02","back","forward","forward","stop")
        self.assertEqual([x and x["NodeObjectNumber"] for x in frames],[7,None,8,7,8,None,None])
        self.assertEqual([x["layers"] for x in self.states],[[True],[True],[False],[True],[False],[False],[False]])
        self.assertEqual(frames[0]["AdvanceAfterSeconds"],3)
        self.assertAlmostEqual(frames[2]["AdvanceAfterSeconds"],6.99)
        self.assertEqual(frames[2]["Transition"]["Style"],"Dissolve")
        self.assertEqual(frames[5]["Page"],2)
        self.assertEqual(frames[5]["Transition"]["DirectionDegrees"],270)
        self.replay(presentation(),"start:1","stop")
        self.assertEqual([x["layers"] for x in self.states],[[True],[False]])

    def test_node_boundaries_and_action_jumps(self):
        data = presentation(next_action=b"/S /GoTo /D [5 0 R /Fit]")
        items = self.replay(data,"start:1","forward","forward","back","jump:1","back","back")
        self.assertEqual([x and x["Page"] for x in items],[1,2,None,1,1,1,None])
        self.assertEqual(items[1]["Transition"]["DurationSeconds"],1.5)
        self.assertEqual(items[5]["NodeObjectNumber"],6)
        self.replay(presentation(loop=True),"start:1",failure=b"Cyclic")

    def test_page_and_node_clocks_are_independent(self):
        frames = self.replay(presentation(),"start:1","wait:12","wait:99","wait:2","wait:1")
        self.assertEqual([x and x["Page"] for x in frames],[1,1,2,None,None])
        timed = two_pages(b"",b"/Dur 0",{5:core.PAGE[:-2]+b"/Dur 2 >>"})
        items = self.replay(timed,"start:1","wait:0","wait:1.75","wait:.25","back")
        self.assertEqual([x and x["Page"] for x in items],[1,2,None,None,1])

    def frames(self,style,**kwargs):
        self.source.write_bytes(transition(style,**kwargs))
        target = self.out / (str(len(list(self.out.glob("*.bgra"))))+".bgra")
        proc = subprocess.run([*core.CHECK,"transition",self.source,target,"0",".25",".5",".75","1",".5"],
                              capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,0,proc.stderr)
        raw = target.read_bytes()
        n = 120*90*4
        self.assertEqual(len(raw),6*n)
        frames = [Image.frombytes("RGBA",(120,90),raw[i*n:i*n+n],"raw","BGRA").convert("RGB") for i in range(6)]
        self.assertEqual(frames[2].tobytes(),frames[-1].tobytes())
        return frames

    def test_twelve_styles_endpoints_and_progress(self):
        for style in b"Split Blinds Box Wipe Dissolve Glitter R Fly Push Cover Uncover Fade".split():
            with self.subTest(style):
                frames = self.frames(style)
                self.assertEqual(frames[0].getcolors(), [(10800,GREEN if style==b"R" else RED)])
                self.assertEqual(frames[4].getcolors(), [(10800,GREEN)])
                if style==b"Fade":
                    self.assertEqual(frames[2].getpixel((18,70)),(128,128,0))
                elif style!=b"R":
                    counts = [dict((c,n) for n,c in frame.getcolors()).get(GREEN,0) for frame in frames[:5]]
                    self.assertTrue(all(b>a for a,b in zip(counts,counts[1:])),counts)
                    self.assertLess(abs(counts[2]-(8100 if style==b"Box" else 5400)),250)

    def test_transition_direction_and_motion(self):
        for style,green,red in [
            (b"Wipe /Di 90",(17,68),(17,22)),(b"Wipe /Di 270",(24,32),(24,63)),
            (b"Wipe /Di 180",(87,30),(15,30)),(b"Box /M /O",(60,45),(117,40)),
            (b"Split /Dm /V /M /I",(110,46),(62,8)),(b"Blinds /Dm /V",(1,23),(14,23)),
            (b"Fly /M /I /Di /None /SS 0",(55,40),(116,40)),(b"Fly /M /O /Di /None /SS 0",(116,40),(55,40))]:
            frame = self.frames(style)[2]
            self.assertEqual(frame.getpixel(green),GREEN,style)
            self.assertEqual(frame.getpixel(red),RED,style)

    def test_push_cover_uncover_and_opaque_fly(self):
        a = b"1 0 0 rg 0 0 120 90 re f 0 0 1 rg 0 0 60 90 re f"
        b = b"0 1 0 rg 0 0 120 90 re f 0 0 1 rg 60 0 60 90 re f"
        for style,expected in [(b"Cover",(BLUE,RED)),(b"Push",(BLUE,BLUE)),(b"Uncover",(GREEN,BLUE))]:
            frame = self.frames(style,before=a,after=b)[2]
            self.assertEqual((frame.getpixel((20,40)),frame.getpixel((105,40))),expected)
        for flag,color in [(b"true",RED),(b"false",BLUE)]:
            frame = self.frames(b"Fly /B "+flag,before=a,after=core.RED)[2]
            self.assertEqual(frame.getpixel((20,40)),color)
