"""ISO 32000 13.6. Locally generated, script-free ECMA-363 scenes."""
import hashlib
import json
from pathlib import Path
import struct
import subprocess
import unittest
from PIL import Image, ImageChops

import test_pdf as core
from test_associated import version2, spec
from test_document import page

CAM = b"/MS /M /C2W [1 0 0 0 1 0 0 0 1 0 0 0]"
ORTHO = b"/P << /Subtype /O /OB /H /OS 0.1 >>"
NORMAL = b"/Type /XObject /Subtype /Form /BBox [0 0 100 80]"
DEFAULT = CAM+b" "+ORTHO
POINTS = [(-3,-3,3), (0,3,3), (3,-3,3)]


def words(*numbers):
    return struct.pack("<"+"I"*len(numbers), *numbers)


def real(*numbers):
    return struct.pack("<"+"f"*len(numbers), *numbers)


def name(value):
    return struct.pack("<H", len(value))+value


def block(kind, data):
    return words(kind if kind > 255 else 0xffffff00+kind, len(data), 0)+data+b"\0"*(-len(data) % 4)


def chain(title, palette, *blocks):
    prefix = name(title)+words(palette, 0)
    return block(0x14, prefix+b"\0"*(-len(prefix) % 4)+words(len(blocks))+b"".join(blocks))


def transform(x=0, y=0, z=0):
    return real(1,0,0,0, 0,1,0,0, 0,0,1,0, x,y,z,1)


def model(pieces=None, motion=False):
    if pieces is None:
        pieces = [(b"face", POINTS, [(0,1,2)], (1,0,0))]
    root = name(b"root")+words(1)+name(b"")+transform()
    chunks = [chain(b"root", 0, block(0x21, root))]
    camera = name(b"camera")+words(1)+name(b"root")+transform(1,0,-1)+name(b"room")
    chunks.append(chain(b"camera", 0, block(0x24, camera+words(0)+real(.1,100,60,10,10,0,0)+words(0,0))))
    continuations = []
    for label, vertices, faces, rgb in pieces:
        titles = name(label)
        parent = titles+words(1)+name(b"root")+transform()
        blocks = [block(0x22, parent+titles+words(3)), block(0x45, titles+words(1,1,1,1)+titles)]
        if motion:
            blocks.append(block(0x43, titles+words(2,5)+real(1)+words(1)+titles+words(0)+real(0,1,0)))
            frames = b"".join(real(t,x,0,0,1,0,0,0,1,1,1) for t,x in ((0,0),(2,6)))
            chunks.append(block(0x56,titles+words(1)+real(1,1)+titles+words(2)+real(1,1)+frames))
        chunks.append(chain(label,0,*blocks))
        counts = words(len(faces),len(vertices),0,0,0,0)
        decl = titles+words(0,1)+counts+words(1,0,0,0,len(vertices),len(vertices),100,100,100)
        chunks.append(chain(label,1,block(0x31,decl+real(1,1,1,1,1,.9,.5,.985)+words(0))))
        chunks.append(block(0x53,titles+words(1,0,0x617,0x606,1,0,0)+titles))
        chunks.append(block(0x54,titles+words(0x3f)+real(0,0,0,*rgb,0,0,0,0,0,0,0,1)))
        data = b"".join(real(*v) for v in vertices)+b"".join(words(0,*face) for face in faces)
        continuations.append(block(0x3b,titles+words(0)+counts+data))
    items = b"".join(chunks+continuations)
    return block(0x00443355,words(0,4,36+sum(map(len,chunks)),36+len(items),0,106))+items


def art(views=(DEFAULT,), entries=b"", stream=b"", extra=None, other=b"", modern=True, data=None):
    raw = model() if data is None else data
    items = {3:page(b"/Resources << >> /Annots [5 0 R "+other+b"]"),
             5:b"<< /Type /Annot /Subtype /3D /NM (art) /Rect [10 5 110 85] /AP << /N 7 0 R >> "+entries+
               (b"" if b"/3DD" in entries else b" /3DD 6 0 R")+b" >>",
             6:core.stream(raw,b"/Type /3D /Subtype /U3D /VA ["+b" ".join(b"%d 0 R"%(8+i) for i in range(len(views)))+
                           b"] "+stream),
             7:core.stream(b"0 1 0 rg 0 0 100 80 re f",NORMAL)}
    for index, view in enumerate(views):
        items[8+index] = b"<< /Type /3DView /XN (V%d) "%index+view+b" >>"
    items.update(extra or {})
    return version2(items,b"") if modern else core.pdf(b"",items)


def run(source, data, *steps, index=0, allow=False, fail=False):
    source.write_bytes(data)
    p = subprocess.run([*core.CHECK,"artwork",source,str(index),"allow" if allow else "deny",*steps],
                        capture_output=True,timeout=60)
    if p.returncode != (2 if fail else 0) or source.read_bytes()!=data:
        raise AssertionError((p.returncode,p.stderr[:600]))
    if b"never_execute" in p.stdout:
        raise AssertionError("script payload disclosed")
    return None if fail else json.loads(p.stdout)


class TestArtwork(unittest.TestCase):
    setUp = core.TestImport.setUp

    def exercise(self, data, *steps, **kw):
        return run(self.source,data,*steps,**kw)

    def test_explicit_opt_in_unsupported_payload_and_active_page(self):
        raw = art(entries=b"/3DA << /A /PV /D /PI >>",stream=b"/OnInstantiate 9 0 R",
                  extra={9:core.stream(b"never_execute()",b"/Filter /NeverDecode")})
        pre, live, post = (self.out/f"{i}.png" for i in range(3))
        result = self.exercise(raw,"notify:1:1",f"page:{pre}","activate",f"page:{live}",
                               "notify:0:0",f"page:{post}")
        self.assertTrue(result["info"]["HasScript"])
        self.assertEqual([s["Status"] for s in result["log"]],["U"]*3+["I"]*2+["U"]*2)
        for file, color in [(pre,(0,255,0)),(live,(255,0,0)),(post,(0,255,0))]:
            with Image.open(file) as im:
                self.assertEqual(im.getpixel((60,45))[:3],color)
        bad = art(stream=b"/Filter /NeverDecode",entries=b"/3DA << /A /PV >>")
        self.assertFalse(self.exercise(bad,"notify:1:1")["log"][-1]["Active"])
        self.exercise(bad,"activate",fail=True)
        for payload in [b"not a model",model()[:-1],model()[:48]+words(0xffffffff)+model()[52:]]:
            with self.subTest(payload=len(payload)):
                self.exercise(art(data=payload),"activate",fail=True)

    def test_page_events_preserve_or_destroy_runtime_instance(self):
        raw = art(entries=b"/3DA << /A /PO /D /PC /DIS /I /NP true /TB false /Style /Windowed >>")
        result = self.exercise(raw,"notify:0:1","notify:1:1","visible:face:0","notify:0:1","notify:1:1",
                               "close",allow=True)
        log = result["log"]
        self.assertEqual([s["Status"] for s in log],["U","U","I","I","I","I","U"])
        self.assertFalse(log[-2]["poses"][-1]["Visible"])
        p = result["info"]["Presentation"]
        self.assertEqual((p["Style"],p["Toolbar"],p["NavigationPane"]),("Windowed",False,True))

    def test_reference_dictionary_controls_sharing_not_stream_identity(self):
        def annot(target):
            return b"<< /Subtype /3D /Rect [1 1 40 40] /AP << /N 7 0 R >> /3DD "+target+b" >>"
        raw = art(entries=b"/3DD 9 0 R",other=b"10 0 R 11 0 R 12 0 R",
                  extra={9:b"<< /3DD 6 0 R >>",10:annot(b"9 0 R"),11:annot(b"6 0 R"),12:annot(b"6 0 R")})
        result = self.exercise(raw,"activate","visible:face:0","open:1","activate","open:2","activate",
                               "visible:face:0","open:3","activate","open:0","deactivate","open:1","deactivate",
                               "activate")["log"]
        self.assertFalse(result[4]["poses"][-1]["Visible"])
        self.assertTrue(result[6]["poses"][-1]["Visible"])
        self.assertTrue(result[9]["poses"][-1]["Visible"])
        self.assertEqual([result[i]["Status"] for i in (11,13,14)],["I","U","I"])
        self.assertTrue(result[-1]["poses"][-1]["Visible"])

    def test_selectors_edition_fallback_and_path_matrices(self):
        opts = (DEFAULT, b"/MS /U3D /U3DPath [(root)(camera)] /IN (cam) "+ORTHO)
        params = dict(views=opts,stream=b"/DV /L")
        for selector,modern,wanted in [(b"/D",True,1),(b"/F",False,0),(b"1",False,1),(b"(cam)",True,1),
                                        (b"(V0)",True,0),(b"(V0)",False,1),(b"8 0 R",True,0)]:
            with self.subTest(selector=selector):
                result = self.exercise(art(entries=b"/3DV "+selector,modern=modern,**params),"activate","point:1:0:1")
                self.assertEqual(result["info"]["InitialView"],wanted)
                self.assertEqual(result["log"][-1]["value"]["X"],60 if wanted else 68)
        self.exercise(art((b"/MS /U3D /U3DPath (face)",)),"activate",fail=True)

    def test_default_perspective_oblique_center_box_and_near_far(self):
        p = CAM+b" /P << /Subtype /P /CS /XNF /N 1 /F 6 /FOV 90 /PS /Min >>"
        raw = art((p,CAM),entries=b"/3DB [-30 -10 10 20]")
        result = self.exercise(raw,"activate","point:1:1:3","point:0:0:.99","point:0:0:6",
                               "point:0:0:6.1","point:1.2:.9:1","point:1.8:0:1","view:1","point:1:0:2")["log"]
        value = result[2]["value"]
        self.assertAlmostEqual(value["X"],55)
        self.assertAlmostEqual(value["Y"],55)
        self.assertEqual([x["value"]["Visible"] for x in result[3:8]],[False,True,False,True,False])
        self.assertAlmostEqual(result[-1]["value"]["X"],60)
        self.exercise(art(entries=b"/3DB [0 0 90 40]"),fail=True)
        self.exercise(art((b"/MS /M /C2W [0 0 0 0 0 0 0 0 0 0 0 0]",)),"activate",fail=True)

    def test_node_change_last_wins_with_reset_and_inheritance(self):
        node = b"<< /N (root) /V false /O .2 /M [1 0 0 0 1 0 0 0 1 5 0 3] >>"
        raw = art((DEFAULT+b" /NA [<< /N (root) /O 1 >> ["+node+b"]] ",
                   DEFAULT+b" /NA [<< /N (face) /V true >>]", DEFAULT+b" /NR true"))
        a,b,c = self.exercise(raw,"activate","view:1","view:2")["log"][1:]
        self.assertFalse(a["poses"][-1]["Visible"])
        self.assertTrue(b["poses"][-1]["Visible"])
        self.assertEqual(b["poses"][-1]["Opacity"],.2)
        self.assertEqual(b["poses"][-1]["World"]["Origin"]["X"],5)
        self.assertEqual(c["nodes"],[])
        self.assertEqual(c["poses"][-1]["World"]["Origin"]["X"],0)

    def test_cross_sections_plane_orientation_ghost_and_defaults(self):
        cut = b" /SA [<< /O [null 0 90] /PO 0 /ST true /SC true /PV false >>]"
        for modern in [True,False]:
            result = self.exercise(art((DEFAULT+cut,),modern=modern),"activate","point:0:-1:3","point:0:1:3")
            section, = result["info"]["Views"][0]["Cuts"]
            self.assertAlmostEqual(section["Normal"]["Y"],1)
            self.assertEqual((section["Intersection"],section["Cap"]),(modern,modern))
            inside, outside = (s["value"] for s in result["log"][-2:])
            self.assertTrue(inside["Visible"])
            self.assertEqual((outside["Visible"],outside["Ghost"]),(modern,modern))

    def test_overlay_manual_navigation_view_object_identity_and_md5(self):
        overlay = DEFAULT+b" /O 10 0 R"
        def comment(target,view,checksum):
            return b"<< /Subtype /Text /Contents (test) /Rect [20 20 24 24] /ExData << /Type /ExData "+(
                b"/Subtype /Markup3D /3DA "+target+b" /3DV %d 0 R /MD5 <"%view+checksum+b"> >> >>")
        raw = art((overlay,overlay),other=b"11 0 R 12 0 R",
                  extra={10:core.stream(b"0 0 1 rg -1 -1 2 2 re f",b"/Type /XObject /Subtype /Form /BBox [-1 -1 1 1]"),
                         11:comment(b"(art)",8,hashlib.md5(model()).hexdigest().encode()),
                         12:comment(b"5 0 R",9,b"00"*16)})
        path = self.out/"frame.png"
        result = self.exercise(raw,"activate",f"file:{path}","nav:0:0:0:1:0:1","nav:0:0:0:-1:0:1",
                               "view:1","opacity:face:0.2")["log"]
        self.assertEqual(result[1]["ChangedComments"],[1])
        self.assertEqual([r["OverlayVisible"] for r in result],[False,True,True,False,False,True,False])
        self.assertEqual([[i["ObjectNumber"] for i in r["Comments"]] for r in result],
                         [[],[11],[11],[],[],[12],[]])
        with Image.open(path) as im:
            self.assertEqual(im.getpixel((50,40))[:3],(0,0,255))

    def test_keyframes_play_pause_and_terminal_state(self):
        raw = art(data=model(motion=True),stream=b"/AN << /Subtype /Linear /PC 2 /TM 2 >>")
        rows = self.exercise(raw,"activate","time:.5","pause","time:1","play","time:2")["log"]
        self.assertEqual([i["Status"] for i in rows],["U","L","L","I","I","L","I"])
        self.assertEqual([i["poses"][-1]["World"]["Origin"]["X"] for i in rows[1:]],[0,3,3,3,3,6])

    def test_measurement_units_projection_link_and_node_visibility(self):
        data = art((DEFAULT+b" /MA [9 0 R 11 0 R 12 0 R 13 0 R 14 0 R]",),
                   entries=b"/3DU << /TU (mm) /TSm 3 /TSn 2 /UU (cm) /USn 20 /DU (m) /DSm 2 /DSn 100 >>",
                   other=b"10 0 R",extra=measurements())
        path=self.out/"measure.png"
        r = self.exercise(data,"activate","distance:1000",f"file:{path}","visible:face:0")
        measures=r["info"]["Views"][0]["Measurements"]
        self.assertEqual(r["log"][2]["value"],3)
        self.assertEqual([m["Label"] for m in measures],["2.50 mm max","90.000°","note","3.000 cm","4.000 in"])
        self.assertEqual((measures[0]["CommentObject"],measures[0]["Comment"]),(10,"review"))
        self.assertEqual(r["log"][-1]["measurements"],["90.000°","note","3.000 cm","4.000 in"])
        self.assertGreater(path.stat().st_size,100)
        bad = art(entries=b"/3DU << /TSn 2 /USm 3 /DSn 4 >>")
        self.assertEqual(self.exercise(bad,"distance:1000")["log"][-1]["value"],1000)

    def test_rich_media_instance_state_and_script_exclusion(self):
        from test_media_resources import rich
        raw = rich(extra={8:core.stream(model(),b"/Type /EmbeddedFile /Subtype /model#2Fu3d"),
                          15:b"<< /Subtype /3D /Asset 7 0 R >>",
                          17:b"<< /XN (render) "+DEFAULT+
                             b" /NA [<< /N (face) /Instance 15 0 R /Data (local) >>] >>"})
        value = self.exercise(raw,"activate","node:face")
        self.assertEqual(value["info"]["Format"],"U3D")
        self.assertEqual(value["log"][-1]["value"],"bG9jYWw=")


def measurements():
    def md(entries):
        return b"<< /Type /3DMeasure /A1 [-1 -1 3] /TP [1 1 3] "+entries+b" >>"
    base = b" /AP [0 0 1] /A2 [1 -1 3] /TY [0 1 0]"
    return {9:md(b"/Subtype /LD3 /N1 (face) /V 2.5 /U (mm) /P 2 /UT ( max) /S 10 0 R"+base),
            10:b"<< /Subtype /Projection /Rect [5 5 10 10] /Contents (review) /AP << /N 7 0 R >> "
               b"/ExData << /Type /ExData /Subtype /3DM /M3DREF 9 0 R >> >>",
            11:md(b"/Subtype /AD3 /V 90 /TX [1 0 0] /D1 [0 1 0] /D2 [1 0 0]"+base),
            12:md(b"/Subtype /3DC /UT (note) /TB [12 2]"),
            13:md(b"/Subtype /PD3 /V 3 /U (cm) /D1 [0 1 0]"+base),
            14:md(b"/Subtype /RD3 /V 4 /U (in) /TX [1 0 0] /SC true"+base)}

class TestArtworkRaster(unittest.TestCase):
    setUp = core.TestImport.setUp

    def frame(self, raw, stem):
        p = self.out/(stem+".png")
        run(self.source,raw,"activate",f"raw:200x160:{p}")
        with Image.open(p) as image:
            return image.convert("RGBA")

    def test_intersecting_transparent_faces_depth_at_each_pixel(self):
        def net(reverse):
            red = [(-3,-3,1),(0,3,3),(3,-3,5)]
            green = [(-3,-3,5),(0,3,3),(3,-3,1)]
            parts = [(b"red",red,[(0,1,2)],(1,0,0)),(b"green",green,[(0,1,2)],(0,1,0))]
            return art((DEFAULT+b" /RM << /Subtype /Transparent /O .5 >>",),
                       data=model(parts[::-1] if reverse else parts))
        a,b = self.frame(net(False),"a"),self.frame(net(True),"b")
        self.assertIsNone(ImageChops.difference(a,b).convert("RGB").getbbox())
        self.assertEqual(a.getpixel((84,96)),(192,128,64,255))
        self.assertEqual(a.getpixel((116,96)),(128,192,64,255))

    def test_geometry_crosses_near_plane_and_annotation_margins(self):
        view = CAM+b" /P << /Subtype /P /CS /XNF /FOV 90 /N 1 /F 6 >>"
        data = model([(b"near",[(-5,-2,4),(0,1,-1),(5,-2,4)],[(0,1,2)],(1,0,0))])
        raw = art((view,),entries=b"/3DB [-25 -20 25 20]",data=data)
        image = self.frame(raw,"near")
        self.assertEqual(image.getpixel((100,100)),(255,0,0,255))
        self.assertEqual(image.getpixel((20,90))[3],0)
        self.assertEqual(image.getpixel((100,65)),(255,255,255,255))

    def test_fifteen_render_modes_and_thirteen_lighting_choices(self):
        modes = ("Solid SolidWireframe Transparent TransparentWireframe BoundingBox TransparentBoundingBox "
                 "TransparentBoundingBoxOutline Wireframe ShadedWireframe HiddenWireframe Vertices "
                 "ShadedVertices Illustration SolidOutline ShadedIllustration").split()
        lights = "Artwork None White Day Night Hard Primary Blue Red Cube CAD Headlamp Future".split()
        views = [DEFAULT+b" /RM << /Subtype /"+m.encode()+b" /FC [/DeviceRGB 0 0 1] >>" for m in modes]
        views += [DEFAULT+b" /LS << /Subtype /"+m.encode()+b" >>" for m in lights]
        commands = ["activate"]
        for i in range(len(views)):
            commands += [f"view:{i}",f"raw:200x160:{self.out}/{i}.png"]
        result = run(self.source,art(views),*commands)
        self.assertEqual(result["info"]["Views"][-1]["Lights"],"Artwork")
        inks = {}
        for i,label in enumerate(modes+lights):
            with Image.open(self.out/f"{i}.png") as file:
                image=file.convert("RGB")
                inks[label] = image.getpixel((100,80))
                self.assertGreater(sum(color!=(255,255,255) for color in image.getdata()),0,label)
        self.assertEqual(inks["Solid"],(255,0,0))
        self.assertEqual(inks["Illustration"],(0,0,255))
        self.assertEqual(inks["Transparent"],(255,128,128))
        self.assertEqual(inks["Vertices"],(255,255,255))
        self.assertEqual(inks["Wireframe"],(255,255,255))
        self.assertEqual(inks["Artwork"],inks["Future"])
        self.assertNotEqual(inks["Headlamp"],inks["Day"])

    def test_cross_section_cap_and_ghost_of_removed_side(self):
        vertices = [(x,y,z) for z in [2,6] for y in [-2,2] for x in [-2,2]]
        faces = [(0,2,3),(0,3,1),(4,5,7),(4,7,6),(0,1,5),(0,5,4),(2,6,7),(2,7,3),
                 (0,4,6),(0,6,2),(1,3,7),(1,7,5)]
        cube = model([(b"box",vertices,faces,(1,0,0))])
        section = b" /SA [<< /O [180 0 null] /C [0 0 4] /PO 0 /IV false /SC true >>]"
        visible = self.frame(art((DEFAULT+section,),data=cube),"cap")
        self.assertEqual(visible.getpixel((100,80))[:3],(255,0,0))
        half = b" /SA [<< /O [null 0 0] /IV false /PV false /ST true >>]"
        image = self.frame(art((DEFAULT+half,)),"ghost")
        self.assertEqual(image.getpixel((84,96)),(255,0,0,255))
        self.assertEqual(image.getpixel((116,96)),(255,128,128,255))

    def test_action_standalone_view_default_and_wrap_within_array(self):
        def command(v, target=b"5 0 R"):
            return b"<< /S /GoTo3DView /TA "+target+b" /V "+v+b" >>"
        actions = (b"/A "+command(b"<< /XN (Detail) "+DEFAULT+b" /NA [<< /N (face) /O 0.75 >>] >>")+
                   b" /AA << /U "+command(b"/N")+b" /D "+command(b"/P")+b" /E "+command(b"(V0)")+
                   b" /X "+command(b"/F", b"3 0 R")+b" >>")
        seq = ["A","U","U","U","U","D","E","X"]
        data = art((DEFAULT, DEFAULT, DEFAULT), entries=actions, stream=b"/DV 1")
        log = run(self.source,data,*["action:1:0:"+tag for tag in seq])["log"][1:]
        self.assertEqual([row["value"] for row in log], [True]*7+[False])
        self.assertEqual([row["View"] for row in log], [None,1,2,0,1,0,0,0])
        self.assertEqual(log[0]["currentName"], "Detail")
        self.assertEqual(log[0]["poses"][-1]["Opacity"], .75)

    def test_invalid_selector_never_opens_artwork(self):
        for v in (b"0.0",b"(unknown)", b"<< /IN (No XN) >>",b"<< /Type /Action /XN (No) >>"):
            raw = art(entries=b"/A << /S /GoTo3DView /TA 5 0 R /V "+v+b" >>", stream=b"/Filter /NeverDecode")
            last = run(self.source,raw,"action:1:0:A")["log"][-1]
            self.assertFalse(last["value"])
            self.assertFalse(last["Active"])
