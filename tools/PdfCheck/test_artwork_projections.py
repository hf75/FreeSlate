"""13.6.4.1 and 13.6.4.2. View cameras and projection geometry."""
import unittest
import test_pdf as core
import test_validation as checks
from test_artwork import art, run, CAM, DEFAULT, ORTHO
from test_media_validation import artwork


class TestArtworkProjections(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def test_artwork_automatic_clipping_refits_model_depth(self):
        p=CAM+b" /P << /Subtype /P /CS /ANF /FOV 90 /N 100 /F 200 >>"
        shifted=p+b" /NA [<< /N (face) /M [1 0 0 0 1 0 0 0 1 0 0 27] >>]"
        source=art((p,shifted,p+b" /NR true"))
        rows=run(self.source,source,"activate","point:0:0:3","point:0:0:30","view:1",
                 "point:0:0:30","point:0:0:3","view:2","point:0:0:3")["log"]
        self.assertEqual([rows[i]["value"]["Visible"] for i in [2,3,5,6,8]],[True,False,True,False,True])
        first,moved,last=(rows[i]["Projection"] for i in (1,4,7))
        self.assertTrue(first["Automatic"])
        self.assertTrue(0<first["Near"]<3<first["Far"]<moved["Far"])
        self.assertTrue(moved["Near"]<30<moved["Far"])
        self.assertEqual(first,last)
        shared=art((p,shifted),entries=b"/3DD 10 0 R",other=b"11 0 R",extra={
            10:b"<< /Type /3DRef /3DD 6 0 R >>",
            11:b"<< /Subtype /3D /Rect [1 1 40 40] /AP << /N 7 0 R >> /3DD 10 0 R /3DV 1 >>"})
        log=run(self.source,shared,"activate","open:1","activate","open:0","point:0:0:30")["log"]
        self.assertEqual(log[-1]["Projection"],moved)
        self.assertTrue(log[-1]["value"]["Visible"])

    def test_artwork_orthographic_scale_and_binding(self):
        bindings=[(b"/W",5),(b"/H",4),(b"/Min",4),(b"/Max",5),(b"/Absolute",.05)]
        views=[CAM+b" /P << /Subtype /O /OS .05 /CS /XNF /F 6 /OB "+b+b" >>" for b,_ in bindings]
        steps=["activate"]
        for i in range(len(views)):
            steps.extend([f"view:{i}","point:1:0:0","point:1:0:5","point:1:0:7"])
        log=run(self.source,art(views),*steps)["log"]
        for i,(_,delta) in enumerate(bindings):
            near,far,clipped=(log[3+4*i+j]["value"] for j in range(3))
            self.assertAlmostEqual(near["X"],60+delta)
            self.assertAlmostEqual(far["X"],60+delta)
            self.assertTrue(near["Visible"] and far["Visible"] and not clipped["Visible"])

    def test_artwork_perspective_diameter_and_rectangle(self):
        base=CAM+b" /P << /Subtype /P /FOV 90 /CS /XNF /N 1 /PS "
        views=[base+ps+b" >>" for ps in [b"10",b"/W",b"/H",b"/Min",b"/Max"]]
        steps=["activate","point:4:0:1","point:11:0:1"]
        for i in range(5): steps.extend([f"view:{i}","point:1:0:2"])
        rows=run(self.source,art(views),*steps)["log"]
        self.assertTrue(rows[2]["value"]["Visible"])
        self.assertFalse(rows[3]["value"]["Visible"])
        for i,delta in enumerate([2.5,25,20,20,25]):
            self.assertAlmostEqual(rows[5+2*i]["value"]["X"],60+delta)
        self.assertIsNone(rows[-1]["Projection"]["Far"])

    def test_artwork_orbit_and_view_path_advice(self):
        source=art((DEFAULT+b" /CO 3",DEFAULT))
        log=run(self.source,source,"activate","nav:90:0:0:0:0:1","point:0:0:3",
                "view:1","nav:90:0:0:0:0:1","point:0:0:3")["log"]
        for i in (3,6):
            point=log[i]["value"]
            self.assertAlmostEqual(point["X"],60)
            self.assertAlmostEqual(point["Y"],45)
            self.assertAlmostEqual(point["Z"],3)
            self.assertTrue(point["Visible"])
        for modern in (False,True):
            for path,array in [(b"[(root)(camera)]",True),(b"(camera)",False)]:
                self.validate(artwork((b"/MS /U3D /U3DPath "+path+b" "+ORTHO,),modern=modern))
                self.assertEqual("ArtworkPath" in {i["Code"] for i in self.report["PortabilityAdvice"]},array)
