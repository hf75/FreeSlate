"""13.6.4.3 to 13.6.4.5. Exercise view colours, edges, lighting and alpha."""
import unittest
from PIL import Image

import test_pdf as core
from test_artwork import art, run, model, DEFAULT, POINTS
from test_prc import container, wire


class TestArtworkRendering(unittest.TestCase):
    setUp=core.TestImport.setUp

    def frames(self,views,entries=b"",data=None,prc=False,modern=True):
        source=art([DEFAULT+b" "+view for view in views],entries=entries,data=data,modern=modern)
        if prc: source=source.replace(b"/Subtype /U3D",b"/Subtype /PRC")
        files=[self.out/f"frame-{modern}-{i}.png" for i in range(len(views))]
        steps=["activate"]
        for i,path in enumerate(files):
            steps.extend([f"view:{i}",f"raw:200x160:{path}"])
        run(self.source,source,*steps)
        frames=[]
        for path in files:
            with Image.open(path) as im: frames.append(im.convert("RGBA"))
        return frames

    def test_artwork_background_extent_and_unsupported_space(self):
        for modern in (False,True):
            views=[b"/BG << /C [0 0 1] >>",b"/BG << /C [0 0 1] /EA true >>",
                   b"/BG << /CS /Future /C [1 0 0] >>"]
            local,entire,unknown=self.frames(views,b"/3DB [-25 -20 25 20]",modern=modern)
            self.assertEqual(local.getpixel((8,8))[3],0)
            self.assertEqual(local.getpixel((57,49)),(0,0,255,255))
            self.assertEqual(entire.getpixel((8,8)),(0,0,255,255))
            self.assertEqual(unknown.getpixel((57,49)),(255,255,255,255))

    def test_artwork_crease_threshold_and_colour_fallback(self):
        pts=[(-3,-3,3),(-3,3,3),(3,3,3),(3,-3,3)]
        data=model([(b"square",pts,[(0,1,2),(0,2,3)],(1,0,0))])
        base=b"/BG << /C [0 1 0] >> /RM << /Subtype /Illustration /AC [/DeviceGray 1] "
        views=[base+setting+b" >>" for setting in (b"/CV 0",b"/CV 1 /FC /BG",b"/FC /Future",
                                                    b"/FC [/DeviceGray .4]")]
        crease,flat,named,space=self.frames(views,b"/MK << /BG [0 0 1] >>",data)
        def centre(image):
            return {image.getpixel((x,y))[:3] for x in range(98,103) for y in range(78,83)}
        self.assertIn((0,0,0),centre(crease))
        self.assertEqual(centre(flat),{(0,255,0)})
        self.assertEqual(centre(named),{(0,0,255)})
        self.assertEqual(centre(space),{(0,255,0)})

    def test_artwork_transparent_hidden_wireframe_masks_depth_only(self):
        frame,=self.frames([b"/RM << /Subtype /HiddenWireframe /AC [/DeviceRGB 1 0 1] >>"],
                           b"/3DA << /Transparent true >>")
        self.assertEqual(frame.getpixel((100,80))[3],0)
        self.assertIn((255,0,255,255),set(frame.getdata()))

    def test_artwork_wireframe_colour_overrides_native_segments(self):
        views=[b"/RM << /Subtype /Wireframe /AC [/DeviceRGB 0 0 1] >>",
               b"/RM << /Subtype /ShadedWireframe /AC [/DeviceRGB 0 0 1] >>"]
        single,shaded=self.frames(views,data=container(wire()),prc=True)
        self.assertEqual(set(single.getdata())-{(255,255,255,255)},{(0,0,255,255)})
        self.assertNotIn((0,0,255,255),set(shaded.getdata()))
        self.assertTrue(any(r>g and r>b for r,g,b,_ in shaded.getdata()))

    def test_artwork_named_lighting_adds_ambient_colour(self):
        views=[b"/LS << /Subtype /"+name+b" >>" for name in (b"None",b"Hard",b"Headlamp",b"Future")]
        for modern in (False,True):
            data=model([(b"dark",POINTS,[(0,1,2)],(0,0,0))])
            frames=self.frames(views,data=data,modern=modern)
            for image,level in zip(frames,[0,128,26,0]):
                self.assertEqual(image.getpixel((100,80)),(level,level,level,255))
