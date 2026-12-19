"""ISO 32000-2 13.6. Distinguish model, view and page colour definitions."""
import unittest
from PIL import Image

import test_pdf as core
from test_document import page
from test_artwork import DEFAULT, run
from test_icc import profile, swapped_rgb
from test_media_validation import artwork
import test_validation as checks

ICC = b"[/ICCBased 10 0 R]"
RED = b" /BG << /CS /DeviceRGB /C [1 0 0] >>"
SWAP = b"[/CalRGB << /WhitePoint [.9642 1 .8249] /Matrix [.143046 .06061 .713913 .385113 .716905 .097067 .436041 .222485 .013920] >>]"


def scene(space=b"/DeviceRGB", view=RED, entries=b"", default=None, rgb=None, ref=False):
    items = {9:b"null",10:b"null"} if ref else {9:b"null"}
    if default is not None:
        items[3] = page(b"/Resources << /ColorSpace << /DefaultRGB "+default+b" >> >> /Annots [5 0 R]")
    if rgb is not None:
        items[10] = core.stream(rgb,b"/N 3")
    if ref:
        entries += b" /3DD 11 0 R"
        items[11] = b"<< /Type /3DRef /3DD 6 0 R >>"
    return artwork((DEFAULT+view,),entries,b"/ColorSpace "+space,items)


class TestArtworkColors(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def frame(self, data, page_image=False):
        target = self.out/f"frame{len(list(self.out.glob('frame*.png')))}.png"
        step = f"page:{target}" if page_image else f"file:{target}"
        run(self.source,data,"activate",step)
        with Image.open(target) as im:
            return im.convert("RGB")

    def color(self, image, point, expected):
        self.assertLessEqual(max(abs(x-y) for x,y in zip(image.getpixel(point),expected)),2,
                             (point,image.getpixel(point),expected))

    def test_artwork_model_profile_leaves_view_in_device_rgb(self):
        for space, data in [(SWAP,None), (ICC,swapped_rgb())]:
            with self.subTest(space=space):
                raw = scene(space,rgb=data)
                self.validate(raw)
                frame = self.frame(raw)
                self.color(frame,(50,40),(0,0,255))
                self.color(frame,(4,4),(255,0,0))

    def test_artwork_device_rgb_follows_page_default_even_through_reference(self):
        for space,expected in [(b"/DeviceRGB",(0,0,255)),(SWAP,(0,0,255))]:
            frame = self.frame(scene(space,default=ICC,rgb=swapped_rgb(),ref=True))
            self.color(frame,(50,40),expected)
            self.color(frame,(4,4),(0,0,255))
        explicit = self.frame(scene(SWAP,default=ICC,rgb=swapped_rgb(),view=b" /BG << /C [0 0 1] >>"))
        self.color(explicit,(50,40),(0,0,255))
        self.color(explicit,(4,4),(255,0,0))

    def test_artwork_converts_translucent_face_before_composition(self):
        frame = self.frame(scene(ICC,RED+b" /RM << /Subtype /Transparent /O .5 >>",rgb=swapped_rgb()))
        self.color(frame,(50,40),(128,0,128))
        self.color(frame,(4,4),(255,0,0))

    def test_artwork_view_colors_override_material(self):
        for kind in (b"Illustration",b"SolidWireframe",b"Wireframe",b"Vertices"):
            with self.subTest(kind=kind):
                rm = b" /RM << /Subtype /"+kind+b" /FC [/DeviceRGB 1 0 0] /AC [/DeviceRGB 1 0 0] >>"
                frame = self.frame(scene(SWAP,view=rm),page_image=True)
                pixels = {rgb for _,rgb in frame.getcolors(10000)}
                self.assertTrue(any(r>g+8 and r>b+8 for r,g,b in pixels),sorted(pixels)[:4])
                if kind != b"SolidWireframe":
                    self.assertTrue(all(b<=r for r,g,b in pixels))
                else:
                    self.color(frame,(60,45),(0,0,255))

    def test_active_artwork_bypasses_appearance_compositing_parameters(self):
        attrs = (b"/C [1 1 0] /IC [1 0 1] /Border [0 0 12] /BS << /W 7 >> "
                 b"/BE << /S /C /I 1 >> /BM /Screen /CA 0 /ca 0")
        frame = self.frame(scene(SWAP,entries=attrs),page_image=True)
        self.color(frame,(60,45),(0,0,255))
        self.color(frame,(14,9),(255,0,0))

    def test_artwork_validates_complete_calibrated_definitions(self):
        for ref in (False,True):
            self.validate(scene(b"[/CalRGB << >>]",ref=ref),"color.white")
            self.validate(scene(b"[/CalRGB << /WhitePoint [1 1 1] /Matrix [1] >>]",ref=ref),"color.matrix")

    def test_artwork_requires_rgb_icc_data_not_just_three_channels(self):
        self.validate(scene(ICC,rgb=swapped_rgb(),ref=True))
        self.validate(scene(ICC,rgb=b"no profile"),"color.icc.header")
        self.validate(scene(ICC,rgb=profile(b"Lab ",b"XYZ ",{}),ref=True),"media.rgbProfile")
