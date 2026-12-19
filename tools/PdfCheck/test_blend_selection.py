"""Annex P and 11.7.2. Check both the chosen space and the composited values."""
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_icc as icc
import test_groups as groups
from test_image_extra import image
from test_validation import base
import test_fonts
from test_graphics_iso import inverse_cmyk
import test_output_intents as outputs

NORMAL = (b"[/CalRGB << /WhitePoint [.9642 1 .8249] "
          b"/Matrix [.436041 .222485 .01392 .385113 .716905 .097067 .143046 .060610 .713913] >>]")
SWAP = (b"[/CalRGB << /WhitePoint [.9642 1 .8249] "
        b"/Matrix [.143046 .060610 .713913 .385113 .716905 .097067 .436041 .222485 .01392] >>]")
RED = b"1 0 0 rg 0 0 120 90 re f"
DRAW = b"/XObject << /F 5 0 R >>"
RGB = b"/I true /CS /DeviceRGB"
FULL = b" 0 0 120 90 re f"


def page(content, space=b"", resources=b"", objects=None, modern=True, extra=b""):
    group = b"/Group << /S /Transparency "+(b"/CS "+space if space else b"")+b" >>"
    return base(content, {3:doc.page(group+b" /Resources << "+resources+b" >> "+extra),
                          **(objects or {})}, modern)


class TestBlendSelection(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = test_fonts.FontTests.render
    sample = outputs.TestOutputIntents.sample

    def trace(self,data,*args):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK,"group-colors",self.source,"1",*args],
                              capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,0,proc.stderr)
        entries = json.loads(proc.stdout)
        self.assertEqual([x["Index"] for x in entries],list(range(len(entries))))
        self.assertEqual(data,self.source.read_bytes())
        return entries

    def near(self,expected,point=(60,45),limit=2):
        actual = self.pixels.getpixel(point)
        self.assertLessEqual(max(abs(c-d) for c,d in zip(actual,expected)),limit,(actual,expected))

    def test_device_group_search_crosses_different_channel_counts(self):
        for modern in (False,True):
            data = page(b"/F Do",b"[/ICCBased 7 0 R]",DRAW,{
                5:groups.form(b"/Inner Do",b"/I true /CS /DeviceCMYK",b"/XObject << /Inner 6 0 R >>"),
                6:groups.form(RED,RGB), 7:core.stream(icc.swapped_rgb(),b"/N 3")},modern)
            trace = self.trace(data)
            self.assertEqual([r["Parent"] for r in trace],[None,0,1])
            self.assertEqual([r["ObjectNumber"] for r in trace],[3,5,6])
            self.assertEqual([r["Components"] for r in trace],[3,4,3])
            self.assertEqual(trace[-1]["Declared"],"DeviceRGB")
            self.assertEqual(trace[-1]["Selection"],"Ancestor" if modern else "Declared")
            self.assertEqual(trace[-1]["ProfileObject"],7 if modern else None)
            self.render(data)
            self.near((0,0,255) if modern else (255,0,0))

    def test_parent_inheritance_without_cs_and_nonisolated_layers(self):
        data = page(b"/F Do",SWAP,DRAW,{
            5:groups.form(b"/I Do",b"/I false",b"/XObject << /I 6 0 R >>"),
            6:groups.form(b"/J Do",b"/I true",b"/XObject << /J 7 0 R >>"),
            7:groups.form(RED,RGB)})
        trace = self.trace(data)
        self.assertEqual([g["Selection"] for g in trace],["Declared","Parent","Parent","Ancestor"])
        self.assertEqual([g["Isolated"] for g in trace],[True,False,True,True])
        self.assertEqual([g["Effective"] for g in trace],["CalRGB"]*4)
        self.render(data)
        self.near((0,0,255))

    def test_local_default_wins_and_nearest_scope_is_restored(self):
        # The same leaf is painted by a calibrated parent and by the page.
        resources = DRAW+b" /ColorSpace << /DefaultRGB "+SWAP+b" >>"
        data = page(b"/F Do",b"/DeviceRGB",resources,{
            5:groups.form(b"q 0 0 60 90 re W n /Local Do Q 60 0 60 90 re W n /Leaf Do",
                          b"/I true",b"/XObject << /Local 6 0 R /Leaf 7 0 R >>"),
            6:groups.form(b"/Leaf Do",RGB,b"/ColorSpace << /DefaultRGB "+NORMAL+
                          b" >> /XObject << /Leaf 7 0 R >>"),
            7:groups.form(RED,RGB)})
        trace = self.trace(data)
        self.assertEqual([r["Selection"] for r in trace],["Default","Parent","Default","Ancestor","Ancestor"])
        self.assertEqual([r["Parent"] for r in trace],[None,0,1,2,1])
        self.render(data)
        self.near((255,0,0),(30,45))
        self.near((0,0,255),(90,45))

    def test_wrong_component_default_and_named_valid_source(self):
        resources = b"/ColorSpace << /DefaultRGB [/CalGray << /WhitePoint [.9642 1 .8249] >>] /Sample /DeviceRGB >>"
        data = page(b"/F Do",SWAP,DRAW,{5:groups.form(RED,b"/I true /CS /Sample",resources)})
        leaf = self.trace(data)[1]
        self.assertEqual((leaf["Declared"],leaf["Selection"],leaf["Effective"]),("Sample","Ancestor","CalRGB"))
        self.render(data)
        self.near((0,0,255))

    def test_device_operators_images_indexed_and_shading_share_the_ancestor(self):
        shade = (b"<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 120 0] "
                 b"/Function << /FunctionType 2 /Domain [0 1] /N 1 /C0 [1 0 0] /C1 [1 0 0] >> >>")
        drawing = (b"1 0 0 rg 0 0 30 90 re f q 30 0 0 90 30 0 cm /A Do Q "
                   b"/IndexedRed cs 0 scn 60 0 30 90 re f 90 0 30 90 re W n /S sh")
        data = page(b"/F Do",b"[/ICCBased 8 0 R]",DRAW,{
            5:groups.form(drawing,b"/I false",b"/XObject << /A 6 0 R >> /Shading << /S 7 0 R >> "
                          b"/ColorSpace << /IndexedRed [/Indexed /DeviceRGB 0 <ff0000>] >>"),
            6:image(bytes([255,0,0]),b"/ColorSpace /DeviceRGB"),7:shade,8:core.stream(icc.swapped_rgb(),b"/N 3")})
        self.render(data)
        for x in (15,45,75,105):
            self.near((0,0,255),(x,45))

    def test_same_gray_child_sees_distinct_rgb_ancestors_for_a_shared_image(self):
        shared = b"/XObject << /G 7 0 R >>"
        data = page(b"q 0 0 60 90 re W n /A Do Q 60 0 60 90 re W n /B Do",b"/DeviceRGB",
                    b"/XObject << /A 5 0 R /B 6 0 R >>",{
                        5:groups.form(b"/G Do",b"/I true /CS "+NORMAL,shared),
                        6:groups.form(b"/G Do",b"/I true /CS "+SWAP,shared),
                        7:groups.form(b"120 0 0 90 0 0 cm /Image Do",b"/I true /CS /DeviceGray",
                                      b"/XObject << /Image 8 0 R >>"),
                        8:image(bytes([255,0,0]),b"/ColorSpace /DeviceRGB")})
        self.render(data)
        self.near((76,)*3,(30,45),4)
        self.near((28,)*3,(90,45),4)

    def test_page_output_condition_below_default_and_explicit_calibration(self):
        conditions = b"/OutputIntents ["+outputs.direct(5)+b"]"
        profile = {5:core.stream(icc.swapped_rgb(),b"/N 3")}
        for cs,resource,selection,colour in (
            (b"",b"","OutputIntent",(0,0,255)),
            (b"/DeviceRGB",b"","OutputIntent",(0,0,255)),
            (NORMAL,b"","Declared",(255,0,0)),
            (b"/DeviceRGB",b"/ColorSpace << /DefaultRGB "+NORMAL+b" >>","Default",(255,0,0))):
            data = page(RED,cs,resource,profile,extra=conditions)
            item = self.trace(data,"--output-intent","0")[0]
            self.assertEqual(item["Selection"],selection)
            self.assertEqual(item["ProfileObject"],5 if selection=="OutputIntent" else None)
            self.assertEqual(self.sample(data,0),colour)
        no_cs = page(RED)
        self.assertEqual(self.trace(no_cs)[0]["Selection"],"Device")
        self.render(no_cs)
        self.near((255,0,0))

    def test_cmyk_profile_identifies_device_and_named_inks_and_overprint(self):
        profile = icc.profile(b"CMYK",b"Lab ",{
            b"A2B0":icc.legacy_lut(16,lambda c,m,y,k: 1-.5*c-.3*m-.1*y-.1*k),
            b"B2A0":inverse_cmyk("mft2")},version=2)
        # A deliberately different alternate makes a lost process name visible.
        alternate = b"<< /FunctionType 2 /N 1 /Domain [0 1] /C0 [0 0 0 0] /C1 [0 0 0 0] >>"
        resources = (b"/ExtGState << /OP << /OPM 1 /op true >> >> "
                     b"/ColorSpace << /Ref [/ICCBased 5 0 R] /C [/Separation /Cyan /DeviceCMYK "+alternate+
                     b"] /N [/DeviceN [/Cyan] /DeviceCMYK "+alternate+b"] >>")
        drawing = (b"0 .5 0 0 k 0 0 120 90 re f /Ref cs 1 .5 0 0 scn 0 0 30 90 re f "
                   b"/OP gs 1 0 0 0 k 30 0 30 90 re f /C cs 1 scn 60 0 30 90 re f "
                   b"/N cs 1 scn 90 0 30 90 re f")
        data = page(drawing,b"[/ICCBased 5 0 R]",resources,{5:core.stream(profile,b"/N 4")})
        self.render(data)
        # L*=35. Its sRGB neutral is approximately 82.
        self.near((82,)*3,(15,45))
        expected = self.pixels.getpixel((15,45))
        for x in (45,75,105):
            self.near(expected,(x,45),1)

    def test_mask_starts_an_independent_hierarchy(self):
        mask = groups.form(b".5 g"+FULL,b"/I true /CS /DeviceGray")
        sets = b"/ExtGState << /M << /SMask << /S /Luminosity /G 5 0 R >> >> >>"
        space = b"[/CalGray << /WhitePoint [.9642 1 .8249] /Gamma 3 >>]"
        data = page(b"/M gs 0 g"+FULL,space,sets,{5:mask})
        active = self.trace(data)
        self.assertEqual([(g["Kind"],g["Parent"],g["Effective"]) for g in active],
                         [("Page",None,"CalGray"),("SoftMask",None,"DeviceGray")])
        self.render(data)
        self.near((127,)*3)

    def test_implicit_appearance_uses_page_space_and_version_upgrade(self):
        info = b"/Annots [5 0 R]"
        data = page(b"",SWAP,objects={
            1:doc.catalog(b"/Version /2.0"),
            5:b"<< /Type /Annot /Subtype /Square /Rect [0 0 120 90] /AP << /N 6 0 R >> >>",
            6:core.stream(RED,b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources << >>")},
            extra=info).replace(b"%PDF-2.0",b"%PDF-1.7")
        trace = self.trace(data)
        self.assertEqual([(g["Kind"],g["Effective"]) for g in trace],
                         [("Page","CalRGB"),("Appearance","CalRGB")])
        self.render(data)
        self.near((0,0,255))


if __name__ == "__main__":
    unittest.main()
