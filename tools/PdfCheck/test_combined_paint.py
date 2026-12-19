"""ISO 32000-1/-2 11.7.4.4. The overlap belongs to one graphics object."""
import unittest

import test_pdf as core
import test_plates as printing
import test_text_effects as text
import test_document as doc
import test_validation as checks

STATES = (b"/Same << /OP true /op true /OPM 1 /ca .4 /CA .4 >> "
          b"/Diff << /OP true /op true /OPM 1 /ca .4 /CA .5 >> "
          b"/Fill << /OP false /op true /OPM 1 /ca .4 /CA .5 >> "
          b"/Stroke << /OP true /op false /OPM 1 /ca .4 /CA .4 >> "
          b"/Clear << /OP true /op true /OPM 1 /ca .4 /CA 0 >> "
          b"/Opaque << /OP true /op true /OPM 1 /ca .4 /CA 1 >> "
          b"/OpaqueBoth << /OP true /op true /OPM 1 /ca 1 /CA 1 >>")
BACKGROUND = b".2 .3 0 0 k 0 0 120 90 re f "
COLOR = b"1 .6 0 0 k 0 .4 0 0 K 8 w "
PAGE = b"/Group << /S /Transparency /I true /CS /DeviceCMYK >>"


def document(body,modern,group=True,extra=b""):
    resources = b"/Resources << /ExtGState << "+STATES+extra+b" >> >>"
    return checks.base(BACKGROUND+COLOR+body,{3:doc.page(resources+(PAGE if group else b""))},v20=modern)


class TestCombinedPaint(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    plate = printing.TestPlateRendering.plate

    def close(self,actual,levels):
        for got,want in zip(actual,levels,strict=True):
            self.assertAlmostEqual(got,want*255,delta=1.5,msg=(actual,levels))

    def check_plates(self,pdf,coords,cyan,magenta):
        for name,levels in zip(("Cyan","Magenta"),(cyan,magenta)):
            img = self.plate(pdf,name)
            self.close([255-img.getpixel(p) for p in coords],levels)

    def test_equal_overprint_applies_opacity_once_in_all_four_path_operators(self):
        drawing = b"/Same gs "+b" ".join(b"%d 15 20 60 re "%x+op for x,op in zip(range(5,120,30),(b"B",b"B*",b"b",b"b*")))
        for modern in (False,True):
            for native in (False,True):
                pdf = document(drawing,modern,native)
                self.check_plates(pdf,[(x+i,40) for x in range(5,120,30) for i in (2,10)], [.52,.52]*4,[.34,.42]*4)
                self.render(pdf)
                for x in range(5,120,30):
                    self.close(self.rgb.getpixel((x+2,40)),(.48,.66,1))

    def test_unequal_constants_or_only_one_overprint_knock_out_fill(self):
        names = [b"Diff",b"Fill",b"Stroke",b"Clear",b"Opaque",b"OpaqueBoth"]
        drawing = b" ".join(b"/%s gs %d 15 12 60 re B"%(n,5+20*i) for i,n in enumerate(names))
        for modern in (False,True):
            for native in (False,True):
                pdf = document(drawing,modern,native)
                self.check_plates(pdf,[(7+20*i,40) for i in range(6)],
                                  [.2,.1,.2,.2,.2,1],[.35,.35,.34,.3,.4,.4])
                self.render(pdf)
                for i,(c,m) in enumerate(zip((.2,.1,.2,.2,.2,1),(.35,.35,.34,.3,.4,.4))):
                    self.close(self.rgb.getpixel((7+20*i,40)),(1-c,1-m,1))

    def test_separate_paints_still_composite_twice(self):
        for native in (False,True):
            pdf = document(b"/Same gs 20 15 60 60 re f 20 15 60 60 re S",True,native)
            self.check_plates(pdf,[(22,40),(50,40)],[.52,.52],[.412,.42])

    def test_outer_blend_mode_applies_to_the_combined_source(self):
        extra = b"/M << /OP true /op true /OPM 1 /ca .5 /CA .5 /BM /Multiply >>"
        for native in (False,True):
            pdf = document(b"/M gs 20 15 60 60 re B",True,native,extra)
            # M is 0.3 on the backdrop and 0.4 on the stroke. The overlapping
            # 0.6 fill cannot affect the composited stroke colour.
            self.check_plates(pdf,[(22,40),(50,40)],[.6,.6],[.44,.51])

    def test_text_rendering_modes_two_and_six_ignore_text_knockout_setting(self):
        for modern in (False,True):
            for tk in (b"true",b"false"):
                content = (BACKGROUND+COLOR+b"/H gs BT /F 40 Tf 10 5 Td 2 Tr (B) Tj 40 0 Td 6 Tr (B) Tj ET")
                # Rebuild with the same embedded test font and an explicit
                # graphics state, preserving all cross-reference offsets.
                objects = {3:doc.page(b"/Resources << /Font << /F 5 0 R >> /ExtGState << /H << "
                    b"/TK "+tk+b" /OP true /op true /OPM 1 /ca .4 /CA .4 >> >> >>"),
                    5:b"<< /Type /Font /Subtype /Type1 /BaseFont /Shapes /FirstChar 65 "
                      b"/LastChar 66 /Widths [800 800] /FontDescriptor 6 0 R >>",
                    6:text.details(b"Shapes")[:-2]+b"/FontFile3 7 0 R >>",
                    7:core.stream(text.fonts.cff(),b"/Subtype /Type1C")}
                pdf = checks.base(content,objects,v20=modern)
                self.check_plates(pdf,[(16,70),(25,70),(56,70),(65,70)],[.52]*4,[.34,.42,.34,.42])

    def test_opaque_mixed_overprint_matches_separate_path_paints(self):
        # ISO 32000-2 EC3 #103 distinguishes the opaque imaging case.
        # The zero-cyan stroke preserves the cyan painted by the fill.
        extra=b"/Pen << /OP true /op false /OPM 1 >>"
        for modern in (False,True):
            for op in (b"B",b"B*",b"b",b"b*"):
                body=b"/Pen gs 20 15 60 60 re "+op+b" 90 15 20 60 re f 90 15 20 60 re S"
                pdf=document(body,modern,False,extra)
                self.check_plates(pdf,[(18,40),(22,40),(40,40),(88,40),(92,40),(100,40)],
                                  [.2,1,1,.2,1,1],[.4,.4,.6,.4,.4,.6])
                self.render(pdf)
                self.close(self.rgb.getpixel((22,40)),(0,.6,1))

    def test_transparency_group_uses_knockout_for_one_flag_even_at_unit_alpha(self):
        extra=b"/Pen << /OP true /op false /OPM 1 >>"
        for modern in (False,True):
            pdf=document(b"/Pen gs 20 15 60 60 re B",modern,True,extra)
            self.check_plates(pdf,[(18,40),(22,40),(40,40)],[.2,.2,1],[.4,.4,.6])
            self.render(pdf)
            self.close(self.rgb.getpixel((22,40)),(.8,.6,1))
