"""Edition-specific font descriptors, glyph advances and small-size rasterization."""
import unittest

import test_pdf as core
import test_validation as checks
import test_tag_selection as properties
from test_text_dictionaries import details
from test_extraction import sample


def run(modern,keys=b"",flags=32,size=10,mode=0,alpha=False,descent=b"-200",interval=False):
    desc = details(b"Shapes").replace(b"/Flags 32",b"/Flags %d"%flags).replace(b"/Descent -200",b"/Descent "+descent)
    desc = desc[:-2]+b"/FontFile3 7 0 R "+keys+b" >>"
    body = (b"/G gs " if alpha else b"")+b"BT /F %d Tf %d Tr 10 40 Td (BB) Tj ET"%(size,mode)
    if mode==7:
        body += b" 1 0 0 rg 0 0 120 90 re f"
    resources = b"/ExtGState << /G << /ca .5 >> >>" if alpha else b""
    font = (b"/Type /Font /Subtype /Type1 /BaseFont /Shapes /FirstChar 65 "
            b"/LastChar 65 /Widths [800] /FontDescriptor 6 0 R") if interval else None
    return sample(body,modern=modern,more={6:desc},font=font,resources=resources)


class TestDescriptorCorrections(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate
    font = properties.TestTagSelection.font

    def advice(self,key):
        return [r for r in self.report["PortabilityAdvice"] if r["Code"]==key]

    def test_corrected_weight_range_and_numeric_type(self):
        for modern in (False,True):
            for token in (b"0",b"1",b"100",b"450",b"500",b"500.0",b"900",b"1000",b"1001"):
                data = run(modern,keys=b"/FontWeight "+token)
                value = int(float(token))
                valid = (1<=value<=1000 and b"." not in token) if modern else (value in range(100,901,100))
                self.validate(data,*(() if valid else ("font.family",)))
                if valid:
                    self.assertEqual(self.font(data)["Font"]["FontWeight"],value)
                    self.assertEqual(bool(self.advice("FontWeight")),value not in range(100,901,100))

    def test_descriptor_descent_zero_in_the_corrected_edition(self):
        for modern in (False,True):
            for token in (b"-200",b"-.25",b"-0",b"0",b"0.25"):
                good = float(token)<0 or modern and float(token)==0
                self.validate(run(modern,descent=token),*(() if good else ("font.descriptorMetric",)))

    def test_advance_of_used_code_outside_width_interval(self):
        for modern in (False,True):
            for value in (331,800):
                data = run(modern,keys=b"/MissingWidth %d"%value,interval=True)
                self.validate(data)
                self.assertEqual(len(self.advice("MissingWidth")),int(value!=800))
                self.render(data)
                self.assertAlmostEqual(self.page["Glyphs"][1]["X"],10+value/100,places=3)

    def test_force_bold_depends_on_device_size_and_fill(self):
        for modern in (False,True):
            for size,mode,alpha in ((9,0,False),(12,0,True),(24,0,False),(10,1,False),
                                    (10,3,False),(10,7,False)):
                with self.subTest(modern=modern,size=size,mode=mode,alpha=alpha):
                    images=[]
                    positions=[]
                    for flag in (0,1<<18):
                        data = run(modern,keys=b"/FontWeight 700",flags=32+flag,size=size,mode=mode,alpha=alpha)
                        self.render(data)
                        images.append(self.rgb.tobytes())
                        positions.append([(g["X"],g["Y"]) for g in self.page["Glyphs"]])
                        if alpha:
                            self.assertGreaterEqual(self.rgb.getextrema()[0][0],126)
                    self.assertEqual(positions[0],positions[1])
                    if size<16 and not mode:
                        self.assertLess(sum(images[1]),sum(images[0]))
                    else:
                        self.assertTrue(images[0]==images[1])
