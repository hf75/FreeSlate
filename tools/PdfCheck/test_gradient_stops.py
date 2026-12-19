"""Keep repeated tabulated and stitched gradients within the page budget."""
import re
import unittest

import test_pdf as core
from test_gradient_domain import gradient
from test_shading import IDENTITY


class TestGradientStops(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render

    def test_many_shadings_stay_vector_and_keep_sample_breaks(self):
        domain = b"/Domain [0 1] /Range [0 1] "
        sampled = core.stream(bytes([0]*149+[255]+[0]*361),
                              b"/FunctionType 0 /BitsPerSample 8 /Size [511] /Encode [510 0] "+domain)
        nested = b"<< /FunctionType 3 /Domain [0 1] /Bounds [.3] /Functions [6 0 R 6 0 R] /Encode [1 0 0 1] >>"
        stitched = b"<< /FunctionType 3 /Domain [0 1] /Bounds [.75] /Functions [8 0 R 6 0 R] /Encode [1 0 1 0] >>"
        shape = b"<< /ShadingType 2 /ColorSpace /DeviceGray /Coords [0 0 510 0] /Function "
        # Repeated page-size sampled shapes used to exceed 32 million pixels.
        data = core.pdf(b"".join(b"q 0 %d 510 8 re W n /S sh /T sh Q " % (n*10) for n in range(24)),{
            2:core.PAGES.replace(b"120 90",b"510 750"),
            3:core.PAGE[:-2]+b"/Resources << /Shading << /S 5 0 R /T 7 0 R >> >> >>",
            5:shape+b"6 0 R >>",6:sampled,7:shape+stitched+b" >>",8:nested})
        self.render(data)
        self.assertFalse(self.info["Warnings"])
        shapes = re.findall(r"<linearGradient .*?</linearGradient>",self.html)
        self.assertEqual(len(shapes),48)
        self.assertNotIn("<image ",self.html)
        first = re.findall(r'<stop offset="([^"]+)" stop-color="([^"]+)"',shapes[0])
        self.assertEqual([round(float(t)*510) for t,c in first if c=="#FFFFFF"],[361])
        second = re.findall(r'<stop offset="([^"]+)" stop-color="([^"]+)"',shapes[1])
        peaks = [float(t) for t,c in second if c=="#FFFFFF"]
        self.assertEqual(len(peaks),3)
        for actual,expected in zip(peaks,(.75*.7*149/510, .75*(1-.3*149/510), .75+.25*149/510)):
            self.assertAlmostEqual(actual,expected,places=7)

    def test_distinct_one_sided_limits_on_reversed_domain(self):
        fn = (b"<< /FunctionType 3 /Domain [0 1] /Bounds [.333] /Encode [0 0 1 1] /Functions ["
              +IDENTITY+IDENTITY+b"] >>")
        for domain,t in (((0,1),.333),((1,0),.667)):
            self.render(gradient((0,0,120,0),fn,domain=domain))
            stops = re.findall(r'<stop offset="([^"]+)" stop-color="([^"]+)"',self.html)
            self.assertEqual([s for p,s in stops if float(p)==t],
                             ["#000000","#FFFFFF"] if domain[0]==0 else ["#FFFFFF","#000000"])
            self.assertEqual(self.rgb.getpixel((0,45))[0],domain[0]*255)
            self.assertEqual(self.rgb.getpixel((119,45))[0],domain[1]*255)


if __name__ == "__main__":
    unittest.main()
