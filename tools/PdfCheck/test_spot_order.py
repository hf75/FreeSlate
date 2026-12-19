"""Independent spot-rank calculation for all predefined functions of both editions."""
import math
import unittest

import test_pdf as core
import test_plates as plates


def scores(x,y):
    # Evaluate by geometry and waves on an 8 by 8 screen. The input
    # fractions are dyadic, including both sides of the cell centre.
    a,b = abs(x),abs(y)
    center = 1-(a*a+b*b)
    corner = (1-a)**2+(1-b)**2-1
    t = 3*a+4*b
    if t < 3:
        ellipse = 1-(a**2+(b/.75)**2)*.25
    elif t > 4:
        ellipse = ((1-a)**2+((1-b)/.75)**2)*.25-1
    else:
        ellipse = 3.5-t
    primary = {
        "SimpleDot":center,
        "DoubleDot":(math.sin(math.tau*x)+math.sin(math.tau*y))/2,
        "Double":(math.sin(math.pi*x)+math.sin(math.tau*y))/2,
        "EllipseA":1-(x*x+.9*y*y),
        "EllipseC":1-(.9*x*x+y*y),
    }
    return {
        **primary,**{"Inverted"+k:-v for k,v in primary.items()},
        "CosineDot":(math.cos(math.pi*x)+math.cos(math.pi*y))/2,
        "Round":center if a+b <= 1 else corner,
        "Line":-b,"LineX":x,"LineY":y,
        "Ellipse":ellipse,
        "EllipseB":1-math.sqrt(x*x+y*y*5/8),
        "Square":-max(a,b),"Cross":-min(a,b),
        "Rhomboid":(.9*a+b)*.5,
        "Diamond":center if a+b <= .75 else 1-(.85*a+b) if a+b <= 1.23 else corner,
    }


class TestSpotOrder(unittest.TestCase):
    setUp = core.TestImport.setUp
    plate = plates.TestPlateRendering.plate

    def test_predefined_ranks_across_all_levels(self):
        points = [scores((2*x+1)/8-1,(2*y+1)/8-1) for y in range(8) for x in range(8)]
        names = list(points[0])
        self.assertEqual(len(names),21)
        # 15 x 11 cells per page. Each function receives every possible
        # count of white pixels, so a wrong tie-break is observable too.
        states = b" ".join(b"/S%d << /HT << /HalftoneType 1 /Frequency 9 /Angle 0 /SpotFunction /%s >> >>"
                           % (i,n.encode()) for i,n in enumerate(names))
        rows = []
        for i,name in enumerate(names):
            order = sorted(range(64),key=lambda j:points[j][name])
            for count in range(65):
                gray = round(255*count/64)
                rows.append((i,name,gray,count,set(order[:count])))
        for batch in range(0,len(rows),165):
            records = rows[batch:batch+165]
            drawing = b"1 0 0 -1 0 90 cm "+b" ".join(
                b"/S%d gs 0 0 0 %.8f k %d %d 8 8 re f" % (i,1-gray/255,(n%15)*8,(n//15)*8)
                for n,(i,_,gray,_,_) in enumerate(records))
            image = self.plate(plates.proof(drawing,states,modern=batch%2==0),"Black","--scan","--dots")
            self.assertEqual(self.info["Screens"],len(set(r[0] for r in records)))
            for n,(_,name,_,count,white) in enumerate(records):
                x,y = (n%15)*8,(n//15)*8
                got = {j for j in range(64) if image.getpixel((x+j%8,y+j//8)) == 255}
                self.assertEqual(got,white,(name,count,sorted(white-got),sorted(got-white)))
