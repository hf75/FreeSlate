"""ISO 32000-1/-2 clauses 8.2 and 8.3, EC3 80, 85 and 368."""
import unittest

import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_validation as checks
from test_text_effects import shape_program


def matrix(values):
    return " ".join(str(x) for x in values).encode()


def transform(chain,x,y):
    # Apply the most recent system first. This intentionally does not build
    # a concatenated matrix like the implementation.
    for a,b,c,d,e,f in reversed(chain):
        x,y=a*x+c*y+e,b*x+d*y+f
    return x,y


def original(chain,x,y):
    for a,b,c,d,e,f in chain:
        x-=e
        y-=f
        determinant=a*d-b*c
        x,y=(d*x-c*y)/determinant,(a*y-b*x)/determinant
    return x,y


class TestGraphicObjects(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate

    def test_graphics_stack_category_inside_text_changes_by_edition(self):
        for op in (b"BT q Q ET",b"BT q 0.1 g 1 Tc Q ET",b"BT q /Span BMC q Q EMC Q ET"):
            self.validate(checks.base(op),"content.text.specialState")
            self.assertEqual({i["Clause"] for i in self.report["Issues"]},{"8.2"})
            self.validate(checks.base(op,v20=True))
        for modern in (False,True):
            self.validate(checks.base(b"q BT 1 Tc .3 g 10 w /Label MP ET Q",v20=modern))
            self.validate(checks.base(b"BT 1 0 0 1 2 0 cm ET",v20=modern),"content.text.object")
            self.validate(checks.base(b"0 1 m q 0 0 l Q n",v20=modern),"content.path.interrupted")
        self.validate(checks.base(b"q BT Q ET",v20=True),"content.nesting")
        self.validate(checks.base(b"BT q ET Q",v20=True),"content.nesting")

    def test_repeated_absolute_setting_is_advice_without_reordering(self):
        for modern in (False,True):
            for content,repeats in [
                    (b"2 w 2.0 w",True),(b"1 .25 0 rg 1 .25 0 rg",True),
                    (b"2 w 3 w 2 w",False),(b"1 0 0 RG 1 0 0 rg",False),
                    (b"1 0 0 1 5 0 cm 1 0 0 1 5 0 cm",False),
                    (b"q 2 w Q 2 w",False),(b"BT 12 TL T* 12 TL ET",False)]:
                self.validate(checks.base(content,v20=modern))
                entries=[x for x in self.report["PortabilityAdvice"] if x["Code"]=="RepeatedGraphicsParameter"]
                self.assertEqual([x["Clause"] for x in entries],["8.2"] if repeats else [],content)
            a=shape_program(b"1 0 0 rg 0 0 0 RG BT /F 12 Tf 12 20 Td (B) Tj 1 0 0 rg (B) Tj ET",modern)
            b=shape_program(b"BT /F 12 Tf 12 20 Td 1 0 0 rg (BB) Tj ET",modern)
            self.render(a)
            points=[(g["X"],g["Y"]) for g in self.page["Glyphs"]]
            first=self.rgb.tobytes()
            self.render(b)
            self.assertEqual(points,[(g["X"],g["Y"]) for g in self.page["Glyphs"]])
            self.assertEqual(first,self.rgb.tobytes())

    def test_translation_rotation_scale_and_skew_across_local_form_coordinates(self):
        translation=(1,0,0,1,60,45)
        rotate=(0,1,-1,0,0,0)
        scale=(-1.5,0,0,2,0,0)
        skew=(1,0.25,0.375,1,1,-2)
        for modern in (False,True):
            for chain in ((translation,rotate,scale,skew),(translation,scale,skew,rotate),
                          (translation,skew,rotate,scale)):
                body=b"1 0 0 rg 3 2 10 5 re f q 0 0 1 rg "+b" ".join(matrix(t)+b" cm" for t in chain[:-1])
                body+=b" /Shape Do Q 102 80 10 6 re f"
                form=core.stream(b"-9 -5 19 14 re f",b"/Type /XObject /Subtype /Form /BBox [-50 -50 50 50] "
                                 b"/Matrix ["+matrix(chain[-1])+b"] /Resources << >>")
                data=checks.base(body,{3:doc.page(b"/Resources << /XObject << /Shape 5 0 R >> >>"),5:form},modern)
                self.validate(data)
                self.render(data)
                with mu.open(stream=data,filetype="pdf") as pdf:
                    image=pdf[0].get_pixmap()
                    for x,y in ((8,84),(106,7)):
                        self.assertEqual(self.rgb.getpixel((x,y)),(255,0,0))
                        self.assertEqual(image.pixel(x,y),(255,0,0))
                    counts=[0,0]
                    for i in range(25,96,2):
                        for j in range(12,79,2):
                            x,y=original(chain,i+.5,89.5-j)
                            if min(abs(x+9),abs(x-10),abs(y+5),abs(y-9))<1.6: continue
                            inside=-9<x<10 and -5<y<9
                            expected=(0,0,255) if inside else (255,255,255)
                            counts[int(inside)]+=1
                            self.assertEqual(self.rgb.getpixel((i,j)),expected,(chain,i,j,x,y))
                            self.assertEqual(image.pixel(i,j),expected,(chain,i,j))
                    self.assertGreater(min(counts),80)

    def test_text_origin_follows_concatenation_without_retroactive_changes(self):
        transforms=[(1,0,0,1,20,12),(1,.5,-.25,1,0,0),(1.5,0,0,1,0,0)]
        show=b"BT /F 10 Tf 8 4 Td (B) Tj ET "
        strokes=show+b"q "
        for t in transforms: strokes+=matrix(t)+b" cm "+show
        strokes+=b"Q "+show
        chain=[transform(transforms[:n],8,4) for n in range(4)]+[(8,4)]
        expected=[(x,90-y) for x,y in chain]
        for modern in (False,True):
            pdf=shape_program(strokes,modern)
            self.validate(pdf)
            self.render(pdf)
            self.assertEqual([(g["X"],g["Y"]) for g in self.page["Glyphs"]],expected)
