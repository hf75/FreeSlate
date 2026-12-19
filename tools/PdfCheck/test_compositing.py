"""Basic alpha, backdrop and mask calculations, both editions of ISO 32000."""
import unittest

import test_pdf as core
import test_groups as groups
import test_image_extra as images
import test_linked_editions as linked
import test_mask_sources as masks
import test_plates as printing
import test_validation as checks

BOX = b" 0 0 120 90 re f "
RED = b"1 0 0 rg"+BOX
BLUE = b"0 0 1 rg"+BOX
EMPTY = b"/Type /Mask /S /Alpha /G 7 0 R"
HALF = b"/ExtGState << /M << /SMask << "+EMPTY+b" >> >> /Clear << /SMask /None >> >>"


class TestCompositing(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    audit = linked.TestLinkedEditions.audit
    validate = checks.TestValidation.validate

    def close(self,x,y,color,tolerance=2):
        rgb = self.rgb.getpixel((x,y))
        for got,want in zip(rgb,color,strict=True):
            self.assertLessEqual(abs(got-want*255),tolerance,(x,y,rgb,color))

    def test_premultiplied_source_backdrop_and_result_alpha(self):
        # The blend function contributes only on the intersection. The
        # uncovered part of the isolated group takes the outer paper colour.
        b = (.8,.4,.2)
        s = (.2,.6,.8)
        levels = (0,.2,.4,.8,1)
        for mode in ("Normal","Multiply","Screen","Difference"):
            fn = {"Normal":lambda x,y:y,"Multiply":lambda x,y:x*y,
                  "Screen":lambda x,y:x+y-x*y,"Difference":lambda x,y:abs(x-y)}[mode]
            state = b"/ExtGState << "+b" ".join(b"/B%d << /ca %.2f >> /S%d << /ca %.2f /BM /%s >>"%
                (i,v,i,v,mode.encode()) for i,v in enumerate(levels))+b" >>"
            body = b" ".join(b"q /B%d gs .8 .4 .2 rg %d 0 24 90 re f Q"%(i,i*24) for i in range(5))
            body += b" "+b" ".join(b"q /S%d gs .2 .6 .8 rg 0 %d 120 18 re f Q"%(i,i*18) for i in range(5))
            for modern in (False,True):
                data = masks.version(groups.grouped(body,b"/I true",resources=state,external=b"/ca .8"),modern)
                self.render(data)
                for col,ab in enumerate(levels):
                    for row,a in enumerate(levels):
                        alpha = a+ab*(1-a)
                        product = [(1-a)*ab*x+a*(1-ab)*y+a*ab*fn(x,y) for x,y in zip(b,s)]
                        self.close(12+24*col,80-18*row,[.8*c+1-.8*alpha for c in product],3)

    def test_shape_and_opacity_with_zero_and_fractional_knockout(self):
        # In a knockout group shape replaces the corresponding fraction
        # of its predecessor. Opacity alone leaves the replaced region empty.
        for modern in (False,True):
            for shape in (True,False):
                state = b"/ExtGState << "+b" ".join(b"/A%d << /AIS %s /ca %.2f >>"%
                    (i,str(shape).lower().encode(),v) for i,v in enumerate((0,.25,.5,1)))+b" >>"
                body = RED+b"0 0 1 rg "+b" ".join(b"/A%d gs %d 0 30 90 re f"%(i,i*30) for i in range(4))
                self.render(masks.version(groups.grouped(body,resources=state),modern))
                for i,v in enumerate((0,.25,.5,1)):
                    self.close(15+i*30,40,(1-v,0,v) if shape else (1-v,1-v,1))

    def test_alpha_mask_and_constant_multiply_for_each_painted_object(self):
        layer = groups.form(b"/H gs "+RED,b"/I true",groups.STATES)
        state = b"/G << /ca .5 /SMask << /S /Alpha /G 5 0 R >> >> /Reset << /SMask /None >>"
        data = printing.proof(b"/G gs 0 g 0 0 80 90 re f 40 0 40 90 re f /Reset gs 80 0 40 90 re f",
                              state,objects={5:layer})
        self.render(data)
        for x,v in ((20,.75),(60,.75*.75),(100,.5)):
            self.close(x,45,(v,)*3)

    def test_image_local_mask_overrides_key_and_current_mask_for_one_object(self):
        parent = images.image(images.RED,masks.RGB+b"/Mask [255 255 0 0 0 0] /SMask 6 0 R")
        opacity = images.image(b"\x80",masks.GRAY)
        body = b"/M gs q 40 0 0 90 0 0 cm /A Do Q 0 g 40 0 40 90 re f /Clear gs 80 0 40 90 re f"
        for modern in (False,True):
            data = masks.version(images.page(parent,opacity,groups.form(b"",b"/I true"),
                resources=HALF,content=body),modern)
            self.render(data)
            self.close(15,35,(1,.5,.5))
            self.close(55,35,(1,1,1))
            self.close(95,35,(0,0,0))

    def test_ec3_soft_mask_ignored_entries_are_advisory_in_pdf20(self):
        parent = images.image(images.RED,masks.RGB+b"/SMask 6 0 R")
        for modern in (False,True):
            for fields in (b"/ID (external) /OPI << >>",b"/ID null /OPI null"):
                opacity = images.image(b"\x80",masks.GRAY+fields)
                data = masks.version(images.page(parent,opacity),modern)
                self.audit(data)
                selected = [d for d in self.report["DeprecatedFeatures"] if d["Role"] == "XObjectImageSoftMask"]
                self.assertEqual({d["Key"] for d in selected},{"ID","OPI"} if modern and b"null" not in fields else set())
                self.assertTrue(all(d["FirstObject"]==6 and d["Occurrences"]==1 for d in selected))
                self.render(data)
                self.close(15,35,(1,.5,.5))

    def test_soft_mask_restrictions_and_independent_sample_grid(self):
        parent = images.image(images.RED,masks.RGB+b"/SMask 6 0 R")
        for modern in (False,True):
            for extra in (b"/Mask [0 0]",b"/ImageMask true",b"/SMask 5 0 R"):
                opacity = images.image(b"\x80",masks.GRAY+extra)
                self.validate(masks.version(images.page(parent,opacity),modern),"image.softMask")
            opacity = images.image(b"\xff\x00",masks.GRAY+b"/Decode [1 0]",w=2)
            data = masks.version(images.page(parent,opacity),modern)
            self.validate(data)
            self.render(data)
            self.close(15,45,(1,1,1))
            self.close(90,45,(1,0,0))
