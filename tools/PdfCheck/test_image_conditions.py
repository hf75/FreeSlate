"""Image dictionary, codestream, proxy and membership dependencies of both editions."""
import unittest
from PIL import Image

import test_pdf as core
import test_image_samples as samples
from test_image_samples import image, hidden
from test_image_extra import page
from test_mask_sources import version
from test_dct import jpeg
from test_jpx import encode
import test_jbig as jb


class TestImageConditions(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    audit=samples.TestImageSamples.audit

    def test_metadata_identifiers_and_structure_keys(self):
        from test_web_capture import captured, PDF_ID
        from test_validation import TestValidation
        for modern in (False,True):
            # Tables 89/87 identify a Web Capture parent. Exercise the
            # binary type together with the ownership rules in 14.10.6.
            self.audit(hidden(modern,image(b"A",extra=b"/Name /tile")))
            self.audit(captured(modern,changes=[(11,b"/ID ",b"/Name /tile /ID ")]))
            for value,code in [(b"<9f0082>","capture.identifier"),(PDF_ID,"capture.parent")]:
                orphan=hidden(modern,image(b"A",extra=b"/Name /tile /ID "+value))
                found=TestValidation.validate(self,orphan,code)
                self.assertEqual(found[code]["ObjectNumber"],5)
                self.assertNotIn("image.id",found)
            bad=b"/ID /private /Name (hidden) /Metadata << /Type /Metadata /Subtype /XML >> /StructParent 1.0"
            self.audit(hidden(modern,image(b"A",extra=bad)),"image.id","image.name","image.metadata","image.structParent",first=5)
            self.audit(hidden(modern,image(b"A",extra=b"/Metadata 6 0 R"),core.stream(b"")),"image.metadata")
        from test_editions import example
        for attrs,expect in [(b"",["image.name"]),(b"/Name /tile",[])]:
            data=example(b"1.0",extra={5:image(b"X",extra=attrs)})
            self.audit(data,*expect)

    def test_alternate_checks_membership_and_nested_policy(self):
        for modern in (False,True):
            def check(oc,*issues):
                first=image(b"A",extra=b"/Alternates [<< /Image 6 0 R /OC "+oc+b" >>]")
                return self.audit(hidden(modern,first,image(b"B")),*issues)
            check(b"<< /Type /OCG /Name (unregistered) >>","oc.xobject")
            check(b"<< /Type /OCMD /P /Wrong >>","oc.policy")
            check(b"<< /Type /OCMD /OCGs [12] >>","oc.membership")
            check(b"/NotADict","image.alternateOc")
            dup=b"/DefaultForPrinting true"
            bad=b"/Alternates [<< /Image 6 0 R "+dup+b" >> << /Image 7 0 R "+dup+b" >>]"
            self.audit(hidden(modern,image(b"x",extra=bad),image(b"y"),image(b"z")),"image.alternatePrint")

    def test_stencil_ignores_forbidden_colour_and_mask_at_paint_time(self):
        for modern in (False,True):
            def mask(tail):
                return image(b"\0",space=b"",depth=1,extra=b"/ImageMask true "+tail)
            program=b"1 0 0 rg 120 0 0 90 0 0 cm /A Do"
            self.assertEqual(self.render(version(page(mask(b""),content=program),modern)),(255,0,0))
            attrs=(b"/ColorSpace /DeviceRGB",b"/Mask [0 0]",b"/Mask 5 0 R",b"/Mask 6 0 R")
            for attr in attrs:
                pdf=version(page(mask(attr),mask(b"/Decode [1 0]"),content=program),modern)
                self.audit(pdf,"image.stencil")
                self.assertEqual(self.render(pdf),(255,0,0))

    def test_intrinsic_codestream_grid_survives_false_image_size(self):
        for modern in (False,True):
            img=Image.new("L",(8,2),90)
            jpg=jpeg(img)
            sos=jpg.index(b"\xff\xda")+2
            start=sos+int.from_bytes(jpg[sos:sos+2],"big")
            jp2=encode(img)
            jb2=jb.page(8,2)
            fields=[
                (b"/DCTDecode",jpg,jpg[:start]+b"\xff\xd9",8,"DctDimensions","Jpeg"),
                (b"/JPXDecode",jp2,jp2[:-4],None,"JpxDimensions","Jpeg2000"),
                (b"/JBIG2Decode",jb2+jb.segment(4,38,jb.region(8,2)+b"\1"+jb.mmr8(2)),
                 jb2+jb.segment(4,38,jb.region(8,2)+b"\1"),1,"jbig2.dimensions","Jbig2")]
            for codec,good,broken,depth,code,field in fields:
                def doc(raw,width):
                    return hidden(modern,image(raw,width,2,depth=depth,extra=b"/Filter "+codec,compress=False))
                self.assertEqual(self.audit(doc(good,8))[field],1)
                self.assertEqual(self.audit(doc(good,9),code)[field],1)
                report=self.audit(doc(broken,9),*(("ImagePayload",) if codec==b"/JPXDecode" else ("ImagePayload",code)))
                self.assertEqual(report["Unverified"],1)
                self.audit(doc(broken,0),"image.dimensions","ImagePayload")

    def test_jpx_colour_keys_use_native_channel_depth(self):
        for modern in (False,True):
            encoded=encode(Image.new("L",(2,2),127))
            def keyed(keys,bits,space=b"/DeviceGray"):
                return hidden(modern,image(encoded,2,2,space,bits,b"/Filter /JPXDecode /Mask ["+keys+b"]"))
            self.audit(keyed(b"120 200",1))
            self.audit(keyed(b"120 256",16),"image.keyRange")
            self.audit(keyed(b"120 255",None,b""))
            self.audit(keyed(b"120 256",None,b""),"image.keyRange")
            self.audit(keyed(b"0 8 0 8",None,b""),"image.keyCount")
            large=encode(Image.new("I;16",(2,2),500))
            self.audit(hidden(modern,image(large,2,2,depth=8,extra=b"/Filter /JPXDecode /Mask [499 65535]")))

    def test_embedded_colour_controls_matte_even_without_pdf_space(self):
        for modern in (False,True):
            encoded=encode(Image.new("RGB",(2,2),"red"))
            rgb=image(encoded,2,2,b"",None,b"/Filter /JPXDecode /SMask 6 0 R")
            def alpha(matte):
                return image(b"\x80"*4,2,2,extra=b"/Matte ["+matte+b"]")
            self.audit(hidden(modern,rgb,alpha(b"0 1 .5")))
            for values in (b"0",b"1 .3 1.01",b"1 .3 -.1"):
                self.audit(hidden(modern,rgb,alpha(values)),"image.matte",first=5)
                painted=version(page(rgb,alpha(values)),modern)
                self.audit(painted,"image.matte")

    def test_subtype_exception_requires_a_real_thumbnail(self):
        for modern in (False,True):
            def data(raw,entries=b"",attached=True):
                attrs=b"/Width 2 /Height 2 /ColorSpace /DeviceGray "+entries
                page=b"/Resources << >> /Thumb 5 0 R" if attached else b""
                return hidden(modern,core.stream(raw,attrs),page=page)
            encoded=encode(Image.new("L",(2,2),97))
            self.audit(data(encoded,b"/Filter /JPXDecode"))
            self.audit(data(encoded,b"/Filter /JPXDecode",False),"JpxFilterOwner")
            self.audit(data(b"aaaa",b"/BitsPerComponent 8"))
            self.audit(data(b"aaaa",b"/BitsPerComponent 8 /Subtype 8"),"thumbnail-subtype")
            self.audit(data(b"aaaaa",b"/BitsPerComponent 8"),"thumbnail-samples",first=5)
            self.audit(data(b"aaa",b"/BitsPerComponent 8"),"thumbnail-samples","thumbnail-data",first=5)
            self.audit(data(jpeg(Image.new("L",(2,2),97)),b"/BitsPerComponent 8 /Filter /DCTDecode"))
