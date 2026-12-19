"""ISO 32000-1 and -2, 14.11.7. Passive OPI proxy checks with no server access."""
import unittest

import test_pdf as core
import test_image_samples as samples
from test_image_samples import image, hidden


MINIMAL=b"/Type /OPI /Version 1.3 /F (external-source.tif) /Size [7 9] /CropRect [0 0 7 9] /Position [2 3 2 9 10 9 10 3]"
FULL=(MINIMAL+b" /Resolution [300 600] /ColorType /Separation /Color [1 0 .4 .5 (ink)] /Tint .4 /ID <8081> "
      b"/Comments (note) /CropFixed [0 .5 7 9] /ImageType [1 2] /GrayMap [0 1 43 65535] "
      b"/Transparency true /Overprint false /Tags [271 (scanner)]")
SECOND=b"/Version 2 /F (proxy.tif)"
COMPLETE=(SECOND+b" /Type /OPI /Size [640 480] /CropRect [30.5 9 320 450] /Tags [257 [(a) (b)] 272 (single)] "
          b"/MainImage (external-source.tif) /Inks [/monochrome (Black) .8 (Cyan) 0] /IncludedImageDimensions [80 60] "
          b"/Overprint true /IncludedImageQuality 2")


def proxy(modern,version,entries,form=False,extra=b""):
    data=b"/OPI << /"+version+b" << "+entries+b" >> "+extra+b" >>"
    if form:
        node=core.stream(b"",b"/Subtype /Form /Type /XObject /BBox [0 0 1 1] /Resources << >> "+data)
    else:
        node=image(b"x",extra=data)
    return hidden(modern,node)


class TestPrepressProxies(unittest.TestCase):
    setUp=core.TestImport.setUp
    audit=samples.TestImageSamples.audit

    def test_owner_version_and_file_specification(self):
        for modern in (False,True):
            self.audit(proxy(modern,b"1.3",MINIMAL))
            self.audit(proxy(modern,b"1.3",FULL,True))
            self.audit(proxy(modern,b"2.0",SECOND,True))
            self.audit(proxy(modern,b"2.0",COMPLETE,True))
            self.audit(proxy(modern,b"1.3",MINIMAL.replace(b"(external-source.tif)",b"<< /Type /Filespec /F (proof) >>")))
            self.audit(proxy(modern,b"1.3",FULL,extra=b"/2.0 << /Version 2 >>"),"opi.dictionary")
            self.audit(proxy(modern,b"2.0",COMPLETE),"opi.owner")
            self.audit(proxy(modern,b"1.3",MINIMAL.replace(b"1.3",b"/1.3")),"opi.version",first=5)
            self.audit(proxy(modern,b"2.0",b"/Version 2",True),"opi.file")
            self.audit(proxy(modern,b"1.4",FULL),"opi.dictionary")

    def test_13_dimensions_parallelogram_and_colour(self):
        for modern in (False,True):
            for old,new,code in [
                (b"[7 9]",b"[7.0 9]","size"),(b"[0 0 7 9]",b"[0 0 7 9.0]","crop"),
                (b"[0 .5 7 9]",b"[0 1 0]","fixedCrop"),(b"10 9 10 3",b"10 8 10 3","position"),
                (b"10 9 10 3",b"9 9 10 3","position"),(b"[300 600]",b"[72 0]","resolution"),
                (b"/Separation",b"/DeviceCMYK","colorType"),(b"1 0 .4",b"1.1 0 .4","color"),
                (b"Tint .4",b"Tint -.2","tint"),(b"Overprint false",b"Overprint 0","overprint"),
                (b"Transparency true",b"Transparency /yes","transparency"),
                (b"(note)",b"/note","comments"),(b"<8081>",b"[]","id")]:
                self.audit(proxy(modern,b"1.3",FULL.replace(old,new)),"opi."+code)

    def test_gray_tables_and_tiff_string_rules(self):
        for modern in (False,True):
            for old,new,code in [
                (b"[1 2]",b"[1]","imageType"),(b"[1 2]",b"[1 4]","grayMap"),
                (b"43 65535",b"43 65536","grayMap"),(b"43 65535",b"43","grayMap"),
                (b"271 (scanner)",b"271 [(scanner)]","tags"),(b"271 (scanner)",b"271 <ff>","tags"),
                (b"271 (scanner)",b"271","tags"),(b"271 (scanner)",b"271.0 (scanner)","tags")]:
                self.audit(proxy(modern,b"1.3",FULL.replace(old,new)),"opi."+code)
            self.audit(proxy(modern,b"2.0",COMPLETE.replace(b"(b)",b"<80>"),True),"opi.tags")

    def test_20_crop_inks_and_quality(self):
        for modern in (False,True):
            for ok in (b"/full_color",b"/registration",b"[/monochrome (Cyan) 1]"):
                self.audit(proxy(modern,b"2.0",SECOND+b" /Inks "+ok,True))
            for old,new,code in [
                (b"/Size [640 480]",b"","pair"),(b"30.5",b"-1","crop"),
                (b"30.5",b"320","crop"),(b"320 450",b"320 481","crop"),
                (b"320 450",b"320 9","crop"),(b"640 480",b"300 480","crop"),
                (b"(Cyan) 0",b"(Cyan) -1","inks"),(b"(Black)",b"/Black","inks"),
                (b"/monochrome",b"/high_color","inks"),(b"[80 60]",b"[80 60.0]","includedSize"),
                (b"Quality 2",b"Quality 4","quality"),(b"(external-source.tif)",b"/bad","mainImage")]:
                self.audit(proxy(modern,b"2.0",COMPLETE.replace(old,new),True),"opi."+code)
