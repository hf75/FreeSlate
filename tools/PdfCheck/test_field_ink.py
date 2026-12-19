"""Variable text uses formatting only, including collisions with existing AP resources."""
import unittest

import pymupdf as mu
import test_pdf as core
import test_document as doc
import test_validation as checks
import test_form_save as revision
from test_form_validation import form


def ink_form(modern,program,*,regenerate=True):
    old=(b"q /Ink gs /Brush cs .9 sc 0 0 8 8 re f Q\n/Tx BMC BT /F0 9 Tf (old) Tj ET EMC\n")
    ap=(b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources << "
        b"/Font << /F0 8 0 R >> /ColorSpace << /Brush /DeviceGray /FsPaint2 /DeviceGray >> "
        b"/ExtGState << /Ink << /ca .8 >> /FsPaint1 << /ca .75 >> >> >>")
    resources=(b"/DR << /Font << /F0 6 0 R >> /ColorSpace << /Brush [/Indexed /DeviceRGB 1 <FF00000000FF>] >> "
               b"/ExtGState << /Ink << /ca .5 >> /Fine << /Font [6 0 R 11] >> >> >> ")
    if regenerate:resources+=b"/NeedAppearances true "
    return form(b"/Type /Annot /Subtype /Widget /T (given) /Rect [0 0 120 90] /P 3 0 R /FT /Tx /V (HH) "
                b"/AP << /N 7 0 R >> /DA <"+program.hex().encode()+b">",
                {6:revision.FONT,7:core.stream(old,ap),8:revision.FONT.replace(b"Helvetica",b"Courier")},
                defaults=resources,annots=b"[5 0 R]",modern=modern).replace(core.RED,core.RED.replace(b"1 0 0 rg",b"1 1 1 rg"),1)


class TestFieldInk(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate
    save=revision.TestFormSave.save

    def blue(self):
        pixel=min(self.rgb.crop((0,20,110,70)).getdata(),key=lambda rgb:rgb[0])
        self.assertTrue(120<=pixel[0]<=136 and pixel[0]==pixel[1] and pixel[2]>250,pixel)

    def test_graphics_state_and_named_colour_across_a_resource_collision(self):
        for modern in (False,True):
            source=ink_form(modern,b"/F0 35 Tf /Brush cs 1 sc /Ink gs")
            self.render(source)
            self.blue()
            copy=self.save(source,"--set","given","HHH")
            self.render(copy)
            self.blue()
            with mu.open(stream=copy,filetype="pdf") as out:
                obj,stream=revision.appearance(out)
                self.assertIn(b"/Ink gs /Brush cs .9 sc",stream)
                self.assertNotIn(b"(old)",stream)
                for key,expected in [("Font/F0","8 0 R"),("ColorSpace/Brush","/DeviceGray"),("ExtGState/Ink/ca","0.8")]:
                    stored=out.xref_get_key(obj,"Resources/"+key)[1]
                    if key.endswith("/ca"):self.assertAlmostEqual(float(stored),float(expected))
                    else:self.assertEqual(stored,expected)
                self.assertRegex(stream,rb"/FsPaint[0-9]+ gs")
                self.assertRegex(stream,rb"/FsPaint[0-9]+ cs\s+1 scn")
                self.assertRegex(stream,rb"/FS[0-9]+ 35 Tf")
                pix=out[0].get_pixmap()
                red=min(pix.pixel(x,y)[0] for x in range(80) for y in range(20,70))
                self.assertAlmostEqual(red,128,delta=4)

    def test_pdf20_graphics_restore_font_spacing_and_matrix(self):
        base=b"/F0 20 Tf 2 Tc 0 0 1 rg "
        normal=ink_form(True,base)
        self.render(normal)
        expected=self.page["Glyphs"]
        program=base+b"q 0 1 0 rg /Fine gs 22 Tc Q 1 0 0 1 900 400 Tm"
        data=ink_form(True,program)
        self.render(data)
        self.assertEqual(self.page["Glyphs"],expected)
        self.assertEqual(self.rgb.crop((0,20,100,70)).getextrema()[2],(255,255))
        copy=self.save(data,"--set","given","HH")
        with mu.open(stream=copy,filetype="pdf") as out:
            _,stream=revision.appearance(out)
            tx=stream.split(b"/Tx BMC")[1]
            self.assertIn(b"20 Tf",tx)
            self.assertNotIn(b"900 400 Tm",tx)
            self.assertIn(b"0 0 1 rg",tx)
            self.assertNotIn(b"22 Tc",tx)
        scale=self.save(ink_form(True,b"/F0 20 Tf 1.25 0 0 1 800 600 Tm"),"--set","given","HH")
        with mu.open(stream=scale,filetype="pdf") as out:
            _,stream=revision.appearance(out)
            self.assertRegex(stream,rb"1\.25 0 0 1 [-0-9.]+ [-0-9.]+ Tm")
            self.assertNotIn(b"800 600 Tm",stream)
