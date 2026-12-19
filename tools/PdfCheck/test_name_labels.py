"""7.3.5. UTF-8 is a presentation convention, byte identity selects the object."""
import unittest

import test_pdf as core
import test_document as doc
import test_tag_selection as glyphs
import test_tagged as tagged
import test_plates as plates


def escaped(label):
    return b"".join(b"#%02X" % byte for byte in label.encode("utf-8"))


def key(label):
    return label.encode("utf-8").decode("latin-1")


class TestNameLabels(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    font = glyphs.TestTagSelection.font
    plate = plates.TestPlateRendering.plate

    def test_font_base_name_for_display(self):
        for label in ("Größe","Cafe\u0301","東京"):
            info = self.font(glyphs.glyph_data(name=b"ABCDEF+"+escaped(label)+b"-Bold"))
            self.assertEqual(info["Font"]["FontFamily"],label)
            self.assertEqual(info["Font"]["FontWeight"],700)
        for malformed in (b"#FF",b"#ED#A0#80"):
            info = self.font(glyphs.glyph_data(name=b"Alte"+malformed))
            self.assertEqual(info["Font"]["FontFamily"],"Alte"+bytes.fromhex(
                malformed.replace(b"#",b"").decode()).decode("latin-1"))

    def test_role_map_uses_authored_bytes_before_display(self):
        for label in ("Überleitung","導入","𝛂"):
            source = tagged.tagged([(n,b"/Intro",b"/"+escaped(label)) for n in (5,7)])
            first = self.inspect(source,"--expand")["Structure"][0]["Children"][0]
            self.assertEqual((first["SourceRole"],first["SourceRoleLabel"]),(key(label),label))
            self.assertEqual((first["Role"],first["RoleLabel"]),("P","P"))

    def test_named_spot_ink_keeps_two_unicode_spellings(self):
        a,b = "Grün","Gru\u0308n"
        spaces = b"/ColorSpace << "+b" ".join(b"/"+slot+b" [/Separation /"+escaped(value)+
                    b" /DeviceRGB "+plates.DOT+b"]" for slot,value in [(b"A",a),(b"B",b)])+b" >>"
        for modern in (False,True):
            source = plates.proof(b"/A cs 1 scn 0 0 60 90 re f /B cs 1 scn 60 0 60 90 re f",
                                  extra=spaces,modern=modern)
            for label,inks in [(a,(255,0)),(b,(0,255))]:
                plane = self.plate(source,key(label))
                self.assertEqual(self.info["ColorantLabel"],label)
                self.assertEqual(set(self.info["SpotNames"]),{key(a),key(b)})
                self.assertEqual(tuple(255-plane.getpixel((x,45)) for x in (20,100)),inks)
