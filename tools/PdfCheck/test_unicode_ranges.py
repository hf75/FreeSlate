"""Variable source lengths and exact bfrange destinations, 9.10.3."""
import unittest

import test_pdf as core
import test_validation as diag
import test_cid_maps as cid
import test_extraction as simple


SPACE=(b"4 begincodespacerange <10> <7f> <8000> <80ff> "
       b"<900000> <90ffff> <ff000000> <ffffffff> endcodespacerange\n")
ENC=SPACE+(b"4 begincidrange <41> <42> 1 <8000> <8001> 1 "
           b"<90fffe> <90ffff> 1 <fffffffe> <ffffffff> 1 endcidrange\n")


class TestUnicodeRanges(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=diag.TestValidation.validate

    def test_one_through_four_bytes_and_last_unsigned_code(self):
        for modern in False,True:
            code=b"41428000800190fffe90fffffffffffeffffffff"
            target=(b"begincmap /CMapType 2 def "+SPACE+
                    b"4 beginbfrange <41> <42> <00fe> <8000> <8001> [<0058> <00660069>] "
                    b"<90fffe> <90ffff> <d840dc3e> <fffffffe> <ffffffff> <00610062> endbfrange endcmap")
            data=cid.embedded((1,1),(2,2),enc=b"10 0 R",code=code,modern=modern,
                              extra={10:cid.cmap(ENC)},uni=target)
            self.validate(data)
            self.render(data)
            glyphs=self.page["Glyphs"]
            self.assertEqual([x["CodeLength"] for x in glyphs],[1,1,2,2,3,3,4,4])
            self.assertEqual([x["CharacterCode"] for x in glyphs][-1],0xffffffff)
            self.assertEqual([x["Id"] for x in glyphs],[1,2]*4)
            self.assertEqual([x["Text"] for x in glyphs],
                             ["\u00fe","\u00ff","X","fi","\U0002003e","\U0002003f","ab","ac"])

    def test_array_range_and_final_byte_bounds_in_both_editions(self):
        for modern in False,True:
            for dest,issue in ((b"<00fe>",None),(b"<00ff>","unicodeCarry"),
                               (b"[<00ff> <0100>]",None),(b"[<00ff>]","unicodeCount"),
                               (b"[<00ff> <0100> <0101>]","unicodeCount"),(b"<dc00>","unicodeEncoding")):
                data=simple.sample(simple.show(b"(AB) Tj"),
                     simple.SPACE+b"1 beginbfrange <41> <42> "+dest+b" endbfrange",modern)
                self.validate(data,*(("font."+issue,) if issue else ()))
                self.render(data)
                self.assertEqual([g["Id"] for g in self.page["Glyphs"]],[1,2])
                if issue is None:
                    self.assertEqual(self.page["Text"],"\u00fe\u00ff" if dest.startswith(b"<") else "\u00ff\u0100")


if __name__=="__main__":
    unittest.main()
