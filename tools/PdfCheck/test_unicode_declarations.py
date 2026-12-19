"""CMap data and its optional PDF 2.0 dictionary, EC3 Table 125a."""
import unittest

import test_pdf as core
import test_validation as diag
import test_document as document
import test_cid_maps as cid
import test_fonts as fonts
from test_extraction import sample, pairs, SPACE, show


META = b"/Type /CMap /CMapName /Local /WMode 1 /CIDSystemInfo "+cid.system(b"UCS",supp=0)
SYSTEM = b"/CIDSystemInfo "+cid.system(b"UCS",supp=0)+b" def "
HEADER = b"begincmap /CMapName /Local def /CMapType 2 def /WMode 1 def "
CODE = HEADER+SYSTEM+SPACE+pairs((65,"\U0002003e"),(66,"B"))+b"\nendcmap"


class TestUnicodeDeclarations(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    inspect = document.TestDocument.inspect

    def test_dictionary_keys_and_program_values_by_edition(self):
        for modern in False,True:
            for meta,extra in ((META,{}),(META.replace(b"/Local",b"9 0 R"),{9:b"/Local"}),
                               (META.replace(b"/Local",b"null"),{}),(b"",{})):
                data = sample(show(b"(AB) Tj"),CODE if meta else SPACE+pairs((65,"\U0002003e"),(66,"B")),
                              modern,entries=meta,more=extra)
                self.validate(data)
                self.assertEqual(self.inspect(data)["Text"],"\U0002003eB")
            for before,after,error in ((b"/CMap ",b"/Unknown ","Type"),(b"/CMap ",b"1 ","Type"),
                     (b"/Local",b"(Local)","Name"),(b"/Local",b"/Other","Name"),
                     (b"1 /CID",b"0 /CID","Mode"),(b"1 /CID",b"1.0 /CID","Mode"),
                     (b"1 /CID",b"2 /CID","Mode"),(b"1 /CID",b"(1) /CID","Mode")):
                data=sample(b"q Q",CODE,modern,entries=META.replace(before,after))
                errors=self.validate(data,*(("font.cmap"+error,) if modern else ()))
                if modern:
                    self.assertEqual(errors["font.cmap"+error]["ObjectNumber"],8)

    def test_omissions_and_constructed_collection(self):
        alt=b"/CIDSystemInfo 3 dict dup begin /Registry (Adobe) def /Ordering (UCS) def /Supplement 0 def end def "
        self.validate(sample(b"q Q",CODE.replace(SYSTEM,alt),True,entries=META))
        for before,after,error in ((b"/CMapName /Local def ",b"","Name"),(b"/WMode 1 def ",b"","Mode"),
                      (SYSTEM,b"","System"),(b"Adobe",b"Other","System"),(b"(UCS)",b"(Japan1)","System"),
                      (b"Supplement 0",b"Supplement 1","System"),(b"Supplement 0",b"Supplement 0.","System")):
            data=sample(b"q Q",CODE.replace(before,after),True,entries=META)
            self.validate(data,"font.cmap"+error)
        for info in (b"42",b"<<>>",b"<< /Registry (Adobe) /Ordering (UCS) /Supplement -1 >>"):
            self.validate(sample(b"q Q",CODE,True,entries=META.replace(cid.system(b"UCS",supp=0),info)),
                          "font.cidSystem")

    def test_identity_font_and_unicode_collection_are_independent(self):
        code=CODE.replace(b"<00> <ff>",b"<0000> <ffff>").replace(b"<41>",b"<0001>").replace(b"<42>",b"<0002>")
        for enc in (b"/Identity-H",b"/Identity-V"):
            data=cid.doc(enc=enc,order=b"Identity",supp=0,modern=True,code=b"00010002",program=fonts.truetype(False),
                         gids=b"/Identity",uni=code,extra={12:core.stream(code,META)})
            self.validate(data)
            self.assertEqual(self.inspect(data)["Text"],"\U0002003eB")

    def test_immediate_base_and_local_overrides(self):
        parent=core.stream(CODE,META)
        nested=core.stream(b"/CMapName /Middle def /Local usecmap "+pairs((65,"m")),b"/UseCMap 9 0 R")
        for modern in False,True:
            def data(name,maps,base=10):
                return sample(show(b"(AB) Tj"),b"/"+name+b" usecmap "+maps,modern,
                              entries=b"/UseCMap %d 0 R"%base,more={9:parent,10:nested})
            # A local duplicate is legal if both assignments differ from the base.
            changed=data(b"Middle",pairs((65,"\U0002003e"),(65,"\U0002003e")))
            self.validate(changed)
            self.assertEqual(self.inspect(changed)["Text"],"\U0002003eB")
            for maps in (pairs((65,"m")),pairs((65,"c"),(65,"m")),pairs((66,"B")),
                         b"1 beginbfrange <41> <42> [<0078> <0042>] endbfrange"):
                self.validate(data(b"Middle",maps),*(("font.cmapDelta",) if modern else ()))
            self.validate(data(b"Wrong",pairs((65,"b"))),*(("font.cmapBase",) if modern else ()))
            self.validate(data(b"Wrong",pairs((65,"b")),9),*(("font.cmapBase",) if modern else ()))

    def test_named_unicode_base_accepts_changes_only(self):
        for mapped in ("new","\u3001"):
            body=b"/Adobe-Japan1-UCS2 usecmap 1 beginbfchar <027a> <"+mapped.encode("utf-16-be").hex().encode()+b"> endbfchar"
            data=cid.doc(enc=b"/Identity-H",code=b"027a",modern=True,program=fonts.truetype(False),gids=b"9 0 R",
                         uni=body,extra={9:cid.mapping((634,1)),12:core.stream(body,b"/UseCMap /Adobe-Japan1-UCS2")})
            self.validate(data,*(("font.cmapDelta",) if mapped=="\u3001" else ()))
            self.assertEqual(self.inspect(data)["Text"],mapped)


if __name__=="__main__":
    unittest.main()
