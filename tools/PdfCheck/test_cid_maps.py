"""Independent cases for ISO 32000, 9.7 and 9.10."""
import struct
import unittest

import test_fonts as fonts
import test_pdf as core
import test_validation as diag


def system(order=b"Japan1",reg=b"Adobe",supp=7):
    return b"<< /Registry ("+reg+b") /Ordering ("+order+b") /Supplement %d >>"%supp


def cmap(commands,name=b"Local",order=b"Japan1",mode=0,parent=b"",add=b"",supp=7,header=None):
    info = system(order,supp=supp)
    dictionary = (b"/Type /CMap /CMapName /"+name+b" /CIDSystemInfo "+info+b" /WMode %d "%mode+
                  (b"/UseCMap "+parent if parent else b"")+add)
    data = (b"/CIDInit /ProcSet findresource begin 12 dict begin begincmap\n/CIDSystemInfo "+
            (header or info)+b" def /CMapName /"+name+b" def /CMapType 1 def /WMode %d def\n"%mode+
            commands+b"\nendcmap CMapName currentdict /CMap defineresource pop end end\n")
    return core.stream(data,dictionary)


def doc(code=b"30013001",enc=b"/UniJIS-UTF16-H",order=b"Japan1",reg=b"Adobe",supp=7,
        program=None,gids=None,extra=None,metrics=b"",modern=False,paint=True,uni=None,face=b"Fixture",
        data=None,collection=None):
    font = (b"<< /Type /Font /Subtype /Type0 /BaseFont /"+face+b" /Encoding "+enc+
            b" /DescendantFonts [6 0 R] "+(b" /ToUnicode 12 0 R" if uni else b"")+b" >>")
    child = (b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /"+face+b" /FontDescriptor 7 0 R "
             b"/CIDSystemInfo "+(collection or system(order,reg,supp))+b" /DW 800 "+metrics+
             (b" /CIDToGIDMap "+gids if gids else b"")+b" >>")
    desc = (b"<< /Type /FontDescriptor /FontName /"+face+b" /Flags 4 /FontBBox [0 0 1000 1000] "
            b"/ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 750 /StemV 70 "+
            (b"/FontFile2 8 0 R" if program else b"")+b" >>")
    page = core.PAGE[:-2] + b" /Resources << /Font << /F 5 0 R >> >> >>"
    objects = {3:page,5:font,6:child,7:desc}
    if program:
        objects[8] = core.stream(program,b"/Length1 %d"%len(program))
    if uni:
        objects[12] = core.stream(uni)
    objects.update(extra or {})
    for n in range(8,max(objects)+1):
        objects.setdefault(n,b"null")
    content = data or (b"BT /F 20 Tf 40 60 Td <"+code+b"> Tj ET" if paint else b"q Q")
    return diag.base(content,objects,modern)


def mapping(*pairs):
    data = bytearray((max(i for i,v in pairs)+1)*2)
    for i,value in pairs:
        struct.pack_into(">H",data,2*i,value)
    return core.stream(data)


def embedded(*pairs,**args):
    extra = {9:mapping(*pairs),**args.pop("extra",{})}
    return doc(program=fonts.truetype(include_cmap=False),gids=b"9 0 R",extra=extra,**args)


BASIC = b"1 begincodespacerange <00> <ff> endcodespacerange\n"


class TestCidMaps(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = diag.TestValidation.validate

    def ids(self,data):
        self.render(data)
        return [g["Id"] for g in self.page["Glyphs"]]

    def test_collection_registry_order_and_supplement(self):
        for modern in False,True:
            self.validate(doc(paint=False,modern=modern,supp=0))
            self.validate(doc(paint=False,modern=modern,order=b"GB1"),"font.cidCollection")
            self.validate(doc(paint=False,modern=modern,reg=b"Other"),"font.cidCollection")
            self.validate(doc(paint=False,modern=modern,supp=-1),"font.cidSystem")
            self.validate(doc(paint=False,modern=modern,collection=b"<< /Registry /Adobe /Ordering (Japan1) /Supplement 0 >>"),
                          "font.cidSystem")
            data = doc(enc=b"/Identity-V",order=b"Private",reg=b"ADBE_Local" if modern else b"Local",
                       program=fonts.truetype(include_cmap=False),
                       gids=b"/Identity",modern=modern,paint=False)
            self.validate(data)

    def test_embedded_encoding_and_collection_must_agree(self):
        def unused(stream):
            return embedded((1,1),enc=b"10 0 R",extra={10:stream},paint=False)
        self.validate(unused(cmap(BASIC,supp=4)))
        self.validate(unused(cmap(BASIC,order=b"GB1")),"font.cidCollection")
        self.validate(unused(cmap(BASIC,header=system(b"GB1"))),"font.cmapSystem")
        self.validate(unused(cmap(BASIC,header=system(supp=2))),"font.cmapSystem")
        self.validate(unused(cmap(BASIC,header=b"3 dict dup begin /Registry (Other) def /Ordering (Japan1) def /Supplement 7 def end")),
                      "font.cmapSystem")

    def test_type_two_external_ignores_map_only_for_pdf_two(self):
        for modern in False,True:
            kwargs = dict(gids=b"9 0 R",extra={9:mapping((634,2))},modern=modern)
            # Validate the file rule separately from a local substitute,
            # which is reported as a reader limitation once text is shown.
            self.validate(doc(paint=False,**kwargs),*([] if modern else ["font.externalGlyphMap"]))
            self.assertEqual(self.ids(doc(**kwargs)),self.ids(doc(modern=modern)))
            self.validate(doc(enc=b"/Identity-H",modern=modern,paint=False),"font.identityEmbedding")
            self.validate(doc(enc=b"8 0 R",extra={8:cmap(BASIC)},paint=False,modern=modern),"font.externalCMap")

    def test_type_two_actual_program_count_separate_from_width_runs(self):
        data = embedded((634,2),metrics=b"/W [50000 65000 150] /W2 [60000 65535 -500 320 800]")
        self.validate(data)
        self.validate(embedded((634,2),(65200,3),paint=False),"font.glyphIndex")
        advice = self.validate(doc(program=fonts.truetype(include_cmap=False),paint=False))
        self.assertEqual(advice["font.implicitGlyphMap"]["Severity"],"Advice")
        self.validate(doc(program=fonts.truetype(include_cmap=False),paint=False,modern=True),"font.missingGlyphMap")
        for value in [b"",b"\0\0\1",bytes(131074)]:
            self.validate(doc(program=fonts.truetype(include_cmap=False),gids=b"9 0 R",extra={9:core.stream(value)},paint=False),
                          "font.glyphMapLength")

    def test_predefined_horizontal_vertical_glyph_selection_and_origins(self):
        metrics = b"/W [634 [600] 7887 [910]] /W2 [7887 [-750 270 800]]"
        for modern in False,True:
            for vertical in False,True:
                encoding = b"/UniJIS-UTF16-"+(b"V" if vertical else b"H")
                data = embedded((634,1),(7887,2),enc=encoding,metrics=metrics,modern=modern)
                self.assertEqual(self.ids(data),[2,2] if vertical else [1,1])
                self.assertEqual(self.page["Text"],"\u3001\u3001")
                origins = [(round(g["X"],2),round(g["Y"],2)) for g in self.page["Glyphs"]]
                self.assertEqual(origins,[(34.6,46),(34.6,61)] if vertical else [(40,30),(52,30)])

    def test_three_level_use_cmap_mapping_and_notdef_precedence(self):
        root = cmap(BASIC+b"3 begincidchar <41> 634 <42> 7887 <43> 634 endcidchar "
                    b"1 beginnotdefrange <40> <47> 634 endnotdefrange",name=b"Root")
        mid = cmap(b"/Root usecmap 1 begincidchar <41> 7887 endcidchar",name=b"Mid",parent=b"10 0 R")
        leaf = cmap(b"/Mid usecmap 2 begincidchar <42> 634 <43> 2000 endcidchar "
                    b"1 beginnotdefchar <43> 7887 endnotdefchar",name=b"Leaf",parent=b"11 0 R",mode=1)
        data = embedded((634,1),(7887,2),code=b"4142434448",enc=b"13 0 R",extra={10:root,11:mid,13:leaf})
        self.assertEqual(self.ids(data),[2,1,2,1,0])
        self.assertEqual([round(g["Y"],1) for g in self.page["Glyphs"]],[47.6,67.6,87.6,107.6,127.6])
        self.validate(data)

    def test_cmap_redefinitions_domain_overlap_and_block_counts(self):
        def check(program,code):
            data = embedded((1,1),enc=b"10 0 R",extra={10:cmap(program)},paint=False)
            self.validate(data,"font."+code)
        check(b"2 begincodespacerange <00> <7f> <7f> <8f> endcodespacerange","cmapOverlap")
        check(b"2 begincodespacerange <00> <7f> <7f40> <80fe> endcodespacerange","cmapOverlap")
        check(b"1 begincodespacerange <8140> <9ffc> endcodespacerange 1 begincidchar <8210> 1 endcidchar","cmapDomain")
        check(BASIC+b"1 begincidchar <41> 42 endcidrange","cmapBlock")
        check(BASIC+b"1 begincidchar <41> 42","cmapBlock")
        check(BASIC+b"1.0 begincidchar <41> 42 endcidchar","cmapCount")
        check(BASIC+b"101 begincidchar "+b"<41> 42 "*101+b"endcidchar","cmapCount")

    def test_parent_name_and_inherited_codespace(self):
        def check(commands,code):
            root = cmap(BASIC,name=b"Parent")
            child = cmap(commands,parent=b"10 0 R")
            data = embedded((1,1),enc=b"11 0 R",extra={10:root,11:child},paint=False)
            self.validate(data,"font."+code)
        check(b"/Wrong usecmap","cmapBase")
        check(b"/Parent usecmap "+BASIC,"cmapSpace")
        check(b"/Parent usecmap /Parent usecmap","cmapBase")
        check(b"1 begincidchar <41> 1 endcidchar /Parent usecmap","cmapBase")

    def test_kr9_collection_three_encodings_and_identity_fallback(self):
        for encoding,code in [(b"/UniAKR-UTF8-H",b"ed959c"),(b"/UniAKR-UTF16-H",b"d55c"),
                              (b"/UniAKR-UTF32-H",b"0000d55c"),(b"/Identity-H",b"0b13")]:
            data = embedded((2835,1),order=b"KR",supp=9,enc=encoding,code=code*2,
                            metrics=b"/W [2835 [567]]",modern=True)
            self.assertEqual(self.ids(data),[1,1],encoding)
            self.assertEqual(self.page["Text"],"\ud55c\ud55c")
            self.assertAlmostEqual(self.page["Glyphs"][1]["X"],51.34)

    def test_unicode_precedence_and_substitute_glyph_do_not_relabel_cid(self):
        c = cmap(BASIC+b"1 begincidchar <41> 634 endcidchar 1 beginnotdefchar <41> 2 endnotdefchar")
        for unicode,text in [(None,"\u3001"),(b"1 beginbfchar <41> <03a9> endbfchar","\u03a9")]:
            data = embedded((2,2),enc=b"10 0 R",extra={10:c},code=b"4141",uni=unicode,metrics=b"/W [2 [250]]")
            self.assertEqual(self.ids(data),[2,2])
            self.assertEqual(self.page["Text"],text*2)
            self.assertAlmostEqual(self.page["Glyphs"][1]["X"],45)

    def test_legacy_and_unicode_cmap_supplementary_plane(self):
        data = embedded((13839,2),(634,1),code=b"d840dc0b3001",modern=True)
        self.assertEqual(self.ids(data),[2,1])
        self.assertEqual(self.page["Text"],"\U0002000b\u3001")
        # A Unicode source code translated to an aliased CID is decoded via
        # that collection's reverse table, not copied from the original code.
        data = embedded((14,1),order=b"KR",supp=9,enc=b"/UniAKR-UTF16-H",code=b"00ad20112010",modern=True)
        self.assertEqual(self.ids(data),[1,1,1])
        self.assertEqual(self.page["Text"],"---")


if __name__=="__main__":
    unittest.main()
