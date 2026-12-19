"""Content-order, replacement, reversed text and extraction provenance."""
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_fonts as fonts
from test_cid_maps import doc as composite, mapping
from test_text_dictionaries import details
import test_validation as diag


SPACE = b"1 begincodespacerange <00> <ff> endcodespacerange\n"


def pairs(*entries):
    return (b"%d beginbfchar "%len(entries)+b" ".join(b"<%02x> <%s>"%(c,s.encode("utf-16-be").hex().encode())
             for c,s in entries)+b" endbfchar")


def sample(body,unicode=None,modern=False,more=None,resources=b"",tagged=b"",font=None,entries=b""):
    """Use only the two genuine outlines in the compact font for A and B."""
    face = (font or (b"/Type /Font /Subtype /Type1 /BaseFont /Shapes /FirstChar 65 /LastChar 66 "
                     b"/Widths [800 800] /FontDescriptor 6 0 R"))
    face = b"<< "+face+(b" /ToUnicode 8 0 R" if unicode is not None else b"")+b" >>"
    extra = {3:doc.page(b"/Resources << /Font << /F 5 0 R >> "+resources+b" >>"),5:face,
             6:details(b"Shapes")[:-2]+b"/FontFile3 7 0 R >>",
             7:core.stream(fonts.cff(),b"/Subtype /Type1C")}
    if unicode is not None:
        extra[8] = core.stream(unicode,entries)
    if tagged:
        extra[1] = doc.catalog(tagged)
    extra.update(more or {})
    if isinstance(body,list):
        refs = [b"4 0 R"]
        for piece in body[1:]:
            n = max(extra)+1
            extra[n] = core.stream(piece)
            refs.append(b"%d 0 R"%n)
        extra[3] = extra[3].replace(b"/Contents 4 0 R",b"/Contents ["+b" ".join(refs)+b"]")
        body = body[0]
    return diag.base(body,extra,modern)


def show(code):
    return b"BT /F 10 Tf 5 78 Td 12 TL "+code+b" ET"


class TestExtraction(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def glyphs(self,source):
        self.render(source)
        return self.page["Glyphs"]

    def test_explicit_name_collection_and_inverted_map_sources(self):
        for modern in False,True:
            raw = sample(show(b"(AB) Tj"),modern=modern)
            left = self.glyphs(raw)
            self.assertEqual(self.page["Text"],"\u03a9B")
            self.assertEqual([g["UnicodeSource"] for g in left],["GlyphName"]*2)
            right = self.glyphs(sample(show(b"(AB) Tj"),SPACE+pairs((65,"\U0001f602c")),modern))
            self.assertEqual(self.page["Text"],"\U0001f602cB")
            self.assertEqual([g["UnicodeSource"] for g in right],["ToUnicode","GlyphName"])
            self.assertEqual([(g["Id"],g["X"]) for g in left],[(g["Id"],g["X"]) for g in right])
            data = composite(code=b"3001",program=fonts.truetype(False),gids=b"9 0 R",
                             extra={9:mapping((634,1))},modern=modern)
            glyph, = self.glyphs(data)
            self.assertEqual((glyph["UnicodeSource"],glyph["CharacterCode"],glyph["CodeLength"],glyph["Text"]),
                             ("CharacterCollection",0x3001,2,"\u3001"))
            for table,source,value in ((False,"Unresolved",""),(True,"EmbeddedMap","A")):
                data = composite(code=b"0001",order=b"Identity",enc=b"/Identity-H",program=fonts.truetype(table),
                                 gids=b"/Identity",modern=modern)
                g, = self.glyphs(data)
                self.assertEqual((g["UnicodeSource"],g["Text"],g["Id"]),(source,value,1))

    def test_reversed_chars_unit_is_each_source_code_in_each_string(self):
        for modern in False,True:
            cmap = SPACE+pairs((65,"\U0001f642"),(66,"fi"))
            ops = b"/ReversedChars BMC (AB) Tj [(BA) 25 (AB)] TJ (AB) ' 0 0 (BA) \" EMC"
            data = sample(show(ops),cmap,modern)
            self.validate(data)
            glyphs = self.glyphs(data)
            self.assertEqual(self.page["Text"].splitlines(),
                             ["fi\U0001f642\U0001f642fifi\U0001f642","fi\U0001f642","\U0001f642fi"])
            self.assertEqual("".join(g["Text"] for g in glyphs),"\U0001f642fifi\U0001f642\U0001f642fi\U0001f642fifi\U0001f642")
            self.assertAlmostEqual(glyphs[4]["X"],36.75)

    def test_rtl_runs_and_combining_sequences_do_not_reverse_twice(self):
        # A combining mark and a two-code-point ligature belong to their
        # source codes. The surrounding Latin text remains in content order.
        cmap = SPACE+pairs((65,"\u05d1\u05b0"),(66,"\u05d0"),(120,"x"),(121,"y"))
        data = sample(show(b"(x) Tj /ReversedChars BMC /Span BMC (AB) Tj EMC (BA) Tj EMC (y) Tj"),cmap)
        self.assertEqual(self.inspect(data)["Text"],"x\u05d0\u05d1\u05b0\u05d1\u05b0\u05d0y")

    def test_reversed_whitespace_edition_rules(self):
        for modern in False,True:
            def fixture(code,white):
                return sample(show(b"/ReversedChars BMC ("+code+b") Tj EMC"),SPACE+pairs((66,white)),modern)
            self.validate(fixture(b"BAAB"," "))
            self.validate(fixture(b"ABA"," "),"content.reversedSpace")
            self.validate(fixture(b"ABA","\t"),*(["content.reversedSpace"] if modern else []))

    def test_code_and_scope_order_across_page_stream_boundaries(self):
        parts = [b"BT /F",b"10 Tf 5 78 Td /ReversedChars BMC /Span << /MCID 2 >> BDC (AB)",
                 b"Tj [(AB)",b"25 (BA)] TJ EMC EMC /Span << /MCID 1 /ActualText (at) >>",
                 b"BDC (AB) Tj EMC ET"]
        structure = (b"/StructTreeRoot << /K << /S /Document /Pg 3 0 R "
                     b"/K [<< /S /P /K 1 >> << /S /P /K 2 >>] >> >>")
        result = self.inspect(sample(parts,SPACE+pairs((65,"a"),(66,"b")),tagged=structure))
        self.assertEqual(result["Text"],"babaabat")
        self.assertEqual(result["MarkedContent"],{"1":"at","2":"babaab"})
        self.assertEqual(result["LogicalText"].splitlines(),["at","babaab"])

    def test_reversed_multibyte_codes_keep_boundary_and_advances(self):
        data = composite(order=b"Identity",enc=b"/Identity-V",program=fonts.truetype(False),gids=b"/Identity",
            data=show(b"/ReversedChars BMC <00010002> Tj EMC"),
            uni=b"1 begincodespacerange <0000> <ffff> endcodespacerange 2 beginbfchar <0001> <00660069> <0002> <d83dde01> endbfchar")
        glyphs = self.glyphs(data)
        self.assertEqual(self.page["Text"],"\U0001f601fi")
        self.assertEqual([g["CharacterCode"] for g in glyphs],[1,2])
        self.assertEqual([g["CodeLength"] for g in glyphs],[2,2])
        self.assertAlmostEqual(glyphs[1]["Y"]-glyphs[0]["Y"],10)

    def test_marked_replacements_omissions_and_alternatives(self):
        data = sample(show(b"/Artifact BMC (B) Tj EMC /Span << /ActualText (a) >> BDC "
                     b"/Span << /ActualText (child) >> BDC (B) Tj EMC EMC "
                     b"/Span << /ActualText () /Alt (fallback) >> BDC (A) Tj EMC "
                     b"/Span << /ActualText (z) /E (ignore) >> BDC EMC "
                     b"/Span << /E (Book) >> BDC (B) Tj EMC ")+
                     b"/Span << /Alt (picture) >> BDC 1 1 2 2 re f EMC")
        result = self.inspect(data,"--expand")
        self.assertEqual(result["Text"],"BazB")
        self.assertEqual(result["LogicalText"],"azBpicture")
        self.assertEqual(result["ExpandedLogicalText"],"az Book picture")

    def test_actual_text_languages_bom_and_literal_line_breaks(self):
        def replacement(text):
            return b"/Span << /ActualText <"+text.hex().encode()+b"> /MCID 0 >> BDC EMC"
        for modern,raw in ((False,b"\xfe\xff"+b"\0\n\0\x1bde\0\x1b"+"Ä".encode("utf-16be")),
                           (True,b"\xef\xbb\xbf\n\x1bde\x1b"+"Ä".encode())):
            data = sample(replacement(raw),modern=modern)
            self.validate(data)
            self.assertEqual(self.inspect(data)["MarkedContent"]["0"],"\nÄ")
            self.validate(sample(replacement(b"\xfe\xff\xd8\x00"),modern=modern),"TextEncoding")
        self.validate(sample(b"/P << /ActualText (x) >> BDC EMC"),"content.marked.span")
        self.validate(sample(b"/Span << /ActualText 2 >> BDC EMC"),"content.marked.text")

    def test_expanded_span_text_is_keyed_by_stream_and_id(self):
        structure = (b"/StructTreeRoot << /K << /S /Document /Pg 3 0 R /K ["
                     b"<< /S /P /K << /Type /MCR /Stm 8 0 R /MCID 0 >> >> << /S /P /K 0 >>] >> >>")
        form = core.stream(show(b"/Span << /MCID 0 /E (Book) >> BDC (B) Tj EMC"),
                           b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources << /Font << /F 5 0 R >> >>")
        body = show(b"/Span << /MCID 0 /E (Omega) >> BDC (A) Tj EMC")+b" /X Do"
        data = sample(body,more={8:form},tagged=structure,resources=b"/XObject << /X 8 0 R >>")
        result = self.inspect(data,"--expand")
        self.assertEqual(result["Text"],"\u03a9B")
        self.assertEqual(result["LogicalText"].splitlines(),["B","\u03a9"])
        self.assertEqual(result["ExpandedLogicalText"].splitlines(),["Book","Omega"])

    def test_negative_and_zero_metrics_preserve_text_and_physical_order(self):
        for value in (0,-1,-600):
            face = (b"/Type /Font /Subtype /Type1 /BaseFont /Shapes /FirstChar 65 /LastChar 66 "
                    b"/Widths [%d 800] /FontDescriptor 6 0 R"%value)
            data = sample(show(b"(AAAB) Tj"),SPACE+pairs((65,"\u05d0"),(66,"\u05d1")),font=face)
            glyphs = self.glyphs(data)
            self.assertEqual(self.page["Text"],"\u05d0\u05d0\u05d0\u05d1")
            self.assertEqual(len(glyphs),4)
            self.assertAlmostEqual(glyphs[-1]["X"],5+.03*value)

    def test_unicode_parent_precedence_and_stream_space_inheritance(self):
        parent = core.stream(b"/CMapName /Source def /CMapType 2 def "+SPACE+
                             pairs((65,"old"),(66,"fromParent")),b"/CMapName /Source")
        body = show(b"(AB) Tj")
        child = b"/Source usecmap /CMapType 2 def "+pairs((65,"child"))
        for modern in False,True:
            data = sample(body,child,modern,more={9:parent},entries=b"/UseCMap 9 0 R")
            self.validate(data)
            self.assertEqual(self.inspect(data)["Text"],"childfromParent")
            self.validate(sample(body,child+SPACE,modern,more={9:parent},entries=b"/UseCMap 9 0 R"),"font.cmapSpace")
            self.validate(sample(body,pairs((65,"x")),modern,more={9:parent},entries=b"/UseCMap 9 0 R"),"font.cmapBase")

    def test_unused_unicode_stream_domain_and_cmap_type(self):
        for body,code in [
                (pairs((65,"a")),"unicodeSpace"),
                (b"/CMapType 1 def "+SPACE,"unicodeType"),
                (b"1 begincodespacerange <10> <30> endcodespacerange "+pairs((65,"x")),"cmapDomain"),
                (SPACE+b"1 begincidchar <41> 1 endcidchar","cmapOperator"),
                (b"2 begincodespacerange <00> <50> <4f> <7f> endcodespacerange","cmapOverlap")]:
            result = self.validate(sample(b"q Q",body),"font."+code)
            self.assertEqual(result["font."+code]["ObjectNumber"],8)

    def test_wrong_to_unicode_lengths_do_not_change_character_segmentation(self):
        cmap = b"1 begincodespacerange <00> <ff> endcodespacerange "+pairs((1,"a"),(2,"b"))
        data = composite(code=b"00010002",enc=b"/Identity-H",order=b"Identity",
                         program=fonts.truetype(False),gids=b"/Identity",uni=cmap)
        self.validate(data,"font.unicodeSpace","font.cmapDomain")
        glyphs = self.glyphs(data)
        self.assertEqual([(g["Id"],g["Text"]) for g in glyphs],[(1,""),(2,"")])
        self.assertAlmostEqual(glyphs[1]["X"],56)

    def test_search_offsets_follow_reversed_clusters_and_replacements(self):
        data = sample(show(b"/ReversedChars BMC (AB) Tj EMC /Span << /ActualText (  ok) >> BDC EMC"),
                      SPACE+pairs((65,"fi"),(66,"\U0001f600")))
        self.render(data)
        self.assertEqual(self.page["Text"],"\U0001f600fi  ok")
        for flags in ([],["--logical"]):
            line = subprocess.check_output([*core.CHECK,"search",self.source,"FI ok",*flags],timeout=30)
            hit = json.loads(line)
            self.assertEqual((hit["Start"],hit["Length"]),(2,6))

    def test_artifacts_and_pattern_marks_do_not_supply_logical_text(self):
        tile = core.stream(b"/Span << /ActualText (pattern) /E (pattern) >> BDC 1 1 1 1 re f EMC",
                           b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 2 /BBox [0 0 5 5] "
                           b"/XStep 5 /YStep 5 /Resources << >>")
        body = (b"/Artifact BMC /Span << /ActualText (head) >> BDC EMC EMC "
                b"/Pattern cs /Tile scn 1 1 20 20 re f /Span << /ActualText (body) >> BDC EMC")
        result = self.inspect(sample(body,more={8:tile},resources=b"/Pattern << /Tile 8 0 R >>"),"--expand")
        self.assertEqual(result["Text"],"headbody")
        self.assertEqual(result["LogicalText"],"body")
        self.assertEqual(result["ExpandedLogicalText"],"body")


    def test_phrase_boundaries_and_whitespace_in_descriptions(self):
        for modern in False,True:
            body = show(b"(B) Tj /Span << /E (Book) >> BDC (B) Tj EMC (B) Tj "
                        b"/Span << /E ( Text ) >> BDC EMC (B) Tj")
            result = self.inspect(sample(body,modern=modern),"--expand")
            self.assertEqual(result["Text"],"BBBB")
            self.assertEqual(result["ExpandedLogicalText"],"B Book B Text B")
            body = show(b"/Span << /Alt (first) >> BDC (A) Tj EMC /Span << /Alt (second) >> BDC EMC")
            self.assertEqual(self.inspect(sample(body,modern=modern))["LogicalText"],"first second")
            body = show(b"/Artifact BMC (A) Tj EMC (B) '")
            self.assertEqual(self.inspect(sample(body,modern=modern))["LogicalText"],"B")

    def test_block_replacements_and_explicit_breaks_survive_structure(self):
        for modern in False,True:
            structure = (b"/StructTreeRoot << /K << /S /Document /Pg 3 0 R /K [ "
                         b"<< /S /P /ActualText (wor) >> << /S /P /ActualText (d) >> "
                         b"<< /S /Span /Alt (foo) >> << /S /Span /Alt (bar) >> "
                         b"<< /S /Span /E (test) >> << /S /Span /ActualText (end\\r\\n) >>] >> >>")
            result = self.inspect(sample(b"",modern=modern,tagged=structure),"--expand")
            self.assertEqual(result["LogicalText"].replace("\r\n","\n"),"word\nfoo barend\n")
            self.assertEqual(result["ExpandedLogicalText"].replace("\r\n","\n"),"word\nfoo bar test end\n")
            self.assertTrue(result["ExpandedLogicalText"].endswith("\r\n"))

    def test_numbered_descendants_of_replacement_are_consumed_once(self):
        structure = (b"/StructTreeRoot << /K << /S /Document /Pg 3 0 R /K ["
                     b"<< /S /P /K [0 1] /Alt (no fallback) >> << /S /P /K 2 >>] >> >>")
        body = show(b"/Span << /ActualText (outer) >> BDC /Span << /MCID 0 >> BDC (A) Tj EMC "
                    b"/Span << /MCID 1 >> BDC (B) Tj EMC EMC /P << /MCID 2 >> BDC "
                    b"/Span << /ActualText (\\ninside) >> BDC (B) Tj EMC EMC")
        result = self.inspect(sample(body,tagged=structure))
        self.assertEqual(result["MarkedContent"],{"0":"Ω","1":"B","2":"\ninside"})
        self.assertEqual(result["LogicalText"],"outer\ninside")
        omitted = self.inspect(sample(body.replace(b"(outer)",b"()"),tagged=structure))
        self.assertEqual(omitted["LogicalText"],"\ninside")

    def test_unused_stream_dictionary_metadata_does_not_override_to_unicode(self):
        cmap = b"/CMapName /Right def /WMode 1 def "+SPACE+pairs((65,"found"))
        for modern in False,True:
            data = sample(show(b"(A) Tj"),cmap,modern,entries=b"/CMapName /Other /WMode 0 /Type /Ignored")
            self.validate(data,*(("font.cmapName","font.cmapMode","font.cmapType") if modern else ()))
            self.assertEqual(self.inspect(data)["Text"],"found")


if __name__=="__main__":
    unittest.main()
