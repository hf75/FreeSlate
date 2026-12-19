"""ISO 32000-1/-2 9.7-9.8. CIDFont class, Style and missing-code handling."""
import unittest

import test_pdf as core
import test_fonts as fonts
import test_programs as programs
import test_cid_maps as cid
import test_type_extra as shapes
import test_validation as checks
import test_text_dictionaries as descriptors


def font(add, modern, order=b"Japan1", extra=None, program=None):
    raw = program or fonts.truetype(include_cmap=False)
    descriptor = descriptors.details(b"Fixture").replace(b"/Flags 32",b"/Flags 4")
    descriptor = descriptor[:-2] + b" /FontFile2 8 0 R " + add + b" >>"
    return cid.doc(enc=b"/Identity-H",modern=modern,order=order,program=raw,gids=b"/Identity",
                   reg=b"ADBE_Local" if modern and order==b"Custom" else b"Adobe",
                   extra={7:descriptor,**(extra or {})},paint=False)


class TestCidClasses(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def test_partial_class_metrics_accept_references_before_or_after_font(self):
        for modern in (False,True):
            subset = b"<< /Type /FontDescriptor /FontName /Fixture-Ruby /Flags 2 /Ascent 610 /AvgWidth 604 >>"
            add = b"/FD << /Ruby 9 0 R /HKana << /Leading 20 >> /Proportional << /StemH 32 >> >>"
            self.validate(font(add,modern,extra={9:subset}))
            self.validate(font(b"/FD << /Ruby 9 0 R >>",modern,extra={9:subset,10:descriptors.details()}))
            # The first standalone-looking descriptor is a class override.
            # A different object without an owning font still needs a complete descriptor.
            self.validate(font(add,modern,extra={9:subset,10:subset}),"font.descriptorEntries")
            first = b"<< /Type /FontDescriptor /AvgWidth 500 >>"
            descriptor = descriptors.details(b"Face")[:-2]+b" /FD << /Ruby 5 0 R >> /FontFile2 9 0 R >>"
            raw = fonts.truetype(include_cmap=False)
            self.validate(checks.base(b"q Q",{
                5:first,6:descriptor,
                7:b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Face /DW 800 "
                  b"/CIDToGIDMap /Identity /CIDSystemInfo "+cid.system()+b" /FontDescriptor 6 0 R >>",
                8:b"null",9:core.stream(raw,b"/Length1 %d"%len(raw))},modern))

    def test_known_class_keys_depend_on_the_character_collection(self):
        for modern in (False,True):
            for ordering,good,bad in [(b"Japan1",b"HKanaRot",b"Hangul"),(b"Japan2",b"HojoKanji",b"Ruby"),
                                      (b"GB1",b"Hanzi",b"Kanji"),(b"CNS1",b"HRomanRot",b"Hanja"),
                                      (b"Korea1",b"Hanja",b"Hanzi"),(b"KR",b"Hangul",b"HKana")]:
                def names(value):
                    return font(b"/FD << /"+value+b" << /StemV 70 >> >>",modern,ordering)
                self.validate(names(good))
                self.validate(names(bad),*(["font.className"] if ordering!=b"KR" or modern else []))
            self.validate(font(b"/FD << /MyClass << /CapHeight 707 >> >>",modern,b"Custom"))

    def test_class_cannot_supply_a_new_program_or_nested_cid_fields(self):
        for modern in (False,True):
            def override(values):
                return font(b"/FD << /Ruby << "+values+b" >> >>",modern)
            for entry in [b"/FontFile 8 0 R",b"/FontFile2 8 0 R",b"/FontFile3 8 0 R",
                          b"/Style << >>",b"/Lang /en",b"/CIDSet 8 0 R",b"/FD << >>"]:
                self.validate(override(entry),"font.classKey")
            for entry in [b"/StemV -1",b"/Ascent (700)",b"/Descent 200",b"/FontBBox [0 0 7]",
                          b"/Flags 3.0",b"/Type /Font"]:
                self.validate(override(entry),"font.classMetric")
            self.validate(override(b"/StemV 90 /Descent -210 /FontBBox [0 -222 800 720] /Style null"))

    def test_panose_agrees_with_embedded_family_class_and_all_ten_digits(self):
        classification = bytes.fromhex("0801 020b0604020202020204")
        parts = programs.tables(fonts.truetype(include_cmap=False))
        parts[b"OS/2"] = bytes(30)+classification+bytes(36)
        raw = programs.pack(parts)
        for modern in (False,True):
            def style(value):
                return font(b"/Style << /Panose <"+value.hex().encode()+b"> >>",modern,program=raw)
            self.validate(style(classification))
            self.validate(style(classification[1:]),"font.style")
            for at in (0,1,2,11):
                wrong = bytearray(classification)
                wrong[at] ^= 1
                self.validate(style(wrong),"font.panose")
            self.validate(font(b"",modern,program=raw))

    def test_ec3_type_three_name_is_optional_and_must_match_if_present(self):
        def sample(modern,name):
            descriptor = descriptors.details().replace(b"/FontName /Helvetica",name)
            glyph = (shapes.TYPE3[:-2].replace(b"/MacRomanEncoding",b"<< /Differences [65 /A /B] >>")
                     +b"/Resources << >> /FontDescriptor 8 0 R >>")
            return checks.base(b"q Q",{5:glyph,6:core.stream(shapes.COLOR),
                7:core.stream(shapes.STENCIL+b" 10 0 60 70 re f"),8:descriptor},modern)
        self.validate(sample(False,b""),"font.descriptorEntries")
        self.validate(sample(True,b""))
        self.validate(sample(True,b"/FontName /Shapes"))
        self.validate(sample(True,b"/FontName /Other"),"font.descriptorName")
        self.validate(sample(True,b"/FontName (Shapes)"),"font.descriptorEntries")

    def test_longest_invalid_prefix_and_shortest_tie_preserve_the_next_code(self):
        # Codes starting in 81 can be two or three bytes long.
        ranges = (b"3 begincodespacerange <10> <7f> <8140> <815f> <819020> <81903f> endcodespacerange "
                  b"2 begincidchar <41> 634 <819020> 7887 endcidchar")
        for modern in (False,True):
            for sequence,ids in [(b"ff41",[0,1]),(b"810041",[0,1]),(b"81900041",[0,1]),
                                 (b"81902041",[2,1]),(b"418190",[1,0])]:
                data = cid.embedded((634,1),(7887,2),enc=b"10 0 R",code=sequence,
                                    extra={10:cid.cmap(ranges)},modern=modern)
                self.assertEqual(cid.TestCidMaps.ids(self,data),ids,sequence)

    def test_missing_cid_uses_notdef_then_zero_and_the_substitute_advance(self):
        mapping = (cid.BASIC+b"3 begincidchar <41> 600 <42> 601 <43> 602 endcidchar "
                   b"2 beginnotdefchar <41> 634 <42> 7887 endnotdefchar")
        for modern in (False,True):
            data = cid.embedded((634,1),enc=b"10 0 R",code=b"41424344",extra={10:cid.cmap(mapping)},
                                modern=modern,metrics=b"/W [0 [400] 600 602 900 634 [800]]")
            self.assertEqual(cid.TestCidMaps.ids(self,data),[1,0,0,0])
            xs = [g["X"] for g in self.page["Glyphs"]]
            self.assertAlmostEqual(xs[1]-xs[0],2*(xs[2]-xs[1]),places=3)
            self.assertAlmostEqual(xs[2]-xs[1],xs[3]-xs[2],places=3)
