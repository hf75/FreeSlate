"""Independent byte-level controls for embedded programs and dictionary/program agreement."""
import struct
import unittest

import test_pdf as core
import test_fonts as fonts
from test_fonts import num, index
from test_font_iso import remap_font, bmp
from test_cid_maps import doc, mapping
from test_text_dictionaries import details, font, SIMPLE
import test_validation as diag


def tables(data):
    result = {}
    for i in range(struct.unpack_from(">H",data,4)[0]):
        tag,_,p,n = struct.unpack_from(">4sIII",data,12+16*i)
        result[tag] = data[p:p+n]
    return result


def pack(parts,version=b"\0\1\0\0"):
    n = len(parts)
    log = n.bit_length()-1
    head = version+struct.pack(">4H",n,16 << log,log,16*n-(16 << log))
    body = b""
    for tag,data in sorted(parts.items()):
        head += struct.pack(">4sIII",tag,0,12+16*n+len(body),len(data))
        body += data+bytes(-len(data)%4)
    return head+body


def opentype(compact=None,minimal=False,metrics=None):
    raw = fonts.cff() if compact is None else compact
    parts = tables(fonts.truetype())
    parts = {k:v for k,v in parts.items() if k in ((b"cmap",) if minimal else (b"cmap",b"head",b"hhea"))}
    parts[b"CFF "] = raw
    if not minimal:
        parts[b"maxp"] = struct.pack(">IH",0x5000,3)
        parts[b"hmtx"] = b"".join(struct.pack(">Hh",w,0) for w in (metrics or [0,800,800]))
    return pack(parts,b"OTTO")


def simple(program,fmt=b"FontFile2",entries=None,subtype=b"TrueType",name=b"Shapes",alias=None,
           widths=b"800 800",more=b"",encoding=b"",modern=False,paint=False,omit=b"",extra=None):
    fields = b"" if widths is None else b" /FirstChar 65 /LastChar 66 /Widths ["+widths+b"]"
    face = (b"<< /Type /Font /Subtype /"+subtype+b" /BaseFont /"+name+fields+
            b" /FontDescriptor 6 0 R "+encoding+b" >>")
    desc = details(alias or name)[:-2]+b" /"+fmt+b" 7 0 R "+more+b" >>"
    if omit:
        desc = desc.replace(b"/"+omit+b" ",b"/Other ",1)
    page = core.PAGE[:-2] + b" /Resources << /Font << /F 5 0 R >> >> >>"
    if entries is None:
        entries = b"/Length1 %d"%len(program)
    payload = b"BT /F 50 Tf 1 10 Td (AB) Tj ET" if paint else b"q Q"
    return diag.base(payload,{3:page,5:face,6:desc,7:core.stream(program,entries),**(extra or {})},modern)


def compact(raw,**kw):
    return simple(raw,b"FontFile3",b"/Subtype /Type1C",b"Type1",**kw)


def cid(raw,*,kind=b"CIDFontType0C",w=b"/DW 800",extra=b"",content=b"q Q",other=None,modern=False,
        order=b"Identity",name=b"Shapes"):
    page = core.PAGE[:-2] + b" /Resources << /Font << /F 5 0 R >> >> >>"
    font = (b"<< /Type /Font /Subtype /Type0 /BaseFont /"+name+b" /Encoding /Identity-H "
            b"/DescendantFonts [6 0 R] >>")
    child = (b"<< /Type /Font /Subtype /CIDFontType0 /BaseFont /"+name+w+b" /FontDescriptor 7 0 R "
             b"/CIDSystemInfo << /Registry (Adobe) /Ordering ("+order+b") /Supplement 0 >> >>")
    desc = details(name)[:-2]+b" /FontFile3 8 0 R "+extra+b" >>"
    return diag.base(content,{3:page,5:font,6:child,7:desc,8:core.stream(raw,b"/Subtype /"+kind),
                              **(other or {})},modern)


def custom_cff(a,b,local=(),global_=(),regular=530,base=600,faces=(b"Shapes",)):
    """Two name-keyed glyphs with explicit nominal/default widths and optional subroutines."""
    def position(n):
        return b"\x1d"+struct.pack(">i",n)
    private = num(regular)+b"\x14"+num(base)+b"\x15"
    if local:
        private += position(len(private)+6)+b"\x13"
    charstrings = index(b"\x0e",a,b)
    prefix = b"\1\0\4\4"+index(*faces)
    # SIDs 34 and 35 are A and B. Use StandardEncoding.
    strings = index()+index(*global_)
    def dictionary(start):
        return index(position(start)+b"\x0f"+position(start+5)+b"\x11"+
                     num(len(private))+position(start+5+len(charstrings))+b"\x12")
    head = prefix+dictionary(len(prefix+dictionary(0)+strings))+strings
    return head+struct.pack(">BHH",0,34,35)+charstrings+private+(index(*local) if local else b"")


def rectangle(x=100):
    return num(x)+b"\x16"+num(500)+num(520)+num(-500)+b"\x06\x0e"


def drawn_tt(composite=1,flags=2,variant=b"",shape=None,extra=b""):
    """GID 1 is a triangle and GID 2 a composite. All glyph offsets are short."""
    if shape is None:
        shape = (struct.pack(">hhhhhHH",1,0,0,600,700,2,0)+b"\x31\x21\x01"+
                 struct.pack(">hhh",600,-300,700))
    shape += bytes(len(shape)%2)
    other = struct.pack(">hhhhhHH", -1,0,0,600,700,flags,composite)+variant+extra
    other += bytes(len(other)%2)
    return remap_font(fonts.truetype(),glyf=shape+other,
                      loca=struct.pack(">4H",0,0,len(shape)//2,(len(shape)+len(other))//2),
                      maxp=struct.pack(">I14H",65536,3,3,1,3,1,1,0,0,0,0,0,0,1,1))


class TestPrograms(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = diag.TestValidation.validate

    def test_type_two_default_nominal_and_cross_subroutine_advances(self):
        for modern in False,True:
            # First width is +120 above nominalWidthX. hmoveto is in a
            # local subroutine called from a global subroutine.
            a = num(120)+num(-107)+b"\x1d"+rectangle()[2:]
            font = custom_cff(a,rectangle(),[num(120)+b"\x16\x0b"],[num(-107)+b"\x0a\x0b"])
            self.validate(compact(font,widths=b"720 530",modern=modern))
            self.validate(compact(font,widths=b"720 800",modern=modern),"font.programWidth")
            # Deliberately omit the required widths for the recovery check.
            self.render(compact(font,widths=None,modern=modern,paint=True))
            self.assertEqual([g["Id"] for g in self.page["Glyphs"]],[1,2])
            self.assertAlmostEqual(self.page["Glyphs"][1]["X"],37)

    def test_type_two_arithmetic_masks_and_inline_width(self):
        def esc(k):
            return bytes((12,k))
        # Store a number, recover it, multiply and provide the width
        # through a stem instruction. The byte after hintmask is data.
        a = (num(10)+num(1)+esc(20)+num(1)+esc(21)+num(8)+esc(24)+
             num(20)+num(25)+b"\x01\x13\x80"+rectangle())
        b = num(60)+num(100)+num(0)+esc(10)+b"\x16"+num(300)+b"\x06\x0e"
        self.validate(compact(custom_cff(a,b),widths=b"680 660"))
        self.validate(compact(custom_cff(a,b),widths=b"681 659"))
        self.validate(compact(custom_cff(a,b),widths=b"684 660"),"font.programWidth")

    def test_type_two_unused_program_failures(self):
        for broken in (b"",b"\x0b",b"\x0c",num(1)+b"\x05\x0e",num(20)+b"\x04",
                       b"\x0c\x12\x0e",num(-107)+b"\x1d\x0e",num(5)*49+b"\x0e",
                       b"\xff\0",b"\x8b\x8c\x01\x13\x0e",b"\x0c\xff\x0e"):
            with self.subTest(broken=broken):
                raw = custom_cff(rectangle(),broken,global_=[num(-107)+b"\x1d\x0b"])
                self.validate(compact(raw,widths=b"530 530"),"font.type2CharString")

    def test_cff_single_font_offsets_charset_and_header(self):
        c = fonts.cff()
        malformed = [b"",c[:11],c[:3]+b"\0"+c[4:],c[:7]+b"\0"+c[8:],
                     c.replace(b"\x01\x87\0\x23",b"\x01\x87\x01\x87"),
                     c[:-1]+b"A",custom_cff(rectangle(),rectangle(),faces=(b"One",b"Two"))]
        self.validate(compact(c))
        for bad in malformed:
            self.assertNotEqual(c,bad)
            self.validate(compact(bad),"font.compactProgram")

    def test_cid_fdselect_and_character_collection(self):
        c = fonts.cff(True)
        self.validate(cid(c))
        self.validate(cid(c,order=b"Japan1"),"font.programCollection")
        # Replace one of the three format 0 font dictionary indices.
        position = c.rindex(b"\x0c\x25")-4
        start = struct.unpack_from(">I",c,position)[0]
        self.assertEqual(c[start:start+4],bytes(4))
        for change in (b"\0\0\1\0",b"\2\0\0\0",b"\3\0\1\0"):
            self.validate(cid(c[:start]+change+c[start+4:]),"font.compactProgram")

    def test_opentype_cff_full_minimal_and_cid_indexing(self):
        text = b"BT /F 10 Tf 5 10 Td <00010002> Tj ET"
        for minimal in False,True:
            raw = opentype(minimal=minimal)
            self.validate(simple(raw,b"FontFile3",b"/Subtype /OpenType",b"Type1"))
            data = cid(raw,kind=b"OpenType",content=text)
            self.validate(data)
            self.render(data)
            self.assertEqual([g["Id"] for g in self.page["Glyphs"]],[1,2])
            self.assertIn("M100 0",self.html)
        ot = opentype(fonts.cff(True))
        data = cid(ot,kind=b"OpenType",content=text.replace(b"00010002",b"002a012c"))
        self.validate(data)
        self.render(data)
        self.assertEqual([g["Id"] for g in self.page["Glyphs"]],[1,2])

    def test_opentype_required_mapping_and_matching_metrics(self):
        c = opentype(metrics=[0,800,799])
        self.validate(simple(c,b"FontFile3",b"/Subtype /OpenType",b"Type1"),"font.compactAdvance")
        c = pack({b"CFF ":fonts.cff()},b"OTTO")
        self.validate(simple(c,b"FontFile3",b"/Subtype /OpenType",b"Type1"),"font.compactCmap")
        self.validate(compact(fonts.cff(True)),"font.compactKind")
        self.validate(simple(fonts.cff(),b"FontFile3",b"/Subtype /Type1C"),"font.programKind")
        self.validate(simple(fonts.truetype(),b"FontFile3",b"/Subtype /OpenType"))

    def test_truetype_table_offsets_overlap_and_required_tables(self):
        raw = fonts.truetype()
        self.validate(simple(raw))
        for tag in [b"glyf",b"loca",b"maxp",b"head",b"hhea",b"hmtx"]:
            parts = tables(raw)
            del parts[tag]
            self.validate(simple(pack(parts)),"font.sfnt")
        self.validate(simple(fonts.truetype(False)),"font.ttCmap")
        self.validate(doc(program=raw,gids=b"/Identity",paint=False),"font.ttCmap")
        for pos,value in [(12+8,15),(12+12,len(raw)),(12+16+8,140),(12+8,0x80000000)]:
            data = bytearray(raw)
            struct.pack_into(">I",data,pos,value)
            self.validate(simple(bytes(data)),"font.sfnt")

    def test_truetype_glyph_coordinates_composites_and_cycles(self):
        # GID 2 references GID 1 with a translation of (0,0).
        self.validate(simple(drawn_tt(variant=bytes(2))))
        for value in (drawn_tt(),drawn_tt(composite=2,variant=bytes(2)),drawn_tt(composite=3,variant=bytes(2)),
                      drawn_tt(flags=0x4a,variant=bytes(8)),drawn_tt(flags=0x102,variant=bytes(2)+b"\0\x25"),
                      drawn_tt(shape=bytes(4),variant=bytes(2)),
                      drawn_tt(shape=struct.pack(">7H",1,0,0,600,700,1,0)+b"\x39\x04",variant=bytes(2)),
                      drawn_tt(shape=struct.pack(">7H",1,0,0,600,700,1,0)+b"\0\0",variant=bytes(2)),
                      remap_font(fonts.truetype(),loca=struct.pack(">4H",0,2,1,2))):
            self.validate(simple(value),"font.sfnt")

    def test_truetype_subtable_range_and_glyph_index(self):
        for sub in [bmp(65,1,3),bmp(65,1,2)[:-1],bmp(65535,1,2),struct.pack(">HHIII",12,0,16,0,1)]:
            cmap = struct.pack(">4HI",0,1,3,1,12)+sub
            self.validate(simple(remap_font(fonts.truetype(),cmap=cmap)),"font.sfnt")
        broken = struct.pack(">HIIBHII",14,21,1,0,0xfe0f,0,22)
        cmap = struct.pack(">4HI",0,1,0,5,12)+broken
        self.validate(simple(remap_font(fonts.truetype(),cmap=cmap)),"font.sfnt")

    def test_true_type_trailing_metrics_and_em_scaling(self):
        data = fonts.truetype()
        t = tables(data)
        head = t[b"head"][:18]+struct.pack(">H",2048)+t[b"head"][20:]
        hhea = t[b"hhea"][:34]+b"\0\2"
        hmtx = struct.pack(">HhHhh",1024,0,1536,-20,11)
        raw = remap_font(data,head=head,hhea=hhea,hmtx=hmtx)
        encoding = b"/Encoding << /Differences [65 /A /ShapeX] >>"
        self.validate(simple(raw,widths=b"750 750",encoding=encoding))
        self.validate(simple(raw,widths=b"750 755",encoding=encoding),"font.programWidth")
        self.validate(simple(remap_font(raw,hmtx=hmtx[:-1])),"font.sfnt")
        self.validate(simple(remap_font(raw,hhea=hhea[:-1]+b"\4")),"font.sfnt")

    def test_font_file_format_and_decoded_lengths(self):
        tt = fonts.truetype()
        for v in (False,True):
            self.validate(simple(tt,entries=b"",modern=v),"font.ttLength")
            self.validate(simple(tt,entries=b"/Length1 10",modern=v),"font.ttLength")
            self.validate(simple(tt,b"FontFile3",b"/Subtype /TrueType",modern=v),"font.fileSubtype")
            self.validate(simple(tt,subtype=b"Type1",modern=v),"font.programKind")
            self.validate(simple(fonts.cff(),b"FontFile3",b"/Subtype /Type1C /Length1 1",b"Type1",modern=v),
                          "font.compactLengths")
            self.validate(simple(*self.type_one(True),modern=v),"font.type1Binary")

    @staticmethod
    def type_one(ascii_hex=False):
        data,entries = fonts.type1(ascii_hex)
        return data,b"FontFile",entries,b"Type1"

    def test_type_one_simple_cff_and_truetype_advance_agreement(self):
        for args in [self.type_one(),(fonts.cff(),b"FontFile3",b"/Subtype /Type1C",b"Type1"),(fonts.truetype(),)]:
            self.validate(simple(*args))
            self.validate(simple(*args,widths=b"500 800"),"font.programWidth")
            # A producer error is independent of the authored positioning.
            self.render(simple(*args,widths=b"500 800",paint=True))
            self.assertAlmostEqual(self.page["Glyphs"][1]["X"],26)

    def test_pdf20_program_families_require_readable_outline_data(self):
        # Keep each stream dictionary and its declared length intact. The
        # validator must look inside even an unpainted embedded program.
        t1,*fields = self.type_one()
        boundary = int(fields[1].split()[1])
        cases = [
            (lambda data:simple(data,*fields,modern=True), t1, boundary, "type1Program"),
            (lambda data:simple(data,modern=True), fonts.truetype(), 0, "sfnt"),
            (lambda data:compact(data,modern=True), fonts.cff(), 0, "compactProgram"),
            (lambda data:cid(data,modern=True), fonts.cff(True), 0, "compactProgram"),
            (lambda data:simple(data,b"FontFile3",b"/Subtype /OpenType",b"Type1",modern=True),
             opentype(), 0, "sfnt")]
        for wrap,raw,keep,code in cases:
            with self.subTest(format=raw[:4],size=len(raw)):
                self.validate(wrap(raw))
                self.validate(wrap(raw[:keep]+bytes(len(raw)-keep)),"font."+code)

    def test_cid_advances_bound_to_sparse_glyphs_only(self):
        c = fonts.cff(True)
        self.validate(cid(c,w=b"/DW 500 /W [42 [800] 200 250 0 300 300 800]"))
        self.validate(cid(c,w=b"/DW 500 /W [42 [800]]"),"font.cidWidth")
        self.validate(cid(c,w=b"/W [42 42 100 300 [800]]"),"font.cidWidth")
        def tt(w):
            return doc(program=fonts.truetype(False),gids=b"9 0 R",metrics=w,
                       extra={9:mapping((634,2))},paint=False)
        self.validate(tt(b"/W [1 500 0 634 [800]]"))
        self.validate(tt(b"/W [1 500 0 634 [750]]"),"font.cidWidth")

    def test_empty_truetype_slot_is_distinct_from_a_shown_zero_width_glyph(self):
        raw = remap_font(fonts.truetype(False),hmtx=bytes(12))
        def fixture(code,paint):
            return doc(code=code,enc=b"/Identity-H",gids=b"/Identity",program=raw,order=b"Identity",
                       metrics=b"/W [1 2 555]",paint=paint)
        self.validate(fixture(b"0001",False))
        self.validate(fixture(b"0001",True),"font.cidWidth")

    def test_subset_names_and_charset_membership(self):
        for v in False,True:
            def fixture(name,chars,alias=None):
                return compact(fonts.cff(),name=name,more=b"/CharSet ("+chars+b")",alias=alias,modern=v)
            good = b"ABCDEF+Shapes"
            self.validate(fixture(good,b"/B/uni03A9"))
            self.validate(fixture(good,b"/B/uni03A9",b"ABCDDD+Shapes"),"font.descriptorName")
            for bad in (b"abcDEF+Shapes",b"ABC+Shapes",b"ABCDEF+",b"ABCD1F+Shapes"):
                self.validate(fixture(bad,b"/B/uni03A9"),"font.subsetTag")
            for invalid in (b"/B",b"/.notdef/B/uni03A9",b"B/uni03A9",b"/B/B/uni03A9"):
                self.validate(fixture(good,invalid),"font.charSet")

    def test_duplicate_subset_tags_distinguish_references(self):
        raw = fonts.cff()
        def second(name,ref):
            return (b"<< /Type /Font /Subtype /Type1 /BaseFont /"+name+
                    b" /FirstChar 65 /LastChar 66 /Widths [800 800] /FontDescriptor "+ref+b" >>")
        def fixture(name,ref,modern=False,change=False):
            other = custom_cff(num(200)+rectangle(),num(200)+rectangle()) if change else raw
            return compact(raw,name=b"ABCDEF+Shapes",modern=modern,extra={
                8:second(name,ref),9:details(name)[:-2]+b"/FontFile3 10 0 R >>",10:core.stream(other,b"/Subtype /Type1C")})
        for modern in False,True:
            self.validate(fixture(b"ABCDEF+Shapes",b"6 0 R",modern))
            self.validate(fixture(b"BCDEFG+Shapes",b"9 0 R",modern))
            self.validate(fixture(b"ABCDEF+Shapes",b"9 0 R",modern))
            self.validate(fixture(b"ABCDEF+Shapes",b"9 0 R",modern,True),"font.subsetReuse")
            self.validate(fixture(b"ABCDEF+Other",b"9 0 R",modern,True),*([] if modern else ["font.subsetReuse"]))

    def test_cid_set_bit_order_and_descriptor_style(self):
        bits = bytearray(38)
        bits[0],bits[5],bits[37] = 128,32,8
        def subset(data,extra=b""):
            return cid(fonts.cff(True),name=b"ABCDEF+Shapes",extra=b"/CIDSet 9 0 R "+extra,
                       other={9:core.stream(bytes(data))},modern=True)
        self.validate(subset(bits,b"/Style << /Panose (abcdefghij12) >> /FD << /Kana << /Ascent 600 >> >>"))
        self.validate(subset(bits,b"/Style << /Panose <1234> >>"),"font.style")
        self.validate(subset(bits,b"/FD << /Kana 6 >>"),"font.classes")
        self.validate(subset(bits[:-1]),"font.cidSet")
        bits[0] |= 4
        self.validate(subset(bits),"font.cidSet")

    def test_cid_language_tag_syntax(self):
        for tag in (b"ja",b"zh-Hant-HK",b"de-CH-1901",b"az-Latn-AZ-x-special",b"x-test",b"i-klingon"):
            self.validate(cid(fonts.cff(True),extra=b"/Lang /"+tag,modern=True))
        for tag in (b"ja_JP",b"x",b"en--US",b"z",b"en-a-latn-A-other",b"sl-rozaj-rozaj"):
            self.validate(cid(fonts.cff(True),extra=b"/Lang /"+tag,modern=True),"font.language")

    def test_descriptor_requirements_flags_and_weight(self):
        for key in (b"FontBBox",b"Ascent",b"Descent",b"StemV"):
            self.validate(simple(fonts.truetype(),omit=key),"font.descriptorMetrics")
        for key in (b"Type",b"FontName",b"ItalicAngle"):
            self.validate(simple(fonts.truetype(),omit=key),"font.descriptorEntries")
        self.validate(simple(fonts.truetype(),omit=b"CapHeight"),"font.capHeight")
        for flags,code in [(b"32.0","flags"),(b"-1","flags"),(b"0","flagBits"),(b"36","flagBits"),(b"48","flagBits")]:
            self.validate(simple(fonts.truetype(),omit=b"Flags",more=b"/Flags "+flags),"font."+code)
        self.validate(simple(fonts.truetype(),more=b"/FontWeight 450"),"font.family")
        self.validate(simple(fonts.truetype(),more=b"/FontWeight 500 /FontStretch /Condensed"))

    def test_standard_fonts_required_entries_are_edition_specific(self):
        for face in (b"Helvetica",b"Times-Italic",b"Courier-Bold",b"Symbol",b"ZapfDingbats"):
            body = SIMPLE.replace(b"Helvetica",face)
            self.validate(font(body,False))
            self.validate(font(body,True),"font.requiredMetrics")
            for modern in False,True:
                self.validate(font(body+b"/FirstChar 65 /LastChar 65 /Widths [800]",modern),"font.requiredMetrics")
        self.validate(font(SIMPLE.replace(b"Helvetica",b"Arial"),False),"font.requiredMetrics")
        self.validate(font(SIMPLE.replace(b"BaseFont",b"Other"),False),"font.baseName")

    def test_simple_encoding_difference_intervals_and_types(self):
        def fixture(value):
            return font(SIMPLE+b"/Encoding "+value,False)
        self.validate(fixture(b"<< /BaseEncoding /WinAnsiEncoding /Differences [75 /B 65 /A /B] >>"))
        for bad in [b"/StandardEncoding",b"3",b"<< /Type /Font >>",b"<< /BaseEncoding /Illegal >>"]:
            self.validate(fixture(bad),"font.encoding")
        for bad in [b"5",b"[65]",b"[1.0 /A]",b"[65 /A /B 66 /C]",b"[255 /E /F]",b"[/A]",b"[65 67 /A]"]:
            self.validate(fixture(b"<< /Differences "+bad+b" >>"),"font.differences")


if __name__=="__main__":
    unittest.main()
