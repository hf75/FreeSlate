"""Independent Type 1 and Multiple Master drawing, metrics and format checks."""
import re
import struct
import unittest

import test_pdf as core
from test_fonts import encrypt, num
import test_validation
from test_validation import base


def command(op,*args):
    code = bytes([op]) if op < 1200 else bytes((12,op-1200))
    return b"".join(num(a) if -1131<=a<=1131 else b"\xff"+struct.pack(">i",a) for a in args)+code


def othersubr(i,*args):
    return command(1216,*args,len(args),i)


def box(x=10,w=600):
    return (command(13,x,w)+command(21,0,50)+command(6,250)+command(7,300)+
            command(6,-250)+b"\x09\x0e")


def program(chars,subrs=(),weights=b"",matrix=b".001 0 0 .001 0 0",rd=b"RD",clear=False,
            lengths=True,encoding=b"StandardEncoding"):
    header = (b"%!PS-AdobeFont-1.0: Test 1.0\n10 dict begin\n/FontName /Test def\n/FontType 1 def\n"
              b"/FontMatrix ["+matrix+b"] def\n/FontBBox [-80 0 900 840] def\n/PaintType 0 def\n"
              b"/Encoding "+encoding+b" def\n"+(b"/WeightVector "+weights+b" def\n" if weights else b"")+
              b"currentdict end\ncurrentfile eexec\n")
    def packet(code):
        data = code if clear else encrypt(code,4330)
        return b"%d "%len(data)+rd+b" "+data
    inner = (b"dup /Private 8 dict dup begin\n/"+rd+b" {string currentfile exch readstring pop} bind def\n"
             b"/ND {noaccess def} bind def\n/NP {noaccess put} bind def\n/lenIV "+
             (b"-1" if clear else b"4")+b" def\n/Subrs %d array\n"%len(subrs))
    for i,sub in enumerate(subrs):
        inner += b"dup %d "%i+packet(sub)+b" NP\n"
    glyphs = {b".notdef":box(18,410),**chars}
    inner += b"def\n2 index /CharStrings %d dict dup begin\n"%len(glyphs)
    for name,glyph in glyphs.items():
        inner += b"/"+name+b" "+packet(glyph)+b" ND\n"
    inner += b"end end readonly put put dup /FontName get exch definefont pop mark currentfile closefile\n"
    encrypted = encrypt(inner,55665)
    parts = b"/Length1 %d /Length2 %d /Length3 0"%(len(header),len(encrypted)) if lengths else b""
    return core.stream(header+encrypted,parts)


def doc(chars,subrs=(),*,text=b"AB",modern=False,mm=False,label=b"Test_101_900_",options=b"",
        paint=True,**kw):
    font = (b"<< /Type /Font /Subtype /"+(b"MMType1" if mm else b"Type1")+b" /BaseFont /"+
            label+b" /FontDescriptor 6 0 R "+options+b" >>")
    desc = (b"<< /Type /FontDescriptor /FontName /"+label+b" /Flags 32 /FontBBox [-80 0 900 840] "
            b"/ItalicAngle 0 /Ascent 750 /Descent -80 /CapHeight 710 /StemV 70 /FontFile 7 0 R >>")
    page = core.PAGE[:-2] + b" /Resources << /Font << /F 5 0 R >> >> >>"
    data = b"BT /F 50 Tf 10 12 Td <"+text.hex().encode()+b"> Tj ET" if paint else b"q Q"
    return base(data,{3:page,5:font,6:desc,7:program(chars,subrs,**kw)},modern)


class TestType1Programs(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = test_validation.TestValidation.validate

    def inspect_path(self,data):
        self.render(data)
        return [s.replace(" -0"," 0") for s in re.findall(r'<path[^>]+ d="([^"]+)"',self.html)]

    def test_subroutine_metrics_and_endchar_unwind(self):
        # Both subroutines run in the glyph's context. endchar in the
        # inner routine makes the garbage trailing the call unreachable.
        for modern in False,True:
            for clear in False,True:
                g = command(10,0)+b"\x08\x0e"
                first = command(10,1)+b"\x00"
                last = box(x=42,w=670)
                data = doc({b"A":g,b"B":box()},[first,last],clear=clear,modern=modern)
                self.assertIn("M42 -50L292 -50L292 -350L42 -350Z",self.inspect_path(data))
                self.assertAlmostEqual(self.page["Glyphs"][1]["X"],43.5)
                self.assertEqual(self.info["Warnings"],[])

    def test_sbw_matrix_and_translation_of_points_only(self):
        code = (command(1207,100,20,600,100)+command(21,0,30)+command(6,200)+command(7,500)+
                command(6,-200)+b"\x09\x0e")
        data = doc({b"A":code,b"B":box()},matrix=b".0008 .0001 .0002 .001 .01 -.005")
        self.assertIn("M100 -55L260 -75L360 -575L200 -555Z",self.inspect_path(data))
        self.assertAlmostEqual(self.page["Glyphs"][1]["X"],35)

    def test_seac_components_do_not_replace_parent_metrics(self):
        accent = command(13,30,200)+command(21,0,0)+command(5,70,50)+command(6,100)+b"\x09\x0e"
        code = command(13,60,650)+command(1206,30,75,600,65,194)
        data = doc({b"A":box(60,650),b"acute":accent,b"Aacute":code,b"B":box()},
                   options=b"/Encoding << /Differences [65 /Aacute 194 /B] >>")
        self.assertIn("M60 -50L310 -50L310 -350L60 -350ZM135 -600L205 -650L305 -650Z",self.inspect_path(data))
        self.assertEqual(self.page["Text"],"\u00c1B")
        self.assertAlmostEqual(self.page["Glyphs"][1]["X"],42.5)

    def test_hint_replacement_stems_division_and_curve_directions(self):
        hints = (command(1200)+command(1201,10,20,40,20,70,20)+command(1202,0,10,30,10,60,10)+
                 othersubr(3,0)+command(1217)+command(10))
        code = (num(10)+command(1212,15600,20)+command(13)+othersubr(12,1,2)+othersubr(13,0,0)+
                hints+command(21,30,40)+command(30,10,20,30,40)+command(31,50,60,70,80)+b"\x09\x0e")
        data = doc({b"A":code,b"B":box()},[command(3,30,40)+b"\x0b"])
        self.assertIn("M40 -40C40 -50 60 -80 100 -80C150 -80 210 -150 210 -230Z",self.inspect_path(data))
        self.assertAlmostEqual(self.page["Glyphs"][1]["X"],49)

    def test_flex_reference_and_final_current_point(self):
        begin = othersubr(1)+b"\x0b"
        step = othersubr(2)+b"\x0b"
        end = command(1216,3,0)+command(1217)*2+command(1233)+b"\x0b"
        code = command(13,5,700)+command(21,95,300)+command(10,1)
        for dx,dy in [(90,0),(-70,0),(40,12),(30,0),(30,0),(40,-12),(20,0)]:
            code += command(21,dx,dy)+command(10,2)
        code += command(10,50,280,300,0)+command(7,-280)+b"\x09\x0e"
        data = doc({b"A":code,b"B":box()},[end,begin,step])
        self.assertIn("M100 -300C120 -300 160 -312 190 -312C220 -312 260 -300 280 -300L280 -20Z",
                      self.inspect_path(data))

    def test_blending_all_five_arity_variants(self):
        def blend(values):
            n = len(values)
            # Four masters. The fourth deltas can differ per coordinate.
            args = list(values) + [v for i in range(n) for v in (10,20,30+4*i)]
            return othersubr(18 if n==6 else n+13,*args)+command(1217)*n
        code = (blend([40,500])+command(13)+blend([0,5])+command(21)+
                blend([50,20,-17])+command(10)+blend([10,10,10,10])+command(31)+
                blend([1,1,1,1,1,1])+command(8)+blend([100])+command(7)+b"\x09\x0e")
        # Use the three-value result as two operands and a subroutine index.
        data = doc({b"A":code,b"B":box()},[command(5)+b"\x0b"],mm=True,weights=b"[.25 .25 .25 .25]")
        self.assertIn("M70 -21L135 -57C160 -57 186 -84 186 -112C202 -129 220 -148 240 -169L240 -284Z",
                      self.inspect_path(data))
        self.assertAlmostEqual(self.page["Glyphs"][1]["X"],35.8)

    def test_static_snapshot_versus_live_master_and_encoded_spaces(self):
        for modern in False,True:
            def fixture(**kwargs):
                return doc({b"A":box(),b"B":box()},mm=True,modern=modern,paint=False,
                           options=b"/FirstChar 65 /LastChar 66 /Widths [600 600]",**kwargs)
            self.validate(fixture())
            self.validate(fixture(weights=b"[.25 .75]"),"font.masterProgram")
            self.validate(fixture(label=b"Test#20101_900_"),"font.instanceName")

    def test_renamed_binary_reader_and_literal_encoding(self):
        data = doc({b"A":box(),b"B":box(20)},rd=b"ReadGlyph",text=b"\0\1",encoding=b"[/B /A]")
        self.assertIn("M20 -50L270 -50L270 -350L20 -350Z",self.inspect_path(data))
        self.assertEqual(self.page["Text"],"BA")
        self.assertFalse(self.info["Warnings"])

    def test_unused_truncated_recursive_and_underflow_programs(self):
        invalid = [command(10,0),command(10,5),command(13,0,500)+command(8,30),
                   command(13,0,500)+command(1217),command(13,0,500)+command(1212,4,0),
                   b"\xff\x80",command(13,0,400)+command(1206,20,0,450,65,194)]
        for code in invalid:
            data = doc({b"A":code,b"B":box()},[command(10,0)],paint=False)
            self.validate(data,"font.charString")
        self.validate(doc({b"A":box()},paint=False,lengths=False),"font.type1Lengths")

    def test_invalid_outline_falls_back_to_notdef_without_leaking_state(self):
        broken = command(13,0,999)+command(21,50,10)+command(5,100,30)+command(10,22)
        data = doc({b"A":broken,b"B":box(20,630)})
        self.assertEqual(self.inspect_path(data),["M18 -50L268 -50L268 -350L18 -350Z",
                                                "M20 -50L270 -50L270 -350L20 -350Z"])
        self.assertAlmostEqual(self.page["Glyphs"][1]["X"],30.5)
        self.assertEqual(self.page["Text"],"AB")
        self.assertTrue(any("CharString" in w for w in self.info["Warnings"]))

    def test_explicit_pdf_width_replaces_embedded_instance_metric(self):
        for modern in False,True:
            data = doc({b"A":box(18,410),b"B":box(25)},modern=modern,mm=True,
                       options=b"/FirstChar 65 /LastChar 66 /Widths [350 570]")
            self.render(data)
            self.assertAlmostEqual(self.page["Glyphs"][1]["X"],27.5)


if __name__=="__main__":
    unittest.main()
