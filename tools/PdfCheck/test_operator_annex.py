"""Annex A, case-sensitive PDF operators and the corrected table references."""
from collections import Counter
import json
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_output_intents as outputs
from test_associated import version2
from test_type_extra import TYPE3, COLOR, STENCIL

# One token in each invocation unless explicitly counted by the fixture.
TOKENS='''b B b* B* BDC BI BMC BT BX c cm CS cs d d0 d1 Do DP EI EMC ET EX f F f*
G g gs h i ID j J K k l m M MP n q Q re RG rg ri s S SC sc SCN scn sh T* Tc Td TD Tf
Tj TJ TL Tm Tr Ts Tw Tz v w W W* y ' "'''.split()


def programs(modern,replace=(),legacy=False):
    # Each operator is an actual parsed instruction. Parenthesised strings,
    # dictionaries, inline pixels, comments and ignored operations contain
    # misleading lookalikes. The byte stream is legal in both editions.
    commands=b"""
        % BX F cm Do q Q W W* Tj TJ BI ID EI ' "
        q .7 w 2 J 0 j 4 M [2 3] 1 d /Rendering gs /RelativeColorimetric ri .5 i
        1 0 0 1 0 0 cm 5 5 m 8 8 l 9 10 5 12 3 6 c 4 5 6 6 v 7 8 4 5 y h S
        /DeviceRGB cs /DeviceRGB CS 1 0 0 sc 0 1 0 SC 0 0 1 scn 1 .5 0 SCN
        0 G .5 g 1 1 0 RG 0 1 1 rg .6 0 0 0 K 0 0 1 .2 k
        8 5 8 8 re s 18 5 8 8 re f 28 5 8 8 re F 38 5 8 8 re f*
        48 5 8 8 re b 58 5 8 8 re B 68 5 8 8 re b* 78 5 8 8 re B*
        0 0 120 90 re W n 0 0 120 90 re W* n
        /Stop MP /Guide << /Title (W* ' S ET) >> DP /Block BMC /Mark << /MCID 0 >> BDC
        /Fade sh BI /W 7 /H 1 /BPC 8 /CS /G ID TfBTQEX EI /Patch Do
        BT /Shape 7 Tf 1 Tw 0 Tc 100 Tz 9 TL 0 Tr 0 Ts
        5 60 Td 0 -12 TD 1 0 0 1 20 60 Tm T* (A) Tj [(B) 5 (A)] TJ
        (B) ' 0 0 (A) " ET
        EMC EMC BX (Tf ET) ReservedCommand EX Q
    """
    font=TYPE3
    if modern and not legacy:
        commands=commands.replace(b"/CS /G ID",b"/CS /G /L 7 ID")
        font=font.replace(b"/MacRomanEncoding",b"<< /Differences [65 /A /B] >>")
    for before,after in replace:
        assert before in commands
        commands=commands.replace(before,after,1)
    data={
        1:doc.catalog(b"/OutputIntents ["+outputs.direct(10)+b"]"),
        3:doc.page(b"/Resources << /ExtGState << /Rendering << /LW 1 >> >> /Font << /Shape 5 0 R >> "
                   b"/XObject << /Patch 8 0 R >> /Shading << /Fade 9 0 R >> >>"),
        5:font[:-2]+b"/Resources << >> >>",6:core.stream(COLOR),7:core.stream(STENCIL+b" 0 0 50 70 re f"),
        8:core.stream(b"0 0 18 18 re f",b"/Type /XObject /Subtype /Form /BBox [0 0 20 20] /Resources << >>"),
        9:b"<< /ShadingType 2 /ColorSpace /DeviceGray /Coords [0 0 90 0] "
          b"/Function << /FunctionType 2 /Domain [0 1] /N 1 >> >>",
        10:outputs.material(.75)}
    return version2(data,commands) if modern else core.pdf(commands,data)


class TestOperatorAnnex(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def test_exact_operator_set_and_parsed_multiplicity_both_editions(self):
        catalog=json.loads((core.ROOT/"catalog/features/pdf.json").read_bytes())["operators"]
        self.assertEqual(len(TOKENS),73)
        self.assertEqual(Counter(TOKENS),Counter(entry["op"] for entry in catalog))
        expected=Counter(TOKENS)
        expected.update(dict(EMC=1,n=1,re=15,d0=2,d1=1,rg=3,f=6))
        for modern in False,True:
            self.validate(programs(modern))
            self.assertEqual(self.report["ContentOperators"],dict(expected))
            self.assertEqual({p["Kind"] for p in self.report["ContentPrograms"]},{"Page","Type3","Form"})
            retired=[f for f in self.report["DeprecatedFeatures"] if f["Role"]=="ContentOperator"]
            self.assertEqual([f["Key"] for f in retired],["F"] if modern else [])


    def test_instruction_token_does_not_replace_edition_specific_rules(self):
        self.validate(programs(False,legacy=True))
        self.validate(programs(True,legacy=True),"font.glyphEncoding","content.inline.missingLength")
        self.assertEqual(set(self.report["ContentOperators"]),set(TOKENS))

    def test_ec3_marked_text_and_path_instruction_contexts(self):
        # The corrections on the first operator page point to distinct
        # marked content, text object and path construction grammars.
        for modern in False,True:
            for origin,new in ((b"/Block BMC",b"/Block /Extra BMC"),
                               (b"/Mark << /MCID 0 >> BDC",b"/Mark BDC"),(b"BT /Shape",b"1 BT /Shape"),
                               (b"9 10 5 12 3 6 c",b"9 10 5 12 3 c")):
                self.validate(programs(modern,[(origin,new)]),"content.operand.count")
