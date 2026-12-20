"""ISO 32000-1 8.8.2. Static resource evidence and output boundaries."""
from io import BytesIO
import json
import os
import subprocess
import unittest
import zlib

import pymupdf as mu
import pypdf

import test_cid_maps as cid
import test_document as doc
import test_pdf as core
import test_postscript as printer
import test_ps_fragments as fragments
import test_ps_listed as listed
import test_ps_resources as support
import test_static_output as copies
from test_access_rights import encrypted
from test_validation import base


ALLOWED = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
BOTH = b"/Type0 5 0 R /Allowed 10 0 R /Alias 10 0 R"
FORBIDDEN = b"/Fixture findfont pop"
CLEAN = b"/Helvetica findfont pop"


def mixed(main, other=None, *, fonts=BOTH, extra=None, spelling=fragments.PS, attributes=b"",
          level_attributes=b"", modern=False, content=b"/Direct Do", objects=b"/Direct 11 0 R"):
    # Object 5 is a Type 0 font with its embedded CIDFontType2 descendant.
    page = doc.page(b"/Resources << /XObject << "+objects+b" >> /Font << "+fonts+b" >> >>")
    attrs = spelling + b" " + attributes + (b" /Level1 12 0 R" if other is not None else b"")
    items = {3:page, 10:ALLOWED, 11:core.stream(main, attrs)}
    if other is not None:
        items[12] = core.stream(other, level_attributes)
    items.update(extra or {})
    return cid.embedded((634, 1), extra=items, data=content, modern=modern)


def type3(resources=b"<< >>"):
    return (b"<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] "
            b"/FontMatrix [.001 0 0 .001 0 0] /FirstChar 65 /LastChar 65 /Widths [500] "
            b"/CharProcs << /A 13 0 R >> /Encoding << /Differences [65 /A] >> "
            b"/Resources "+resources+b" >>")


class TestPostScriptClosure(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    scan = support.TestPostScriptResources.scan
    checked = listed.TestListedFonts.checked
    fragment = fragments.TestPostScriptFragments.fragment
    write = printer.TestPostScript.write
    copy = copies.TestStaticCopy.copy

    def validation(self, data, password=""):
        self.source.write_bytes(data)
        if password:
            proc = subprocess.run([*core.CHECK, "validate", self.source], capture_output=True, timeout=40,
                                  env=dict(os.environ, FREESLATE_PDF_PASSWORD=password))
        else:
            proc = core.probe("validate", self.source, timeout=40)
        self.assertIn(proc.returncode, (0, 1, 3), proc.stderr)
        self.assertEqual(self.source.read_bytes(), data)
        self.assertNotIn(b"Confidential", proc.stdout+proc.stderr)
        self.validation_report = json.loads(proc.stdout)
        return [(f["Code"], f["Severity"], f["ObjectNumber"]) for f in self.validation_report["Issues"]
                if f["Clause"]=="8.8.2"]

    def assessment(self, data, status, *path, **options):
        self.scan(data, *path, **options)
        result = self.report["FontAssessment"]
        self.assertEqual(result["Status"], status, result)
        self.assertEqual(self.report["MatchesListedFontPolicy"], status=="Checked")
        return result

    def test_ps_eligible_inventory_and_dynamic_programs(self):
        for fonts in (b"", b"/F 10 0 R /Alias 10 0 R"):
            data = mixed(b"currentfile", fonts=fonts)
            self.assessment(data, "NoOtherFontKinds", coverage="OpaqueInput")
            self.checked(data, False)
            self.assertEqual(self.validation(data), [])
            self.assertTrue(self.validation_report["Completed"], self.validation_report["Issues"])
        # A Type 3 face is still listed when its optional BaseFont is absent.
        data = mixed(b"currentfont setfont", fonts=b"/Glyphs "+type3(),
                     extra={13:core.stream(b"500 0 d0")})
        self.assessment(data, "Unresolved")
        self.assertEqual(self.validation(data), [("postscript.fontUseUnresolved", "Limitation", 11)])
        self.assertEqual(self.validation_report["Outcome"], "Incomplete", self.validation_report["Issues"])

    def test_ps_unconditional_lookup_and_dead_branch_have_different_evidence(self):
        for spelling in (fragments.PS, fragments.FORM):
            data = mixed(b"true { "+FORBIDDEN+b" } if", spelling=spelling)
            result = self.assessment(data, "OtherListedFont")
            self.assertEqual((result["Conditionals"], result["Lookups"], result["Offset"]), (1, 1, 16))
            self.checked(data, False)
            self.assertEqual(self.validation(data), [("postscript.fontKind", "Error", 11)])
            self.assertEqual(self.validation_report["Outcome"], "ViolationsFound")
            dead = mixed(b"true not { "+FORBIDDEN+b" } { "+CLEAN+b" } ifelse", spelling=spelling)
            self.assessment(dead, "Checked")
            self.checked(dead, True)
            self.assertEqual(self.validation(dead), [])
            self.assertEqual(self.validation_report["Outcome"], "NoViolationsDetected",
                             self.validation_report["Issues"])
            self.assertIn("PostScriptFontKind", [r["Code"] for r in self.validation_report["PortabilityAdvice"]])

    def test_ps_mixed_scope_primary_and_level_one(self):
        data = mixed(CLEAN, FORBIDDEN)
        self.assessment(data, "Checked", level=2)
        self.assessment(data, "OtherListedFont", level=1)
        self.assertEqual(self.validation(data), [("postscript.fontKind", "Error", 12)])
        dynamic = mixed(b"/Confidential getfont", b"currentfile")
        self.assertCountEqual(self.validation(dynamic), [
            ("postscript.fontUseUnresolved", "Limitation", 11),
            ("postscript.fontUseUnresolved", "Limitation", 12)])
        self.assertEqual(self.validation_report["Outcome"], "Incomplete")
        self.checked(dynamic, False, level=1)
        self.checked(dynamic, False, level=3)
        modern = mixed(FORBIDDEN, FORBIDDEN, modern=True)
        self.assertEqual(self.validation(modern), [])
        self.assertIn("xobject.postscript", [x["Code"] for x in self.validation_report["Issues"]])

    def test_ps_inline_type3_resources_create_a_distinct_scope(self):
        # The same PS program appears on the page with a Type 3 font and
        # inside an inline glyph font with a different local font inventory.
        local = b"<< /XObject << /Direct 11 0 R >> /Font << /Other 5 0 R >> >>"
        inline = type3(local)
        data = mixed(FORBIDDEN, fonts=b"/Other "+inline, extra={13:core.stream(b"500 0 d0 /Direct Do")})
        self.assertCountEqual(self.validation(data), [
            ("postscript.fontUseUnresolved", "Limitation", 11), ("postscript.fontKind", "Error", 11)])
        self.assertFalse(self.validation_report["Completed"])

    def test_ps_conditional_branches_cover_all_possible_fonts(self):
        # The checker types the comparison result as an unknown Boolean.
        # It must check both arms and both outgoing font selections.
        comparison = b"/SecretOne findfont setfont (i) stringwidth pop 3 gt "
        choice = comparison+b"{ /SecretOne } { /SecretTrue } ifelse findfont setfont (ok) show"
        self.assertEqual(self.assessment(support.sample(choice), "Checked")["Lookups"], 2)
        self.checked(support.sample(choice), True)
        nested = (comparison+b"{ true { /SecretTrue findfont setfont } if } "
                  b"{ gsave /SecretTrue findfont setfont grestore } ifelse (ok) show")
        self.assertEqual(self.assessment(support.sample(nested), "Checked")["Conditionals"], 2)
        for arms in (b"{ /SecretOne } { /SecretComposite } ifelse findfont",
                     b"{ /SecretComposite findfont pop } if",
                     b"{ /SecretOne findfont pop } { /SecretComposite findfont pop } ifelse",
                     b"{ /SecretOne } { } ifelse findfont"):
            with self.subTest(arms=arms):
                data = support.sample(comparison+arms)
                self.assessment(data, "Unresolved")
                self.checked(data, False)
        unknown = mixed(b"/Helvetica findfont setfont (i) stringwidth pop 3 gt { "+FORBIDDEN+b" } if")
        self.assertEqual(self.validation(unknown), [("postscript.fontUseUnresolved", "Limitation", 11)])

    def test_ps_conditional_inventory_grid(self):
        # All 48 streams share a resource scope. Expected results derive
        # directly from the set of possible names at each lookup.
        programs = []
        expected = []
        names = (b"/Helvetica", b"/Fixture", b"/Unknown", b"/Allowed")
        for condition in (b"true", b"false", b"/Helvetica findfont setfont (i) stringwidth pop 3 gt"):
            for left in names:
                for right in names:
                    number = 11 + len(programs)
                    programs.append(condition + b" { "+left+b" } { "+right+b" } ifelse findfont pop")
                    possible = {b"true":{left}, b"false":{right}}.get(condition, {left,right})
                    if possible=={b"/Fixture"}:
                        expected.append(("postscript.fontKind", "Error", number))
                    elif possible!={b"/Helvetica"}:
                        expected.append(("postscript.fontUseUnresolved", "Limitation", number))
        objects = b"/Direct 11 0 R "+b" ".join(b"/P%d %d 0 R"%(n,n) for n in range(12,59))
        extra = {n:core.stream(body, fragments.PS) for n,body in enumerate(programs[1:],12)}
        self.assertEqual(len(programs), 48)
        self.assertCountEqual(self.validation(mixed(programs[0], objects=objects, extra=extra)), expected)

    def test_ps_exact_comparisons_and_uncertain_values(self):
        cases = [(b"-2147483648 2147483647 lt", True), (b"2147483647 -2147483648 lt", False),
                 (b"-3 -3 le", True), (b"+4 -2 le", False), (b"2 1 gt", True), (b"2 2 gt", False),
                 (b"-1 -1 ge", True), (b"0 1 ge", False), (b"-0 0 eq", True), (b"1 0 eq", False),
                 (b"2147483647 2147483646 ne", True), (b"7 7 ne", False),
                 (b"true false eq", False), (b"true true eq", True), (b"false true ne", True),
                 (b"false false ne", False), (b"/A (A) cvn eq", True), (b"/A /a eq", False),
                 (b"/A /B ne", True), (b"/x /A def x /A ne", False),
                 (b"2147483648 0 gt", None), (b"1.0 2 lt", None), (b"true 1 eq", None),
                 (b"(A) (A) eq", None), (b"(B) (A) gt", None)]
        programs, expected = [], []
        for expression, truth in cases:
            for yes, no in ((b"/Helvetica", b"/Fixture"), (b"/Fixture", b"/Helvetica")):
                number = 11 + len(programs)
                programs.append(expression+b" { "+yes+b" } { "+no+b" } ifelse findfont pop")
                if truth is None:
                    expected.append(("postscript.fontUseUnresolved", "Limitation", number))
                elif (yes if truth else no)==b"/Fixture":
                    expected.append(("postscript.fontKind", "Error", number))
        objects = b"/Direct 11 0 R "+b" ".join(b"/P%d %d 0 R"%(n,n) for n in range(12,11+len(programs)))
        extra = {n:core.stream(body, fragments.PS) for n,body in enumerate(programs[1:],12)}
        self.assertCountEqual(self.validation(mixed(programs[0], objects=objects, extra=extra)), expected)

    def test_ps_all_alternative_names_must_be_forbidden(self):
        other = type3().replace(b"/Subtype /Type3", b"/Subtype /Type3 /BaseFont /Second")
        prefix = b"/Helvetica findfont setfont (i) stringwidth pop 3 gt { /Fixture } { "
        for right in (b"/Second", b"/Unknown", b"/Helvetica"):
            choices = prefix+right+b" } ifelse "
            data = mixed(choices+b"findfont pop", fonts=BOTH+b" /Glyphs "+other, extra={13:core.stream(b"500 0 d0")})
            if right==b"/Second":
                self.assessment(data, "OtherListedFont")
                self.assertEqual(self.validation(data), [("postscript.fontKind", "Error", 11)])
                unused = mixed(choices+b"pop", fonts=BOTH+b" /Glyphs "+other, extra={13:core.stream(b"500 0 d0")})
                self.assessment(unused, "Checked")
                self.assertEqual(self.validation(unused), [])
            else:
                self.assessment(data, "Unresolved")
                self.assertEqual(self.validation(data), [("postscript.fontUseUnresolved", "Limitation", 11)])

    def test_ps_checked_bindings_stack_names_and_font_state(self):
        body = (b"/f (abcSecretTrue!) 3 10 getinterval cvn def /f load findfont "
                b"[10 0 0 10 0 0] makefont setfont gsave /SecretOne findfont setfont "
                b"grestore currentfont 11 scalefont setfont (ok) show "
                b"/SecretComposite /SecretOne /SecretTrue 3 -1 roll pop 2 copy "
                b"1 index findfont pop clear f findfont pop")
        data = support.sample(body)
        self.assertEqual(self.assessment(data, "Checked")["Lookups"], 4)
        self.checked(data, True)
        for fragment in (b"/f /SecretComposite def f findfont", b"/SecretComposite dup 1 index findfont",
                         b"(PrefixSecretComposite!) 6 15 getinterval cvn findfont"):
            self.assessment(support.sample(fragment), "OtherListedFont")
        for fragment in (b"gsave /SecretTrue findfont setfont grestore (text) show",
                         b"grestore currentfont", b"gsave", b"/findfont /SecretTrue def /SecretComposite findfont",
                         b"/f { /SecretTrue findfont } def f", b"false { //Secret } if",
                         b"/SecretOne findfont [1 0 0] makefont", b"/SecretTrue 2 copy findfont",
                         b"/SecretOne 1 1.5 roll findfont", b"(SecretTrue) 0 99 getinterval cvn findfont"):
            self.checked(support.sample(fragment), False)

    def test_ps_multiple_master_is_a_type_one_instance(self):
        font = b"<< /Type /Font /Subtype /MMType1 /BaseFont /Example_300 >>"
        data = mixed(b"/Example_300 findfont pop", fonts=BOTH+b" /M "+font)
        self.assessment(data, "Checked")
        self.assertEqual(self.report["References"][0]["FontSubtype"], "MMType1")
        self.checked(data, True)
        for key in (b"(Example 300)", b"/M"):
            self.checked(mixed(key+b" findfont", fonts=BOTH+b" /M "+font), False)

    def test_ps_policy_refuses_unavailable_programs_and_follows_supplied_data(self):
        unavailable = b"/F (Confidential.bin)"
        for level in (1, 2):
            data = mixed(CLEAN, CLEAN, attributes=unavailable if level==2 else b"",
                         level_attributes=unavailable if level==1 else b"")
            self.fragment(data, level, fail=True, index=11)
            self.scan(data, level=level, fail=True)
            self.checked(data, False, level=level)
            self.checked(data, True, level=3-level)
            self.assertIn(("postscript.fontUseUnresolved", "Limitation", 13-level), self.validation(data))
        # External bytes may be supplied by an embedded file, never by opening
        # the file specification as a path. Apply FFilter to those bytes.
        data = mixed(CLEAN, attributes=b"/F 12 0 R /FFilter /FlateDecode", extra={
            12:b"<< /Type /Filespec /F (source.bin) /UF (source.bin) /EF << /F 13 0 R /UF 13 0 R >> >>",
            13:core.stream(zlib.compress(FORBIDDEN), b"/Type /EmbeddedFile")})
        self.assertEqual(self.fragment(data, 2, index=11)[-1], FORBIDDEN)
        self.assessment(data, "OtherListedFont")
        self.assertIn(("postscript.fontKind", "Error", 11), self.validation(data))

    def test_ps_uncertain_scopes_respect_copy_rights_and_limits(self):
        secured = encrypted(mu.PDF_ENCRYPT_AES_128, mu.PDF_PERM_PRINT, mixed(CLEAN))
        self.assertEqual([(a,b) for a,b,n in self.validation(secured, password="reader")],
                         [("postscript.fontUseUnresolved", "Limitation")])
        self.assertEqual(self.validation(secured, password="owner"), [])
        self.checked(secured, False, password="reader")
        self.checked(secured, True, password="owner")
        deep = mixed(b"true { "*25 + CLEAN + b" } if"*25)
        self.assertEqual(self.assessment(deep, "Unresolved")["Reason"], "DepthLimit")
        self.assertEqual(self.validation(deep), [("postscript.fontUseUnresolved", "Limitation", 11)])
        many = mixed(CLEAN, extra={n:core.stream(CLEAN, fragments.PS) for n in range(12, 76)},
                     objects=b"/Direct 11 0 R "+b" ".join(b"/P%d %d 0 R"%(n,n) for n in range(12, 76)))
        self.assertIn("postscript.fontUseUnresolved", {r[0] for r in self.validation(many)})
        self.assertFalse(self.validation_report["Completed"])

    def test_ps_program_is_inert_on_display_print_and_both_static_writers(self):
        marker = b"ConfidentialPrinterProgram"
        for spelling in (fragments.PS, fragments.FORM):
            # Also valid as visible PDF drawing instructions if a Form
            # interpreter were incorrectly dispatched for the PS variant.
            body = b"% "+marker+b"\n"+core.RED
            data = mixed(body, body, spelling=spelling, content=b"0 1 0 rg 0 0 120 90 re f /Direct Do")
            self.assertEqual(self.render(data), (0, 255, 0))
            self.assertNotIn(marker.decode(), self.html)
            images = self.write(data)
            self.assertEqual(images[0].getpixel((60, 45)), (0, 255, 0))
            self.assertNotIn(marker, self.ps)
            for modern in (False, True):
                output = self.copy(data, modern=modern)
                self.assertEqual(copies.colours(output), [(0, 255, 0)])
                parsed = pypdf.PdfReader(BytesIO(output), strict=True)
                for number in parsed.xref[0]:
                    obj = parsed.get_object(number)
                    if isinstance(obj, dict):
                        self.assertNotIn("/PS", (obj.get("/Subtype"), obj.get("/Subtype2")))
                        if hasattr(obj, "get_data"):
                            self.assertNotIn(marker, obj.get_data())

    def test_ps_processed_and_unknown_objects_have_distinct_outcomes(self):
        catalog = doc.catalog(b"/OCProperties << /OCGs [12 0 R] /D << /OFF [12 0 R] >> >>")
        layer = b"<< /Type /OCG /Name (Hidden) >>"
        for spelling in (fragments.PS, fragments.FORM):
            for attributes in (b"", b"/OC 12 0 R"):
                data = mixed(CLEAN, spelling=spelling, attributes=attributes, extra={1:catalog, 12:layer})
                self.assertEqual(self.validation(data), [])
                self.assertEqual(self.validation_report["Outcome"], "NoViolationsDetected",
                                 self.validation_report["Issues"])
                self.assertEqual(self.render(data), (255,255,255))
                self.assertFalse(self.info["Warnings"])
            hidden = mixed(FORBIDDEN, spelling=spelling, attributes=b"/OC 12 0 R", extra={1:catalog, 12:layer})
            self.assertEqual(self.validation(hidden), [("postscript.fontKind", "Error", 11)])
        self.validation(mixed(CLEAN, spelling=b"/Subtype /Unknown"))
        self.assertIn("xobject.definition", {x["Code"] for x in self.validation_report["Issues"]})
        self.assertIn("Unsupported XObject", [x["Message"] for x in self.validation_report["Issues"]])

    def test_ps_print_job_omits_dynamic_program_and_font_bindings(self):
        # A device-dependent name cannot be inferred from this file. Check
        # the complete job bytes against a page with no XObjects or fonts.
        main = b"currentpagedevice /Duplex known { /Fixture } { /Helvetica } ifelse findfont pop"
        first = b"statusdict /duplexmode known { /Fixture } { /Helvetica } ifelse findfont pop"
        green = b"0 1 0 rg 0 0 120 90 re f"
        for proof in (False, True):
            self.write(base(green), SimulatePress=proof)
            reference = self.ps
            self.assertEqual(self.report[0]["PressProof"], proof)
            self.assertFalse(any(key in reference for key in (b"findfont", b"definefont", b"/FontName")))
            self.write(base(core.RED), SimulatePress=proof)
            self.assertNotEqual(reference, self.ps)
            for spelling in (fragments.PS, fragments.FORM):
                data = mixed(main, first, spelling=spelling, content=green+b" /Direct Do")
                self.assertCountEqual(self.validation(data), [
                    ("postscript.fontUseUnresolved", "Limitation", 11),
                    ("postscript.fontUseUnresolved", "Limitation", 12)])
                self.assertEqual(self.validation_report["Outcome"], "Incomplete")
                self.write(data, SimulatePress=proof)
                self.assertEqual(self.report[0]["PressProof"], proof)
                self.assertEqual(reference, self.ps)
