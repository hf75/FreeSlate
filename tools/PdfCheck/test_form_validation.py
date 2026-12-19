"""Paired AcroForm controls for ISO 32000-1 (12.7.2–4) and -2 (12.7.3–5)."""
import json
import unittest

import test_document as doc
import test_pdf as core
from test_validation import base


FONT = b"/DR << /Font << /F0 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> "
DEFAULTS = FONT + b"/DA (/F0 0 Tf 0 g) "
WIDGET = b"/Type /Annot /Subtype /Widget /Rect [0 0 0 0] /P 3 0 R "


def form(body, children=None, *, roots=b"[5 0 R]", defaults=DEFAULTS, annots=b"[]", modern=False):
    return base(extra={
        1: doc.catalog(b"/AcroForm << /Fields " + roots + b" " + defaults + b">>"),
        3: doc.page(b"/Resources << >> /Annots " + annots),
        5: b"<< " + body + b" >>", **(children or {})
    }, v20=modern)


class TestFormValidation(unittest.TestCase):
    setUp = core.TestImport.setUp

    def check(self, data, *expected):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode, (0, 1, 3), proc.stderr)
        report = json.loads(proc.stdout)
        self.assertFalse(report["Recovered"], report)
        issues = {i["Code"][5:]: i for i in report["Issues"] if i["Code"].startswith("form.")}
        if expected:
            self.assertEqual(proc.returncode, 1, report)
            for key in expected:
                self.assertIn(key, issues)
                self.assertEqual(issues[key]["Severity"], "Error")
        else:
            self.assertEqual(issues, {})
        self.assertEqual(self.source.read_bytes(), data)
        return issues

    def test_form_root_and_reference_types(self):
        self.check(base(extra={1: doc.catalog(b"/AcroForm << /Fields [] >>")}))
        self.check(base(extra={1: doc.catalog(b"/AcroForm []")}), "dictionary")
        self.check(base(extra={1: doc.catalog(b"/AcroForm << >>")}), "fields")
        self.check(form(b"/FT /Tx", roots=b"[<< /FT /Tx >>]"), "reference")
        self.check(form(b"/FT /Tx", roots=b"[4 0 R]"), "field")
        self.check(form(b"/FT /Btn", defaults=b"/NeedAppearances 1 /SigFlags -1 /DR /Broken"),
                   "needAppearances", "sigFlags", "resources")

    def test_inheritance_partial_names_and_optional_names(self):
        root = b"/T (order) /FT /Tx /DA (/F0 11 Tf) /Ff 16777216 /MaxLen 2 /Kids [6 0 R 7 0 R]"
        children = {6: b"<< /T (code) /Parent 5 0 R /V (OK) >>",
                    7: b"<< /Parent 5 0 R /T (info) /Ff 4096 /MaxLen 24 /V (Detail) >>"}
        self.check(form(root, children, defaults=FONT))
        children[6] = b"<< /T (abc.def) /Parent 7 0 R /V (TOO) >>"
        issues = self.check(form(root, children, defaults=FONT), "partialName", "parent", "textLength")
        self.assertEqual(issues["textLength"]["ObjectNumber"], 6)
        self.check(form(b"/FT /Btn", modern=True))
        self.check(form(b"/FT /Btn /T <feff0061002e0062>"), "partialName")
        self.check(form(b"/FT /Btn /TU /invalid"), "name")
        self.check(form(b"/T (untyped)"), "type")
        self.check(form(b"/FT /Btn /Ff 1.5"), "flags")

    def test_cyclic_duplicate_and_misplaced_nodes(self):
        self.check(form(b"/FT /Sig /Kids [5 0 R]"), "repeated")
        self.check(form(b"/FT /Sig", roots=b"[5 0 R 5 0 R]"), "repeated")
        self.check(form(b"/FT /Tx /Parent 2 0 R"), "parent")
        self.check(form(b"/FT /Sig /Kids 123"), "kids")
        self.check(form(b"/T (group) /Kids [6 0 R]", {6: b"<< /FT /Btn >>"}), "parent")
        self.check(form(WIDGET + b"/FT /Btn /Kids []", annots=b"[5 0 R]"), "mergedKids")

    def test_merged_and_separate_widgets(self):
        self.check(form(WIDGET + b"/FT /Tx /T (name)", annots=b"[5 0 R]"))
        children = {6: b"<< " + WIDGET + b" /Parent 5 0 R /FT /Sig /T (signature) >>"}
        self.check(form(b"/T (form) /Kids [6 0 R]", children, annots=b"[6 0 R]"))
        children[6] = b"<< " + WIDGET + b">>"
        self.check(form(b"/FT /Btn /Kids [6 0 R]", children, annots=b"[6 0 R]"))
        children[7] = b"<< " + WIDGET + b"/Parent 5 0 R >>"
        issue = self.check(form(b"/FT /Btn /Kids [6 0 R 7 0 R]", children, annots=b"[6 0 R 7 0 R]"), "parent")
        self.assertEqual((issue["parent"]["ObjectNumber"], issue["parent"]["Page"]), (6, 1))
        children[6] = children[7]
        self.check(form(b"/FT /Btn /Kids [6 0 R 7 0 R]", children, annots=b"[6 0 R 7 0 R]"))
        self.check(form(b"/FT /Btn /Kids [6 0 R]", children, annots=b"[6 0 R 7 0 R]"), "orphanWidget")

    def test_widget_characteristics(self):
        def widget(mk):
            return form(WIDGET + b"/FT /Sig /MK " + mk, annots=b"[5 0 R]")
        self.check(widget(b"<< /R -90 /BG [.1 .2 .3] /BC [] >>"))
        self.check(widget(b"<< /R 91 /BG [2] /BC [0 0] >>"), "widgetRotation", "widgetColor")
        self.check(widget(b"42"), "widgetAppearance")
        self.check(form(WIDGET + b"/FT /Sig", annots=b"[5 0 R 5 0 R]"), "reusedWidget")

    def test_variable_text_appearance_program(self):
        def text(da):
            return form(b"/FT /Tx /T (field) /DA (" + da + b")", defaults=FONT)
        self.check(text(b"/F0 0 Tf 1 0 0 1 20 30 Tm .8 .2 0 rg"))
        self.check(text(b"% /F0 2 Tf\n1 0 0 rg"), "appearanceFont")
        self.check(text(b"/Other 12 Tf"), "fontResource")
        self.check(text(b"10 /F0 Tf"), "appearanceFont")
        self.check(text(b"/F0 10 Tf 1 0 0 1 0 0 Tm 1 0 0 1 0 0 Tm"), "appearanceMatrix")
        self.check(text(b"/F0 10 Tf 0 0 7 7 re f"), "appearanceOperator")
        self.check(text(b"/F0 10 Tf 100"), "appearanceSyntax")
        self.check(form(b"/FT /Tx /Q 3", defaults=b""), "missingAppearance", "quadding")
        self.check(form(b"/FT /Tx /DA /invalid"), "appearance")

    def test_comb_rich_text_password_and_stream(self):
        self.check(form(b"/FT /Tx /Ff 16777216 /MaxLen 1 /V <feffd83dde00>"))
        self.check(form(b"/FT /Tx /Ff 16777216"), "comb")
        for flag in (4096, 8192, 1048576):
            self.check(form(b"/FT /Tx /Ff %d /MaxLen 8" % (16777216 | flag)), "comb")
        self.check(form(b"/FT /Tx /MaxLen -1 /V /wrong"), "maxLength", "textValue")
        self.check(form(b"/FT /Tx /Ff 33554432 /V (test)"), "richValue")
        self.check(form(b"/FT /Tx /V 6 0 R", {6: core.stream(b"stream text")}, modern=True))
        issues = self.check(form(b"/FT /Tx /Ff 8192 /V (secret text) /MaxLen -1"), "maxLength")
        self.assertNotIn("secret", json.dumps(issues))

    def test_buttons_and_signature(self):
        self.check(form(b"/FT /Btn /Ff 32768 /V /A /DV /Off"))
        self.check(form(b"/FT /Btn /Ff 98304"), "buttonFlags")
        self.check(form(b"/FT /Btn /V (On)"), "buttonValue")
        self.check(form(b"/FT /Btn /Opt [1]"), "buttonOptions")
        self.check(form(b"/FT /Sig"))
        self.check(form(b"/FT /Sig /V (wrong type)"), "signature")

    def test_signature_lock_scope_and_permissions(self):
        def lock(entries):
            return form(b"/FT /Sig /Lock 6 0 R", {
                6: b"<< " + entries + b" >>", 7: b"<< /FT /Tx /T (order) >>"
            }, roots=b"[5 0 R 7 0 R]", modern=True)
        self.check(lock(b"/Type /SigFieldLock /Action /All /P 1"))
        self.check(lock(b"/Action /Include /Fields [(order)] /P 2"))
        self.check(lock(b"/Action /Exclude /Fields [(order)] /P 3"))
        self.check(form(b"/FT /Sig /Lock << /Action /All >>"), "signatureReference")
        issues = self.check(lock(b"/Type /Wrong /Action /Invalid /P 4"),
                            "signatureType", "lockAction", "lockPermission")
        self.assertEqual(issues["lockAction"]["ObjectNumber"], 6)
        self.check(lock(b"/Action /Include"), "lockFields")
        self.check(lock(b"/Action /Exclude /Fields [7 0 R]"), "lockField")

    def test_signature_seed_constraints(self):
        def seed(entries):
            return form(b"/FT /Sig /SV 6 0 R", {6: b"<< " + entries + b" >>"})
        self.check(seed(b"/Type /SV /Ff 64 /Filter /Adobe.PPKLite /SubFilter [/adbe.pkcs7.detached] "
                        b"/DigestMethod [/SHA256] /Reasons [(Approved)] /AddRevInfo false"))
        self.check(seed(b"/Ff /bad /SubFilter /bad /DigestMethod [(SHA256)]"),
                   "seedType", "seedArray", "seedEntry")
        self.check(seed(b"/Reasons [/bad]"), "seedEntry")
        self.check(form(b"/FT /Sig /SV << >>"), "signatureReference")
        self.check(form(b"/FT /Sig", defaults=b"/SigFlags 4"), "sigFlags")

    def test_xfa_packet_array_structure(self):
        def packets(resource):
            return form(b"/FT /Sig", {
                6: core.stream(b'<xdp:xdp xmlns:xdp="http://ns.adobe.com/xdp/">'),
                7: core.stream(b'<template/>'), 8: core.stream(b'</xdp:xdp>'),
                9: core.stream(b'<xdp:xdp xmlns:xdp="http://ns.adobe.com/xdp/"><template/></xdp:xdp>')
            }, defaults=b"/XFA " + resource)
        self.check(packets(b"9 0 R"))
        self.check(packets(b"[(xdp:xdp) 6 0 R (template) 7 0 R (/xdp:xdp) 8 0 R]"))
        for invalid in [b"42", b"[]", b"[(template)]"]:
            self.check(packets(invalid), "xfa")
        self.check(packets(b"[/template 7 0 R]"), "xfaName")
        self.check(packets(b"[(template) 5 0 R]"), "xfaStream")

    def test_choice_options_editing_and_flags(self):
        options = b"/FT /Ch /Opt [[(red) (Red)] (Blue)] "
        self.check(form(options + b"/V (Red) /DV (Blue)"))
        self.check(form(options + b"/Ff 393216 /V (Free text)"))
        self.check(form(options + b"/Ff 262144"), "choiceFlags")
        self.check(form(options + b"/Ff 4194304"), "choiceFlags")
        self.check(form(options + b"/V (Green)"), "choiceMember")
        self.check(form(options + b"/V [(Red) (Blue)]"), "choiceMultiplicity")
        self.check(form(b"/FT /Ch /Opt [(ok) [(missing)] [12 (wrong)]]"), "optionItem")
        self.check(form(b"/FT /Ch /Opt << >> /V /invalid"), "options", "choiceValue")

    def test_choice_indices_and_edition_differences(self):
        body = b"/FT /Ch /Ff 2097152 /Opt [(A) (B) (C)] /V [(A) (C)] "
        self.check(form(body + b"/I [0 2]"))
        for invalid in [b"[-1 2]", b"[1 1]", b"[2 1]", b"[1 3]", b"[1.5]", b"1"]:
            self.check(form(body + b"/I " + invalid), "indices")
        self.check(form(body + b"/I [0 2] /TI 3"), "topIndex")
        self.check(form(body), "missingIndices")
        self.check(form(body, modern=True))
        duplicate = b"/FT /Ch /Opt [[(A) (Alpha)] [(A) (Apex)]] /V (Apex) "
        self.check(form(duplicate, modern=True), "missingIndices")
        self.check(form(duplicate + b"/I [1]", modern=True))
        self.check(form(duplicate + b"/I [0]", modern=True))

    def test_calculation_order_without_execution(self):
        body = b"/FT /Tx /T (amount) /AA << /C << /S /JavaScript /JS (never executed) >> >>"
        self.check(form(body, defaults=DEFAULTS + b"/CO [5 0 R]"))
        self.check(form(body), "order")
        self.check(form(body, defaults=DEFAULTS + b"/CO [3 0 R]"), "orderEntry", "order")
