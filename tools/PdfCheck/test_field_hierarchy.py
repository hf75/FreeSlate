"""Independent field names, widgets, calculation owners and stored field states."""
import unittest
import json

from test_form_validation import WIDGET, DEFAULTS, FONT, form
import test_pdf as core


def appearance():
    return core.stream(b"", b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>")


class TestStoredFields(unittest.TestCase):
    setUp = core.TestImport.setUp

    def inspect(self, data, *expected, others=()):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode, (0, 1, 3), proc.stderr)
        report = json.loads(proc.stdout)
        self.assertFalse(report["Recovered"], report)
        problems = {issue["Code"] for issue in report["Issues"] if issue["Severity"] == "Error"}
        self.assertTrue(set(others) <= problems, problems)
        self.assertEqual({name[5:] for name in problems if name.startswith("form.")}, set(expected), report["Issues"])
        if expected or others:
            self.assertEqual(proc.returncode, 1)
        self.assertNotIn(b"hidden-sequence", proc.stdout)
        self.assertEqual(self.source.read_bytes(), data)

    def test_shared_field_identity_and_qualified_prefix(self):
        for modern in (False, True):
            def fields(other, prefix=b"(customer)"):
                return form(b"/T (customer) /FT /Tx /Kids [6 0 R] /DV (0)", {
                    6: b"<< /Parent 5 0 R /T (code) /V (A) >>",
                    7: b"<< /T " + prefix + b" /Kids [8 0 R] >>",
                    8: b"<< /Parent 7 0 R /T (code) " + other + b" >>", 9: core.stream(b"A")
                }, roots=b"[5 0 R 7 0 R]", modern=modern)
            self.inspect(fields(b"/FT /Tx /V <feff0041> /DV <feff0030>"))
            self.inspect(fields(b"/FT /Tx /V 9 0 R /DV (0)"))
            self.inspect(fields(b"/FT /Tx /V (A) /DV (1)"), "identity")
            self.inspect(fields(b"/FT /Tx /V (hidden-sequence) /DV (0)"), "identity")
            self.inspect(fields(b"/FT /Ch /V (A) /DV (0)"), "identity")
            self.inspect(fields(b"/FT /Ch /V (A) /DV (0)", b"(supplier)"))

    def test_unnamed_children_and_array_values(self):
        for modern in (False, True):
            def choice(value, indices=b"/I [0 1]"):
                parent = b"/T (g) /Kids [6 0 R 7 0 R] /FT /Ch /Ff 2097152 /I [0 1] /TI 9"
                child = b"<< /Parent 5 0 R /Opt [(a) (b)] " + indices + b" /V "
                return form(parent, {
                    6:child + b"[(a) (b)] >>",
                    7:child + value + b" >>",
                    8:b"(a)"}, modern=modern)
            equivalent = b"[8 0 R <feff0062>]"
            self.inspect(choice(equivalent))
            self.inspect(choice(equivalent, b""), *(() if modern else ("missingIndices",)))
            self.inspect(choice(equivalent, b"/I [0 1] /TI 9"), "topIndex")
            self.inspect(choice(b"[(b) (a)]"), "identity")
            self.inspect(form(b"/FT /Tx /V (one)", {6:b"<< /FT /Sig >>"},
                              roots=b"[5 0 R 6 0 R]", modern=modern))

    def test_widgets_are_not_subfields(self):
        for modern in (False, True):
            mixed = {6:b"<< " + WIDGET + b"/Parent 5 0 R >>",7:b"<< /Parent 5 0 R /T (x) >>"}
            self.inspect(form(b"/FT /Tx /Kids [6 0 R 7 0 R]", mixed, annots=b"[6 0 R]", modern=modern),
                         "mixedKids")
            self.inspect(form(b"/FT /Tx /Kids [6 0 R]", {6:b"<< " + WIDGET + b">>"}, modern=modern),
                         "missingWidget")
            self.inspect(form(b"/FT /Tx " + WIDGET, modern=modern), "missingWidget")
            self.inspect(form(b"/FT /Tx " + WIDGET, annots=b"[5 0 R]", modern=modern))

    def test_calculation_order_distinguishes_separate_widgets(self):
        trigger = b"/AA << /C << /S /JavaScript /JS (hidden-sequence) >> >> "
        for modern in (False, True):
            def ordered(order):
                return form(b"/T (net) /FT /Tx " + trigger, {
                    6:b"<< " + WIDGET + b"/T (gross) /FT /Tx " + trigger + b">>"},
                    defaults=DEFAULTS + b"/CO " + order, annots=b"[6 0 R]",
                    roots=b"[5 0 R 6 0 R]", modern=modern)
            self.inspect(ordered(b"[6 0 R 5 0 R]"))
            self.inspect(ordered(b"[5 0 R 5 0 R]"), "order", "orderEntry")
            self.inspect(ordered(b"[6 0 R 5 0 R 6 0 R]"), "orderEntry")
            self.inspect(form(b"/FT /Tx /Kids [6 0 R]", {6:b"<< " + WIDGET + trigger + b">>"},
                              defaults=DEFAULTS + b"/CO [6 0 R]", annots=b"[6 0 R]", modern=modern),
                         "calculationOwner", "orderEntry", others=["ActionTrigger"])
            self.inspect(form(b"/FT /Tx /AA << /C << /S /Named /N /NextPage >> >>",
                              defaults=DEFAULTS + b"/CO [5 0 R]", modern=modern), others=["ActionScript"])

    def test_field_flag_masks_and_numbers(self):
        for modern in (False, True):
            for kind, reserved in [(b"Tx",15),(b"Btn",13),(b"Ch",26),(b"Sig",4)]:
                self.inspect(form(b"/FT /" + kind + b" /Ff 7", modern=modern))
                self.inspect(form(b"/FT /" + kind + b" /Ff %d" % (1 << (reserved-1)), modern=modern), "reservedFlags")
            self.inspect(form(b"/FT /Tx /Ff 4096 /V (A\\nB)", modern=modern))
            self.inspect(form(b"/FT /Tx /Q 0.0 /V (A\\rB)", modern=modern), "singleLine", "quadding")
            self.inspect(form(b"/FT /Btn /Ff 16384", modern=modern), "buttonFlags")
            self.inspect(form(b"/FT /Btn /Ff 33554432", modern=modern), "buttonFlags")
            self.inspect(form(b"/FT /Btn /Ff 65536 /V /Click", modern=modern),
                         *(() if modern else ("pushValue",)))
            self.inspect(form(b"/FT /Ch /Opt [(A) (B)] /I [0 1]", modern=modern), "indexCount")
            self.inspect(form(b"/FT /Ch /TI 2", modern=modern), "topIndex")

    def test_widget_characteristics_and_icon_fit(self):
        for modern in (False, True):
            def widget(mk, kind=b"/FT /Btn /Ff 65536", extra=b""):
                return form(WIDGET + kind + b" /MK << " + mk + b" >> " + extra,
                            {6:appearance(), 7:core.stream(b"")}, annots=b"[5 0 R]", modern=modern)
            icons = b"/CA (button) /RC (roll) /AC (down) /I 6 0 R /IX 6 0 R /RI 6 0 R /TP 6 "
            self.inspect(widget(icons + b"/IF << /SW /S /S /P /FB false /A [.2 1] >>", extra=b"/H /T"))
            self.inspect(widget(b"/CA (symbol)", b"/FT /Btn"))
            self.inspect(widget(icons, b"/FT /Btn"), "caption", "icon", "iconPosition")
            self.inspect(widget(b"/CA (hidden-sequence)", b"/FT /Tx"), "caption")
            self.inspect(widget(b"/CA /bad /RC false /I 7 0 R /TP 0.0 /R 90.0", extra=b"/H /U"),
                         "caption", "icon", "iconPosition", "widgetRotation", "highlight")
            for bad in (b"/SW /P", b"/S /B", b"/A [-.01 0]", b"/A [1]", b"/FB 1"):
                self.inspect(widget(b"/IF << " + bad + b" >>"), "iconFit")

    def test_radio_exclusion_unison_and_off(self):
        for modern in (False, True):
            def buttons(v, first, second, *, flags=32768, other=b"/a"):
                def widget(state, key):
                    return b"<< " + WIDGET + b"/Parent 5 0 R /AS " + state + b" /AP << /N << " + key + b" 8 0 R >> >> >>"
                return form(b"/FT /Btn /Ff %d /Opt [(a) (a)] /Kids [6 0 R 7 0 R] /V " % flags + v,
                            {6:widget(first,b"/a"), 7:widget(second,other),8:appearance()},
                            annots=b"[6 0 R 7 0 R]", modern=modern)
            self.inspect(buttons(b"/a", b"/a", b"/Off"))
            self.inspect(buttons(b"/a", b"/a", b"/a"), "radioExclusive")
            self.inspect(buttons(b"/Off", b"/Off", b"/Off", flags=49152), "radioRequired")
            self.inspect(buttons(b"/a", b"/a", b"/a", flags=32768 | 33554432))
            self.inspect(buttons(b"/a", b"/a", b"/Off", flags=32768 | 33554432), "buttonMismatch")
            self.inspect(buttons(b"/b", b"/Off", b"/b", flags=49152, other=b"/b"))
            self.inspect(buttons(b"/b", b"/a", b"/Off", other=b"/b"), "buttonMismatch")
            self.inspect(buttons(b"/bad", b"/bad", b"/Off"), "buttonState", "unselectedButton")
            self.inspect(buttons(b"/a", b"/Off", b"/Off"), "unselectedButton")

    def test_merged_checkbox_and_missing_appearance(self):
        for modern in (False,True):
            def checked(field):
                return form(WIDGET + b"/FT /Btn /AS /Yes /AP << /N << /Yes 6 0 R >> >> " + field,
                            {6:appearance()}, annots=b"[5 0 R]", modern=modern)
            self.inspect(checked(b"/V /Yes /Opt [(x)]"))
            self.inspect(checked(b"/V /Off /Opt [(x) (y)]"), "buttonMismatch", "buttonOptions")
            self.inspect(form(b"/FT /Tx " + WIDGET.replace(b"0 0 0 0",b"0 0 20 20"), annots=b"[5 0 R]",
                              modern=modern), *(("visibleWidget",) if modern else ()),
                         others=["MissingAppearance"] if modern else [])
            self.inspect(form(b"/FT /Tx " + WIDGET.replace(b"0 0 0 0",b"0 0 20 20"), annots=b"[5 0 R]",
                              modern=modern, defaults=DEFAULTS + b"/NeedAppearances true"),
                         others=["MissingAppearance"] if modern else [])
