"""ISO 32000 chapter 14.9 text ranges and object-reference fallbacks."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_appearance_iso import paint
from test_form_validation import DEFAULTS
from test_extraction import sample, show
from test_tagged_reading import simple


def marked_text(modern, value):
    if modern:
        data = b"\xef\xbb\xbf" + value.encode()
    else:
        data = b"\xfe\xff" + value.encode("utf-16be")
    return b"<" + data.hex().encode() + b">"


def escaped(modern):
    if modern:
        data = b"\xef\xbb\xbfA\x1bdeAT\x1bBC"
    else:
        data = b"\xfe\xff\0A\0\x1bdeAT\0\x1b\0B\0C"
    return b"<" + data.hex().encode() + b">"


def reference(modern=True, widget=False, parent=True, title=True, explicit=b"", sound=False, password=False):
    standard = b"/Type /Annot /Rect [10 10 110 80] /P 3 0 R /StructParent 0 /AP << /N 10 0 R >> "
    kind = b"Form" if widget else b"Annot"
    if widget:
        annot = b"/Subtype /Widget /Contents (widget)" + (b" /Parent 9 0 R" if parent else b"")
    elif sound:
        annot = b"/Subtype /Sound /Sound 9 0 R /Contents " + escaped(modern)
    else:
        annot = b"/Subtype /Text /Contents " + escaped(modern)
    items = {
        1: doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >> /Lang (it) " +
                       (b"/AcroForm << /Fields [9 0 R] " + DEFAULTS + b">>" if widget else b"")),
        3: doc.page(b"/Resources << >> /Annots [8 0 R]"),
        5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 7 0 R] >> >>",
        6: b"<< /S /Document /P 5 0 R /Lang (fr) /K 7 0 R >>",
        7: b"<< /S /" + kind + b" /P 6 0 R /Pg 3 0 R /K << /Type /OBJR /Obj 8 0 R >> " + explicit + b" >>",
        8: b"<< " + standard + annot + b" >>",
        9: b"<< /FT /Tx /T (code) /Kids [8 0 R] " + (b"/TU " + escaped(modern) if title else b"") +
           (b" /Ff 8192 /V (secret) >>" if password else b" >>") if widget else b"null",
        10: paint(b"1 0 0"),
    }
    if sound:
        items[9] = core.stream(b"\x80\x80", b"/Type /Sound /R 8000 /C 1 /B 8 /E /Raw")
    return diag.base(b"", items, modern)


class TestStructureLanguageRanges(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def assert_ranges(self, speech, text, expected):
        self.assertEqual(speech["Text"], text)
        self.assertEqual([(r["Start"], r["Length"], r["Language"]) for r in speech["Languages"]], expected)

    def test_widget_parent_tu_and_annotation_contents_language_escapes(self):
        for modern in (False, True):
            for widget, parent in ((False, False), (True, True), (True, False)):
                with self.subTest(modern=modern, widget=widget, parent=parent):
                    data = reference(modern, widget, parent)
                    self.validate(data)
                    info = self.inspect(data, "--assistive")
                    self.assert_ranges(info["AssistiveContent"], "ABC", [(0, 1, "fr"), (1, 2, "de-AT")])
                    item = info["Structure"][0]["Children"][0]["Children"][0]
                    self.assertEqual(item["ObjectReference"]["Description"], "ABC")
                    if widget:
                        self.assertEqual(info["Fields"][0]["DisplayName"], "ABC")
                        masked = self.inspect(reference(modern, widget, parent, password=True), "--assistive")
                        self.assertEqual(masked["AssistiveContent"]["Text"], "ABC")
                        self.assertNotIn("secret", repr(masked["AssistiveContent"]))

    def test_annotation_fallback_does_not_replace_authored_label(self):
        for modern in (False, True):
            info = self.inspect(reference(modern, True, title=False), "--assistive")
            self.assertEqual(info["Fields"][0]["DisplayName"], "code")
            self.assertEqual(info["AssistiveContent"]["Text"], "widget")
            info = self.inspect(reference(modern, explicit=b"/Alt (authored)"), "--assistive")
            self.assert_ranges(info["AssistiveContent"], "authored", [(0, 8, "fr")])

    def test_language_codes_literal_hex_case_and_explicit_unknown(self):
        for modern in (False, True):
            for language in (b"(en-GB)", b"<656E2D4742>", marked_text(modern, "en-GB")):
                body = (b"/P << /MCID 0 >> BDC /Span << /ActualText (a) >> BDC EMC "
                        b"/Span << /Lang (EN-gb) /ActualText (b) >> BDC EMC "
                        b"/Span << /Lang () /ActualText (c) >> BDC EMC "
                        b"/Span << /Lang (zxx) /ActualText (d) >> BDC EMC EMC")
                data = simple(body, leaf=b"/Lang " + language, modern=modern)
                self.validate(data)
                info = self.inspect(data, "--assistive")
                self.assert_ranges(info["AssistiveContent"], "abcd", [(0, 2, "en-GB"), (2, 1, ""), (3, 1, "zxx")])
            raw = b"/Span << /Lang (es-MX) /ActualText (a) >> BDC EMC /Span << /Lang (ES-mx) /ActualText (b) >> BDC EMC"
            self.assert_ranges(self.inspect(diag.base(raw, v20=modern), "--assistive")["AssistiveContent"],
                               "ab", [(0, 2, "es-MX")])

    def test_all_structure_text_substitutions_keep_language_ranges(self):
        for modern in (False, True):
            for key, option in ((b"Alt", []), (b"ActualText", []), (b"E", ["--expand"])):
                source = simple(leaf=b"/Lang (fr) /" + key + b" " + escaped(modern), modern=modern)
                info = self.inspect(source, "--assistive", *option)
                self.assert_ranges(info["AssistiveContent"], "ABC", [(0, 1, "fr"), (1, 2, "de-AT")])

    def test_artifact_replacement_and_word_break_examples(self):
        for modern in (False, True):
            artifact = b"/Artifact << /Type /Pagination /Subtype /Header /ActualText (folio) >> BDC EMC"
            data = diag.base(artifact, v20=modern)
            self.validate(data, *([] if modern else ["content.marked.span"]))
            if modern:
                info = self.inspect(data, "--assistive")
                self.assertEqual(info["Text"], "folio")
                self.assertEqual(info["AssistiveContent"]["Text"], "")
            body = show(b"/Span << /ActualText (one ) >> BDC (A) Tj EMC 37 0 Td "
                        b"/Span << /ActualText (t) >> BDC (A) Tj EMC "
                        b"/Span << /ActualText (wo) >> BDC (B) Tj EMC")
            info = self.inspect(sample(body, modern=modern), "--assistive")
            self.assertEqual((info["Text"], info["LogicalText"], info["AssistiveContent"]["Text"]),
                             ("one two", "one two", "one two"))

    def test_optional_content_language_does_not_change_text_language(self):
        for modern in (False, True):
            props = b"/OCProperties << /OCGs [5 0 R] /D << /AS [<< /Event /View /Category [/Language] /OCGs [5 0 R] >>] >> >>"
            body = b"/OC /G BDC /Span << /ActualText (word) >> BDC EMC EMC"
            data = diag.base(body, {
                1: doc.catalog(b"/Lang (en) " + props),
                3: doc.page(b"/Resources << /Properties << /G 5 0 R >> >>"),
                5: b"<< /Type /OCG /Name (German) /Usage << /Language << /Lang (de) /Preferred /ON >> >> >>",
            }, modern)
            visible = self.inspect(data, "--lang", "de", "--assistive")["AssistiveContent"]
            self.assert_ranges(visible, "word", [(0, 4, "en")])
            self.assertEqual(self.inspect(data, "--lang", "fr", "--assistive")["AssistiveContent"]["Text"], "")

    def test_sound_description_is_available_without_playback(self):
        info = self.inspect(reference(False, sound=True), "--assistive")
        self.assert_ranges(info["AssistiveContent"], "ABC", [(0, 1, "fr"), (1, 2, "de-AT")])
        self.assertEqual(info["Structure"][0]["Children"][0]["Children"][0]["ObjectReference"]["Subtype"], "Sound")

    def test_abbreviation_expansion_can_spell_letters_or_leave_them_unchanged(self):
        for modern in (False, True):
            body = show(b"(B) Tj /Span << /E (A B) >> BDC (AB) Tj EMC (B) Tj")
            info = self.inspect(sample(body, modern=modern), "--assistive", "--expand")
            self.assertEqual(info["ExpandedLogicalText"], "B A B B")
            self.assertEqual(info["AssistiveContent"]["Text"], "B A B B")
