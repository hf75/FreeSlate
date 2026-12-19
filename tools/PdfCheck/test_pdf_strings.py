"""ISO 32000-1/-2 sections 7.9.2 to 7.9.4 and Annex D.3."""
import unittest
import zlib

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_annotation_validation import annot, document
from test_attachment_validation import member
from test_form_validation import form
from test_pdf_metadata import metadata, packet


def token(data):
    return b"<" + data.hex().encode() + b">"


def unicode_bytes(text, utf8):
    prefix, codec = (b"\xef\xbb\xbf", "utf-8") if utf8 else (b"\xfe\xff", "utf-16-be")
    return prefix + text.encode(codec)


def language_bytes(utf8):
    codec = "utf-8" if utf8 else "utf-16-be"
    esc = "\x1b".encode(codec)
    return (unicode_bytes("A", utf8) + esc + b"deDE" + esc + "Ä😀".encode(codec) +
            esc + b"ja" + esc + "花".encode(codec))


class TestPdfStrings(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def test_text_signature_uses_effective_edition(self):
        title = b"/Title " + token(unicode_bytes("A", True))
        self.assertEqual(self.inspect(metadata(info=title, modern=False))["Title"], "ï»¿A")
        self.assertEqual(self.inspect(metadata(info=title))["Title"], "A")
        upgraded = metadata(info=title, modern=False, extra=b"/Version /2.0")
        self.assertEqual(self.inspect(upgraded)["Title"], "A")
        for modern in (False, True):
            raw = unicode_bytes("中文 😀", False)
            source = metadata(info=b"/Title " + token(raw), modern=modern)
            self.validate(source)
            self.assertEqual(self.inspect(source)["Title"], "中文 😀")

    def test_text_language_offsets_and_supplementary_characters(self):
        for modern, utf8 in [(False, False), (True, False), (True, True)]:
            source = metadata(info=b"/Title " + token(language_bytes(utf8)), modern=modern)
            self.validate(source)
            info = self.inspect(source)
            self.assertEqual(info["Title"], "AÄ😀花")
            self.assertEqual(info["InfoTitleLanguages"], [
                dict(Start=1, Length=3, Language="de-DE"), dict(Start=4, Length=1, Language="ja")])

    def test_text_encoding_invalid_sequences_are_findings(self):
        for raw in [b"\xfe\xff\x00", b"\xfe\xff\xd8\x00", b"\xfe\xff\xdc\x00",
                    b"\xef\xbb\xbf\xf0\x9f", b"\xef\xbb\xbf\xc0\xaf", b"\xef\xbb\xbf\xed\xa0\x80"]:
            with self.subTest(data=raw):
                data = metadata(info=b"/Author " + token(raw))
                errors = self.validate(data, "TextEncoding")
                self.assertEqual(errors["TextEncoding"]["ObjectNumber"], 5)
                self.assertIn("\ufffd", self.inspect(data)["Author"])
        for modern in (False, True):
            data = metadata(info=b"/Title " + token(unicode_bytes("before\x1b!", modern)), modern=modern)
            self.validate(data, "TextLanguageEscape")
        self.validate(metadata(info=b"/Title <efbbbf1b31321b>"), "TextLanguageEscape")

    def test_text_does_not_decode_file_identifiers(self):
        source = metadata(info=b"/Title (ordinary)")
        opaque = b"feffd800" + b"00"*12
        source = source.replace(b"00112233445566778899aabbccddeeff", opaque)
        self.assertIn(opaque, source)
        self.validate(source)

    def test_pdfdocencoding_character_table(self):
        sample = b"\x09\x0a\x0d\x18\x1f\x80\x8b\x93\x9e\xa0\xff"
        for modern in (False, True):
            source = metadata(info=b"/Title " + token(sample), modern=modern)
            self.validate(source)
            self.assertEqual(self.inspect(source)["Title"], "\t\n\r˘˜•‰ﬁž€ÿ")
            for bad in (0x00, 0x0b, 0x17, 0x7f, 0x9f, 0xad):
                self.validate(metadata(info=b"/Subject " + token(bytes([bad])), modern=modern),
                              "UndefinedPdfDocEncoding")

    def test_text_stream_uses_decoded_extent_and_character_count(self):
        for modern in (False, True):
            def field(data, limit=4, flags=0):
                return form(b"/FT /Tx /T (Account) /V 6 0 R /MaxLen %d /Ff %d" % (limit, flags),
                            {6: core.stream(zlib.compress(data), b"/Filter /FlateDecode")}, modern=modern)
            source = field(language_bytes(modern))
            self.validate(source)
            self.assertEqual(self.inspect(source)["Fields"][0]["Values"], ["AÄ😀花"])
            self.validate(field(language_bytes(modern), 3), "form.textLength")
            lines = unicode_bytes("A\r\nB", modern)
            self.validate(field(lines, 3), "form.singleLine")
            self.validate(field(lines, 3, 4096))
            self.validate(field(lines, 2, 4096), "form.textLength")
            issue = self.validate(field(b"\xfe\xff\xd8\x00"), "TextEncoding")
            self.assertEqual(issue["TextEncoding"]["Clause"], "7.9.3")

    def test_text_language_in_field_and_annotation(self):
        for modern in (False, True):
            raw = token(language_bytes(modern))
            self.validate(form(b"/FT /Tx /T (X) /V " + raw + b" /MaxLen 4", modern=modern))
            self.validate(form(b"/FT /Tx /T (X) /V " + raw + b" /MaxLen 3", modern=modern), "form.textLength")
        self.validate(document(annot(data=b"/Contents <feffd800>")), "TextEncoding")
        self.validate(document(annot(data=b"/M (unknown) /CreationDate (D:20240229)")))
        self.validate(document(annot(data=b"/CreationDate (D:20230229)")), "annotation.date")

    def test_pdf_dates_keep_precision_and_apply_default_zone(self):
        for value, expected in [(b"D:2024", 0), (b"D:20000229", 0), (b"D:20201231235959Z00'00", 0),
                                (b"D:199812231952-08'00", -480), (b"D:20250404000000+10'30'", 630)]:
            for modern in (False, True):
                data = metadata(info=b"/CreationDate (" + value + b")", modern=modern)
                self.validate(data)
                result = self.inspect(data)["Created"]
                self.assertEqual(result["EffectiveOffsetMinutes"], expected)
                if value == b"D:2024":
                    self.assertIsNone(result["OffsetMinutes"])
                    self.assertIsNone(result["Month"])
        xmp = self.inspect(metadata(packet(attrs=b'xmp:CreateDate="2024-12"')))
        self.assertIsNone(xmp["Created"]["EffectiveOffsetMinutes"])

    def test_annotation_timezone_requires_two_hour_digits(self):
        for modern in (False, True):
            def sample(zone):
                return document(annot(data=b"/CreationDate (D:20250814123245" + zone + b")",
                                      rect=b"0 0 0 0"), modern=modern)
            self.validate(sample(b"+02'00'"))
            for zone in (b"+2'00'", b"-1'00", b"+24'00", b"Z01'00"):
                issue = self.validate(sample(zone), "annotation.date")["annotation.date"]
                self.assertEqual((issue["ObjectNumber"], issue["Clause"]), (5, "7.9.4"))

    def test_dates_in_embedded_files_and_collection_cells(self):
        def embedded(stamp):
            return member(stream=core.stream(b"x", b"/Params << /ModDate (" + stamp + b") >>"))
        def collection(stamp):
            return member(b"/CI 7 0 R", extra={7: b"<< /Event << /D (" + stamp + b") >> >>"},
                          config=b"/Collection << /Schema << /Event << /N (Date) /Subtype /D >> >> >>")
        for make in (embedded, collection):
            self.validate(make(b"D:20000229"))
            for bad in (b"2020", b"D:19000229", b"D:20241131", b"D:202402 29", b"D:20250314120000+12'60"):
                self.validate(make(bad), "attachment.date")
