"""ISO 32000-2, Table 354 and 14.9.6. Local PLS resources and speech hints."""
import unittest
import zlib

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_tagged_reading import simple


def lexicon(entries, language="en", alphabet="ipa", prefix=""):
    return ('<?xml version="1.0" encoding="UTF-8"?>' + prefix +
            '<lexicon xmlns="http://www.w3.org/2005/01/pronunciation-lexicon" '
            f'version="1.0" xml:lang="{language}" alphabet="{alphabet}">' +
            entries + '</lexicon>').encode()


def book(lexicons, text=b"(Word)", extra=b""):
    items = {}
    refs = []
    obj = 8
    for data in lexicons:
        refs.append(b"%d 0 R" % obj)
        if data is None:
            items[obj] = b"<< /Type /Filespec /F (https://example.invalid/never) /FS /URL >>"
            obj += 1
            continue
        items[obj] = b"<< /Type /Filespec /F (speech.pls) /EF << /F %d 0 R >> >>" % (obj+1)
        items[obj+1] = core.stream(zlib.compress(data), b"/Type /EmbeddedFile /Filter /FlateDecode "
                                    b"/Subtype /application#2Fpls+xml")
        obj += 2
    return simple(root=b"/PronunciationLexicon ["+b" ".join(refs)+b"]",
                  leaf=b"/ActualText "+text+b" "+extra, more=items)


class TestStructureLexicons(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    inspect = doc.TestDocument.inspect

    def speech(self, data):
        return self.inspect(data, "--assistive")["AssistiveContent"]

    def test_file_entry_order_and_preferred_pronunciation(self):
        first = lexicon('<meta name="title" content="First"/><metadata><m xmlns="urn:custom"/></metadata>'
                        '<lexeme xml:id="main" role="noun"><grapheme>Word</grapheme>'
                        '<phoneme>discard</phoneme><example>The Word</example>'
                        '<phoneme prefer="true">w&#x025c;&#x02d0;d</phoneme><grapheme>word</grapheme></lexeme>'
                        '<lexeme><grapheme>Word</grapheme><phoneme>later</phoneme></lexeme>'
                        '<lexeme><grapheme>PDF</grapheme><alias>portable document</alias></lexeme>')
        second = lexicon('<lexeme><grapheme>word</grapheme><phoneme>ignored</phoneme></lexeme>'
                         '<lexeme><phoneme alphabet="x-sampa">s@</phoneme><grapheme>so</grapheme></lexeme>')
        data = book([first, second], b"(Word word Words PDF so)", b"/Lang (en-US)")
        self.validate(data)
        speech = self.speech(data)
        self.assertEqual(speech["Text"], "Word word Words PDF so")
        self.assertEqual(speech["Pronunciations"],
            [dict(Start=n, Length=4, Alphabet="ipa", Phoneme="w\u025c\u02d0d") for n in (0, 5)] +
            [dict(Start=20, Length=2, Alphabet="x-sampa", Phoneme="s@")])
        self.assertEqual(speech["Aliases"], [dict(Start=16, Length=3, Alias="portable document")])

    def test_language_scope_and_author_override(self):
        contents = '<lexeme><grapheme>Word</grapheme><phoneme>{}</phoneme></lexeme>'
        sources = [lexicon(contents.format("one"), "fr"), lexicon(contents.format("two"), "en")]
        # UTF-16 indices account for both code units of the leading character.
        raw = b"<feff" + "\U0001F4D6 Word".encode("utf-16-be").hex().encode() + b">"
        self.assertEqual(self.speech(book(sources, raw))["Pronunciations"],
                         [dict(Start=3, Length=4, Alphabet="ipa", Phoneme="two")])
        self.assertEqual(self.speech(book(sources, extra=b"/Lang (fr-CA)"))["Pronunciations"][0]["Phoneme"], "one")
        self.assertEqual(self.speech(book(sources, extra=b"/Lang (ja)"))["Pronunciations"], [])
        override = book(sources, extra=b"/PhoneticAlphabet /custom /Phoneme (original)")
        self.assertEqual(self.speech(override)["Pronunciations"],
                         [dict(Start=0, Length=4, Alphabet="custom", Phoneme="original")])

    def test_invalid_lexicons_are_isolated_and_external_targets_are_never_requested(self):
        entry = '<lexeme><grapheme>Word</grapheme><phoneme>read</phoneme></lexeme>'
        valid = lexicon(entry)
        invalid = [b"<other/>", lexicon(entry, language="en_US"), lexicon(entry, alphabet="other"),
                   lexicon(entry+'<lexeme><grapheme>Word</grapheme></lexeme>'),
                   lexicon(entry+'<meta name="misplaced" content="late"/>'),
                   lexicon(entry.replace('<phoneme>', '<phoneme prefer="maybe">')),
                   lexicon(entry.replace('Word', '<nested/>')),
                   lexicon(entry, prefix='<!DOCTYPE lexicon SYSTEM "https://example.invalid/not-loaded">')]
        for bad in invalid:
            with self.subTest(bad=bad[-72:]):
                self.validate(book([bad]), "structure.lexiconXml")
        self.assertEqual(self.speech(book([invalid[3]]))["Pronunciations"], [])
        external = book([None, valid])
        self.validate(external)
        self.assertIn("UnavailablePronunciationLexicon", {item["Code"] for item in self.report["PortabilityAdvice"]})
        self.assertEqual(self.speech(external)["Pronunciations"][0]["Phoneme"], "read")
