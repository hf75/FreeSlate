"""ISO 32000-2 §3.15. Preserve physical inventories and scope portable lookups."""
import unittest
import zlib

import test_pdf as core
import test_validation as checks
import test_document as doc
import test_deferred_crypt as deferred
from test_associated import attachment
from test_collection import flat
from test_deprecation_profile import TestDeprecationProfile as _Profile
from test_external_streams import BLUE, GREEN
from test_pdf_metadata import metadata
from test_reference_pages import host
from test_rendition_graph import display, mr
from test_structure_lexicons import lexicon
from test_tagged_reading import simple
from test_trap_networks import example as traps


def files(modern, names, primary, related=b"", fork=False):
    extra = {1: doc.catalog(b"/Names << /EmbeddedFiles << /Names [(item) 5 0 R] >> >>"),
             5: b"<< /Type /Filespec /Desc (asset) " + names + b" /EF << " + primary + b" >> " + related + b" >>",
             6: attachment(b"file", b"/Params << /Size 4 >>")}
    for n in range(7, 11):
        if b"%d 0 R" % n in primary + related:
            extra[n] = attachment(b"v" * n, b"/Params << /Size %d >>" % n)
    if fork:
        n = max(extra) + 1
        extra[n] = core.stream(b"fork")
        extra[6] = attachment(b"file", b"/Params << /Size 4 /Mac << /Subtype 1128354383 /ResFork %d 0 R >> >>" % n)
    return checks.base(extra=extra, v20=modern)


def stream(modern, portable=False):
    names = b"/UF (first) /F (second)" if portable else b""
    primary = b"/UF 7 0 R /F 8 0 R" if portable else b""
    extra = {4: core.stream(core.RED, b"/F 5 0 R /FFilter /FlateDecode"),
             5: b"<< /Type /Filespec /Unix (unused) " + names +
                b" /EF << /Unix 6 0 R " + primary + b" >> >>",
             6: attachment(zlib.compress(BLUE))}
    if portable:
        extra[7] = attachment(zlib.compress(GREEN))
        extra[8] = attachment(zlib.compress(core.RED))
    return checks.base(extra=extra, v20=modern)


def speech(key):
    data = lexicon('<lexeme><grapheme>Word</grapheme><phoneme>w</phoneme></lexeme>')
    return simple(root=b"/PronunciationLexicon [8 0 R]", leaf=b"/ActualText (Word)",
                  more={8: b"<< /Type /Filespec /%s (speech.pls) /EF << /%s 9 0 R >> >>" % (key, key),
                        9: core.stream(data, b"/Type /EmbeddedFile /Subtype /application#2Fpls+xml")})


class TestDeprecationFiles(unittest.TestCase):
    setUp = core.TestImport.setUp
    request = _Profile.request
    compare = _Profile.compare
    validate = checks.TestValidation.validate
    credentials = deferred.TestDeferredCrypt.credentials

    def attachments(self, raw):
        ordinary, selected = self.compare(raw, "file-attachment")
        self.assertEqual(selected["specs"], ordinary["specs"])
        old, new = ordinary["entries"], selected["entries"]
        self.assertEqual(len(old), len(new))
        for a, b in zip(old, new):
            for name in ("Index", "StreamKeys", "RelatedTo", "names", "rawFork"):
                self.assertEqual(a[name], b[name])
        return old, new

    def test_deprecation_files_legacy_payloads(self):
        for modern in (False, True):
            raw = files(modern, b"/Mac (asset) /DOS (file) /Unix (other)",
                        b"/Mac 6 0 R /DOS 7 0 R /Unix 8 0 R", b"/RF << /Mac [(side) 9 0 R] >>")
            # Table 44 in 1.7 permits all three EF names. Table 43 in 2.0
            # allows the old names on the specification but only UF/F in EF.
            self.validate(raw, *(["attachment.key"] if modern else []))
            ordinary, selected = self.attachments(raw)
            self.assertEqual([x["read"]["length"] for x in ordinary], [8, 7, 4, 9])
            self.assertTrue(all(x["verify"]["size"] for x in ordinary))
            if modern:
                for x in selected:
                    self.assertEqual(x["read"], {"status": "NotSupportedException"})
                    self.assertEqual(x["verify"], x["read"])
            else:
                self.assertEqual(ordinary, selected)

    def test_deprecation_files_portable_and_related_aliases(self):
        names = b"/F (fallback) /UF (unicode) /DOS (old) /Mac (alias) /Unix (unused)"
        for modern in (False, True):
            raw = files(modern, names, b"/F 6 0 R /UF 6 0 R /DOS 6 0 R /Mac 7 0 R /Unix 8 0 R",
                        b"/RF << /F [(alias) 7 0 R (portable) 9 0 R] /Unix [(legacy) 10 0 R] >>")
            ordinary, selected = self.attachments(raw)
            self.assertEqual([x["read"]["length"] for x in ordinary], [4, 8, 7, 9, 10])
            self.assertEqual([x["read"].get("length") for x in selected],
                             [4, None, 7, 9, None] if modern else [4, 8, 7, 9, 10])
            self.assertEqual(selected[0]["StreamKeys"], ["UF", "F", "DOS"])
            self.assertEqual(selected[2]["StreamKeys"], ["Mac"])
            self.assertEqual(selected[3]["RelatedTo"], 0)

    def test_deprecation_files_mac_fork_and_portable_data(self):
        for modern in (False, True):
            raw = files(modern, b"/F (fallback) /UF (unicode) /Unix (old)", b"/UF 6 0 R /F 6 0 R",
                        b"/RF << /F [(side) 7 0 R] >>", fork=True)
            self.validate(raw)
            ordinary, selected = self.attachments(raw)
            self.assertEqual(ordinary[0]["fork"], 4)
            self.assertTrue(selected[0]["rawFork"])
            self.assertEqual(selected[0]["fork"], None if modern else 4)
            self.assertEqual([x["read"]["length"] for x in selected], [4, 7])
            self.assertIn("Unix", selected[0]["names"])

    def test_deprecation_files_external_stream_and_uf_precedence(self):
        for modern in (False, True):
            for portable in (False, True):
                ordinary, selected = self.compare(stream(modern, portable), "file-stream")
                p = ordinary["pixels"]
                self.assertEqual((p["Red"], p["Green"], p["Blue"]), (0, 255, 0) if portable else (0, 0, 255))
                if modern and not portable:
                    self.assertEqual(selected["pixels"]["ink"], 0)
                    self.assertGreater(selected["warnings"], ordinary["warnings"])
                else:
                    self.assertEqual(ordinary, selected)

    def test_deprecation_files_recipient_per_request(self):
        first, second = deferred.identity(611), deferred.identity(612)
        for version in (4, 5):
            data = deferred.fixture(first[0], second[0], version)
            old = b"/F (0.txt) /EF << /F 6 0 R"
            legacy = b"/DOS (0) /EF <</DOS 6 0 R"
            self.assertIn(old, data)
            self.assertLessEqual(len(legacy), len(old))
            for raw in (data, data.replace(old, legacy.ljust(len(old)), 1)):
                with self.credentials(first):
                    ordinary, selected = self.compare(raw, "file-recipient")
                self.assertEqual(ordinary[0], dict(before=-1, authorized=len(deferred.PAYLOADS[0]), after=-1))
                self.assertEqual(ordinary[1], dict(before=-1, authorized=-1, after=-1))
                self.assertEqual(ordinary[2]["authorized"], len(deferred.PAYLOADS[2]))
                if version == 5 and raw != data:
                    self.assertEqual(selected[0], dict(before=-2, authorized=-2, after=-2))
                    self.assertEqual(ordinary[1:], selected[1:])
                else:
                    self.assertEqual(ordinary, selected)

    def test_deprecation_files_dependent_stream_inventory(self):
        for modern in (False, True):
            raw = checks.base(extra={
                1: doc.catalog(b"/Names << /EmbeddedFiles << /Names [(item) 5 0 R] >> >>"),
                5: b"<< /Type /Filespec /F (file) /EF << /F 6 0 R >> >>",
                6: core.stream(b"unused", b"/Type /EmbeddedFile /F 7 0 R /Params << /Size 5 >>"),
                7: b"<< /Type /Filespec /Unix (other) /EF << /Unix 8 0 R >> >>",
                8: attachment(b"local")
            }, v20=modern)
            ordinary, selected = self.attachments(raw)
            self.assertEqual(ordinary[0]["StreamKeys"], ["F"])
            self.assertEqual(ordinary[0]["read"], {"length": 5})
            self.assertEqual(ordinary[0]["verify"], {"size": True})
            if modern:
                self.assertEqual(selected[0]["read"], {"status": "NotSupportedException"})
                self.assertEqual(selected[0]["verify"], selected[0]["read"])
            else:
                self.assertEqual(ordinary, selected)

    def test_deprecation_files_current_screen_rendition(self):
        for modern in (False, True):
            for key in (b"DOS", b"F"):
                ref = b"<< /Type /Filespec /%s (voice.wav) /EF << /%s 7 0 R >> >>" % (key, key)
                ordinary, selected = self.compare(display(mr(), {6: ref}, modern), "file-screen")
                self.assertEqual(ordinary, dict(Type="Screen", assets=1, payload=5, pending=0))
                if modern and key == b"DOS":
                    self.assertEqual(selected, dict(Type="Screen", assets=0, payload=None, pending=0))
                else:
                    self.assertEqual(ordinary, selected)

    def test_deprecation_files_pronunciation_lexicon(self):
        for key in (b"Unix", b"F"):
            ordinary, selected = self.compare(speech(key), "file-lexicon")
            self.assertEqual(ordinary, dict(text=4, hints=1))
            self.assertEqual(selected, dict(text=4, hints=int(key == b"F")))

    def test_deprecation_files_mixed_collection_editions(self):
        for modern in (False, True):
            for child in (False, True):
                member = metadata(info=b"/Title (Old)", modern=child)
                raw = flat(modern, data=member, name=b"nested.pdf")
                ordinary, selected = self.compare(raw, "file-collection")
                self.assertEqual(ordinary, dict(host="2.0" if modern else "1.7",
                                                Version="2.0" if child else "1.7", raw=1, title=3))
                self.assertEqual(selected, {**ordinary, "title": 0 if child else 3})

    def test_deprecation_files_mixed_reference_editions(self):
        for modern in (False, True):
            for child in (False, True):
                raw = host(modern=modern, embedded=traps(modern=child))
                ordinary, selected = self.compare(raw, "file-reference")
                self.assertGreater(ordinary["pixels"]["ink"], 0)
                self.assertNotEqual(ordinary["pixels"], ordinary["proxy"])
                self.assertEqual(ordinary["proxy"], selected["proxy"])
                self.assertEqual(ordinary["pixels"]["Red"], 191)
                self.assertEqual(ordinary["pixels"]["Green"], 255)
                if child:
                    self.assertEqual(selected["warnings"], 0)
                    self.assertEqual(selected["pixels"]["ink"], 0)
                else:
                    self.assertEqual(ordinary, selected)


del _Profile
