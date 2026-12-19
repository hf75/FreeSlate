"""Rendition names and RFC 2045 data types in ISO 32000-2 13.2."""
import unittest
import test_pdf as core
import test_validation as checks
from test_media_validation import named
from test_playback import inspect, clip, mr, selector, screen


def choice(mime, name=b"<feff0041>"):
    return mr(clip(content=b"",extra=b"/CT <"+mime.hex().encode()+b">"),b"/N "+name)


class TestMediaTypes(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def test_rendition_data_requires_complete_parameter_values(self):
        for value in (b"audio/basic; rate",b"audio/basic; rate=",b"audio/basic; rate=;",b"audio/basic;",
                      b'audio/basic; rate="8000',b"audio/basic ; a=bad value",b"audio/*",b"audio/wav; foo=bar\x00"):
            with self.subTest(value=value):
                self.validate(named(choice(value)),"media.parameter")

    def test_rendition_mime_quoted_pairs_comments_and_folding(self):
        for value in (b'audio/wav; user="a/b; c"; flag=""',b'audio/wav; note="x\\";y"',
                      b'audio (note (nested) test) / wav ; rate = 8000',b'(a)audio/wav(comment);(b)bits=16',
                      b'audio/wav;\r\n\tlabel="8-bit"', b'X-test/x-foo; user*=en'):
            with self.subTest(value=value):
                self.validate(named(choice(value)))
        for value in (b"audio/wav (unclosed",b"audio/wa(comm)v",b"audio/wav\r\nx-header: y",
                      b"audio/wav; foo=\nbar",b"audio/wav; foo=\"\\\""):
            self.validate(named(choice(value)),"media.parameter")

    def test_rendition_mime_and_unicode_by_edition(self):
        # The older edition makes the content type grammar a recommendation.
        self.validate(named(choice(b"audio/wav; flag"),False))
        for modern in (False,True):
            self.validate(named(choice(b"audio/wav",b"<feffd834dd1e>"),modern))
            self.validate(named(choice(b"audio/wav",b"<efbbbf41>"),modern),"media.parameter")

    def test_rendition_player_selection_uses_the_validated_type(self):
        second = mr(clip(8))
        players = [dict(Software=dict(Name="EXMP_A",Version=[1],OperatingSystem="win32"),Types=["audio/wav"])]
        for value,expected in [(b"audio (a) / WaV ; label=\"x;y\"",0),(b"audio/wav; rate",1),
                               (b"audio/wav;rate=123",0),(b"audio/wav;rate=",1)]:
            with self.subTest(value=value):
                result = inspect(self,screen(selector(choice(value),second)),Environment=dict(Players=players))
                self.assertEqual(result["probed"],[expected])
                self.assertEqual(result["timeline"]["Plan"]["AssetIndex"],expected)
