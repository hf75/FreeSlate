"""13.3. Self-describing source streams, PDF sample constraints and host PCM."""
import base64
import struct
import unittest
import zlib

import test_pdf as core
import test_sound
import test_validation as checks
import test_document as doc
from test_audio_file import wav, au
from test_associated import spec, attachment
from test_navigation_validation import pdf
from test_playback import inspect


def sample(data,fields,modern=True,action=False,extra=None):
    target=b"/Subtype /Link /A << /S /Sound /Sound 6 0 R >>" if action else b"/Subtype /Sound /Sound 6 0 R"
    return pdf(page=b"/Annots [5 0 R]",v20=modern,extra={
        5:b"<< /Type /Annot /Rect [0 0 0 0] "+target+b" >>",
        6:core.stream(data,b"/Type /Sound "+fields),**(extra or {})})


def bound(raw):
    return [dict(ObjectNumber=6,Generation=0,EncodedData=base64.b64encode(raw).decode("ascii"))]


class TestSoundPlayback(unittest.TestCase):
    setUp=core.TestImport.setUp
    check=inspect
    describe=doc.TestDocument.inspect
    extract=test_sound.Sound.extract
    pcm=test_sound.Sound.pcm
    validate=checks.TestValidation.validate

    def test_self_describing_sound_filespec_and_filter(self):
        raw=wav(struct.pack("<4h",100,-50,0,500),channels=2,rate=44100,bits=16)
        files={7:spec(b"audio.wav",8),8:attachment(zlib.compress(raw))}
        for modern in (False,True):
            for action in (False,True):
                source=sample(b"not audio",b"/F 7 0 R /FFilter /FlateDecode",modern,action,files)
                self.validate(source)
                item,=self.describe(source)["Media"]
                self.assertEqual(item["Type"],"SoundAction" if action else "Sound")
                asset,=item["Assets"]
                self.assertEqual(asset["Format"],"External")
                self.assertIsNone(asset.get("SampleRate"))
                self.assertEqual(self.pcm(source,2,44100),(100,-50,0,500))
                self.assertEqual(self.extract(source,pcm=False),raw)
            self.validate(sample(b"data",b"",modern),"annotation.soundParameters")

    def test_external_sound_requires_explicit_bytes(self):
        raw=au(b"\x80\x7f\x00",2)
        for modern in (False,True):
            source=sample(wav(b"wrong"),b"/F (https://example.invalid/sound) /FFilter /FlateDecode",modern,True)
            self.assertIsNone(self.check(source,Embedded=True)["timeline"])
            report=self.check(source,Embedded=True,External=bound(zlib.compress(raw)),AudioTarget=[8000,1])
            self.assertEqual(report["audio"]["samples"],[-32768,32512,0])
            self.assertEqual(report["timing"]["Duration"],3/8000)
            self.check(source,Embedded=True,External=bound(zlib.compress(b"not a sound")),fail=True)

    def test_portable_rate_and_mulaw_constraints(self):
        for modern in (False,True):
            for params in [b"/R 11025.0",b"/R 22050 /E /Signed /C 2 /B 16",
                           b"/R 8000 /E /muLaw",b"/R 8000 /E /ALaw"]:
                self.validate(sample(bytes(4),params,modern))
            for params in [b"/R 8000",b"/R 44100 /E /Signed",b"/R 11025 /E /muLaw",
                           b"/R 8000 /E /muLaw /C 2",b"/R 8000 /E /muLaw /B 16"]:
                self.validate(sample(bytes(4),params,modern,True),"SoundParameters")
            # A decoder can still recover known samples outside this profile.
            self.assertEqual(self.pcm(sample(b"\x80\x00",b"/R 8000",modern)),(0,-32768))

    def test_pcm_target_downmix_and_resampling(self):
        def samples(values,rate,channels,modern):
            return sample(struct.pack(">%dh"%len(values),*values),
                          b"/R %d /C %d /B 16 /E /Signed"%(rate,channels),modern)
        for modern in (False,True):
            source=samples([0,200,100,300,200,400,300,500],22050,2,modern)
            mono=self.check(source,AudioTarget=[11025,1])["audio"]
            self.assertEqual(mono,dict(Rate=11025,Channels=1,Frames=2,samples=[150,350]))
            stereo=self.check(source,AudioTarget=[11025,2])["audio"]
            self.assertEqual(stereo["samples"],[50,250,250,450])
            # Three input frames become two output intervals. Each receives
            # one half of the source frame in the middle.
            irregular=samples([0,300,900],11025,1,modern)
            self.assertEqual(self.check(irregular,AudioTarget=[7350,1])["audio"]["samples"],[100,700])
            self.assertEqual(self.check(irregular,AudioTarget=[22050,2])["audio"]["samples"],
                             [0,0,150,150,300,300,600,600,900,900,900,900])
            self.check(source,AudioTarget=[0,1],fail=True)
            self.check(source,AudioTarget=[44100,3],fail=True)

    def test_bad_pcm_metadata_never_decodes_as_inline_samples(self):
        for modern in (False,True):
            for options in [b"/CP 2",b"/C 1.0",b"/B 8.0"]:
                self.extract(sample(b"\0",b"/R 11025 "+options,modern),status=2)
            self.extract(sample(wav(b"\x80"),b"/F 7 0 R",modern,
                                extra={7:spec(b"other.wav",8),8:attachment(b"malformed")}),status=2)
