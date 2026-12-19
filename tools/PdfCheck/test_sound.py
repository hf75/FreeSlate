"""Explicit embedded-media extraction and sample-accurate sound conversion."""
import io
import json
import os
import shutil
import struct
import subprocess
import unittest
import wave
import zlib

import test_document as doc
import test_pdf as core
from test_annotations import annotations


def sound(payload, fields=b"/R 8000", *, action=False):
    target = b"/Subtype /Link /A << /S /Sound /Sound 6 0 R >>" if action else b"/Subtype /Sound /Sound 6 0 R"
    return annotations(target + b" /Rect [5 5 35 35]", more={
        6: core.stream(zlib.compress(payload), b"/Type /Sound /Filter /FlateDecode " + fields)})


class Sound(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect

    def extract(self, data, *, pcm=True, index=0, asset=0, status=0):
        self.source.write_bytes(data)
        dest = self.out / ("out-%d" % len(list(self.out.iterdir())))
        args = [*core.CHECK, "extract-media", self.source, str(index), str(asset), dest]
        if pcm:
            args.append("--wave")
        proc = subprocess.run(args, capture_output=True, timeout=30)
        self.assertEqual(proc.returncode, status, proc.stderr)
        if status:
            self.assertFalse(dest.exists())
            return
        return dest.read_bytes()

    def pcm(self, data, channels=1, rate=8000):
        with wave.open(io.BytesIO(self.extract(data))) as f:
            self.assertEqual((f.getnchannels(), f.getsampwidth(), f.getframerate()), (channels, 2, rate))
            count = f.getnframes() * channels
            return struct.unpack("<%dh" % count, f.readframes(f.getnframes()))

    def test_pdf_sound_raw_unsigned_and_signed_stereo(self):
        self.assertEqual(self.pcm(sound(bytes([0, 128, 255]))), (-32768, 0, 32512))
        values = (120, -110, -32768, 32767)
        data = sound(struct.pack(">4h", *values), b"/R 22050 /B 16 /E /Signed /C 2")
        self.assertEqual(self.pcm(data, 2, 22050), values)
        self.assertEqual(self.extract(data, pcm=False), struct.pack(">4h", *values))

    def test_pdf_sound_packed_msb_and_link_action(self):
        data = sound(bytes.fromhex("8007ff"), b"/R 8000 /B 12 /E /Signed", action=True)
        self.assertEqual(self.pcm(data), (-32768, 32752))
        self.assertEqual(self.pcm(sound(bytes.fromhex("7fffff800000"), b"/B 24 /R 8000 /E /Signed")), (32767, -32768))
        self.assertEqual(self.pcm(sound(bytes.fromhex("ff24800000000000"), b"/B 32 /R 8000 /E /Signed")), (-220, 0))

    def test_pdf_g711_codewords(self):
        self.assertEqual(self.pcm(sound(b"\0\x80\x7f\xff", b"/R 8000 /E /muLaw")), (-32124, 32124, 0, 0))
        self.assertEqual(self.pcm(sound(b"\xd5\x55\xaa\x2a", b"/R 8000 /E /ALaw")), (8, -8, 32256, -32256))

    @unittest.skipUnless(os.environ.get("FREESLATE_PDF_ORACLES") and shutil.which("ffmpeg"), "optional FFmpeg")
    def test_pdf_g711_all_codes_ffmpeg(self):
        codes = bytes(range(256))
        for kind, fmt in [(b"/muLaw", "mulaw"), (b"/ALaw", "alaw")]:
            expected = subprocess.run(["ffmpeg", "-v", "error", "-f", fmt, "-ar", "8000", "-ac", "1",
                "-i", "pipe:0", "-f", "s16le", "pipe:1"], input=codes, capture_output=True, timeout=30, check=True).stdout
            self.assertEqual(struct.pack("<256h", *self.pcm(sound(codes, b"/R 8000 /E " + kind))), expected)

    def test_pdf_sound_invalid_frames_and_unsupported_compression(self):
        for fields, code in [(b"/R 0", 2), (b"/R 8000 /C 2 /B 16", 2), (b"/R 8000 /CO /Other", 3),
                             (b"/B 4 /R 8000 /E /ALaw", 2), (b"/R 8000 /B 33", 3), (b"/R 8000 /F (external)", 2)]:
            self.extract(sound(b"0", fields), status=code)
        self.source.write_bytes(sound(b"", b"/R 0"))
        info = core.probe("validate", self.source, timeout=30)
        self.assertIn("annotation.soundParameters", [i["Code"] for i in json.loads(info.stdout)["Issues"]])

    def test_sound_image_filter_tail_never_passes_as_pcm(self):
        for tail in (b"/DCT", b"/DCTDecode", b"/JPXDecode", b"/JBIG2Decode"):
            data = annotations(b"/Subtype /Sound /Rect [5 5 35 35] /Sound 6 0 R", more={
                6: core.stream(zlib.compress(b"not pcm"), b"/R 8000 /Filter [/FlateDecode " + tail + b"]")})
            self.extract(data, status=3)
            self.extract(data, pcm=False, status=3)

    def test_sound_action_parameter_validation(self):
        for fields in (b"/R 0", b"/R 22050 /E /Unknown", b"/R 8000 /C 0", b"/R 8000 /E /muLaw /B 16"):
            self.source.write_bytes(sound(b"0", fields, action=True))
            info = core.probe("validate", self.source, timeout=30)
            self.assertIn("SoundParameters", [i["Code"] for i in json.loads(info.stdout)["Issues"]])

    def test_sound_action_additional_next_cycles_and_shared_sources(self):
        data = annotations(b"/Subtype /Link /Rect [5 5 35 35] /A 6 0 R /AA << /E 8 0 R >>", more={
            6: b"<< /S /Named /N /LastPage /Next [7 0 R 6 0 R 7 0 R] >>",
            7: b"<< /S /Sound /Sound 9 0 R /Next 6 0 R >>",
            8: b"<< /S /Sound /Sound 10 0 R /Next << /S /Sound /Sound 9 0 R >> >>",
            9: core.stream(b"first", b"/R 22050"), 10: core.stream(b"second", b"/R 11025")})
        media, = self.inspect(data)["Media"]
        self.assertEqual(media["Type"], "SoundAction")
        self.assertEqual([x["SampleRate"] for x in media["Assets"]], [22050, 11025])
        self.assertEqual(self.extract(data, pcm=False), b"first")
        self.assertEqual(self.extract(data, pcm=False, asset=1), b"second")

    def test_screen_sound_action_and_mixed_rendition(self):
        audio = core.stream(b"\x80", b"/R 11025")
        screen = b"/Subtype /Screen /Rect [1 1 4 4] /A << /S /Sound /Sound 6 0 R >>"
        self.assertEqual(self.pcm(annotations(screen, more={6: audio}), rate=11025), (0,))
        data = annotations(screen + b" /AA << /PO << /S /Rendition /R << /S /MR /C "
                           b"<< /S /MCD /D << /F (clip) /EF << /F 7 0 R >> >> >> >> >> >>",
                           more={6: audio, 7: core.stream(b"movie", b"/Type /EmbeddedFile")})
        self.assertEqual([x["Type"] for x in self.inspect(data)["Media"]], ["Screen", "SoundAction"])
        self.assertEqual(self.extract(data, pcm=False), b"movie")
        self.assertEqual(self.extract(data, pcm=False, index=1), b"\x80")

    def test_screen_selector_sections_and_repeated_assets(self):
        data = annotations(b"""/Subtype /Screen /Rect [1 1 4 4]
            /AA << /PO << /S /Rendition /OP 0 /AN 5 0 R /R 6 0 R >> >>""", more={
            6: b"<< /S /SR /R [7 0 R 6 0 R 7 0 R << /S /MR /C << /S /MCD /D (not-opened) >> >>] >>",
            7: b"<< /S /MR /N (Presentation) /C << /S /MCS /D 8 0 R >> >>",
            8: b"<< /S /MCD /CT (video/mp4) /D << /F (../clip.mp4) /EF << /F 9 0 R >> >> >>",
            9: core.stream(b"payload", b"/Type /EmbeddedFile")})
        media, = self.inspect(data)["Media"]
        self.assertEqual((media["Type"], media["Title"]), ("Screen", "Presentation"))
        asset, = media["Assets"]
        self.assertEqual(asset["Format"], "video/mp4")
        self.assertEqual(self.extract(data, pcm=False), b"payload")
        self.extract(data, status=2)
        self.extract(data, asset=1, pcm=False, status=2)
        self.assertFalse((self.out / "clip.mp4").exists())
