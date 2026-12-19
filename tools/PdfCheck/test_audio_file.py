"""Audio extensions and explicit, isolated playback bytes for ISO 32000 clause 13."""
import os
import struct
import subprocess
import unittest
import wave

import test_pdf as core
import test_document as doc
from test_annotations import annotations
from test_security_iso import aes_stream, secure, standard
from test_sound import sound
import test_sound


def audio_clip(payload, media_type=b"audio/wav", entries=b""):
    return annotations(b"/Subtype /Screen /Rect [2 3 12 13] /A << /S /Rendition /OP 0 /AN 5 0 R /R "
                       b"<< /S /MR /C << /S /MCD /D 6 0 R /CT (" + media_type + b") >> >> >>", more={
        6: b"<< /Type /Filespec /F (clip) /EF << /F 7 0 R >> >>",
        7: core.stream(payload, b"/Type /EmbeddedFile " + entries)})


def wav(payload, kind=1, channels=1, rate=8000, bits=8, extra=b"", order="<", block=None):
    if block is None:
        block = channels*((bits + 7)//8)
    fmt = struct.pack(order+"HHIIHH", kind, channels, rate, rate*block, block, bits) + extra
    def mark(key, data):
        return key + struct.pack(order+"I", len(data)) + data + (b"\0" if len(data) % 2 else b"")
    name = b"RIFF" if order == "<" else b"RIFX"
    return mark(name, b"WAVE" + mark(b"JUNK", b"xyz") + mark(b"fmt ", fmt) + mark(b"data", payload))


def au(payload, encoding, size=None):
    return struct.pack(">4sIIIII", b".snd", 32, len(payload) if size is None else size,
                       encoding, 8000, 1) + b"Comment\0" + payload


class TestAudioFile(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    extract = test_sound.Sound.extract
    pcm = test_sound.Sound.pcm

    def test_audio_inventory_never_opens_media_only_payloads(self):
        data = audio_clip(b"\xff", entries=b"/Filter /NeverDecode")
        result = self.inspect(data)
        item, = result["Attachments"]
        self.assertTrue(item["Info"]["MediaOnly"])
        self.assertEqual((item["Hash"], item["Verification"]), (None, None))
        self.extract(data, status=3)

    def test_audio_asset_in_a_regular_tree_is_still_verifiable(self):
        data = audio_clip(wav(b"\x7f"))
        from test_revisions import update
        data = update(data, item=1, value=doc.catalog(b"/Names << /EmbeddedFiles << /Names [(item) 6 0 R] >> >>"), size=8)
        item, = self.inspect(data)["Attachments"]
        self.assertFalse(item["Info"]["MediaOnly"])
        self.assertIsNotNone(item["Hash"])

    def test_audio_wave_endian_chunk_alignment_and_24bit(self):
        self.assertEqual(self.pcm(audio_clip(wav(b"\x00\x80\xff"))), (-32768, 0, 32512))
        for order in ["<", ">"]:
            self.assertEqual(self.pcm(audio_clip(wav(struct.pack(order+"hh", -500, 301), bits=16, order=order))),
                             (-500, 301))
        self.assertEqual(self.pcm(audio_clip(wav(bytes.fromhex("fffe010001fe"), bits=24))), (510, -511))

    def test_audio_float_and_au_extent(self):
        for kind, width in [(6, "f"), (7, "d")]:
            payload = struct.pack(">4"+width, -1.5, 0.125, 0.375, 1)
            data = audio_clip(au(payload, kind, 0xffffffff), b"audio/basic")
            self.assertEqual(self.pcm(data), (-32768, 4096, 12288, 32767))
        self.assertEqual(self.pcm(audio_clip(au(b"\x80\x7f\0", 2, 2))), (-32768, 32512))
        self.assertEqual(self.pcm(audio_clip(au(b"\xff\x80", 1))), (0, 32124))

    def test_audio_many_channels_and_fractional_rate(self):
        samples = (2, 200, -2, -300, -24, 321, 99, -34)
        data = sound(struct.pack(">8h", *samples), b"/R 16000 /B 16 /E /Signed /C 4")
        exported = self.extract(data)
        self.assertEqual(struct.unpack_from("<HHI", exported, 20), (65534, 4, 16000))
        self.assertEqual(struct.unpack_from("<8h", exported, 68), samples)
        self.assertEqual(self.extract(audio_clip(exported)), exported)
        self.assertEqual(self.pcm(sound(b"\0\x40\x80\xc0", b"/R 1.5"), rate=2),
                         (-32768, -20480, -8192, 4096, 16384))

    def test_audio_order_and_partial_frame_section(self):
        self.source.write_bytes(sound(struct.pack(">8h", *range(8)), b"/R 8 /B 16 /C 2 /E /Signed"))
        path = self.out / "cut.wav"
        command = [*core.CHECK, "extract-media", self.source, "0", "0", path, "--wave"]
        for a,b in [("-1","1"), ("0.2","0.1"), ("0","NaN"), ("Infinity","14")]:
            self.assertEqual(subprocess.run(command+[a,b], capture_output=True, timeout=30).returncode, 2)
            self.assertFalse(path.exists())
        subprocess.run(command+["0.04", "0.375"], timeout=30, check=True)
        with wave.open(str(path)) as clip:
            self.assertEqual((clip.getnchannels(), clip.getnframes()), (2,2))
            self.assertEqual(struct.unpack("<4h", clip.readframes(2)), (2,3,4,5))

    def test_audio_explicit_wave_and_au_compression_agree(self):
        for codec, payload in [(b"/WAVE", wav(b"\x00\x80")), (b"/AU", au(b"\x80\x00", 2))]:
            self.assertEqual(self.pcm(sound(payload, b"/R 8000 /CO " + codec)), (-32768, 0))
            self.extract(sound(payload, b"/R 16000 /CO " + codec), status=2)
            self.extract(sound(payload, b"/R 8000 /CO " + codec + b" /CP << /Unknown 1 >>"), status=3)
        self.extract(sound(wav(b"x"), b"/R 8000 /CO /AIFF"), status=2)

    def test_audio_ima_wave_and_apple_explicit_blocks(self):
        packet = struct.pack("<hBB", 50, 0, 0) + b"\x17\x80\x00\x00"
        data = sound(packet, b"/R 8000 /CO /IMA_ADPCM /CP << /BlockAlign 8 >>")
        self.assertEqual(self.pcm(data)[:5], (50, 63, 69, 70, 69))
        self.extract(sound(packet, b"/R 8000 /CO /IMA_ADPCM"), status=2)
        self.extract(sound(packet[:-1], b"/R 8000 /CO /IMA_ADPCM /CP << /BlockAlign 8 >>"), status=2)
        apple = b"\x00\x00\x17" + bytes(31)
        self.assertEqual(self.pcm(sound(apple, b"/R 8000 /CO /ima4"))[:3], (11, 17, 18))
        self.extract(sound(b"\0\x7f" + bytes(32), b"/R 8000 /CO /ima4"), status=2)
        self.extract(sound(apple[1:], b"/R 8000 /CO /ima4"), status=2)

    def test_audio_microsoft_predictor_and_sample_order(self):
        packet = struct.pack("<BHhhB", 0, 16, -100, 200, 0x1f)
        self.assertEqual(self.pcm(sound(packet, b"/R 8000 /CO /MS_ADPCM /CP << /BlockAlign 8 >>")),
                         (200, -100, -84, -100))
        self.extract(sound(b"\x09" + packet[1:], b"/R 8000 /CO /MS_ADPCM /CP << /BlockAlign 8 >>"), status=2)

    def test_audio_malformed_containers_reject_before_write(self):
        for bad in [wav(b"\x00")[:-3], wav(b"\x00", bits=16), wav(b"\0", channels=2),
                    wav(b"\x00", block=0), wav(struct.pack("<f", float("inf")), kind=3, bits=32),
                    au(b"\x00", 1, 200), au(b"\x00", 3), au(b"", 2)[:18],
                    b"FORM\0\0\0\x06AIFFzz", b"RIFF\0\0\0\x0cWAVEfmt \xff\xff\xff\xff"]:
            self.extract(audio_clip(bad), status=2)
        self.extract(audio_clip(wav(b"x", kind=0x5ffe)), status=3)

    def test_audio_copy_grant_applies_to_wave_and_asset(self):
        def protected(permissions):
            cfg, key = standard("reader", rev=6, metadata=True, permissions=permissions,
                                fields=b"/StmF /StdCF /StrF /StdCF /EFF /StdCF")
            return secure(aes_stream(key, b""), {
                3: doc.page(b"/Resources << >> /Annots [6 0 R]"), 5: cfg,
                6: b"<< /Subtype /Sound /Rect [5 5 35 35] /Sound 7 0 R >>",
                7: core.stream(aes_stream(key, b"\x80\xff"), b"/Type /Sound /R 8000")}, rev=6)
        for flag, allow in [(-3904, False), (-4, True)]:
            data = protected(flag)
            self.source.write_bytes(data)
            for args in [[], ["--wave"], ["--wave", "0", "1"]]:
                target = self.out / ("out"+str(len(args)))
                proc = subprocess.run([*core.CHECK, "extract-media", self.source, "0", "0", target, *args],
                         env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"), capture_output=True, timeout=30)
                self.assertEqual((proc.returncode, target.exists()), (0 if allow else 2, allow), proc.stderr)
                if allow:
                    self.assertTrue(target.read_bytes().startswith(b"RIFF" if args else b"\x80\xff"))
                else:
                    self.assertIn(b"permission", proc.stderr.lower())
                self.assertEqual(data, self.source.read_bytes())
