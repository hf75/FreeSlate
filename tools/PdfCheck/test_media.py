"""Static movie posters and inert descriptors for embedded media annotations."""

import json
import unittest
import zlib

import test_pdf as fixtures
import test_document as document
from test_annotations import annotations
from test_pdf import pdf, stream


def poster():
    # Top and bottom rows are different so an inverted image transform is observable.
    return stream(bytes([255, 0, 0, 0, 0, 255]),
                  b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB /BitsPerComponent 8 /Width 1 /Height 2")


class TestMedia(unittest.TestCase):
    setUp = fixtures.TestImport.setUp
    render = fixtures.TestImport.render
    inspect = document.TestDocument.inspect

    def test_poster_image_without_opening_movie(self):
        raw = b"opaque video bytes"
        payload = zlib.compress(raw)
        data = annotations(b"/Subtype /Movie /Rect [20 10 100 80] /T (Clip) /Movie << /F 6 0 R /Poster 7 0 R >>",
                           more={6: b"<< /Type /Filespec /F (clip.mp4) /EF << /F 8 0 R >> >>", 7: poster(),
                                 8: stream(payload, b"/Type /EmbeddedFile /Subtype /video#2Fmp4 /Params << /Size %d >> "
                                                    b"/Filter /FlateDecode" % len(raw))})
        self.render(data, export=True)
        self.assertEqual(self.rgb.getpixel((60, 25)), (255, 0, 0))
        self.assertEqual(self.rgb.getpixel((60, 65)), (0, 0, 255))
        self.assertEqual(self.rgb.getpixel((10, 25)), (255, 255, 255))
        self.assertIn("<image ", self.html)
        self.assertNotIn("<video", self.html)
        self.assertNotIn("clip.mp4", self.html)
        movie, = self.inspect(data)["Media"]
        self.assertEqual((movie["Type"], movie["Title"], movie["Page"]), ("Movie", "Clip", 1))
        self.assertEqual(movie["Poster"]["Length"], 6)
        asset, = movie["Assets"]
        self.assertEqual((asset["Name"], asset["Format"]), ("clip.mp4", "video/mp4"))
        self.assertEqual((asset["Length"], asset["DeclaredSize"]), (len(payload), len(raw)))

    def test_normal_appearance_takes_precedence_over_poster(self):
        data = annotations(b"/Subtype /Movie /Rect [20 10 100 80] /Movie << /Poster 6 0 R >> /AP << /N 7 0 R >>",
                           more={6: poster(), 7: stream(b"0 1 0 rg 0 0 1 1 re f", b"/Subtype /Form /BBox [0 0 1 1]")})
        self.assertEqual(self.render(data), (0, 255, 0))
        self.assertNotIn("<image ", self.html)

    def test_boolean_poster_and_external_file_are_inert(self):
        data = annotations(b"/Subtype /Movie /Rect [20 10 100 80] /Movie << /F << /FS /URL "
                           b"/F (https://example.invalid/never.mov) >> /Poster true >>")
        self.assertEqual(self.render(data), (255, 255, 255))
        self.assertNotIn("example.invalid", self.html)
        movie, = self.inspect(data)["Media"]
        self.assertIsNone(movie["Poster"])
        self.assertEqual(movie["Assets"], [])

    def test_sound_and_shared_3d_reference(self):
        data = annotations(b"/Subtype /Sound /Rect [5 5 25 25] /Contents (Voice) /Sound 8 0 R",
                           b"/Subtype /3D /Rect [35 5 75 60] /T (Model) /3DD 9 0 R",
                           b"/Subtype /3D /Rect [80 5 110 60] /3DD 10 0 R",
                           more={8: stream(b"\0\1\2\3", b"/Type /Sound /R 44100 /C 2 /B 16 /E /Signed"),
                                 9: b"<< /Type /3DRef /3DD 10 0 R >>",
                                 10: stream(b"model", b"/Type /3D /Subtype /U3D /OnInstantiate 11 0 R"),
                                 11: stream(b"do_not_run()")})
        doc = self.inspect(data)
        sound, first, second = doc["Media"]
        self.assertEqual(sound["Title"], "Voice")
        audio, = sound["Assets"]
        self.assertEqual((audio["Format"], audio["Length"], audio["Channels"], audio["BitsPerSample"],
                          audio["SampleRate"]), ("Signed", 4, 2, 16, 44100))
        self.assertEqual(first["Assets"], second["Assets"])
        self.assertEqual((first["Assets"][0]["Format"], first["Assets"][0]["Length"]), ("U3D", 5))
        self.assertNotIn("do_not_run", json.dumps(doc))

    def test_rich_media_assets_and_direct_instances_on_second_page(self):
        data = pdf(b"", {
            2: b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 120 90] >>",
            5: document.page(b"/Annots [6 0 R]"),
            6: b"<< /Subtype /RichMedia /Rect [0 0 100 80] /RichMediaContent << "
               b"/Assets << /Kids [<< /Names [(clip) 7 0 R] >>] >> /Configurations [<< /Name (Intro) /Subtype /Video "
               b"/Instances [<< /Asset 7 0 R >> << /Subtype /Sound /Asset 9 0 R >>] >>] >> >>",
            7: b"<< /Type /Filespec /EF << /F 8 0 R >> >>",
            8: stream(b"1", b"/Type /EmbeddedFile /Subtype /video#2Fmp4 /Filter /NeverDecode"),
            9: b"<< /Type /Filespec /UF (voice) /EF << /UF 10 0 R /F 10 0 R >> >>",
            10: stream(b"123", b"/Type /EmbeddedFile")})
        media, = self.inspect(data)["Media"]
        self.assertEqual((media["Type"], media["Title"], media["Page"]), ("RichMedia", "Intro", 2))
        self.assertEqual([(a["Name"], a["Format"], a["Length"]) for a in media["Assets"]],
                         [("clip", "video/mp4", 1), ("voice", "Sound", 3)])


if __name__ == "__main__":
    unittest.main()
