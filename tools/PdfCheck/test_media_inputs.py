"""13.2.4.2 and 13.4. Exact in-memory bindings for external media."""
import base64
import os
import unittest
from unittest.mock import patch

import pymupdf as mu
import test_pdf as core
from test_associated import version2
from test_document import page
from test_movie_presentation import cover, picture
from test_playback import inspect, clip, mr, screen, selector
from test_playback_source import ENV, labeled_wave, iso_movie


def encoded(data):
    return base64.b64encode(data).decode("ascii")


def external(modern=True):
    entries={3:page(b"/Resources << >> /Annots [5 0 R 8 0 R]"),4:core.stream(b""),
             5:b"<< /Type /Annot /Subtype /Movie /Rect [20 10 100 80] /Movie << /F 6 0 R /Poster true >> >>",
             6:b"<< /Type /Filespec /F (untrusted.mov) >>",7:b"null",
             8:b"<< /Type /Annot /Subtype /Movie /Rect [0 0 15 15] /Movie << /F 6 0 R /Poster true >> >>"}
    return version2(entries) if modern else core.pdf(b"",entries)


def choices():
    return screen(selector(mr(clip(6)),mr(clip(8))),{
        6:b"<< /Type /Filespec /FS /URL /F (https://example.invalid/voice.wav) >>",
        8:b"<< /Type /Filespec /F (../../untrusted.wav) >>"})


class TestMediaInputs(unittest.TestCase):
    setUp=core.TestImport.setUp
    check=inspect

    def test_media_input_precise_reference_and_selection_order(self):
        raw=choices()
        before=self.check(raw,Supplied={},Environment=ENV)
        self.assertEqual(before["pending"],before["remaining"])
        self.assertEqual([r["Name"] for r in before["pending"]],
                         ["https://example.invalid/voice.wav","../../untrusted.wav"])
        self.assertEqual(before["pending"][0]["FileSystem"],"URL")
        self.assertIsNone(before["timeline"])
        wave=encoded(labeled_wave())
        second=self.check(raw,Supplied={1:wave},Embedded=True,Environment=ENV)
        self.assertEqual(second["format"],"audio/wav")
        self.assertEqual(second["remaining"],[before["pending"][0]])
        self.assertEqual(second["available"],[1])
        self.assertIsNone(second["alternatives"][0]["Plan"])
        env={"Players":[dict(ENV["Players"][0],SupportsBaseUrl=True)],"DocumentUrl":"https://pdf.invalid/file.pdf"}
        both=self.check(raw,Supplied={1:wave,0:wave},Embedded=True,Environment=env,References=["detail"])
        self.assertEqual(both["addresses"],["https://example.invalid/detail"])
        path=self.check(raw,Supplied={1:wave},Embedded=True,Environment=env,References=["detail"])
        self.assertEqual(path["addresses"],[None])
        self.assertEqual(both["remaining"],[])
        self.assertEqual(both["timeline"]["Plan"]["AssetIndex"],1)
        self.assertTrue(all(x["supplied"] for x in both["suppliedItems"]))
        self.assertEqual(base64.b64decode(both["suppliedItems"][1]["head"]),labeled_wave()[:8])

    def test_media_input_local_movie_and_shared_specification_isolation(self):
        for modern in (False,True):
            source=external(modern)
            data=encoded(cover(picture((10,20,230))))
            result=self.check(source,Supplied={0:data},PosterProbe=True)
            self.assertEqual(result["available"],[1,0])
            self.assertEqual(result["posterPixel"],[10,20,230])
            other=self.check(source,index=1,Supplied={0:data},PosterProbe=True)
            self.assertEqual(other["available"],[0,1])
            self.assertEqual(other["posterPixel"],[255,255,255])
        data=encoded(iso_movie())
        result=self.check(external(),Supplied={0:data},Embedded=True,Environment=ENV)
        self.assertEqual(result["format"],"video/mp4")
        plain=core.pdf(b"",{3:page(b"/Resources << >> /Annots [5 0 R]"),
                       5:b"<< /Subtype /Movie /Rect [1 2 3 4] /Movie << /F (clip.mov) >> >>"})
        result=self.check(plain,Supplied={0:data},Embedded=True,Environment=ENV)
        self.assertEqual(result["format"],"video/mp4")
        denied=self.check(external(),Supplied={0:encoded(iso_movie(external=True))},Embedded=True,Environment=ENV)
        self.assertIsNone(denied["timeline"])

    def test_media_input_stale_foreign_size_and_permission_rejection(self):
        data=encoded(labeled_wave())
        for mode in ("foreign","copy","repeat","large"):
            self.check(choices(),Supplied={0:data},SupplyMode=mode,fail=True)
        self.check(choices(),Supplied={0:""},fail=True)
        self.check(screen(mr()),Supplied={0:data},fail=True)
        with mu.open(stream=choices(),filetype="pdf") as doc:
            protected=doc.tobytes(encryption=mu.PDF_ENCRYPT_AES_128,permissions=mu.PDF_PERM_PRINT,
                                   owner_pw="owner",user_pw="reader")
        with patch.dict(os.environ,FREESLATE_PDF_PASSWORD="reader"):
            self.check(protected,Supplied={0:data},fail=True)
        with patch.dict(os.environ,FREESLATE_PDF_PASSWORD="owner"):
            self.assertEqual(self.check(protected,Supplied={0:data},Embedded=True,Environment=ENV)["format"],"audio/wav")
