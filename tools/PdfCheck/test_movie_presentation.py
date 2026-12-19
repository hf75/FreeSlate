"""13.4. Movie poster pictures, activation windows and media-clock controls."""
import io
import struct
import unittest
from PIL import Image

import test_pdf as core
import test_validation as checks
from test_associated import spec, attachment
from test_navigation_validation import pdf
from test_playback import inspect, MONITORS, window
from test_playback_source import box, pack


def picture(color,codec="PNG"):
    stream=io.BytesIO()
    Image.new("RGBA" if len(color)==4 else "RGB",(2,2),color).save(stream,codec)
    return stream.getvalue()


def movie(payload=b"opaque",params=b"",options=b"",modern=True,ap=None):
    appearance=b"" if ap is None else b"/AP << /N 8 0 R >>"
    return pdf(page=b"/Annots [5 0 R]",v20=modern,extra={
        4:core.stream(b""),5:b"<< /Type /Annot /Subtype /Movie /Rect [20 10 100 80] /Movie << /F 6 0 R "+
          params+b" >> /A << "+options+b" >> "+appearance+b" >>",
        6:spec(b"clip.mp4",7),7:attachment(payload),**({} if ap is None else {8:ap})})


def cover(data,kind=14):
    meta=box("meta",pack(0),box("ilst",box("covr",box("data",pack(kind,0),data))))
    return box("ftyp",b"isom",pack(1))+box("moov",box("udta",meta))+box("mdat",bytes(16))


def pictures(poster=500,large=False,bad=False,remote=False,edits=False):
    first=picture((230,22,10))
    second=picture((10,20,240))
    pos=8 if not bad else 1
    # mdat precedes moov. Both images occupy a single variable-length chunk.
    offsets=box("co64",pack(0,1,0,pos)) if large else box("stco",pack(0,1,pos))
    tables=box("stbl",box("stsd",pack(0,1),box("png ",pack(0,1))),
               box("stts",pack(0,1,2,500)),box("stsc",pack(0,1,1,2,1)),offsets,
               box("stsz",pack(0,0,2,len(first),len(second))))
    data=box("dinf",box("dref",pack(0,1),box("url ",pack(0 if remote else 1))))
    mdia=box("mdia",box("mdhd",pack(0,0,0,1000,1000)),box("hdlr",pack(0,0),b"vide"),
             box("minf",data,tables))
    edit=box("edts",box("elst",pack(0,1,500,500,65536))) if edits else b""
    header=box("mvhd",pack(0,0,0,1000,1000),bytes(60),pack(poster),bytes(16))
    return box("mdat",first,second)+box("moov",header,box("trak",edit,mdia))


class TestMoviePresentation(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate
    check=inspect

    def test_boolean_poster_cover_and_appearance_priority(self):
        image=cover(picture((20,90,170)))
        green=core.stream(b"0 1 0 rg 0 0 1 1 re f",b"/Subtype /Form /BBox [0 0 1 1]")
        for modern in (False,True):
            self.assertEqual(self.render(movie(image,b"/Poster true",modern=modern)),(20,90,170))
            self.assertEqual(self.render(movie(image,b"/Poster false",modern=modern)),(255,255,255))
            self.assertEqual(self.render(movie(image,b"/Poster true",modern=modern,ap=green)),(0,255,0))
            translucent=cover(picture((255,0,0,128)))
            r,g,b=self.render(movie(translucent,b"/Poster true",modern=modern))
            self.assertTrue(r==255 and 126<=g==b<=128)
            jpeg=cover(picture((30,70,160),"JPEG"),13)
            pixel=self.render(movie(jpeg,b"/Poster true",modern=modern))
            self.assertTrue(all(abs(a-b)<=3 for a,b in zip(pixel,(30,70,160))),pixel)

    def test_movie_poster_time_chunk_and_edit(self):
        for modern in (False,True):
            def render(**options):
                return self.render(movie(pictures(**options),b"/Poster true",modern=modern))
            self.assertEqual(render(poster=0),(230,22,10))
            self.assertEqual(render(large=True),(10,20,240))
            self.assertEqual(render(poster=0,edits=True),(10,20,240))
            self.assertEqual(render(bad=True),(255,255,255))
            self.assertEqual(render(remote=True),(255,255,255))

    def test_movie_time_representation_and_start_scale(self):
        for modern in (False,True):
            def source(at):
                return movie(options=b"/Start "+at+b" /Duration [1 2]",modern=modern)
            for value in [b"2147483648",b"<000000007fffffff>",b"[<0000000000000001> 10]",
                          b"<8000000000000000>",b"[15 4.0]"]:
                self.validate(source(value),"media.parameter")
                self.assertIsNone(self.check(source(value))["timeline"])
            for ticks,expected in [(b"2147483647",2147483647),(b"<0000000080000000>",2147483648),
                                   (b"<7fffffffffffffff>",2**63-1)]:
                report=self.check(source(ticks),Timing=dict(Duration=5,TimeScale=2**31))
                timing=report["timeline"]
                self.assertEqual(timing["Plan"]["Start"]["Units"],expected)
                self.assertAlmostEqual(timing["Begin"],min(5,expected/2**31))
                self.assertAlmostEqual(timing["End"],min(5,timing["Begin"]+.5))

    def test_movie_size_rotation_and_window_position(self):
        for modern in (False,True):
            source=movie(params=b"/Aspect [40.5 20.5] /Rotate 450",
                         options=b"/FWScale [2 1] /FWPosition [1 0]",modern=modern)
            plan=self.check(source,Environment=MONITORS)["timeline"]["Plan"]
            self.assertEqual(plan["Rotation"],90)
            self.assertEqual(plan["Window"]["Bounds"],window(219,0,81,41))
            for fields,options in [(b"",b"/FWScale [1 2]"),(b"/Aspect [-1 5]",b""),
                                   (b"/Rotate 90.0",b""),(b"",b"/Rate (1)"),
                                   (b"/Aspect [30 20]",b"/FWScale [1 1] /FWPosition [/Bad 0]")]:
                source=movie(params=fields,options=options,modern=modern)
                self.validate(source,"media.parameter")
                self.assertIsNone(self.check(source,Environment=MONITORS)["timeline"])

    def test_movie_synchronous_open_and_document_close(self):
        for modern in (False,True):
            for mode,sync in [(b"Once",False),(b"Once",True),(b"Open",True)]:
                options=b"/Mode /"+mode+b" /ShowControls true /Synchronous "+(b"true" if sync else b"false")
                source=movie(options=options,modern=modern)
                report=self.check(source,"activate","pause","play","wait:2","close",Timing=dict(Duration=1))
                states=[h["items"][0] for h in report["history"]]
                self.assertEqual([s["RetainsControl"] for s in states],[sync,sync,sync,False,False])
                self.assertEqual([s["ControllerVisible"] for s in states],[True,True,True,mode==b"Open",False])
                self.assertTrue(report["mediaClosed"])
            repeating=movie(options=b"/Mode /Repeat /Volume -.1 /Rate 2",modern=modern)
            result=self.check(repeating,"activate","wait:1.75",Timing=dict(Duration=1))
            end=result["history"][-1]["items"][0]
            self.assertEqual((end["State"],end["Audible"],end["Position"]["SourceTime"]),("Playing",False,.5))
            self.assertFalse(result["mediaClosed"])
