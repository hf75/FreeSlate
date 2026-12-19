"""13.4. Self-contained QuickTime samples and local poster codec handoff."""
import io
import struct
import unittest
from PIL import Image

import test_pdf as core
from test_movie_presentation import movie, picture, cover
from test_playback import inspect
from test_playback_source import box, pack


def samples(codec,frames,w=2,h=2,depth=24,remote=False,ref=1,at=500):
    header=box("mvhd",pack(0,0,0,1000,1000),bytes(60),pack(at),bytes(16))
    layout=(bytes(6)+struct.pack(">H",ref)+bytes(16)+struct.pack(">HH",w,h)+bytes(46)+
            struct.pack(">HH",depth,65535))
    table=box("stbl",box("stsd",pack(0,1),box(codec,layout)),box("stts",pack(0,1,2,500)),
              box("stsc",pack(0,1,1,2,1)),box("stco",pack(0,1,8)),box("stsz",pack(0,0,2,*map(len,frames))))
    info=box("dinf",box("dref",pack(0,1),box("url ",pack(0 if remote else 1))))
    media=box("mdia",box("mdhd",pack(0,0,0,1000,1000)),box("hdlr",pack(0,0),b"vide"),box("minf",info,table))
    return box("mdat",*frames)+box("moov",header,box("trak",media))


class TestMoviePosterFrames(unittest.TestCase):
    setUp=core.TestImport.setUp
    check=inspect

    def test_movie_poster_raw_rgb_argb_and_jpeg2000(self):
        image=io.BytesIO()
        Image.new("RGB",(2,2),(30,70,130)).save(image,"JPEG2000",irreversible=False)
        for tag,depth,frame,expected in [
                ("raw ",24,(bytes([40,90,120])*2+b"\0\0")*2,[40,90,120]),
                ("raw ",16,b"\x7c\x00"*4,[255,0,0]),
                ("ARGB",32,bytes([255,22,44,66])*4,[22,44,66]),
                ("BGRA",32,bytes([66,44,22,255])*4,[22,44,66]),
                ("RGBA",32,bytes([30,70,130,0])*4,[255,255,255]),
                ("mjp2",24,image.getvalue(),[30,70,130])]:
            with self.subTest(tag=tag,depth=depth):
                payload=samples(tag,[bytes(len(frame)),frame],depth=depth)
                result=self.check(movie(payload,b"/Poster true"),PosterProbe=True,PosterDecoder="decode")
                self.assertEqual(result["posterCalls"],[])
                self.assertEqual(result["posterPixel"],expected)
                self.assertEqual(result["afterPoster"],expected)

    def test_movie_poster_host_is_scoped_and_checked(self):
        payload=samples("test",[b"one",b"two"])
        for modern in (False,True):
            source=movie(payload,b"/Poster true",modern=modern)
            accepted=self.check(source,PosterProbe=True,PosterDecoder="decode")
            self.assertEqual(accepted["posterPixel"],[70,120,190])
            self.assertEqual(accepted["afterPoster"],[255,255,255])
            self.assertEqual(accepted["posterCalls"],[dict(Codec="test",Track=0,Sample=1,Time=.5,
                            Width=2,Height=2,ContentType="video/mp4")])
            for mode in ("none","bad","large"):
                denied=self.check(source,PosterProbe=True,PosterDecoder=mode)
                self.assertEqual(denied["posterPixel"],[255,255,255])
        green=core.stream(b"0 1 0 rg 0 0 1 1 re f",b"/Subtype /Form /BBox [0 0 1 1]")
        for source in (movie(payload,b"/Poster false"),movie(payload,b"/Poster true",ap=green),
                       movie(cover(picture((10,20,30))),b"/Poster true"),
                       movie(samples("test",[b"1",b"2"],remote=True),b"/Poster true"),
                       movie(samples("test",[b"1",b"2"],ref=2),b"/Poster true"),
                       movie(samples("raw ",[b"1",b"2"]),b"/Poster true")):
            result=self.check(source,PosterProbe=True,PosterDecoder="decode")
            self.assertEqual(result["posterCalls"],[])
