"""Local media durations, movie time scales and labelled frame offsets."""
import struct
import unittest

import test_pdf as core
from test_associated import attachment, version2
from test_document import page
from test_playback import clip, inspect, mr, screen, section, selector

ENV = dict(Players=[dict(Software=dict(Name="EXMP_A",Version=[1],OperatingSystem="win32"),
                         Types=["audio/*","video/*","image/*"])])


def pack(*numbers):
    return struct.pack(">"+"I"*len(numbers), *[i & 0xffffffff for i in numbers])


def box(tag, *data):
    raw = b"".join(data)
    return pack(8+len(raw))+tag.encode()+raw


def media(raw, kind=b"video/mp4", params=b""):
    source = clip(content=kind)
    return screen(mr(section(source,params) if params else source), {7:attachment(raw)})


def iso_movie(external=False, bad=False, large=False, offset=0):
    def header(tag, units, duration):
        if large:
            return box(tag,pack(1<<24,0,0,0,0,units,0,duration))
        return box(tag,pack(0,0,0,units,duration))

    time = box("stts",pack(0, 3, 2,10, 1,20, 1,60))
    offsets = box("ctts",pack(1<<24, 3, 1,10, 1,-10, 1 if bad else 2,0))
    refs = box("dref",pack(0,1),box("url ",pack(0 if external else 1)))
    mdia = box("mdia",header("mdhd",100,100),box("hdlr",pack(0,0),b"vide"),
               box("minf",box("dinf",refs),box("stbl",time,offsets)))
    edit = box("edts",box("elst",pack(0,1,1000,offset,65536)))
    chapters = box("udta",box("chpl",pack(1<<24,0),b"\x01",pack(0,6500000),b"\x04Stop"))
    return (box("ftyp", b"isom",pack(1))+box("moov",header("mvhd",1000,1000),
            box("trak",edit,mdia),chapters)+box("mdat",bytes(16)))


def labeled_wave():
    def chunk(tag, data):
        return tag+struct.pack("<I",len(data))+data+b"\0"*(len(data)%2)
    fmt = chunk(b"fmt ",struct.pack("<HHIIHH",1,1,8000,16000,2,16))
    items = [(7,4000,b"Start"),(13,6400,b"End")]
    names = chunk(b"LIST",b"adtl"+b"".join(chunk(b"labl",struct.pack("<I",i)+s+b"\0")
                                         for i,t,s in reversed(items)))
    records = b"".join(struct.pack("<II4sIII",i,0,b"data",0,0,t) for i,t,s in items)
    cues = chunk(b"cue ",struct.pack("<I",len(items))+records)
    return chunk(b"RIFF",b"WAVE"+fmt+names+cues+chunk(b"data",bytes(16000)))


class TestPlaybackSource(unittest.TestCase):
    setUp = core.TestImport.setUp

    def read(self, data, *steps, fail=False):
        return inspect(self,data,*steps,Environment=ENV,Embedded=True,fail=fail)

    def test_mp4_variable_rate_presentation_order_edits_and_chapter(self):
        params = b"/B << /S /F /F 2 >> /E << /S /M /M (Stop) >>"
        for large in (True,False):
            r = self.read(media(iso_movie(large=large),params=params),"activate","wait:0.31")
            self.assertEqual(r["timing"]["TimeScale"], 1000)
            self.assertEqual(r["timing"]["FrameStarts"], [0,.1,.2,.4])
            self.assertEqual(r["timing"]["Markers"], {"Stop":.65})
            self.assertEqual((r["timeline"]["Begin"],r["timeline"]["End"]),(.2,.65))
            self.assertAlmostEqual(r["history"][-1]["items"][0]["Position"]["SourceTime"],.51)
        self.assertEqual(self.read(media(iso_movie(offset=10)))["timing"]["FrameStarts"], [0,.1,.3])

    def test_movie_start_and_duration_use_mvhd_instead_of_mdhd(self):
        raw = version2({3:page(b"/Resources << >> /Annots [5 0 R]"),
                        5:b"<< /Subtype /Movie /Rect [1 1 5 5] /Movie << /F 6 0 R >> "
                          b"/A << /Start 250 /Duration 500 >> >>",
                        6:b"<< /Type /Filespec /F (movie.mp4) /EF << /F 7 0 R >> >>",
                        7:attachment(iso_movie())})
        r = self.read(raw)
        self.assertEqual(r["format"],"video/mp4")
        self.assertEqual((r["timeline"]["Begin"],r["timeline"]["End"]),(.25,.75))

    def test_wave_labels_match_identifiers_even_before_cues(self):
        r = self.read(media(labeled_wave(),b"audio/wav",
                            b"/B << /S /M /M (Start) >> /E << /S /M /M (End) >>"))
        self.assertEqual(r["format"],"audio/wav")
        self.assertEqual(r["timing"]["Markers"],{"Start":.5,"End":.8})
        self.assertAlmostEqual(r["timeline"]["ActiveDuration"],.3)
        self.assertEqual(r["bytes"],16044)

    def test_no_external_reference_or_script_or_playlist(self):
        for raw in [iso_movie(external=True),b"<html><script>1</script>",b"#EXTM3U\nother",b"<svg width='10'/>"]:
            with self.subTest(first=raw[:12]):
                self.assertIsNone(self.read(media(raw))["timeline"])
        for raw in [iso_movie(bad=True),iso_movie()[:-20],iso_movie()[:16]+pack(2)+b"moov"]:
            self.read(media(raw),fail=True)

    def test_unplayable_first_source_does_not_hide_alternative(self):
        data = screen(selector(mr(clip()),mr(clip(8))),{7:attachment(b"<html>"),
                                                       9:attachment(labeled_wave())})
        result = self.read(data)
        self.assertEqual(result["probed"],[0,1])
        self.assertEqual(result["timeline"]["Plan"]["AssetIndex"],1)

    def test_non_annotation_sound_uses_catalog_and_page_actions(self):
        action = b"<< /S /Sound /Sound 5 0 R /Volume 0.6 >>"
        data = version2({1:b"<< /Type /Catalog /Pages 2 0 R /OpenAction "+action+b" >>",
                         3:page(b"/Resources << >> /AA << /O "+action+b" >>"),
                         5:core.stream(bytes(800),b"/Type /Sound /R 8000")})
        r = self.read(data,"act:doc:OpenAction","act:1:-:O")
        self.assertEqual(r["operations"],["Play","Play"])
        self.assertEqual(r["timeline"]["ActiveDuration"],.1)
        self.assertEqual([x["which"] for x in r["history"]],[0,1])
        self.assertEqual([x["MediaIndex"] for x in r["history"][-1]["items"]],[0,1])
