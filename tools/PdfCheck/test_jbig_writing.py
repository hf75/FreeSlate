"""7.4.7. Reuse only identical symbols and emit a sequential embedded page."""
import random
import struct
import unittest

import test_collection as collection
import test_pdf as core
import test_jbig as jb
import test_filter_pipelines as pipeline
import test_stream_writing as writing
import test_validation as checks


def encoded(data,columns):
    return data,[writing.stage("JBIG2",jbig2=dict(columns=columns))]


def segments(payload):
    pos = 0
    while pos<len(payload):
        number,kind,flags = struct.unpack_from(">IBB",payload,pos)
        pos+=6
        size = 1 if number<=256 else 2 if number<=65536 else 4
        refs = []
        for _ in range(flags>>5):
            refs.append(int.from_bytes(payload[pos:pos+size],"big"))
            pos+=size
        page,length = struct.unpack_from(">BI",payload,pos)
        pos+=5
        if page!=1 or kind>63 or length>len(payload)-pos:
            raise ValueError("Invalid JBIG2 segment framing")
        yield number,kind,refs,payload[pos:pos+length]
        pos+=length


class TestJbigWriting(unittest.TestCase):
    setUp = core.TestImport.setUp
    execute = collection.TestCollection.execute
    validate = checks.TestValidation.validate
    write = writing.TestStreamWriting.write
    render = core.TestImport.render

    def test_exact_tile_dictionary_and_page_association(self):
        # The third tile differs from the first by precisely one bit.
        a = b"\xff\xc3\xbd\xbd\xbd\xbd\xc3\xff"
        b = a[:3]+b"\xbc"+a[4:]
        rows = bytes(c for r in range(8) for c in (a[r],a[r],b[r],255,a[r]))
        raw = rows*3
        for modern in (False,True):
            payload,opts = self.write(modern,{"tiles":encoded(raw,40)})["tiles"]
            self.assertIsNone(opts)
            page,table,text = list(segments(payload))
            self.assertEqual([x[:3] for x in (page,table,text)],[(0,48,[]),(1,0,[]),(2,7,[1])])
            self.assertEqual(page[3],struct.pack(">IIIIBH",40,24,0,0,1,0))
            self.assertEqual(table[3][:10],struct.pack(">HII",1,3,3))
            self.assertEqual(text[3][:25],jb.region(40,24)+struct.pack(">HHI",17,0,15))
            self.validate(pipeline.painted(modern,payload,b"/Filter /JBIG2Decode",40,24,1))
            self.render(jb.image(40,24,payload))
            self.assertFalse(self.info["Warnings"])
            self.assertEqual(self.rgb.crop((0,0,40,24)).convert("1").tobytes(),raw)

    def test_dictionary_alphabets_padding_and_tile_edges(self):
        members = {}
        for n in (1,2,3,4,5,7,8,9,15,16,17,31,32,33,63,64,65,255,256,257,4095,4096):
            row = b"".join(i.to_bytes(8,"big") for i in range(n))
            raw = b"".join(row[j::8] for j in range(8))
            members[str(n)] = encoded(raw,8*n)
        for modern in (False,True):
            for name,(payload,_) in self.write(modern,members).items():
                n = int(name)
                _,table,text = list(segments(payload))
                self.assertEqual(struct.unpack_from(">II",table[3],2),(n,n))
                self.assertEqual(struct.unpack_from(">I",text[3],21)[0],n)

    def test_incomplete_tiles_and_large_references(self):
        members = {}
        for w,h in ((1,1),(3,17),(17,7),(79,8),(80,9),(32769,16),(99999,15),(16392,1033)):
            stride = (w+7)//8
            rng = random.Random(w+179*h)
            row = bytearray(rng.randbytes(stride))
            row[-1] |= (1<<((-w)%8))-1
            members[f"size{w}"] = encoded(bytes(row)*h,w)
        for modern in (False,True):
            for name,(payload,_) in self.write(modern,members).items():
                frames = list(segments(payload))
                self.assertEqual([frame[0] for frame in frames],list(range(len(frames))))
                if name=="size16392": self.assertGreater(len(frames),256)
                for number,kind,refs,body in frames[1:]:
                    self.assertEqual(kind,0 if number%2 else 7)
                    self.assertEqual(refs,[] if number%2 else [number-1])

    def test_jbig2_preflight_and_nested_filters(self):
        bad = [(b"",8),(b"x",0),(b"x",100001),(b"x",9),(b"\xfe",7),
               (b"-"*100001,8),(bytes(4096*8*93),32768)]
        commands = [collection.add("scan",raw,filters=encoded(raw,w)[1],catch=True) for raw,w in bad]
        commands.append(collection.add("scan",b"1234",
                                       filters=[writing.stage("Flate",jbig2=dict(columns=8))],catch=True))
        result = self.execute(checks.base(v20=True),*commands,collection.add("ok",b"1"),create=True)
        self.assertEqual(result[-1],0)
        self.assertTrue(all(x["Error"] in ("InvalidDataException","ArgumentOutOfRangeException",
                                            "ArgumentException") for x in result[:-1]))
        data = bytes(range(216))*9
        order = [writing.stage("ASCII85"),writing.stage("JBIG2")]
        for modern in (False,True):
            payload,opts = self.write(modern,{"page":(data,order)})["page"]
            self.assertTrue(payload.endswith(b"~>"))
            self.assertIsNone(opts)

    def test_jbig_segment_order_advice(self):
        def pieces(a,b):
            return jb.segment(a,48,struct.pack(">IIIIBH",8,8,0,0,1,0))+jb.segment(
                b,39,jb.region(8,8)+b"\x01"+jb.mmr8(8))
        for modern in (False,True):
            for first,last in [(19,4),(1,0x81000011),(0x81000011,2)]:
                self.validate(pipeline.painted(modern,pieces(first,last),b"/Filter /JBIG2Decode",8,8,1))
                messages = [i["Severity"] for i in self.report["Issues"] if i["Code"]=="jbig2.order"]
                self.assertEqual(messages,["Warning"] if modern and first>last else [])
