"""7.3.8.1. Independent on-disk stream positions with over-32-bit offsets."""
import json
import struct
import subprocess
import unittest
import zlib

import test_pdf as core
import test_validation as diag
from test_annex_large import ensure_sparse
from test_file_syntax import IDS
from test_revisions import update


def layout(path, modern, binary, *, body=None, size=1 << 20, indirect=True, entries=b"", trailer=b"",
           broken="", lead=b"", compressed=False):
    """Make a content stream, a late second stream and a late length."""
    if body is not None:
        size=len(body)
    with path.open("wb") as target:
        if size>2**26:
            ensure_sparse(target)
        target.write(lead)
        def tell():
            return target.tell()-len(lead)
        target.write(core.HEADER.replace(b"1.7",b"2.0") if modern else core.HEADER)
        offsets={}
        def begin(i,g=0):
            offsets[i]=tell()
            target.write(b"%d %d obj\n"%(i,g))
        for i,value in enumerate((core.CATALOG,core.PAGES,core.PAGE),1):
            begin(i)
            target.write(value+b"\nendobj\n")
        begin(4)
        number=str(size).encode()
        if broken=="small":
            number=str(size-2).encode()
        if broken=="large":
            number=str(size+100).encode()
        if broken=="real":
            number+=b".0"
        length=(b"5 1 R" if broken=="gen" else b"5 0 R") if indirect else number
        target.write(b"<< /Length "+length+b" "+entries+b" >>\nstream\r\n")
        start=tell()
        if body is None:
            target.write(b"q\n% endstream\nendobj\nstartxref\n%%EOF\n")
            target.seek(len(lead)+start+size-12)
            target.write(b"\n0 0 m S Q \n")
        else:
            target.write(body)
        if broken=="boundary":
            # 'endobj' at the end of the bounded read continues into another token.
            target.write(b"\nendstream"+b" "*240+b"endobjX\n")
        else:
            target.write(b"\nendstream\nendobj\n" if broken!="suffix" else b"\nendXtreme\nendobj\n")
        begin(5)
        target.write(number+b"\nendobj\n")
        begin(6,2)
        target.write(core.stream(b"late data")+b"\nendobj\n")
        if broken=="overlap":
            offsets[6]=start+42
        at=tell()
        metadata=b"/Root 1 0 R "+IDS+b" "+trailer
        if binary:
            begin(7)
            rows=[(0,0,65535)]+[(1,offsets[i],2 if i==6 else 0) for i in range(1,8)]
            if broken=="self":
                rows[-1]=(1,at+1,0)
            raw=b"".join(struct.pack(">BQH",*row) for row in rows)
            metadata+=b" /Type /XRef /Size 8 /Index [0 8] /W [1 8 2]"
            if compressed:
                metadata+=b" /Filter /FlateDecode"
                raw=zlib.compress(raw)
            target.write(core.stream(raw,metadata)+b"\nendobj\n")
        else:
            target.write(b"xref\n0 1\n0000000000 65535 f \n1 6\n")
            for i in range(1,7):
                target.write(b"%010d %05d n \n"%(offsets[i],2 if i==6 else 0))
            target.write(b"trailer\n<< /Size 7 "+metadata+b" >>\n")
        target.write(b"startxref\n%d\n%%%%EOF\n"%at)
        return start


class TestStoredRange(unittest.TestCase):
    setUp=core.TestImport.setUp

    def request(self,number,*extent,bad=False):
        target=self.out/"stored.bin"
        if target.exists():
            target.unlink()
        source=self.source.stat()
        result=subprocess.run([*core.CHECK,"stored-stream",self.source,str(number),
                               *map(str,extent),*([target] if extent else [])],capture_output=True,timeout=35)
        self.assertEqual(self.source.stat().st_mtime_ns,source.st_mtime_ns)
        self.assertEqual(result.returncode,2 if bad else 0,result.stderr[:210])
        if bad:
            self.assertFalse(target.exists())
            self.assertFalse(result.stdout)
            return
        self.data=target.read_bytes() if extent else None
        return json.loads(result.stdout)

    def test_seek_direct_and_indirect_streams_past_ordinary_size_limits(self):
        for modern in (False,True):
            for binary,indirect in ((False,False),(True,True)):
                size = (10_000_000_012 if binary else (1<<32)+125)
                start=layout(self.source,modern,binary,size=size,indirect=indirect,compressed=modern)
                info=self.request(4,size-14,14)
                self.assertEqual((info["Length"],info["DataOffset"],info["Filtered"]),(size,start,False))
                self.assertEqual(self.data,b"\0\0\n0 0 m S Q \n")
                other=self.request(6,0,9)
                self.assertGreater(other["DataOffset"],size)
                self.assertEqual((other["Generation"],self.data),(2,b"late data"))
                self.request(4,size-1,2,bad=True)

    def test_stored_ranges_preserve_compressed_bytes_and_empty_streams(self):
        for modern in (False,True):
            for binary in (False,True):
                raw=zlib.compress(core.RED)
                layout(self.source,modern,binary,body=raw,indirect=not binary,entries=b"/Filter /FlateDecode")
                info=self.request(4,0,len(raw))
                self.assertEqual(self.data,raw)
                self.assertTrue(info["Filtered"])
                self.assertEqual(zlib.decompress(self.data),core.RED)
                layout(self.source,modern,binary,body=b"")
                self.assertEqual(self.request(4,0,0)["Length"],0)
                self.assertEqual(self.data,b"")

    def test_seek_requires_matching_directory_extents_and_generation(self):
        for broken in ("small","large","real","gen","overlap","suffix","boundary","self"):
            with self.subTest(broken=broken):
                layout(self.source,True,True,broken=broken)
                self.request(4,0,4,bad=True)
        for entries in (b"/F (other.bin)",b"/Filter /Crypt",b"/Filter [/Crypt /FlateDecode]",
                        b"/Length 10",b"/Filter 7 0 R"):
            layout(self.source,False,False,entries=entries)
            self.request(4,0,4,bad=True)
        for trailer in (b"/Encrypt 6 2 R",b"/Prev 500",b"/XRefStm 123"):
            layout(self.source,True,False,trailer=trailer)
            self.request(4,0,4,bad=True)
        self.source.write_bytes(update(diag.base()))
        self.request(4,bad=True)
        self.source.write_bytes(diag.base())
        self.request(1,bad=True)

    def test_seek_restores_input_and_rolls_back_partial_writes(self):
        layout(self.source,False,False,size=200000,lead=b"-"*16)
        result=subprocess.run([*core.CHECK,"--test-stored-rollback",self.source],capture_output=True,timeout=30)
        self.assertEqual(result.returncode,0,result.stderr[:400])

    def decoded(self,maximum,*extent,bad=False):
        result=self.request(4,"--decode",maximum,*extent,bad=bad)
        if bad:
            return
        start=extent[0] if extent else 0
        self.assertEqual((result["Offset"],result["Written"]),(start,len(self.data)))
        self.assertLessEqual(result["DecodedLength"],maximum)
        return result["DecodedLength"]

    def test_decoded_windows_beyond_four_gibibytes(self):
        # Three run stages expand each pair to 128 bytes and then each
        # subsequent pair to 128 again. Store only the last seven bytes.
        def tail(data):
            return bytes([len(data)-1])+data+b"\x80"
        runs=b"\x81\x81"*8192+tail(tail(tail(b"TAIL")))
        total=(1<<32)+4
        layout(self.source,True,True,body=zlib.compress(runs),compressed=True,
               entries=b"/Filter [/FlateDecode /RunLengthDecode /RunLengthDecode /RunLengthDecode]")
        self.assertEqual(self.decoded(total,total-7,7),total)
        self.assertEqual(self.data,b"\x81"*3+b"TAIL")
        # No scan through a clear sparse stream. Its declared length is
        # still subject to the supplied limit, even for an empty selection.
        size=10_000_000_012
        layout(self.source,False,True,size=size)
        self.assertEqual(self.decoded(size,size-12,12),size)
        self.assertEqual(self.data,b"\n0 0 m S Q \n")
        self.decoded(size-1,0,0,bad=True)

    def test_decoded_chain_windows_limits_and_trailers(self):
        from base64 import a85encode
        from random import Random
        raw=Random(72).randbytes(180_047)+b"\0"*50000
        packed=zlib.compress(raw)
        for modern in False,True:
            with self.subTest(modern=modern):
                data=a85encode(packed,wrapcol=67)+b"~>"
                layout(self.source,modern,modern,body=data,indirect=modern,compressed=modern,
                       entries=b"/Filter [/ASCII85Decode /FlateDecode] /DecodeParms [null << /Predictor 1 >>]")
                self.assertEqual(self.decoded(len(raw)),len(raw))
                self.assertEqual(self.data,raw)
                self.assertEqual(self.decoded(len(raw),65533,15),len(raw))
                self.assertEqual(self.data,raw[65533:65548])
                self.assertEqual(self.decoded(len(raw),len(raw),0),len(raw))
                self.assertEqual(self.data,b"")
                self.decoded(len(raw)-1,0,1,bad=True)
                self.decoded(len(raw)+1,len(raw),1,bad=True)
                self.decoded(len(raw)-1,bad=True)
        for invalid in (packed[:-1],packed+b"!",packed[:-1]+bytes([packed[-1]^1])):
            layout(self.source,True,False,body=invalid.hex().encode()+b">",
                   entries=b"/Filter [/ASCIIHexDecode /FlateDecode]")
            # A bad trailer beyond the requested window must still roll back.
            self.decoded(len(raw),0,1,bad=True)
        layout(self.source,True,False,body=zlib.compress(b""),entries=b"/Filter /FlateDecode")
        self.assertEqual(self.decoded(0),0)
        self.assertEqual(self.data,b"")

    def test_decoded_token_boundaries_and_code_widths(self):
        from test_filter_validation import lzw
        literal=bytes(range(128))
        examples=[(b"/ASCIIHexDecode",b"1 A\0C\r\nf5>",b"\x1a\xcf\x50"),
                  (b"/ASCII85Decode",b"z \t!!!!#\r\n!!~>",b"\0"*7+b"\2\0"),
                  (b"/RunLengthDecode",(b"\x7f"+literal+b"\x81X\xffY")*275+b"\x80",
                   (literal+b"X"*128+b"YY")*275)]
        for early in 0,1:
            raw=bytes(range(256))*14
            codes=[256,65,258,259,256,*raw,257]
            examples.append((b"/LZWDecode /DecodeParms << /EarlyChange %d >>"%early,
                             lzw(codes,early),b"A"*6+raw))
        for name,body,expected in examples:
            with self.subTest(filter=name):
                layout(self.source,False,False,body=body,entries=b"/Filter "+name)
                self.assertEqual(self.decoded(len(expected)),len(expected))
                self.assertEqual(self.data,expected)

    def test_decoded_png_and_packed_tiff_rows(self):
        from test_filter_validation import lzw
        # Filters None, Sub, Up, Average and Paeth. A constant row
        # makes the first-byte edge and later neighbours independent.
        png=b"\0\x14\x14\x14\x01\x14\0\0\x02\0\0\0\x03\x0a\0\0\x04\0\0\0"
        expected=b"\x14"*15*5001
        layout(self.source,True,True,body=zlib.compress(png*5001),entries=(
            b"/Filter /FlateDecode /DecodeParms << /Predictor 15 /Columns 3 >>"))
        self.assertEqual(self.decoded(len(expected)),len(expected))
        self.assertEqual(self.data,expected)
        for bits,colors,columns,data,raw in (
            (4,1,3,b"\x12\x3a",b"\x13\x6a"),
            (16,2,2,b"\0\xff\0\x03\0\x02\xff\xfe",b"\0\xff\0\x03\x01\x01\0\x01")):
            parms=b"/Predictor 2 /Columns %d /Colors %d /BitsPerComponent %d"%(columns,colors,bits)
            layout(self.source,False,False,body=lzw([256,*data,257]),
                   entries=b"/Filter /LZWDecode /DecodeParms << "+parms+b" >>")
            self.assertEqual(self.decoded(len(raw)),len(raw))
            self.assertEqual(self.data,raw)

    def test_decoded_guards_preserve_destination_and_reject_bad_stages(self):
        from test_filter_validation import lzw
        flate=zlib.compress(b"\x06a")
        for declaration,body in (
            (b"/ASCIIHexDecode",b"3x>"),(b"/ASCIIHexDecode",b"AB"),
            (b"/ASCII85Decode",b"u~>"),(b"/ASCII85Decode",b"uuuuu~>"),
            (b"/ASCII85Decode",b"z~>!"),(b"/ASCII85Decode",b"zz"),
            (b"/RunLengthDecode",b"\x02ab"),(b"/RunLengthDecode",b"\x81a"),
            (b"/LZWDecode",lzw([256,65,260,257])),(b"/LZWDecode",lzw([256,65])),
            (b"/LZWDecode",lzw([65,257])),(b"/LZWDecode",lzw([256,257])+b"!"),
            (b"/LZWDecode /DecodeParms << /EarlyChange 2 >>",lzw([256,257])),
            (b"/FlateDecode /DecodeParms << /Predictor 15 >>",flate),
            (b"/FlateDecode /DecodeParms << /Predictor 15 /Columns 2 >>",flate),
            (b"/FlateDecode /DecodeParms << /Predictor 2 /Columns 1.0 >>",flate),
            (b"/FlateDecode /DecodeParms << /Predictor 2 /Columns 999999 /Colors 32 >>",flate),
            (b"[/FlateDecode] /DecodeParms []",flate),(b"/DCTDecode",b""),
            (b"[/Crypt /FlateDecode]",flate),(b"/Fl",flate),
            (b"["+b"/ASCIIHexDecode "*17+b"]",b""),
            (b"[/FlateDecode /ASCIIHexDecode]",zlib.compress(b" "*70000+b">"))):
            with self.subTest(filter=declaration,body=body[:6]):
                layout(self.source,True,True,body=body,entries=b"/Filter "+declaration)
                self.decoded(100,bad=True)
        layout(self.source,False,False,body=core.RED)
        occupied=self.out/"existing.bin"
        occupied.write_bytes(b"keep")
        proc=subprocess.run([*core.CHECK,"stored-stream",self.source,"4","--decode","1000",occupied],
                            capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,2)
        self.assertEqual(occupied.read_bytes(),b"keep")

    def test_decoded_partial_reads_cancellation_and_write_rollback(self):
        from base64 import a85encode
        from random import Random
        raw=Random(73).randbytes(170001)
        layout(self.source,True,True,body=a85encode(zlib.compress(raw))+b"~>",lead=b"-"*16,
               entries=b"/Filter [/ASCII85Decode /FlateDecode]",compressed=True)
        result=subprocess.run([*core.CHECK,"--test-stored-rollback",self.source],capture_output=True,timeout=30)
        self.assertEqual(result.returncode,0,result.stderr[:400])
