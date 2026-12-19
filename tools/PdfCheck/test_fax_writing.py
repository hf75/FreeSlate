"""7.4.6. CCITT group 3, mixed mode and group 4 from stored file data."""
import random
import unittest

import test_pdf as core
import test_collection as collection
import test_stream_writing as writing
import test_validation as checks


def encoded(data,width,k,**params):
    return data,[writing.stage("CCITTFax",fax=dict(columns=width,k=k,**params))]


def patterns(width,black):
    stride = (width+7)//8
    rng = random.Random(746+width)
    sample = bytes(stride)+b"\xff"*stride+b"\xaa"*stride+b"\x55"*stride+rng.randbytes(5*stride)
    mask = (1<<((-width)%8))-1
    striped = bytearray(sample)
    for i in range(stride-1,len(striped),stride):
        if black: striped[i] &= ~mask
        else: striped[i] |= mask
    return bytes(striped)


class TestFaxWriting(unittest.TestCase):
    setUp = core.TestImport.setUp
    execute = collection.TestCollection.execute
    validate = checks.TestValidation.validate
    write = writing.TestStreamWriting.write

    def test_group_modes_end_markers_and_line_alignment(self):
        # Both mixed-mode tag densities include transitions between black
        # and white on the first column and all possible vertical offsets.
        picture = b"".join((0x1ffff << i).to_bytes(8,"big") for i in (0,1,0,2,0,3,0,18,2,2))
        source = picture+patterns(64,True)
        entries = {}
        for k in (-1,0,1,2,7):
            for bits in range(8):
                attrs = dict(endOfLine=bool(bits&1),encodedByteAlign=bool(bits&2),
                             endOfBlock=bool(bits&4),blackIs1=True)
                entries[f"k{k}_{bits}"] = encoded(source,64,k,**attrs)
        for modern in (False,True):
            results = self.write(modern,entries)
            for key,(payload,params) in results.items():
                settings = entries[key][1][0]["fax"]
                self.assertEqual(params["/K"],settings["k"])
                self.assertEqual(params["/Rows"],len(source)//8)
                self.assertEqual(params["/Columns"],64)
                if settings["endOfBlock"]:
                    marker = "000000000001"
                    tail = 2*marker if settings["k"]<0 else 6*(marker+("1" if settings["k"] else ""))
                    bits = "".join(f"{n:08b}" for n in payload)
                    self.assertTrue(bits.rstrip("0").endswith(tail),key)
                    self.assertLess(len(bits)-len(bits.rstrip("0")),8)

    def test_makeup_boundaries_and_whole_byte_rows(self):
        for black in (False,True):
            entries = {}
            for width in (1,13,63,64,127,1728,1792,2560,5126,12288):
                for k in (0,3,-1):
                    entries[f"scan{width}_{k}"] = encoded(patterns(width,black),width,k,blackIs1=black,endOfLine=k>=0)
            for modern in (False,True):
                self.write(modern,entries)

    def test_scan_line_preflight_and_nested_ascii85(self):
        bad = [(b"\x00",dict(columns=9)),(b"\x7f",dict(columns=1,blackIs1=True)),
               (b"\x80",dict(columns=1)),(b"x",dict(columns=0)),(b"x",dict(columns=100001))]
        commands = [collection.add("scan",raw,filters=[writing.stage("CCITTFax",fax=option)],catch=True)
                    for raw,option in bad]
        result = self.execute(checks.base(v20=True),*commands,collection.add("ok",b"1"),create=True)
        self.assertEqual(result[-1],0)
        self.assertTrue(all(x["Error"] in ("InvalidDataException","ArgumentOutOfRangeException") for x in result[:-1]))
        data = patterns(1728,False)
        order = [writing.stage("ASCII85"),writing.stage("CCITTFax")]
        for modern in (False,True):
            payload,parameters = self.write(modern,{"page":(data,order)})["page"]
            self.assertTrue(payload.endswith(b"~>"))
            self.assertEqual(parameters[1]["/Columns"],1728)
            self.assertEqual(parameters[1]["/Rows"],9)

    def test_damaged_row_resynchronization_and_checksum(self):
        import hashlib
        from test_filter_pipelines import attachment, TestFilterPipelines
        from test_jbig import pack
        eol = "000000000001"
        black, bad = "00110101000101","10100"
        for k in (0,2):
            prefix = eol+("1" if k else "")
            for modern in (False,True):
                for rows,expected in [([black,bad,bad,black],b"\xff\xff\x00\xff"),
                                      ([bad,black,bad,black],b"\x00\xff\xff\xff")]:
                    raw = pack("".join(prefix+line for line in rows)+prefix*6)

                    def build(check=expected,tolerance=2,sync=b"true"):
                        params = (b"/Filter /CCITTFaxDecode /DecodeParms << /Columns 8 /K %d "
                                  b"/EndOfLine %s /BlackIs1 true /DamagedRowsBeforeError %d >> "
                                  b"/Params << /CheckSum <%s> /Size 4 >>" %
                                  (k,sync,tolerance,hashlib.md5(check).hexdigest().encode()))
                        return attachment(modern,raw,params)

                    # Salvage is explicitly incomplete, even with a matching digest.
                    TestFilterPipelines.report(self,build(),"FaxReplacement",code=3)
                    self.validate(build(b"\xff"*4),"attachment.checksumMismatch")
                    self.validate(build(tolerance=1),"FaxData")
                    self.validate(build(sync=b"false"),"FaxData")

    def test_tiff_strip_interoperability(self):
        from io import BytesIO
        from struct import pack
        from PIL import Image
        # The fax strip is copied directly, without decompressing or padding.
        # T.4 strips carry EOLs, T.6 strips omit them. White is sample zero.
        entries = {}
        for width in (1,7,8,33,64,127,256,1728,2560,5289):
            for k in (-1,0,2,4):
                entries[f"scan{width}_{k}"] = encoded(patterns(width,True),width,k,blackIs1=True,endOfLine=k>=0)
        for modern in (False,True):
            for key,(payload,settings) in self.write(modern,entries).items():
                width,height,k = (int(settings[s]) for s in ("/Columns","/Rows","/K"))
                fields = [(256,4,width),(257,4,height),(258,3,1),(259,3,4 if k<0 else 3),
                          (262,3,0),(273,4,0),(277,3,1),(278,4,height),(279,4,len(payload)),
                          (293 if k<0 else 292,4,int(k>0))]
                header = pack("<2sHIH",b"II",42,8,len(fields))
                start = len(header)+len(fields)*12+4
                header += b"".join(pack("<HHII",tag,kind,1,start if tag==273 else value)
                                   for tag,kind,value in fields)+bytes(4)
                with self.subTest(modern=modern,key=key),Image.open(BytesIO(header+payload)) as page:
                    self.assertEqual(page.size,(width,height))
                    mask = bytes((0xff<<((-width)%8)&0xff,))
                    white = (b"\xff"*((width-1)//8)+mask)*height
                    self.assertEqual(page.convert("1").tobytes(),
                                     bytes(b^w for b,w in zip(entries[key][0],white,strict=True)))
