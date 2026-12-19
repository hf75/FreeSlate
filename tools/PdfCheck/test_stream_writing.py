"""Independent byte and PDF checks for collection stream writing, ISO 32000 7.4."""
import base64
import hashlib
from io import BytesIO
import random
import unittest
import zlib

import pymupdf as mu
from pypdf import PdfReader
from pypdf.generic import NullObject

import test_pdf as core
import test_collection as collection
import test_validation as checks
import test_filter_validation as reader
from test_access_rights import encrypted


def stage(name,**parameters):
    return dict(name=name+"Decode",**parameters)


def decode_lzw(data,early):
    """Expand code sequences with a separate decoder and check actual bit widths."""
    bits = "".join(f"{byte:08b}" for byte in data)
    at = clears = 0
    width = 9
    widths = set()
    while at+width<=len(bits):
        code = int(bits[at:at+width],2)
        at += width
        widths.add(width)
        if code==256:
            table = [bytes([x]) for x in range(256)]+[None,None]
            width = 9
            previous = b""
            if clears==0: output = bytearray()
            clears += 1
        elif code==257:
            if clears<1 or bits[at:]!="0"*((-at)%8):
                raise ValueError("Missing clear or nonzero/excess padding")
            return bytes(output),widths,clears
        else:
            if not clears or code>len(table) or len(table)>4095:
                raise ValueError("Invalid LZW table")
            value = table[code] if code<len(table) else previous+previous[:1]
            if not value: raise ValueError("Invalid initial code")
            output.extend(value)
            if previous:
                table.append(previous+value[:1])
                width = min(12,max(9,(len(table)+early).bit_length()))
            previous = value
    raise ValueError("Missing LZW end marker")


def expand_runs(data):
    at = 0
    result = bytearray()
    headers = set()
    while at<len(data):
        n = data[at]
        at+=1
        headers.add(n)
        if n==128:
            if at!=len(data): raise ValueError("trailing run data")
            return bytes(result),headers
        if n<128:
            result.extend(data[at:at+n+1])
            at+=n+1
        else:
            result.extend(data[at:at+1]*(257-n))
            at+=1
    raise ValueError("Missing EOD")


def indexed(tree):
    for child in tree.get("/Kids",[]):
        yield from indexed(child.get_object())
    it = iter(tree.get("/Names",[]))
    for label,ref in zip(it,it,strict=True):
        yield str(label),ref.get_object()["/EF"]["/F"]


class TestStreamWriting(unittest.TestCase):
    setUp = core.TestImport.setUp
    execute = collection.TestCollection.execute
    validate = checks.TestValidation.validate

    def write(self,modern,entries,method=None):
        data = checks.base(v20=modern)
        password = ""
        if method is not None:
            data = encrypted(method,mu.PDF_PERM_MODIFY|mu.PDF_PERM_COPY,data)
            password = "owner"
        commands = [collection.add(name,raw,filters=order) for name,(raw,order) in entries.items()]
        self.execute(data,*commands,create=True,save=True,password=password)
        if not password: self.validate(self.saved)
        result = {}
        pdf = PdfReader(BytesIO(self.saved),strict=True,password=password or None)
        with mu.open(stream=self.saved,filetype="pdf") as out:
            if password: self.assertTrue(out.authenticate(password))
            self.assertFalse(out.is_repaired)
            self.assertEqual(len(out),1)
            tree = pdf.trailer["/Root"]["/Names"]["/EmbeddedFiles"]
            streams = dict(indexed(tree))
            self.assertEqual(streams.keys(),entries.keys())
            for key,stream in streams.items():
                with self.subTest(key=key):
                    original,order = entries[key]
                    actual = stream.get("/Filter")
                    stages = [str(x) for x in (actual if isinstance(actual,list) else [actual])]
                    self.assertEqual(stages,["/"+s["name"] for s in order])
                    self.assertEqual(stream["/Params"]["/Size"],len(original))
                    self.assertEqual(stream["/Params"]["/CheckSum"].original_bytes,hashlib.md5(original).digest())
                    number = stream.indirect_reference.idnum
                    self.assertEqual(out.xref_stream(number),original)
                    payload = out.xref_stream_raw(number)
                    self.assertEqual(payload,stream._data)
                    result[key]=(payload,stream.get("/DecodeParms"))
        self.assertEqual(len(result),len(entries))
        return result

    def test_hex_and_base85_entire_and_partial_tuples(self):
        blocks = [b"",b"\0",b"\0"*2,b"\0"*3,b"\0"*4,b"\xff"*4,b"\xff"*3,
                  bytes(range(256)),b"\0"*8+b"A\0B",b"\0"*4+b"\x01#\x00\xff"]
        entries = {f"{i}-{kind}":(block,[stage(kind)]) for kind in ("ASCIIHex","ASCII85")
                   for i,block in enumerate(blocks)}
        for modern in (False,True):
            result = self.write(modern,entries)
            for key,(payload,params) in result.items():
                data = entries[key][0]
                expected = (data.hex().upper().encode()+b">" if key.endswith("Hex")
                            else base64.a85encode(data,pad=False)+b"~>")
                self.assertEqual(payload,expected)
                self.assertIsNone(params)
        self.validate(reader.encoded(b"ASCII85Decode",b"!!!!!~>"),"ASCII85Zero")
        self.validate(reader.encoded(b"ASCII85Decode",b"s8W-!~>"))
        self.validate(reader.encoded(b"ASCII85Decode",b"s8W-\"~>"),"ASCII85Tuple")

    def test_run_headers_at_literal_and_repeat_limits(self):
        cases = [b"",b"\x80",bytes(range(128)),b"\x80"*128,b"aa",b"b"*129,
                 bytes(range(256))*2+b"~>"*80+b"\x80\x80\x00"]
        entries = {str(n):(raw,[stage("RunLength")]) for n,raw in enumerate(cases)}
        for modern in (False,True):
            headers = set()
            for key,(payload,_) in self.write(modern,entries).items():
                actual,seen = expand_runs(payload)
                headers.update(seen)
                self.assertEqual(actual,entries[key][0])
            self.assertFalse({0,127,128,129,255}-headers)

    def test_lzw_thresholds_clear_and_final_padding(self):
        large = random.Random(74042).randbytes(64000)
        cases = [b"",b"x",b"abababababa",b"\x00"*12000,
                 *(bytes(range(n)) for n in range(252,257)),large]
        entries = {f"{i}-{e}":(payload,[stage("LZW",earlyChange=e)])
                   for i,payload in enumerate(cases) for e in (0,1)}
        for modern in (False,True):
            for key,(payload,params) in self.write(modern,entries).items():
                early = int(key[-1])
                self.assertEqual((params or {}).get("/EarlyChange",1),early)
                decoded,widths,clears = decode_lzw(payload,early)
                self.assertEqual(decoded,entries[key][0])
                if decoded==large:
                    self.assertGreater(clears,2)
                    self.assertEqual(widths,{9,10,11,12})

    def test_tiff_and_png_predictors_round_trip_each_sample_width(self):
        randoms = random.Random(74044)
        for modern in (False,True):
            for codec in ("LZW","Flate"):
                entries = {}
                for bits in (1,2,4,8,16):
                    columns,colors = 11,3
                    total = colors*columns*bits
                    width = (total+7)//8
                    data = bytearray(randoms.randbytes(width*11))
                    for i in range(width-1,len(data),width):
                        data[i] &= 255 << ((-total)%8)
                    for predictor in (2,10,11,12,13,14,15):
                        order = [stage(codec,predictor=predictor,colors=colors,columns=columns,bitsPerComponent=bits)]
                        entries[f"p{predictor}-b{bits}"] = bytes(data),order
                for key,(payload,params) in self.write(modern,entries).items():
                    data,(options,) = entries[key]
                    bits,predictor = options["bitsPerComponent"],options["predictor"]
                    self.assertEqual(list(map(int,[params["/Predictor"],params["/Columns"],params["/Colors"],
                                                   params["/BitsPerComponent"]])),[predictor,columns,colors,bits])
                    residual = decode_lzw(payload,1)[0] if codec=="LZW" else zlib.decompress(payload)
                    stride = (columns*colors*bits+7)//8
                    if predictor==2:
                        # Unpack sample words independently of the byte algorithm.
                        for i in range(0,len(data),stride):
                            def unpack(row):
                                text = "".join(f"{n:08b}" for n in row[i:i+stride])
                                return [int(text[t:t+bits],2) for t in range(0,colors*columns*bits,bits)]
                            raw = unpack(data)
                            self.assertEqual(unpack(residual),[(n-(raw[j-colors] if j>=colors else 0))%(1<<bits)
                                                               for j,n in enumerate(raw)])
                    else:
                        self.assertEqual(len(residual),11*(stride+1))
                        tags = list(residual[::stride+1])
                        self.assertTrue(set(tags)<=set(range(5)))
                        if predictor<15: self.assertEqual(tags,[predictor-10]*11)

    def test_filter_chain_null_slots_and_checksum_through_encryption(self):
        raw = bytes(range(256))*8
        entries = {"coded.bin":(raw,[stage("ASCII85"),stage("Flate",predictor=15,columns=16)]),
                   "other.bin":(raw,[stage("ASCIIHex"),stage("LZW",earlyChange=0),stage("RunLength")])}
        for modern,method in ((False,None),(True,None),(False,mu.PDF_ENCRYPT_AES_128),(True,mu.PDF_ENCRYPT_AES_256)):
            result = self.write(modern,entries,method)
            payload,params = result["coded.bin"]
            self.assertEqual(len(params),2)
            self.assertIsInstance(params[0],NullObject)
            self.assertEqual(params[1]["/Predictor"],15)
            self.assertEqual(len(zlib.decompress(base64.a85decode(payload[:-2]))),128*17)
            payload,params = result["other.bin"]
            self.assertEqual(len(params),3)
            self.assertIsInstance(params[0],NullObject)
            self.assertIsInstance(params[2],NullObject)
            self.assertEqual(params[1]["/EarlyChange"],0)
            encoded = decode_lzw(bytes.fromhex(payload[:-1].decode()),0)[0]
            self.assertEqual(expand_runs(encoded)[0],raw)

    def test_bad_filter_requests_do_not_add_members_or_consume_identifiers(self):
        bad = [[stage("Fl")],[stage("JBIG2")],[stage("Crypt")],[stage("LZW",earlyChange=2)],
               [stage("ASCII85",predictor=2)],[stage("Flate",earlyChange=0)],[stage("Flate",colors=2)],
               [stage("LZW",predictor=9)],[stage("Flate",predictor=2,columns=2)],
               [stage("Flate",predictor=10,bitsPerComponent=3)],[stage("Flate",predictor=13,columns=0)],
               [stage("ASCIIHex")]*17,[None]]
        commands = [collection.add("same.bin",b"123",filters=order,catch=True) for order in bad]
        results = self.execute(checks.base(v20=True),*commands,collection.add("same.bin",b"ok",
                               filters=[stage("Flate")]),create=True,save=True)
        self.assertTrue(all(x["Error"] in ("ArgumentException","InvalidDataException") for x in results[:-1]))
        self.assertEqual(results[-1],0)
        self.validate(self.saved)
        with mu.open(stream=self.saved,filetype="pdf") as out:
            self.assertEqual(out.embfile_count(),1)
            self.assertEqual(out.embfile_get(0),b"ok")

    def test_collection_size_and_open_follow_filtered_attachment(self):
        action = collection.action
        for modern in (False,True):
            content = checks.base(extra={5:b"("+b"abcde"*2000+b")"},v20=modern)
            orders = [stage("ASCII85"),stage("Flate")]
            original = checks.base(v20=modern)
            commands = [collection.add("encoded.pdf",content,filters=orders,type="application/pdf"),
                        action("add-column",key="bytes",type="Size",name="Original",id=4),
                        action("add-column",key="stored",type="CompressedSize",name="Stored",id=5,catch=not modern),
                        action("open",id=0),action("list")]
            *steps,before,listing = self.execute(original,*commands,create=True,save=True)
            if not modern: self.assertEqual(steps[-1],{"Error":"ArgumentException"})
            after,reopened = self.execute(self.saved,action("open",id=0),action("list"))
            self.assertEqual(before["Version"],"2.0" if modern else "1.7")
            self.assertEqual(before,after)
            pdf = PdfReader(BytesIO(self.saved),strict=True)
            stream = dict(indexed(pdf.trailer["/Root"]["/Names"]["/EmbeddedFiles"]))["encoded.pdf"]
            length = len(stream._data)
            self.assertLess(length,len(content))
            for report in (listing,reopened):
                item, = report["Items"]
                self.assertEqual(item["Values"]["bytes"]["Number"],len(content))
                if modern: self.assertEqual(item["Values"]["stored"]["Number"],length)
                else: self.assertNotIn("stored",item["Values"])
            self.validate(self.saved)
