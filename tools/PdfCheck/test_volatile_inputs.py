"""Volatile references bind to an explicit stream number. The PDF supplies no URL or path."""
from io import BytesIO
import base64
import json
import subprocess
import unittest
import zlib

from PIL import Image
import test_external_streams as external
import test_pdf as core
import test_validation as checks


def live(modern,flag=b"true",nested=False,outer=False):
    data=b"<< /Type /Filespec /F (https://example.invalid/private-resource) /FS /URL /V "+flag+b" >>"
    if nested:
        return checks.base(extra={
            4:core.stream(core.RED,b"/F 5 0 R /FFilter /FlateDecode"),
            5:b"<< /Type /Filespec /F (part.bin) /UF (part.bin) "+(b"/V true " if outer else b"")+b"/EF << /F 6 0 R /UF 6 0 R >> >>",
            6:core.stream(b"",b"/Type /EmbeddedFile /Subtype /application#2Foctet-stream /F 7 0 R "
                          b"/FFilter /ASCIIHexDecode"),7:data},v20=modern)
    return checks.base(extra={4:core.stream(core.RED,b"/F 5 0 R "+external.CHAIN),5:data},v20=modern)


class TestVolatileInputs(unittest.TestCase):
    setUp=core.TestImport.setUp

    def repeat(self,source,number,samples,fail=False):
        self.source.write_bytes(source)
        raw=json.dumps([base64.b64encode(x).decode() for x in samples]).encode()
        proc=subprocess.run([*core.CHECK,"external-reads",self.source,str(number)],
                            input=raw,capture_output=True,timeout=60)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertEqual(proc.returncode,2 if fail else 0,proc.stderr[:160])
        self.assertNotIn(b"private-resource",proc.stdout+proc.stderr)
        if fail:
            self.assertFalse(proc.stdout)
            self.assertEqual(json.loads(proc.stderr)["calls"],0)
            return
        response=json.loads(proc.stdout)
        self.assertEqual(response["onOpen"],0)
        images=[]
        for value in response["images"]:
            with Image.open(BytesIO(base64.b64decode(value))) as im:
                images.append(im.convert("RGB").getpixel((60,45)))
        return response["calls"],images

    def test_reacquire_only_for_a_volatile_file(self):
        samples=list(map(external.encode,(external.BLUE,external.GREEN,external.BLUE)))
        for modern in (False,True):
            self.assertEqual(self.repeat(live(modern),4,samples),(3,[(0,0,255),(0,255,0),(0,0,255)]))
            for flag in (b"false",b"null"):
                self.assertEqual(self.repeat(live(modern,flag),4,samples),(1,[(0,0,255)]*3))

    def test_volatile_data_invalidates_wrapping_stream(self):
        samples=[zlib.compress(x).hex().encode()+b">" for x in (external.GREEN,external.BLUE)]
        for modern in (False,True):
            source=live(modern,nested=True)
            self.assertEqual(self.repeat(source,6,samples),(2,[(0,255,0),(0,0,255)]))
            for target in (4,5,7,9):
                self.repeat(source,target,samples,fail=True)
