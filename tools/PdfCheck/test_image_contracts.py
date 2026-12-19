"""Image contract at the encoded byte boundary, separate from the decoded grid."""
import base64
import unittest
import zlib

import test_pdf as core
import test_validation as checks
import test_pattern_transparency as tiles
from test_image_samples import image,hidden
from test_filter_validation import lzw


def inline(fields,raw,modern,separator=b" "):
    body=b"q 120 0 0 90 0 0 cm BI "+fields+b" ID"+separator+raw+b" EI Q"
    return checks.base(body,v20=modern)


class TestImageContracts(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate

    def test_limit_counts_encoded_inline_bytes_and_changes_severity(self):
        for modern in (False,True):
            for count,packed in ((4096,False),(4097,False),(16384,True)):
                raw=b"\x99"*count
                payload=zlib.compress(raw) if packed else raw
                fields=b"/W %d /H 1 /CS /G /BPC 8" % count
                if packed: fields+=b" /F /Fl"
                if modern: fields+=b" /L %d" % len(payload)
                doc=inline(fields,payload,modern=modern)
                over=len(payload)>4096
                self.validate(doc,*(["content.inline.extent"] if over and not modern else []))
                self.assertEqual("InlineExtent" in [v["Code"] for v in self.report["PortabilityAdvice"]],modern and over)
                self.assertEqual(self.render(doc),(153,)*3)

    def test_inline_missing_binary_separator_and_ascii_exemption(self):
        for modern in (False,True):
            def token(payload,filters=b"",sep=b""):
                fields=b"/W 1 /H 1 /BPC 8 /CS /G "+filters
                if modern: fields+=b" /L %d" % len(payload)
                return inline(fields,payload,separator=sep,modern=modern)
            # '/' ends the ID token even in the absence of the required
            # binary separator. In the ASCII85 case it starts a real tuple.
            self.validate(token(b"/"),"content.inline.separator")
            self.validate(token(b"/",sep=b" "))
            self.assertEqual(self.render(token(b"\n",sep=b"\r")),(10,)*3)
            n=next(n for n in range(256) if base64.a85encode(bytes([n])).startswith(b"/"))
            ascii85=base64.a85encode(bytes([n]))+b"~>"
            a=token(ascii85,b"/F /A85")
            self.validate(a)
            self.assertEqual(self.render(a),(n,)*3)

    def test_predictor_depth_is_checked_only_on_the_terminal_stage(self):
        for modern in (False,True):
            for name,compressed in [(b"/FlateDecode",zlib.compress(b"\x13")),
                                    (b"/LZWDecode",lzw([256,0x13,257]))]:
                raw=compressed.hex().encode()+b">"
                for predictor,match in ((b"/Columns 2 /BitsPerComponent 4",True),
                                        (b"/Columns 1 /BitsPerComponent 8",False),
                                        (b"/Columns 1",False)):
                    params=b"[null << /Predictor 2 "+predictor+b" >>]"
                    fields=b"/Filter [/ASCIIHexDecode "+name+b"] /DecodeParms "+params
                    sample=image(raw,width=2,depth=4,extra=fields)
                    expected=[] if match else ["image.predictorDepth"]
                    self.validate(hidden(modern,sample),*expected)
                    body=b"/W 2 /H 1 /BPC 4 /CS /G /L %d " % len(raw)+fields
                    self.validate(inline(body,raw,modern=modern),*expected)
            wrapped=image(zlib.compress(b"13>"),width=2,depth=4,
                          extra=b"/Filter [/FlateDecode /ASCIIHexDecode] /DecodeParms [<< /Predictor 2 >> null]")
            self.validate(hidden(modern,wrapped))

    def test_indirect_stencil_in_an_uncoloured_pattern_keeps_caller_paint(self):
        for modern in (False,True):
            mask=image(b"\0",space=b"",depth=None,extra=b"/ImageMask 7 0 R")
            pattern=tiles.tile(b"30 0 0 30 0 0 cm /Tile Do",b"/XObject << /Tile 6 0 R >>",True)
            data=tiles.pattern(b"/PC cs 1 0 0 /P scn"+tiles.AREA,pattern,tiles.STENCIL,
                               objects={6:mask,7:b"true"},modern=modern)
            self.validate(data)
            self.assertEqual(self.render(data),(255,0,0))
