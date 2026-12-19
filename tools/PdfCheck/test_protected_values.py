"""Table 20 and AES stream/byte-string coverage, synthetic documents only."""
import hashlib
import json
import os
import re
import subprocess
import unittest
from unittest.mock import patch
import zlib

import pymupdf as mu
import test_incremental_copy as copies
import test_pdf as core
import test_security_iso as std
from test_note_revision import note


class TestProtectedValues(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    amend=copies.TestIncrementalCopy.amend
    read=copies.TestIncrementalCopy.read
    validate=copies.TestIncrementalCopy.validate

    def inspect(self,data):
        self.source.write_bytes(data)
        raw=subprocess.check_output([*core.CHECK,"inspect",self.source],timeout=45,
                                    env=dict(os.environ,FREESLATE_PDF_PASSWORD="reader"))
        return json.loads(raw)

    def test_aes_cbc_block_boundaries_for_new_strings(self):
        lengths=(0,1,7,14,15,16,17,30,31,32,33,63,64,65,127,128)
        for modern in (False,True):
            if modern:
                cfg,key=std.standard("reader")
                data=std.secure(std.aes_stream(key,core.RED),{5:cfg})
            else:
                data=std.legacy(b"reader",b"owner")
            body=self.amend(data,dict(Notes=[note(str(n),Subject="A"*n) for n in lengths]),password="reader")
            reader=self.read(body,"reader")
            ivs=set()
            refs=reader.pages[0]["/Annots"]
            self.assertEqual(len(refs),len(lengths))
            for n,ref in zip(lengths,refs):
                offset=reader.xref[0][ref.idnum]
                raw=body[offset:].split(b"endobj",1)[0]
                encrypted=bytes.fromhex(re.search(rb"/Subj\s*<([A-F0-9]+)>",raw)[1].decode())
                self.assertEqual(len(encrypted),16+16*(1+n//16),n)
                self.assertNotIn(encrypted[:16],ivs)
                ivs.add(encrypted[:16])
                self.assertEqual(ref.get_object()["/Subj"].original_bytes,b"A"*n)
            with mu.open(stream=body,filetype="pdf") as out:
                self.assertTrue(out.authenticate("reader"))
                self.assertEqual([a.info["subject"] for a in out[0].annots()],["A"*n for n in lengths])

    def test_encrypted_flate_aligned_and_empty_streams(self):
        for modern in (False,True):
            for count in (0,15,16,17):
                original=core.RED
                suffix=b" "*((count-len(original))%16)
                content=original+suffix if count else b""
                for compressed in (True,False):
                    payload=zlib.compress(content) if compressed else content
                    filters=b"/Filter /FlateDecode" if compressed else b""
                    if modern:
                        d,key=std.standard("reader")
                        source=std.secure(std.aes_stream(key,payload),{5:d},filters)
                    else:
                        with patch.object(core,"RED",payload):
                            source=std.legacy(b"reader",b"owner",filters)
                    reported=self.validate(source,"reader")
                    self.assertEqual(reported["Issues"],[])
                    self.assertEqual(self.render(source,password="reader"),(255,0,0) if count else (255,255,255))
                    self.assertEqual(self.read(source,"reader").pages[0].get_contents().get_data(),content)
                    stream=source.split(b"\n4 0 obj\n")[1].split(b"\nstream\n")[0]
                    self.assertEqual(int(re.search(rb"/Length (\d+)",stream)[1]),16+16*(1+len(payload)//16))

    def test_literal_and_hex_strings_are_parsed_before_decryption(self):
        cfg,key=std.standard("reader")
        title=b"\\(Page 1) [100%]"
        cipher=std.aes_stream(key,title)
        octal=b"".join(b"\\%03o"%b for b in cipher)
        for value in (std.string(cipher),b"("+octal+b")",b"("+octal[:8]+b"\\\r\n"+octal[8:]+b")"):
            raw=std.secure(std.aes_stream(key,core.RED),{5:cfg,6:b"<< /Title "+value+b" >>"})
            data=raw.replace(b"/Encrypt 5 0 R",b"/Info 6 0 R /Encrypt 5 0 R")
            self.assertEqual(self.inspect(data)["Title"],title.decode())

    def test_default_embedded_file_protection_and_explicit_override(self):
        for entry,clear in ((b"",False),(b"/EFF null",False),(b"/EFF /StdCF",False),(b"/EFF /Identity",True)):
            d,key=std.standard("reader",fields=b"/StmF /StdCF /StrF /Identity "+entry)
            for explicit in (False,True):
                attachment=b"payload contents"
                attrs=b"/Type /EmbeddedFile"
                if explicit:attrs+=b" /Filter /Crypt /DecodeParms << /Name /Identity >>"
                extra={1:core.CATALOG[:-2]+b"/Names << /EmbeddedFiles << /Names [(sample.txt) 6 0 R] >> >> >>",
                       5:d,6:b"<< /Type /Filespec /F (sample.txt) /EF << /F 7 0 R >> >>",
                       7:core.stream(attachment if explicit or clear else std.aes_stream(key,attachment),attrs)}
                data=std.secure(std.aes_stream(key,core.RED),extra)
                self.assertEqual(self.inspect(data)["Attachments"][0]["Hash"],hashlib.sha256(attachment).hexdigest().upper())
