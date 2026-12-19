"""7.3.8 and 7.4.1. Physical byte counts, binary boundaries and ordered pipelines."""
import unittest
import zlib

import test_pdf as core
import test_validation as checks
import test_external_streams as remote
import test_object_comparison as compare_tests


def chain(raw):
    return zlib.compress(zlib.compress(raw).hex().encode()+b">")


class TestStreamEnvelope(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate
    compare = compare_tests.TestObjectComparison.compare
    invoke = remote.TestExternalStreams.invoke

    def test_scattered_duplicate_filters_still_decode_in_order(self):
        for modern in (False,True):
            source = checks.base(extra={4:core.stream(chain(core.RED),
                    b"/Filter [5 0 R /ASCIIHexDecode /FlateDecode] /DL 0 "
                    b"/DecodeParms [null null << /Predictor 1 >>]"),5:b"/FlateDecode"},v20=modern)
            self.validate(source)
            self.assertEqual(self.render(source),(255,0,0))
            notes = {note["Code"]:note for note in self.report["PortabilityAdvice"]}
            self.assertEqual("RepeatedFilter" in notes,modern)
            if modern:
                warning = notes["RepeatedFilter"]
                self.assertEqual((warning["Clause"],warning["ObjectNumber"]),("7.3.8.2",4))
            distinct = checks.base(extra={4:core.stream(zlib.compress(core.RED).hex().encode()+b">",
                              b"/Filter [/ASCIIHexDecode /FlateDecode]")},v20=modern)
            self.validate(distinct)
            self.assertFalse(any(i["Code"]=="RepeatedFilter" for i in self.report["PortabilityAdvice"]))

    def test_physical_length_counts_ignored_external_placeholder(self):
        local = b"\xff\nendstream\nendobj\n% unused"
        supplied = (4,0,remote.encode(remote.BLUE))
        for modern in (False,True):
            source = remote.outside(modern,local=local)
            self.assertFalse(self.invoke(source,supplied))
            self.assertEqual(self.invoke(source,supplied,render=True),(0,0,255))
            bad = source.replace(b"/Length %d " % len(local),b"/Length %d " % len(supplied[2]))
            self.assertNotEqual(bad,source)
            self.assertIn("StreamLength",self.invoke(bad,supplied,code=1))

    def test_stream_dictionary_and_data_are_not_direct_values(self):
        for modern in (False,True):
            self.validate(checks.base(extra={5:b"<< /S 6 0 R >>",6:core.stream(b"")},v20=modern))
            self.validate(checks.base(extra={5:b"<< /S "+core.stream(b"x")+b" >>"},v20=modern),"DictionaryKey")
            # A reference to a dictionary cannot stand in for the required
            # direct stream dictionary in the object definition.
            data = checks.base(extra={5:b"6 0 R\nstream\nx\nendstream",6:b"<< /Length 1 >>"},v20=modern)
            self.validate(data,"MissingEndObject")

    def test_binary_streams_preserve_leading_and_trailing_eols(self):
        data = bytes(range(256))
        for modern in (False,True):
            def stream(payload,opening,closing):
                return b"<< /Length %d >>\nstream" % len(payload)+opening+payload+closing+b"endstream"
            values = [b"\n"+data+b"\r",b"\r\n"+data+b"\r\n",b"\0\n"+data+b"\n",b""]
            left = checks.base(extra={i:stream(raw,b"\r\n",b"\r") for i,raw in enumerate(values,5)},v20=modern)
            right = checks.base(extra={i:stream(raw,b"\n",b"\r\n") for i,raw in enumerate(values,5)},v20=modern)
            self.validate(left)
            self.validate(right)
            self.assertTrue(all(x["Equal"] for x in self.compare(left,right,[[i,i] for i in range(5,9)])))
            self.validate(checks.base(extra={5:stream(b"x",b"\r",b"\n")},v20=modern),"StreamEol")
            self.validate(checks.base(extra={5:stream(b"x",b"\n",b"\n\n")},v20=modern),"StreamBoundary")

    def test_external_pipeline_advice_is_per_array(self):
        for modern in (False,True):
            source = remote.outside(modern,b"/Filter /FlateDecode",
                                   attrs=b"/FFilter [/FlateDecode /ASCIIHexDecode /FlateDecode]")
            self.assertFalse(self.invoke(source,(4,0,chain(remote.BLUE))))
            self.assertEqual(self.invoke(source,(4,0,chain(remote.BLUE)),render=True),(0,0,255))
            self.assertEqual("RepeatedFilter" in {i["Code"] for i in self.last["PortabilityAdvice"]},modern)
            separate = remote.outside(modern,b"/Filter /FlateDecode",attrs=b"/FFilter /FlateDecode")
            self.assertFalse(self.invoke(separate,(4,0,zlib.compress(remote.BLUE))))
            self.assertNotIn("RepeatedFilter",{i["Code"] for i in self.last["PortabilityAdvice"]})

    def test_handler_private_names_and_single_stream_decryption(self):
        import json
        import os
        import subprocess
        import test_security_iso as auth
        for modern in (False,True):
            for name in (b"XXExample",b"pdfa_Example",b"PrivateUnregistered"):
                entries = (b"/Filter /Crypt /DecodeParms << /Name /StdCF /Type /CryptFilterDecodeParms /"+
                           name+b" /NeverPublishThisValue >>")
                if modern:
                    settings,key = auth.standard("reader",fields=b"/StmF /Identity /StrF /Identity")
                    data = auth.secure(auth.aes_stream(key,core.RED),{5:settings},entries)
                else:
                    data = auth.legacy(b"reader",b"owner",entries)
                self.assertEqual(self.render(data,password="reader"),(255,0,0))
                self.source.write_bytes(data)
                job = subprocess.run([*core.CHECK,"validate",self.source],capture_output=True,timeout=30,
                                     env=dict(os.environ,FREESLATE_PDF_PASSWORD="reader"))
                self.assertEqual(job.returncode,0,job.stdout[:600])
                issues = json.loads(job.stdout)["PortabilityAdvice"]
                codes = {i["Code"] for i in issues}
                self.assertEqual("CryptPrivateNameUnverified" in codes,name==b"PrivateUnregistered")
                self.assertNotIn(b"NeverPublishThisValue",job.stdout)
                self.assertNotIn(b"PrivateUnregistered",job.stdout)
