"""7.3.7 and 7.3.8.1. Exact limits are separate from file errors and portability advice."""
import json
import unittest
import zlib

import test_pdf as core
import test_validation as checks
import test_object_comparison as compare_tests
from test_stream_directory import directory
from test_annex_large import ensure_sparse


def chain(raw,count):
    for _ in range(count):
        raw=zlib.compress(raw)
    return raw


def filters(count):
    return b"/Filter [" + b"/FlateDecode "*count + b"]"


def compressed_index(modern,count):
    # Re-encode just the xref payload. Its start remains at the same address.
    original=directory(modern,addition=b" "+filters(count))
    main,stream=original.rsplit(b"\nstream\n",1)
    raw,tail=stream.split(b"\nendstream\n",1)
    compressed=chain(raw,count)
    before=b"/Length %d /Type /XRef" % len(raw)
    after=b"/Length %d /Type /XRef" % len(compressed)
    assert main.count(before)==1
    return main.replace(before,after)+b"\nstream\n"+compressed+b"\nendstream\n"+tail


def deep(depth):
    return b"<< /N "*depth + b"true" + b" >>"*depth


class TestSyntaxBudgets(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate
    compare = compare_tests.TestObjectComparison.compare

    def incomplete(self,data,reason,modern):
        self.source.write_bytes(data)
        proc=core.probe("validate",self.source,timeout=60)
        self.assertEqual(self.source.read_bytes(),data)
        report=json.loads(proc.stdout)
        issues=report["Issues"]
        self.assertEqual(proc.returncode,3,issues[:4])
        self.assertEqual(report["Outcome"],"Incomplete")
        self.assertFalse(report["Recovered"])
        self.assertFalse(report["Completed"])
        self.assertTrue(issues)
        self.assertEqual({(i["Code"],i["Severity"],i["Clause"]) for i in issues},
                         {("ProcessingLimit","Limitation","6.3" if modern else "2.2")})
        self.assertIn(reason,issues[0]["Message"])

    def test_dictionary_budget_exact_count_and_duplicate_control(self):
        # The null pairs matter even though their semantic values disappear.
        prefix=b"<< "+b"".join(b"/k%d null " % i for i in range(65535))
        for modern in (False,True):
            def obj(last):
                return checks.base(extra={5:prefix+last+b" >>"},v20=modern)
            self.validate(obj(b"/final true"))
            self.validate(obj(b"/k0 true"),"DuplicateKey")
            self.incomplete(obj(b"/final true /oneMore null"),"dictionary entry limit",modern)

    def test_dictionary_budget_trailer_pair_limit(self):
        for modern in (False,True):
            # Size and Root, plus ID in PDF 2.0. All the remaining entries
            # have null values and are ignored after syntactic processing.
            extra=b"".join(b"/k%d null " % i for i in range(65536-2-int(modern)))
            source=checks.base(v20=modern)
            def padded(more):
                return source.replace(b"/Size 5 ",b"/Size 5 "+extra+more)
            self.validate(padded(b""))
            self.assertFalse(self.report["Recovered"])
            self.incomplete(padded(b"/extra null "),"dictionary entry limit",modern)

    def test_dictionary_budget_nested_and_compressed(self):
        for modern in (False,True):
            def files(n):
                yield checks.base(extra={5:deep(n)},v20=modern)
                stream=core.stream(b"6 0 "+deep(n),b"/Type /ObjStm /N 1 /First 4")
                yield directory(modern,{5:stream},{6:(5,0)})
            for data in files(64):
                self.validate(data)
                self.assertFalse(self.report["Recovered"])
            for data in files(65):
                self.incomplete(data,"nesting limit",modern)

    def test_dictionary_budget_index_and_real_damage(self):
        for modern in (False,True):
            # The trailer or cross-reference stream dictionary is the first
            # level. A read limit cannot justify reconstructing an index.
            def files(n):
                value=b"/Internal "+deep(n)
                yield checks.base(v20=modern).replace(b"/Size 5 ",b"/Size 5 "+value+b" ")
                yield directory(modern,addition=b" "+value)
            for data in files(63):
                self.validate(data)
                self.assertFalse(self.report["Recovered"])
            for data in files(64):
                self.incomplete(data,"nesting limit",modern)
            damaged=checks.base(v20=modern).split(b"xref")[0]
            self.validate(damaged,"RecoveredIndex")
            self.assertTrue(self.report["Recovered"])
            self.validate(directory(modern,over={3:(1,999999)}),"RecoveredIndex")
            self.assertTrue(self.report["Recovered"])

    def test_stream_budget_filter_chain_limit_and_bad_bytes(self):
        for modern in (False,True):
            def raw(n,payload):
                return checks.base(extra={5:core.stream(payload,filters(n))},v20=modern)
            self.validate(raw(16,chain(b"A\0B",16)))
            self.validate(compressed_index(modern,16))
            self.incomplete(raw(17,chain(b"A\0B",17)),"filter chain limit",modern)
            self.incomplete(compressed_index(modern,17),"filter chain limit",modern)
            self.validate(raw(1,b"bad"),"FlateData")

    def test_stream_budget_strings_and_binary_are_distinct(self):
        payload=b"A"*(1 << 20)+b"\0Z"
        body=bytes(range(256))*8192+b"endstream\r\nendobj\n\0"
        for modern in (False,True):
            first=checks.base(extra={5:b"("+payload+b")",6:core.stream(body)},v20=modern)
            second=checks.base(extra={5:b"<"+payload.hex().encode()+b">",
                              6:core.stream(zlib.compress(body),b"/Filter /FlateDecode")},v20=modern)
            self.validate(first)
            self.assertNotIn("LongContentString",{i["Code"] for i in self.report["PortabilityAdvice"]})
            self.validate(second)
            equal=self.compare(first,second,[[5,5],[6,6],[5,6]])
            self.assertEqual([row["Equal"] for row in equal],[True,False,False])
            self.assertTrue(equal[1]["StreamDataEqual"])

    def test_stream_budget_large_seekable_input(self):
        # Above the file byte ceiling the loader must decline before scanning
        # through a string or a stream, even if the filename suggests a PDF.
        size=(256 << 20)+1
        for modern in (False,True):
            for value in (b"(",b"<< /Length 268435457 >>\nstream\n"):
                head,positions=core.objects({1:core.CATALOG,2:core.PAGES,3:core.PAGE,4:core.stream(core.RED)})
                if modern:
                    head=head.replace(b"%PDF-1.7",b"%PDF-2.0",1)
                positions[5]=len(head)
                head+=b"5 0 obj\n"+value
                tail=b")\nendobj\n" if value==b"(" else b"\nendstream\nendobj\n"
                at=len(head)+size+len(tail)
                tail+=b"xref\n0 6\n0000000000 65535 f \n"
                tail+=b"".join(b"%010d 00000 n \n" % positions[n] for n in range(1,6))
                ids=b" /ID [<"+b"01"*16+b"><"+b"01"*16+b">]" if modern else b""
                tail+=b"trailer\n<< /Size 6 /Root 1 0 R"+ids+b" >>\nstartxref\n%d\n%%%%EOF\n" % at
                with self.source.open("wb") as target:
                    ensure_sparse(target)
                    target.write(head)
                    target.seek(size,1)
                    target.write(tail)
                result=core.probe("validate",self.source,timeout=40)
                self.assertEqual(result.returncode,3,result.stderr[:249])
                report=json.loads(result.stdout)
                self.assertEqual((report["ObjectsExamined"],report["Recovered"],report["Outcome"]),(0,False,"Incomplete"))
                self.assertEqual([i["Code"] for i in report["Issues"]],["ProcessingLimit"])
                self.assertEqual(self.source.stat().st_size,len(head)+size+len(tail))
