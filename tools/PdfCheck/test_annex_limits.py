"""Annex C. Physical size, decimal table addresses and wider stream offsets."""
import json
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
from test_stream_directory import directory
from test_annex_large import ensure_sparse


class TestAnnexFileLimits(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def test_seekable_length_is_a_processing_limit(self):
        # A hole in an unused stream produces an ordinary table-based file
        # only slightly above the whole-document input budget. Neither the
        # generator nor the reader needs to allocate the stream in memory.
        size = 256 * 1024 * 1024
        head, offsets = core.objects({1:core.CATALOG, 2:core.PAGES, 3:doc.page(b"/Resources << >>"),
                                      4:core.stream(core.RED)})
        offsets[5] = len(head)
        head += b"5 0 obj\n<< /Length %d >>\nstream\n" % size
        tail = b"\nendstream\nendobj\n"
        start = len(head) + size + len(tail)
        tail += b"xref\n0 6\n0000000000 65535 f \n"
        tail += b"".join(b"%010d 00000 n \n" % offsets[i] for i in range(1,6))
        tail += b"trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % start
        with self.source.open("wb") as file:
            ensure_sparse(file)
            file.write(head)
            file.seek(size,1)
            file.write(tail)
        self.assertLess(self.source.stat().st_size, 10**10)
        result = core.probe("validate", self.source, timeout=30)
        self.assertEqual(result.returncode,3,result.stderr[:200])
        report = json.loads(result.stdout)
        self.assertEqual(report["Outcome"], "Incomplete")
        self.assertEqual(report["ObjectsExamined"],0)
        self.assertEqual([(i["Code"],i["Severity"]) for i in report["Issues"]],
                         [("ProcessingLimit","Limitation")])
        self.assertEqual(self.source.stat().st_size,len(head)+size+len(tail))

    def test_table_and_stream_offsets_are_not_interchangeable(self):
        for modern in (False,True):
            source = checks.base(v20=modern)
            offset = source.index(b"3 0 obj\n")
            row = b"%010d 00000 n \n" % offset
            self.assertEqual(source.count(row),1)
            self.validate(source)
            for outside in (10**10-1,10**10):
                broken = source.replace(row, b"%010d 00000 n \n" % outside)
                self.validate(broken,"RecoveredIndex")
                self.assertTrue(self.report["Recovered"])
            # An eight-byte stream field can carry ten billion, although
            # such an offset cannot point into our small fixture.
            self.validate(directory(modern,widths=(1,8,2)))
            self.validate(directory(modern,widths=(1,8,2),over={3:(1,10**10-offset)}),"RecoveredIndex")
