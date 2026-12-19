"""Annex C. Measure a physical file length without loading a sparse body."""
import json
import os
import struct
import unittest

import test_pdf as core
import test_document as doc


def ensure_sparse(file):
    if os.name == "nt":
        # Set the sparse flag before the large seek. Bail out on any file
        # system without sparse allocation instead of writing ten GB of zeros.
        import ctypes
        import msvcrt
        from ctypes import wintypes
        mark = ctypes.WinDLL("kernel32", use_last_error=True).DeviceIoControl
        mark.argtypes = [wintypes.HANDLE, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD,
                         ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(wintypes.DWORD), ctypes.c_void_p]
        mark.restype = wintypes.BOOL
        returned = wintypes.DWORD()
        if not mark(msvcrt.get_osfhandle(file.fileno()), 0x900C4, None, 0,
                    None, 0, ctypes.byref(returned), None):
            raise unittest.SkipTest("The test volume does not support sparse files.")
    else:
        # Probe the same volume with a small hole before using a larger one.
        file.seek(256 * 1024)
        file.write(b"\0")
        file.flush()
        if getattr(os.fstat(file.fileno()), "st_blocks", 512) * 512 >= 256 * 1024:
            raise unittest.SkipTest("The test volume does not support sparse files.")
        file.seek(0)
        file.truncate()


def sparse_fixture(path, size, modern=False, upgrade=False, index_stream=False, incomplete=False):
    catalog = doc.catalog(b"/Version /2.0" if upgrade else b"")
    head, offsets = core.objects({1: catalog, 2: core.PAGES, 3: doc.page(b"/Resources << >>"),
                                  4: core.stream(core.RED)})
    if modern:
        head = head.replace(b"%PDF-1.7", b"%PDF-2.0", 1)

    def index(at):
        if index_stream:
            values = [(0, 0, 65535)] + [(1, offsets[i], 0) for i in range(1, 5)] + [(1, at, 0)]
            body = b"".join(struct.pack(">BQH", *row) for row in values)
            keys = b"/Type /XRef /Size 6 /Root 1 0 R /W [1 8 2]"
            rows = b"5 0 obj\n" + core.stream(body, keys) + b"\nendobj\n"
        else:
            rows = b"xref\n0 1\n0000000000 65535 f \n1 4\n"
            rows += b"".join(b"%010d 00000 n \n" % offsets[i] for i in range(1, 5))
            rows += b"trailer\n<< /Size 5 /Root " + (b"99" if incomplete else b"1") + b" 0 R >>\n"
        return rows + b"startxref\n%d\n%%%%EOF\n" % at

    start = size - len(index(size))
    start = size - len(index(start))
    with path.open("wb") as file:
        ensure_sparse(file)
        file.write(head)
        file.seek(start)
        file.write(index(start))
    if path.stat().st_size != size:
        raise AssertionError("Unexpected sparse layout")


class TestAnnexLargeFile(unittest.TestCase):
    setUp = core.TestImport.setUp

    def inspect(self, size, *, violation=False, advice=False, **fixture):
        sparse_fixture(self.source, size, **fixture)
        result = core.probe("validate", self.source, timeout=30)
        self.assertEqual(self.source.stat().st_size, size)
        self.assertEqual(result.returncode, 1 if violation else 3, result.stderr[:200])
        report = json.loads(result.stdout)
        self.assertFalse(report["Completed"])
        self.assertEqual(report["ObjectsExamined"], 0)
        self.assertEqual(report["PagesExamined"], 0)
        findings = [(i["Code"], i["Severity"]) for i in report["Issues"]]
        self.assertIn(("ProcessingLimit", "Limitation"), findings)
        self.assertEqual(len(findings), 2 if violation else 1)
        if violation:
            self.assertIn(("ClassicTableSize", "Error"), findings)
        self.assertEqual([i["Code"] for i in report["PortabilityAdvice"]],
                         ["ClassicTableSize"] if advice else [])
        return report

    def test_classic_table_size_limit_at_ten_billion(self):
        self.inspect(10**10)
        for size in (10**10 + 1, 10**10 + 65536):
            report = self.inspect(size, violation=True)
            self.assertEqual(report["EffectiveVersion"], "1.7")
            error, = [i for i in report["Issues"] if i["Severity"] == "Error"]
            self.assertEqual(error["Clause"], "C.2")

    def test_classic_table_limit_effective_edition_and_stream_exception(self):
        for options in (dict(modern=True), dict(upgrade=True)):
            report = self.inspect(10**10 + 1, advice=True, **options)
            self.assertEqual(report["EffectiveVersion"], "2.0")
            self.assertEqual(report["PortabilityAdvice"][0]["Clause"], "C.4")
        # A missing catalog prevents the preflight from ruling out a version
        # upgrade. Cross-reference streams have no ten-digit offset ceiling.
        uncertain = self.inspect(10**10 + 1, incomplete=True, advice=True)
        self.assertIsNone(uncertain["EffectiveVersion"])
        for modern in (False, True):
            self.inspect(10**10 + 65536, index_stream=True, modern=modern)
