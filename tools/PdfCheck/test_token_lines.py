"""ISO 32000-1, 7.2.2 and ISO 32000-2, 7.2.3 applied by token role."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_file_syntax import IDS, appendix


def layout(modern, eol, *, before=None, after=None, stream=None):
    """Build addresses after the actual line endings have been chosen."""
    ident = b" " + IDS if modern else b""
    body = bytearray((b"%PDF-2.0" if modern else b"%PDF-1.7") + eol + b"%\xff\xfe\xfd\xfc" + eol)
    content = b"q" + eol + b"% xref startxref %%EOF" + eol + b"Q"
    boundary = (b"\n" if eol == b"\r" else eol) if stream is None else stream
    stored = (b"<< /Length %d >>" % len(content) + eol + b"stream" + boundary + content +
              eol + b"endstream")
    rows = []
    for number, item in enumerate([core.CATALOG, core.PAGES, doc.page(b"/Resources << >>"), stored], 1):
        rows.append(len(body))
        body += b"%d 0 obj" % number + eol + item + eol + b"endobj"
        body += before if number == 4 and before is not None else eol
    xref = len(body)
    body += b"xref" + (after if after is not None else eol) + b"0 5" + eol
    row_end = eol.rjust(2)
    body += b"0000000000 65535 f" + row_end
    for start in rows:
        body += b"%010d 00000 n" % start + row_end
    body += eol.join([b"trailer", b"<< /Size 5 /Root 1 0 R" + ident + b" >>", b"startxref",
                      str(xref).encode("ascii"), b"%%EOF", b""])
    return bytes(body)


class TestTokenLines(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def test_role_specific_line_endings_across_file_sections(self):
        for modern in (False, True):
            for eol in (b"\r", b"\n", b"\r\n"):
                with self.subTest(modern=modern, eol=eol):
                    source = layout(modern, eol)
                    self.validate(source)
                    self.assertFalse(self.report["Recovered"])
                    self.assertEqual(self.report["ObjectsExamined"], 4)
                    # A stream delimiter requires LF or CRLF even in a CR-only file.
                    self.validate(layout(modern, eol, stream=b"\r"), "StreamEol")
                    self.validate(source.replace(b"startxref"+eol, b"startxref ", 1), "StartXrefLines")

    def test_xref_cannot_share_a_line_with_an_object(self):
        for modern in (False, True):
            for separator in (b" ", b"\t", b" \x00\x0c "):
                source = layout(modern, b"\n", before=separator)
                issue = self.validate(source, "XrefLine")["XrefLine"]
                self.assertEqual(issue["ByteOffset"], source.index(b"xref\n0 5"))
                self.assertFalse(self.report["Recovered"])
                self.validate(layout(modern, b"\n", after=separator), "XrefLine")
            for before in (b" \r\n", b"\n\t", b"\r% endobj xref\r\n", b"\r  "):
                self.validate(layout(modern, b"\n", before=before))

    def test_each_revision_has_its_own_xref_line(self):
        for modern in (False, True):
            previous = layout(modern, b"\n")
            items = [(5, b"<< /Example 1 >>")]
            updated = appendix(previous, items)
            self.validate(updated)
            for section in (b"0 5", b"5 1"):
                broken = updated.replace(b"endobj\nxref\n"+section, b"endobj xref\n"+section, 1)
                self.assertNotEqual(broken, updated)
                issue = self.validate(broken, "XrefLine")["XrefLine"]
                self.assertEqual(issue["ByteOffset"], broken.index(b"xref\n"+section))
                self.assertEqual(self.report["RevisionCount"], 2)
                self.assertFalse(self.report["Recovered"])
