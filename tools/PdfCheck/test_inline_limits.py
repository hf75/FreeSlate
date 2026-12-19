"""ISO 32000 §8.9.7 inline dictionaries and unambiguous end-of-data detection."""
import unittest
import zlib
import test_pdf as core
import test_content_validation as validation
from test_filter_validation import lzw
import test_document as doc


def inline(fields, raw, *, separator=b" ", page=b"", modern=True):
    program = b"q 120 0 0 90 0 0 cm BI " + fields + b" ID" + separator + raw + b" EI Q"
    data = core.pdf(program, {3: doc.page(page)})
    return data.replace(b"%PDF-1.7", b"%PDF-2.0", 1) if modern else data


class InlineImages(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    report = validation.TestContentValidation.report
    issues = validation.TestContentValidation.issues

    def test_inline_short_spelling_precedence_and_unknown_keys(self):
        for short_first in (True, False):
            brief = b"/W 1 /H 1 /CS /RGB /BPC 8 /F /AHx"
            long = b"/Width 3 /Height 2 /ColorSpace /G /BitsPerComponent 1 /Filter /FlateDecode"
            names = (brief, long) if short_first else (long, brief)
            data = inline(b" ".join(names) + b" /L 7 /Mask [0 0 0 0 255 255] /Alternates []", b"0000ff>")
            self.assertEqual(self.render(data), (0, 0, 255))
            self.assertEqual(self.issues(data), [])

    def test_inline_device_names_are_not_aliases(self):
        for name in (b"G", b"DeviceGray"):
            data = inline(b"/W 1 /H 1 /BPC 8 /CS /" + name, b"\x7f",
                          page=b"/Resources << /ColorSpace << /" + name + b" /DeviceRGB >> >>")
            self.assertEqual(self.render(data), (127, 127, 127))

    def test_inline_binary_whitespace_and_ascii_length(self):
        data = inline(b"/W 1 /H 1 /BPC 8 /CS /G", b"\x0a", separator=b"\r")
        self.assertEqual(self.render(data), (10, 10, 10))
        flate = inline(b"/W 1 /H 1 /BPC 8 /CS /G /F /Fl", zlib.compress(b"\x7f"), separator=b"\r\n")
        self.assertEqual(self.render(flate), (127, 127, 127))
        data = inline(b"/W 1 /H 1 /BPC 8 /CS /G /F /AHx /L 3", b"7f>", separator=b" \t\r\n ")
        self.assertEqual(self.issues(data), [])
        self.assertEqual(self.render(data), (127, 127, 127))

    def test_inline_lzw_embedded_ei_code_width_and_clear(self):
        # Six complete nine-bit codes precede four literals whose packed
        # representation contains a whitespace-delimited EI at byte seven.
        start = [256] + [120] * 5 + [16, 69, 146, 128]
        for early in (0, 1):
            raw = lzw(start + [255] * 2100 + [256] + [255] * 500 + [257], early)
            self.assertIn(b" EI ", raw)
            fields = b"/W 2609 /H 1 /BPC 8 /CS /G /F [/LZW] /DP [<< /EarlyChange %d >>]" % early
            data = inline(fields + b" /L %d" % len(raw), raw)
            self.assertEqual(self.issues(data), [])
            self.assertIn("inline.missingLength", self.issues(inline(fields,raw)))
            self.assertEqual(self.render(data), (255, 255, 255))
            stale = inline(fields + b" /L 2", raw)
            self.assertIn("inline.length", self.issues(stale))
            self.assertEqual(self.render(stale), (255, 255, 255))
            self.assertEqual(self.issues(inline(fields + b" /Length 2", raw, modern=False)), [])

    def test_inline_forbidden_filters_and_parameters(self):
        base = b"/W 1 /H 1 /CS /G /BPC 8 "
        for suffix, code in [(b"/F /JPXDecode /L 1", "inline.jpx"),
                             (b"/I 1", "inline.flags"), (b"/Intent true", "inline.intent"),
                             (b"/CS [/CalGray << /WhitePoint [1 1 1] >>]", "inline.colorArray")]:
            self.assertIn(code, self.issues(inline(base + suffix, b"\x02")))
        indexed = inline(b"/W 1 /H 1 /BPC 8 /L 1 /CS [/I /RGB 1 <ffffff0000ff>]", b"\x01")
        self.assertEqual(self.issues(indexed), [])
        self.assertEqual(self.render(indexed), (0, 0, 255))
