"""Portable activation and command routing. No interpreter is loaded by PdfCheck."""
import unittest

import test_pdf as core
import test_media_resources as resources
from test_media_validation import media


def annotation(target=b"/TI 15 0 R", duplicate=False):
    action = (b"/A << /S /RichMediaExecute /TA 5 0 R " + target +
              b" /CMD << /Type /RichMediaCommand /C (mark) /A [(test) 2 true] >> >>")
    entries = {
        5: (b"<< /Type /Annot /Subtype /RichMedia /Rect [20 20 100 80] /RichMediaContent 6 0 R "
            b"/RichMediaSettings << /Activation << /Configuration 13 0 R >> >> /AP << /N 21 0 R >> " +
            action + b" >>"),
        13: b"<< /Subtype /3D /Instances [15 0 R " + (b"15" if duplicate else b"16") + b" 0 R] >>",
        14: b"<< /Subtype /3D /Instances [16 0 R] >>",
        15: b"<< /Subtype /3D /Asset 7 0 R >>",
        16: b"<< /Subtype /3D /Asset 9 0 R >>",
        17: b"<< /XN (Detail) >>",
        8: core.stream(b"a", b"/Type /EmbeddedFile /Subtype /model#2Fu3d"),
        10: core.stream(b"b", b"/Type /EmbeddedFile /Subtype /model#2Fu3d"),
    }
    return media(other=entries)


class TestScriptBindings(unittest.TestCase):
    setUp = core.TestImport.setUp
    command = resources.TestMediaResources.command

    def trace(self, data, *steps):
        report = self.command(data, "rich-media", "0", "record", *steps)
        return [entry["value"] for entry in report["log"][1:]]

    def test_isolated_command_binds_to_active_host_document_and_instance(self):
        rows = self.trace(annotation(), "command:0:self", "activate", "command:0:self",
                          "command:1:self", "command:0:other", "command:0:foreign",
                          "select:1", "command:0:self", "off", "command:0:self")
        self.assertEqual(rows, [False, None, True, False, False, False, None, False, None, False])

    def test_isolated_command_rejects_ambiguous_or_repeated_instances(self):
        self.assertEqual(self.trace(annotation(b""), "activate", "command:0:self",
                                    "select:1", "command:0:self"), [None, False, None, True])
        self.assertEqual(self.trace(annotation(duplicate=True), "activate", "command:0:self"),
                         [None, False])
