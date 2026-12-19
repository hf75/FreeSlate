"""ISO 32000-2 §3.15. An explicit preflight must finish before the host receives a document."""
import os
import unittest
from unittest import mock

import test_cid_maps as cid
import test_deprecation_policy as legacy
import test_deprecation_profile as policies
import test_fonts as fonts
import test_output_security as output
import test_pdf as core
import test_recipient_output as recipients
from test_collection import flat
from test_editions import example
from test_external_streams import outside
from test_path_semantics import state
from test_revisions import update
from test_standard_types import paired

OBSOLETE = b"1 0 0 rg 0 0 120 90 re F"
IDENTIFIER = b"<00112233445566778899aabbccddeeff>"
TRAILER = b"/Root 1 0 R /ID [" + IDENTIFIER + b"<10112233445566778899aabbccddeeff>]"
EXTENSION = (b"/Extensions << /JxA1 << /BaseVersion /2.0 /ExtensionLevel 1 "
             b"/URL (https://example.invalid/local) >> >>")


class TestDeprecationPreflight(unittest.TestCase):
    setUp = core.TestImport.setUp
    request = policies.TestDeprecationProfile.request
    compare = legacy.TestDeprecationPolicy.compare
    write = output.TestProtectedOutput.write
    write_recipients = recipients.TestRecipientOutput.write
    credentials = recipients.TestRecipientOutput.credentials

    def accepted(self, raw, mode="strict"):
        result = self.request(raw, mode)
        self.assertEqual(result["ordinary"]["status"], "read", result)
        self.assertEqual(result["ordinary"], result["strict"])
        return result["strict"]

    def denied(self, raw, mode="strict", child=False, retired=True):
        result = self.request(raw, mode)
        self.assertEqual(result["ordinary"]["status"], "read", result)
        blocked = result["strict"]
        self.assertEqual((blocked["status"], blocked["opened"], blocked["retired"]),
                         ("InvalidDataException", child, retired), result)
        self.assertEqual(blocked["calls"], 0)

    def test_strict_deprecation_graph_content_and_semantics(self):
        for version in (b"1.7", b"2.0"):
            for raw in (example(version, b"/MarkInfo << /Suspects false >>"),
                        example(version, page=b"/Resources << /ProcSet [/PDF] >>"),
                        example(version, content=OBSOLETE),
                        legacy.legacy(version),
                        paired(version == b"2.0", b"Link", b"Link")):
                if version == b"2.0":
                    self.denied(raw)
                else:
                    self.accepted(raw)
        dormant = core.stream(OBSOLETE, b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources << >>")
        self.denied(example(b"2.0", page=b"/Resources << /XObject << /Dormant 5 0 R >> >>", extra={5: dormant}))
        self.denied(example(b"1.7", b"/Version /2.0 /NeedsRendering false"), "strict-file")
        self.accepted(example(b"2.0", b"/XXData << /ProcSet [/PDF] /Suspects true /NeedsRendering false >>"),
                      "strict-file")
        cancelled = self.request(example(b"2.0"), "strict-cancel")["strict"]
        self.assertEqual((cancelled["status"], cancelled["Position"], cancelled["opened"]),
                         ("OperationCanceledException", 0, False))

    def test_strict_deprecation_completion_and_waiver(self):
        raw = example(b"2.0", EXTENSION)
        self.denied(raw, retired=False)
        ordinary, strict = self.compare(raw, "copy")
        self.assertEqual(ordinary["status"], "written", ordinary)
        self.assertEqual((strict["status"], strict["Length"]), ("InvalidDataException", 0))
        self.assertIn("UnverifiedExtension", strict["Message"])
        self.assertEqual(self.request(raw, "output")["strict"]["Length"], 0)
        self.denied(example(b"2.0", page=b"/Resources 17"), retired=False)
        repaired = example(b"2.0")
        repaired = repaired[:repaired.rindex(b"startxref")] + b"startxref\n0\n%%EOF\n"
        self.denied(repaired, retired=False)
        for raw in (example(b"2.1"), example(b"1.7", b"/Version /2.1")):
            refusal = self.request(raw, "strict")["strict"]
            self.assertEqual((refusal["status"], refusal["opened"]), ("NotSupportedException", False))

    def test_strict_deprecation_supplied_programs_and_callbacks(self):
        source = outside(True, attrs=b"")
        self.denied(source, retired=False)
        fixed = self.accepted(source, "strict-fixed")
        self.assertEqual([fixed["pixels"][c] for c in ("Red", "Green", "Blue")], [0, 255, 0])
        self.denied(source, "strict-program")
        for mode in ("strict-volatile", "strict-write"):
            result = self.request(source, mode)
            self.assertGreater(result["ordinary"]["calls"], 0)
            refusal = result["strict"]
            self.assertEqual((refusal["status"], refusal["calls"], refusal["Length"]),
                             ("NotSupportedException", 0, 0))
            if mode == "strict-volatile":
                self.assertEqual(refusal["Position"], 0)
        self.accepted(outside(False, attrs=b""), "strict-program")

    def test_strict_deprecation_nested_editions_and_updates(self):
        member = example(b"2.0", content=OBSOLETE)
        for modern in (False, True):
            self.denied(flat(modern, data=member, name=b"nested.pdf"), "strict-member", child=True)
        self.accepted(flat(True, data=example(b"1.7", content=OBSOLETE), name=b"nested.pdf"), "strict-member")
        # A later save repaired the old paint program. Its historical bytes
        # are checked separately when the user requests the prior view.
        repaired = update(member, trailer=TRAILER)
        self.accepted(repaired)
        self.denied(repaired, "strict-history", child=True)
        source = example(b"2.0")
        self.accepted(update(source, trailer=TRAILER), "strict-differences")
        self.denied(update(source, value=core.stream(OBSOLETE), trailer=TRAILER),
                    "strict-differences", child=True)

    def test_strict_deprecation_required_reader_exceptions(self):
        program = b"1 0 0 rg 0 0 120 90 re f /G gs 0 1 0 rg 0 0 120 90 re f"
        blend = state(b"/BM [/Multiply /Normal]", program, True)
        result = self.accepted(blend)
        self.assertEqual([result["pixels"][k] for k in ("Red", "Green", "Blue")], [0, 0, 0])
        self.denied(state(b"/BM /Compatible", program, True))
        # The array exception does not excuse a separate deprecated name
        # or a file error. The compatibility reader still selects in order.
        self.denied(state(b"/BM [/Multiply /Compatible]", program, True))
        future = state(b"/BM [/Unsupported /Multiply /Normal]", program, True)
        self.denied(future, retired=False)
        self.assertEqual(self.request(future, "strict")["ordinary"]["pixels"], result["pixels"])

        def collection(name, supplement, paint):
            return cid.doc(code=b"0001", enc=b"/Identity-H", modern=True, order=name,
                           supp=supplement, paint=paint, program=fonts.truetype(include_cmap=False),
                           gids=b"/Identity")
        korean = collection(b"Korea1", 2, True)
        self.assertGreater(self.accepted(korean)["text"], 0)
        self.denied(collection(b"Japan2", 0, False))
        for raw in (korean, blend):
            self.assertEqual(self.request(raw, "output")["strict"],
                             {"status": "InvalidDataException", "Length": 0})

    def test_strict_deprecation_protected_inputs_still_validated(self):
        owner = self.write("2.0")
        with mock.patch.dict(os.environ, FREESLATE_PDF_PASSWORD="ExampleOwner"):
            self.accepted(owner)
        with mock.patch.dict(os.environ, FREESLATE_PDF_PASSWORD="wrong"):
            refusal = self.request(owner, "strict")["strict"]
            self.assertEqual((refusal["status"], refusal["opened"]), ("PdfPasswordException", False))
        pair = recipients.typed_pair(None, 987)
        protected = self.write_recipients([recipients.recipient(pair, recipients.ALL, full=True)], modern=True)
        with self.credentials(pair):
            self.accepted(protected)
