"""Edition-specific extension declarations and inert metadata inspection."""
import unittest

import test_pdf as core
import test_document as doc
import test_editions as edition


def iso(level, year, page, basis=b"2.0", revision=None):
    if revision is None:
        revision = b"(:%d)" % year
    return (b"<< /Type /DeveloperExtensions /BaseVersion /%s /ExtensionLevel %d " % (basis, level) +
            b"/ExtensionRevision " + revision + b" /URL (https://www.iso.org/standard/%d.html) >>" % page)


class TestExtensionDeclarations(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    audit = edition.TestEditions.audit

    def test_extensions_declared_levels_and_revision_text(self):
        items = [iso(32001, 2022, 45874), iso(32002, 2022, 45875), iso(32003, 2023, 45876),
                 iso(32004, 2024, 45877, revision=b"<EFBBBF3A32303234>")]
        data = edition.extensions(b"/ISO#5F [" + b" ".join(items) + b"]", b"2.0")
        self.assertEqual(self.audit(data, 3), {"UnverifiedExtension"})
        entries = self.inspect(data)["DeveloperExtensions"]
        self.assertEqual([x["ExtensionLevel"] for x in entries], [32001, 32002, 32003, 32004])
        self.assertEqual(entries[-1]["KnownSpecification"], "ISO/TS 32004:2024")
        self.assertEqual(entries[-1]["ExtensionRevision"], ":2024")
        self.assertTrue(all(x["InArray"] and x["MatchesKnownDeclaration"] for x in entries))

    def test_extension_declaration_matching_keeps_generic_and_specific_rules_separate(self):
        for prefix, definition, expected in [
            (b"/ISO_", iso(32001, 2022, 45874), True),
            (b"/ISO_", iso(32003, 2023, 45876), False),
            (b"/ISO_", iso(32002, 2023, 45875), False),
            (b"/ISO_", iso(32001, 2022, 45875), False),
            (b"/ISO_", iso(32002, 2022, 45875, b"1.7"), False),
            (b"/ACME", iso(32001, 2022, 45874), None),
            (b"/ISO_", iso(999, 2024, 45874), None)]:
            data = edition.extensions(prefix + b" " + definition, b"2.0")
            self.assertEqual(self.audit(data, 3), {"UnverifiedExtension"})
            entry, = self.inspect(data)["DeveloperExtensions"]
            self.assertIs(entry["MatchesKnownDeclaration"], expected)

    def test_extension_url_syntax_and_text_diagnostics(self):
        for url in (b"specification", b"https://host.invalid/unsafe space", b"https://host.invalid/%G1",
                    b"https://host.invalid/\x80", b"https://host.invalid/a#b#c"):
            data = edition.extensions(b"/ACME << /BaseVersion /2.0 /ExtensionLevel 0 /URL <" +
                                      url.hex().encode() + b"> >>", b"2.0")
            self.assertIn("ExtensionUrl", self.audit(data, 1))
            self.assertNotIn("host.invalid", str(self.report))
        entries = b"/ACME << /BaseVersion /1.7 /ExtensionLevel -2 /URL (https://host.invalid/a%20b) "
        self.assertEqual(self.audit(edition.extensions(entries + b">>", b"2.0"), 3), {"UnverifiedExtension"})
        data = edition.extensions(entries + b"/ExtensionRevision <FEFFD800> >>", b"2.0")
        self.assertIn("TextEncoding", self.audit(data, 1))

    def test_extension_base_limits_differ_for_catalog_upgrades(self):
        def declaration(version, basis, url=b""):
            return b"/Version /" + version + b" /Extensions << /TEST << /BaseVersion /" + basis + b" /ExtensionLevel 1 " + url + b">> >>"
        for header, version in [(b"1.6", b"1.7"), (b"1.7", b"1.6")]:
            self.assertIn("ExtensionBaseVersion", self.audit(edition.example(header, declaration(version, b"1.7")), 1))
            self.assertEqual(self.audit(edition.example(header, declaration(version, b"1.6")), 3), {"UnverifiedExtension"})
        data = edition.example(b"2.0", declaration(b"2.0", b"2.0", b"/URL (https://example.invalid)"))
        self.assertEqual(self.audit(data.replace(b"%PDF-2.0", b"%PDF-1.7"), 3), {"UnverifiedExtension"})

    def test_extension_levels_are_scoped_by_prefix_and_version(self):
        data = edition.extensions(b"/ONE_ << /BaseVersion /1.6 /ExtensionLevel 4 >> "
                                  b"/TWO_ << /BaseVersion /1.7 /ExtensionLevel 4 >>")
        entries = self.inspect(data)["DeveloperExtensions"]
        self.assertEqual([(x["Prefix"], x["BaseVersion"], x["ExtensionLevel"]) for x in entries],
                         [("ONE_", "1.6", 4), ("TWO_", "1.7", 4)])
        self.assertEqual(self.audit(data, 3), {"UnverifiedExtension"})
        real = data.replace(b"Level 4 >>", b"Level 4.>>")
        self.assertIn("ExtensionLevel", self.audit(real, 1))
