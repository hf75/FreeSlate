"""Inert platform spellings, in-context file specifications and older saves."""
import base64
import hashlib
import json
import os
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_file_specifications as old
import test_validation as diag
from test_revisions import update
from test_associated import attachment, spec, version2


def raw(reference):
    return base64.b64decode(reference["Specification"]["FileNameBytes"])


def examples():
    # An unconnected typed dictionary, two untitled dictionaries, an
    # indirect byte string and a private dictionary using the same two keys.
    return diag.base(extra={
        1: doc.catalog(b"/OpenAction 5 0 R /EXMP_Private << /S /Launch /F (unrelated) >>"),
        3: doc.page(b"/Resources << >> /AA << /O << /S /ImportData /F (local.fdf) >> >>"),
        5: b"""<< /S /GoToR /D [0 /Fit] /F << /F <412f80> /UF <feff0041002f00c4> /V true >>
                    /Next [<< /S /GoToE /D [0 /Fit] /F 6 0 R >>
                           << /S /Launch /F << /F (launch.txt) /DOS (WIN) /Mac (APPLE) /Unix (posix) >> >>] >>""",
        6: b"(external.pdf)", 7: b"<< /Type /Filespec /F (unused) >>"})


class TestFileReferences(unittest.TestCase):
    setUp = core.TestImport.setUp
    path = old.TestSpecifications.path
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def refs(self, data, *parameters, password="", fail=False):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "file-refs", self.source, *parameters],
                              capture_output=True, timeout=30, env=dict(os.environ, FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(), data)
        self.assertEqual(proc.returncode, 2 if fail else 0, proc.stderr)
        if fail:
            self.assertEqual(proc.stdout, b"")
        else:
            return json.loads(proc.stdout)

    def test_file_reference_inline_simple_and_typed_separation(self):
        data = examples()
        result = {r["Role"]: r for r in self.refs(data)}
        self.assertEqual(set(result), {"GoToR", "GoToE", "Launch", "ImportData"})
        remote = result["GoToR"]
        self.assertEqual((remote["OwnerObject"], remote["Path"], remote["Simple"]), (5, "/F", False))
        self.assertEqual((raw(remote), remote["Specification"]["UnicodeName"]), (b"A/\x80", "A/Ä"))
        self.assertTrue(remote["Specification"]["Volatile"])
        self.assertEqual(result["ImportData"]["Path"], "/AA/O/F")
        self.assertEqual(result["ImportData"]["Page"], 1)
        self.assertEqual(result["GoToE"]["Path"], "/Next/0/F")
        self.assertEqual(result["GoToE"]["Specification"]["ObjectNumber"], 6)
        self.assertTrue(result["GoToE"]["Simple"])
        names = result["Launch"]["Specification"]["PlatformNames"]
        self.assertEqual({name: base64.b64decode(value) for name, value in names.items()},
                         {"DOS": b"WIN", "Mac": b"APPLE", "Unix": b"posix"})
        first, = self.refs(data, "--history")
        self.assertEqual([x["ObjectNumber"] for x in first["Indexed"]], [7])

    def test_file_reference_known_owners_win_over_private_aliases(self):
        for catalog in (b"/EXMP_First 5 0 R /OpenAction 5 0 R", b"/OpenAction 5 0 R /EXMP_Last 5 0 R"):
            data = diag.base(extra={1: doc.catalog(catalog + b"/EXMP_Ref 6 0 R /EXMP_Alias 7 0 R "
                                     b"/Names << /Renditions << /Names [(song) 6 0 R] >> >>"),
                        5: b"<< /S /Launch /F (action) >>",
                        6: b"<< /S /MR /C << /S /MCD /D (audio) >> >>",
                        7: b"<< /AF 8 0 R >>", 8: b"<< /Type /XObject >>",
                        3: doc.page(b"/Resources << /XObject 7 0 R >>")})
            self.assertEqual(sorted((r["Role"], raw(r)) for r in self.refs(data)),
                             [("Launch", b"action"), ("MediaClip", b"audio")])

    def test_file_reference_revisions_replacement_and_removal(self):
        first = diag.base(extra={1: doc.catalog(b"/OpenAction 5 0 R"),
                                 5: b"<< /S /GoToR /F 6 0 R /D [0 /Fit] >>",
                                 6: b"<< /Type /Filespec /F (old) >>"})
        second = update(first, item=6, value=b"<< /F (new) >>", size=7)
        third = update(second, item=1, value=core.CATALOG, size=7)
        saves = self.refs(third, "--history")
        self.assertEqual([x["Revision"] for x in saves], [1, 2, 3])
        self.assertEqual([len(x["Indexed"]) for x in saves], [1, 0, 0])
        self.assertEqual([[raw(r) for r in s["References"]] for s in saves], [[b"old"], [b"new"], []])
        self.assertEqual(self.refs(third), [])

    def test_file_reference_multiple_actual_owners_and_cycles(self):
        action = b"<< /S /GoToR /F 7 0 R /D [0 /Fit] /Next 5 0 R >>"
        data = diag.base(extra={1: doc.catalog(b"/OpenAction 5 0 R"), 5: action,
                        3: doc.page(b"/Resources << >> /Annots [6 0 R]"),
                        6: b"<< /Subtype /Link /Rect [1 2 3 4] /A << /S /Thread /F 7 0 R /D 0 >> >>",
                        7: b"<< /Type /Filespec /F (same.pdf) >>"})
        items = self.refs(data)
        self.assertEqual({e["OwnerObject"] for e in items}, {5, 6})
        self.assertEqual({e["Specification"]["ObjectNumber"] for e in items}, {7})
        self.assertEqual(sorted(e["Path"] for e in items), ["/A/F", "/F"])

    def test_file_reference_media_namespace_and_external_data(self):
        data = version2({1: doc.catalog(b"/StructTreeRoot << /Namespaces [<< /Schema << /F (schema.xsd) >> >>] >>"),
            3: doc.page(b"/Resources << /XObject << /F 5 0 R >> >> /Annots [6 0 R 7 0 R]"),
            5: core.stream(b"", b"""/Subtype /Form /Ref << /F (ref.pdf) /Page 0 >>
                /OPI << /1.3 << /F (high) >> /2.0 << /F (low) >> >> /F (program.ext)"""),
            6: b"<< /Subtype /Movie /Movie << /F << /F (movie.dat) >> >> >>",
            7: b"""<< /Subtype /Screen /A << /S /Rendition /R << /S /SR /R [
                          << /S /MR /C << /S /MCS /D << /S /MCD /D << /F (clip) >> >> >> >>] >> >> >>"""})
        refs = sorted((v["Role"], raw(v)) for v in self.refs(data))
        self.assertEqual(refs, sorted([("ReferenceXObject", b"ref.pdf"), ("OPI", b"high"), ("OPI", b"low"),
            ("Movie", b"movie.dat"), ("MediaClip", b"clip"), ("Namespace", b"schema.xsd"),
            ("ExternalStream", b"program.ext")]))

    def test_file_reference_richmedia_instances_and_trees(self):
        data = version2({1: doc.catalog(b"/Names << /EmbeddedFiles << /Kids [6 0 R] >> >>"),
             3: doc.page(b"/Resources << >> /Annots [5 0 R]"),
             5: b"""<< /Subtype /RichMedia /RichMediaContent << /Assets << /Names [(clip) 7 0 R] >>
                 /Configurations [<< /Instances [<< /Asset 7 0 R >>] >>] >> >>""",
             6: b"<< /Names [(name) 7 0 R] >>", 7: spec(b"video", 8), 8: attachment(b"video data")})
        refs = self.refs(data)
        self.assertEqual({r["Role"] for r in refs}, {"RichMediaAsset", "RichMediaInstance", "EmbeddedFiles"})
        self.assertEqual({r["Specification"]["ObjectNumber"] for r in refs}, {7})

    def test_file_reference_local_action_only_attachment(self):
        data = diag.base(extra={1: doc.catalog(b"/OpenAction << /S /GoToE /D [0 /Fit] /F 5 0 R >>"),
            5: spec(b"next.pdf", 6), 6: attachment(b"binary\x00payload")})
        ref, = self.refs(data)
        self.assertEqual(ref["Role"], "GoToE")
        item, = self.inspect(data)["Attachments"]
        self.assertEqual(item["Hash"], hashlib.sha256(b"binary\x00payload").hexdigest().upper())

    def test_file_reference_history_requires_available_authorized_prefixes(self):
        from test_protected_access import modern
        self.refs(modern(6, True, permissions=-3904), "--history", password="reader", fail=True)
        self.refs(examples().split(b"xref")[0], "--history", fail=True)

    def test_file_path_canonical_components_roundtrip(self):
        for name in (b"/", b"/volume/a\\/b//dir/", b"raw/\x89\\\\\x80\x9f\\/x", b"./..", b"folder/\\tail"):
            result = self.path(name)
            reencoded = bytes.fromhex(result["Canonical"])
            self.assertEqual(self.path(reencoded), result)
            self.assertEqual(self.path(reencoded)["Absolute"], name.startswith(b"/"))
        self.assertEqual(bytes.fromhex(self.path(b"ab\\z")["Canonical"]), b"ab\\\\z")

    def test_file_path_inverse_platform_bytes(self):
        for platform, path, expected in (("Dos", b"\\\\host\\share\\folder\\x", b"/host/share/folder/x"),
                ("Dos", b"host/share:\\folder\\x", b"/host/share/folder/x"),
                ("Dos", b"r:\\docs\\a", b"/r/docs/a"), ("Dos", b"\\docs\\a", b"//docs/a"),
                ("Mac", b"data:dir:a/b", b"/data/dir/a\\/b"), ("Mac", b":dir:child", b"dir/child"),
                ("Unix", b"/a/\xff\\b", b"/a/\xff\\\\b")):
            result = self.path(path, "--from", platform)
            self.assertEqual(bytes.fromhex(result["Canonical"]), expected)
        for path in (b"c:relative", b"\\\\server", b"\\\\server\\", b"work//drive:\\a"):
            self.path(path, "--from", "Dos", fail=True)

    def test_file_url_relative_resolution_distinguishes_editions(self):
        base = "https://a.invalid/b/c/d;p?q#f"
        for option, parent, tilde, empty in [("--url17", "../", "%7E", base),
                ("--url20", "", "~", "https://a.invalid/b/c/d;p?q")]:
            def resolve(path):
                return self.path(path, option, base)["Url"]
            self.assertEqual(resolve(b"../../../g"), "https://a.invalid/" + parent + "g")
            self.assertEqual(resolve(b""), empty)
            self.assertEqual(resolve(b"./x/../~y"), "https://a.invalid/b/c/" + tilde + "y")
            self.assertEqual(resolve(b"../a\\/b/%ff/\x80"), "https://a.invalid/b/a%2Fb/%25ff/%80")
            self.assertEqual(resolve(b"dir//sub/."), "https://a.invalid/b/c/dir//sub/")
            for bad in (b"http:authority", b"//other", b"x?query", b"x#frag", b"x;param"):
                self.path(bad, option, base, fail=True)
