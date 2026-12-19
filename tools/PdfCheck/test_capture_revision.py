"""ISO 32000-1/-2, 14.10. All requests use synthetic local bytes."""
from base64 import b64encode
from hashlib import md5, sha256
import json
import unittest
import zlib

import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_incremental_copy as incremental
import test_signature_changes as signatures
import test_validation as diag
import test_web_capture as history
from test_access_rights import encrypted


def b64(data):
    return b64encode(data).decode("ascii")


def binary(value):
    return value.original_bytes if hasattr(value, "original_bytes") else bytes(value)


def document(modern=False, extra=b""):
    resources = b"/Resources << /XObject << /Red 9 0 R /Green 10 0 R /Nested 11 0 R >> >>"
    image = (b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB /Width 1 /Height 1 "
             b"/BitsPerComponent 8 /Filter /FlateDecode")
    form = (b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] "
            b"/Resources << /XObject << /Part 9 0 R >> >>")
    draw = b"q 30 0 0 30 0 0 cm /Red Do /Red Do 1 0 0 1 1 0 cm /Green Do Q"
    return diag.base(draw, {
        1: doc.catalog(b"/Names << /Dests << /Names [(fixed) [3 0 R /Fit]] >> >> "
                       b"/URI << /Base (http://origin.test/path/root.html) >> " + extra),
        2: b"<< /Type /Pages /Count 3 /MediaBox [0 0 120 90] /Kids [3 0 R 5 0 R 7 0 R] >>",
        3: doc.page(resources),
        5: doc.page(resources).replace(b"/Contents 4", b"/Contents 6"),
        6: core.stream(b"q 20 0 0 20 10 10 cm /Nested Do /Nested Do Q"),
        7: doc.page(b"/Resources << >>").replace(b"/Contents 4", b"/Contents 8"),
        8: core.stream(b""),
        9: core.stream(zlib.compress(b"\xff\0\0"), image),
        10: core.stream(zlib.compress(b"\0\xff\0"), image),
        11: core.stream(b"/Part Do /Part Do", form),
        12: core.stream(zlib.compress(b"\0\0\xff"), image)
    }, modern)


def pages(numbers, data=b"record", url="http://origin.test/a"):
    return dict(Pages=numbers, Data=b64(data), Sources=[dict(Url=url)])


def images(numbers, data=b"record", url="http://origin.test/a"):
    return dict(Images=numbers, Data=b64(data), Sources=[dict(Url=url)])


def pixels(data):
    with mu.open(stream=data, filetype="pdf") as handle:
        return [page.get_pixmap().samples for page in handle]


class TestCaptureRevision(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend
    read = incremental.TestIncrementalCopy.read
    validate = diag.TestValidation.validate
    inspect = history.TestWebCapture.inspect

    def test_write_sets_with_shared_keys_image_counts_and_ordered_pages(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = document(modern)
                group = pages([3, 1, 2], url="HTTP://ORIGIN.test:80/other/../a#first")
                group.update(PreferredZoom={"2": 1.25}, Title="Archiv " + chr(0x20ac),
                             Text=b64(b"Archived text"), Created="2025-02-01T04:30:45+01:00", ContentType="text/html")
                pictures = images([10, 9, 12])
                saved = self.amend(data, dict(Captures=[group, pictures], CompressObjects=modern))
                self.validate(saved)
                self.assertEqual(pixels(saved), pixels(data))
                reader = self.read(saved)
                names = reader.root_object["/Names"]
                self.assertEqual(names["/Dests"]["/Names"][0], "fixed")
                self.assertEqual(names["/URLS"]["/Names"][0], "http://origin.test/a")
                self.assertEqual(binary(names["/IDS"]["/Names"][0]), md5(b"record").digest())
                refs = names["/IDS"]["/Names"][1].get_object()
                self.assertEqual([r.get_object()["/S"] for r in refs], ["/SPS", "/SIS"])
                self.assertEqual([r.idnum for r in refs[0].get_object()["/O"]], [7, 3, 5])
                self.assertEqual([r.idnum for r in refs[1].get_object()["/O"]], [10, 9, 12])
                self.assertEqual(refs[1].get_object()["/R"], [1, 2, 0])
                for child in list(reader.pages) + [reader.get_object(i) for i in [9, 10, 12]]:
                    self.assertEqual(binary(child["/ID"]), md5(b"record").digest())
                record = self.inspect(saved, "--id", md5(b"record").hexdigest(), "--object", "9", "--url",
                                      "http://origin.test/a")
                self.assertEqual(record["ById"], record["ByUrl"])
                first, second = record["Sets"]
                self.assertEqual(record["Parent"], second["ObjectNumber"])
                self.assertEqual(record["PreferredZoom"], {"2": 1.25})
                self.assertEqual((first["Title"], first["ContentType"], first["Created"]),
                                 (group["Title"], "text/html", "D:20250201033045Z"))
                self.assertEqual(first["TextIdHex"], md5(b"Archived text").hexdigest().upper())
                self.assertEqual([m["ObservedPages"] for m in second["Objects"]], [1, 2, 0])

    def test_replace_remove_and_split_keep_unrelated_lookups_and_payloads(self):
        for modern in (False, True):
            base = history.captured(modern, [(9, b"/S /SPS", b"/Private 34 /S /SPS"),
                                             (1, b"/IDS <<", b"/IDS << /External 44")])
            old = history.ID.decode()
            edit = dict(pages([2], data=b"edited"), ExistingSet=9)
            edit["Sources"][0]["ExistingCommand"] = 8
            split = dict(pages([1], data=b"split"), PdfSource=True, AuxiliaryIdentifiers=[b64(b"A" * 16)])
            saved = self.amend(base, dict(Captures=[split, edit]))
            self.validate(saved)
            read = self.read(saved)
            updated = read.get_object(9)
            self.assertEqual(updated["/Private"], 34)
            self.assertEqual(read.root_object["/Names"]["/IDS"]["/External"], 44)
            self.assertFalse(any(key in updated for key in ["/T", "/TID", "/TS", "/CT"]))
            self.assertEqual(updated["/SI"].raw_get("/C").idnum, 8)
            self.assertEqual(binary(read.pages[0]["/ID"]), md5(b"split").digest())
            view = self.inspect(saved, "--id", old, "--url", history.URL.decode(), "--hash-requests")
            self.assertEqual((view["ById"], view["ByUrl"]), ([10], [10]))
            self.assertEqual([c["ObjectNumber"] for c in view["Commands"]], [8, 7])
            self.assertEqual(view["Requests"][1]["Post"], sha256(history.REQUEST).hexdigest().upper())
            remaining = dict(images([11], data=b"new image"), ExistingSet=10)
            after = self.amend(saved, dict(Captures=[remaining, dict(ExistingSet=9, Remove=True)]))
            self.validate(after)
            read = self.read(after)
            self.assertEqual(read.get_object(10)["/R"], 2)
            self.assertNotIn("/ID", read.pages[1])
            self.assertNotIn("/ID", read.get_object(12))
            self.assertEqual(pixels(after), pixels(base))
            found = self.inspect(after, "--id", old, "--url", history.URL.decode())
            self.assertFalse(found["ByUrl"] or found["ById"])
            self.assertEqual(len(found["Sets"]), 2)

    def test_redirects_expiration_and_ordered_commands_retained_offline(self):
        payload = bytes(range(256)) * 129
        auxiliary = [md5(b"image").digest(), md5(b"other").digest()]
        key = md5(b"source" + b"".join(auxiliary)).hexdigest().upper()
        origin = dict(Url="target", Redirects=[["first", "next"], ["earlier", "target"]],
                      Checked="2024-01-01T00:00:00Z", Expires="2024-02-01T05:30:00+05:30", Submission=2,
                      Command=dict(Url="http://example.test/submit", Levels=2, Flags=7, Post=b64(payload),
                                   Headers=b64(b"X-Key: private\r\n folded\r\n"), PostType="application/octet-stream"))
        second = dict(Url="http://other.test/?q=query", Submission=1,
                      Command=dict(Url="http://other.test/?q=query", Flags=4))
        edit = dict(pages([2], data=b"source"), AuxiliaryIdentifiers=list(map(b64, auxiliary + auxiliary)),
                    Sources=[origin, second])
        for modern in (False, True):
            saved = self.amend(document(modern), dict(Captures=[edit]))
            self.validate(saved)
            self.assertNotIn(b"source", saved[len(document(modern)):].replace(b"Resources", b""))
            view = self.inspect(saved, "--at", "2024-02-01T00:00:00.001Z", "--hash-requests")
            self.assertEqual(view["Expirations"][0]["Expired"], [True, None])
            self.assertNotIn("private", str(view))
            self.assertEqual(view["Sets"][0]["IdHex"], key)
            self.assertEqual(view["Sets"][0]["Sources"][0]["Chains"],
                             [["first", "next", "target"], ["earlier", "target"]])
            self.assertEqual([c["Method"] for c in view["Commands"]], ["POST", "GET"])
            self.assertEqual(view["Commands"][0]["HeaderNames"], ["X-Key"])
            self.assertEqual(view["Requests"][0]["Post"], sha256(payload).hexdigest().upper())
            self.assertIn("http://origin.test/path/first", view["Urls"])
            found = self.inspect(saved, "--url", "http://origin.test/path/earlier", "--at", "2024-02-01T00:00:00Z")
            self.assertEqual(found["ByUrl"], [view["Sets"][0]["ObjectNumber"]])
            self.assertEqual(found["Expirations"][0]["Expired"], [False, None])
            record = self.read(saved).root_object["/SpiderInfo"]
            self.assertEqual(record["/V"], 1)
            self.assertEqual(record["/C"][0].get_object()["/P"].get_data(), payload)

    def test_settings_share_roots_only_and_keep_case_sensitive_defaults(self):
        for modern in (False, True):
            shared = history.captured(modern, [(8, b"/F 4", b"/F 4 /S 15 0 R")])
            self.validate(shared)
            for outside in (b"/Outside 15 0 R", b"/S 15 0 R", b"/Outside [16 0 R]"):
                self.validate(history.captured(modern, [(8, b"/F 4", b"/F 4 /S 15 0 R"),
                                                       (3, b"/PZ", outside + b" /PZ")]), "capture.sharedSettings")
            params = self.inspect(shared, "--settings", "ADBE::1.0:HTML")["Parameters"]
            self.assertEqual(len(params), 2)
            for command in params:
                self.assertEqual(command["Global"], dict(UsesDefaults=False, Values=dict(Mode="Capture", Owner={"Local": True})))
                self.assertEqual(command["Engine"]["Values"], dict(Level=2, Local={"Local": True}))
            fallback = self.inspect(shared, "--settings", "ADBE::1.0:html")["Parameters"]
            self.assertTrue(all(c["Engine"] == dict(UsesDefaults=True, Values={}) for c in fallback))

    def test_local_settings_and_empty_post_are_explicit_inspection_only(self):
        name = "XXLocal::1.0:TEXT"
        config = dict(Global=dict(Device=12, Scale=1.5),
                      Converters={name: dict(Private="confidential", Flags=[1, False, dict(Save=True)])})
        edit = pages([1])
        url = edit["Sources"][0]["Url"]
        edit["Sources"][0]["Command"] = dict(Url=url, Post="", Settings=config)
        saved = self.amend(document(), dict(Captures=[edit]))
        self.validate(saved)
        info = self.inspect(saved)
        self.assertIsNone(info["Parameters"])
        self.assertEqual((info["Commands"][0]["Method"], info["Commands"][0]["ContentType"]),
                         ("POST", "application/x-www-form-urlencoded"))
        resolved = self.inspect(saved, "--settings", name)["Parameters"][0]
        self.assertEqual(resolved["Global"]["Values"], config["Global"])
        self.assertEqual(resolved["Engine"]["Values"],
                         dict(Private=b64(b"confidential"), Flags=[1, False, dict(Save=True)]))

    def test_existing_and_repeated_capture_names_are_reserved(self):
        field = b"f" + b"EB" * 16
        destination = b"d" + b"A" * 16
        data = diag.base(extra={
            1: doc.catalog(b"/Names << /Dests << /Names [(" + destination + b") [3 0 R /Fit]] >> >> "
                           b"/AcroForm << /Fields [5 0 R] >>"),
            5: b"<< /FT /Tx /T (" + field + b") >>"
        })
        def item(letter):
            return dict(Id=(letter * 16).hex(), Field="f", Destination="64")
        result = self.inspect(data, "--names", json.dumps([item(b"A"), item(b"B"), item(b"B")]))["Reserved"]
        self.assertEqual([(v["duplicateField"], v["duplicateDestination"]) for v in result],
                         [(True, True), (False, False), (True, True)])
        self.assertEqual(result[1]["field"], "f" + "EC" * 16)
        self.assertEqual(bytes.fromhex(result[1]["destination"]), b"d" + b"B" * 16)

    def test_relative_command_scope_and_distinct_source_identity(self):
        resource = core.pdf()
        for modern in (False, True):
            first = dict(Url="a", Identifier=b64(md5(resource).digest()), Command=dict(Url="dir/index", Flags=3))
            second = dict(Url="b", Identifier=first["Identifier"])
            edit = dict(pages([1], data=resource), ContentType="Application/PDF", AuxiliaryIdentifiers=[b64(b"A" * 16)],
                        Sources=[first, second])
            saved = self.amend(document(modern), dict(Captures=[edit]))
            self.validate(saved)
            info = self.inspect(saved, "--matches", "inner", "--url", "b")
            self.assertEqual(info["Matches"], [True])
            self.assertEqual(info["ByUrl"], [info["Sets"][0]["ObjectNumber"]])
            self.assertEqual(info["Identifiers"], [md5(resource).hexdigest().upper()])
            self.assertEqual(self.inspect(saved, "--matches", "../outer")["Matches"], [False])
            edit["Sources"][1]["Identifier"] = b64(md5(b"different").digest())
            self.amend(document(modern), dict(Captures=[edit]), fail=True)

    def test_tolerant_read_unions_colliding_canonical_lookups(self):
        key = history.URL
        data = history.captured(changes=[(1, b"(" + key + b") [10 0 R 9 0 R]",
                                       b"(HTTP://ORIGIN.TEST/path/content) 9 0 R (" + key + b") [10 0 R 9 0 R]")])
        self.validate(data, "capture.urlKey")
        self.assertEqual(self.inspect(data, "--url", key.decode())["ByUrl"], [9, 10])

    def test_many_aliases_are_balanced_and_compose_with_page_changes(self):
        edit = pages([2])
        edit["Sources"] = [dict(Url="http://origin.test/path/%03d" % i) for i in reversed(range(96))]
        saved = self.amend(document(True), dict(Captures=[edit], Pages=[dict(Page=2, Rotation=90)]))
        self.validate(saved)
        reader = self.read(saved)
        self.assertEqual(reader.pages[1].rotation, 90)
        nodes = [r.get_object() for r in reader.root_object["/Names"]["/URLS"]["/Kids"]]
        self.assertEqual(len(nodes), 2)
        for node in nodes:
            self.assertEqual(node["/Limits"], [node["/Names"][0], node["/Names"][-2]])
        self.assertEqual(len(self.inspect(saved)["Urls"]), 96)
        prior = reader.root_object["/Names"]["/IDS"]["/Names"][1].idnum
        removed = self.amend(saved, dict(Captures=[dict(ExistingSet=prior, Remove=True)]))
        self.validate(removed)
        self.assertEqual(self.inspect(removed)["Sets"], [])

    def test_invalid_assignments_and_request_data_leave_no_partial_save(self):
        good = pages([1])
        wrong = [
            [good, pages([1])], [images([9, 9])], [images([11])], [pages([0])], [pages([4])],
            [dict(good, Images=[9])], [dict(good, Data=None)], [dict(good, AuxiliaryIdentifiers=["AA=="])],
            [dict(good, PreferredZoom={"2": 1.5})], [dict(good, PreferredZoom={"1": 0})],
            [dict(good, Created="2024-01-01T04:02:32.001Z")], [dict(good, ContentType="not a type")],
            [dict(images([9]), Title="x")], [dict(images([9]), Sources=[dict(Url="a", Submission=0)])],
            [dict(good, Sources=[])], [dict(good, Sources=[dict(Url="x", Redirects=[[]])])],
            [dict(good, Sources=[dict(Url="x", Submission=3)])],
            [dict(good, Sources=[dict(Url="x", ExistingCommand=33)])], [dict(Remove=True, ExistingSet=9)]
        ]
        for options in (dict(Headers=b64(b"No: LF\n")), dict(Headers=b64(b"Bad@: value\r\n")),
                        dict(Headers=b64(b"X: a\0b\r\n")), dict(PostType="text/plain"), dict(Flags=8),
                        dict(Levels=0), dict(Settings=dict(Global=[1])), dict(Settings=dict(Converters={"X:Y": {}}))):
            wrong.append([dict(good, Sources=[dict(Url="x", Command=dict(Url="x", **options))])])
        for number, edits in enumerate(wrong):
            with self.subTest(case=number):
                self.amend(document(), dict(Captures=edits), fail=True)
        for edits in ([images([11])], [pages([1])], [dict(ExistingSet=9, Remove=True), dict(ExistingSet=9, Remove=True)]):
            self.amend(history.captured(), dict(Captures=edits), fail=True)
        self.amend(document().replace(b"PDF-1.7", b"PDF-1.2"), dict(Captures=[good]), fail=True)

    def test_empty_and_encrypted_revisions_obey_modification_rights(self):
        change = dict(Captures=[pages([1]), images([9])])
        source = encrypted(mu.PDF_ENCRYPT_AES_128, 0, document())
        self.assertEqual(self.amend(source, dict(Captures=[]), password="reader"), source)
        self.amend(source, change, password="reader", fail=True)
        saved = self.amend(source, change, password="owner")
        reader = self.read(saved, "owner")
        self.assertEqual(binary(reader.pages[0]["/ID"]), md5(b"record").digest())
        self.assertNotIn(b"origin.test", saved[len(source):])
        self.assertEqual(reader.get_object(9).get_data(), b"\xff\0\0")
        self.assertEqual(binary(reader.get_object(9)["/ID"]), md5(b"record").digest())


class TestProtectedCapture(signatures.OfflineTrust, unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend

    def test_signed_certified_and_usage_rights_reject_capture_changes(self):
        for policy in (dict(p=0), dict(p=3), dict(usage=b"/Form [/FillIn] /P true")):
            data = signatures.initial(self.author, **policy)
            self.amend(data, dict(Captures=[pages([1])]), fail=True)
            self.assertEqual(self.amend(data, dict(Captures=[])), data)
