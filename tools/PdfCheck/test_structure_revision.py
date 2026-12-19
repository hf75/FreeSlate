"""ISO 32000-1, 14.7.4 and 14.7.5. ISO 32000-2, 14.7.5 and 14.7.6."""
import unittest
import pymupdf as mu

import test_pdf as core
import test_signature_changes as signatures
import test_document as doc
import test_validation as diag
import test_incremental_copy as incremental
from test_access_rights import encrypted
from test_tagged_reading import simple


def paint(*ids):
    return b" ".join(b"/P << /MCID %d >> BDC 1 1 2 2 re f EMC" % i for i in ids)


def mark(page, mcid):
    return dict(Page=page, MarkedContentId=mcid)


def draft(modern=False, next_key=12):
    return diag.base(paint(0, 1), {
        1: doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >>"),
        2: b"<< /Type /Pages /Count 3 /MediaBox [0 0 120 90] /Kids [3 0 R 8 0 R 9 0 R] >>",
        3: doc.page(b"/Resources << >> /StructParents 4"),
        5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree 12 0 R /ParentTreeNextKey %d >>" % next_key,
        6: b"<< /P 5 0 R /S /Document /K 7 0 R >>",
        7: b"<< /P 6 0 R /S /P /Pg 3 0 R /K 0 /A << /O /Layout /StartIndent 3 >> >>",
        8: b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 10 0 R >>",
        9: b"<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 11 0 R >>",
        10: core.stream(paint(2)), 11: core.stream(paint(0)),
        12: b"<< /Nums [4 13 0 R] /Custom /Keep >>", 13: b"[7 0 R null]"}, modern)


class TestStructureRevision(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend
    read = incremental.TestIncrementalCopy.read
    validate = diag.TestValidation.validate
    inspect = doc.TestDocument.inspect

    def test_existing_and_fresh_parent_slots(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = draft(modern)
                edit = dict(Element=7, PageMarks=[mark(1, 1), mark(3, 0), mark(2, 2)])
                saved = self.amend(data, dict(Structure=[edit], CompressObjects=modern))
                self.validate(saved)
                reader = self.read(saved)
                root = reader.root_object["/StructTreeRoot"]
                self.assertEqual(root["/ParentTreeNextKey"], 14)
                self.assertEqual(root["/ParentTree"]["/Custom"], "/Keep")
                self.assertEqual([page["/StructParents"] for page in reader.pages], [4, 13, 12])
                pairs = root["/ParentTree"]["/Nums"]
                self.assertEqual(pairs[::2], [4, 12, 13])
                slots = [[getattr(item, "idnum", None) for item in raw.get_object()] for raw in pairs[1::2]]
                self.assertEqual(slots, [[7, 7], [7], [None, None, 7]])
                leaf = root["/K"]["/K"]
                self.assertEqual(leaf["/K"][0], 0)
                self.assertEqual([(k["/MCID"], k.raw_get("/Pg").idnum) for k in leaf["/K"][1:]],
                                 [(1, 3), (0, 9), (2, 8)])
                self.assertEqual(leaf.get("/R"), None if modern else 1)
                info = self.inspect(saved)
                self.assertEqual([k["Page"] for k in info["Structure"][0]["Children"][0]["Children"]], [1, 1, 3, 2])
                self.assertEqual(len(info["StructureParents"]), 4)

    def test_tree_creation_and_split(self):
        count = 66
        items = {
            1: doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >>"),
            2: b"<< /Type /Pages /Count %d /MediaBox [0 0 120 90] /Kids [3 0 R " % count +
               b" ".join(b"%d 0 R" % n for n in range(8, 8 + count - 1)) + b"] >>",
            3: doc.page(b"/Resources << >>"), 5: b"<< /Type /StructTreeRoot /K 6 0 R >>",
            6: b"<< /P 5 0 R /S /Document /K 7 0 R >>", 7: b"<< /P 6 0 R /S /P >>"}
        for n in range(8, 8 + count - 1):
            items[n] = b"<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Resources << >> >>"
        data = diag.base(paint(0), items, True)
        edit = dict(Element=7, PageMarks=[mark(n, 0) for n in range(1, count + 1)])
        saved = self.amend(data, dict(Structure=[edit]))
        self.validate(saved)
        root = self.read(saved).root_object["/StructTreeRoot"]
        self.assertEqual(root["/ParentTreeNextKey"], count)
        kids = root["/ParentTree"]["/Kids"]
        self.assertEqual([list(obj.get_object()["/Limits"]) for obj in kids], [[0, 63], [64, 65]])
        self.assertEqual(sum(len(obj.get_object()["/Nums"]) for obj in kids), 2 * count)

    def test_element_and_attribute_changes_use_separate_revisions(self):
        props = [dict(Name="width", Number=6.5, Format="6.5 cm"),
                 dict(Name="approved", Flag=False), dict(Name="internal", Text="hidden", Hidden=True)]
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = simple(leaf=b"/R 3 /A [<< /O /Layout /StartIndent 7 >> 3] /C [/Original 2]",
                              root=b"/ClassMap << /Original << /O /Layout /SpaceBefore 4 >> >>", modern=modern)
                saved = self.amend(data, dict(Structure=[dict(Element=7, UserProperties=props)]))
                self.validate(saved)
                element = self.inspect(saved)["Structure"][0]["Children"][0]
                self.assertEqual(element["Revision"], 3)
                self.assertEqual(element["UserProperties"], [dict(Name="width", DisplayValue="6.5 cm"),
                                                              dict(Name="approved", DisplayValue="false")])
                self.assertEqual([x["Revision"] for x in element["Attributes"] if x["Owner"] == "UserProperties"], [3])
                change = dict(Element=7, Title="First", Language="de", ActualText="Stra\u00dfe", Expansion="Street",
                              AlternateText="Name", UserProperties=[dict(Name="updated", Flag=True)])
                if modern:
                    change.update(PhoneticAlphabet="ipa", Phoneme="hint")
                final = self.amend(saved, dict(Structure=[change], Pages=[dict(Page=1, Rotation=90)]))
                self.validate(final)
                info = self.inspect(final, "--assistive")
                self.assertEqual(info["LogicalText"], "Stra\u00dfe")
                element = info["Structure"][0]["Children"][0]
                self.assertEqual((element["Revision"], element["Title"], element["Language"]), (4, "First", "de"))
                self.assertEqual(element["UserProperties"], [dict(Name="updated", DisplayValue="true")])
                self.assertEqual({a["Name"]: a["Current"] for a in element["Attributes"]},
                                 dict(StartIndent=False, SpaceBefore=False, P=True))
                root = self.read(final).root_object
                self.assertTrue(root["/MarkInfo"]["/UserProperties"])
                self.assertEqual(root["/StructTreeRoot"]["/K"]["/K"]["/C"], ["/Original", 2])
                if modern:
                    self.assertEqual(info["AssistiveContent"]["Pronunciations"][0]["Phoneme"], "hint")

    def test_invalid_assignments_leave_no_output(self):
        for edit in (dict(Element=8, Title="wrong"), dict(Element=7, Language="de_DE"),
                     dict(Element=7, Phoneme="not available"), dict(Element=7, PageMarks=[mark(1, 0)]),
                     dict(Element=7, PageMarks=[mark(1, 1), mark(1, 1)]),
                     dict(Element=7, PageMarks=[mark(2, 1)]), dict(Element=6, PageMarks=[mark(2, 2)]),
                     dict(Element=7, UserProperties=[dict(Name="p", Text="x", Flag=True)])):
            self.amend(draft(), dict(Structure=[edit]), fail=True)
        edit = dict(Element=7, PageMarks=[mark(1, 1)])
        self.amend(draft(next_key=4), dict(Structure=[edit]), fail=True)
        nested = simple(body=b"/P << /MCID 0 >> BDC /P << /MCID 1 >> BDC EMC EMC")
        self.amend(nested, dict(Structure=[edit]), fail=True)
        self.amend(simple(), dict(Structure=[dict(Element=7, Title="one"), dict(Element=7, Title="two")]), fail=True)

    def test_empty_requests_protected_files_and_permissions(self):
        change = dict(Structure=[dict(Element=7, Title="Private edit")])
        nothing = dict(Structure=[dict(Element=7, PageMarks=[])])
        for extra in (b"/AcroForm << /SigFlags 1 /Fields [] >>", b"/Perms << /UR3 8 0 R >>"):
            items = {1: doc.catalog(b"/StructTreeRoot 5 0 R " + extra), 8: b"<< /Type /Sig >>"}
            source = simple(modern=False, more=items)
            self.amend(source, change, fail=True)
            self.assertEqual(self.amend(source, nothing), source)
        source = encrypted(mu.PDF_ENCRYPT_AES_128, 0, simple(modern=False))
        self.assertEqual(self.amend(source, nothing, password="reader"), source)
        self.amend(source, change, password="reader", fail=True)
        output = self.amend(source, change, password="owner")
        self.assertNotIn(b"Private edit", output[len(source):])
        self.assertEqual(self.read(output, "owner").root_object["/StructTreeRoot"]["/K"]["/K"]["/T"], "Private edit")


class TestProtectedStructure(signatures.OfflineTrust, unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend

    def test_signed_and_usage_rights_revisions_block_structure_changes(self):
        tree = {10: b"<< /Type /StructTreeRoot /K 11 0 R >>",
                11: b"<< /P 10 0 R /S /Document /K 12 0 R >>",
                12: b"<< /P 11 0 R /S /P /T (Signed title) >>"}
        extra = b"/StructTreeRoot 10 0 R"
        for policy in (dict(p=0), dict(p=3), dict(usage=b"/Form [/FillIn] /P true")):
            source = signatures.initial(self.author, extra=extra, objects=tree, **policy)
            self.amend(source, dict(Structure=[dict(Element=12, Title="Changed")]), fail=True)
            self.assertEqual(self.amend(source, dict(Structure=[dict(Element=12)])), source)
