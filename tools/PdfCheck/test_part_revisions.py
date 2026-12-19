"""PDF 2.0 document part construction, production order and local DPM."""
import json
import os
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
import test_document as doc
import test_validation as diag
import test_part_actions as actions
import test_part_selection as selection
import test_incremental_copy as incremental
from test_associated import version2
from test_access_rights import encrypted


def batch(signed=False):
    items = {1: doc.catalog(b"/AcroForm << /SigFlags 1 /Fields [] >>") if signed else core.CATALOG,
             2: b"<< /Type /Pages /Kids [3 0 R 5 0 R 6 0 R 7 0 R] /Count 4 /MediaBox [0 0 120 90] >>"}
    for index in (3, 5, 6, 7):
        items[index] = doc.page(b"/Resources << >>")
    return version2(items)


def hierarchy():
    return dict(LevelNames=["Auftrag", "Empfänger", "Teil"], RecordLevel=1, Nodes=[
        dict(Parent=None, Metadata=dict(Label=dict(Text="Job"))),
        dict(Parent=0, Metadata=dict(Name=dict(Text="A"))),
        dict(Parent=1, Start=1),
        dict(Parent=1, Group=1, Start=2, End=3),
        dict(Parent=0, Metadata=dict(Name=dict(Text="B"))),
        dict(Parent=4, Start=4),
        dict(Parent=4, Metadata=dict(Note=dict(Text="empty section")))])


class TestPartRevision(unittest.TestCase):
    setUp = core.TestImport.setUp
    read = incremental.TestIncrementalCopy.read
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate
    select = selection.TestPartSelection.select

    def update(self, source, plan, *, compress=False, fail=False, password=""):
        self.source.write_bytes(source)
        request, output = self.out / "job.json", self.out / "parts.pdf"
        request.write_text(json.dumps(plan), encoding="utf-8")
        output.unlink(missing_ok=True)
        args = [*core.CHECK, "part-edit", self.source, request, output]
        if compress:
            args.append("--compress")
        proc = subprocess.run(args,capture_output=True,timeout=60,env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(), source)
        if fail:
            self.assertNotEqual(proc.returncode, 0)
            self.assertFalse(output.exists())
            return
        self.assertEqual(proc.returncode, 0, proc.stderr)
        saved = output.read_bytes()
        self.assertTrue(saved.startswith(source))
        with mu.open(stream=saved, filetype="pdf") as handle:
            if handle.needs_pass:
                self.assertTrue(handle.authenticate(password))
            self.assertFalse(handle.is_repaired)
        return saved

    def test_create_grouped_tree_and_bidirectional_page_ranges(self):
        for compressed in (False, True):
            data = self.update(batch(), hierarchy(), compress=compressed)
            self.validate(data)
            parts = self.inspect(data)["DocumentParts"]
            self.assertEqual([n["Level"] for n in parts], [0, 1, 2, 2, 1, 2, 2])
            self.assertEqual([n["Group"] for n in parts], [0, 0, 0, 1, 0, 0, 0])
            self.assertEqual([n["Record"] for n in parts], [False, True, False, False, True, False, False])
            self.assertEqual(parts[4]["LevelName"], "Empfänger")
            self.assertIsNone(parts[-1]["Start"])
            reader = self.read(data)
            catalog = reader.trailer["/Root"]
            root = catalog["/DPartRoot"]
            self.assertEqual((root["/Type"], root["/RecordLevel"]), ("/DPartRoot", 1))
            self.assertEqual(root["/DPartRootNode"]["/Type"], "/DPart")
            self.assertEqual(root["/DPartRootNode"].raw_get("/Parent").idnum, catalog.raw_get("/DPartRoot").idnum)
            ids = [part["ObjectNumber"] for part in parts]
            self.assertEqual([p.raw_get("/DPart").idnum for p in reader.pages], [ids[2], ids[3], ids[3], ids[5]])
            self.assertNotIn("/End", reader.get_object(ids[2]))
            self.assertEqual(reader.get_object(ids[3]).raw_get("/End").idnum, 6)
            self.assertEqual(reader.get_object(ids[3]).raw_get("/Parent").idnum, ids[1])
            self.assertEqual(self.select(data, 2)["Pages"], [1, 2, 3])
            order = ",".join(str(ids[n]) for n in (4, 1, 6, 3))
            self.assertEqual(self.select(data, 1, order)["Pages"], [4, 1, 2, 3, 2, 3])

    def test_deep_hierarchy_with_distinct_levels_and_no_recursion(self):
        depth = 1025
        nodes = [dict(Parent=None)] + [dict(Parent=n) for n in range(depth-1)]
        nodes[-1]["Start"] = 1
        data = self.update(version2({}), dict(Nodes=nodes,RecordLevel=depth-1,
                           LevelNames=["L"+str(i) for i in range(depth)]), compress=True)
        self.validate(data)
        selected = self.select(data, 1)
        self.assertEqual((len(selected["Path"]), selected["Pages"]), (depth, [1]))
        self.assertEqual(selected["Path"][-1]["LevelName"], "L1024")

    def test_exact_numbers_unicode_names_and_nested_dpm_values(self):
        value = dict(Name="東京 / #")
        for _ in range(65):
            value = dict(Items=[value])
        tokens = ["9007199254740993", "7.0", "1.0000000000000000001", "-0.012"]
        meta = {"Ärea": dict(Items=[dict(NumberToken=t) for t in tokens]),
                "製本": value, "Extra": dict(Properties=dict(Date=dict(Text="D:20250101"),
                Valid=dict(Boolean=True), Empty=dict(Items=[]), Options=dict(Properties={})))}
        plan = dict(Nodes=[dict(Parent=None, Start=1, Metadata=meta)], RecordLevel=0)
        data = self.update(version2({}), plan, compress=True)
        self.validate(data)
        node, = self.inspect(data)["DocumentParts"]
        metadata = node["Metadata"]
        self.assertTrue(node["Record"])
        self.assertEqual([v["NumberToken"] for v in metadata["Ärea"]["Items"]], tokens)
        value = metadata["製本"]
        for _ in range(65):
            value, = value["Items"]
        self.assertEqual(value["Name"], "東京 / #")
        props = metadata["Extra"]["Properties"]
        self.assertEqual((props["Date"]["Text"],props["Valid"]["Boolean"]), ("D:20250101", True))
        self.assertEqual((props["Empty"]["Items"],props["Options"]["Properties"]), ([], {}))

    def test_local_dpm_revision_retains_actions_siblings_and_file_ownership(self):
        source = actions.data()
        plan = dict(Updates=[dict(ObjectNumber=9,Metadata=None),
                             dict(ObjectNumber=10,Metadata=dict(Media=dict(Name="Pálida"),Copies=dict(Number=2)))])
        saved = self.update(source, plan)
        self.validate(saved)
        info = self.inspect(saved)
        root, a, b = info["DocumentParts"]
        self.assertEqual(info["OpenAction"]["Destination"]["Page"], 3)
        self.assertEqual(root["Metadata"]["Label"]["Text"], "top")
        self.assertIsNone(a["Metadata"])
        self.assertEqual(b["Metadata"]["Media"]["Name"], "Pálida")
        prior = selection.record_file()
        result = self.update(prior, dict(Updates=[dict(ObjectNumber=12, Metadata=dict(Label=dict(Text="local")))]))
        self.validate(result)
        self.assertEqual(self.select(result, 2)["Associated"], self.select(prior, 2)["Associated"])
        self.assertEqual(self.select(result, 2)["Path"][-1]["Metadata"]["Label"]["Text"], "local")
        self.assertIsNone(self.select(result, 4)["Path"][-1]["Metadata"])

    def test_reject_broken_hierarchy_and_ambiguous_values(self):
        for n, change in [(1, dict(Group=1)), (2, dict(Start=2)), (3, dict(End=2)),
                          (4, dict(Parent=3)), (6, dict(Parent=1)), (0, dict(Start=1)),
                          (1, dict(Metadata={"Bad Key":dict(Number=3)})),
                          (1, dict(Metadata=dict(Key=dict(Boolean=False,Text="mixed")))),
                          (1, dict(Metadata=dict(Key=dict(NumberToken="10",Number=12))))]:
            request = hierarchy()
            request["Nodes"][n].update(change)
            self.update(batch(),request,fail=True)
        self.update(batch(),dict(hierarchy(),LevelNames=["Root"]),fail=True)
        self.update(batch(),dict(hierarchy(),RecordLevel=3),fail=True)
        self.update(batch(),dict(Nodes=[dict(Parent=None,Start=1,End=3)]),fail=True)
        self.update(actions.data(),hierarchy(),fail=True)
        self.update(actions.data(),dict(Updates=[dict(ObjectNumber=7,Metadata={})]),fail=True)
        self.update(core.pdf(),dict(Nodes=[dict(Parent=None,Start=1)]),fail=True)

    def test_protected_history_and_encrypted_metadata(self):
        self.update(batch(signed=True), hierarchy(), fail=True)
        source = encrypted(mu.PDF_ENCRYPT_AES_256, 0, batch())
        self.update(source, hierarchy(), password="reader", fail=True)
        saved = self.update(source, hierarchy(), password="owner")
        root = self.read(saved, "owner").trailer["/Root"]["/DPartRoot"]["/DPartRootNode"]
        self.assertEqual(root["/DPM"]["/Label"], "Job")
