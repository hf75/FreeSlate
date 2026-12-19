"""ISO 32000, 14.7. Iteration over structural, content and reverse edges."""
import hashlib
import io
import json
import subprocess
import unittest

from pypdf import PdfReader
from pypdf.generic import ArrayObject
import test_document as doc
import test_pdf as core
import test_tagged_reading as tagged
import test_validation as diag


def hierarchy(count, modern, cycle=False):
    last = 5 + count
    items = {
        5: b"<< /Type /StructTreeRoot /K [6 0 R] /IDTree << /Names [(leaf) %d 0 R] >> "
           b"/ParentTree << /Nums [0 [ %d 0 R ]] >> >>" % (last, last),
        last: b"<< /P %d 0 R /S /P /ID (leaf) /ActualText (Hello) /Pg 3 0 R /K %s >>"
              % (last - 1, b"[0 6 0 R]" if cycle else b"0"),
    }
    next_array = last + 1
    for i in range(6, last):
        kid = b"%d 0 R" % (i + 1)
        if i % 2:
            kid = b"[" + kid + b"]"
            if i % 7 == 0:
                items[next_array] = kid
                kid = b"%d 0 R" % next_array
                next_array += 1
        role = b"/Document /A << /O /Layout /WritingMode /TbRl >>" if i == 6 else b"/Div"
        items[i] = b"<< /P %d 0 R /S %s /K %s >>" % (i - 1, role, kid)
    return tagged.simple(modern=modern, more=items)


def digest(value):
    return hashlib.sha256(value.encode()).hexdigest().upper()


class TestStructureDepth(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def read(self, data, command, *args):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, command, self.source, *args], capture_output=True, timeout=60)
        self.assertEqual(proc.returncode, 0, proc.stderr[:800])
        return json.loads(proc.stdout)

    def test_deep_order_and_reverse_edges(self):
        count = 2049
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = hierarchy(count, modern)
                self.validate(data)
                tree = PdfReader(io.BytesIO(data), strict=True).root_object["/StructTreeRoot"]
                parent = -1
                child = tree["/K"]
                rows = []
                for i in range(count):
                    node = (child[0] if isinstance(child, ArrayObject) else child).get_object()
                    obj = node.indirect_reference.idnum
                    self.assertEqual(node.raw_get("/P").idnum, 5 if i == 0 else parent)
                    ident = node["/ID"].original_bytes.hex().upper() if "/ID" in node else "-"
                    rows.append(f"E {parent} {obj} {ident}\n")
                    parent, child = obj, node["/K"]
                self.assertEqual(child, 0)
                self.assertEqual(tree["/ParentTree"]["/Nums"][1][0].idnum, parent)
                rows.append(f"M {parent} 1 -1 0\n")
                audit = self.read(data, "structure-audit", "--reading")
                self.assertEqual(audit, dict(elements=count, sequences=1, objects=0, ids=1,
                    parents=1, unresolved=0, order=digest("".join(rows) + "end\n" * count),
                    reverse=digest(f"0 0 {parent}\n"), pages=[digest("Hello")]))
                options = self.out / "style.json"
                options.write_text(json.dumps({"Objects": [parent], "Attributes": ["WritingMode"]}))
                layout = self.read(data, "structure-layout", options)
                self.assertEqual(len(layout["Elements"]), 1)
                style = layout["Elements"][0]
                self.assertEqual((style["Depth"], style["Values"]["WritingMode"]), (count - 1, "TbRl"))

    def test_inspection_has_complete_edges_even_with_bounded_preview(self):
        for count in (12, 513):
            data = hierarchy(count, True)
            result = self.read(data, "inspect", "1", "--assistive")
            self.assertEqual(result["LogicalText"], "Hello")
            self.assertEqual(result["StructureTruncated"], count > 96)
            nested = result["Structure"]
            for i in range(min(count, 97)):
                self.assertEqual(nested[0]["ObjectNumber"], 6 + i)
                nested = nested[0]["Children"]
            if count <= 96:
                self.assertIsNone(result["FlatStructure"])
                self.assertEqual(nested[0]["MarkedContentId"], 0)
                continue
            self.assertEqual(nested, [])
            flat = result["FlatStructure"]
            self.assertEqual(len(flat), count + 1)
            for i, position in enumerate(flat):
                self.assertEqual(position["Depth"], i)
                self.assertEqual(position["Index"], i)
                self.assertEqual(position["ParentIndex"], None if i == 0 else i - 1)
                self.assertEqual(position["Element"]["Children"], [])
            self.assertEqual(flat[-1]["Element"]["MarkedContentId"], 0)
            self.assertEqual(flat[-2]["Element"]["IdHex"], "6C656166")

    def test_deep_cycle_is_a_structural_violation(self):
        self.validate(hierarchy(1025, True, cycle=True), "structure.cycle")

    def test_null_entries_are_absent_in_the_hierarchy(self):
        for modern in (False, True):
            leaf = b"/ActualText (Hello) /Ref 8 0 R /NS 8 0 R /Phoneme 8 0 R /PhoneticAlphabet 8 0 R"
            root = b"/Namespaces 8 0 R /ParentTreeNextKey 8 0 R /PronunciationLexicon 8 0 R"
            more = {8: b"null", 6: b"<< /S /Document /P 5 0 R /Pg 8 0 R /K [7 0 R 9 0 R] >>",
                    9: b"<< /S /Div /P 6 0 R /K 8 0 R >>"}
            data = tagged.simple(modern=modern, root=root, leaf=leaf, more=more)
            self.validate(data)
            result = self.read(data, "inspect")
            self.assertEqual(result["LogicalText"], "Hello")
            self.assertEqual(result["Structure"][0]["Children"][1]["Children"], [])
            self.assertEqual(result["Structure"][0]["Page"], 1)
