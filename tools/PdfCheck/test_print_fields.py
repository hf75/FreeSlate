"""Non-interactive forms in page content, PDF 1.7/2.0 14.8.5.6 and PDF 2.0 12.7.9."""
import unittest

import test_pdf as core
import test_document as doc
import test_tagged as tagged
import test_tagged_reading as reading
import test_validation as checks
import test_linked_editions as linked


def example(modern=True):
    # The first mark is a drawn check box. Only the logical structure
    # supplies its accessible name and its checked state.
    body = (b"/Form << /MCID 0 >> BDC 10 54 16 16 re S 11 62 m 17 56 l 25 68 l S EMC "
            b"/Form << /MCID 1 >> BDC BT /F 14 Tf 32 54 Td (North) Tj ET EMC "
            b"/Form << /MCID 2 >> BDC 10 20 20 15 re S EMC")
    case = b"Checked" if modern else b"checked"
    return checks.base(body,{
        1:doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >> /Lang (en)"),
        3:doc.page(b"/Resources << /Font << /F 10 0 R >> >> /StructParents 0"),
        5:b"<< /Type /StructTreeRoot /K 6 0 R /RoleMap << /Printed /Form >> "
          b"/ClassMap << /Box << /O /PrintField /Role /cb /Desc (Receive news) >> >> "
          b"/ParentTree << /Nums [0 [7 0 R 8 0 R 9 0 R]] >> >>",
        6:b"<< /S /Document /P 5 0 R /K [7 0 R 8 0 R 9 0 R] >>",
        7:b"<< /Pg 3 0 R /P 6 0 R /S /Printed /K 0 /C /Box /A << /O /PrintField /"+case+b" /on >> >>",
        8:b"<< /Pg 3 0 R /P 6 0 R /S /Form /K 1 /Alt (City) /A << /O /PrintField /Role /tv >> >>",
        9:b"<< /Pg 3 0 R /P 6 0 R /S /Form /K 2 /A << /O /PrintField /Role /rb /Desc (Second) >> >>",
        10:b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
    },v20=modern)


class TestPrintFields(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    diagnostics = tagged.TestTagged.diagnostics
    audit = linked.TestLinkedEditions.audit

    def fields(self,data):
        self.info = self.inspect(data,"--assistive")
        self.assertEqual(self.info["Fields"],[])
        return self.info["AssistiveContent"]["PrintFields"]

    def test_graphic_and_text_controls_are_read_only_in_structural_order(self):
        for modern in (False,True):
            data = example(modern)
            fields = self.fields(data)
            self.assertEqual(self.info["PrintFieldPages"],[1])
            self.assertEqual([(x["ObjectNumber"],x["Field"]["Kind"],x["Name"],x["Field"]["Checked"]) for x in fields],
                             [(7,"CheckBox","Receive news","on"),(8,"Text","City",None),(9,"RadioButton","Second","off")])
            self.assertTrue(all(x["Field"]["ReadOnly"] for x in fields))
            self.assertEqual(fields[1]["Value"],"North")
            self.assertEqual(self.info["AssistiveContent"]["Text"],"North")
            self.assertEqual((fields[1]["Start"],fields[1]["Length"]),(0,5))
            self.assertEqual(self.info["Structure"][0]["Children"][0]["PrintField"]["Role"],"cb")
            self.assertFalse(any(c.startswith("structure.printField") for c in self.diagnostics(data)))

    def test_pdf20_list_box_and_nonstandard_owner_keep_namespace_and_values(self):
        data = reading.simple(b"/Span << /MCID 0 /ActualText <FEFF0058D83DDE000059> >> BDC EMC",
            role=b"Form",leaf=b"/A << /O /NSO /NS 8 0 R /Role /lb /Desc (City) >>",
            root=b"/Namespaces [8 0 R]",more={8:b"<< /NS (urn:fields) >>"})
        item, = self.fields(data)
        self.assertEqual((item["Field"]["Kind"],item["Field"]["Namespace"]),("ListBox","urn:fields"))
        self.assertEqual((item["Value"],item["Length"]),("X\U0001f600Y",4))
        self.assertNotIn("structure.printField.role",self.diagnostics(data))

    def test_role_state_case_and_owner_validation(self):
        for modern in (False,True):
            for entry,code in ((b"/Role /bogus","role"),(b"/Role (cb)","role"),
                            (b"/Role /cb /checked /yes","state"),(b"/Desc /Button","description")):
                data = reading.simple(role=b"Form",leaf=b"/A << /O /PrintField "+entry+b" >>",modern=modern)
                self.assertIn("structure.printField."+code,self.diagnostics(data))
            data = reading.simple(role=b"Form",leaf=b"/A << /O /PrintField /Role /lb >>",modern=modern)
            self.assertEqual("structure.printField.role" in self.diagnostics(data),not modern)
        for owner in (b"Layout",b"Artifact",b"List",b"Table"):
            data = reading.simple(role=b"Form",leaf=b"/A << /O /"+owner+b" /Role /cb >>")
            self.assertIn("structure.printField.owner",self.diagnostics(data))
            self.assertFalse(self.fields(data))
        misplaced = reading.simple(leaf=b"/A << /O /PrintField /Role /tv >>")
        self.assertIn("structure.printField.element",self.diagnostics(misplaced))
        self.assertFalse(self.fields(misplaced))

    def test_check_key_aliases_default_and_direct_attribute_precedence(self):
        inherited = b"/ClassMap << /Button << /O /PrintField /Role /cb /Desc (author) /checked /on >> >>"
        data = reading.simple(role=b"Form",leaf=b"/C /Button /A << /O /PrintField /Checked /neutral /Desc (local) >>",
                              root=inherited)
        item, = self.fields(data)
        self.assertEqual((item["Field"]["Checked"],item["Name"]),("neutral","local"))
        for modern in (False,True):
            data = reading.simple(role=b"Form",leaf=b"/A << /O /PrintField /Role /rb /checked /on >>",modern=modern)
            self.assertEqual(self.fields(data)[0]["Field"]["Checked"],"on")
            self.audit(data)
            self.assertEqual(any(x["Key"]=="checked" for x in self.report["DeprecatedFeatures"]),modern)

    def test_no_inheritance_from_parent_and_no_cross_owner_merge(self):
        data = reading.simple(role=b"Form",leaf=b"/A [<< /O /PrintField /Role /pb >> << /O /Other /Role /tv /Desc (vendor) >>]")
        item, = self.fields(data)
        self.assertEqual((item["Field"]["Role"],item["Name"]),("pb",""))
        parent = {6:b"<< /S /Document /P 5 0 R /A << /O /PrintField /Role /cb >> /K 7 0 R >>"}
        data = reading.simple(role=b"Form",more=parent)
        self.assertEqual(self.fields(data),[])
        self.assertEqual(self.info["PrintFieldPages"],[])
