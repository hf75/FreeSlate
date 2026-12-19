"""Form dictionaries and inherited resource identities from Table 95/93."""
import unittest

import test_pdf as core
import test_validation as checks
import test_program_resources as program
from test_type_extra import GREEN
from test_graphics_resources import resource


class TestFormObjects(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    audit = program.TestProgramResources.audit

    def codes(self, data, obj=5):
        reported = self.audit(data)
        return {code for _, owner, code in reported if owner == obj}

    def test_form_keys_without_structure_tree(self):
        for modern in (False, True):
            for program_bytes in (b"/R Do", b"q Q"):
                def names(more):
                    item = program.form(core.RED, more=more)
                    return self.codes(resource(item, modern=modern, content=program_bytes,
                                               extra={6:b"null", 7:b"0"}))
                for key in (b"/StructParent", b"/StructParents"):
                    for value in (b" -1", b" 1.0", b" (one)"):
                        self.assertIn("content.form.parent", names(key+value))
                conflict = names(b"/StructParent 7 0 R /StructParents 3")
                self.assertIn("structure.parentConflict",conflict)
                for args in (b"/StructParent 7 0 R /StructParents 6 0 R",
                             b"/StructParents 7 0 R /StructParent null"):
                    self.assertFalse({"structure.parentConflict", "content.form.parent"} & names(args))

    def test_detached_form_contract(self):
        for modern in (False, True):
            item = program.form(b"", more=b"/Name (R) /Metadata 6 0 R /Group << /S /Test /I 1 >>")
            codes = self.codes(checks.base(b"", {5:item, 6:core.stream(b"", b"")}, modern))
            self.assertTrue({"content.form.name","content.form.metadata","group.type","group.flags"} <= codes, codes)
            good = program.form(b"", more=b"/Name /R /Group << /S /Transparency /I true >>")
            self.assertFalse({"content.form.name","group.type","group.flags"} &
                             self.codes(checks.base(b"", {5:good}, modern)))

    def test_form_name_pdf10(self):
        def sample(name, version):
            return resource(program.form(b"", more=name), content=b"/R Do").replace(b"%PDF-1.7",b"%PDF-"+version,1)
        self.assertIn("content.form.name",self.codes(sample(b"",b"1.0")))
        self.assertNotIn("content.form.name",self.codes(sample(b"",b"1.1")))
        self.assertIn("content.form.binding",self.codes(sample(b"/Name /Other",b"1.0")))
        self.assertFalse({"content.form.binding","content.form.name"} & self.codes(sample(b"/Name /R",b"1.0")))

    def test_legacy_form_shared_resource_name(self):
        for version in (b"1.1", b"1.2", b"1.7"):
            def sample(key):
                child = program.block(b"0 1 0")
                local = b"<< /XObject << /" + key + b" 6 0 R >> >>"
                page = program.doc.page(b"/Resources << /XObject << /R 5 0 R /Sub 6 0 R >> >>")
                return checks.base(b"/R Do",{3:page,5:program.form(b"/Sub Do",local),6:child}).replace(
                    b"%PDF-1.7",b"%PDF-"+version,1)
            self.assertNotIn("content.form.alias",self.codes(sample(b"Sub")))
            self.assertEqual(self.render(sample(b"Sub")),GREEN)
            bad = sample(b"New")
            if version == b"1.1":
                self.assertIn("content.form.alias",self.codes(bad))
                self.assertEqual(self.render(bad),GREEN)
            else:
                self.assertIn("content.resource",self.codes(bad))
                self.assertNotIn("content.form.alias",self.codes(bad))
