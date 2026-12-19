"""7.2 and 7.3. Lexical forms, edition-specific identifiers and indirect chains."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
from test_annex_updates import change, rows
import test_annex_updates as note_tests
from test_file_syntax import packed
import test_object_comparison as compare_tests


def ref(number):
    return b"%d 0 R" % number


def aliases(count, modern=True, last=None):
    """Object 4 refers through count loose objects to the actual content stream."""
    end = count+4
    other = {i:ref(i+1) for i in range(4,end)}
    other[end] = last if last is not None else core.stream(core.RED)
    return checks.base(extra=other,v20=modern)


def spell(number,generation,modern=True,upgrade=False):
    """Keep xref rows fixed width while varying both syntax occurrences."""
    signature = number + b" " + generation
    content = {1:doc.catalog(b"/Version /2.0" if upgrade else b""),
               3:doc.page(b"/Resources << >>").replace(b"4 0 R",signature+b" R")}
    data = checks.base(extra=content,v20=modern or upgrade)
    data = data.replace(b"4 0 obj",signature+b" obj",1)
    if upgrade: data = data.replace(b"%PDF-2.0",b"%PDF-1.7",1)
    return data[:data.index(b"\nstartxref\n")] + b"\nstartxref\n%d\n%%%%EOF\n" % (data.index(b"\nxref\n")+1)


class TestLexicalEdges(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate
    amend = note_tests.TestAnnexUpdates.amend
    compare = compare_tests.TestObjectComparison.compare

    def test_raw_name_portability_preserves_identity(self):
        for modern in (False,True):
            escaped = checks.base(extra={5:b"[/#01#7F#C3#A4#FF /#20 /#23 /~]"},v20=modern)
            raw = checks.base(extra={5:b"[/\x01\x7f\xc3\xa4\xff /#20 /#23 /~]"},v20=modern)
            self.validate(escaped)
            self.assertFalse(self.report["PortabilityAdvice"])
            self.validate(raw)
            message, = self.report["PortabilityAdvice"]
            self.assertEqual((message["Code"],message["Clause"],message["ObjectNumber"],message["Severity"]),
                             ("RawNameByte","7.3.5",5,"Advice"))
            self.assertTrue(self.compare(raw,escaped,[[5,5]])[0]["Equal"])
            # Text normalization must never collapse distinct dictionary keys.
            pair = b"<< /#C3#A4 /A /a#CC#88 /B >>"
            self.validate(checks.base(extra={5:pair},v20=modern))
            self.validate(checks.base(extra={5:pair.replace(b"/a#CC#88",b"/\xc3\xa4")},v20=modern),"DuplicateKey")

    def test_loose_references_and_null_chain(self):
        for count in (1,2,128,4096):
            data = aliases(count)
            self.validate(data)
            self.assertEqual(self.report["ObjectsExamined"],4+count)
            self.assertEqual(self.render(data),(255,0,0))
        data = checks.base(extra={5:ref(6),6:ref(999)},v20=True)
        self.validate(data)
        self.assertTrue(self.compare(data,checks.base(extra={5:b"null"},v20=True),[[5,5]])[0]["Equal"])

    def test_catalog_upgrade_through_indirect_reference(self):
        data = checks.base(extra={1:ref(5),5:ref(6),6:doc.catalog(b"/Version /2.0")},v20=True)
        data = data.replace(b"%PDF-2.0",b"%PDF-1.7",1)
        self.validate(data)
        self.assertEqual(self.report["EffectiveVersion"],"2.0")
        self.assertEqual(self.render(data),(255,0,0))

    def test_alias_cycles_and_compressed_reference_are_rejected(self):
        for count in (0,1,128):
            issues = self.validate(aliases(count,last=ref(4)),"ReferenceCycle")
            self.assertIn(issues["ReferenceCycle"]["ObjectNumber"],range(4,5+count))
        # The PDF 2.0 clarification excludes compressed object bodies.
        self.validate(packed(True,b"7 0 8 6 ",b"1 0 R 90"),"CompressedValue")

    def test_alias_retains_target_when_deleting_a_note(self):
        item = b"<< /Type /Annot /Subtype /Text /Rect [20 30 40 50] /NM (n) /Contents (keep) >>"
        data = checks.base(v20=True,extra={3:doc.page(b"/Resources << >> /Annots [7 0 R]"),
                                          5:ref(6),6:ref(7),7:item})
        # The retained alias from object 6 prevents freeing slot 7.
        saved = self.amend(data,dict(NoteChanges=[change(0)]))
        entries = dict(rows(saved))
        self.assertIn(3,entries)
        self.assertTrue(set(entries).isdisjoint((5,6,7)))
        self.assertTrue(all(x["Equal"] for x in self.compare(data,saved,[[5,5],[6,6],[7,7]])))
        self.assertEqual(self.render(saved),(255,0,0))

    def test_decimal_identifier_rules_depend_on_effective_edition(self):
        for number,generation in ((b"04",b"0"),(b"+4",b"0"),(b"4",b"00"),(b"4",b"+0")):
            with self.subTest(object=number,generation=generation):
                legacy = spell(number,generation,False)
                self.validate(legacy)
                self.assertEqual(self.render(legacy),(255,0,0))
                self.assertIn("IdentifierSpelling",{i["Code"] for i in self.report["PortabilityAdvice"]})
                for upgrade in (False,True):
                    data = spell(number,generation,upgrade=upgrade)
                    self.validate(data,"ReferenceSyntax","ObjectNumber")
                    self.assertEqual(self.render(data),(255,0,0))
        self.validate(spell(b"4",b"0"))
        for raw in (b"4.0 0 R",b"4 65536 R"):
            self.validate(checks.base(extra={5:b"["+raw+b"]"},v20=True),"ReferenceSyntax")

    def test_numeric_type_and_wide_integer_survive_template_copy(self):
        import test_fdf_templates as templates
        from pypdf.generic import FloatObject, NumberObject

        # A foreign page's property list is transplanted to a new reference
        # namespace. Generated operands must remain typed after reopening.
        original = (b"[+00042 42. -.0 9007199254740992 9007199254740993 "
                    b"-123456789012345678901234567890 .125]")
        for modern in (False,True):
            source = checks.base(extra={1:doc.catalog(b"/Names << /Pages << /Names [(Cover) 3 0 R] >> >>"),
                3:doc.page(b"/Resources << /Properties << /Custom 5 0 R >> >>"),
                5:b"<< /Numbers "+original+b" >>"},v20=modern)
            path = self.out/"external.pdf"
            path.write_bytes(source)
            request = templates.pages(templates.page(templates.template(name=b"Cover",file=b"named")))
            saved = templates.TestFdfTemplates.append(self,checks.base(v20=modern),request,"--source","named",path)
            self.assertEqual(source,path.read_bytes())
            form = self.reader.pages[-1]["/Resources"]["/XObject"]["/T0"]
            target = form["/Resources"]["/Properties"]["/Custom"]
            values = target["/Numbers"]
            self.assertEqual([type(x) for x in values],[NumberObject,FloatObject,FloatObject,
                                                       NumberObject,NumberObject,NumberObject,FloatObject])
            self.assertEqual(list(values),[42,42.0,0.0,9007199254740992,9007199254740993,
                                           -123456789012345678901234567890,0.125])
            result, = self.compare(source,saved,[[5,target.indirect_reference.idnum]])
            self.assertTrue(result["Equal"])

    def test_table_three_escape_width_and_delimiter_bytes(self):
        # A short octal sequence stops on a non-octal. Three digits disambiguate
        # an immediately following octal digit. The fourth remains ordinary data.
        values = [(br"(\1X\23Y\345Z\1234\008\779)",b"\x01X\x13Y\xe5ZS4\0"+b"8?9"),
                  (br"(\777\400\0178\0075)",b"\xff\x00\x0f8\x075"),
                  (br"(\n\r\t\b\f\(\)\\\q)",b"\n\r\t\b\f()\\q"),
                  (b"(<ab> /#40 %\x00A(B(C))D)",b"<ab> /#40 %\x00A(B(C))D"),
                  (b"()",b""),(b"< \t\n\r\0\f>",b"")]
        for modern in (False,True):
            left = checks.base(extra={i:a for i,(a,b) in enumerate(values,5)},v20=modern)
            right = checks.base(extra={i:b"<"+b.hex().encode()+b">" for i,(a,b) in enumerate(values,5)},v20=modern)
            self.validate(left)
            result = self.compare(left,right,[[i,i] for i in range(5,5+len(values))])
            self.assertEqual([x["Equal"] for x in result],[True]*len(values))
