"""File specification encodings, paths and non-disclosing portability advice."""
import unittest
import test_document as doc
import test_validation as checks
import test_file_specifications as files
from test_pdf_strings import token,unicode_bytes


def directory(modern,rows):
    return checks.base(extra={n:b"<< /Type /Filespec "+row+b" >>"
                              for n,row in enumerate(rows,5)},v20=modern)


class TestFileSpellings(unittest.TestCase):
    setUp=checks.TestValidation.setUp
    validate=checks.TestValidation.validate
    inventory=files.TestSpecifications.inventory

    def test_explicit_unicode_name_selects_path_without_reinterpreting_f(self):
        for modern in (False,True):
            uf=unicode_bytes("Ä/案\\/表/😀.pdf",modern)
            raw=b"/DIR/RAW\x80"
            source=directory(modern,[b"/F "+token(raw)+b" /UF "+token(uf),
                                     b"/F "+token(raw),b"/F (local) /UF ()",
                                     b"/F (https://a.invalid/demo) /FS /URL /UF (description)"])
            self.validate(source)
            first,second,blank,url=sorted(self.inventory(source)["Files"],key=lambda item:item["ObjectNumber"])
            self.assertEqual(bytes.fromhex(first["F"]),raw)
            self.assertTrue(first["Absolute"])
            self.assertEqual(bytes.fromhex(first["Preferred"]),"Ä/案\\/表/😀.pdf".encode())
            self.assertEqual(bytes.fromhex(second["Preferred"]),raw)
            self.assertEqual(blank["Preferred"],"")
            self.assertIsNone(url["Preferred"])
            self.assertIsNone(url["Absolute"])

    def test_file_urls_apply_the_edition_and_exact_component_grammar(self):
        good=[b"https://example.invalid",b"https://example.invalid/two%20words/%7E%23%5B%5D",
              b"ftp://example.invalid:21/a;b/c",b"file:///tmp/%80x.pdf",b"news:group.test",
              b"mailto:x@example.invalid",b"https://example.invalid/a?x=3&y=%2F"]
        recent=[b"https://[2001:db8::1]:443/a?x=1#here",b"http://[vF.a:b]/?q=?",
                b"https://example.invalid/~home",b"https://example.invalid/page.pdf#chapter"]
        bad=[b"https://a.invalid/p[x]",b"https://example.invalid/?[x]",b"http://[]/x",
             b"https://[::1]:x/a",b"https://[v1.]/x",b"https://[::1]x",b"https://a@b@c/x",
             b"https://host:44:55/x",b"https://host:xyz/x",b"https://host.invalid/p#one#two",
             b"https://host.invalid/unsafe\\a",b"foo:unescaped|vertical",b"https:///p",
             b"https:relative",b"https://host.invalid/a%",b"https://host.invalid/a%7",b"1:bad"]
        def entries(values):
            return [b"/FS /URL /F "+token(v) for v in values]
        for modern in (False,True):
            self.validate(directory(modern,entries(good+(recent if modern else []))))
            wrong=bad+([] if modern else recent)
            self.validate(directory(modern,entries(wrong)),"attachment.url")
            issues=[item for item in self.report["Issues"] if item["Code"]=="attachment.url"]
            self.assertEqual({i["ObjectNumber"] for i in issues},set(range(5,5+len(wrong))))
            self.assertTrue(all(i["Clause"]=="7.11.5" and "example.invalid" not in i["Message"] for i in issues))

    def test_advice_on_case_short_names_and_extensions_is_legacy_only(self):
        examples=[b"/D/PLAN.PDF",b"/D/plan.pdf",b"/D/EXAMPLEx.PDF",b"/D/EXAMPLEy.PDF",b"/D/.P.D.F"]
        for modern in (False,True):
            self.validate(directory(modern,[b"/F "+token(v) for v in examples]))
            advice=[i for i in self.report["PortabilityAdvice"] if i["Clause"]=="7.11.2.3"]
            self.assertEqual({i["Code"] for i in advice},set() if modern else
                             {"PortableFileCase","PortableFilePrefix","PortableFileCharacters","PortableFileExtension"})
            self.assertNotIn("PLAN",str(advice))
            self.assertNotIn("EXAMPLE",str(advice))
            unique=[b"/A/EXAMPLEX.PDF",b"/B/EXAMPLEY.PDF",b"SUMMARY_1"]
            self.validate(directory(modern,[b"/F "+token(v) for v in unique]))
            self.assertFalse(any(i["Clause"]=="7.11.2.3" for i in self.report["PortabilityAdvice"]))

    def test_untyped_dictionary_and_legacy_name_recommendations(self):
        for modern in (False,True):
            data=checks.base(extra={1:doc.catalog(b"/OpenAction << /S /GoToR /D [0 /Fit] /F << /F (PLAN.PDF) >> >>"),
                                    5:b"<< /Type /Filespec /DOS (BACKUP.PDF) >>"},v20=modern)
            self.validate(data)
            notes={x["Code"] for x in self.report["PortabilityAdvice"] if x["Clause"]=="7.11.3"}
            self.assertEqual(notes,{"FileSpecificationType","UnicodeFileName","GenericFileName"})
