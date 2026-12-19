"""The two EC3 statements on wrapper membership have different wording."""
import unittest
import test_pdf as core
import test_document as doc
import test_validation as checks
import test_attachment_validation as links
from test_associated import attachment,spec


class TestWrapperMembers(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate

    def test_exact_initial_payload_with_additional_files(self):
        for other in (False,True):
            def sample(config):
                extra={7:spec(b"extra",8),8:attachment(b"extra")} if other else {}
                return links.member(b"/AFRelationship /EncryptedPayload /EP << /Subtype /Example >>",
                    attachment(b"example",b"/Params << /ModDate (D:20240501) >>"),extra=extra,
                    config=b"/AF [5 0 R] /Collection << /D (key) /View /H "+config+b" >>",
                    tree=b"(key) 5 0 R"+(b" (private-name) 7 0 R" if other else b""))
            with self.subTest(other=other):
                data=sample(b"")
                self.validate(data)
                notes=[a for a in self.report["PortabilityAdvice"] if a["Code"]=="WrapperMembers"]
                self.assertEqual(len(notes),int(other))
                if other:
                    self.assertEqual(notes[0]["Clause"],"12.3.5.1")
                    self.assertNotIn("private-name",str(notes))
                collection=self.inspect(data)["Collection"]
                self.assertEqual((collection["InitialItemId"],collection["Layout"],len(collection["Items"])),(0,"H",1+int(other)))
