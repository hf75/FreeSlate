"""13.5. Exact UTF-8 slideshow keys and file references."""
import unittest
import test_pdf as core
import test_validation as checks
import test_media_resources as media
from test_associated import spec, attachment
from test_navigation_validation import pdf


def deck(modern=True,root=b"<c3a9>",last=None,extra=None):
    # The first key is an e followed by a combining acute accent. The second
    # is the precomposed character. PDF name trees compare their bytes.
    return pdf(b"/Names << /AlternatePresentations << /Names [(Deck) 5 0 R] >> >>",v20=modern,extra={
        5:b"<< /Type /SlideShow /Subtype /Embedded /StartResource "+root+b" /Resources << /Kids [6 0 R 7 0 R] >> >>",
        6:b"<< /Limits [<65cc81> <65cc81>] /Names [<65cc81> 8 0 R] >>",
        7:b"<< /Limits [<c3a9> <c3a9>] /Names [<c3a9> 10 0 R] >>",
        8:spec(b"first",9),9:attachment(b"decomposed"),10:last or spec(b"second",11),
        11:attachment(b"precomposed"),**(extra or {})})


class TestSlideRoots(unittest.TestCase):
    setUp=core.TestImport.setUp
    command=media.TestMediaResources.command
    validate=checks.TestValidation.validate

    def test_slide_resource_index_preserves_utf8_identity(self):
        for modern in (False,True):
            for key,token,number,expected in [("\u00e9",b"<c3a9>",10,b"precomposed"),
                                                ("e\u0301",b"<65cc81>",8,b"decomposed")]:
                source=deck(modern,token)
                self.validate(source)
                path=self.out/f"item-{number}-{modern}.bin"
                slide,=self.command(source,"alternate","0",key,path)
                self.assertEqual((slide["StartResource"],slide["Root"]["Name"]),(key,key))
                self.assertEqual(slide["Root"]["ObjectNumber"],number)
                self.assertEqual(path.read_bytes(),expected)
            self.validate(deck(modern,b"<c389>"),"media.parameter")
            self.command(deck(modern,b"<c389>"),"alternate",fail=True)

    def test_slide_embedded_file_advice_and_typed_resource(self):
        for modern in (False,True):
            # Keep the independent EF edge required by 7.11.4.1 in PDF 2.0.
            source=deck(modern,last=attachment(b"single"),extra={11:spec(b"alias",10)})
            self.validate(source)
            advice={i["Code"] for i in self.report["PortabilityAdvice"]}
            self.assertEqual("SlideShowFileSpec" in advice,modern)
            path=self.out/f"direct-{modern}.bin"
            slide,=self.command(source,"alternate","0","\u00e9",path)
            self.assertEqual(path.read_bytes(),b"single")
            self.assertEqual(slide["Root"]["Type"],"EmbeddedFile")
            for value in [b"<< /Type / >>",b"<< /F (unused) >>"]:
                source=deck(modern,last=value,extra={11:b"null"})
                self.validate(source,"media.resourceType")
                self.command(source,"alternate",fail=True)
