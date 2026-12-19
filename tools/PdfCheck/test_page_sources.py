"""Named page sources, composed page provenance, and annotation references."""
import json
import subprocess
import unittest
import test_pdf as core
import test_document as doc
import test_fdf_templates as fdf
import test_validation as checks


def bundle(modern,*,body=b"",media=b"/MediaBox [0 0 110 75]",resources=b"/Resources << >>",direct=False,
           label=b"Leaf",also=False):
    data=b"<< /Type /Template "+media+b" "+resources+b" "+body+b" >>"
    obj={} if direct else {5:data}
    value=data if direct else b"5 0 R"
    named=b"/Names << /Pages << /Names [(Cover) 3 0 R] >> /Templates << /Names [("+label+b") "+value
    if also:named+=b" (Other) "+value
    obj[1]=doc.catalog(named+b"] >> >>")
    return checks.base(extra=obj,v20=modern)


class TestPageSources(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate
    append=fdf.TestFdfTemplates.append

    def test_hidden_page_validity_uses_no_inherited_values(self):
        for modern in (False,True):
            self.validate(bundle(modern,body=b"/B null /Parent null"))
            bad=b"/Parent 2 0 R /B [] /Rotate 80 /PieceInfo << >> /Contents [null]"
            data=bundle(modern,body=bad,resources=b"",media=b"",also=True)
            codes=("TemplateParent","TemplateBeads","TemplateResources","TemplateMediaBox",
                   "PageRotation","PageModified","content.array.stream")
            issues=self.validate(data,*codes)
            self.assertEqual(self.report["PageCount"],1)
            for code in codes:
                self.assertEqual(issues[code]["ObjectNumber"],5)
                self.assertIsNone(issues[code]["Page"])
                self.assertEqual(sum(r["Code"]==code for r in self.report["Issues"]),1)
            self.assertEqual(issues["TemplateParent"]["Clause"],"12.7.7" if modern else "12.7.6")

    def test_direct_and_indirect_template_sources_and_page_origin(self):
        for modern in (False,True):
            for direct in (False,True):
                data=bundle(modern,direct=direct,body=b"/Parent null /B null")
                self.validate(data)
                result=json.loads(subprocess.check_output([*core.CHECK,"named-pages",self.source],timeout=30))
                self.assertEqual([(i["Name"],i["Page"],i["ObjectNumber"])for i in result],
                                 [("Cover",1,3),("Leaf",None,0 if direct else 5)])
                request=fdf.pages(fdf.page(fdf.template(name=b"Leaf"),fdf.template(name=b"Cover")),
                                  fdf.page(fdf.template(name=b"Cover")))
                final=self.append(data,request)
                self.validate(final)
                for page,expected in enumerate((None,"Leaf","Cover")):
                    info=self.inspect(final,str(page+1))
                    self.assertEqual(info["Page"]["TemplateInstantiated"],expected)
                    origin=self.reader.pages[page].get("/TemplateInstantiated")
                    self.assertEqual(origin,None if expected is None else "/"+expected)

    def test_template_name_escaping_and_earlier_versions(self):
        label=b"Gr\xfcne Seite /1#x"
        for modern in (False,True):
            request=fdf.pages(fdf.page(fdf.template(name=label)))
            data=bundle(modern,label=label)
            final=self.append(data,request)
            self.assertIn(b"/Gr#C3#BCne#20Seite#20#2F1#23x",final[len(data):])
            self.assertEqual(self.reader.pages[1]["/TemplateInstantiated"],"/Grüne Seite /1#x")
            self.assertEqual(self.inspect(final,"2")["Page"]["TemplateInstantiated"],"Grüne Seite /1#x")
        old=bundle(False,label=label).replace(b"%PDF-1.7",b"%PDF-1.4",1)
        final=self.append(old,request)
        self.assertNotIn("/TemplateInstantiated",self.reader.pages[1])
        self.assertIsNone(self.inspect(final,"2")["Page"]["TemplateInstantiated"])

    def test_annotation_array_tolerates_but_flags_direct_objects(self):
        for modern in (False,True):
            link=b"<< /Type /Annot /Subtype /Link /Rect [0 0 10 5] /Dest [3 0 R /Fit] >>"
            for indirect in (False,True):
                obj={5:link} if indirect else {}
                ref=b"5 0 R" if indirect else link
                obj[3]=doc.page(b"/Resources << >> /Annots ["+ref+b"]")
                data=checks.base(extra=obj,v20=modern)
                issues=self.validate(data,*([] if indirect else ["DirectAnnotation"]))
                if not indirect:self.assertEqual(issues["DirectAnnotation"]["Page"],1)
                self.assertEqual(self.render(data),(255,0,0))
