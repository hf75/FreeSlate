"""Annex I.2 and I.3. Never import unrecognised declarations as lower versions."""
from io import BytesIO
import subprocess
import unittest
from unittest.mock import patch

from pypdf import PdfReader

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_fdf as fdf
import test_fdf_field_revision as fields
import test_fdf_templates as templates
import test_reference_pages as refs
import test_rotation_revision as rotation


def donors():
    yield templates.source(True,extra=b"/Version /3.0")
    # Keep offsets exact. A three-byte prefix of the longer header is insufficient.
    with patch.object(core,"HEADER",core.HEADER.replace(b"1.7",b"2.01")):
        yield templates.source(True)


class TestInsertionVersions(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    read_fdf=fdf.TestFdf.read
    append=templates.TestFdfTemplates.append
    field_copy=fields.TestFdfFieldRevision.apply
    reference=refs.TestReferencePages.apply
    rotate=rotation.TestRotationRevision.rotate

    def test_only_materialization_rejects_future_page_references(self):
        for source in donors():
            self.assertFalse(self.inspect(source)["VersionCompatibility"]["Supported"])
            for data,selected in ((refs.host(),source),(refs.host(embedded=source),None)):
                preview=self.reference(data,selected)
                self.assertEqual(preview.size,(120,90))
                self.assertNotIn("unavailable",self.warnings)
                self.reference(data,selected,True,fail=b"unsupported PDF version")

    def test_templates_and_button_appearances_check_each_donor_version(self):
        request=templates.pages(templates.page(templates.template(file=b"external")))
        appearance=fields.request(b"/APRef << /N << /Name (Template) /F (external) >> >>")
        mapped=self.out/"external.pdf"
        for source in donors():
            mapped.write_bytes(source)
            self.append(templates.source(True),request,"--source","external",mapped,error=b"unsupported PDF version")
            self.field_copy(fields.button(True),appearance,"--source","external",mapped,error=b"unsupported PDF version")
            self.assertEqual(mapped.read_bytes(),source)
        mapped.write_bytes(templates.source(False))
        self.append(templates.source(True),request,"--source","external",mapped)
        self.assertEqual(len(self.reader.pages),5)
        self.field_copy(fields.button(True),appearance,"--source","external",mapped)
        self.assertIn("/N",self.widget["/AP"])

    def test_fdf_emission_requires_a_supported_declaration(self):
        for source in donors():
            self.source.write_bytes(source)
            target=self.out/"unsupported.fdf"
            proc=subprocess.run([*core.CHECK,"inspect",self.source,"--fdf-out",target],
                                capture_output=True,timeout=30)
            self.assertNotEqual(proc.returncode,0)
            self.assertIn(b"unsupported PDF version",proc.stderr)
            self.assertEqual(self.source.read_bytes(),source)
            self.assertFalse(target.exists())
        for modern in (False,True):
            source=templates.source(modern)
            target=self.out/("modern.fdf" if modern else "legacy.fdf")
            self.inspect(source,"--fdf-out",target)
            data=self.read_fdf(target.read_bytes())
            self.assertEqual(data["Version"],"2.0" if modern else "1.7")
            self.assertEqual(data["Fields"][0]["Name"],"given")

    def test_explicit_mixed_edition_insertion_never_lowers_the_version(self):
        for version in ("1.7","2.0"):
            source=refs.host(modern=False)
            if version=="1.7":
                source=source.replace(b"%PDF-1.7",b"%PDF-1.4",1)
            donor=checks.base(core.RED,v20=version=="2.0")
            if version=="2.0":
                # A higher supported catalog declaration must also be honoured.
                donor=checks.base(core.RED,{1:doc.catalog(b"/Version /2.0")},True).replace(b"%PDF-2.0",b"%PDF-1.7",1)
            self.reference(source,donor,True,fail=b"Upgrade the output declaration")
            mapped=self.out/"selected.pdf"
            out=self.out/(version+".pdf")
            proc=subprocess.run([*core.CHECK,"refresh-reference",self.source,out,"5",mapped,
                                 "--version="+version],capture_output=True,timeout=60)
            self.assertEqual(self.source.read_bytes(),source)
            self.assertEqual(mapped.read_bytes(),donor)
            self.assertEqual(proc.returncode,0,proc.stderr)
            result=out.read_bytes()
            self.assertTrue(result.startswith(source))
            observed=PdfReader(BytesIO(result),strict=True)
            self.assertEqual(observed.trailer["/Root"]["/Version"],"/"+version)
            self.assertEqual(self.inspect(result)["VersionCompatibility"]["Catalog"],version)
        new=self.reference(refs.host(),checks.base(),True)
        self.assertTrue(new.startswith(b"%PDF-2.0"))

    def test_unknown_dictionary_entries_survive_a_page_revision(self):
        for modern in (False,True):
            source=checks.base(core.RED,{1:doc.catalog(b"/XXPrivate [5 0 R true]"),
                3:doc.page(b"/Resources << >> /XXPrivate 5 0 R"),
                5:b"<< /XXRecord (unchanged) /XXValue 123 >>"},modern)
            revised=self.rotate(source,1,90)
            reader=PdfReader(BytesIO(revised),strict=True)
            self.assertEqual(reader.pages[0]["/Rotate"],90)
            self.assertEqual(reader.pages[0]["/XXPrivate"]["/XXRecord"],"unchanged")
            self.assertEqual(reader.trailer["/Root"]["/XXPrivate"][0].get_object()["/XXValue"],123)
