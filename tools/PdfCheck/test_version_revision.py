"""Catalog upgrades and per-prefix extension replacements in an incremental save."""
import unittest
from cryptography.hazmat.primitives.asymmetric import ec
import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_incremental_copy as saves
from test_access_rights import encrypted
from test_editions import example,extensions
from test_file_syntax import appendix
from test_pdf_origin import stream_index
from test_signatures import signed
from test_validation import base


def spec(prefix="pdfa",level=3,basis="1.7",url=None,revision=None,array=False):
    return dict(Prefix=prefix,BaseVersion=basis,ExtensionLevel=level,ExtensionRevision=revision,
                DocumentationUrl=url,InArray=array)


class TestVersionRevision(unittest.TestCase):
    setUp=core.TestImport.setUp
    amend=saves.TestIncrementalCopy.amend
    validate=saves.TestIncrementalCopy.validate
    read=saves.TestIncrementalCopy.read
    inspect=doc.TestDocument.inspect

    def unverified(self,result):
        self.assertEqual(result["Outcome"],"Incomplete")
        self.assertFalse(result["Completed"])
        self.assertEqual({i["Code"] for i in result["Issues"]},{"UnverifiedExtension"})

    def test_raise_effective_version_without_rewriting_history(self):
        for origin,target in [("1.0","1.4"),("1.3","1.6"),("1.6","1.7"),("1.7","2.0")]:
            with self.subTest(origin=origin,target=target):
                data=example(origin.encode())
                saved=self.amend(data,dict(TargetVersion=target))
                self.assertTrue(saved.startswith(data))
                info=self.inspect(saved)
                self.assertEqual(info["VersionCompatibility"]["Header"],origin)
                self.assertEqual(info["VersionCompatibility"]["Catalog"],target)
                self.assertEqual([r["ByteLength"] for r in info["Revisions"]],[len(data),len(saved)])
                reader=self.read(saved)
                self.assertEqual(reader.trailer["/Root"]["/Version"],"/"+target)
                if target=="2.0":
                    self.assertTrue(all(len(item.original_bytes)>=16 for item in reader.trailer["/ID"]))
                self.assertEqual(self.validate(saved)["Outcome"],"NoViolationsDetected")
                self.assertEqual(self.amend(saved,dict(TargetVersion=target)),saved)
                self.amend(saved,dict(TargetVersion=origin),fail=True)

    def test_upgrade_combines_with_features_of_the_new_version(self):
        data=example(b"1.3")
        change=dict(Pages=[dict(Page=1,UserUnit=2,Rotation=90)],
                    Metadata=dict(Titles={"x-default":"Page scale"}))
        self.amend(data,change,fail=True)
        saved=self.amend(data,dict(change,TargetVersion="2.0"))
        reader=self.read(saved)
        self.assertEqual(reader.pages[0]["/UserUnit"],2)
        self.assertEqual(reader.pages[0].rotation,90)
        self.assertIn("/Metadata",reader.trailer["/Root"])
        self.assertNotIn("/Info",reader.trailer)
        self.assertEqual(self.inspect(saved)["Title"],"Page scale")
        self.assertEqual(self.validate(saved)["RevisionCount"],2)

    def test_extension_updates_keep_other_prefixes_and_promote_to_an_array(self):
        source=extensions(b"/TEST << /BaseVersion /1.6 /ExtensionLevel 1 >>")
        single=self.amend(source,dict(ExtensionUpdates=[spec()]))
        root=self.read(single).trailer["/Root"]
        self.assertEqual(root["/Extensions"]["/TEST"]["/ExtensionLevel"],1)
        self.assertEqual(root["/Extensions"]["/pdfa"]["/BaseVersion"],"/1.7")
        url="https://example.invalid/manual%20file.pdf"
        updates=[spec("TEST",2,url=url),spec(url=url,revision="ä 2"),
                 spec(level=4,basis="2.0",url=url+"#term")]
        # URL becomes mandatory on all declarations, including carried entries.
        self.amend(single,dict(TargetVersion="2.0",ExtensionUpdates=updates[1:]),fail=True)
        saved=self.amend(single,dict(TargetVersion="2.0",ExtensionUpdates=updates))
        report=self.inspect(saved)
        self.assertEqual(report["Version"],"2.0")
        self.assertEqual(len(report["Revisions"]),3)
        declarations=report["DeveloperExtensions"]
        self.assertEqual({(item["Prefix"],item["ExtensionLevel"],item["InArray"]) for item in declarations},
                         {("TEST",2,False),("pdfa",3,True),("pdfa",4,True)})
        self.assertEqual([d["ExtensionRevision"] for d in declarations if d["Prefix"]=="pdfa"],["ä 2",None])
        self.unverified(self.validate(saved))

    def test_extension_changes_on_a_stream_index(self):
        data=stream_index()
        item=spec(basis="2.0",url="https://example.invalid/extension",array=True)
        saved=self.amend(data,dict(ExtensionUpdates=[item]))
        info=self.inspect(saved)
        self.assertEqual([r["CrossReferenceKind"] for r in info["Revisions"]],["Stream","Stream"])
        self.assertTrue(info["DeveloperExtensions"][0]["InArray"])
        self.unverified(self.validate(saved))

    def test_invalid_upgrade_never_creates_a_destination(self):
        for data,edits in [
                (example(b"1.2"),dict(TargetVersion="1.3")),
                (example(b"1.7"),dict(TargetVersion="2.1")),
                (example(b"1.6",b"/Version /2.0"),dict(TargetVersion="1.7")),
                (example(b"1.7"),dict(ExtensionUpdates=[spec(array=True)])),
                (example(b"1.7"),dict(ExtensionUpdates=[spec(prefix="Type")])),
                (example(b"1.7"),dict(ExtensionUpdates=[spec(prefix="LONGER")])),
                (example(b"1.7"),dict(ExtensionUpdates=[spec(basis="2.0")])),
                (example(b"1.7"),dict(ExtensionUpdates=[spec(level=None)])),
                (example(b"2.0"),dict(ExtensionUpdates=[spec()])),
                (example(b"2.0"),dict(ExtensionUpdates=[spec(url="http://example.invalid/unescaped value")])),
                (example(b"1.7").replace(b"/Root 1 0 R",b"/Root 1 0 R /ID [<1122><3344>]"),dict(TargetVersion="2.0")),
                (signed(ec.generate_private_key(ec.SECP256R1()))[0],dict(TargetVersion="2.0"))]:
            with self.subTest(edits=edits):
                self.amend(data,edits,fail=True)

    def test_faults_of_the_source_do_not_prevent_an_upgrade(self):
        for data,code in [
                (example(b"1.7").replace(b"%\x81\x82\x83\x84",b"%x\x82\x83\x84"),"BinaryComment"),
                (example(b"1.7",content=b"Q"),"GraphicsState")]:
            with self.subTest(code=code):
                before=self.validate(data)
                self.assertEqual(before["Outcome"],"ViolationsFound")
                saved=self.amend(data,dict(TargetVersion="2.0"))
                after=self.validate(saved)
                # An earlier save with faults in its syntax gets a line of its own.
                def codes(report): return sorted({i["Code"] for i in report["Issues"]}-{"PriorFileSyntax"})
                self.assertEqual((after["Outcome"],codes(after)),(before["Outcome"],codes(before)))
                # What the change itself brings is refused as before.
                short=data.replace(b"/Root 1 0 R",b"/Root 1 0 R /ID [<1122><3344>]")
                self.amend(short,dict(TargetVersion="2.0"),fail=True)

    def test_removed_or_decreased_catalog_version_is_reported(self):
        upgraded=self.amend(base(),dict(TargetVersion="2.0"))
        ident=self.read(upgraded).trailer["/ID"]
        pair=b"/ID ["+b"".join(b"<"+i.original_bytes.hex().encode()+b">" for i in ident)+b"]"
        for text in (b"",b"/Version /1.6"):
            changed=appendix(upgraded,[(1,doc.catalog(text))],size=5,extra=pair)
            self.assertIn("RevisionVersion",{i["Code"] for i in self.validate(changed)["Issues"]})

    def test_protected_upgrade_rechecks_permission_and_password(self):
        data=encrypted(mu.PDF_ENCRYPT_AES_128,mu.PDF_PERM_PRINT,base())
        edit=dict(ExtensionUpdates=[spec()])
        self.amend(data,edit,password="reader",fail=True)
        saved=self.amend(data,edit,password="owner")
        result=self.validate(saved,password="owner")
        self.unverified(result)
        self.assertEqual(result["RevisionCount"],2)
        self.assertEqual(self.read(saved,"reader").trailer["/Root"]["/Extensions"]["/pdfa"]["/ExtensionLevel"],3)
