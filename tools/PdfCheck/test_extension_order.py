"""ISO 32000-1/-2 clause 7.12. Extension order and EC3 notes 164, 403, 732."""
import json
import subprocess
import unittest

import pymupdf as mu

import test_pdf as core
import test_editions as edition
import test_version_revision as versions
from test_version_revision import spec
from test_access_rights import encrypted
from test_validation import base


def wide(number,**options):
    return dict(spec(level=None,**options),WideExtensionLevel=str(number))


class TestExtensionOrder(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=versions.TestVersionRevision.inspect
    amend=versions.TestVersionRevision.amend
    validate=versions.TestVersionRevision.validate
    read=versions.TestVersionRevision.read
    audit=edition.TestEditions.audit

    def order(self,version,entries,fail=False):
        result=subprocess.run([*core.CHECK,"extension-order",version],input=json.dumps(entries).encode(),
                              capture_output=True,timeout=30)
        self.assertEqual(result.returncode,2 if fail else 0,result.stderr)
        if not fail: return json.loads(result.stdout)

    def test_release_order_is_per_developer_and_base_version(self):
        for version in ("1.7","2.0"):
            publications=[spec(level=3),spec(level=1,basis="1.6"),spec("TEST",level=1),
                          spec(level=3),spec(level=2),spec(level=4),
                          wide(2**53),wide(2**53+1),wide(2**53+3),wide(2**53+2)]
            self.assertEqual(self.order(version,publications),
                             [dict(Previous=a,Current=b,Required=version=="1.7") for a,b in [(1,4),(4,5),(9,10)]])
            self.assertEqual(self.order(version,[spec(level=-5),spec(level=0),wide(2**64+1)]),[])
        for bad in [spec(prefix="pdf"),spec(basis="1.9"),spec(level=None),wide("150.5"),
                    wide("12"),wide("0"+str(2**53)),wide("1"+"0"*309),dict(wide(2**64),ExtensionLevel=1)]:
            self.order("2.0",[bad],fail=True)
        self.order("1.7",[spec(basis="2.0")],fail=True)
        self.order("3.0",[],fail=True)

    def test_extension_levels_preserve_signed_wide_integers_in_revisions(self):
        for version in ("1.7","2.0"):
            for value in (2**53+1,-2**63-11,10**70+17):
                url="https://example.invalid/guide" if version=="2.0" else None
                original=base(v20=version=="2.0")
                saved=self.amend(original,dict(ExtensionUpdates=[wide(value,url=url)]))
                self.assertEqual(self.audit(saved,3),{"UnverifiedExtension"})
                item,=self.inspect(saved)["DeveloperExtensions"]
                self.assertIsNone(item["ExtensionLevel"])
                self.assertEqual(item["WideExtensionLevel"],str(value))
                self.assertEqual(self.report["ExtensionChecks"][0]["WideExtensionLevel"],str(value))
                parsed=self.read(saved).root_object["/Extensions"]["/pdfa"]["/ExtensionLevel"]
                self.assertEqual(int(parsed),value)
            raw=b"/TEST << /BaseVersion /1.7 /ExtensionLevel 9007199254740993.0 "
            if url: raw+=b"/URL (https://example.invalid/guide)"
            self.assertIn("ExtensionLevel",self.audit(edition.extensions(raw+b" >>",version.encode()),1))

    def test_distinct_extensions_sharing_a_url_give_private_advice_only(self):
        url=b"https://private.invalid/documentation"
        def entry(n,path=url,revision=b""):
            return b"<< /BaseVersion /2.0 /ExtensionLevel %d /URL (%s) %s >>"%(n,path,revision)
        high=2**53
        for entries,flag in [
                (b"/TEST ["+entry(high+1)+entry(high)+b"]",True),
                (b"/TEST "+entry(1)+b" /ABCD "+entry(1),True),
                (b"/TEST ["+entry(12)+entry(12,revision=b"/ExtensionRevision (v2)")+b"]",False),
                (b"/TEST ["+entry(6)+entry(1,url+b"/2")+b"]",False)]:
            self.assertEqual(self.audit(edition.extensions(entries,b"2.0"),3),{"UnverifiedExtension"})
            rows=[r for r in self.report["PortabilityAdvice"] if r["Code"]=="SharedExtensionUrl"]
            self.assertEqual([r["Clause"] for r in rows],["7.12.3"] if flag else [])
            self.assertNotIn("private.invalid",str(self.report))

    def test_extension_owner_rejects_associations_and_metadata(self):
        for extra in [b"/AF [<< /Type /Filespec /F (external) /AFRelationship /Supplement >>]",
                      b"/Metadata 5 0 R"]:
            definition=b"/TEST << /BaseVersion /2.0 /ExtensionLevel 3 /URL (https://example.invalid) "+extra+b" >>"
            data=edition.extensions(definition,b"2.0",{5:b"<< >>"})
            codes=self.audit(data,1)
            self.assertIn("ExtensionAttachment",codes)
            if extra.startswith(b"/Metadata"): self.assertIn("IndirectExtension",codes)

    def test_extension_documentation_and_revision_use_normal_string_protection(self):
        data=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_PRINT,base())
        url="https://example.invalid/secret-documentation"
        revision="secret-revision"
        change=spec(basis="2.0",url=url,revision=revision)
        # Upgrading a 1.7 source with permission bit 10 clear would leave
        # a nonconforming 2.0 encryption dictionary. The save must fail.
        edit=dict(TargetVersion="2.0",ExtensionUpdates=[change])
        self.amend(data,edit,password="owner",fail=True)
        allowed=mu.PDF_PERM_PRINT | mu.PDF_PERM_ACCESSIBILITY
        data=encrypted(mu.PDF_ENCRYPT_AES_256,allowed,base())
        saved=self.amend(data,edit,password="owner")
        for value in (url,revision):
            self.assertNotIn(value.encode(),saved)
            self.assertNotIn(value.encode("utf-16be"),saved)
        doc=self.read(saved,"reader")
        entry=doc.root_object["/Extensions"]["/pdfa"]
        self.assertEqual((entry["/URL"],entry["/ExtensionRevision"]),(url,revision))
        report=self.validate(saved,password="owner")
        self.assertEqual([row["Code"] for row in report["Issues"]],["UnverifiedExtension"])
        self.assertNotIn("secret-",str(report))
