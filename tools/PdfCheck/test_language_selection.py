"""ISO 32000 14.9.2 language identifiers, hierarchy and text arrays."""
import json
from pathlib import Path
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_playback as play
from test_associated import version2
from test_tagged_reading import simple
from test_tagged_flow import lines
from test_structure_layout import layout


def variants(pairs,modern=True):
    appearance=core.stream(b"0 0 79 61 re S",b"/Type /XObject /Subtype /Form /BBox [0 0 79 61] /Resources << >>")
    data=play.screen(play.mr(play.clip(extra=b"/Alt ["+pairs+b"]")),objects={10:appearance},
                     extra=b"/AP << /N 10 0 R >>")
    return data if modern else data.replace(b"%PDF-2.0",b"%PDF-1.7",1)


class TestLanguageSelection(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    plan=play.inspect

    def issues(self,data):
        self.source.write_bytes(data)
        proc=core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode,(0,1),proc.stderr)
        return json.loads(proc.stdout)["Issues"]

    def tags(self,values):
        proc=subprocess.run([*core.CHECK,"language-tags"],input=("\n".join(values)+"\n").encode(),
                            capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,0,proc.stderr)
        lines=[json.loads(line) for line in proc.stdout.splitlines()]
        self.assertEqual(len(lines),len(values))
        self.assertTrue(all(line["Registry"]==self.registry["date"] for line in lines))
        return [v for v,line in zip(values,lines) if line["Valid"]]

    registry=json.loads((Path(__file__).resolve().parents[2]/"src/FreeSlate/Resources/PdfLanguageRegistry.json").read_bytes())

    def test_registered_language_subtags_all_classes(self):
        r=self.registry
        tags=r["language"]+r["extlang"]+r["grandfathered"]+r["redundant"]
        for kind in "script","region","variant": tags.extend("und-"+item for item in r[kind])
        self.assertEqual(self.tags(tags),tags)
        good=["en-t-de-u-ca-gregory","en-US-x-doc","X-private-1","es-419","zxx","zh-Hant-HK","ZH-cmn-Hans",
              "i-klingon","en-GB-oed","sl-rozaj-biske","de-CH-1901","qaa-Qaaa-XA","de-XY"]
        bad=["","bogus","xx","zh-xxx","en-cmn","zh-cmn-yue","de-AB","en-Fake","sl-rozaj-ROZAJ","x",
             "x-","x-toooolong","es-u-abc-U-xyz","en--gb","en-1234","en-US-u","us_en","en-ABCD"]
        self.assertEqual(self.tags(good+bad),good)

    def test_language_codes_catalog_structure_and_marked_text(self):
        for modern in False,True:
            for tag in [b"en-GB",b"de",b"",b"zxx",b"unknown",b"de_QZ"]:
                obj={1:doc.catalog(b"/Lang ("+tag+b")"),3:doc.page(b"/Resources << >>")}
                data=version2(obj,b"") if modern else core.pdf(b"",obj)
                self.assertEqual("CatalogLanguage" in {i["Code"] for i in self.issues(data)},tag in (b"unknown",b"de_QZ"))
            data=simple(body=b"/Span << /Lang (en-Abcd) >> BDC /P << /MCID 0 >> BDC EMC EMC",
                        modern=modern,leaf=b"/Lang (en-cmn)")
            self.assertTrue({"structure.language","content.marked.language"}<={i["Code"] for i in self.issues(data)})

    def test_language_absent_unknown_and_inherited(self):
        xmp=b"""<x xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
              <dc:language><rdf:Bag><rdf:li>es</rdf:li></rdf:Bag></dc:language></x>"""
        for entry,language in ((b"","es"),(b"/Lang ()",""),(b"/Lang (en)","en")):
            data=core.pdf(extra={1:doc.catalog(b"/Metadata 5 0 R "+entry),5:core.stream(xmp,b"/Type /Metadata /Subtype /XML")})
            self.assertEqual(self.inspect(data)["Language"],language)
        for entry,expected in ((b"/Lang null","fr"),(b"/Lang ()",""),(b"/Lang (de)","de")):
            data=simple(more={6:b"<< /S /Document /P 5 0 R /K 7 0 R /Lang (fr) >>"},leaf=entry)
            self.assertEqual(self.inspect(data)["Structure"][0]["Children"][0]["Language"],expected)

    def test_media_languages_default_position_exact_then_ordered_prefix(self):
        pairs=b"(en-GB) (one) () (default) (EN-US) (two) (en) (exact) (fr-CH) (first) (fr-FR) (last)"
        for modern in False,True:
            data=variants(pairs,modern)
            self.assertFalse(any(i["Clause"]=="14.9.2.4" for i in self.issues(data)))
            for lang,want in (("EN","exact"),("en-US","two"),("en-AU","default"),("FR","first"),("","default")):
                plan=self.plan(data,Environment={"Language":lang})["timeline"]["Plan"]
                self.assertEqual(plan["Alternative"],want)
            invalid=variants(b"(en-Unknown) (bad) (en-GB) (ok)",modern)
            self.assertEqual(self.plan(invalid,Environment={"Language":"en"})["timeline"]["Plan"]["Alternative"],"ok")
            self.assertIsNone(self.plan(variants(b"(en) (one)",modern),Environment={"Language":"en-GB"})
                                ["timeline"]["Plan"]["Alternative"])

    def test_media_language_duplicate_invalid_pairs_and_default(self):
        for pairs in (b"(en) (a) (EN) (b)",b"() (a) () (b)",b"(en) (a) (de)",b"/fr (a)",b"(fr) /a",
                      b"(en-Abcd) (a)",b"(fr) (a) <FEFF00460052> (b)"):
            with self.subTest(pairs=pairs):
                issues=self.issues(variants(pairs))
                self.assertTrue(any(i["Clause"]=="14.9.2.4" and i["Code"]=="media.parameter" for i in issues),issues)

    def test_window_title_indirect_multilanguage_array(self):
        settings=b"/SP << /MH << /W 0 >> /BE << /F << /RT 3 /TT 10 0 R /D [80 40] >> >> >>"
        data=play.screen(play.mr(extra=settings),objects={10:b"[() (Default) (de) (Titel)]"})
        for tag,want in (("de","Titel"),("en","Default")):
            result=self.plan(data,Environment={**play.MONITORS,"Language":tag})
            self.assertEqual(result["timeline"]["Plan"]["Window"]["Title"],want)

    def test_inline_artifact_keeps_coordinates_but_not_speech(self):
        data=lines(b"(AB) Tj",more={
            9:b"<< /Type /StructTreeRoot /K 10 0 R /Namespaces [12 0 R] /ParentTree << /Nums [0 [11 0 R]] >> >>",
            10:b"<< /S /Document /NS 12 0 R /P 9 0 R /K 11 0 R >>",
            11:b"<< /S /Artifact /NS 12 0 R /Pg 3 0 R /P 10 0 R /K 0 /Alt (ignore) "
               b"/A << /O /Artifact /Type /Inline /Subtype /LineNum /BBox [10 10 20 25] >> >>",
            12:b"<< /NS (http://iso.org/pdf2/ssn) >>"})
        item,=layout(self,data,Objects=[11])["Elements"]
        self.assertEqual(item["Size"],dict(Inline=10,Block=15))
        self.assertEqual((item["Values"]["Type"],item["Values"]["Subtype"]),("Inline","LineNum"))
        record=self.inspect(data,"--assistive")
        self.assertEqual((record["Text"],record["LogicalText"],record["AssistiveContent"]["Text"]),("ab","",""))
