"""ISO 32000-1/-2, 7.9 and D.3. The second reader also checks the actual bytes."""
import unittest
from test_note_revision import note
import test_note_revision as notes
import test_validation as checks
import test_pdf_strings as samples
import test_collection as collection
from test_pdf_metadata import metadata
from test_pdf_strings import token, unicode_bytes, language_bytes


def run(start,length,tag):
    return dict(Start=start,Length=length,Language=tag)


class TestTextValues(unittest.TestCase):
    setUp = notes.TestNoteRevision.setUp
    read = notes.TestNoteRevision.read
    amend = notes.TestNoteRevision.amend
    records = notes.TestNoteRevision.records
    comments = notes.TestNoteRevision.comments
    inspect = samples.TestPdfStrings.inspect
    validate = checks.TestValidation.validate
    execute = collection.TestCollection.execute

    def test_registered_language_and_country_pairs(self):
        for modern,utf8 in ((False,False),(True,False),(True,True)):
            esc=b"\x1b" if utf8 else b"\0\x1b"
            for tag in (b"zz",b"deOO"):
                source=metadata(info=b"/Title "+token(language_bytes(utf8).replace(b"deDE",tag)),modern=modern)
                issue=self.validate(source,"TextLanguageEscape")["TextLanguageEscape"]
                self.assertEqual(issue["Clause"],"7.9.2.2.2" if modern else "7.9.2.2")
                info=self.inspect(source)
                self.assertEqual(info["Title"],"AÄ😀花")
                self.assertEqual(info["InfoTitleLanguages"],[run(1,3,""),run(4,1,"ja")])
            bad=unicode_bytes("",utf8)+(b"\xff" if utf8 else b"\xdc\x00")+esc+b"zz"+esc
            self.validate(metadata(info=b"/Title "+token(bad),modern=modern),"TextEncoding","TextLanguageEscape")

    def test_text_strings_written_in_each_encoding(self):
        for modern in (False,True):
            source=checks.base(v20=modern)
            edit=[note("AÄ😀花",ContentLanguages=[run(1,3,"DE-de"),run(4,1,"ja")]),
                  note("‰€•˘ÿ",ContentEncoding="PdfDocEncoding"),
                  note("тест",ContentEncoding="Utf16BigEndian"),
                  note("þÿ",ContentEncoding="Automatic")]
            expected=[language_bytes(False),b"\x8b\xa0\x80\x18\xff",bytes.fromhex("FEFF0442043504410442"),
                      unicode_bytes("þÿ",False)]
            if modern:
                edit.append(note("AÄ😀花",ContentEncoding="Utf8",ContentLanguages=edit[0]["ContentLanguages"]))
                expected.append(language_bytes(True))
            else:
                edit.append(note("ï»¿x",ContentEncoding="PdfDocEncoding"))
                expected.append(b"\xef\xbb\xbfx")
            saved=self.amend(source,dict(Notes=edit))
            self.validate(saved)
            records=self.records(saved)
            self.assertEqual([x["/Contents"].original_bytes for x in records],expected)
            messages=[t["Messages"][0] for t in self.comments(saved)]
            self.assertEqual([m["Content"] for m in messages],[e["Contents"] for e in edit])
            for i,m in enumerate(messages):
                self.assertEqual(m["ContentLanguages"],[run(1,3,"de-DE"),run(4,1,"ja")]
                                 if i==0 or modern and i==4 else [])

    def test_language_runs_survive_note_change_and_promotion(self):
        saved=self.amend(checks.base(),dict(Notes=[note()]))
        change=dict(Page=1,Index=0,Contents="A\r\nÄ😀花",ContentEncoding="Utf8",
                    ContentLanguages=[run(0,3,"en-gb"),run(3,3,"de"),run(6,1,"ja")])
        self.amend(saved,dict(NoteChanges=[change]),fail=True)
        changed=self.amend(saved,dict(NoteChanges=[change],TargetVersion="2.0"))
        self.validate(changed)
        message=self.comments(changed)[0]["Messages"][0]
        self.assertEqual(message["Content"],"A\rÄ😀花")
        self.assertEqual(message["ContentLanguages"],[run(0,2,"en-GB"),run(2,3,"de"),run(5,1,"ja")])
        expected="\ufeff\x1benGB\x1bA\r\x1bde\x1bÄ😀\x1bja\x1b花".encode()
        self.assertEqual(self.records(changed)[0]["/Contents"].original_bytes,expected)

    def test_ambiguous_values_and_unrepresentable_breaks_fail_before_output(self):
        for modern in (False,True):
            data=checks.base(v20=modern)
            for value in ("þÿA","花","\u00ad","\u00a0","ï»¿" if modern else "😀"):
                self.amend(data,dict(Notes=[note(value,ContentEncoding="PdfDocEncoding")]),fail=True)
            for ranges in ([run(1,1,"en")],[run(2,2,"de")],[run(1,3,"zz")],[run(1,3,"de-OO")],
                           [run(1,3,"eng")],[run(1,3,"en-001")],[run(0,1,"en"),run(3,1,"de")],
                           [run(0,3,"en"),run(1,3,"de")],[run(0,2147483647,"en")],[None]):
                self.amend(data,dict(Notes=[note("A😀花",ContentLanguages=ranges)]),fail=True)
            self.amend(data,dict(Notes=[note("\r\n",ContentLanguages=[run(1,1,"ja")])]),fail=True)
            self.amend(data,dict(Notes=[note("x",ContentEncoding="PdfDocEncoding",
                                             ContentLanguages=[run(0,1,"ja")])]),fail=True)
        self.amend(checks.base(),dict(Notes=[note("x",ContentEncoding="Utf8")]),fail=True)

    def test_zone_requires_preceding_fields_and_honours_numeric_defaults(self):
        for modern in (False,True):
            def stamp(s):
                return metadata(info=b"/CreationDate "+token(unicode_bytes("D:"+s,modern)),modern=modern)
            for text in ("2024Z","202503+02","20250312-09'30","2025031208+07","20250312083000+01'60"):
                issue=self.validate(stamp(text),"InfoDate")["InfoDate"]
                self.assertEqual(issue["Clause"],"7.9.4")
            for text,zone in (("20240229083000+23'59",1439),("20240229083000-23'59",-1439),
                              ("20240229083000+01",60),("20240229083000-06'",-360),("20240229083000+",0),
                              ("199812231952-08'00'",-480)):
                data=stamp(text)
                self.validate(data)
                self.assertEqual(self.inspect(data)["Created"]["EffectiveOffsetMinutes"],zone)
                codes={r["Code"] for r in self.report["PortabilityAdvice"] if r["Clause"]=="7.9.4"}
                self.assertEqual(codes,{"DateSeconds","DateFinalApostrophe"} if text.startswith("1998") else set())

    def test_write_only_canonical_zone_suffixes(self):
        data=collection.portfolio()
        self.execute(data,collection.value("date","D:199812231952-08'00'"),
                     collection.value("date","D:20000229235959+00'00'",id=1),
                     collection.value("date","D:202402",id=2),save=True)
        by_id={m["Id"]:m["Values"]["date"]["Text"] for m in self.inspect(self.saved)["Collection"]["Items"]}
        self.assertEqual(by_id,{0:"D:19981223195200-08'00",1:"D:20000229235959Z",2:"D:202402"})
        self.execute(data,collection.value("date","D:2024-01'00"),save=True,fail=True)

    def test_binary_identifiers_and_byte_range_signature_spelling(self):
        import test_document as doc
        raw=bytes(range(256))
        literal=b"("+b"".join(b"\\%03o"%v for v in raw)+b")"
        pair=b"/ID ["+literal+b" "+token(raw)+b"]"
        for modern in (False,True):
            source=checks.base(v20=modern)
            if modern:
                start=source.index(b"/ID [")
                data=source[:start]+pair+source[source.index(b"]",start)+1:]
            else:
                data=source.replace(b"/Root 1 0 R",b"/Root 1 0 R "+pair)
            self.validate(data)
            self.assertEqual([x.original_bytes for x in self.read(data).trailer["/ID"]],[raw,raw])
            marker=b"0 0000000000 0000000000 0000000000"
            for value in (b"(info)",b"<6162>"):
                signed=checks.base(extra={
                    1:doc.catalog(b"/AcroForm << /Fields [5 0 R] >>"),
                    5:b"<< /T (approval) /FT /Sig /V 6 0 R >>",
                    6:b"<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached "
                      b"/ByteRange ["+marker+b"] /Contents "+value+b" >>"},v20=modern)
                pos=signed.index(value)
                stop=pos+len(value)
                signed=signed.replace(marker,b"0 %010d %010d %010d"%(pos,stop,len(signed)-stop))
                if value.startswith(b"("):
                    self.validate(signed,"SignatureInvalidByteRange")
                else:
                    # An invalid container is distinct from an invalid byte range.
                    self.validate(signed,"SignatureMalformed")
                    self.assertNotIn("SignatureInvalidByteRange",{r["Code"] for r in self.report["Issues"]})

    def test_partial_clock_on_edit_in_either_edition(self):
        for modern in (False,True):
            source=collection.flat(modern,b"/Schema << /date << /Subtype /D /N (Date) /E true >> >>")
            self.execute(source,collection.value("date","D:199812231952-08'00"),save=True)
            self.validate(self.saved)
            row=self.inspect(self.saved)["Collection"]["Items"][0]
            self.assertEqual(row["Values"]["date"]["Text"],"D:19981223195200-08'00")
