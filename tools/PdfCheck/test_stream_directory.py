"""Independent, byte-addressed streams for 7.5.7 and 7.5.8."""
import unittest
import test_pdf as core
import test_document as doc
import test_validation as diag
from test_file_syntax import IDS
from test_rotation_revision import startxref


def directory(modern,objects=None,slots=None,widths=(1,4,2),previous=None,head=False,
              over=None,addition=b"",explicit=True,flate=False):
    """Emit the actual row widths, without consulting either parser."""
    if previous is None:
        raw = bytearray(core.HEADER)
        direct = {1:core.CATALOG,2:core.PAGES,3:doc.page(b"/Resources << >>"),4:core.stream(core.RED)}
        extra = b""
    else:
        raw = bytearray(previous)
        direct = {}
        extra = b" /Prev %d"%startxref(previous)
    direct.update(objects or {})
    for number in slots or {}: direct.pop(number,None)
    entries={0:(0,0,65535)} if previous is None or head else {}
    for n,item in direct.items():
        entries[n]=(1,len(raw),0)
        raw+=b"%d 0 obj\n"%n+item+b"\nendobj\n"
    for n,(container,i) in (slots or {}).items():
        entries[n]=(2,container,i)
    self=max(entries)+1
    at=len(raw)
    entries[self]=(1,at,0)
    for n,(field,excess) in (over or {}).items():
        row=list(entries[n]);row[field]+=excess;entries[n]=row
    runs=[]
    data=bytearray()
    for n in sorted(entries):
        if not runs or runs[-2]+runs[-1]!=n:runs.extend((n,0))
        runs[-1]+=1
        for w,value in zip(widths,entries[n]):
            if w:data.extend(value.to_bytes(w,"big"))
    integer_list=lambda fields:b"["+b" ".join(str(x).encode() for x in fields)+b"]"
    fields=b"/Type /XRef /Size %d /Root 1 0 R /W "%(self+1)+integer_list(widths)+extra
    if explicit: fields+=b" /Index "+integer_list(runs)
    if modern:fields+=b" "+IDS
    if flate:
        import zlib
        data=zlib.compress(data)
        fields+=b" /Filter /FlateDecode"
    raw+=b"%d 0 obj\n"%self+core.stream(bytes(data),fields+addition)
    raw+=b"\nendobj\nstartxref\n%d\n%%%%EOF\n"%at
    return bytes(raw).replace(b"%PDF-1.7",b"%PDF-2.0",1) if modern else bytes(raw)


def indirect_block(modern,attrs=b"",gap=b" "):
    prefix=b"9 0"+gap
    body=core.stream(prefix+b"(value)",b"/Type 6 0 R /N 7 0 R /First 8 0 R "+attrs)
    return directory(modern,{5:body,6:b"/ObjStm",7:b"1",8:str(len(prefix)).encode()},{9:(5,0)})


def reserved(modern):
    # A reusable but as yet unused number, at generation zero.
    return (diag.base(v20=modern).replace(b"0 5\n0000000000",b"0 6\n0000000005")
            .replace(b"trailer\n",b"0000000000 00000 f \ntrailer\n").replace(b"/Size 5",b"/Size 6"))


def zero_width(modern):
    hidden=core.stream(b"\x00\xff\xff",b"/Type /XRef /Size 7 /Index [6 1] /W [1 0 2]")
    data=diag.base(extra={5:hidden},v20=modern)
    return data.replace(b"/Size 6 /Root",b"/Size 7 /XRefStm %d /Root"%data.index(b"5 0 obj"))


class TestStreamDirectory(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=doc.TestDocument.inspect
    validate=diag.TestValidation.validate

    def test_explicit_and_default_ranges_and_wide_fields(self):
        for modern in (False,True):
            for widths,explicit in [((1,2,2),False),((1,3,4),True),((12,13,14),True),((65,66,67),False)]:
                with self.subTest(modern=modern,widths=widths):
                    data=directory(modern,widths=widths,explicit=explicit)
                    self.validate(data)
                    self.assertFalse(self.report["Recovered"])
                    self.assertEqual(self.render(data),(255,0,0))
                    self.assertEqual(self.inspect(data)["Revisions"][0]["CrossReferenceOffset"],startxref(data))
            wrapped=directory(modern,widths=(9,10,12),over={3:(1,1<<72)})
            self.validate(wrapped,"RecoveredIndex")
            self.assertTrue(self.report["Recovered"])
            unknown=directory(modern,{5:b"null"},widths=(12,13,14),over={5:(0,1<<87)})
            self.validate(unknown,"CrossReferenceType")

    def test_default_type_generation_and_nondefault_member_index(self):
        for modern in (False,True):
            original=diag.base(v20=modern)
            revised=directory(modern,{5:b"(new)"},widths=(0,4,0),previous=original)
            self.validate(revised)
            self.assertEqual(self.report["RevisionCount"],2)
            stream=core.stream(b"6 0 (member)",b"/Type /ObjStm /N 1 /First 4")
            self.validate(directory(modern,{5:stream},{6:(5,0)},(1,4,0),original),"CrossReferenceMemberIndex")
            self.validate(zero_width(modern),"CrossReferenceWidths" if modern else "HybridInitialSection")
            if not modern:self.assertNotIn("CrossReferenceWidths",{i["Code"] for i in self.report["Issues"]})

    def test_indirect_uncompressed_object_stream_entries(self):
        for modern in (False,True):
            self.validate(indirect_block(modern))
            self.validate(indirect_block(modern,b"/Extends 5 0 R"),"CyclicObjectStreams")
            self.validate(indirect_block(modern,b"/Any 9 0 R"),*(["CompressedStreamEntry"] if modern else []))
            self.validate(indirect_block(modern,gap=b""),*(["ObjectStreamHeader"] if modern else []))
            self.validate(indirect_block(modern,gap=b"% separation\n"))

    def test_free_numbers_are_not_available_for_containers_or_members(self):
        for modern in (False,True):
            old=reserved(modern)
            self.validate(old)
            self.validate(directory(modern,{5:b"null"},previous=old,head=True))
            for parent,member in ((5,6),(6,5)):
                with self.subTest(container=parent):
                    stream=core.stream(b"%d 0 (value)"%member,b"/Type /ObjStm /N 1 /First 4")
                    self.validate(directory(modern,{parent:stream},{member:(parent,0)},previous=old,head=True),
                                  "ObjectStreamReuse")

    def test_member_offsets_identify_values_even_in_reverse_number_order(self):
        for modern in (False,True):
            def obj(pre,body):
                block=core.stream(pre+body,b"/Type /ObjStm /N 2 /First %d"%len(pre))
                return directory(modern,{5:block},{7:(5,0),6:(5,1)})
            self.validate(obj(b"7 0 6 4 ",b"truefalse"))
            self.validate(obj(b"7 0 6 6 ",b"false\n[]"))
            self.validate(obj(b"7 0 6 4 ",b"true (x)"),"ObjectStreamOffset")
            self.validate(obj(b"7 0 6 4 ",b"true%comment\n(x)"),"ObjectStreamOffset")
            self.validate(obj(b"7 0 6 0 ",b"truefalse"),"ObjectStreamOffset")

    def test_dictionary_directness_is_checked_in_the_effective_edition(self):
        for modern in (False,True):
            # seven entries with seven bytes each, no filters
            raw=directory(modern,{5:b"49"})
            self.validate(raw)
            for source in (raw.replace(b"/Length 49",b"/Length 5 0 R"),
                           directory(modern,{5:b"49"},addition=b" /DL 5 0 R"),
                           directory(modern,{5:b"1"},flate=True,addition=b" /DecodeParms << /Predictor 5 0 R >>")):
                with self.subTest(modern=modern,source=source[-244:-102]):
                    self.validate(source,*(["IndirectCrossReference"] if modern else []))
                    self.assertFalse(self.report["Recovered"])
                    self.assertEqual(self.render(source),(255,0,0))
            short=directory(modern,{5:b"48"}).replace(b"/Length 49",b"/Length 5 0 R")
            self.validate(short,"StreamBoundary")
            self.validate(directory(modern,{5:b"<< >>"},flate=True,addition=b" /DecodeParms 5 0 R"),"IndirectCrossReference")
            self.validate(directory(modern,{5:b"7"}).replace(b"/Index [0 7]",b"/Index [0 5 0 R]"),
                          "IndirectCrossReference","CrossReferenceRanges")
            self.validate(raw.replace(b"/W [1 4 2]",b"/W [1 5 0 R 2]"),"IndirectCrossReference","CrossReferenceWidths")
        raised=directory(False,{1:doc.catalog(b"/Version /2.0"),5:b"49"},addition=b" /DL 5 0 R "+IDS)
        self.validate(raised,"IndirectCrossReference")

    def test_duplicate_unordered_and_incomplete_subsections(self):
        for modern in (False,True):
            data=directory(modern)
            def change(ranges):
                return data.replace(b"/Index [0 6]",b"/Index ["+ranges+b"]")
            self.validate(change(b"0 1 1 5"))
            for ranges in (b"0 6 5 0",b"0 5 4 1",b"3 3 0 3"):
                self.validate(change(ranges),"CrossReferenceOrder")
            for ranges in (b"0 5",b"0 7"):
                self.validate(change(ranges),"CrossReferenceLength")
            for ranges in (b"0",b"0 -6",b"",b"0 6.0"):
                self.validate(change(ranges),"CrossReferenceRanges")

    def test_encryption_and_external_stream_declarations(self):
        for modern in (False,True):
            for entry in (b"/Crypt",b"[/Crypt]"):
                self.validate(directory(modern,addition=b" /Filter "+entry),"EncryptedCrossReference")
            self.validate(directory(modern,addition=b" /F null"))
        self.validate(directory(True,addition=b" /F (unavailable.dat)"),"ExternalCrossReference")

    def test_encrypted_bootstrap_objects_before_authentication(self):
        import test_security_iso as secure
        from test_incremental_copy import TestIncrementalCopy
        cfg,key=secure.standard("reader")
        packed=lambda data:core.stream(data,b"/Type /ObjStm /N 1 /First 4")
        # An invalid container with no cipher lets us exercise the address
        # check even where the dictionary itself could be resolved.
        for modern in (False,True):
            body=directory(modern,{5:packed(b"6 0 "+cfg)},{6:(5,0)},addition=b" /Encrypt 6 0 R")
            if not modern:
                body=body.replace(b"/Encrypt 6 0 R",b"/Encrypt 6 0 R "+IDS)
            result=TestIncrementalCopy.validate(self,body,"incorrect")
            self.assertIn("CompressedEncryption",{i["Code"] for i in result["Issues"]})
        encrypted=secure.aes_stream(key,b"1 0 "+core.CATALOG)
        data=directory(True,{4:core.stream(secure.aes_stream(key,core.RED)),
                             5:cfg,6:packed(encrypted)},{1:(6,0)},addition=b" /Encrypt 5 0 R")
        for supplied in ("reader","incorrect"):
            report=TestIncrementalCopy.validate(self,data,supplied)
            codes=[i["Code"] for i in report["Issues"]]
            self.assertEqual(codes.count("CompressedCatalog"),1,codes)
            self.assertEqual("CredentialsRequired" in codes,supplied!="reader")
