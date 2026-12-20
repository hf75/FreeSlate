"""ISO 32000-2 Table 32 and 7.11.3. Detached receipts and scoped evidence."""
import base64
import hashlib
import json
import subprocess
import unittest
from io import BytesIO

from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import ec
import pymupdf as mu
from pypdf import PdfReader, PdfWriter
from pypdf.generic import ArrayObject, DictionaryObject, NameObject, NumberObject, TextStringObject

import test_pdf as core
import test_payload_origin as creation
import test_payload_privacy as privacy
import test_validation as checks
from test_editions import example
from test_revisions import update


def wrapper(second=b"z", *, f=b"ABC.pdf", uf=None, association=b"7 0 R", view=b"H", extra=b""):
    """Two ordered leaves. The companion's display name is independent of its tree key."""
    def literal(value):
        return b"<" + value.hex().encode() + b">"

    key = literal(second)
    title = b"/UF " + literal(uf) if uf is not None else b""
    return example(b"2.0", b"/Collection << /D (ABC.pdf) /View /" + view +
                   b" >> /Names << /EmbeddedFiles << /Kids [5 0 R 6 0 R] >> >> /AF [" + association + b"]",
                   extra={
        5: b"<< /Names [(ABC.pdf) 7 0 R] /Limits [(ABC.pdf) (ABC.pdf)] >>",
        6: b"<< /Names [" + key + b" 8 0 R] /Limits [" + key + b" " + key + b"] >>",
        7: b"<< /Type /Filespec /F " + literal(f) + b" " + title +
           b" /EP << /Subtype /Standard >> /AFRelationship /EncryptedPayload /EF << /F 9 0 R >> >>",
        8: b"<< /Type /Filespec /F (Other) /EF << /F 10 0 R >> " + extra + b" >>",
        9: core.stream(b"opaque", b"/Type /EmbeddedFile"),
        10: core.stream(b"companion", b"/Type /EmbeddedFile")})


def entry(field, raw, origin="Independent"):
    return dict(Field=field, Value=raw.hex(), Origin=origin)


def produced(public, payload, unicode_name=None):
    """Write a real wrapper without using the FreeSlate writer."""
    writer = PdfWriter()
    writer.pdf_header = "%PDF-2.0"
    writer.add_blank_page(width=120, height=90)
    writer.add_attachment(public, payload)
    root = writer.root_object
    key, ref = root["/Names"]["/EmbeddedFiles"]["/Names"]
    spec = ref.get_object()
    spec[NameObject("/Type")] = NameObject("/Filespec")
    spec[NameObject("/UF")] = TextStringObject(unicode_name or public)
    spec[NameObject("/AFRelationship")] = NameObject("/EncryptedPayload")
    spec[NameObject("/EP")] = DictionaryObject({NameObject("/Subtype"): NameObject("/Standard")})
    member = spec["/EF"]["/F"]
    member[NameObject("/Subtype")] = NameObject("/application/pdf")
    member[NameObject("/Params")] = DictionaryObject({
        NameObject("/Size"): NumberObject(len(payload)), NameObject("/ModDate"): TextStringObject("D:20260101")})
    root[NameObject("/AF")] = ArrayObject([ref])
    root[NameObject("/Collection")] = DictionaryObject({
        NameObject("/View"): NameObject("/H"), NameObject("/D"): key})
    writer.generate_file_identifiers()
    output = BytesIO()
    writer.write(output)
    return output.getvalue()


class TestWrapperClosure(unittest.TestCase):
    setUp = creation.TestPayloadOrigin.setUp
    validate = checks.TestValidation.validate
    audit = privacy.TestPayloadPrivacy.audit

    def issue(self, name="Confidential.pdf", index=0):
        self.source.write_bytes(self.data)
        path = self.out / f"issued-{index}.pdf"
        request = dict(Original=name) if name is not None else dict(Nameless=True)
        result = subprocess.run([*core.CHECK, "--test-payload-name-receipt", self.source, path],
                                input=json.dumps(request).encode(), capture_output=True, timeout=30)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.source.read_bytes(), self.data)
        record = json.loads(result.stdout)
        self.assertEqual(set(record), {"Issuer", "Signature"})
        return path.read_bytes(), base64.b64decode(record["Issuer"]), record["Signature"]

    def names(self, data, status, issuer=None, **request):
        self.source.write_bytes(data)
        if "Evidence" in request or request.get("Nameless"):
            request.setdefault("WrapperSha256", hashlib.sha256(data).hexdigest())
        args = [*core.CHECK, "payload-name-audit", self.source]
        if issuer is not None:
            path = self.out / "trusted.der"
            path.write_bytes(issuer)
            args.append(path)
        result = subprocess.run(args, input=json.dumps(request).encode(), timeout=30, capture_output=True)
        self.assertEqual(self.source.read_bytes(), data)
        for secret in (b"ABC.pdf", b"Confidential", b"Other.pdf", b"Private"):
            self.assertNotIn(secret, result.stdout + result.stderr)
        self.assertEqual(result.returncode, status, result.stderr)
        if status == 2:
            self.assertFalse(result.stdout)
            return
        report = json.loads(result.stdout)
        for field in ("EmbeddedFiles", "F", "UF"):
            counts = report[field]
            self.assertEqual(counts["Inspected"], sum(counts[k] for k in (
                "Unknown", "Derived", "ContainsOriginal", "SuspectedCopies", "WriterConfirmed",
                "DeclaredIndependent", "WithoutSourceName")))
        if status == 3:
            self.assertEqual((report["Completed"], report["Outcome"]), (False, "Incomplete"))
        elif status == 1:
            self.assertEqual(report["Outcome"], "ViolationsFound")
        else:
            self.assertTrue(report["Completed"])
        return report

    def test_detached_wrapper_receipt_cross_process(self):
        data, public, signature = self.issue()
        statement = b"FreeSlate/PDF/independent-payload-names/v1\0" + hashlib.sha256(data).digest()
        verifier = serialization.load_der_public_key(public)
        verifier.verify(base64.b64decode(signature), statement, ec.ECDSA(hashes.SHA256()))
        # A separate PDF reader checks which bytes the issuer actually made public.
        root = PdfReader(BytesIO(data), strict=True).root_object
        key, reference = root["/Names"]["/EmbeddedFiles"]["/Names"]
        spec = reference.get_object()
        self.assertRegex(key, r"^[a-z0-9]{32}$")
        self.assertEqual([root["/Collection"]["/D"], spec["/F"], spec["/UF"]], [key] * 3)
        self.assertEqual(reference.idnum, root["/AF"][0].idnum)
        self.assertEqual(spec["/EF"]["/F"].get_data(), self.data)
        with mu.open(stream=data, filetype="pdf") as check:
            self.assertEqual(check.embfile_get(0), self.data)
        self.assertNotIn(b"Confidential", data)
        self.validate(data)
        self.names(data, 3)  # Shape alone is never provenance.
        report = self.names(data, 0, public, Signature=signature)
        self.assertEqual(report["Outcome"], "WriterConfirmed")
        for field in ("EmbeddedFiles", "F", "UF"):
            self.assertEqual(report[field]["WriterConfirmed"], 1)
        # A conflicting external declaration still exposes literal containment.
        report = self.names(data, 1, public, Signature=signature, Original=str(key))
        self.assertEqual(report["EmbeddedFiles"]["ContainsOriginal"], 1)

    def test_receipt_requires_exact_document_and_trusted_issuer(self):
        data, issuer, signature = self.issue()
        other, unrelated, _ = self.issue(index=1)
        changed = bytearray(data)
        changed[data.rindex(b"%%EOF") - 1] = 13
        for candidate in (other, data + b"\n", b" \n" + data, bytes(changed)):
            self.names(candidate, 2, issuer, Signature=signature)
        trailer = PdfReader(BytesIO(data), strict=True).trailer
        size = trailer["/Size"]
        ident = trailer["/ID"][0].original_bytes.hex().encode()
        fields = b"/Root %d 0 R /Info %d 0 R /ID [<%s> <%s>]" % (
            trailer.raw_get("/Root").idnum, size, ident, ident)
        saved = update(data, item=size, value=b"<< /Producer (Update) >>", size=size+1, trailer=fields)
        self.names(saved, 3)  # Still a readable wrapper with the same name.
        self.names(saved, 2, issuer, Signature=signature)
        for key in (unrelated, None, issuer + b"\0", b"invalid"):
            self.names(data, 2, key, Signature=signature)
        self.names(data, 2, issuer)
        self.names(data, 2, issuer, Signature="AA==")
        self.names(data, 2, issuer, Signature=signature, Original="Private.pdf",
                   Evidence=[entry("F", b"neutral")])

    def test_valid_signature_does_not_replace_issued_layout_checks(self):
        # A controlled external signer attests the exact test file. Its
        # signature really verifies, but the writer's naming invariant fails.
        signer = ec.generate_private_key(ec.SECP256R1())
        public = signer.public_key().public_bytes(serialization.Encoding.DER,
                                                 serialization.PublicFormat.SubjectPublicKeyInfo)
        issued, _, _ = self.issue()
        for data, status in [(issued, 0), (produced("Public-001.pdf", self.data), 2),
                             (produced("a"*32, self.data, "b"*32), 2)]:
            self.names(data, 3)
            statement = b"FreeSlate/PDF/independent-payload-names/v1\0" + hashlib.sha256(data).digest()
            signature = signer.sign(statement, ec.ECDSA(hashes.SHA256()))
            signer.public_key().verify(signature, statement, ec.ECDSA(hashes.SHA256()))
            self.names(data, status, public, Signature=base64.b64encode(signature).decode())

    def test_stable_issuer_key_shape_for_short_or_nameless_sources(self):
        for i, original in enumerate(("pdf", "f", "Private.pdf", None)):
            data, public, signature = self.issue(original, i)
            key = PdfReader(BytesIO(data), strict=True).root_object["/Collection"]["/D"]
            self.assertRegex(key, r"^[a-z0-9]{32}$")
            if original:
                self.assertNotIn(original.casefold(), key)
            self.names(data, 0, public, Signature=signature)
        creation.TestPayloadOrigin.cover(self, "forward", "pdf", "Enclosure.pdf", error="ArgumentException")

    def test_wrapper_key_and_filespec_roles_need_separate_evidence(self):
        wide = b"\xfe\xff" + "ABC.pdf".encode("utf-16-be")
        data = wrapper(uf=wide)
        records = [entry("EmbeddedFiles", b"ABC.pdf"), entry("EmbeddedFiles", b"z"),
                   entry("F", b"ABC.pdf"), entry("UF", wide)]
        for count in range(5):
            report = self.names(data, 0 if count == 4 else 3,
                                Original="Private.pdf", Evidence=records[:count])
            self.assertEqual(report["EmbeddedFiles"]["Inspected"], 2)
            self.assertEqual(report["F"]["DeclaredIndependent"], int(count >= 3))
            self.assertEqual(report["UF"]["DeclaredIndependent"], int(count == 4))
        self.assertEqual(report["Outcome"], "DeclaredIndependent")
        report = self.names(data, 0, Nameless=True)
        self.assertEqual(report["Outcome"], "DeclaredNameless")
        self.assertEqual(report["EmbeddedFiles"]["WithoutSourceName"], 2)
        for bad in ([records[1], records[1]], [entry("UF", b"ABC.pdf")], [entry("F", b"z")],
                    [entry("Other", b"ABC.pdf")], [entry("F", b"ABC.pdf", "Other")]):
            self.names(data, 2, Original="Private.pdf", Evidence=bad)
        self.names(data, 2, Evidence=records)
        self.names(data, 2, Original="Private.pdf", Nameless=True)

    def test_binary_companion_keys_cannot_hide_complete_source_spelling(self):
        name = "Prüfung-東京.pdf"
        cases = [(name, b"z\x80" + name.encode(codec) + b"\xff") for codec in
                 ("utf-8", "utf-16-le", "utf-16-be")]
        cases.append(("Note-€.pdf", b"\xfe\xff\x00zNote-\xa0.pdf"))
        for original, key in cases:
            data = wrapper(key)
            report = self.names(data, 1, Original=original, Evidence=[entry("EmbeddedFiles", key)])
            self.assertEqual(report["EmbeddedFiles"]["ContainsOriginal"], 1)
            self.assertEqual(report["F"]["Unknown"], 1)
            prior = self.audit(data, 1, Original=original, Independent=[key.hex()])
            self.assertEqual(prior["SuspectedCopies"], 1)

    def test_original_bytes_in_producer_specific_tree_encoding(self):
        # 7.9.6 permits an internally consistent encoding, including one
        # which the PDF itself does not identify. Both tree keys use CP932.
        name = "資料.pdf"
        original = name.encode("cp932")
        key = b"z-" + original + b"-1"
        data = wrapper(key)
        unknown = self.names(data, 3, Original=name)
        self.assertEqual(unknown["EmbeddedFiles"]["ContainsOriginal"], 0)
        report = self.names(data, 1, Original=name, OriginalHex=original.hex(),
                            Evidence=[entry("EmbeddedFiles", key)])
        self.assertEqual(report["EmbeddedFiles"]["ContainsOriginal"], 1)
        self.assertNotIn(original.hex(), json.dumps(report))
        for invalid in ("", "b", "xx", "12"*65537):
            self.names(data, 2, Original=name, OriginalHex=invalid)
        self.names(data, 2, OriginalHex=original.hex())

    def test_payload_file_names_are_checked_independently_of_tree_keys(self):
        hidden = b"\xfe\xff" + "Confidential.pdf".encode("utf-16-be")
        for field, data in [("F", wrapper(f=b"copy-Confidential.pdf", uf=b"Neutral.pdf")),
                            ("UF", wrapper(uf=hidden))]:
            report = self.names(data, 1, Original="Confidential.pdf")
            self.assertEqual(report[field]["ContainsOriginal"], 1)
            self.assertEqual(report["EmbeddedFiles"]["ContainsOriginal"], 0)
        report = self.names(wrapper(), 3, Original="Other")
        self.assertEqual(report["UF"]["Inspected"], 0)
        self.assertEqual(report["F"]["ContainsOriginal"], 0)

    def test_suspected_copy_and_documented_derivation_are_distinct(self):
        key = b"z-Con%2566idential"
        report = self.names(wrapper(key), 3, Original="Confidential.pdf")
        self.assertEqual(report["EmbeddedFiles"]["SuspectedCopies"], 1)
        self.assertEqual(report["EmbeddedFiles"]["Derived"], 0)
        # A coincidental similarity remains visible with a producer declaration.
        data = wrapper(b"z-Private-Archive")
        known = [entry("EmbeddedFiles", b"ABC.pdf"), entry("EmbeddedFiles", b"z-Private-Archive"),
                 entry("F", b"ABC.pdf")]
        report = self.names(data, 0, Original="Private.pdf", Evidence=known)
        self.assertEqual(report["EmbeddedFiles"]["SimilarWithEvidence"], 1)
        self.assertEqual(report["Outcome"], "DeclaredIndependent")
        report = self.names(wrapper(), 1, Original="Confidential.pdf",
                            Evidence=[entry("EmbeddedFiles", b"z", "Derived")])
        self.assertEqual(report["EmbeddedFiles"]["Derived"], 1)
        self.assertFalse(report["Completed"])

    def test_external_records_require_exact_wrapper_identity(self):
        data = wrapper()
        digest = hashlib.sha256(data).hexdigest()
        known = [entry("EmbeddedFiles", b"ABC.pdf"), entry("EmbeddedFiles", b"z"), entry("F", b"ABC.pdf")]
        self.names(data, 0, Original="Private.pdf", Evidence=known, WrapperSha256=digest)
        for variant in (data + b"\n", data.replace(b"Other", b"Guide"), b"\n" + data):
            self.names(variant, 2, Original="Private.pdf", Evidence=known, WrapperSha256=digest)
        for invalid in (None, "zz" * 32, "11" * 33, "00" * 32):
            self.names(data, 2, Original="Private.pdf", Evidence=known, WrapperSha256=invalid)
            self.names(data, 2, Nameless=True, WrapperSha256=invalid)

    def test_external_writer_known_independent_and_derived_names(self):
        private = self.out / "Private.pdf"
        private.write_bytes(self.data)
        # The second producer actually computes its alias from the original,
        # without retaining an obvious spelling of the stem in the wrapper.
        for alias, origin, status in [("Public-001.pdf", "Independent", 0),
                                      (private.stem[::-1] + ".pdf", "Derived", 1)]:
            data = produced(alias, private.read_bytes())
            self.validate(data)
            self.names(data, 3, Original=private.name)
            evidence = [entry(role, alias.encode(), origin) for role in ("EmbeddedFiles", "F", "UF")]
            report = self.names(data, status, Original=private.name, Evidence=evidence)
            for role in ("EmbeddedFiles", "F", "UF"):
                self.assertEqual(report[role]["Derived" if status else "DeclaredIndependent"], 1)
            self.assertTrue(report["Completed"])

    def test_wrapper_eligibility_checked_before_accepting_declarations(self):
        malformed = [checks.base(), privacy.sample(version=b"1.7"), wrapper(association=b"8 0 R"),
                     wrapper(view=b"D"), wrapper(extra=b"/EP << /Subtype /Standard >>"),
                     wrapper().replace(b"/Subtype /Standard", b"/Subtype 123456789"),
                     wrapper().replace(b"/D (ABC.pdf)", b"/D (BAD.pdf)"),
                     wrapper().replace(b"/F 9 0 R", b"/F 3 0 R"),
                     wrapper().split(b"xref")[0], wrapper(b"z" * 65537)]
        for candidate in malformed:
            self.names(candidate, 2, Nameless=True)
