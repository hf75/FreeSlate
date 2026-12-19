"""Independent authenticated-data construction using cryptography for PDF MAC."""
import hashlib
import hmac
import json
import os
import subprocess
import unittest

from cryptography.hazmat.primitives import hashes, keywrap
from cryptography.hazmat.primitives.kdf.hkdf import HKDF
import test_pdf as core
from test_timestamp import der, seq, oid, integer
from test_security_iso import standard, secure, string, aes_stream

INFO = oid("2881fa040100")
KDF = oid("2881fa040101")
ATTACHED = oid("2881fa040102")
AUTH = oid("2a864886f70d0109100102")
HMAC = oid("2a864886f70d0209")
WRAP = oid("60864801650304012d")
NULL = der(5)
SLOTS = b"[0 0000000000 0000000000 0000000000]"
DIGESTS = {"sha256": 1, "sha384": 2, "sha512": 3, "sha3_256": 8, "sha3_384": 9, "sha3_512": 10}


def token(body, secret, salt, digest="sha256", signature=None, invalid=""):
    def hash_value(blob):
        return hashlib.new(digest, blob).digest()
    kek = HKDF(algorithm=hashes.SHA256(), length=32, salt=salt, info=b"PDFMAC").derive(secret)
    key = os.urandom(32)
    wrap = keywrap.aes_key_wrap(kek, key)
    if invalid == "wrapped":
        wrap = wrap[:-1] + bytes([wrap[-1] ^ 1])
    password = der(0xa3, integer(0), der(0xa0, KDF), seq(WRAP), der(4, wrap))
    digest_id = oid("6086480165030402%02x" % DIGESTS[digest])
    sig = b"" if signature is None else der(0x80, hash_value(signature if invalid != "sig" else b"altered"))
    info = seq(integer(0), der(4, hash_value(body)), sig)
    auth_attrs = [
        seq(oid("2a864886f70d010903"), der(0x31, INFO)),
        seq(oid("2a864886f70d010904"), der(0x31, der(4, hash_value(info if invalid != "content" else b"bad"))))
    ]
    if invalid != "omitProtection":
        protected = seq(seq(digest_id, NULL), der(0xa2, HMAC if invalid != "protection" else WRAP))
        auth_attrs.append(seq(oid("2a864886f70d010934"), der(0x31, protected)))
    if invalid == "duplicate":
        auth_attrs.append(auth_attrs[0])
    attrs = sorted(auth_attrs)
    mac = hmac.digest(key, der(0x31, *attrs), "sha256")
    if invalid == "code":
        mac = mac[:-1] + bytes([mac[-1] ^ 1])
    auth = seq(integer(0), der(0x31, password), seq(HMAC), der(0xa1, digest_id, NULL),
               seq(INFO, der(0xa0, der(4, info))), der(0xa2, *attrs), der(4, mac),
               der(0xa3, *attrs) if invalid == "unauth" else b"")
    return seq(AUTH, der(0xa0, auth)) + (b"\0" if invalid == "padding" else b"")


def envelope(data, sig):
    # This fixture tests the independent binding to the signature octets.
    # Certificate and signature validation are exercised by the CMS tests.
    digest = seq(oid("608648016503040201"), NULL)
    signer = seq(integer(1), seq(seq(), integer(1)), digest, seq(oid("2a864886f70d010101"), NULL),
                 der(4, sig), der(0xa1, seq(ATTACHED, der(0x31, data))))
    signed = seq(integer(1), der(0x31, digest), seq(oid("2a864886f70d010701")), der(0x31, signer))
    return seq(oid("2a864886f70d010702"), der(0xa0, signed)) + bytes(8)


def seal(doc, key, salt, *, digest="sha256", invalid="", attached=False):
    signature = b"signature field" if attached else None
    def encoded(body):
        block = token(body, key, salt, digest, signature, invalid)
        return envelope(block, signature) if attached else block
    pad = string(bytes(len(encoded(b""))))
    doc = doc.replace(b"@TOKEN@", pad)
    start = doc.index(pad)
    end = start + len(pad)
    ranges = b"[0 %010d %010d %010d]" % (start, end, len(doc)-end)
    doc = doc.replace(SLOTS, ranges)
    result = string(encoded(doc[:start]+doc[end:]))
    assert len(result) == len(pad)
    return doc[:start] + result + doc[end:]


def case(*, digest="sha256", invalid="", attached=False, required=True, present=True, recipient=None):
    permissions = -4100 if required else -4
    if recipient is None:
        cfg, key = standard("reader", permissions=permissions)
    else:
        from test_key_agreement import group
        cf, key = group(recipient, [permissions])
        cfg = (b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s5 /Length 256 /V 5 "
               b"/StmF /DefaultCryptFilter /StrF /DefaultCryptFilter /CF << /DefaultCryptFilter " +
               cf + b" >> >>")
    salt = os.urandom(32)
    cfg = cfg[:-2] + b"/KDFSalt " + string(salt) + b" >>"
    ext = (b"/Extensions << /ISO_ [<< /Type /DeveloperExtensions /BaseVersion /2.0 "
           b"/ExtensionLevel 32004 /ExtensionRevision " + string(aes_stream(key, b":2024")) +
           b" /URL " + string(aes_stream(key, b"https://www.iso.org/standard/45877.html")) + b" >>] >>")
    extra = {1: core.CATALOG[:-2] + ext + b" >>", 5: cfg}
    if attached:
        container = envelope(token(b"", key, salt, digest, b"signature field", invalid), b"signature field")
        extra[6] = (b"<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached "
                    b"/ByteRange " + SLOTS + b" /Contents " + string(bytes(len(container))) + b" >>")
        auth = b"/AuthCode << /MACLocation /AttachedToSig /SigObjRef 6 0 R >>"
    else:
        auth = b"/AuthCode << /MACLocation /Standalone /ByteRange " + SLOTS + b" /MAC @TOKEN@ >>"
    doc = secure(aes_stream(key, core.RED), extra)
    if not present:
        return doc, key, salt
    doc = doc.replace(b"/Root 1 0 R", b"/Root 1 0 R " + auth)
    return seal(doc, key, salt, digest=digest, invalid=invalid, attached=attached), key, salt


class TestDocumentMac(unittest.TestCase):
    setUp = core.TestImport.setUp

    def execute(self, data, command, *args):
        self.source.write_bytes(data)
        return subprocess.run([*core.CHECK, command, self.source, *args],
                              env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"), capture_output=True, timeout=30)

    def verify(self, data, revisions=1):
        run = self.execute(data, "inspect")
        self.assertEqual(run.returncode, 0, run.stderr)
        observed = json.loads(run.stdout)["DocumentIntegrity"]
        self.assertEqual(observed["RevisionsVerified"], revisions)
        return observed

    def invalid(self, data):
        issues = json.loads(self.execute(data, "validate").stdout)["Issues"]
        self.assertTrue(any(i["Code"] == "DocumentMac" and i["Severity"] == "Error" for i in issues), issues)
        result = self.execute(data, "render", self.out / "refused")
        self.assertNotEqual(result.returncode, 0)
        self.assertFalse((self.out / "refused").exists())

    def test_document_mac_digest_set_and_optional_algorithm_protection(self):
        for digest in DIGESTS:
            with self.subTest(digest=digest):
                data = case(digest=digest)[0]
                observed = self.verify(data)
                self.assertEqual(observed["Location"], "Standalone")
                self.assertTrue(observed["Required"])
                self.assertEqual(observed["DigestAlgorithm"].lower().replace("-", "_"), digest)
        self.assertFalse(self.verify(case(required=False, invalid="omitProtection")[0])["Required"])

    def test_document_mac_coverage_and_no_release_on_failure(self):
        data = case()[0]
        self.invalid(data + b"\n")
        self.invalid(data.replace(b"/Count 1", b"/Count 2"))
        self.invalid(data.replace(b"/MAC <", b"/MAC  ", 1))
        self.invalid(data.replace(b"[0 000", b"[1 000"))
        self.invalid(data.replace(b"/KDFSalt ", b"/KDFSaltX"))
        self.invalid(case(present=False)[0])
        self.invalid(case(present=False)[0].replace(b"%PDF-2.0", b"%PDF-1.7"))
        for failure in ("wrapped", "content", "protection", "duplicate", "code", "unauth", "padding"):
            with self.subTest(failure=failure):
                self.invalid(case(invalid=failure)[0])

    def test_document_mac_attached_signature_binding_is_independent(self):
        data = case(attached=True)[0]
        self.assertEqual(self.verify(data)["Location"], "AttachedToSig")
        self.invalid(case(invalid="sig", attached=True)[0])
        self.invalid(data.replace(b"signature field".hex().encode(), b"signature Field".hex().encode()))
        self.invalid(data.replace(b"/SigObjRef 6", b"/SigObjRef 4"))

    def test_document_mac_public_recipient_filter(self):
        from test_deferred_crypt import TestDeferredCrypt
        from test_recipient import identity
        from test_key_agreement import mixed
        pair = identity(224)
        with TestDeferredCrypt.credentials(self, pair):
            data = case(recipient=pair[0])[0]
            self.assertTrue(self.verify(data)["Required"])
            self.invalid(data.replace(b"/Count 1", b"/Count 3"))
            self.invalid(case(recipient=pair[0], present=False)[0])
            self.invalid(mixed(pair[0], -4, -4100, -4))
            issues = json.loads(self.execute(mixed(pair[0], -4, -516, -4), "validate").stdout)["Issues"]
            self.assertIn("RecipientPermissions", {i["Code"] for i in issues})
            target = self.out / "recipient-mac.pdf"
            proc = self.execute(data, "rotate", target, "1", "90")
            self.assertEqual(proc.returncode, 0, proc.stderr)
            self.verify(target.read_bytes(), revisions=2)

    def test_document_mac_rotation_binds_every_revision(self):
        data, key, salt = case()
        for iteration in (1, 2):
            target = self.out / ("revision-%d.pdf" % iteration)
            proc = self.execute(data, "rotate", target, "1", str(90*iteration))
            self.assertEqual(proc.returncode, 0, proc.stderr)
            copy = target.read_bytes()
            self.assertTrue(copy.startswith(data))
            self.verify(copy, revisions=iteration+1)
            data = copy
        # The latest MAC alone is valid. An earlier save was modified in
        # a way that leaves the page tree and the final byte range intact.
        prefix, suffix = data.rsplit(b"/ByteRange ", 1)
        prefix = prefix.replace(b"/Count 1", b"/Count 2", 1)
        start = suffix.index(b"/MAC <") + 5
        end = suffix.index(b">", start)+1
        doc = prefix + b"/ByteRange " + SLOTS + b" /MAC @TOKEN@" + suffix[end:]
        self.invalid(seal(doc, key, salt))
