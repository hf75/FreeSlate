"""Independent X.509 identities, CMS envelopes and PDF permission groups."""
import base64
import hashlib
from io import BytesIO
import json
import re
import struct
import subprocess
import unittest

from cryptography.hazmat.primitives import padding,serialization
from cryptography.hazmat.primitives.asymmetric import ec
from cryptography.hazmat.primitives.ciphers import Cipher,algorithms,modes
from pypdf.generic import read_object

import test_pdf as core
import test_deferred_crypt as deferred
import test_incremental_copy as copies
import test_validation as diag
from test_key_agreement import make_cert


ALL=4|8|16|32|256|1024|2048


def recipient(pair,permissions=0,full=False):
    data=pair[0].public_bytes(serialization.Encoding.DER)
    return dict(certificate=base64.b64encode(data).decode(),permissions=permissions,fullControl=full)


def settings(data):
    # The encryption dictionary itself is clear and direct-valued.
    # Parse this one dictionary without constructing a document reader.
    match=re.search(rb"/Encrypt\s+(\d+) 0 R",data[data.rindex(b"\ntrailer"):])
    raw=data.split(b"\n"+match[1]+b" 0 obj\n",1)[1]
    return read_object(BytesIO(raw),None)


def envelopes(data):
    cf=settings(data)["/CF"]["/DefaultCryptFilter"]
    return [v.original_bytes for v in cf["/Recipients"]]


def word(permissions=0,full=False):
    return -3392 | permissions | (2 if full else 0)


def typed_pair(curve,number):
    # Different issuer/serial identities, including the leading sign octet.
    return make_cert(curve,serial=number)



def rsa_control(envelope,pair,count):
    """Check only the fixed DER layout generated for these RSA fixtures."""
    def entries(body,tags):
        values=[]
        for tag in tags:
            assert body[0]==tag
            n=body[1];i=2
            if n>127:
                length=n-128
                n=int.from_bytes(body[i:i+length],"big")
                i+=length
            values.append(body[i:i+n])
            body=body[i+n:]
        assert not body
        return values
    from test_timestamp import der,seq,oid,integer
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.asymmetric import padding as rsa_pad
    cert,key=pair
    content,=entries(envelope,[48])
    kind,wrapper=entries(content,[6,160])
    assert kind==bytes.fromhex("2a864886f70d010703")
    body,=entries(wrapper,[48])
    version,keys,cipher=entries(body,[2,49,48])
    assert version==b"\0"
    kind,algorithm,encrypted=entries(cipher,[6,48,128])
    assert kind==bytes.fromhex("2a864886f70d010701")
    cipher_name,iv=entries(algorithm,[6,4])
    assert cipher_name==bytes.fromhex("60864801650304012a") and len(iv)==16
    digest=seq(oid("608648016503040201"),der(5))
    mask=seq(oid("2a864886f70d010108"),digest)
    expected=oid("2a864886f70d010107")+seq(der(160,digest),der(161,mask))
    for block in entries(keys,[48]*count):
        v,rid,method,wrapped=entries(block,[2,48,48,4])
        assert v==b"\0" and method==expected
        if rid!=cert.issuer.public_bytes()+integer(cert.serial_number):continue
        secret=key.decrypt(wrapped,rsa_pad.OAEP(rsa_pad.MGF1(hashes.SHA256()),hashes.SHA256(),None))
        assert len(secret)==32
        cipher=Cipher(algorithms.AES(secret),modes.CBC(iv)).decryptor()
        data=cipher.update(encrypted)+cipher.finalize()
        unpad=padding.PKCS7(128).unpadder()
        return unpad.update(data)+unpad.finalize()
    raise AssertionError("Expected this fixture's recipient record")


def recover(seed,lists,modern):
    return (hashlib.sha256(seed+b"".join(lists)).digest() if modern else
            hashlib.sha1(seed+b"".join(lists)).digest()[:16])


def decrypted_content(data,secret,modern):
    # The reader is never asked to export the content of a restricted file.
    # These are generated fixtures with full access for the supplied key.
    page=re.search(rb"/Type /Page\b",data)
    page_start=data.rindex(b" obj\n",0,page.start())
    page_end=data.index(b"endobj",page.end())
    number=re.search(rb"/Contents\s+(\d+)\s+0 R",data[page_start:page_end])[1]
    body=data.split(b"\n"+number+b" 0 obj\n",1)[1]
    size=int(re.search(rb"/Length\s+(\d+)",body)[1])
    payload=body.split(b"stream\n",1)[1][:size]
    if not modern:
        address=int(number).to_bytes(3,"little")+b"\0\0sAlT"
        secret=hashlib.md5(secret+address).digest()[:16]
    dec=Cipher(algorithms.AES(secret),modes.CBC(payload[:16])).decryptor()
    data=dec.update(payload[16:])+dec.finalize()
    unpad=padding.PKCS7(128).unpadder()
    result=unpad.update(data)+unpad.finalize()
    if b"/FlateDecode" in body.split(b"stream\n",1)[0]:
        import zlib
        result=zlib.decompress(result)
    return result


class TestRecipientOutput(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    credentials=deferred.TestDeferredCrypt.credentials
    validate=copies.TestIncrementalCopy.validate

    @classmethod
    def setUpClass(cls):
        cls.a,cls.b,cls.c,cls.other=[typed_pair(None,i) for i in (0x80,129,130,131)]
        cls.curves=[typed_pair(curve,serial) for serial,curve in enumerate(
            (ec.SECP256R1(),ec.SECP384R1(),ec.SECP521R1()),0x8100)]

    def write(self,recipients,modern=True,*,extra=(),fail=False,source=None):
        self.source.write_bytes(source or diag.base())
        path=self.out/("recipients-%d.pdf"%len(list(self.out.glob("recipients-*.pdf"))))
        result=subprocess.run([*core.CHECK,"static-copy",self.source,path,"--recipients",
                               *(["--pdf20"] if modern else []),*extra],
                              input=json.dumps(recipients).encode(),capture_output=True,timeout=75)
        self.assertEqual(result.returncode,2 if fail else 0,result.stderr[:160])
        self.assertEqual(path.exists(),not fail)
        if not fail:return path.read_bytes()

    def test_grouped_envelopes_and_effective_grant(self):
        for modern in (False,True):
            grants=[recipient(self.a,4),recipient(self.b,ALL,True),recipient(self.c,4)]
            data=self.write(grants,modern)
            cfg=settings(data)
            self.assertEqual(cfg["/V"],5 if modern else 4)
            self.assertEqual(cfg["/Filter"],"/Adobe.PubSec")
            self.assertEqual(cfg["/SubFilter"],"/adbe.pkcs7.s5")
            self.assertNotIn("/Recipients",cfg)
            self.assertEqual(cfg["/StrF"],cfg["/StmF"])
            self.assertEqual(cfg["/StmF"],"/DefaultCryptFilter")
            self.assertEqual(cfg.get("/P"),None if modern else word(4))
            cf=cfg["/CF"]["/DefaultCryptFilter"]
            self.assertEqual((cf["/Length"],cf["/CFM"]),(256,"/AESV3") if modern else (128,"/AESV2"))
            lists=envelopes(data)
            self.assertEqual(len(lists),2)
            for pair,grant,can_edit in [(self.a,word(4),False),(self.b,-2,True),(self.c,word(4),False)]:
                with self.credentials(pair):
                    self.assertEqual(self.render(data),(255,0,0))
                    self.assertEqual(self.info["Permissions"],grant)
                    rights=self.info["AccessRights"]
                    self.assertEqual(rights["Principal"],"Recipient")
                    self.assertTrue(rights["CanPrint"])
                    for name in ("CanCopy","CanModify","CanPrintHighQuality","CanChangeEncryption"):
                        self.assertEqual(rights[name],can_edit)
                    report=self.validate(data)
                    self.assertEqual(report["Outcome"],"NoViolationsDetected",report["Issues"][:4])

    def test_independent_der_and_permission_byte_order(self):
        previous=None
        for modern in (False,True):
            for _ in range(2):
                data=self.write([recipient(self.a,ALL,True),recipient(self.b,4),recipient(self.c,4)],modern)
                lists=envelopes(data)
                seeds=[]
                for idx,pair,grant in ((0,self.a,-2),(1,self.b,word(4)),(1,self.c,word(4))):
                    payload=rsa_control(lists[idx],pair,idx+1)
                    self.assertEqual(len(payload),24)
                    self.assertEqual(payload[20:],struct.pack(">i" if modern else "<i",grant))
                    seeds.append(payload[:20])
                self.assertEqual(len(set(seeds)),1)
                self.assertNotEqual(seeds[0],previous)
                previous=seeds[0]
                self.assertNotIn(seeds[0],data)
                secret=recover(seeds[0],lists,modern)
                result=decrypted_content(data,secret,modern)
                self.assertIn(b" cm",result)
                self.assertNotIn(result,data)

    def test_mixed_transport_and_agreement_envelopes(self):
        for modern in (False,True):
            pairs=[self.a,*self.curves]
            saved=self.write([recipient(pair,16) for pair in pairs],modern)
            self.assertEqual(len(envelopes(saved)),1)
            for pair in pairs:
                with self.credentials(pair):
                    self.assertEqual(self.render(saved),(255,0,0))
                    self.assertEqual(self.info["Permissions"],word(16))
                    self.assertFalse(self.info["AccessRights"]["CanChangeEncryption"])
                    self.assertTrue(self.info["AccessRights"]["CanCopy"])
                    report=self.validate(saved)
                    self.assertEqual(report["Outcome"],"NoViolationsDetected",report["Issues"][:4])
            with self.credentials(self.other):
                self.render(saved,fail="UnauthorizedAccessException")
                report=self.validate(saved)
                self.assertEqual(report["PagesExamined"],0)
                self.assertIn("CredentialsRequired",{i["Code"] for i in report["Issues"]})

    def test_invalid_certificates_conflicting_rights_and_source_access(self):
        valid=recipient(self.a,4)
        denied=make_cert(None,serial=0x2180,allowed=False)
        restricted=make_cert(ec.SECP384R1(),serial=0x2181,allowed=False)
        duplicate_id=typed_pair(None,0x80)
        for entries in ([],[{}],[valid,valid],[valid,recipient(self.a,16)],[valid,recipient(duplicate_id)],
                        [valid,recipient(denied)],[valid,recipient(restricted)],[dict(valid,other=5)],
                        [dict(valid,certificate="%%%%")],[dict(valid,certificate="AAAA")],
                        [recipient(self.a,8,True)],[recipient(self.a,2048)],[recipient(self.a,1)]):
            self.write(entries,fail=True)
        for extra in [("--protect",),("--recipients",)]:
            self.write([valid],extra=extra,fail=True)
        data=self.write([valid,recipient(self.b,16)])
        with self.credentials(self.a):
            self.write([recipient(self.other,ALL)],fail=True,source=data)
        with self.credentials(self.b):
            copy=self.write([recipient(self.other,16)],source=data)
        with self.credentials(self.other):
            self.assertEqual(self.render(copy),(255,0,0))
        with self.credentials(self.b):
            self.render(copy,fail="UnauthorizedAccessException")

    def test_recipient_permissions_and_encryption_survive_an_append(self):
        data=self.write([recipient(self.a,8|16),recipient(self.b,16)])
        with self.credentials(self.a):
            request=self.out/"rotation.json"
            request.write_text('{"Pages":[{"Page":1,"Rotation":90}]}')
            self.source.write_bytes(data)
            target=self.out/"updated.pdf"
            p=subprocess.run([*core.CHECK,"amend",self.source,target,request],timeout=45,capture_output=True)
            self.assertEqual(p.returncode,0,p.stderr)
            saved=target.read_bytes()
            self.assertEqual(saved[:len(data)],data)
            self.assertEqual(self.source.read_bytes(),data)
            self.assertEqual(envelopes(saved),envelopes(data))
            self.assertEqual(self.validate(saved)["Outcome"],"NoViolationsDetected")
        with self.credentials(self.b):
            self.assertEqual(self.render(saved),(255,0,0))
            self.assertEqual(self.info["Permissions"],word(16))
            self.assertFalse(self.info["AccessRights"]["CanModify"])
            copies.TestIncrementalCopy.amend(self,saved,dict(Pages=[dict(Page=1,Rotation=0)]),fail=True)
