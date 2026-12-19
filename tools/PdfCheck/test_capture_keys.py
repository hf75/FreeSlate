"""Independent byte calculations and Web Capture URL matching, 14.10.3."""
from hashlib import md5
import json
import subprocess
import unittest

import test_pdf as core


def calculate(*requests):
    data="".join(json.dumps(r)+"\n" for r in requests).encode()
    proc=subprocess.run([*core.CHECK,"capture-keys"],input=data,capture_output=True,timeout=40,check=True)
    records=[json.loads(line) for line in proc.stdout.splitlines()]
    if len(records)!=len(requests):
        raise AssertionError((len(records),len(requests)))
    return records


class TestCaptureKeys(unittest.TestCase):
    def test_absolute_relative_network_and_literal_escape_spelling(self):
        for edition in "1.7","2.0":
            cases=[
                ("HTTP://EXAMPLE.ORG:80/Some/A/.././B/?Q=1#fragment","http://example.org/Some/B/?Q=1"),
                ("FTP://Name:Secret@ExAmPlE.org:21/path","ftp://Name:Secret@example.org/path"),
                ("file://LocalHost/a/./b/../c","file:///a/c"),
                ("http://[2001:DB8::9]:80/q","http://[2001:db8::9]/q"),
                ("//New:8080/a/../g","http://new:8080/g"),("../g","http://base.test/a/g"),
                ("?x=/../here","http://base.test/a/b/page?x=/../here"),
                ("#x#y","http://base.test/a/b/page?a"),("","http://base.test/a/b/page?a"),
                ("../%2E%2e/%2F%20%20","http://base.test/a/%2E%2e/%2F%20%20"),
                ("./u//v/..","http://base.test/a/b/u//"),
                ("../../../z","http://base.test/"+("../" if edition=="1.7" else "")+"z")]
            results=calculate(*(dict(Url=source,Edition=edition,Base="Http://Base.Test:80/a/b/page?a") for source,_ in cases))
            self.assertEqual([r["url"]["Key"] for r in results],[expected for _,expected in cases])

    def test_relative_parameter_and_invalid_url_rules(self):
        old,new=calculate(*(dict(Url=";v",Base="ftp://H/a/b;c?q",Edition=e) for e in ("1.7","2.0")))
        self.assertEqual(old["url"]["Key"],"ftp://h/a/b;v")
        self.assertEqual(new["url"]["Key"],"ftp://h/a/;v")
        for r in calculate(*[dict(Url=u) for u in ("rel","http://e/%0G","http://e/%","h ttp://e/",":missing","http:///nowhere",
                                                "http://host:two/","http://[abc/","http://x/ä")]):
            self.assertEqual(r.get("Error"),"FormatException")

    def test_same_path_compares_network_but_preserves_path_case(self):
        initial="http://SITE.test:80/A/b/start.html"
        values=("HTTP://site.TEST/A/b/more/leaf?x","http://site.test/a/b/leaf","http://site.test/A/beta/file",
                "http://site.test:81/A/b/x","ftp://site.test/A/b/x","http://other.test/A/b/x")
        result=calculate(*(dict(Url=u,Initial=initial) for u in values))
        self.assertEqual([(r["SameSite"],r["SamePath"]) for r in result],
                         [(True,True),(True,False),(True,False),(True,False),(True,False),(False,False)])

    def test_source_digest_uses_ordered_unique_auxiliaries_and_pdf_exception(self):
        images=[bytes(range(256)),b"one image",b"same text in a second location"]
        ids=[md5(image).digest() for image in images]
        for image,actual in zip(images,calculate(*(dict(Source=s.hex()) for s in images)),strict=True):
            self.assertEqual(bytes.fromhex(actual["Id"]),md5(image).digest())
        text=b"Hello"; source=b"<p>Hello</p>"
        options=[(0,1,1,0,2),(2,0,1),(0,1,2),()]
        results=calculate(*(dict(Source=source.hex(),Text=text.hex(),Auxiliary=[ids[x].hex() for x in seq]) for seq in options))
        for seq,r in zip(options,results,strict=True):
            self.assertEqual(bytes.fromhex(r["TextId"]),md5(text).digest())
            self.assertEqual(bytes.fromhex(r["Id"]),md5(source+b"".join(ids[x] for x in dict.fromkeys(seq))).digest())
        pdf=b"%PDF-1.7\nbinary\0"
        single,=calculate(dict(Source=pdf.hex(),PdfSource=True,Auxiliary=[i.hex() for i in ids]))
        self.assertEqual(bytes.fromhex(single["Id"]),md5(pdf).digest())

    def test_name_escaping_all_bytes_and_form_nibbles(self):
        prefix=b"a.b\x00\xff"
        values=[bytes(range(n,n+16)) for n in range(0,256,16)]+[b"\0.\\"*5+b"\0"]
        results=calculate(*(dict(Id=value.hex(),Field="intro.section",Destination=prefix.hex()) for value in values))
        for raw,r in zip(values,results,strict=True):
            suffix=raw.replace(b"\\",b"\\\\").replace(b"\0",b"\\0").replace(b".",b"\\p")
            self.assertEqual(bytes.fromhex(r["Destination"]),prefix+suffix)
            self.assertEqual(r["Field"],"intro.section"+"".join(chr(65+int(n,16)) for n in suffix.hex()))
        short,bad=calculate(dict(Source="00",Auxiliary=["ff"]),dict(Id="00",Destination="11"))
        self.assertEqual([short["Error"],bad["Error"]],["ArgumentException"]*2)
