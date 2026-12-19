"""Independent verification of synthetic password-protected static copies. Requires pyHanko."""
from collections import Counter
import argparse
import hashlib
from importlib.metadata import version
import io
import itertools
import json
from pathlib import Path
import subprocess
import tempfile

import pymupdf as mu
import pypdf
from pyhanko.pdf_utils.reader import PdfFileReader

from test_pdf import CHECK
from test_static_patterns import periodic
from test_static_output import gradient
from viewer_fixtures import destinations, interactive


def verify(ok, msg):
    if not ok:
        raise ValueError(msg)


def grants():
    for kind in (0, 4, 2052):
        for bits in itertools.product((False, True), repeat=5):
            yield kind | sum(bit for bit, enabled in zip((8, 16, 32, 256, 1024), bits, strict=True) if enabled)


def pages(doc):
    return [(page.rect.width, page.rect.height, hashlib.sha256(page.get_pixmap(alpha=False).samples).digest(),
             [x.get("page") for x in page.get_links()]) for page in doc]


def streams(reader):
    values = {}
    for number in reader.xref[0]:
        obj = reader.get_object(number)
        if isinstance(obj, pypdf.generic.StreamObject):
            values[number] = hashlib.sha256(obj.get_data()).digest()
    return values


def run(folder):
    totals = Counter()
    seen = set()
    for edition in ("1.7", "2.0"):
        originals = {}
        for i, data in enumerate([destinations(), gradient(step=True), periodic(), interactive()]):
            source = folder / f"source-{i}.pdf"
            source.write_bytes(data)
            target = folder / f"reference-{edition}-{i}.pdf"
            options = ["--navigation"] + (["--pdf20"] if edition=="2.0" else [])
            subprocess.run([*CHECK, "static-copy", source, target, *options], check=True, capture_output=True, timeout=90)
            with mu.open(target) as doc:
                expected = pages(doc), doc.get_toc()
            originals[i] = source, data, expected, streams(pypdf.PdfReader(target, strict=True))
        for index, mask in enumerate(grants()):
            source, data, expected, content = originals[index % len(originals)]
            path = folder / f"protected-{edition}-{mask}.pdf"
            settings = dict(user="Test.Open", owner="Synthetic.Owner", permissions=mask)
            subprocess.run([*CHECK, "static-copy", source, path, *options, "--protect"], check=True, capture_output=True,
                           timeout=90, input=json.dumps(settings).encode())
            verify(source.read_bytes()==data, "source changed")
            blob = path.read_bytes()
            word = 0xfffff2c0 | mask
            read = pypdf.PdfReader(io.BytesIO(blob), strict=True)
            dictionary = read.trailer["/Encrypt"]
            file_id = read.trailer["/ID"][0].original_bytes
            verify(file_id not in seen, "repeated identifier")
            seen.add(file_id)
            verify(dictionary["/P"]==word-(1<<32), "permission word")
            verify(dictionary["/R"]==(6 if edition=="2.0" else 4), "handler revision")
            for role, password, code in (("USER",settings["user"],1), ("OWNER",settings["owner"],2)):
                h = PdfFileReader(io.BytesIO(blob), strict=True)
                access = h.decrypt(password)
                verify(access.status.name==role, "pyHanko role")
                verify(access.permission_flags.as_uint32()==word, "pyHanko permission word")
                verify(h.total_revisions==1 and h.root["/Pages"]["/Count"]==len(expected[0]), "pyHanko page tree")
                read = pypdf.PdfReader(io.BytesIO(blob), strict=True)
                verify(int(read.decrypt(password))==code, "pypdf role")
                actual = streams(read)
                verify(actual==content, "decoded streams")
                with mu.open(stream=blob,filetype="pdf") as doc:
                    verify(doc.needs_pass and doc.authenticate(password)==2*code, "MuPDF role")
                    # MuPDF reports the authenticated principal's effective access.
                    # pyHanko and the encryption dictionary expose the stored user word.
                    effective = -4 if role=="OWNER" else word-(1<<32)
                    verify(not doc.is_repaired and doc.permissions==effective, "MuPDF permissions")
                    verify((pages(doc),doc.get_toc())==expected, "MuPDF pages, links and outlines")
                totals.update(authentications=1,streamComparisons=len(actual),pageComparisons=len(expected[0]))
            totals.update(outputs=1)
            totals[edition]+=1
            if (index+1)%16==0:
                print(edition,index+1,flush=True)
    verify(totals["outputs"]==192 and len(seen)==192,"incomplete permission combinations")
    return totals


if __name__=="__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path,required=True)
    args = cli.parse_args()
    with tempfile.TemporaryDirectory() as work:
        totals = run(Path(work))
    record = dict(versions={k:version(k) for k in ("pyhanko","pypdf","pymupdf")},counts=totals)
    args.out.write_text(json.dumps(record,indent=2)+"\n", encoding="utf-8")
    print(record)
