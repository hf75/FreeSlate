"""Cross-check local attachment bytes and ef navigation on a known fixture.

The control requires one typed indirect Filespec with an F entry and an EF/F
stream per EmbeddedFiles name. It assumes no additional attachment sources.
It reads the input locally and writes no filenames, metadata or payloads.
"""
import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path
import subprocess
from urllib.parse import quote_from_bytes

import pymupdf
import pypdf

from test_pdf import CHECK


def raw(value):
    return value.original_bytes if isinstance(value, str) else bytes(value)


def digest(data):
    return hashlib.sha256(data).hexdigest().upper()


def compare(path):
    def run(command, *args):
        process = subprocess.run([*CHECK, command, path, *args], capture_output=True, timeout=60)
        if process.returncode:
            raise RuntimeError(f"PdfCheck {command} exited with code {process.returncode}")
        return json.loads(process.stdout)

    files = {f["ObjectNumber"]: f for f in run("file-specs")["Files"]}
    attachments = run("inspect", "1")["Attachments"]
    with pymupdf.open(path) as reference:
        hashes = Counter(digest(reference.embfile_get(i)) for i in range(reference.embfile_count()))
    if not hashes or hashes != Counter(item["Hash"] for item in attachments):
        raise ValueError("Attachment count or data differs from MuPDF")

    def pairs(tree, depth=0):
        if depth > 64:
            raise ValueError("EmbeddedFiles tree depth limit")
        names = tree.get("/Names", [])
        if len(names) % 2:
            raise ValueError("Incomplete name and value pair")
        for i in range(0, len(names), 2):
            yield raw(names[i]), names[i + 1]
        for child in tree.get("/Kids", []):
            yield from pairs(child.get_object(), depth + 1)

    matched = set()
    with path.open("rb") as stream:
        reader = pypdf.PdfReader(stream)
        for key, entry in pairs(reader.root_object["/Names"]["/EmbeddedFiles"]):
            spec = entry.get_object()
            if files[entry.idnum]["F"] != raw(spec["/F"]).hex().upper():
                raise ValueError("File name bytes differ from pypdf")
            fragment = "ef=" + quote_from_bytes(key, safe="") + "&page=1"
            step, = run("fragment", fragment)
            if not step["Resolved"] or step["EmbeddedFragment"] != "page=1":
                raise ValueError("Embedded target or parameter scope differs")
            index = step["AttachmentIndex"]
            if attachments[index]["Hash"] != digest(spec["/EF"]["/F"].get_data()):
                raise ValueError("Selected stream differs from pypdf")
            matched.add(index)
    if len(matched) != len(attachments):
        raise ValueError("Some attachments have no matching ef selection")
    print(json.dumps(dict(attachments=len(attachments), matches=len(matched))))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    compare(parser.parse_args().input)
