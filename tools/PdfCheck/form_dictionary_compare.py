"""Independent field tree, DA token and saved XHTML checks on synthetic examples."""
import argparse
from collections import Counter
import io
import json
from pathlib import Path
import subprocess
import tempfile

from lxml import etree
import pymupdf as mu
import pypdf
from pypdf.generic import ContentStream, DecodedStreamObject, NumberObject

import test_pdf as core
import test_document as basic
from test_form_save import textbox
from test_form_validation import FONT


def fixture(modern, cycle):
    objects = {}
    roots, terminals = [], []
    for i in range(32):
        root = 5+3*i
        roots.append(b"%d 0 R" % root)
        objects[root] = b"<< /FT /Tx /DV (0) /T (order-%d) /Kids [%d 0 R %d 0 R] >>" % (i,root+1,root+2)
        for j in (0,1):
            terminal = root+j+1
            cases = [b"/V (A)", b"/V <FEFF0041>", b"/V (A) /DV (0)",
                     b"/V (B)", b"/V (A) /DV (1)", b"/V (A) /FT /Ch"]
            data = cases[(i+cycle)%len(cases) if j else 0]
            key = b"charge" if j and cycle%2 else b"amount"
            font = b"/F1" if (terminal+cycle)%7 == 0 else b"/F0"
            mode = (b"3.0",b"2",b"7",b"8",b"0",b"1")[(terminal+cycle)%6]
            color = b"1 0 0" if (terminal+cycle)%5 else b"0 1"
            matrix = b"1 0 0 1 4 5 Tm " * ((terminal+cycle)%3)
            program = font+b" 0 Tf % Ignore /Fake 5 Tf\n"+mode+b" Tr "+matrix+color+b" rg"
            objects[terminal] = (b"<< /Type /Annot /Subtype /Widget /Rect [0 0 0 0] /P 3 0 R "
                                 b"/Parent %d 0 R /T ("%root+key+b") "+data+b" /DA <"+program.hex().encode()+b"> >>")
            terminals.append(b"%d 0 R" % terminal)
    objects[1] = basic.catalog(b"/AcroForm << /Fields ["+b" ".join(roots)+b"] "+FONT+b">>")
    objects[3] = basic.page(b"/Resources << >> /Annots ["+b" ".join(terminals)+b"]")
    data = core.pdf(b"q Q", objects)
    return data.replace(b"%PDF-1.7",b"%PDF-2.0") if modern else data


def tree_reference(pdf, stats):
    # MuPDF verifies actual page ownership and local parent references.
    # pypdf independently resolves the field dictionaries and tokenizes DA.
    doc = pypdf.PdfReader(io.BytesIO(pdf),strict=True)
    form = doc.trailer["/Root"]["/AcroForm"]
    fonts = form["/DR"]["/Font"]
    expected, fields = set(), {}
    with mu.open(stream=pdf,filetype="pdf") as source:
        assert not source.is_repaired
        found = {n for n, kind, _ in source[0].annot_xrefs() if kind == mu.PDF_ANNOT_WIDGET}
        for ref in form["/Fields"]:
            parent = ref.get_object()
            for item in parent["/Kids"]:
                stats["terminals"] += 1
                field = item.get_object()
                obj = item.idnum
                found.remove(obj)
                assert source.xref_get_key(obj,"Parent")==("xref",f"{ref.idnum} 0 R")
                assert field.raw_get("/Parent").idnum==ref.idnum
                path = (parent["/T"],field["/T"])
                effective = tuple(field.get(k,parent.get(k)) for k in ("/FT","/V","/DV"))
                if path in fields:
                    stats["shared"] += 1
                    if fields[path] != effective:
                        expected.add((obj,"identity"))
                fields[path] = effective
                program = DecodedStreamObject()
                program.set_data(field["/DA"].original_bytes)
                matrices = 0
                for operands,op in ContentStream(program,doc).operations:
                    stats["operators"] += 1
                    if op == b"Tf":
                        if operands[0] not in fonts:
                            expected.add((obj,"fontResource"))
                    elif op == b"Tm":
                        matrices += 1
                        if matrices>1:
                            expected.add((obj,"appearanceMatrix"))
                    elif op == b"Tr":
                        if not isinstance(operands[0],NumberObject) or not 0<=operands[0]<=7:
                            expected.add((obj,"appearanceOperand"))
                    elif op == b"rg":
                        if len(operands)!=3:
                            expected.add((obj,"appearanceOperand"))
                    else:
                        raise AssertionError(op)
        assert not found
    return expected


def issues(path):
    proc = subprocess.run([*core.CHECK,"validate",path],capture_output=True,timeout=60)
    assert proc.returncode in (0,1,3),proc.stderr
    report = json.loads(proc.stdout)
    assert not report["Recovered"] and report["OmittedIssues"]==0
    return {(i["ObjectNumber"],i["Code"][5:]) for i in report["Issues"] if i["Code"].startswith("form.")}


def rich(source, target, modern, stats):
    for number, text in enumerate(["Apple & Pear","A  <B>","Äpfel","Δεκέμβριος","Цена","A\nB","x &"*3100,"é"+"&"*7000]):
        data = textbox(more=b"/Ff 33558528",modern=modern)
        source.write_bytes(data)
        def save(operation, value):
            proc = subprocess.run([*core.CHECK,"inspect",source,operation,"given",value,"--form-copy",target],
                                  capture_output=True, timeout=60)
            assert proc.returncode == 0, proc.stderr
            result = target.read_bytes()
            assert result.startswith(source.read_bytes()) and source.read_bytes()==data
            target.unlink()
            return result
        data = save("--set",text)
        for revision in (2,3):
            source.write_bytes(data)
            assert not issues(source)
            doc = pypdf.PdfReader(io.BytesIO(data),strict=True)
            field = doc.trailer["/Root"]["/AcroForm"]["/Fields"][0].get_object()
            assert field["/V"] == text
            value = field["/RV"]
            if hasattr(value,"get_data"):
                xml = value.get_data()
                stats["stream"] += 1
            else:
                xml = str(value).encode("utf-8")
                stats["string"] += 1
            root = etree.fromstring(xml,etree.XMLParser(no_network=True,resolve_entities=False))
            assert root.tag=="{http://www.w3.org/1999/xhtml}body"
            if not modern:
                prefix = "{http://www.xfa.org/schema/xfa-data/1.0}"
                assert root.get(prefix+"contentType")=="text/html" and root.get(prefix+"spec")=="2.4"
                assert field["/DS"]=="text-align:left"
            assert "".join(root.itertext())==text.replace("\n","")
            assert len(root.xpath("//*[local-name()='br']"))==text.count("\n")
            with mu.open(stream=data,filetype="pdf") as other:
                assert not other.is_repaired and other.version_count==revision
                assert other.xref_get_key(5,"V")==("string",text)
                assert other.xref_is_stream(field["/AP"].raw_get("/N").idnum)
            stats["savedValues"] += 1
            if revision==2:
                text = f"Label {number}"
                data = save("--rich", f'<body xmlns="http://www.w3.org/1999/xhtml"><p><b>{text}</b></p></body>')


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--out",type=Path,required=True)
    args = parser.parse_args()
    results = {"PyMuPDF":mu.VersionBind,"pypdf":pypdf.__version__,
               "libxml":list(etree.LIBXML_VERSION),"editions":{}}
    with tempfile.TemporaryDirectory() as d:
        path = Path(d)/"input.pdf"
        for modern in (False,True):
            stats = Counter()
            for cycle in range(6):
                data = fixture(modern,cycle)
                expected = tree_reference(data,stats)
                path.write_bytes(data)
                got = issues(path)
                assert expected==got, (modern,cycle,len(got),sorted(expected-got)[:5],sorted(got-expected)[:5])
                stats.update(code for _,code in got)
                stats["documents"] += 1
            rich(path,Path(d)/"rich.pdf",modern,stats)
            assert stats["stream"] >= 1 and stats["string"] >= 1
            results["editions"]["2.0" if modern else "1.7"]=stats
    args.out.write_text(json.dumps(results,indent=2)+"\n",encoding="utf-8")
    print(json.dumps(results))


if __name__=="__main__":
    main()
