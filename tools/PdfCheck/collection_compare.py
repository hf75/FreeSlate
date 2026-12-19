"""Check portfolio revisions with independent parsers and with page rasters.

Run after building PdfCheck. Only synthetic local members are opened.
"""
import argparse
import hashlib
import io
import json
from pathlib import Path
import tempfile

import pymupdf as fitz
import pypdf

from test_collection import action, add, flat, portfolio, run, value


def require(condition, label):
    if not condition:
        raise ValueError(label)


def entries(node, depth, audit):
    tree = node.get_object()
    audit["levels"] = max(audit["levels"], depth + 1)
    if "/Kids" in tree:
        result = []
        for child in tree["/Kids"]:
            require(isinstance(child, pypdf.generic.IndirectObject), "direct name tree child")
            result.extend(entries(child, depth + 1, audit))
    else:
        pairs = tree["/Names"]
        require(len(pairs) % 2 == 0, "odd number of name tree elements")
        result = [(pairs[i],pairs[i + 1]) for i in range(0,len(pairs),2)]
    if depth:
        lo, hi = tree["/Limits"]
        require(result and result[0][0] == lo and result[-1][0] == hi, "wrong limits")
        audit["limits"] += 1
    else:
        require("/Limits" not in tree, "root has limits")
        keys = [k.original_bytes for k,_ in result]
        require(keys == sorted(set(keys)), "tree is not bytewise ordered")
    return result


def hierarchy(collection):
    rows = {}
    def visit(raw, parent=None):
        require(isinstance(raw,pypdf.generic.IndirectObject) and raw.idnum not in rows,"repeated folder")
        node = raw.get_object()
        rows[raw.idnum] = node
        if parent is None:
            require("/Parent" not in node and "/Next" not in node, "root links")
        else:
            require(node.raw_get("/Parent").idnum == parent.idnum, "parent")
        if "/Child" in node:
            visit(node.raw_get("/Child"), raw)
        if "/Next" in node:
            visit(node.raw_get("/Next"),parent)
    visit(collection.raw_get("/Folders"))
    nodes = {item["/ID"]:item for item in rows.values()}
    require(set(nodes) == {0,1,3,7} and len(rows)==4, "folder IDs")
    require(nodes[1]["/Parent"]["/ID"] == 0 and nodes[3]["/Parent"]["/ID"]==1, "moved folder")
    require(nodes[3]["/Private"] == 99 and nodes[0]["/Private"] == "root","folder metadata")
    require(nodes[3]["/Thumb"].get_data() == b"\x33\x44\x55", "folder thumbnail")
    require(nodes[1]["/CI"]["/title"] == "Records", "folder cell")
    require(nodes[0]["/Free"] == [2,2,4,6,8,11], "ID ranges")
    return len(nodes)


def check(before, after, expected, modern, n, result):
    require(after.startswith(before) and len(after)>len(before),"source history")
    # pypdf warns when the latest subsection starts above zero. Verify
    # every offset literally, independent of any parser recovery logic.
    start = int(after.rsplit(b"startxref",1)[1].split()[0])
    xref = io.BytesIO(after[start:])
    require(xref.readline().strip()==b"xref","missing revision table")
    while (line := xref.readline().strip())!=b"trailer":
        low, count = map(int,line.split())
        require(low>0 and count>0,"unexpected empty or zero subsection")
        for number in range(low,low+count):
            row = xref.readline()
            pos, gen, flag = row.split()
            require(len(row)==20 and flag==b"n" and int(pos)>=len(before) and
                    after.startswith(b"%d %d obj"%(number,int(gen)),int(pos)),"wrong revision offset")
            result["revisionOffsets"] += 1
    reader = pypdf.PdfReader(io.BytesIO(after),strict=True)
    root = reader.root_object
    collection = root["/Collection"]
    tree = root["/Names"]["/EmbeddedFiles"]
    pairs = entries(tree,0,result)
    require(len(pairs) == len(expected), "member count")
    for key,ref in pairs:
        require(isinstance(ref,pypdf.generic.IndirectObject), "direct file specification")
        spec = ref.get_object()
        stream = spec["/EF"]["/F"]
        require(expected[str(key)] == stream.get_data(), "decoded payload")
        if "/Params" in stream and "/CheckSum" in stream["/Params"]:
            require(stream["/Params"]["/CheckSum"].original_bytes ==
                    hashlib.md5(expected[str(key)],usedforsecurity=False).digest(), "file checksum")
            result["checksums"] += 1
        if key == collection["/D"]:
            require(spec["/UF"] == f"Büro{n}.pdf", "renamed file specification")
            require(isinstance(spec.raw_get("/CI"),pypdf.generic.IndirectObject), "direct CI")
            ci = spec["/CI"]
            require(ci["/cost"]["/P"] == "EUR " and ci["/cost"]["/D"] == n + .75, "bad subitem")
            require(stream["/Params"]["/CreationDate"] == "D:200005", "changed date")
            if modern:
                require(spec["/Private"]=="ok" and stream["/Params"]["/Private"]==987, "file metadata")
                require(ci["/title"]["/Private"]==2 and ci["/title"]["/D"]=="Title","subitem metadata")
            require(pypdf.PdfReader(io.BytesIO(stream.get_data())).root_object["/Collection"]["/View"] == "/T",
                    "nested collection")
            result["nested"] += 1
        result["members"] += 1
    require(collection["/Sort"]["/S"] == ["/cost","/file"] and
            collection["/Sort"]["/A"] == [False,True],"stored order")
    if modern:
        result["folders"] += hierarchy(collection)
        require(collection["/Private"]==51 and collection["/Schema"]["/title"]["/Private"]==8, "schema metadata")
        require(collection["/D"]==f"<1>Büro{n}.pdf", "moved initial selection")
        require(root["/Names"]["/Dests"]["/Names"][0]=="home" and tree["/Private"]==11, "other name data")
    else:
        require(collection["/D"]=="x", "retained key")
    with fitz.open(stream=before,filetype="pdf") as source, fitz.open(stream=after,filetype="pdf") as copy:
        require(not copy.is_repaired and copy.version_count==2,"repaired copy")
        require(copy[0].get_pixmap().samples==source[0].get_pixmap().samples,"changed page")
        result["pages"] += 1
        for key,ref in pairs:
            stream = ref.get_object()["/EF"].raw_get("/F")
            require(copy.xref_stream(stream.idnum)==expected[str(key)],"MuPDF attachment")
            result["mupdfStreams"] += 1


def compare():
    result = dict(iso17=0,iso20=0,members=0,mupdfStreams=0,nested=0,checksums=0,levels=0,limits=0,pages=0,
                  folders=0,revisionOffsets=0,pypdf=pypdf.__version__,pymupdf=fitz.VersionBind)
    with tempfile.TemporaryDirectory() as work:
        source = Path(work)/"source.pdf"
        for n in range(32):
            modern = n%2==0
            nested = flat(False,b"/View /T /D (x)",data=f"seed-{n}".encode())
            commands = []
            if modern:
                data = portfolio(data=nested)
                commands.extend([action("go"),action("folder",name="Archive"),action("move-folder",id=3,parent=1),
                                 action("move",id=0,parent=1),value("title","Records",id=1,folder=True),
                                 value("title","Title"),action("column",key="title",name="Title",id=7)])
                expected = {f"<1>Büro{n}.pdf":nested,"<7>note.txt":b"hello","other":b"other"}
                prefix = "<1>"
            else:
                data = flat(False,b"/D (x) /Schema << /cost << /N (Cost) /Subtype /N /E true >> "
                            b"/file << /N (File) /Subtype /F /E true >> "
                            b"/created << /N (Created) /Subtype /CreationDate /E true >> >>",nested)
                expected = {"x":nested}
                prefix = ""
            commands.extend([value("cost",str(n+.75),prefix="EUR "),value("file",f"Büro{n}.pdf"),
                             value("created","D:200005"),action("order",keys=[["cost",False],["file",True]],persist=True)])
            for j in range((1,2,62,63,64,65,125,155)[n//4] if n!=31 else 4101):
                name = f"data-{j:04d}.bin"
                payload = hashlib.sha256(f"{n}-{j}".encode()).digest()
                expected[prefix+name] = payload
                commands.append(add(name,payload,**({"parent":1} if modern else {})))
            target = Path(work)/f"copy{n}.pdf"
            source.write_bytes(data)
            proc = run(source,commands,target)
            require(proc.returncode==0,proc.stderr.decode())
            check(data,target.read_bytes(),expected,modern,n,result)
            result["iso20" if modern else "iso17"] += 1
    return result


if __name__=="__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path)
    args = cli.parse_args()
    output = json.dumps(compare(),indent=2,sort_keys=True)
    print(output)
    if args.out:
        args.out.write_text(output+"\n",encoding="utf-8")
