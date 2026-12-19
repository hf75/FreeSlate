"""Independent XFA structure probes. Compare names with a pinned reader and
check a common subset of XFA data descriptions against libxml2 XML Schema.

Usage: python tools/PdfCheck/xfa_schema_compare.py --sources artifacts/pdf/sources --out ...
Save the four files from https://github.com/mozilla/pdf.js/tree/79cabe3657648676ceaeb76d3677fd1abff73e77/src/core/xfa
as xfa-<filename> in the named directory. Only declarations are read, no JavaScript is run.
"""
import argparse
from collections import Counter
import csv
import hashlib
import itertools
import json
from pathlib import Path
import re
import subprocess

from lxml import etree as xml
import test_pdf as core
from test_xfa import form, BEGIN, END, compressed
from test_validation import base

ROOT=Path(__file__).resolve().parents[2]
SOURCES={"template":("template","554802422f221c145124bd684991bde550d545bc"),
         "config":("config","bc5e45930fd4958c6c14cc564def56df7c19abf8"),
         "localeSet":("locale_set","7f79b13c70af7676017b5771b78b6e20931bbc64"),
         "connectionSet":("connection_set","333d27c5f98e2d476c0f0fa389335a0704a6df13")}
NAMESPACE={"template":"xfa-template/3.3/","config":"xci/3.1/","localeSet":"xfa-locale-set/2.7/",
           "connectionSet":"xfa-connection-set/2.8/","sourceSet":"xfa-source-set/2.8/"}


def stored():
    with (ROOT/"catalog/format/pdf/xfa.tsv").open(encoding="utf-8") as f:
        rows=list(csv.DictReader(f,delimiter="\t"))
    rules={key:{} for key in NAMESPACE}
    counts=Counter()
    for row in rows:
        kind,name=row["packet"],row["element"]
        props=[v.partition("=")[0] for v in row["attributes"].split()]
        edges={v.partition("*")[0]:v.partition("*")[2] or "1" for v in row["children"].split()}
        if (len(props)!=len(set(props)) or len(edges)!=len(row["children"].split()) or
                name in rules[kind] or not int(row["page"]) or row["content"] not in ("text","elements","any") or
                not set(row["choice"].split())<=edges.keys()):
            raise ValueError(row)
        counts["definitions"]+=1
        counts["attributes"]+=len(props)
        counts["links"]+=len(edges)
        counts["exclusive"]+=int(bool(row["choice"]))
        rules[kind][name]=(props,edges)
    for packet,items in rules.items():
        for props,edges in items.values():
            if not set(edges)<=items.keys():raise ValueError((packet,edges.keys()-items.keys()))
    return dict(counts),rules


def inventory(folder,rules):
    result={}
    for packet,(stem,sha) in SOURCES.items():
        data=(folder/("xfa-"+stem+".js")).read_bytes()
        if hashlib.sha1(b"blob "+str(len(data)).encode()+b"\0"+data).hexdigest()!=sha:
            raise ValueError("Unexpected comparison revision: "+stem)
        js=data.decode()
        # Namespace factories and literal super() names describe the
        # vocabulary of the reference reader independently of our table.
        names=set(re.findall(r"static (\w+)\(attributes\)\s*\{\s*return new ",js))
        names.update(re.findall(r'super\(\s*\w+_NS_ID,\s*"(\w+)"',js))
        ours=rules[packet]
        explicit=set()
        actual=set()
        differences=[]
        for m in re.finditer(r'constructor\(attributes\)\s*\{\s*super\(\s*\w+_NS_ID,\s*"(\w+)"(.*?)\n  \}',js,re.S):
            name,body=m.groups()
            if name not in ours:continue
            children=ours[name][1]
            for k,constructor,capacity in re.findall(
                    r'this\.(\w+) = (null|new XFAObjectArray\((\d*)\));',body):
                if k not in names and k not in children:continue
                maximum="1" if constructor=="null" else capacity or "n"
                explicit.add((name,k))
                if children.get(k)==maximum:actual.add((name,k))
                else:differences.append([name,k,maximum,children.get(k)])
        result[packet]=dict(shared=len(names&ours.keys()),readerOnly=sorted(names-ours.keys()),
                            tableOnly=sorted(ours.keys()-names),explicitChildren=len(explicit),
                            matchingChildren=len(actual),differences=differences)
    return result


def diagnostic(folder,document,modern):
    data=base(extra={1:form(b"5 0 R"),5:compressed(BEGIN+document+END)},v20=modern)
    path=folder/"sample.pdf"
    path.write_bytes(data)
    run=subprocess.run([*core.CHECK,"validate",path],capture_output=True,timeout=30)
    if run.returncode not in (0,1,3) or path.read_bytes()!=data:raise ValueError(run.stderr)
    report=json.loads(run.stdout)
    if not report["Xfa"] or report["OmittedIssues"] or any(
            x["Code"]=="ProcessingLimit" or x["Code"]=="ProcessingFailed" for x in report["Issues"]):
        raise ValueError(report)
    return report["Xfa"], {e["Code"][4:] for e in report["Issues"] if e["Code"].startswith("xfa.")}


def vocabulary(folder,rules):
    result={}
    # Cover every reachable production. A finite tree containing a
    # shortest path to each element is enough, including recursive types.
    for packet,items in rules.items():
        paths={packet:[packet]}
        queue=[packet]
        for name in queue:
            for child in items[name][1]:
                if child not in paths:
                    paths[child]=paths[name]+[child]
                    queue.append(child)
        ns="http://www.xfa.org/schema/"+NAMESPACE[packet]
        root=xml.Element("{%s}%s"%(ns,packet),nsmap={None:ns})
        for path in paths.values():
            node=root
            for name in path[1:]:
                found=node.find("{%s}%s"%(ns,name))
                if found is None:
                    found=xml.SubElement(node,"{%s}%s"%(ns,name))
                    if name=="agent":found.set("name","sample")
                node=found
        if len(list(root.iter()))!=len(paths):raise ValueError(packet)
        sample=xml.tostring(root)
        for modern in (False,True):
            stats,issues=diagnostic(folder,sample,modern)
            # Every field may independently require a shadow PDF control.
            if stats["GrammarElements"]!=len(paths) or issues-{"missingField","dynamicBinding","choice"}:
                raise ValueError((packet,len(paths),stats,issues))
        result[packet]={"reachable":len(paths),"unreachable":sorted(items.keys()-paths.keys())}
    return result


def models(folder):
    cases=Counter()
    # Declare the two content models independently. libxml2 consumes W3C
    # XML Schema. FreeSlate sees only the equivalent XFA data description.
    for model,keyword in [("ordered","sequence"),("unordered","all"),("choice","choice")]:
        xsd=f"""<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema">
          <xs:element name="record"><xs:complexType><xs:{keyword}>
            <xs:element name="a" type="xs:string"/>
            <xs:element name="b" type="xs:string" minOccurs="0"/>
            <xs:element name="c" type="xs:string"/>
          </xs:{keyword}><xs:attribute name="ref" use="required" type="xs:string"/>
          </xs:complexType></xs:element></xs:schema>"""
        schema=xml.XMLSchema(xml.fromstring(xsd.encode()))
        desc=(b'<dd:dataDescription xmlns:dd="http://ns.adobe.com/data-description/" name="sample">'
              b'<record dd:model="'+model.encode()+b'" ref="" dd:reqAttrs="ref">'
              b'<a/><b dd:minOccur="0"/><c/></record></dd:dataDescription>')
        for length in range(4):
            for chars in itertools.product("abc",repeat=length):
                row=b'<record ref="id">'+b"".join(b"<"+k.encode()+b"/>" for k in chars)+b"</record>"
                expected=schema.validate(xml.fromstring(row))
                body=b"<xfa:datasets>"+desc+b"<xfa:data>"+row+b"</xfa:data></xfa:datasets>"
                for modern in (False,True):
                    stats,issues=diagnostic(folder,body,modern)
                    if issues!=(set() if expected else {"instanceModel"}) or stats["DataElements"]!=length+1:
                        raise ValueError((model,chars,modern,expected,issues))
                    cases[model+("Accepted" if expected else "Rejected")]+=1
    return dict(cases)


def main():
    import tempfile
    p=argparse.ArgumentParser()
    p.add_argument("--sources",type=Path)
    p.add_argument("--out",type=Path,required=True)
    p.add_argument("--inventory-only",action="store_true")
    args=p.parse_args()
    stats,rules=stored()
    result={"lxml":xml.LXML_VERSION,"libxml2":xml.LIBXML_VERSION,"stats":stats}
    if args.sources:result["references"]=inventory(args.sources,rules)
    if not args.inventory_only:
        with tempfile.TemporaryDirectory() as work:
            result["elements"]=vocabulary(Path(work),rules)
            result["models"]=models(Path(work))
    args.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    print(json.dumps({k:v for k,v in result.items() if k!="references"}))


if __name__=="__main__":
    main()
