"""Independent counts of annotation appearance and page-program streams on a previously checked local corpus."""
import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path
import re

import pymupdf as mu
import pypdf

from test_pdf import ROOT


def require(condition,reason):
    if not condition:
        raise ValueError(reason)


def pypdf_appearances(source):
    doc=pypdf.PdfReader(source,strict=False)
    result=set()
    for page in doc.pages:
        for original in page.get("/Annots",pypdf.generic.ArrayObject()).get_object():
            item=original.get_object()
            if "/AP" not in item:
                continue
            appearances=item["/AP"]
            for key in ("/N","/R","/D"):
                if key not in appearances:
                    continue
                target=appearances[key]
                values=[target] if hasattr(target,"get_data") else [v.get_object() for v in target.values()]
                for stream in values:
                    require(hasattr(stream,"get_data"),"Invalid AP type")
                    result.add(stream.indirect_reference.idnum)
    return result


class AnnotationInventory:
    """Resolve the features present in the comparison set through MuPDF.
    Synthetic tests also exercise aliases, cycles and unsupported subtypes.
    No comment values or author strings are retained."""
    def __init__(self):
        self.items=set()
        self.rich=set()
        self.programs=set()
        self.types=Counter()
        self.counts=Counter()

    def inspect(self,pdf,ref):
        self.counts["Entries"]+=1
        if ref in self.items:
            self.counts["RepeatedReferences"]+=1
            return
        self.items.add(ref)
        self.counts["Annotations"]+=1
        subtype=pdf.xref_get_key(ref,"Subtype")[1].removeprefix("/")
        self.types[subtype]+=1
        if subtype in ("Popup","PrinterMark","TrapNet"):
            self.counts[{"Popup":"Popups","PrinterMark":"PrinterMarks","TrapNet":"TrapNetworks"}[subtype]]+=1
        if subtype=="Link":
            return
        keys=set(pdf.xref_get_keys(ref))
        if "IRT" in keys:
            group=pdf.xref_get_key(ref,"RT")[1]=="/Group"
            self.counts["GroupMembers" if group else "Replies"]+=1
            if group:
                return
        if "State" in keys and subtype=="Text":
            self.counts["ReviewStates"]+=1
        for field,items in (("RC",self.rich),("DA",self.programs)):
            if field not in keys or subtype=="Widget": continue
            if field=="DA" and (subtype not in ("FreeText","Redact") or subtype=="Redact" and
                               ("RO" in keys or "OverlayText" not in keys)): continue
            kind,raw=pdf.xref_get_key(ref,field)
            if kind=="xref": items.add(int(raw.split()[0]))
            elif kind=="string": items.add(("direct",ref))

    def verify(self,expected,appearances,identity):
        if expected is None: return
        self.counts.update(DistinctAppearances=len(appearances),RichTexts=len(self.rich),
                           DefaultAppearances=len(self.programs))
        require(Counter(expected["Types"])==self.types,("annotation subtypes",identity))
        for key,value in expected.items():
            if key!="Types":
                require(self.counts[key]==value,(key,self.counts[key],value,identity))


def compare(prefix):
    totals=Counter()
    outcomes=Counter()
    census=Counter()
    subtypes=Counter()
    mu.TOOLS.mupdf_display_warnings(False)
    mu.TOOLS.mupdf_display_errors(False)
    for group in ("spec","generated","external"):
        root=ROOT/"spec" if group=="spec" else ROOT/"artifacts/fidelity/docx"/group
        with Path(str(prefix)+"-"+group+".jsonl").open(encoding="utf-8-sig") as file:
            for row in map(json.loads,file):
                path=root/row["relative"]
                report=row["report"]
                stats={e["Kind"]:e for e in report["ContentPrograms"]}
                require(hashlib.sha256(path.read_bytes()).hexdigest().upper()==row["hash"],"Input changed")
                inventory=AnnotationInventory()
                appearances=set()
                bodies=set()
                programs=0
                with mu.open(path) as pdf:
                    require(pdf.page_count==report["PageCount"],("page count",row["hash"]))
                    for i in range(len(pdf)):
                        number=pdf.page_xref(i)
                        kind,text=pdf.xref_get_key(number,"Contents")
                        if kind in ("array","xref"):
                            programs+=1
                            # A single indirect value can point to an array
                            # of streams. Count resolved stream identities.
                            refs=pdf[i].get_contents()
                            require(all(pdf.xref_is_stream(r) for r in refs),("page body",row["hash"]))
                            bodies.update(refs)
                        elif kind!="null":
                            raise ValueError(("page program",kind,row["hash"]))
                        if pdf.xref_get_key(number,"Annots")[0]=="null": continue
                        for annot,_,_ in pdf.page_annot_xrefs(i):
                            totals["annotations"]+=1
                            inventory.inspect(pdf,annot)
                            for field,slot in (("AP/N","NormalStreams"),("AP/R","RolloverStreams"),("AP/D","DownStreams")):
                                value,raw=pdf.xref_get_key(annot,field)
                                if value=="null": continue
                                if field=="AP/N": inventory.counts["AppearanceDictionaries"]+=1
                                if value=="xref":
                                    ref=int(raw.split()[0])
                                    if pdf.xref_is_stream(ref):
                                        inventory.counts[slot]+=1
                                        appearances.add(ref)
                                        continue
                                    raw=pdf.xref_object(ref,compressed=False)
                                for obj in re.findall(r"(\d+)\s+\d+\s+R",raw):
                                    require(pdf.xref_is_stream(int(obj)),("state",row["hash"],obj))
                                    inventory.counts[slot]+=1
                                    appearances.add(int(obj))
                inventory.verify(report.get("Annotations"),appearances,row["hash"])
                census.update(inventory.counts)
                subtypes.update(inventory.types)
                if appearances:
                    require(pypdf_appearances(path)==appearances,("independent AP sets",row["hash"]))
                    totals["filesWithAppearances"]+=1
                ap=stats.get("Appearance",{})
                page=stats.get("Page",{})
                for key,expected,actual in [
                        ("appearance streams",len(appearances),ap.get("DistinctStreams",0)),
                        ("page programs",programs,page.get("Finished",0)),("page streams",len(bodies),page.get("DistinctStreams",0))]:
                    require(expected==actual,(key,expected,actual,row["hash"]))
                totals.update(files=1,pages=report["PageCount"],pageStreams=len(bodies),pagePrograms=programs,
                              appearanceStreams=len(appearances),executedAppearances=ap.get("Finished",0),
                              additionalAppearances=ap.get("Additional",0))
                outcomes[report["Outcome"]]+=1
    return dict(pymupdf=mu.VersionBind,pypdf=pypdf.__version__,outcomes=dict(outcomes),
                relationships=dict(census),subtypes=dict(subtypes),**totals)


if __name__=="__main__":
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("prefix",type=Path)
    cli.add_argument("--out",type=Path)
    args=cli.parse_args()
    facts=compare(args.prefix)
    if args.out:
        args.out.write_bytes((json.dumps(facts,indent=2)+"\n").encode())
    print(json.dumps(facts))
