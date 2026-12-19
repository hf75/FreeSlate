"""Verify the edition-specific reference register locally, without saving any publication text."""
from collections import Counter,defaultdict
import argparse
import csv
from pathlib import Path
import re


ALLOWED = {"applied","limited","passive","external"}
# Clause 4.2 groups a few terms under the same name. RDF is a use-site
# reference in 3.55 and 4.2, absent from the enumerated list in clause 2.
RDF = "RDFa Core 1.1, third edition"


def bindings(records,rules):
    seen = set()
    states = Counter()
    aliases = defaultdict(list)
    errors = []
    for line,row in enumerate(records,2):
        def error(s):
            errors.append(f"references.tsv line {line}: {s}")
        if None in row or not all(row.get(key) for key in
            ("edition","source","reference","review","example","notation","application")):
            error("malformed reference")
            continue
        v,ref,status,example = (row[k] for k in ("edition","reference","review","example"))
        if (v,ref) in seen:
            error("duplicate reference within the edition")
        seen.add((v,ref))
        if v not in {"1.7","2.0"} or status not in ALLOWED:
            error("unknown edition or disposition")
        if not re.fullmatch(r"3 p[2-5]" if v=="1.7" else r"2 p[2-6]( EC3 #[0-9]+)?",row["source"]):
            error("incorrect clause or printed page")
        if status=="external":
            if example!="-":
                error("an external workflow has no local implementation example")
        elif example not in rules or v not in rules[example]["locations"] or not rules[example].get("test"):
            error(f"no matching example for {example} in the requested edition")
        if row["notation"]!="-":
            for key in row["notation"].split("|"):
                if not key or v!="2.0" or ref in aliases[key]:
                    error("empty, misplaced or repeated notation")
                aliases[key].append(ref)
        states[v,status] += 1
    if "RDF" in aliases:
        errors.append("RDF is a use-site citation, not one of the clause 2 entries")
    aliases["RDF"].append(RDF)
    return states,dict(aliases),errors


def normalized(text):
    return "".join(x for x in text.casefold() if x.isascii() and x.isalnum())


def markers(ref):
    # Some bibliography keys abbreviate the publication title or a date.
    # Require the distinguishing identifiers in the stated publication page.
    code = {
        "Adobe PDF 1.7":"pdfreference17","Acrobat JS 8.0":"javascriptforacrobatapireference80",
        "Acrobat 3D JS 2007":"acrobat3djavascriptreferenceapril2007","AGL 2.0":"adobeglyphlist20",
        "OPI 1.3":"openprepressinterfacespecification13",
        "Signature Build 1.4":"signaturebuilddictionaryspecificationv14",
        "XDP 2.0":"xdpspecification20","XFA Template 2.0":"templatespecification20",
        "XFDF 2.0":"xmlformsdataformatspecification20","XMP 2005":"extensiblemetadataplatformseptember2005",
        "TIFF 6.0":"tiffrevision60","Adobe Type 1 v1.1":"adobetype1fontformat11",
        "OpenType 1.4":"opentypefontspecification14","Apple TrueType 2002":"truetypereferencemanualdecember2002",
        "Apple TrueType":"truetypereferencemanualapple","ECMA-363 1st":"ecma363universal3dfileformat1stedition",
        "ECMA-363 3rd":"ecma363universal3dfileformat3rdedition",
        "PANOSE 1997":"panoseclassificationmetricsguidefebruary1997",
        "ITU T.4":"t4","ITU T.6":"t6","Microsoft TrueType 1.0":"truetype10fontfiles",
        "Mozilla JS 1999":"clientsidejavascriptreferencemay1999","Unicode 4.0":"unicodestandard40",
        "ISO/IEC 10918 series":"isoiec10918allparts","PostScript 3rd":"postscriptlanguagethirdedition",
        "XML 1.0 5th":"xml10fifthedition","AGL":"adobeglyphlist","AGLFN":"adobeglyphlistfornewfonts",
        "Adobe TN 5014 (11 June 1993)":"tn5014 11june1993",
        "IEC 61966-2-1:1999 + Amd 1:2003":"iec6196621ed10199910 2003",
    }.get(ref)
    if ref.startswith("XFA ") and ref[4].isdigit():
        code = "xfaspecification"+normalized(ref[4:])
    if ref.startswith("UAX "):
        code = "unicodestandardannex"+ref.split()[1]+" 400"
    if ref.startswith("Adobe TN ") and code is None:
        code = "tn"+ref.split()[-1]
    return (code or normalized(ref)).split()


def inspect_sources(records,older,modern):
    seen = {}
    errors = []
    for row in records:
        v = row["edition"]
        page,_,issue = row["source"].partition(" EC3 #")
        number = int(page.split("p")[1])+(8 if v=="1.7" else 15)
        doc = older if v=="1.7" else modern
        if number not in seen:
            body = doc[number-1]
            text = body.get_text().split("Sold by")[0]
            changes = defaultdict(str)
            for a in body.annots() or ():
                if a.info.get("content") and a.type[1] in ("Caret","Text","FreeText"):
                    changes[a.info.get("subject","")] += " "+a.info["content"]
            seen[number] = text,changes
        text,changes = seen[number]
        if issue:
            change = changes.get("Issue #"+issue)
            if not change:
                errors.append(f"missing EC3 markup {issue}")
                continue
            text = (text if issue=="519" else "")+change
        if row["reference"].startswith("IEC 61966-2-1:"):
            text += doc[number].get_text().split("Sold by")[0]
        body = normalized(text).replace("fipspub","fips").replace("technicalnote","tn").replace("version","")
        if not all(token in body for token in markers(row["reference"])):
            errors.append(f"unmatched {v} citation {row['reference']} on PDF page {number}")
    return errors


def main():
    import pymupdf as mu
    from catalog import CAT,LOCAL
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--register",type=Path,default=CAT/"references.tsv")
    cli.add_argument("--old",type=Path,default=LOCAL/"PDF32000_2008.pdf")
    cli.add_argument("--ec3",type=Path,default=CAT.parents[2]/"spec/pdfs/ISO_32000-2_sponsored_EC3.pdf")
    args = cli.parse_args()
    with args.register.open(encoding="utf-8-sig",newline="") as stream:
        entries = list(csv.DictReader(stream,delimiter="\t"))
    with mu.open(args.old) as older,mu.open(args.ec3) as newer:
        errors = inspect_sources(entries,older,newer)
    if errors:
        raise SystemExit("\n".join(errors))
    print("Source locations verified",dict(Counter(row["edition"] for row in entries)))


if __name__=="__main__":
    main()
