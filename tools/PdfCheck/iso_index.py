"""Rebuild the source locators, not a copy of the specifications. Requires PyMuPDF and lxml."""
import argparse
from bisect import bisect_right
from pathlib import Path
from collections import Counter, defaultdict
import hashlib
import re

import pymupdf
from lxml import html

from catalog import CAT, ERRATA, LOCAL, sources


def check_bundle(directory):
    # Watermarks differ per recipient. Check page access and edition clues
    # locally without serializing cover text or personal file fingerprints.
    errors = []
    total = 0
    for name, (pages, *expected) in sources["bundleFiles"].items():
        path = directory / name
        if not path.is_file():
            errors.append(f"{name} missing")
            continue
        try:
            with pymupdf.open(path) as pdf:
                if pdf.needs_pass or len(pdf) != pages:
                    errors.append(f"{name} locked or unexpected page count")
                    continue
                cover = " ".join(pdf[0].get_text().casefold().split())
                if not all(token.casefold() in cover for token in expected):
                    errors.append(f"{name} unexpected cover")
                for page in pdf:
                    if page.rect.is_empty:
                        errors.append(f"{name} empty page bounds at {page.number + 1}")
                if pdf.is_repaired:
                    errors.append(f"{name} needed a repair")
                total += pages
        except (RuntimeError, ValueError, OSError, pymupdf.FileDataError) as error:
            errors.append(f"{name} could not be opened ({type(error).__name__})")
    if errors:
        raise ValueError("\n".join(errors))
    print(f"Sponsored bundle: {len(sources['bundleFiles'])} files, {total} accessible pages")


# Preserve the original numbers as well as the identifiers used by EC3.
# The two provisional definition labels are those supplied by #149.
# For added headings the last coordinate is the insertion in the base text.
RENUMBER = {
    "7.6.5.3": ("7.6.5.4",196,103),
    "12.3.6": ("12.3.5.3",477,471),
    "14.7.5.1.1": ("14.7.5.2",452,744),
    "14.7.5.2": ("14.7.5.3",452,744),
    "14.7.5.3": ("14.7.5.4",452,744),
    "14.7.5.4": ("14.7.5.5",452,744),
    "14.8.4.7.3": ("14.8.4.7.4",133,780),
}
INSERTIONS = [
    ("3.xxx",149,22,223),
    ("3.yyy",149,22,224),
    ("7.6.5.3",196,102,689),
    ("14.8.4.7.3",133,779,584),
]
# The insertion page is the page in the main edition. The supplement has
# a PDF page index and no independent printed page number.
SUPPLEMENTS = [
    ("125a","9.10.3",462,372,1022),
    ("323a","13.6.4.7",156,690,1008),
    ("352a","14.6.1",334,735,1009),
    ("409a","14.13.5",374,855,1015),
]
RENUMBER_TABLES = {"O.3":("O.1",700,992),"O.4":("O.2",700,993)}


def correction_locations(pdf):
    links = []
    for kind, entries in [("section",RENUMBER),("table",RENUMBER_TABLES)]:
        for old,(new,issue,page) in entries.items():
            links.append((kind,old,new,issue,page,"-"))
    for number,issue,page,_ in INSERTIONS:
        links.append(("section","-",number,issue,page,1010 if issue==133 else "-"))
    for number,_,issue,page,supplement in SUPPLEMENTS:
        links.append(("table","-",number,issue,page,supplement))
    for kind,old,new,issue,page,supplement in links:
        p = pdf[page-1]
        comments = [a.info["content"] for a in p.annots() or [] if a.info["subject"]==f"Issue #{issue}"]
        if not comments or (old=="-" and kind=="section" and not any(new in t for t in comments)):
            raise ValueError(f"Missing EC3 change #{issue} at {page}")
        if supplement!="-":
            text = " ".join(pdf[supplement-1].get_text().split())
            if f"Issue #{issue}" not in text or (("Table " if kind=="table" else "")+new) not in text:
                raise ValueError(f"Missing EC3 supplement #{issue} at {supplement}")
    return sorted(links)


def outline(pdf, edition, offset, expected, bibliography, *, positions=None):
    starts, sections = [], []
    kind = "body"
    for level, title, page, target in pdf.get_toc(simple=False):
        if title == "Bibliography":
            if page != bibliography:
                raise ValueError(f"Unexpected end of PDF {edition} body")
            break
        if not sections and title != "1 Scope":
            continue
        if title.startswith("Annex "):
            _, number, label, *_ = title.split()
            kind = label.strip("()")
        else:
            number = title.split()[0]
        # Named destinations in the Adobe copy use bottom-left coordinates.
        # EC3 has explicit destinations in the page coordinate system.
        y = target["to"].y
        if edition == "1.7":
            y = pdf[page-1].rect.height - y
        if not re.fullmatch(r"(?:[A-Q]|[0-9]+)(?:\.[0-9]+)*", number) or starts and starts[-1] >= (page, y):
            raise ValueError(f"Unexpected outline entry at {number}")
        starts.append((page, y))
        sections.append((edition, number, page - offset, kind))
    else:
        raise ValueError("Missing bibliography boundary")
    if len(sections) != expected or len(set(s[1] for s in sections)) != expected:
        raise ValueError(f"Unexpected PDF {edition} section count")
    # Definitions are individually numbered in print but have no bookmarks.
    # Collect table captions by typography to exclude references in prose.
    terms, count, table_count = (4, 48, 392) if edition == "1.7" else (3, 71, 440)
    definitions = []
    captions = {}
    for p in range(starts[0][0], bibliography):
        for block in pdf[p-1].get_text("dict", flags=0)["blocks"]:
            for line in block.get("lines", []):
                text = "".join(span["text"] for span in line["spans"]).strip()
                y = line["bbox"][1]
                if 6 <= p-offset <= 14 and re.fullmatch(rf"{terms}\.\d+", text):
                    definitions.append(((p, y), (edition, text, p-offset, "body")))
                match = re.match(r"Table\s+(?:Annex\s+)?((?:[A-Q]\.)?\d+)\s*[–—-]", text)
                if match and "Bold" in line["spans"][0]["font"]:
                    captions.setdefault(match[1], (p, y))
    if [row[1] for _, row in definitions] != [f"{terms}.{i}" for i in range(1, count+1)]:
        raise ValueError(f"Unexpected PDF {edition} terminology")
    if len(captions) != table_count:
        raise ValueError(f"Unexpected PDF {edition} table count")
    if edition=="2.0":
        sections = [(v,RENUMBER[c][0] if c in RENUMBER else c,n,k) for v,c,n,k in sections]
        for c,_,p,y in INSERTIONS:
            definitions.append(((p,y),(edition,c,p-offset,"body")))
        captions = {RENUMBER_TABLES[k][0] if k in RENUMBER_TABLES else k:xy for k,xy in captions.items()}
    starts, sections = zip(*sorted(list(zip(starts, sections)) + definitions))
    if len(sections)!=len({s[1] for s in sections}):
        raise ValueError("Duplicate corrected section locator")
    tables = [(edition, number, sections[bisect_right(starts, (p, y+1))-1][1], p-offset)
              for number, (p, y) in captions.items()]
    if edition=="2.0":
        for key,clause,_,p,_ in SUPPLEMENTS:
            at = next(i for i,row in enumerate(tables) if row[1]==key[:-1])
            tables.insert(at+1,(edition,key,clause,p-offset))
        if len(tables)!=444 or len(tables)!=len({r[1] for r in tables}):
            raise ValueError("Duplicate or missing corrected table locator")
    if positions is not None:
        positions.update(starts=starts, captions=captions)
    # A modal or a table flag is a search lead. It may be in an example,
    # may be conditional or refer to several obligations. Keep page-level
    # coordinates for manual review and don't infer conformance from counts.
    markers = defaultdict(Counter)
    pattern = re.compile(r"\b(shall|must|required|should|optional|may)\b", re.I)
    for p in range(starts[0][0], bibliography):
        for _, y, _, _, word, *_ in pdf[p-1].get_text("words"):
            index = bisect_right(starts, (p, y + 1)) - 1
            if index >= 0 and y < 810:
                for m in pattern.finditer(word):
                    markers[sections[index][1], p - offset][m[1].lower()] += 1
    return sections, markers, tables


def embedded_issues(pdf):
    # EC3 includes PDF markup, status replies, and replacement pages.
    # Do not export annotation text, personal watermarks or document IDs.
    issues = Counter()
    for page in pdf:
        for annotation in page.annots():
            for issue in re.findall(r"#(\d+)", annotation.info["subject"]):
                issues[int(issue), page.number+1, "markup"] += 1
    for level, title, page in pdf.get_toc():
        if page >= 1004 and level == 2:
            for issue in re.findall(r"Issue #?(\d+)", title):
                issues[int(issue), page, "supplement"] += 1
    return [(*key, n) for key, n in sorted(issues.items())]


def errata():
    # Preserve page and HTML anchor even where the upstream anchor has a typo.
    rows = set()
    for part in ERRATA:
        name = f"clause{part}.html"
        tree = html.parse(str(LOCAL / "errata" / name), parser=html.HTMLParser(encoding="utf-8", no_network=True))
        main, = tree.xpath("//main")
        anchor = ""
        for element in main.iter():
            fragment = element.get("id") or ""
            if fragment.startswith(("H", "Table", "#")):
                anchor = fragment
            if element.get("data-issue"):
                for issue, status in zip(element.get("data-issue").split(","),
                                         element.get("data-iso", "unmarked").split(","), strict=True):
                    rows.add((name, anchor, int(issue), status.strip()))
        # Some editor notes cite an issue in prose only.
        seen = {n for page, _, n, _ in rows if page == name}
        for issue in re.findall(r"Issue\s*#(\d+)", main.text_content(), re.I):
            if int(issue) not in seen:
                rows.add((name, "", int(issue), "note"))
        if not any(row[0] == name for row in rows):
            raise ValueError(f"No issue references found on {name}")
    return sorted(rows)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="Compare rather than write the indexes")
    parser.add_argument("--ec3", type=Path, default=LOCAL.parents[1] / "pdfs/ISO_32000-2_sponsored_EC3.pdf")
    parser.add_argument("--bundle", type=Path, help="Only check the supplied directory of sponsored publications")
    args = parser.parse_args()
    if args.bundle:
        if args.check:
            parser.error("Use --bundle for file inventory or --check for index verification")
        check_bundle(args.bundle)
        return
    def save(name, header, rows):
        path = CAT / name
        data = header + "\n" + "".join("\t".join(map(str, row)) + "\n" for row in rows)
        if args.check:
            if data != path.read_text(encoding="utf8"):
                raise ValueError(f"Review changes in {name}")
        else:
            path.write_text(data, encoding="utf8", newline="\n")

    path = LOCAL / "PDF32000_2008.pdf"
    if hashlib.sha256(path.read_bytes()).hexdigest().upper() != sources["pdf17Sha256"]:
        raise ValueError("Unexpected Adobe edition")
    with pymupdf.open(path) as pdf:
        old, markers17, tables17 = outline(pdf, "1.7", 8, 777, 753)
    with pymupdf.open(args.ec3) as pdf:
        if len(pdf) != 1023 or "Errata Collection 3" not in pdf[0].get_text():
            raise ValueError("Expected PDF 2.0 with Errata Collection 3")
        new, markers20, tables20 = outline(pdf, "2.0", 15, 958, 999)
        embedded = embedded_issues(pdf)
        changed = correction_locations(pdf)
    corrections = errata()
    save("sections.tsv", "edition\tclause\tprintedPage\tkind", old + new)
    save("tables.tsv", "edition\ttable\tclause\tprintedPage", tables17 + tables20)
    keys = ["shall", "must", "required", "should", "optional", "may"]
    for version, markers in [("17", markers17), ("20", markers20)]:
        save(f"markers{version}.tsv", "clause\tprintedPage\t" + "\t".join(keys),
             [(clause, page, *(counts[k] for k in keys)) for (clause, page), counts in markers.items()])
    save("errata20.tsv", "page\tanchor\tissue\tstatus", corrections)
    save("ec3-locations.tsv", "kind\tbase\teffective\tissue\tpdfPage\tsupplement", changed)
    save("ec3.tsv", "issue\tpdfPage\tkind\tcount", embedded)
    web = {row[2] for row in corrections}
    local = {row[0] for row in embedded}
    print(f"PDF 1.7: {len(old)} section locators, {len(tables17)} tables, {len(markers17)} clause/page pairs with markers")
    print(f"PDF 2.0: {len(new)} section locators, {len(tables20)} tables, {len(markers20)} clause/page pairs with markers")
    print(f"Errata IDs: {len(local)} in EC3, {len(web)} online, {len(web & local)} in both indexes")


if __name__ == "__main__":
    main()
