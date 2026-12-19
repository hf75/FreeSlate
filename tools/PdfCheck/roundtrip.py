"""PDF -> scene -> PDF -> scene round-trip with optional checks for local navigation."""
import argparse
from pathlib import Path
import hashlib
import json
import statistics
import subprocess
import tempfile

from compare import CHECK, ROOT, command, measure


def check_navigation(original, exported):
    """Compare local page targets. External actions are never followed.

    An input with deliberately hidden links or unresolved destinations may
    require manual review if the reference reader exposes them differently.
    """
    import pymupdf
    def targets(page):
        return [link["page"] for link in page.get_links()
                if link["kind"] == pymupdf.LINK_GOTO and 0 <= link.get("page", -1) < len(page.parent)]

    def outline(doc):
        return [(title, page) for _, title, page in doc.get_toc() if 1 <= page <= len(doc)]

    bookmarks = outline(original)
    if bookmarks != outline(exported):
        raise ValueError("Local outline titles or target pages changed")
    total = 0
    for i, page in enumerate(exported):
        links = page.get_links()
        if any(link["kind"] != pymupdf.LINK_GOTO for link in links):
            raise ValueError(f"Page {i + 1} contains a non-local link")
        if len(links) != len(targets(page)) or targets(original[i]) != targets(page):
            raise ValueError(f"Page {i + 1} local link targets changed")
        total += len(links)
    return {"bookmarks": len(bookmarks), "internalLinks": total}


def roundtrip(path, out, dpi, version="1.7", validate=False, navigation=False):
    import pymupdf
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    info = {"file": str(path), "sha256": digest, "version": version, "pages": []}
    try:
        with tempfile.TemporaryDirectory(dir=out) as name:
            folder = Path(name)
            written = folder / "export.pdf"
            readback = folder / "readback"
            flags = ["--pdf20"] if version == "2.0" else []
            if navigation:
                flags.append("--navigation")
            pdf = json.loads(command(*CHECK, "render", path, folder, dpi, "--export", *flags, timeout=240))
            with written.open("rb") as source:
                if source.read(8) != f"%PDF-{version}".encode("ascii"):
                    raise ValueError("Unexpected export version")
            if validate:
                proc = subprocess.run([*CHECK, "validate", written], timeout=240, capture_output=True)
                if not proc.stdout:
                    raise ValueError(proc.stderr.decode("utf8", errors="replace")[:600])
                info["validation"] = report = json.loads(proc.stdout)
                if (proc.returncode or report["Outcome"] != "NoViolationsDetected" or
                        report["EffectiveVersion"] != version or report["PagesExamined"] != pdf["PageCount"]):
                    raise ValueError(f"Export validation failed: {report['Outcome']} {report['Issues'][:1]}")
            copy = json.loads(command(*CHECK, "render", written, readback, dpi, timeout=240))
            info["warnings"] = copy["Warnings"]
            with pymupdf.open(path) as original, pymupdf.open(written) as exported:
                if exported.is_repaired:
                    raise ValueError("Exported PDF needed repair by MuPDF")
                if not (len(original) == len(exported) == pdf["PageCount"] == copy["PageCount"]):
                    raise ValueError("Page count changed")
                if navigation:
                    info["navigation"] = check_navigation(original, exported)
                for i, page in enumerate(exported):
                    before = original[i]
                    if any(abs(a-b) > 0.02 for a, b in zip(before.rect, page.rect)):
                        raise ValueError(f"Page {i+1} size changed")
                    before.get_pixmap(dpi=dpi, alpha=False).save(folder / "before.png")
                    page.get_pixmap(dpi=dpi, alpha=False).save(folder / "after.png")
                    external = measure(folder / "before.png", folder / "after.png", folder / "diff.png")
                    native = measure(folder / f"page-{i+1}.png", readback / f"page-{i+1}.png", folder / "diff.png")
                    info["pages"].append(dict(number=i+1, external=external, native=native))
    except Exception as error:
        info["error"] = str(error)
    return info


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--out", type=Path, default=ROOT / "artifacts/pdf/roundtrip")
    parser.add_argument("--dpi", type=int, default=96)
    parser.add_argument("--version", choices=("1.7", "2.0", "both"), default="1.7")
    parser.add_argument("--validate", action="store_true", help="Require a complete run of the implemented export checks")
    parser.add_argument("--navigation", action="store_true", help="Export local destinations and compare them using MuPDF")
    args = parser.parse_args()
    args.out.mkdir(exist_ok=True, parents=True)
    files = sorted(args.input.rglob("*.pdf")) if args.input.is_dir() else [args.input]
    # PyMuPDF documents are local to this process. Do not share library state across threads.
    versions = ["1.7", "2.0"] if args.version == "both" else [args.version]
    results = [roundtrip(path, args.out, args.dpi, version, args.validate, args.navigation)
               for path in files for version in versions]
    (args.out / "scores.json").write_text(json.dumps(results, indent=2), encoding="utf8")
    errors = [d for d in results if "error" in d]
    pages = [p for d in results for p in d["pages"]]
    print(f"{len(files)} documents, {len(results)} exports, {len(pages)} pages, {len(errors)} errors")
    if args.navigation:
        counts = [d["navigation"] for d in results if "navigation" in d]
        print(sum(n["bookmarks"] for n in counts), "local bookmarks,",
              sum(n["internalLinks"] for n in counts), "internal links across checked exports")
    for d in errors[:5]:
        print(d["file"], d["version"], d["error"][:260])
    for key in ["external", "native"]:
        if pages:
            print(key, f"{statistics.mean(p[key]['Score'] for p in pages):.3%}",
                  f"{statistics.mean(p[key]['Ssim'] for p in pages):.5f} SSIM")
    return int(bool(errors) or not pages)


if __name__ == "__main__":
    raise SystemExit(main())
