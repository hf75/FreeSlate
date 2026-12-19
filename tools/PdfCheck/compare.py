"""Independent PDF oracles. Only rendered pixels and public text/position output cross the boundary.
Usage: python tools/PdfCheck/compare.py artifacts/fidelity/docx/generated --out artifacts/pdf/generated
"""
import argparse
import concurrent.futures
import hashlib
import html
import json
import math
import os
from pathlib import Path
import statistics
import subprocess
import sys
import tempfile
import unicodedata

ROOT = Path(__file__).resolve().parents[2]
CHECK = ["dotnet", os.environ.get("PDFCHECK_DLL", str(ROOT / "tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll"))]


def command(*args, timeout=90):
    run = subprocess.run([str(s) for s in args], capture_output=True, timeout=timeout,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if run.returncode:
        raise RuntimeError(f"{Path(args[0]).name} exited with {run.returncode}: " +
                           run.stderr.decode("utf8", errors="replace")[:600])
    return run.stdout.decode("utf8")


def mupdf(path, folder, dpi, svg=False):
    import pymupdf
    with pymupdf.open(path) as doc:
        if doc.needs_pass and not doc.authenticate(os.environ.get("FREESLATE_PDF_PASSWORD", "")):
            raise ValueError("MuPDF needs a password")
        for n, page in enumerate(doc, 1):
            if page.rect.width * page.rect.height * (dpi / 72) ** 2 > 80_000_000:
                raise ValueError("Reference pixel limit")
            page.get_pixmap(dpi=dpi, alpha=False).save(folder / f"mu-{n}.png")
            if svg:
                # Resolve percentage dimensions against the containing HTML section in points.
                # Nothing else in the SVG is changed. This does not test browser layout.
                document = (folder / f"page-{n}.html").read_text(encoding="utf8")
                src = document[document.index("<svg"):document.rindex("</svg>")+6]
                src = src.replace('width="100%" height="100%"',
                                  f'width="{page.rect.width}" height="{page.rect.height}"', 1)
                with pymupdf.open(stream=src.encode("utf8"), filetype="svg") as vector:
                    vector[0].get_pixmap(dpi=dpi, alpha=False).save(folder / f"svg-{n}.png")
            raw = page.get_text("rawdict", flags=pymupdf.TEXTFLAGS_RAWDICT & ~pymupdf.TEXT_PRESERVE_IMAGES)
            chars = []
            for block in raw["blocks"]:
                for line in block.get("lines", []):
                    for span in line["spans"]:
                        for ch in span["chars"]:
                            xy = pymupdf.Point(ch["origin"]) * page.rotation_matrix
                            chars.append((ch["c"], xy.x, xy.y))
            (folder / f"mu-{n}.json").write_text(json.dumps(chars), encoding="utf8")
        print(len(doc))


def normalized(s):
    return "".join(unicodedata.normalize("NFC", s).split())


def text_metrics(ours, reference):
    # A position is comparable only when the non-space character sequences are identical.
    a = [(g["Text"], g["X"], g["Y"]) for g in ours["Glyphs"] if g["Text"].strip()]
    b = [v for v in reference if v[0].strip()]
    exact = normalized(ours["Text"]) == normalized("".join(c[0] for c in b))
    distances = []
    if a and [c[0] for c in a] == [c[0] for c in b]:
        distances = [math.hypot(u[1] - v[1], u[2] - v[2]) for u, v in zip(a, b)]
    return dict(textExact=exact, matchedGlyphs=len(distances),
                meanOriginErrorPt=statistics.mean(distances) if distances else None)


def measure(ref, candidate, diff):
    from PIL import Image
    with Image.open(ref) as a, Image.open(candidate) as b:
        if max(abs(x - y) for x, y in zip(a.size, b.size)) > 1:
            raise ValueError(f"Different sizes {a.size} vs {b.size}")
    score = json.loads(command(*CHECK, "compare", ref, candidate, diff))
    if score["Ssim"] is None:
        raise ValueError("Invalid SSIM")
    return score


def run_case(path, out, dpi, browser, svg=False):
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    folder = out / (digest[:20] + "-" + str(dpi))
    folder.mkdir(exist_ok=True, parents=True)
    result = dict(name=path.name, file=str(path), sha256=digest, dpi=dpi, pages=[])
    try:
        info = json.loads(command(*CHECK, "render", path, folder, dpi, timeout=180))
        result["render"] = info
        count = int(command(sys.executable, __file__, "--mupdf", path, folder, dpi,
                            *(["--svg"] if svg else []), timeout=180).strip().splitlines()[-1])
        if count != info["PageCount"]:
            raise ValueError(f"Page count mismatch: {count} vs {info['PageCount']}")
        for n in range(1, count + 1):
            page = json.loads((folder / f"page-{n}.json").read_text(encoding="utf8"))
            mu = folder / f"mu-{n}.png"
            pop = folder / f"poppler-{n}.png"
            native = folder / f"page-{n}.png"
            command("pdftoppm", "-r", dpi, "-f", n, "-l", n, "-singlefile", "-cropbox", "-png",
                    path.resolve(), pop.with_suffix(""))
            ref = json.loads((folder / f"mu-{n}.json").read_text(encoding="utf8"))
            row = dict(n=n, **text_metrics(page, ref))
            result["pages"].append(row)
            pairs = [("mu-skia", mu, native), ("poppler-skia", pop, native), ("mu-poppler", mu, pop)]
            if svg:
                pairs += [("mu-svg", mu, folder / f"svg-{n}.png")]
            if browser:
                from PIL import Image
                with Image.open(native) as image:
                    width, height = image.size
                shot = folder / f"html-{n}.png"
                shot.unlink(missing_ok=True)
                with tempfile.TemporaryDirectory(dir=out, ignore_cleanup_errors=True) as profile:
                    command(browser, "--headless", "--no-first-run", "--disable-background-networking",
                            "--disable-extensions", "--disable-gpu", "--hide-scrollbars",
                            f"--force-device-scale-factor={dpi / 96}", f"--user-data-dir={profile}",
                            f"--window-size={math.ceil(width*96/dpi)},{math.ceil(height*96/dpi)}",
                            f"--screenshot={shot}", (folder / f"page-{n}.html").as_uri())
                # Chromium accepts whole CSS pixels for --window-size. Retain the
                # raw screenshot, comparing the requested area only when the
                # browser added exactly the calculated rounding margins.
                scale = dpi / 96
                with Image.open(shot) as raster:
                    padded = tuple(round(math.ceil(n/scale)*scale) for n in (width,height))
                    if raster.size == padded and padded != (width,height):
                        row["browserPadding"] = [padded[0]-width,padded[1]-height]
                        shot = folder / f"viewport-{n}.png"
                        raster.crop((0,0,width,height)).save(shot)
                pairs += [("mu-html", mu, shot), ("poppler-html", pop, shot), ("skia-html", native, shot)]
            for name, a, b in pairs:
                diff = folder / f"diff-{name}-{n}.png"
                row[name] = measure(a, b, diff)
                row[name]["diff"] = diff.relative_to(out).as_posix()
    except Exception as error:
        result["error"] = str(error)
    return result


def report(results, out):
    (out / "scores.json").write_text(json.dumps(results, indent=2), encoding="utf8")
    rows = []
    for case in results:
        for page in case["pages"]:
            for key, value in page.items():
                if isinstance(value, dict) and "Score" in value:
                    rows.append((key, case["dpi"], value["Score"], value["Ssim"], case["file"], page["n"], value["diff"]))
    body = ['<!doctype html><meta charset="utf-8"><title>FreeSlate · PDF</title>',
            '<style>body{font:16px system-ui;margin:4%;color:#213045}table{border-collapse:collapse;width:100%}',
            'td,th{border-bottom:1px solid #ddd;text-align:left;padding:.6em}a{color:#00685e}</style>',
            '<h1>FreeSlate · PDF</h1>']
    failed = sum("error" in case for case in results)
    print(f"{len(results)} document/resolution pairs, {failed} failed")
    body.append(f"<p>{len(results)} document/resolution pairs · {failed} failed</p>")
    for key, dpi in sorted(set(r[:2] for r in rows)):
        group = [r for r in rows if r[:2] == (key, dpi)]
        line = (f"{key} · {dpi} dpi · {len(group)} pages · "
                f"{statistics.mean(r[2] for r in group):.3%} ink match · {statistics.mean(r[3] for r in group):.5f} SSIM")
        print(line)
        body.append(f"<p>{line}</p>")
    for case in results:
        if "error" in case:
            body.append(f"<pre>{html.escape(case['file'])} {html.escape(case['error'])}</pre>")
    body.append("<table><tr><th>File<th>Page<th>dpi<th>Comparison<th>Match<th>SSIM")
    for key, dpi, score, ssim, name, n, diff in sorted(rows, key=lambda x: x[2]):
        body.append(f'<tr><td>{html.escape(name)}<td>{n}<td>{dpi}<td><a href="{diff}">{key}</a><td>{score:.3%}<td>{ssim:.5f}')
    (out / "index.html").write_text("".join(body) + "</table>", encoding="utf8")
    return int(bool(failed) or not rows)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--out", type=Path, default=ROOT / "artifacts/pdf/comparison")
    parser.add_argument("--dpi", type=int, nargs="+", default=[96])
    parser.add_argument("--jobs", type=int, default=2)
    parser.add_argument("--sample", type=int, help="Take the N smallest SHA-256 values after deduplication")
    parser.add_argument("--browser", help="Chromium executable for comparing HTML too")
    parser.add_argument("--svg", action="store_true", help="Independently rasterize the HTML's embedded SVG with MuPDF")
    args = parser.parse_args()
    files = sorted(args.input.rglob("*.pdf")) if args.input.is_dir() else [args.input]
    unique = {}
    for path in files:
        with path.open("rb") as stream:
            unique.setdefault(hashlib.file_digest(stream, "sha256").digest(), path)
    if args.sample is not None:
        if args.sample <= 0:
            parser.error("--sample must be a positive number")
        unique = dict(sorted(unique.items())[:args.sample])
    out = args.out.resolve()
    out.mkdir(exist_ok=True, parents=True)
    results = []
    with concurrent.futures.ThreadPoolExecutor(max_workers=args.jobs) as pool:
        futures = [pool.submit(run_case, path, out, dpi, args.browser, args.svg) for path in unique.values() for dpi in args.dpi]
        for future in concurrent.futures.as_completed(futures):
            case = future.result()
            results.append(case)
            if "error" in case:
                print(case["file"], case["error"], flush=True)
    return report(sorted(results, key=lambda c: (c["file"], c["dpi"])), out)


if __name__ == "__main__":
    if sys.argv[1:2] == ["--mupdf"]:
        mupdf(Path(sys.argv[2]), Path(sys.argv[3]), int(sys.argv[4]), "--svg" in sys.argv)
    else:
        sys.exit(main())
