"""Build the PDF checks from one captured source tree with the local package cache."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
import time

from checkpoint import ROOT, binaries, digest, sources

PROJECTS = ("src/FreeSlate", "src/FreeSlate.Skia", "tools/PdfCheck")


def inputs(root):
    paths = dict(sources(root))
    fixed = {
        "src/FreeSlate.Editor/Fonts/Roboto/Roboto-Regular.ttf",
        "src/FreeSlate.Editor/Fonts/Roboto/OFL.txt",
        "tools/Fidelity/Compare/ImageCompare.cs",
        "catalog/format/pdf/developer-prefixes.json",
        "catalog/format/pdf/Arlington-LICENSE.txt",
    }
    targets = "src/FreeSlate/Pdf/PdfFonts.targets"
    if (root / targets).is_file():
        fixed.add(targets)
        for family in ("ArimoCF", "TinosCF", "CurunirCF", "Countersign"):
            folder = root / "src/FreeSlate.Editor/Fonts" / family
            for pattern in ("*.ttf", "*.txt"):
                fixed.update(p.relative_to(root).as_posix() for p in folder.glob(pattern))
    for project in PROJECTS:
        path = root / project
        fixed.add(f"{project}/{path.name}.csproj")
        for area, dirs, names in os.walk(path, followlinks=False):
            dirs[:] = [d for d in dirs if d not in ("bin", "obj", "__pycache__") and not d.startswith(".")]
            for name in names:
                if name.endswith((".cs", ".resx")):
                    fixed.add((Path(area) / name).relative_to(root).as_posix())
    for glob in ("Resources/*.xml", "Resources/*.js", "Resources/*.bin", "Resources/*.json",
                 "Resources/hyph-*.gz", "Pdf/*-NOTICE.txt", "Pdf/*-LICENSE.md"):
        fixed.update(p.relative_to(root).as_posix() for p in (root / "src/FreeSlate").glob(glob))
    for key in sorted(fixed):
        path = (root / key).resolve(strict=True)
        if not path.is_relative_to(root):
            raise ValueError(f"Outside the project: {key}")
        paths[key] = path
    return paths


def capture(root, target, attempts=4):
    # Read a coherent set before starting the compiler. If a writer changes
    # a file during acquisition, retry before publishing any partial set.
    for _ in range(attempts):
        data = {k: p.read_bytes() for k, p in inputs(root).items()}
        hashes = {k: hashlib.sha256(b).hexdigest() for k, b in data.items()}
        if hashes == {k: digest(p) for k, p in inputs(root).items()}:
            break
    else:
        raise RuntimeError("The PDF sources changed repeatedly during capture")
    target.mkdir(parents=True, exist_ok=False)
    for key, body in data.items():
        dest = target / key
        dest.parent.mkdir(parents=True, exist_ok=True)
        with dest.open("xb") as stream:
            stream.write(body)
    return hashes


def verify(folder):
    record = json.loads((folder / "build.json").read_bytes())
    if record["inputs"] != {k: digest(p) for k, p in inputs(folder).items()}:
        raise RuntimeError("Captured PDF build inputs changed")
    if record["binaries"] != binaries(folder / "output"):
        raise RuntimeError("Captured PDF build output changed")
    return record


def build(root, tag, *, host_only=False):
    if not re.fullmatch(r"[a-zA-Z0-9][a-zA-Z0-9_-]{0,47}", tag):
        raise ValueError("Expected a single short build tag")
    parent = (root / "artifacts/pdf/builds").resolve()
    if not parent.is_relative_to(root):
        raise ValueError("Build folder outside project")
    folder = parent / tag
    start = time.monotonic()
    frozen = capture(root, folder)
    print(f"Captured {len(frozen)} PDF build inputs under {folder}", flush=True)
    # No feed requests or copies of the live obj directories. Resolve the
    # project's existing packages from the local .NET package cache.
    offline = folder / "offline"
    offline.mkdir()
    cmd = ["dotnet", "build", "tools/PdfCheck/PdfCheck.csproj", "-c", "Release", "-m:1",
           "--source", str(offline), "--nologo", "-p:UseSharedCompilation=false",
           "-p:UseAppHost=false", "-o", str(folder / "output")]
    if host_only:
        # Keep a local test build framework-dependent. There is no need to
        # copy native libraries for other platforms into every checkpoint.
        cmd.extend(["--use-current-runtime", "--no-self-contained"])
    subprocess.run(cmd, check=True, cwd=folder)
    dll = folder / "output/PdfCheck.dll"
    if not dll.is_file():
        raise FileNotFoundError(dll)
    record = dict(inputs=frozen, binaries=binaries(dll.parent), seconds=round(time.monotonic() - start, 3))
    with (folder / "build.json").open("x", encoding="utf-8") as out:
        json.dump(record, out, indent=2)
    verify(folder)
    print(f"Verified {dll}", flush=True)
    return folder


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("tag", help="Unique short name under artifacts/pdf/builds")
    parser.add_argument("--host-only", action="store_true",
                        help="Build just for the current .NET host and architecture.")
    args = parser.parse_args()
    build(ROOT, args.tag, host_only=args.host_only)
