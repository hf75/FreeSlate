"""Run an isolated PDF regression while the live suite continues to change.

Use a separately built PdfCheck.dll. The generated summaries belong to the
frozen catalog and stay under artifacts/pdf/checkpoints until reviewed.
"""
import argparse
import csv
import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import time

ROOT = Path(__file__).resolve().parents[2]


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def sources(root):
    """Only take local test sources, the registry and registered source files."""
    keys = {"catalog/features/pdf.json", "catalog/format/pdf/developer-prefixes.json",
            "src/FreeSlate/Resources/PdfLanguageRegistry.json", "src/FreeSlate.Viewer/Resources/pdf-media.html"}
    for pattern in ("tools/PdfCheck/*.py", "catalog/format/pdf/*.tsv"):
        keys.update(path.relative_to(root).as_posix() for path in root.glob(pattern))
    with (root / "catalog/format/pdf/requirements.tsv").open(encoding="utf-8", newline="") as stream:
        for record in csv.DictReader(stream, delimiter="\t"):
            source = record["source"]
            if not re.fullmatch(r"FreeSlate(?:(?:\.Skia|/Pdf)/\w+|/Rendering/Vector\w+)\.cs", source):
                raise ValueError(f"Unexpected registered source {source!r}")
            keys.add("src/" + source)
    for key in sorted(keys):
        path = (root / key).resolve(strict=True)
        if not path.is_relative_to(root):
            raise ValueError("Source outside project")
        yield key, path


def freeze(root, target):
    target.mkdir(parents=True, exist_ok=False)
    hashes = {}
    for key, path in sources(root):
        data = path.read_bytes()
        dest = target / key
        dest.parent.mkdir(parents=True, exist_ok=True)
        with dest.open("xb") as stream:
            stream.write(data)
        hashes[key] = hashlib.sha256(data).hexdigest()
    if hashes != {key: digest(path) for key, path in sources(root)}:
        raise RuntimeError("Inputs changed during snapshot, retry with a new checkpoint")
    return hashes


def binaries(directory):
    return {path.relative_to(directory).as_posix(): digest(path)
            for path in sorted(directory.rglob("*"))
            if path.is_file() and path.suffix.lower() in (".dll", ".json", ".so", ".dylib", ".ttf")}


def run(folder, dll, jobs, oracles, reuse=False):
    env = dict(os.environ, PDFCHECK_DLL=str(dll))
    env.pop("PYTHONPATH", None)
    if not oracles:
        env.pop("FREESLATE_PDF_ORACLES", None)
    def cli(*args):
        return subprocess.run([sys.executable, "-B", *args], cwd=folder, env=env).returncode
    result = cli("tools/PdfCheck/evidence.py", "--out", "evidence.json", "--jobs", str(jobs),
                 *(["--oracles"] if oracles else []), *(["--reuse-process"] if reuse else []))
    if result:
        return result
    return cli("tools/PdfCheck/iso_chapters.py", "evidence.json", "--summary", "chapters.md",
               "--detail", "chapter-review.tsv")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("tag", help="New directory name under artifacts/pdf/checkpoints")
    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument("--dll", type=Path, help="PdfCheck.dll in an exclusive build directory")
    source.add_argument("--build", help="Use test programs, registry and DLL from the same snapshot_build.py tag")
    parser.add_argument("--jobs", type=int, default=5, choices=range(1, 9))
    parser.add_argument("--oracles", action="store_true")
    parser.add_argument("--reuse-process", action="store_true", help="Reuse a test worker for short read-only probes")
    args = parser.parse_args()
    workspace = ROOT
    if args.build:
        from snapshot_build import verify
        if not re.fullmatch(r"[a-zA-Z0-9][a-zA-Z0-9_-]{0,47}", args.build):
            parser.error("Use a short alphanumeric build tag")
        workspace = (ROOT / "artifacts/pdf/builds" / args.build).resolve(strict=True)
        if not workspace.is_relative_to(ROOT):
            parser.error("Build outside project")
        captured = verify(workspace)
        args.dll = workspace / "output/PdfCheck.dll"
    dll = args.dll.resolve(strict=True)
    if dll.name != "PdfCheck.dll" or not dll.is_file():
        parser.error("Expected an existing PdfCheck.dll")
    if not re.fullmatch(r"[a-zA-Z0-9][a-zA-Z0-9_-]{0,47}", args.tag):
        parser.error("Use a short alphanumeric tag, optionally with dashes or underscores")
    base = (ROOT / "artifacts/pdf/checkpoints").resolve()
    if not base.is_relative_to(ROOT):
        parser.error("Checkpoint directory outside project")
    folder = base / args.tag
    started = time.monotonic()
    inputs = freeze(workspace, folder)
    assemblies = binaries(dll.parent)
    manifest = dict(inputs=inputs, binaries=assemblies, jobs=args.jobs, oracles=args.oracles, reuseProcess=args.reuse_process)
    if args.build:
        if assemblies != captured["binaries"] or any(captured["inputs"].get(k) != h for k,h in inputs.items()):
            raise RuntimeError("Captured build changed while acquiring the regression checkpoint")
        manifest.update(sourceBuild=args.build, buildSha256=digest(workspace / "build.json"))
    (folder / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
    print(f"Frozen {len(inputs)} inputs in {folder}", flush=True)
    status = run(folder, dll, args.jobs, args.oracles, args.reuse_process)
    if assemblies != binaries(dll.parent) or inputs != {k: digest(p) for k, p in sources(folder)}:
        raise RuntimeError("Checkpoint or binaries changed during the regression")
    if args.build and (digest(workspace / "build.json") != manifest["buildSha256"] or verify(workspace) != captured):
        raise RuntimeError("Build changed during the regression")
    elapsed = time.monotonic() - started
    result = dict(exitCode=status, seconds=round(elapsed, 3), manifestSha256=digest(folder / "manifest.json"))
    if (folder / "evidence.json").is_file():
        result["evidenceSha256"] = digest(folder / "evidence.json")
    (folder / "result.json").write_text(json.dumps(result, indent=2) + "\n", encoding="utf-8")
    print(f"Regression checkpoint {args.tag} finished after {elapsed:.1f} seconds with status {status}.")
    return status


if __name__ == "__main__":
    raise SystemExit(main())
