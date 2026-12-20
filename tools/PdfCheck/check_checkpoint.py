"""Quick checks for checkpoint integrity and module execution, separate from the PDF suite."""
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path
import tempfile
import json
from unittest.mock import patch
import snapshot_build
import unittest

import checkpoint
import evidence


class CheckpointTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.dest = self.root / "artifacts/pdf/checkpoints/check"
        for name in ("catalog/features/pdf.json", "catalog/format/pdf/developer-prefixes.json",
                     "src/FreeSlate/Resources/PdfLanguageRegistry.json",
                     "src/FreeSlate.Viewer/Resources/pdf-media.html",
                     "tools/PdfCheck/test_generated.py", "src/FreeSlate/Pdf/Reader.cs"):
            path = self.root / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(b"abc")
        self.table = self.root / "catalog/format/pdf/requirements.tsv"
        self.table.write_text("source\nFreeSlate/Pdf/Reader.cs\n", encoding="utf-8")

    def snapshot(self):
        return {key: checkpoint.digest(path) for key, path in checkpoint.sources(self.dest)}

    def test_isolated_copy_and_drift(self):
        original = checkpoint.freeze(self.root, self.dest)
        self.assertEqual(len(original), 7)
        self.assertIn("catalog/format/pdf/developer-prefixes.json", original)
        for key in original:
            (self.root / key).write_bytes(b"changed")
        self.assertEqual(original, self.snapshot())
        (self.dest / "tools/PdfCheck/test_generated.py").write_bytes(b"unexpected change")
        self.assertNotEqual(original, self.snapshot())
        with self.assertRaises(FileExistsError):
            checkpoint.freeze(self.root, self.dest)

    def sample_project(self):
        for key in ["src/FreeSlate.Editor/Fonts/Roboto/Roboto-Regular.ttf", "src/FreeSlate.Editor/Fonts/Roboto/OFL.txt",
                    "tools/Fidelity/Compare/ImageCompare.cs",
                    "catalog/format/pdf/Arlington-LICENSE.txt", "tools/PdfCheck/Program.cs",
                    "src/FreeSlate/Pdf/Unregistered.cs", "src/FreeSlate/obj/Generated.cs", "src/FreeSlate/bin/Debug/x.cs",
                    "src/FreeSlate/Resources/embedded.js", "spec/pdfs/private.pdf",
                    *[f"{p}/{Path(p).name}.csproj" for p in snapshot_build.PROJECTS]]:
            source = self.root / key
            source.parent.mkdir(parents=True, exist_ok=True)
            source.write_bytes(b"fixture")

    def test_build_snapshot_and_binary_identity(self):
        self.sample_project()
        hashes = snapshot_build.capture(self.root, self.dest)
        self.assertIn("src/FreeSlate/Pdf/Unregistered.cs", hashes)
        self.assertIn("src/FreeSlate/Resources/embedded.js", hashes)
        self.assertFalse(any("/obj/" in k or "/bin/" in k or k.startswith("spec/") for k in hashes))
        dll = self.dest / "output/PdfCheck.dll"
        dll.parent.mkdir()
        dll.write_bytes(b"test")
        record = {"inputs": hashes, "binaries": checkpoint.binaries(dll.parent)}
        (self.dest / "build.json").write_text(json.dumps(record), encoding="utf-8")
        (self.root / "tools/PdfCheck/Program.cs").write_bytes(b"after capture")
        self.assertEqual(snapshot_build.verify(self.dest), record)
        dll.write_bytes(b"drift")
        with self.assertRaises(RuntimeError):
            snapshot_build.verify(self.dest)
        dll.write_bytes(b"test")
        (self.dest / "tools/PdfCheck/test_generated.py").write_bytes(b"changed")
        with self.assertRaises(RuntimeError):
            snapshot_build.verify(self.dest)

    def test_build_capture_retries_without_publishing_a_mixture(self):
        self.sample_project()
        changed = self.root / "tools/PdfCheck/Program.cs"
        original = snapshot_build.inputs
        count = 0

        def interrupted(root):
            nonlocal count
            count += 1
            if count == 2:
                changed.write_bytes(b"coherent copy")
            return original(root)

        with patch.object(snapshot_build,"inputs",interrupted):
            snapshot_build.capture(self.root,self.dest)
        self.assertEqual(count,4)
        self.assertEqual((self.dest / "tools/PdfCheck/Program.cs").read_bytes(),b"coherent copy")
        with self.assertRaises(FileExistsError):
            snapshot_build.capture(self.root,self.dest)
        with self.assertRaises(ValueError):
            snapshot_build.build(self.root, "../invalid")

    def test_registered_source_stays_in_project(self):
        self.table.write_text("source\n../Other.cs\n", encoding="utf-8")
        with self.assertRaises(ValueError):
            checkpoint.freeze(self.root, self.dest)

    def test_assembly_fingerprints_include_native_dependencies(self):
        native = self.root / "runtimes/win-x64/native"
        native.mkdir(parents=True)
        (native / "codec.dll").write_bytes(b"first")
        hashes = checkpoint.binaries(self.root)
        self.assertIn("runtimes/win-x64/native/codec.dll", hashes)
        (native / "codec.dll").write_bytes(b"next")
        self.assertNotEqual(hashes, checkpoint.binaries(self.root))

    def test_module_reports(self):
        names = [f"check_checkpoint.CheckpointTests.{name}" for name in
                 ("test_registered_source_stays_in_project", "test_isolated_copy_and_drift")]
        seen = set()
        with ProcessPoolExecutor(max_workers=2) as workers:
            pending = {workers.submit(evidence.run_module, name): name for name in names}
            for job in as_completed(pending):
                total, passed, omit, failures, extra, xfail, seconds = job.result()
                self.assertEqual((total, passed), (1, {pending[job]}))
                self.assertFalse(omit or failures or extra or xfail)
                self.assertGreaterEqual(seconds, 0)
                seen.update(passed)
        self.assertEqual(seen, set(names))


if __name__ == "__main__":
    unittest.main()
