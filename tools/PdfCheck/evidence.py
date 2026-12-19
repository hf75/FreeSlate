"""Run PDF regressions and connect their results to the implementation catalog.

Exit success concerns the tests and the integrity of their references only.
A corpus reference is a pointer to a separate measurement, never a passing test.
"""
import argparse
from collections import Counter, defaultdict
from concurrent.futures import ProcessPoolExecutor, as_completed
import hashlib
import json
import os
from pathlib import Path
import sys
import time
import unittest
import iso_evidence

HERE = Path(__file__).resolve().parent
CATALOG = HERE.parents[1] / "catalog/features/pdf.json"


class Results(unittest.TextTestResult):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.passed = set()

    def addSuccess(self, test):
        super().addSuccess(test)
        self.passed.add(test.id())


def evidence(catalog, test_ids, passed):
    lookup = defaultdict(set)
    for name in test_ids:
        module, _, method = name.rsplit(".", 2)
        lookup[module + ".py"].add(name)
        lookup[method].add(name)
    invalid = []
    features = {}
    for entry in catalog["features"]:
        name = entry["id"]
        if name in features or entry["status"] not in catalog["definitions"] or not entry["evidence"]:
            invalid.append(name)
        tests, corpora = set(), []
        for ref in entry["evidence"]:
            if ref in catalog.get("corpora", {}):
                corpora.append(ref)
            elif ref in lookup:
                tests.update(lookup[ref])
            else:
                invalid.append(f"{name} -> {ref}")
        features[name] = dict(clause=entry["clause"], status=entry["status"], corpusReferences=corpora,
                              passingTests=sorted(tests & passed), otherTests=sorted(tests - passed))
    operators = [x["op"] for x in catalog["operators"]]
    if not operators or len(set(operators)) != len(operators):
        invalid.append("Missing or repeated operator")
    return dict(featureCounts=Counter(f["status"] for f in features.values()),
                operatorCounts=Counter(o["status"] for o in catalog["operators"]),
                invalidReferences=invalid, features=features)


def flatten(suite):
    for case in suite:
        if isinstance(case, unittest.TestSuite):
            yield from flatten(case)
        else:
            yield case.id()


def run_module(name):
    # Separate interpreters keep environment variables (passwords, recipient
    # certificates) and module/class fixtures local to the test that set them.
    started = time.monotonic()
    suite = unittest.defaultTestLoader.loadTestsFromName(name)
    result = unittest.TextTestRunner(resultclass=Results, verbosity=0).run(suite)
    return (result.testsRun, result.passed,
            [(t.id(), reason) for t, reason in result.skipped],
            [t.id() for t, _ in result.failures + result.errors],
            [t.id() for t in result.unexpectedSuccesses],
            [t.id() for t, _ in result.expectedFailures], time.monotonic() - started)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=HERE.parents[1] / "artifacts/pdf/evidence.json")
    parser.add_argument("--oracles", action="store_true", help="Enable optional tests against independent renderers")
    parser.add_argument("--jobs", type=int, default=1, choices=range(1, 9), help="Independent test-module processes")
    parser.add_argument("--reuse-process", action="store_true", help="Reuse a test worker for short read-only probes")
    args = parser.parse_args()
    if args.reuse_process:
        os.environ["FREESLATE_PDF_REUSE"] = "1"
    else:
        os.environ.pop("FREESLATE_PDF_REUSE", None)
    if args.oracles:
        os.environ["FREESLATE_PDF_ORACLES"] = "1"
    suite = unittest.defaultTestLoader.discover(str(HERE), pattern="test_*.py")
    ids = list(flatten(suite))
    data = CATALOG.read_bytes()
    iso_hashes = iso_evidence.hashes()
    from test_pdf import CHECK
    assembly = Path(CHECK[1])
    def fingerprints():
        return {name: hashlib.sha256(assembly.with_name(name).read_bytes()).hexdigest()
                for name in (assembly.name, "FreeSlate.dll", "FreeSlate.Skia.dll")}
    binaries = fingerprints()
    durations = {}
    if args.jobs == 1 or unittest.defaultTestLoader.errors:
        result = unittest.TextTestRunner(resultclass=Results, verbosity=2).run(suite)
        total, passed = result.testsRun, result.passed
        skipped = [(t.id(), reason) for t, reason in result.skipped]
        failed = [t.id() for t, _ in result.failures + result.errors]
        unexpected = [t.id() for t in result.unexpectedSuccesses]
        expected = [t.id() for t, _ in result.expectedFailures]
    else:
        total, passed, skipped, failed, unexpected, expected = 0, set(), [], [], [], []
        # Start larger suites early. A slow module must not delay reporting
        # failures and progress from independent completed modules.
        sizes = Counter(case.rsplit(".", 2)[0] for case in ids)
        modules = sorted(sizes, key=lambda name: (-sizes[name], name))
        with ProcessPoolExecutor(max_workers=args.jobs) as workers:
            pending = {workers.submit(run_module, name): name for name in modules}
            for job in as_completed(pending):
                name = pending[job]
                count, success, omit, failures, extra, xfail, seconds = job.result()
                durations[name] = round(seconds, 3)
                total += count
                passed.update(success)
                skipped.extend(omit)
                failed.extend(failures)
                unexpected.extend(extra)
                expected.extend(xfail)
                print(f"{name}: {len(success)}/{count} passed in {seconds:.2f}s ({total}/{len(ids)} run)", flush=True)
    report = evidence(json.loads(data), ids, passed)
    review, errors = iso_evidence.measure(report["features"], ids, passed)
    report["iso"] = dict(review, inputSha256=iso_hashes)
    report["invalidReferences"].extend(errors)
    # Fail closed if a worker silently missed a class or ran unexpected tests.
    accounted = passed | {name for name, _ in skipped} | set(failed + unexpected + expected)
    if total != len(ids) or set(ids) != accounted:
        report["invalidReferences"].append("Test discovery differs from executed tests")
    if binaries != fingerprints() or data != CATALOG.read_bytes() or iso_hashes != iso_evidence.hashes():
        report["invalidReferences"].append("Catalog or binaries changed during the test run")
    report.update(scope="Regression evidence for implemented subsets. ISO 32000 conformance remains unverified.",
                  catalogSha256=hashlib.sha256(data).hexdigest(), assemblySha256=binaries,
                  oraclesRequested=os.environ.get("FREESLATE_PDF_ORACLES") == "1",
                  testsRun=total, passed=len(passed), skipped=sorted(skipped), failures=sorted(failed),
                  unexpectedSuccesses=sorted(unexpected), expectedFailures=sorted(expected),
                  reuseProcess=args.reuse_process, moduleSeconds=dict(sorted(durations.items())))
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    if report["invalidReferences"]:
        print("Unresolved catalog references", report["invalidReferences"], file=sys.stderr)
    print(f"{len(passed)}/{total} passed, {len(skipped)} skipped")
    return int(bool(failed or unexpected or not ids or report["invalidReferences"]))


if __name__ == "__main__":
    raise SystemExit(main())
