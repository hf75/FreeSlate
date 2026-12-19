"""Check the read-only CLI session against fresh processes on the same files."""
import json
import os
from pathlib import Path
import subprocess
import tempfile
import time
import unittest
from unittest.mock import patch

import check_session as session
from test_pdf import CHECK
from test_validation import base
import test_navigation_validation as nav


class TestProbes(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.addCleanup(session.close)
        self.source = Path(folder.name).resolve() / "Probe ä (1).pdf"

    def test_compare_individual_and_reused(self):
        good = base()
        modern = base(v20=True)
        invalid = nav.action(b"/S /GoTo /D [3 0 R /FitH (bad)]")
        cases = [("validate", good), ("validate", invalid), ("validate", modern),
                 ("inspect", modern), ("inspect", good), ("validate", b"no header"),
                 ("inspect", nav.outlines()), ("validate", good)]
        def collect(reuse, inputs):
            results = {}
            start = time.perf_counter()
            with patch.dict(os.environ, FREESLATE_PDF_REUSE="1" if reuse else "0"):
                for verb, data in inputs:
                    self.source.write_bytes(data)
                    result = session.probe(CHECK, verb, self.source, timeout=30)
                    self.assertEqual(self.source.read_bytes(), data)
                    results[verb, data] = (result.returncode, json.loads(result.stdout), result.stderr)
            return results, time.perf_counter()-start

        # Alternate order to avoid giving the warm variant a systematic first-run advantage.
        first, a = collect(False, cases[:4])
        repeat, b = collect(True, cases[:4])
        self.assertEqual(first, repeat)
        repeat, c = collect(True, cases[4:])
        last, d = collect(False, cases[4:])
        self.assertEqual(last, repeat)
        self.assertEqual(session._session.calls, len(cases))
        print(f"{len(cases)} probes matched, independent {a+d:.3f}s, reused {b+c:.3f}s")

    def test_layout_reopens_pdf_and_json(self):
        from test_structure_layout import structure
        path = self.source.parent / "layout ü.json"
        for obj in [6, 7, 6]:
            pdf = structure({6: (5,b"Document",b""),7: (6,b"P",b"")}, modern=obj == 6)
            self.source.write_bytes(pdf)
            path.write_text(json.dumps({"Objects":[obj]}), encoding="utf-8")
            def run(reuse):
                with patch.dict(os.environ, FREESLATE_PDF_REUSE=reuse):
                    result=session.probe(CHECK, "structure-layout", self.source, path, timeout=30)
                    self.assertEqual(result.returncode,0,result.stderr)
                    return json.loads(result.stdout), result.stderr
            self.assertEqual(run("0"),run("1"))
            self.assertEqual(self.source.read_bytes(),pdf)
        self.assertEqual(session._session.calls,3)

    def test_session_reopens_and_recycles(self):
        self.source.write_bytes(base())
        with patch.dict(os.environ, FREESLATE_PDF_REUSE="1"):
            session.probe(CHECK, "validate", self.source, timeout=20)
            old = session._session
            old.calls = 128
            self.source.write_bytes(nav.action(b"/S /Named"))
            self.assertEqual(session.probe(CHECK, "validate", self.source, timeout=20).returncode, 1)
            self.assertIsNot(old, session._session)
            self.assertEqual(old.process.returncode, 0)
            with patch.dict(os.environ, FREESLATE_PDF_PASSWORD=""):
                self.assertEqual(session.probe(CHECK, "validate", self.source, timeout=20).returncode, 1)
                self.assertEqual(session._session.calls, 1)

    def test_inspection_reopens_and_drops_form_state(self):
        from test_field_buttons import checkboxes
        self.source.write_bytes(checkboxes(True))
        for args in [("--select", "pick", "1"), (), ("--input", "Activate", "1", "0"),
                     ("--areas", "1", "--assistive", "--expand")]:
            def run(reuse):
                with patch.dict(os.environ, FREESLATE_PDF_REUSE=reuse):
                    result=session.probe(CHECK, "inspect", self.source, *args, timeout=30)
                    self.assertEqual(result.returncode,0,result.stderr)
                    return json.loads(result.stdout), result.stderr
            self.assertEqual(run("0"),run("1"))
        self.assertEqual(session._session.calls,4)

    def test_display_same_pixels_metadata_and_html(self):
        from test_field_buttons import checkboxes
        from test_form_save import textbox
        elapsed=[0.0,0.0]
        for doc in (base(), checkboxes(True,states=(b"0",b"Off"),value=b"0"),
                    textbox(more=b"/Ff 8192"), base(v20=True)):
            self.source.write_bytes(doc)
            start=time.perf_counter()
            other=subprocess.run([*CHECK,"render",self.source,self.source.parent,"72","1","--check-view"],
                                 capture_output=True,timeout=30)
            elapsed[0]+=time.perf_counter()-start
            self.assertEqual(other.returncode,0,other.stderr)
            expected=tuple((self.source.parent / ("page-1."+name)).read_bytes() for name in ("png","json","html"))
            for name in ("png","json","html"):
                (self.source.parent / ("page-1."+name)).unlink()
            start=time.perf_counter()
            with patch.dict(os.environ,FREESLATE_PDF_REUSE="1"):
                result=session.display(CHECK,self.source,1,timeout=30)
            elapsed[1]+=time.perf_counter()-start
            self.assertIsNotNone(result)
            self.assertEqual(other.stderr,result.stderr)
            self.assertEqual(result.page,expected)
            self.assertEqual(set(self.source.parent.iterdir()),{self.source})
            summaries=[json.loads(r.stdout) for r in (other,result)]
            for summary in summaries:
                for key in ("first","ms","peak"):
                    del summary[key]
            self.assertEqual(*summaries)
            self.assertEqual(self.source.read_bytes(),doc)
        self.assertEqual(session._session.calls,4)
        print(f"4 pages matched, independent {elapsed[0]:.3f}s, reused {elapsed[1]:.3f}s")

    def test_requirements_history_and_inert_actions_use_fresh_state(self):
        from test_requirement_handlers import event_doc, CHECKED, BLOCKED
        data=event_doc(CHECKED)
        blocked=event_doc(BLOCKED)
        examples=[(data,"replay","JavaScript","view:1"),(blocked,"requirements"),
                  (base(),"history","--validate"),(blocked,"replay","JavaScript","view:0"),
                  (data,"replay","-","view:0"),(data,"requirements"),(base(),"history")]
        totals=[0.0,0.0]
        for n,(pdf,*command) in enumerate(examples):
            self.source.write_bytes(pdf)
            results={}
            for reuse in [n%2,1-(n%2)]:
                with patch.dict(os.environ,FREESLATE_PDF_REUSE=str(reuse)):
                    started=time.perf_counter()
                    r=session.probe(CHECK, command[0], self.source, *command[1:], timeout=35)
                    totals[reuse]+=time.perf_counter()-started
                    results[reuse]=(r.returncode,r.stdout,r.stderr)
                    self.assertNotIn(b"PRIVATE",r.stdout)
            self.assertEqual(results[0],results[1])
            self.assertEqual(self.source.read_bytes(),pdf)
        self.assertEqual(session._session.calls,len(examples))
        print(f"{len(examples)} histories, requirements or events matched, independent {totals[0]:.3f}s, reused {totals[1]:.3f}s")

    def test_revisions_are_in_memory_and_reopen_source_and_request(self):
        import io
        import pypdf
        import pymupdf as mu
        request=self.source.parent/"Änderung.json"
        output=self.source.parent/"separate.pdf"
        totals=[0.0,0.0]
        for i,degrees in enumerate((90,180,270,90,0)):
            source=base(v20=i%2==0)
            self.source.write_bytes(source)
            changes=dict(Pages=[dict(Page=1,Rotation=degrees)]) if degrees else {}
            request.write_text(json.dumps(changes),encoding="utf-8")
            results={}
            for reuse in [i%2,1-(i%2)]:
                with patch.dict(os.environ,FREESLATE_PDF_REUSE=str(reuse)):
                    started=time.perf_counter()
                    if reuse:
                        r=session.revision(CHECK,self.source,request,timeout=45)
                        self.assertIsNotNone(r)
                        self.assertFalse(output.exists())
                        doc=r.revision
                    else:
                        r=subprocess.run([*CHECK,"amend",self.source,output,request],timeout=45,capture_output=True)
                        self.assertEqual(r.returncode,0,r.stderr)
                        doc=output.read_bytes()
                        output.unlink()
                    totals[reuse]+=time.perf_counter()-started
                    self.assertTrue(doc.startswith(source))
                    if not degrees: self.assertEqual(doc,source)
                    page=pypdf.PdfReader(io.BytesIO(doc),strict=True).pages[0]
                    self.assertEqual(page.rotation,degrees)
                    with mu.open(stream=doc,filetype="pdf") as opened:
                        self.assertFalse(opened.is_repaired)
                        self.assertEqual(opened.version_count,1+bool(degrees))
                        results[reuse]=(r.returncode,r.stdout,r.stderr,opened[0].rotation,opened[0].get_pixmap().samples)
            self.assertEqual(results[0],results[1])
            self.assertEqual(self.source.read_bytes(),source)
            self.assertEqual(json.loads(request.read_text(encoding="utf-8")),changes)
        self.assertEqual(session._session.calls,5)
        with patch.dict(os.environ,FREESLATE_PDF_REUSE="1",FREESLATE_PDF_PASSWORD=""):
            self.assertIsNone(session.revision(CHECK,self.source,request,timeout=5))
        self.assertEqual(session._session.calls,5)
        print(f"5 revisions matched, independent {totals[0]:.3f}s, reused {totals[1]:.3f}s")

    def test_worker_refuses_output_commands(self):
        self.source.write_bytes(base())
        child = session.Session(CHECK)
        self.addCleanup(child.close)
        output = self.source.parent / "unused"
        for args in [("render", self.source, output), ("inspect", self.source, "--export"),
                     ("structure-layout", self.source, output), ("structure-layout", self.source, self.source),
                     ("inspect", self.source, "--set", "x", "--form-copy", output),
                     ("inspect", self.source, "--input", "Activate", "1", "1", "--xfdf-out", output),
                     ("inspect", self.source, "--proof", self.source),
                     ("check-page", self.source, "1", "--export"), ("check-page", self.source, "0"),
                     ("amend", self.source, output, output), ("check-revision", self.source, output),
                     ("check-revision", self.source, self.source), ("history", self.source, output),
                     ("replay", self.source, "URI", "--target", self.source, "view:1"),
                     ("extract-revision", self.source, "1", output), ("transition", self.source, output, "0.5"),
                     ("validate", self.source.parent), ("validate", "relative.pdf")]:
            result = child.call([*CHECK, *args], 20)
            self.assertEqual(result.returncode, 2)
            self.assertEqual(result.stdout, b"")
            self.assertFalse(output.exists())
        self.assertEqual(child.call([*CHECK, "validate", self.source], 20).returncode, 0)


if __name__ == "__main__":
    unittest.main()
