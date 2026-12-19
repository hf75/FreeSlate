"""FDF 1.2 wire syntax, media identifiers and opt-in document-level hooks."""
import hashlib
import json
import subprocess
import unittest
import zlib

import test_pdf as core
import test_fdf as fdf
from test_fdf_catalog import alternate
from test_form_actions import source


def wrapper(programs,modern=True,*,stream=None,extra=b""):
    obj=core.stream(zlib.compress(stream or b"phase-three"),b"/Filter /FlateDecode")
    return alternate(b"/Fields [<< /T (given) /V (updated) >> "+extra+b"] /JavaScript << "+programs+b" >>",
                     [obj],modern=modern)


class TestFdfEnvelope(unittest.TestCase):
    setUp=core.TestImport.setUp
    read=fdf.TestFdf.read
    send=fdf.TestFdf.send

    def test_fdf_zero_generation_and_no_incremental_save(self):
        for modern in (False,True):
            source=alternate(b"/Fields [2 0 R]",[b"<< /T (name) /V (ok) >>"],modern=modern)
            self.assertEqual(self.read(source)["Fields"][0]["Values"],["ok"])
            self.read(source.replace(b"2 0 obj",b"2 1 obj"),b"generation zero")
            self.read(source.replace(b"2 0 R",b"2 1 R"),b"generation zero")
            self.read(source.replace(b"2 0 R",b"2.0 0 R"),b"generation zero")
            self.read(source.replace(b"2 0 obj",b"1 0 obj"),b"repeated")
            for name in (b"/Prev",b"/XRefStm"):
                self.read(source.replace(b"trailer <<",b"trailer << "+name+b" 9"),b"incremental")
            self.read(source+b"3 0 obj\n42\nendobj\ntrailer << /Root 1 0 R /Prev 10 >>\n%%EOF\n",b"trailer")
            indexed=alternate(b"/Fields [2 0 R]",[b"<< /T (name) /V (ok) >>"],modern=modern,table=True)
            self.read(indexed.replace(b"00000 n",b"00008 n",1),b"cross-reference")
            self.read(indexed.replace(b"/Root 1 0 R",b"/Root 1 5 R"),b"generation zero")

    def test_fdf_length_must_be_direct_and_exact(self):
        for modern in (False,True):
            def packet(length,separator=b"\n",suffix=b"\n"):
                return alternate(b"/Fields [<< /T (a) /V 3 0 R >>]",[b"3",
                    b"<< "+length+b" >>\nstream"+separator+b"abc"+suffix+b"endstream"],modern=modern)
            for sep,end in ((b"\n",b"\n"),(b"\r\n",b"\r\n"),(b"\n",b"")):
                self.assertEqual(self.read(packet(b"/Length 3",sep,end))["Fields"][0]["Values"],["abc"])
            for bad in (b"",b"/Length -1",b"/Length 3.0",b"/Length 2 0 R",b"/Length 4 0 R"):
                self.read(packet(bad),b"direct")
            self.read(packet(b"/Length 2"),b"mismatch")
            self.read(packet(b"/Length 300"),b"mismatch")
            self.read(packet(b"/Length 3",separator=b" "),b"boundary")
            self.read(packet(b"/Length 3",suffix=b"\n   "),b"Unexpected data")

    def test_fdf_media_types_and_platform_metadata(self):
        for modern in (False,True):
            self.send(source(modern),0)
            self.assertEqual(self.info["MediaType"],"application/fdf" if modern else "application/vnd.fdf")
        proc=subprocess.run([*core.CHECK,"fdf-types","application/fdf","APPLICATION/VND.FDF",
                             "application/fdf; charset=utf-8","application/xfdf","fdf","image/fdf","text/fdf"],
                             capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertEqual(json.loads(proc.stdout),{"FileExtension":".fdf","MacFileType":"FDF",
                         "Accepted":[True,True,True,False,False,False,False]})

    def run_hooks(self,request,mode,modern=True):
        self.source.write_bytes(source(modern))
        path=self.out/"request.fdf"
        path.write_bytes(request)
        proc=subprocess.run([*core.CHECK,"fdf-hooks",self.source,path,mode],capture_output=True,timeout=35)
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertEqual(path.read_bytes(),request)
        self.assertEqual(self.source.read_bytes(),source(modern))
        self.assertNotIn(b"phase-three",proc.stdout)
        self.assertNotIn(b"PRIVATE",proc.stdout)
        return json.loads(proc.stdout)

    def test_document_hooks_run_in_order_only_after_separate_consent(self):
        entries=(b"/Doc [/first (one) /second <FEFF00E9007400E9>] /Before 2 0 R "
                 b"/After (four) /AfterPermsReady (five)")
        phases=["FDF.Doc","FDF.Doc","FDF.Before","FDF.After","FDF.AfterPermsReady"]
        for modern in (False,True):
            request=wrapper(entries,modern)
            passive=self.run_hooks(request,"passive",modern)
            self.assertEqual(passive,{"Offered":[],"Phases":[],"Current":"updated","Failure":None})
            active=self.run_hooks(request,"approve",modern)
            self.assertIsNone(active["Failure"])
            self.assertEqual(active["Offered"],phases)
            events=active["Phases"]
            self.assertEqual([x["Phase"] for x in events],phases)
            self.assertEqual([x["Name"] for x in events],["first","second",None,None,None])
            self.assertEqual([x["Digest"] for x in events],[hashlib.sha256(s.encode()).hexdigest().upper()
                             for s in ("one","été","phase-three","four","five")])
            self.assertEqual([x["Current"] for x in events],["edited"]*3+["updated"]*2)
            self.assertFalse(any(x["Reentered"] for x in events))
            self.assertEqual(active["Current"],"updated")

    def test_document_hook_denial_cancellation_and_failure_restore_edits(self):
        entries=b"/Doc [/first (one)] /Before 2 0 R /After (three) /AfterPermsReady (four)"
        for phase,index in (("FDF.Before",1),("FDF.After",2),("FDF.AfterPermsReady",3)):
            for mode,failure in (("deny","UnauthorizedAccessException"),("refuse","InvalidOperationException"),
                                 ("cancel","OperationCanceledException"),("throw","InvalidDataException")):
                info=self.run_hooks(wrapper(entries),mode+"-"+phase)
                self.assertEqual(info["Failure"],failure)
                self.assertEqual(info["Current"],"edited")
                self.assertEqual(len(info["Offered"]),index+1)
                self.assertEqual(len(info["Phases"]),index+(mode!="deny"))
        broken=self.run_hooks(wrapper(entries,extra=b"<< /T (unknown) /V (invalid) >>"),"approve")
        self.assertIsNotNone(broken["Failure"])
        self.assertEqual(broken["Offered"],["FDF.Doc","FDF.Before"])
        self.assertEqual(broken["Current"],"edited")

    def test_document_hook_decode_budget_and_late_approval(self):
        large=wrapper(b"/After 2 0 R",stream=b"x"*1048577)
        denied=self.run_hooks(large,"deny-FDF.After")
        self.assertEqual(denied["Failure"],"UnauthorizedAccessException")
        self.assertEqual(denied["Offered"],["FDF.After"])
        for request in (large,wrapper(b"/Doc ["+b"/foo 2 0 R "*1025+b"]"),
                        wrapper(b"/Doc ["+b"/foo 2 0 R "*5+b"]",stream=b"x"*950000)):
            result=self.run_hooks(request,"approve")
            self.assertEqual(result["Failure"],"InvalidDataException")
            self.assertEqual(result["Current"],"edited")
