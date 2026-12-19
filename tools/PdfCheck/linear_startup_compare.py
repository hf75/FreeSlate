"""Compare protected Annex F.3.5 placement with libqpdf on four local examples."""
import io
import json
import os
from pathlib import Path
import subprocess
import tempfile

import pikepdf as qpdf

import test_pdf as core
import test_document as doc
import test_validation as checks


def compare(path,modern,packed):
    catalog=doc.catalog(b"/ViewerPreferences 5 0 R /AcroForm 6 0 R /PageMode /UseNone /OpenAction [3 0 R /Fit]")
    source=checks.base(core.RED,{1:catalog,5:b"<< /FitWindow true >>",
                                6:b"<< /Fields 7 0 R /SigFlags 0 >>",7:b"[]"},modern)
    version="2.0" if modern else "1.7"
    mode=qpdf.ObjectStreamMode.generate if packed else qpdf.ObjectStreamMode.disable
    with qpdf.Pdf.open(io.BytesIO(source)) as file:
        file.save(path,linearize=True,min_version=version,object_stream_mode=mode,
                  encryption=qpdf.Encryption(owner="owner",user="view",R=6 if modern else 4,aes=True))
    with qpdf.Pdf.open(path,password="view") as file:
        messages=io.StringIO()
        accepted=file.check_linearization(messages)
        assert file.pages[0].Contents.read_bytes()==core.RED
        roles={value.objgen[0]:name for name,value in [
               ("Fields",file.Root.AcroForm.Fields),("Pages",file.Root.Pages),
               ("MediaBox",file.pages[0].MediaBox),("Preferences",file.Root.ViewerPreferences),
               ("AcroForm",file.Root.AcroForm),("Encrypt",file.trailer.Encrypt)] if value.is_indirect}
    proc=subprocess.run([*core.CHECK,"validate",path],capture_output=True,timeout=90,
                        env={**os.environ,"FREESLATE_PDF_PASSWORD":"view"})
    report=json.loads(proc.stdout)
    assert report["Completed"] and report["PagesExamined"]==1
    startup=[roles.get(item["ObjectNumber"],"Other") for item in report["Issues"]
             if item["Code"]=="LinearStartupExtra"]
    assert not any(item["Code"]=="LinearStartupObject" for item in report["Issues"])
    return dict(edition=version,object_streams=packed,qpdf_pass=accepted,
                qpdf_messages=len(messages.getvalue().splitlines()),extra=sorted(startup))


if __name__=="__main__":
    with tempfile.TemporaryDirectory() as folder:
        records=[compare(Path(folder)/"test.pdf",modern,packed)
                 for modern in (False,True) for packed in (False,True)]
    print(json.dumps(dict(pikepdf=qpdf.__version__,qpdf=qpdf.__libqpdf_version__,samples=records),indent=2))
