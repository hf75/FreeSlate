"""Independent check of static linearized exports. All inputs are generated."""
import io
import json
import re
from pathlib import Path
import subprocess
import tempfile

import pikepdf
import pymupdf

from linear_compare import produce, sample
from test_linear_writing import late_shared_source
import test_pdf as core


def normalised_control(data,opening):
    # Keep every physical object, xref and hint field in place. Only the
    # logical page sequence and its opening-page index differ in this copy.
    match = re.search(rb"/Kids \[((?:\d+ 0 R ?)+)\]",data)
    assert match
    order = re.findall(rb"\d+ 0 R",match[1])
    order.insert(0,order.pop(opening-1))
    changed = data[:match.start(1)]+b" ".join(order)+data[match.end(1):]
    old = b"/P %d >>\nendobj"%(opening-1)
    assert changed.count(old)==1
    changed = changed.replace(old,b"/P 0 >>\nendobj")
    assert len(changed)==len(data)
    with pikepdf.Pdf.open(io.BytesIO(changed),attempt_recovery=False) as doc:
        assert doc.Root.OpenAction[0].objgen==doc.pages[0].objgen
        return doc.check_linearization() and not doc.get_warnings()


def compare():
    for edition in ("1.7","2.0"):
        for count,opening,late in [(1,1,False),(3,1,True),(7,1,False),(33,1,False),(7,4,False)]:
            data = late_shared_source() if late else produce(count,edition,True,True,True)
            with tempfile.TemporaryDirectory() as work:
                source = Path(work)/"input.pdf"
                target = Path(work)/"delivery.pdf"
                source.write_bytes(data)
                subprocess.run([*core.CHECK,"linear-copy",source,target,"--open",str(opening),
                                *(["--pdf20"] if edition=="2.0" else [])],check=True,timeout=90)
                result = target.read_bytes()
            # qpdf's checker treats the logical first page as the opening page.
            # Check the two independent selectors even for noninitial destinations.
            with pikepdf.Pdf.open(io.BytesIO(result),attempt_recovery=False) as doc:
                param = next(obj for obj in doc.objects
                             if isinstance(obj,pikepdf.Dictionary) and "/Linearized" in obj)
                assert int(param.P)==opening-1 and int(param.O)==doc.pages[opening-1].objgen[0]
                if opening!=1:
                    assert doc.Root.OpenAction[0].objgen==doc.pages[opening-1].objgen
                assert len(doc.pages)==count
            record = sample(result,[opening,count,1,(count+1)//2,1,count,count],count>3)
            assert "error" not in record and not record["diagnostics"],record
            if opening==1:
                assert record["verified"] and not record["warnings"],record
            else:
                record['normalised'] = normalised_control(result,opening)
                assert record['normalised'],record
            yield dict(edition=edition,opening=opening,**record)


if __name__=="__main__":
    print(json.dumps({"pikepdf":pikepdf.__version__,"qpdf":pikepdf.__libqpdf_version__,
                      "mupdf":pymupdf.VersionBind,"samples":list(compare())},indent=2))
