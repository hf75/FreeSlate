"""Check PDF geospatial dictionary recognition with locally generated PROJ WKT."""
import argparse
from collections import Counter
import json
from pathlib import Path
import subprocess
import tempfile

import pyproj
from pyproj.enums import PJType
import test_pdf as core
from test_validation import base


def definitions():
    for kind in (PJType.GEOGRAPHIC_2D_CRS,PJType.GEOGRAPHIC_3D_CRS,PJType.PROJECTED_CRS):
        for code in sorted(pyproj.database.get_codes("EPSG",kind,allow_deprecated=False),key=int):
            crs = pyproj.CRS.from_epsg(int(code))
            wkt = crs.to_wkt("WKT2_2019")
            ascii_payload = wkt.encode("ascii",errors="replace")
            reread = pyproj.CRS.from_wkt(ascii_payload.decode("ascii"))
            projected = kind==PJType.PROJECTED_CRS
            assert reread.is_projected==projected and reread.is_geographic!=projected
            yield code,kind.name,projected,ascii_payload,not wkt.isascii()


def run():
    pyproj.network.set_network_enabled(False)
    counts,variants = Counter(),Counter()
    problems = []
    with tempfile.TemporaryDirectory() as working:
        source=Path(working)/"points.pdf"
        def inspect(batch,negative=False):
            nodes = {}
            for n,(code,kind,projected,ascii_payload,sanitized) in enumerate(batch,5):
                if negative and n%2==1:
                    ascii_payload = ascii_payload[:-1]
                if negative and n%2==0:
                    projected = not projected
                name = b"PROJCS" if projected else b"GEOGCS"
                attrs=(b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /Width 1 /Height 1 /BitsPerComponent 8 "
                       b"/Measure << /Type /Measure /Subtype /GEO /GPTS [0 0 0 1 1 1 1 0] /LPTS [0 0 0 1 1 1 1 0] "
                       b"/GCS << /Type /"+name+b" /WKT <"+ascii_payload.hex().encode()+b"> >> >>")
                nodes[n] = core.stream(b"\x00",attrs)
                if not negative:
                    counts[kind]+=1
                    if sanitized:
                        counts["namesConvertedToAscii"]+=1
                variants["negative" if negative else "positive"]+=1
            blob=base(extra=nodes,v20=True)
            source.write_bytes(blob)
            proc=subprocess.run([*core.CHECK,"validate",source],capture_output=True,timeout=60)
            assert proc.returncode in (0,1) and blob==source.read_bytes()
            report=json.loads(proc.stdout)
            m = report["Measurements"]
            assert m["Geospatial2D"]==len(batch)==report["Images"]["Packed"]
            assert m["RegistrationPoints"]==4*len(batch)
            assert m["Projected"]+m["Geographic"]==len(batch)
            assert not report["Recovered"] and report["OmittedIssues"]==0 and report["Completed"]
            actual = {i["ObjectNumber"] for i in report["Issues"] if i["Code"]=="measure.wkt"}
            unexpected = {i["Code"] for i in report["Issues"] if i["Code"]!="measure.wkt"}
            if unexpected:
                raise RuntimeError(sorted(unexpected))
            for n,item in enumerate(batch,5):
                if (n in actual)!=negative:
                    problems.append([item[0],item[1],negative])
            counts["files"]+=1
        batch=[]
        sample=[]
        for index,row in enumerate(definitions()):
            batch.append(row)
            if index%47==0:
                sample.append(row)
            if len(batch)==160:
                inspect(batch)
                batch=[]
        if batch:
            inspect(batch)
        inspect(sample,negative=True)
        for version in ("WKT1_GDAL","WKT1_ESRI"):
            examples=[]
            for number in (4326,4258,4269,4230,4267,4277,3857,25832,32632,27700,3006,2154,26913,26915):
                crs=pyproj.CRS.from_epsg(number)
                wkt=crs.to_wkt(version)
                if wkt is None:
                    continue
                text=wkt.encode("ascii",errors="replace")
                assert pyproj.CRS.from_wkt(text.decode("ascii")).is_projected==crs.is_projected
                examples.append((number,version,crs.is_projected,text,not wkt.isascii()))
            inspect(examples)
    return dict(pyproj=pyproj.__version__,proj=pyproj.proj_version_str,
                epsg=pyproj.database.get_database_metadata("EPSG.VERSION"),counts=counts,
                comparisons=variants,discrepancies=problems)


if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("--out",required=True,type=Path)
    opt=p.parse_args()
    result=run()
    opt.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    print(result["counts"],result["comparisons"],"differences",len(result["discrepancies"]))
    if result["discrepancies"]:
        raise SystemExit(1)
