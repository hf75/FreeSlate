"""Independent geometric and CRS comparisons of the PdfDocument measurement API."""
import argparse
from collections import Counter
import json
import math
from pathlib import Path
import subprocess
import tempfile

import numpy as np
import pyproj
import shapely
from shapely.geometry import LineString, Point, Polygon, box
import test_pdf as core
from test_measurements import geo, viewport, views, PROJ, GEOG
from test_measurement_usage import unit, measure


def run():
    pyproj.network.set_network_enabled(False)
    forward=pyproj.Transformer.from_crs(4326,3857)
    inverse=pyproj.Transformer.from_crs(3857,4326)
    rng=np.random.default_rng(726531)
    maximum=Counter()
    counts=Counter()
    with tempfile.TemporaryDirectory() as working:
        source=Path(working)/"registration.pdf"

        def query(pdf,command,parameters):
            source.write_bytes(pdf)
            for batch in range(0,len(parameters),96):
                chunk=parameters[batch:batch+96]
                args=[str(x) for row in chunk for x in row]
                proc=subprocess.run([*core.CHECK,command,source,"1",*args],capture_output=True,timeout=60)
                assert proc.returncode==0,proc.stderr
                results=[json.loads(line) for line in proc.stdout.splitlines()]
                assert len(results)==len(chunk) and source.read_bytes()==pdf
                yield from results

        def check(name,observed,expected,absolute=1.e-10):
            delta=abs(observed-expected)
            assert math.isclose(observed,expected,rel_tol=1.e-12,abs_tol=absolute),(name,observed,expected)
            maximum[name]=max(maximum[name],delta)
            counts[name]+=1

        # Distances and areas are GEOS computations, not a second copy of
        # the PDF display code. Work in units of X, with a different scale
        # and a separate unit conversion on Y.
        for modern in (False,True):
            for sx,sy in ((1,1),(1,-1),(-1,1),(-1,-1)):
                coords=rng.integers([0,0,-200,-200],[121,91,201,201],(144,4)).tolist()
                coords.extend(([1,0,1,1],[0,2,0,2]))
                data=measure(x=unit(b"m",b".125"),y=unit(b"cm",b"10"),
                             a=unit(b"a",b".01"),d=unit(b"ft",b"3.28084"),
                             t=unit(b"grad",b"1.11111111111"),extra=b"/CYX .01")
                bounds=b"%d %d %d %d"%(0 if sx==1 else 120,0 if sy==1 else 90,
                                      120 if sx==1 else 0,90 if sy==1 else 0)
                pdf=views([viewport(data,bounds=bounds)],modern=modern)
                for args,result in zip(coords,query(pdf,"measure",coords),strict=True):
                    x,y,u,v=args
                    a=(x*sx/8,y*sy/10)
                    b=(u*sx/8,v*sy/10)
                    vector=np.array(b)-np.array(a)
                    check("length",result["Distance"]["Value"],LineString([a,b]).length*3.28084)
                    check("area",result["Area"]["Value"],box(*a,*b).area/100)
                    if a!=b:
                        ref=np.rad2deg(np.angle(complex(*vector)))*1.11111111111
                        error=(result["Angle"]["Value"]-ref+200)%400-200
                        check("angle",error,0,1.e-9)
                    else:
                        assert result["Angle"] is None
                    if a[0]!=b[0]:
                        check("slope",result["Slope"]["Value"],100*vector[1]/vector[0])
                    else:
                        assert result["Slope"] is None
                    counts["segments"]+=1

        ring=[(0,0),(1,0),(1,.5),(.5,.5),(.5,1),(0,1)]
        polygon=Polygon(ring)
        samples=rng.integers([0,0],[121,91],(512,2)).tolist()+[(120*x,90*y) for x,y in ring]
        for projected in (False,True):
            if projected:
                params=b"/PCSM [2400000 750000 0 -500000 2800000 0 0 0 1 800000 5300000 0] /DCS "+GEOG
                crs=PROJ
                transformation=np.array([[2400000,750000],[-500000,2800000],[800000,5300000]],dtype=float)
                convert=inverse
            else:
                params=b"/DCS "+PROJ
                crs=GEOG
                pts=np.array([[0,0,1],[1,0,1],[1,1,1],[0,1,1]])
                world=np.array([[49,7],[49,8],[50,8],[50,7]])
                transformation=np.linalg.lstsq(pts,world,rcond=None)[0]
                convert=forward
            params+=b" /Bounds [0 0 1 0 1 .5 .5 .5 .5 1 0 1]"
            pdf=views([viewport(geo(params,crs=crs))])
            for args,result in zip(samples,query(pdf,"map-page",samples),strict=True):
                x,y=args[0]/120,args[1]/90
                if not polygon.covers(Point(x,y)):
                    assert result is None,(x,y,result)
                    counts["excluded"]+=1
                    continue
                coordinates=np.array([x,y,1])@transformation
                converted=convert.transform(*coordinates,errcheck=True)
                for i,key in enumerate(("X","Y")):
                    check("registration",result["Source"][key],coordinates[i],1.e-8)
                    check("degrees" if projected else "metres",result["Display"][key],converted[i],1.e-10 if projected else 1.e-6)
                counts["inverse" if projected else "forward"]+=1
    versions=dict(shapely=shapely.__version__,geos=shapely.geos_version_string,numpy=np.__version__,
                  pyproj=pyproj.__version__,proj=pyproj.proj_version_str)
    return dict(counts=counts,maxErrors=maximum,versions=versions)


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    report=run()
    parser.parse_args().out.write_text(json.dumps(report,indent=2)+"\n")
    print(report)
