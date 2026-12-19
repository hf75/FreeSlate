"""Compare DCS transformations on actual PDF 2.0 viewport registrations with offline PROJ."""
import argparse
from collections import Counter
import json
from pathlib import Path
import random
import subprocess
import tempfile

import pyproj
from test_map_display import batch
from test_pdf import CHECK


def compare():
    pyproj.network.set_network_enabled(False)
    rng = random.Random(6320012)
    positions = []
    counts, maximum = Counter(), Counter()
    codes = [prefix+i for prefix in (32600,32700) for i in range(1,61)] + list(range(25828,25839))
    for code in codes:
        src = 4258 if code < 30000 else 4326
        crs = pyproj.CRS.from_epsg(code)
        forward = pyproj.Transformer.from_crs(src,crs,allow_ballpark=False)
        inverse = pyproj.Transformer.from_crs(crs,src,allow_ballpark=False)
        w,s,e,n = crs.area_of_use.bounds
        central = 6*(code%100)-183
        w,e = max(w,central-3),min(e,central+3)
        n = min(n,84)
        points = [(s,w),(n,e),(s,e),(n,w),((n+s)/2,(w+e)/2)]
        if code==32632:
            points.extend([(56,3),(60,4),(64,3)])
        if code in (32631,32633,32635,32637):
            points.extend([(78,central+d) for d in (-6,6) if 0<=central+d<=42])
        points.extend((rng.uniform(s,n),rng.uniform(w,e)) for _ in range(18))
        for lat,lon in points:
            x,y = forward.transform(lat,lon,errcheck=True)
            a,b = inverse.transform(x,y,errcheck=True)
            positions.append(((src,code,lat,lon),x,y,"metres"))
            positions.append(((code,src,x,y),a,b,"degrees"))
    with tempfile.TemporaryDirectory() as work:
        source = Path(work)/"viewport.pdf"
        for start in range(0,len(positions),180):
            group = positions[start:start+180]
            data, args = batch([v[0] for v in group])
            source.write_bytes(data)
            result = subprocess.run([*CHECK,"map-page",source,"1",*map(str,args)],capture_output=True,timeout=60)
            if result.returncode:
                raise RuntimeError(result.stderr[:250])
            for (p,x,y,unit),line in zip(group,result.stdout.splitlines(),strict=True):
                obj = json.loads(line)
                actual = obj["Display"]
                if not actual or obj["System"]["Epsg"]!=p[0] or obj["DisplaySystem"]["Epsg"]!=p[1]:
                    raise ValueError(p,actual)
                diff = max(abs(x-actual["X"]),abs(y-actual["Y"]))
                if diff > (2e-6 if unit=="metres" else 2e-10):
                    raise ValueError(p,(x,y),actual,diff)
                counts[unit] += 1
                maximum[unit] = max(maximum[unit],diff)
    return dict(pyproj=pyproj.__version__,proj=pyproj.proj_version_str,crs=len(codes),points=len(positions),
                tested=counts,maxError=maximum)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path,required=True)
    file = cli.parse_args().out
    results = compare()
    file.write_text(json.dumps(results,indent=2)+"\n")
    print(results)
