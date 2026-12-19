"""Compare synthetic DeviceCMYK overprint plates against two independent RIPs.

Pass the path to the Ghostscript command-line binary. The generated inputs
contain only local, passive vector art. Requires Pillow and PyMuPDF.
"""
import argparse
import json
from pathlib import Path
import subprocess
import tempfile

from PIL import Image
from plate_compare import reference
from test_colour_plates import overprint
from test_plates import PROCESS, TestPlateRendering


def ghostscript(exe, data):
    with tempfile.TemporaryDirectory() as work:
        source = Path(work)/"in.pdf"
        output = Path(work)/"out.tif"
        source.write_bytes(data)
        subprocess.run([exe, "-dSAFER", "-dBATCH", "-dNOPAUSE", "-q", "-sDEVICE=tiff32nc",
                        "-r72", "-sOutputFile="+str(output), str(source)], check=True, timeout=30)
        with Image.open(output) as image:
            if image.mode != "CMYK" or image.size != (120,90):
                raise ValueError((image.mode,image.size))
            return {name: image.getchannel(i).tobytes() for i,name in enumerate(PROCESS)}


def arithmetic():
    # Use the known colour ramp, in ink units, independently of any rasterizer.
    rows = {name: bytearray(120*90) for name in PROCESS}
    for x in range(120):
        magenta = (x+.5)/120
        for ink,b,s in zip(PROCESS,(0,magenta,1-magenta,0),(.5,0,.5,0)):
            for i in range(8):
                selected = b if i&2 and s==0 else s
                top = b*selected if i&1 else selected
                expected = (b+top)/2 if i&4 else top
                for y in range(80-10*i,90-10*i):
                    rows[ink][120*y+x] = round(255*expected)
    return rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("gs", type=Path)
    opt = parser.parse_args()
    case = TestPlateRendering()
    case.setUp()
    totals = []
    try:
        for version in ("1.7","2.0"):
            data = overprint().replace(b"%PDF-1.7",b"%PDF-"+version.encode())
            readings = {name:case.plate(data,name).tobytes() for name in PROCESS}
            truth = arithmetic()
            by_rip = {"Arithmetic":truth, "Ghostscript":ghostscript(opt.gs.resolve(),data),
                      "MuPDF":reference(data,1)}
            # Each channel must agree with the analytic value within one level
            # and with at least one of the two RIPs within three levels.
            best = [[255]*(120*90) for _ in PROCESS]
            for engine, images in by_rip.items():
                samples = above = maximum = count = 0
                outliers = []
                for i in range(8):
                    # Ignore the two boundary rows. These can be affected by
                    # the implementation's path scan conversion and coverage.
                    for y in range(81-10*i,89-10*i):
                        for k,ink in enumerate(PROCESS):
                            for q in range(y*120,(y+1)*120):
                                error = abs(255-readings[ink][q]-images[ink][q])
                                if engine != "Arithmetic":
                                    best[k][q] = min(best[k][q],error)
                                if error>3 and len(outliers)<8:
                                    outliers.append(dict(x=q%120,y=y,ink=ink,reference=images[ink][q],
                                                         target=truth[ink][q],actual=255-readings[ink][q]))
                                maximum = max(error,maximum)
                                above += error>3
                                count += error>1
                                samples += 1
                totals.append(dict(version=version,engine=engine,samples=samples,
                                   maximum=maximum,above_one=count,above_three=above,outliers=outliers))
            for report in totals[-3:]:
                report["without_external_match"] = sum(row[120*y+x]>3 for row in best
                    for y in range(10,90) if 1<=y%10<=8 for x in range(120))
    finally:
        case.doCleanups()
    print(json.dumps(totals,indent=2))
    if any(v["without_external_match"] or v["samples"] != 30720
           or (v["engine"]=="Arithmetic" and v["above_one"]) for v in totals):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
