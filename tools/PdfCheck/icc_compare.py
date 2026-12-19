"""Independent LittleCMS comparison using local RGB and CMYK device profiles."""
import argparse
import hashlib
import io
import json
import random
from pathlib import Path
import subprocess
import tempfile
from PIL import Image, ImageCms as cms

from test_pdf import CHECK

INTENTS = ("Perceptual", "RelativeColorimetric", "Saturation", "AbsoluteColorimetric")


def compare(rgb, cmyk, *, bpc=False):
    profiles = {"system":(rgb.read_bytes(),"RGB"), "press":(cmyk.read_bytes(),"CMYK"),
                "srgb":(cms.ImageCmsProfile(cms.createProfile("sRGB")).tobytes(),"RGB")}
    digest = {name:hashlib.sha256(data).hexdigest() for name,(data,_) in profiles.items()}
    cases = []
    with tempfile.TemporaryDirectory() as work:
        path = Path(work)
        for name,(data,_) in profiles.items():
            (path/f"{name}.icc").write_bytes(data)
        for start,end in (("srgb","system"),("system","srgb"),("system","press"),
                          ("press","system"),("srgb","press"),("press","srgb")):
            source,imode = profiles[start]
            target,omode = profiles[end]
            size = 4096
            generator = random.Random(9711)
            raw = b"\0"*len(imode)+b"\xff"*len(imode)+generator.randbytes((size-2)*len(imode))
            data = Image.frombytes(imode,(size,1),raw)
            samples = path/"samples.json"
            samples.write_text(json.dumps([v/255 for v in raw]),encoding="utf-8")
            for index, intent in enumerate(INTENTS):
                flags = cms.Flags.NOOPTIMIZE | cms.Flags.NOWHITEONWHITEFIXUP
                if bpc:
                    flags |= cms.Flags.BLACKPOINTCOMPENSATION
                reference = cms.profileToProfile(data,io.BytesIO(source),io.BytesIO(target),
                                                 renderingIntent=index,outputMode=omode,flags=flags).tobytes()
                proc = subprocess.run([*CHECK,"icc",path/f"{start}.icc",path/f"{end}.icc",samples,
                                       intent,str(bpc)],capture_output=True,timeout=45)
                if proc.returncode:
                    raise RuntimeError(start,end,intent,proc.stderr)
                result = json.loads(proc.stdout)
                actual = bytes(round(s*255) for s in result["Samples"])
                assert len(actual) == len(reference)
                errors = [abs(a-b) for a,b in zip(actual,reference)]
                i = errors.index(max(errors))
                k = i//len(omode)
                tolerance = 3
                cases.append(dict(start=start,end=end,intent=intent,bpc=bpc,pixels=size,samples=len(errors),
                                  mean=sum(errors)/len(errors),maximum=errors[i],outside=sum(v>tolerance for v in errors),
                                  tolerance=tolerance,extreme=[list(raw[k*len(imode):(k+1)*len(imode)]),
                                  list(actual[k*len(omode):(k+1)*len(omode)]),
                                  list(reference[k*len(omode):(k+1)*len(omode)])]))
    return dict(littlecms=cms.core.littlecms_version,sha256=digest,cases=cases)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--rgb",type=Path,required=True)
    cli.add_argument("--cmyk",type=Path,required=True)
    cli.add_argument("--out",type=Path,required=True)
    cli.add_argument("--bpc",action="store_true")
    args = cli.parse_args()
    report = compare(args.rgb,args.cmyk,bpc=args.bpc)
    args.out.write_text(json.dumps(report,indent=2)+"\n", encoding="utf-8")
    failures = [r for r in report["cases"] if r["outside"]]
    print(len(report["cases"]),"transforms,",sum(r["samples"] for r in report["cases"]),"samples,",
          len(failures),"outside tolerance",max(r["maximum"] for r in report["cases"]),"maximum")
    raise SystemExit(int(bool(failures)))
