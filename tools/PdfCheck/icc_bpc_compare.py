"""Independent ISO 18619 ramp using LittleCMS floating transforms and NumPy least squares."""
import argparse
import ctypes as c
import ctypes.util
import json
from pathlib import Path
import subprocess
import tempfile

import numpy as np
from icc_compare import CHECK, INTENTS


def functions():
    name = ctypes.util.find_library("lcms2")
    if not name:
        raise RuntimeError("LittleCMS 2 shared library required")
    lib = c.CDLL(name)
    ptr = c.c_void_p
    u32 = c.c_uint32

    def prepare(symbol, result, *args):
        f = getattr(lib,symbol)
        f.argtypes = args
        f.restype = result
        return f

    version = prepare("cmsGetEncodedCMMversion",u32)()
    read = prepare("cmsOpenProfileFromMem",ptr,ptr,u32)
    xyz = prepare("cmsCreateXYZProfile",ptr)
    create = prepare("cmsCreateTransform",ptr,ptr,u32,ptr,u32,u32,u32)
    run = prepare("cmsDoTransform",None,ptr,ptr,ptr,u32)
    delete = prepare("cmsDeleteTransform",None,ptr)
    close = prepare("cmsCloseProfile",c.c_int,ptr)

    # PT_RGB, PT_CMYK, PT_XYZ with samples stored as double.
    def transform(source, target, intent, samples):
        def setup(device):
            data, space = device
            handle = read(data,len(data)) if data else xyz()
            if not handle:
                raise RuntimeError("Cannot open reference profile")
            channels = 4 if space == 6 else 3
            return handle, (1<<22) | (space<<16) | (channels<<3), channels

        a, at, n = setup(source)
        try:
            b, bt, m = setup(target)
            try:
                link = create(a,at,b,bt,intent,0x100|0x4)  # disable optimisations and white fixup
                if not link:
                    raise RuntimeError("Cannot build reference transform")
                try:
                    src = np.ascontiguousarray(samples,dtype=np.float64).reshape(-1,n)
                    if source[1] == 6:
                        src = src*100
                    dst = np.empty((len(src),m), dtype=np.float64)
                    run(link,src.ctypes.data,dst.ctypes.data,len(dst))
                    return dst/100 if target[1] == 6 else dst
                finally:
                    delete(link)
            finally:
                close(b)
        finally:
            close(a)
    return version, transform


WHITE = np.array([.9642,1,.8249])
XYZ = (None,9)


def y_of_l(l):
    return np.where(l > 8,((l+16)/116)**3, l*(27/24389))


def l_of_y(y):
    return np.where(y>216/24389,116*np.cbrt(y)-16,y*24389/27)


def black(profile, intent, to_output, convert):
    if intent == 3:
        return 0.
    if profile[1] == 6:
        # Project the perfect absorber onto the locally printable ink limit.
        sample = convert(XYZ,profile,0,[0,0,0])
    else:
        sample = [[0,0,0],[1,1,1]]
    initial = min(50., min(l_of_y(convert(profile,XYZ,intent,sample)[:,1])))
    if not to_output or profile[1] == 4:
        return float(y_of_l(initial))
    x = np.linspace(0,100,256)
    into_device = convert(XYZ,profile,intent,y_of_l(x)[:,None]*WHITE)
    measured = convert(profile,XYZ,1,into_device)
    raw = l_of_y(measured[:,1])
    ramp = np.minimum.accumulate(raw[::-1])[::-1]
    span = ramp[-1]-ramp[0]
    if span <= 0:
        return 0.
    if intent == 1 and np.all(abs(x-ramp)[x>ramp[0]+span*.2] < 4):
        return float(y_of_l(initial))
    y = (ramp-ramp[0])/span
    lo,hi = (.1,.5) if intent == 1 else (.03,.25)
    take = (y >= lo) & (y < hi)
    if np.count_nonzero(take) < 3:
        return 0.
    polynomial = np.polynomial.Polynomial.fit(x[take],y[take],2).convert()
    roots = [r.real for r in polynomial.roots() if np.isreal(r) and polynomial.deriv()(r.real) > 0]
    return float(y_of_l(np.clip(roots[0],0,50))) if roots else 0.


def compare(rgb,cmyk):
    engine, transform = functions()
    r,p = (rgb.read_bytes(),4),(cmyk.read_bytes(),6)
    cases = []
    rng = np.random.default_rng(413)
    for a,b,source,target in ((r,p,rgb,cmyk),(p,r,cmyk,rgb)):
        n = 3 if a[1] == 4 else 4
        samples = rng.integers(0,256,(4096,n))/255
        for index,intent in enumerate(INTENTS[:-1]):
            first = black(a,index,False,transform)
            last = black(b,index,True,transform)
            values = transform(a,XYZ,index,samples)
            scaled = WHITE + (values-WHITE)*((1-last)/(1-first))
            expected = np.clip(transform(XYZ,b,index,scaled),0,1)
            with tempfile.TemporaryDirectory() as folder:
                inp = Path(folder)/"samples.json"
                inp.write_text(json.dumps(samples.reshape(-1).tolist()),encoding="utf-8")
                proc = subprocess.run([*CHECK,"icc",source,target,inp,intent,"true"],
                                       capture_output=True,timeout=45,check=True)
            actual = np.array(json.loads(proc.stdout)["Samples"]).reshape(expected.shape)
            errors = abs(np.rint(255*actual)-np.rint(255*expected))
            tolerance = 3
            cases.append(dict(start=source.name,end=target.name,samples=actual.size,intent=intent,
                              sourceBlackY=first,destinationBlackY=last,tolerance=tolerance,
                              maximum=int(errors.max()),mean=float(errors.mean()),
                              outside=int(np.count_nonzero(errors>tolerance))))
    return dict(littlecms=engine,numpy=np.__version__,cases=cases)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--rgb",type=Path,required=True)
    cli.add_argument("--cmyk",type=Path,required=True)
    cli.add_argument("--out",type=Path,required=True)
    args = cli.parse_args()
    report = compare(args.rgb,args.cmyk)
    args.out.write_text(json.dumps(report,indent=2)+"\n", encoding="utf-8")
    print(sum(r["samples"] for r in report["cases"]),"samples,",
          sum(r["outside"] for r in report["cases"]),"outside tolerance,",
          max(r["maximum"] for r in report["cases"]),"maximum")
    raise SystemExit(int(any(r["outside"] for r in report["cases"])))
