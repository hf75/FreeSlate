"""Independent homogeneous camera and ray/triangle checks for 13.6.4-5."""
import argparse
import json
from pathlib import Path
import tempfile

import numpy as np
from PIL import Image

from test_artwork import art, model, run


def number(n):
    return f"{n:.8f}".encode()


def vector(values):
    return b"[" + b" ".join(number(n) for n in values) + b"]"


def test(folder, seed=97143):
    source = folder / "test.pdf"
    rng = np.random.default_rng(seed)
    rows = []
    size = 200
    cols, lines = np.meshgrid(np.arange(size), np.arange(160))
    pixels = np.array([(cols+.5)/2-50, 40-(lines+.5)/2]).T
    for i in range(32):
        basis = np.eye(4)
        # Camera matrices are invertible and intentionally include skew, a
        # reflection and unequal scale. The oracle operates on column vectors.
        basis[:3,:3] = np.linalg.qr(rng.normal(size=(3,3)))[0] @ np.array(
            [[1, .2, 0], [0, -1 if i%3 else .9, .1], [.25,0,.8]])
        basis[:3,3] = rng.uniform(-5,5,3)
        basis = np.round(basis,8)
        orthographic = i%2 == 0
        binding = ("W","H","Min","Max")[(i//2)%4]
        fov = int(rng.integers(30,151))
        factor = {"W":80,"Max":80,"H":50,"Min":50}[binding]
        mag = factor*(.125 if orthographic else .5 / np.tan(np.deg2rad(fov)/2))
        projection = b"/Subtype /O /OS .125 /OB /" if orthographic else b"/Subtype /P /FOV %d /PS /"%fov
        view = (b"/MS /M /C2W "+vector(basis.T[:,:3].flatten())+
                b" /P << /CS /XNF /N 1 /F 10 "+projection+binding.encode()+b" >>")
        world = np.round(rng.uniform(-15,15,(40,3)),8)
        h = np.column_stack((world,np.ones(len(world))))
        coords = np.linalg.solve(basis, h.T).T[:,:3]
        normalizer = 1. if orthographic else np.maximum(coords[:,2:3],1.)
        xy = coords[:,:2]*mag/normalizer
        visible = np.all(np.abs(xy)<=[40,25],axis=1) & (coords[:,2]>=1) & (coords[:,2]<=10)
        xy += [65,40]
        commands = ["point:"+":".join(f"{n:.8f}" for n in p) for p in world]
        # Independent ray casting. Solve for intersection in object space,
        # without polygon clipping or screen barycentric interpolation.
        corners = np.array([[-3,-2,.25],[0,4,8],[4,-2,11]])
        vertices = ((basis[:3,:3] @ corners.T).T + basis[:3,3]).astype('f')
        a,b,c = vertices.astype(float)
        cross = np.cross(b-a,c-a)
        rays = np.concatenate(((pixels-[5,-5])/mag,np.ones((*pixels.shape[:2],1))),axis=2)
        origin = np.zeros_like(rays)
        if orthographic:
            origin[:,:,:2] = rays[:,:,:2]
            rays[:,:,:2] = 0
        origin = origin @ basis[:3,:3].T + basis[:3,3]
        rays = rays @ basis[:3,:3].T
        z = ((a-origin) @ cross)/(rays @ cross)
        surface = origin + z[:,:,None]*rays
        uv = (surface-a) @ np.linalg.pinv(np.column_stack((b-a,c-a))).T
        inside = ((uv>=0).all(axis=2) & (uv.sum(axis=2)<=1) & (z>=1) & (z<=10) &
                  (np.abs(pixels-[5,-5]) <= [40,25]).all(axis=2))
        path = folder / f"{i}.png"
        result = run(source,art((view,),entries=b"/3DB [-35 -30 45 20]",
                     data=model([(b"item",vertices,[(0,1,2)],(1,0,0))]),modern=i%4<2),
                     "activate",f"raw:200x160:{path}",*commands)
        projected = [x['value'] for x in result['log'][-len(commands):]]
        error = np.abs(np.array([[v['X'],v['Y']] for v in projected])-xy)
        clips = sum(visible != [v['Visible'] for v in projected])
        with Image.open(path) as image:
            mask = (np.array(image.convert('RGB'))==[255,0,0]).all(axis=2)
        missing = np.count_nonzero(mask!=inside.T)
        rows.append(dict(case=i,ortho=orthographic,points=len(world),error=float(error.max()),
                         clipped_differences=int(clips),pixels=mask.size,coverage_differences=int(missing)))
    return rows


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument("out",type=Path)
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as temp:
        rows = test(Path(temp))
    args.out.write_text(json.dumps(rows,indent=2))
    print(sum(r['points'] for r in rows),"points",max(r['error'] for r in rows),"maximum error",
          sum(r['clipped_differences'] for r in rows),"clipping mismatches",
          sum(r['pixels'] for r in rows),"pixels",sum(r['coverage_differences'] for r in rows),"mask differences")
    if any(r['coverage_differences'] or r['clipped_differences'] or r['error']>1.e-7 for r in rows):
        raise SystemExit(1)
