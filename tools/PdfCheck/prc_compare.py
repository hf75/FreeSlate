"""Cross-check raw PRC display geometry using two standalone nanoPRC exports.

Run only against the pinned, trusted input set described in pdf-media-results.
The optional CAD path compares unlike parameter grids for these fixtures.
The reference executable reads each sample as an independent process.
"""
from pathlib import Path
import numpy as np
import json
import subprocess
import os
import argparse
import struct
import tempfile

from scipy.interpolate import CubicSpline

def vector(row):
    return [row['X'], row['Y'], row['Z']]


def ours(part):
    points, normals, textures = [], [], []
    for mesh in part['Meshes']:
        if mesh['Stride'] != 3:
            continue
        ii = mesh['Indices']
        points.extend(vector(mesh['Positions'][i]) for i in ii)
        normals.extend(vector(mesh['Normals'][i]) for i in ii)
        if mesh['TexCoords']:
            textures.extend(vector(mesh['TexCoords'][i])[:2] for i in ii)
    return (np.asarray(points).reshape(-1, 3, 3), np.asarray(normals).reshape(-1, 3, 3),
            np.asarray(textures).reshape(-1, 3, 2))


def reference(part):
    points, normals, textures = [], [], []
    for section in [part] if 'primitives' in part else part['faces']:
        v = section['vertices']
        for primitive in section['primitives']:
            if primitive['type'] != 'triangles':
                continue
            for i in primitive['indices']:
                points.append(v[i]['position'])
                normals.append(v[i].get('normal', [0, 0, 0]))
                if 'uv' in v[i]:
                    textures.append(v[i]['uv'])
    return (np.asarray(points).reshape(-1, 3, 3), np.asarray(normals).reshape(-1, 3, 3),
            np.asarray(textures).reshape(-1, 3, 2))



def world_actual(part, world):
    basis = part["Local"]
    local = np.eye(4)
    for i, key in enumerate(("X","Y","Z","Origin")):
        local[i, :3] = vector(basis[key])
    return local if part["Parent"] is None else local@world[part["Parent"]]


def placements(node, result, parent):
    m = node.get("transform", {}).get("matrix")
    world = parent if m is None else np.reshape(m, (4,4))@parent
    part = node.get("part", {})
    for item in part.get("rep_items", [part]):
        if item.get("tess_index") is not None:
            result[item["tess_index"]] = world
    for child in node.get("children", []):
        placements(child, result, world)


def compare(source, ref):
    frames = {}
    placements(ref["model_tree"], frames, np.eye(4))
    actual, world = [], []
    for part in source["data"]["Parts"]:
        world.append(world_actual(part, world))
        # nanoPRC exposes the product transform, not the representation
        # item's local coordinate system. Compare the parent of the mesh.
        parent = world[part["Parent"]] if part["Parent"] is not None else np.eye(4)
        actual.append((*ours(part), parent))
    expected = [(*reference(part), frames.get(part["tess_index"]))
                for part in ref["tessellations"] if part["type"] != "3D_Wire"]
    count = errors = diff = uv_diff = textured = unexported = 0
    worst = 0.
    checked = missing = 0
    max_transform = 0.
    for p, n, u, parent in actual:
        if len(p) == 0:
            continue
        options = [i for i, e in enumerate(expected) if len(e[0]) == len(p)]
        if not options:
            raise ValueError(f"No matching reference for {len(p)} triangles")
        def distance(i):
            q, _, _, matrix = expected[i]
            return (np.abs(p.mean(axis=1)-q.mean(axis=1)).sum(),
                    np.max(np.abs(parent-matrix)) if matrix is not None else np.inf)
        idx = min(options, key=distance)
        q, m, v, matrix = expected.pop(idx)
        if matrix is not None:
            checked += 1
            max_transform = max(max_transform, float(np.max(np.abs(parent-matrix))))
        else:
            missing += 1
        scale = np.maximum(1, np.max(np.abs(q)))
        # Allow a different starting corner. Never mirror the winding.
        offsets = np.array([np.max(abs(np.roll(p, i, 1)-q), axis=(1, 2)) for i in range(3)])
        permutation = offsets.argmin(axis=0)
        err = offsets.min(axis=0)/scale
        worst = max(worst, float(np.max(err)))
        errors += int(np.sum(err > 1e-6))
        count += len(p)
        key = np.arange(len(p))[:, None], (np.arange(3)[None, :]-permutation[:, None]) % 3
        diff += int(np.sum(np.max(abs(n[key]-m), axis=(1, 2)) > 1e-4))
        if not len(v) and len(u):
            # Some untextured materials carry UVs unused at display time.
            unexported += len(u)
            continue
        if v.shape != u.shape or len(u) not in (0, len(p)):
            raise ValueError(f"Different or partial UV counts {len(v)}, {len(u)}, {len(p)}")
        if len(u):
            textured += len(u)
            u[:, :, 1] = 1-u[:, :, 1]
            uv_diff += int(np.sum(np.max(abs(u[key]-v), axis=(1, 2)) > 1e-4))
    if any(len(q) for q, *_ in expected):
        raise ValueError("Reference triangles missing in decoded results")
    return dict(triangles=count, max_relative_error=worst, mismatches=errors,
                normal_differences=diff, transforms=checked, unexported_transforms=missing,
                max_transform_error=max_transform, textured=textured, uv_differences=uv_diff, unexported_uv=unexported)


def mesh_grids(f):
    p = subprocess.run(["dotnet", os.environ['PDFCHECK_DLL'], "model-grids", f],
                       capture_output=True, check=True, timeout=60)
    data = p.stdout
    i = 0
    while i < len(data):
        k, count = struct.unpack_from("<ii", data, i)
        i += 8
        pts = np.frombuffer(data, "<f8", count=count*3, offset=i).reshape(-1, 3)
        i += 24*count
        yield k, pts



def sampled_patch(points, width, count):
    """Match parameter locations without relying on matching mesh resolution."""
    side = {4: 2, 484: 22, 465: 15, 130: 65, 2145: 65}.get(len(points), 25)
    grid = points.reshape(-1, side, 3)
    height = count//width
    if len(points) in (4, 484):
        # Polynomial patch. Recover coordinates of the polynomial using
        # all samples of the display grid, then evaluate the reference grid.
        def interp(size, n):
            degree = 2 if size == 2 else 4
            design = np.vander(np.linspace(0, 1, size), degree)
            return np.vander(np.linspace(0, 1, n), degree)@np.linalg.pinv(design)
        return np.einsum("ik,klt,jl->ijt", interp(len(grid), height), grid,
                         interp(side, width)).reshape(-1, 3)
    if len(points) == 465:
        # Rational patch. Select corresponding parameters exactly.
        return grid[::2, ::2].reshape(-1, 3)
    # Cylinders, spheres and swept circles have a periodic dimension.
    # FreeSlate includes the seam. The reference mesh wraps its indices.
    u = np.arange(width)*2*np.pi/width
    v = np.linspace(0, 1, height)
    axis = np.linspace(0, 1, len(grid))
    along = CubicSpline(axis, grid, axis=0)(v)
    constant = (along[:, 0]+along[:, side//2])/2
    x = along[:, 0]-constant
    y = along[:, side//4]-constant
    result = constant[:, None, :]+np.cos(u)[:, None]*x[:, None, :]+np.sin(u)[:, None]*y[:, None, :]
    return result.reshape(-1, 3)


def compare_cad(f, data):
    faces = [face for it in data['exact_geometry'] for s in it['shells'] for face in s['faces']]
    actual = list(mesh_grids(f))
    ref_count = len(faces)
    if len(actual) != ref_count:
        raise ValueError(f"{f}: CAD face count {len(actual)} != {ref_count}")
    stats = {}
    for stride in (2, 3):
        targets = [face for face in faces if face["is_wire"] == (stride == 2)]
        if not targets:
            continue
        meshes = [a for k, a in actual if k == stride]
        if len(targets) != len(meshes):
            raise ValueError("Wrong number of curves or surfaces")
        ends = np.array([a[0] for a in meshes])
        error = 0.
        samples = 0
        for face in targets:
            q = np.array([v['position'] for v in face['vertices']])
            distance = np.linalg.norm(ends-q[0], axis=1)
            possible = np.flatnonzero(distance <= distance.min()+1e-4)
            best = float('inf')
            selected = -1
            if stride == 2:
                q = q[[0, -1]]
            for i in possible:
                p = meshes[i]
                if stride == 2:
                    sampled = p[[0, -1]]
                else:
                    width = face["primitives"][0]['indices'][2]
                    if (len(q) in (64, 128)) != (len(p) in (4, 465, 484)):
                        continue
                    if len(p) == 465 and (width != 8 or len(q) != 128):
                        continue
                    sampled = sampled_patch(p, width, len(q))
                mismatch = float(np.max(np.abs(sampled-q)))
                if mismatch < best:
                    selected = i
                    best = mismatch
            if selected == -1:
                raise ValueError("Could not match CAD patch")
            ends[selected] = np.inf
            samples += len(q)
            error = max(error, best)
        stats["curves" if stride == 2 else "surfaces"] = dict(items=len(meshes), samples=samples, max_error=error)
    return stats


def export(tool, file, temp):
    output = Path(temp)/(file.stem+"-"+tool.parents[2].name+".json")
    subprocess.run([tool, file, output], capture_output=True, check=True, timeout=60)
    return json.loads(output.read_text(encoding="utf-8", errors="replace"))


def check(f, args, temp):
    ref = export(args.exporter, f, temp)
    output = subprocess.run(["dotnet", os.environ["PDFCHECK_DLL"], "model-data" if ref["tessellations"] else "model-prc", f],
                            capture_output=True, timeout=60)
    actual = json.loads(output.stdout)
    if ref["tessellations"]:
        if output.returncode:
            raise ValueError(actual.get("error", "Tessellation read failed"))
        return compare(actual, ref)
    if output.returncode == 0:
        raise ValueError("Unexpected display meshes")
    exact = export(args.cad, f, temp)
    if exact.get("exact_geometry"):
        return compare_cad(f, exact)
    if f.stem != "sample-0" or "No renderable" not in actual.get("error", ""):
        raise ValueError("Unexpected empty geometry")
    return dict(empty=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("sources", "exporter", "cad", "output"):
        parser.add_argument(name, type=Path)
    args = parser.parse_args()
    rows = {}
    failed = []
    for f in sorted(args.sources.glob("*.prc")):
        try:
            with tempfile.TemporaryDirectory() as temp:
                row = check(f, args, temp)
            if (row.get("max_transform_error", 0) > 1e-4 or row.get("mismatches") or row.get("uv_differences") or
                    row.get("surfaces", {}).get("max_error", 0) > 3e-4 or
                    row.get("curves", {}).get("max_error", 0) > 2e-5):
                failed.append(f.stem)
        except (ValueError, KeyError, OSError, subprocess.SubprocessError) as e:
            row = dict(error=str(e))
            failed.append(f.stem)
        rows[f.stem] = row
    args.output.write_text(json.dumps(rows, indent=2, allow_nan=False)+"\n", encoding="utf-8")
    print(len(rows), "files,", len(failed), "failed", failed)
    print({k: sum(row.get(k, 0) for row in rows.values())
           for k in ("triangles", "normal_differences", "textured", "unexported_uv", "uv_differences", "mismatches",
                     "transforms", "unexported_transforms")})
    print("Maximum relative error", max(row.get("max_relative_error", 0) for row in rows.values()))
    print("Maximum transform error", max(row.get("max_transform_error", 0) for row in rows.values()))
    for feature in ("surfaces", "curves"):
        values = [row[feature] for row in rows.values() if feature in row]
        print(feature, sum(r["items"] for r in values), sum(r["samples"] for r in values),
              max((r["max_error"] for r in values), default=0))
    return int(bool(failed) or len(rows) != 44)


if __name__ == "__main__":
    raise SystemExit(main())
