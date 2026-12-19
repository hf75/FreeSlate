"""Compare decoded geometry with source IDTF, independently of U3D arithmetic coding.

Use the pairs in Korijn/u3d Samples/TestScenes. Prefix names with scene-.
CTAN media9 dice and malte optionally add base mesh smoke cases without IDTF.
"""
import argparse
from collections import Counter
import json
from pathlib import Path
import re
import subprocess

import numpy as np
from scipy.spatial import cKDTree

import test_pdf as core


def objects(text, pattern):
    for entry in re.finditer(pattern+r'\s*\{', text):
        pos, depth = entry.end(), 1
        for match in re.finditer(r'[{}]', text[pos:]):
            depth += 1 if match.group() == '{' else -1
            if depth == 0:
                yield text[pos:pos+match.start()]
                break
        else:
            raise ValueError("unclosed IDTF object")


def field(data, key):
    return re.search(r'\b'+key+r'\s+"([^"]*)"', data).group(1).replace('\\\\', '\\')


def parse(text):
    resources = {}
    for contents in objects(text, r'\bRESOURCE_LIST\s+"MODEL"'):
        for item in objects(contents, r'\bRESOURCE\s+\d+'):
            name = field(item, 'RESOURCE_NAME')
            positions = next(objects(item, 'MODEL_POSITION_LIST'))
            data = np.fromstring(positions, sep=' ').reshape(-1, 3)
            for tag, n in [('MESH_FACE', 3), ('LINE', 2), ('POINT', 1)]:
                raw = next(objects(item, tag+'_POSITION_LIST'), None)
                if raw:
                    ids = np.fromstring(raw, sep=' ', dtype=int).reshape(-1, n)
                    resources[name] = data[ids]
    return {field(node, 'NODE_NAME'): resources[field(node, 'RESOURCE_NAME')]
            for node in objects(text, r'\bNODE\s+"MODEL"') if field(node, 'RESOURCE_NAME') in resources}


def triples(values):
    return np.array([[v['X'], v['Y'], v['Z']] for v in values])


def canonical(face):
    if len(face) == 1:
        return face
    if len(face) == 2:
        return tuple(sorted(face))
    # Preserve triangle winding while allowing rotation of the starting vertex.
    return min(face, face[1:]+face[:1], face[2:]+face[:2])


def compare(ref, part):
    n = ref.shape[1]
    expected, ids = np.unique(ref.reshape(-1, 3), axis=0, return_inverse=True)
    tree = cKDTree(expected)
    def topology(index):
        return Counter(canonical(tuple(f)) for f in index.reshape(-1, n))
    wanted = topology(ids)
    decoded = Counter()
    distance = 0
    for mesh in part['Meshes']:
        if mesh['Stride'] != n:
            raise ValueError("unexpected primitive")
        d, which = tree.query(triples(mesh['Positions']))
        distance = max(distance, float(max(d)))
        decoded.update(topology(which[np.array(mesh['Indices'])]))
    span = float(np.linalg.norm(np.ptp(expected, axis=0)))
    # The reference encoder may remove degenerate triangles. Account for
    # these separately only if each omitted face has exactly zero area.
    omitted = wanted-decoded
    zero = 0
    if n == 3:
        for tri, count in list(omitted.items()):
            a, b, c = expected[list(tri)]
            if not np.any(np.cross(b-a, c-a)):
                zero += count
                del omitted[tri]
    return dict(name=part['Name'], stride=n, items=len(ref), zero_area=zero, missing=omitted.total(),
                extra=(decoded-wanted).total(), distance=distance, relative=distance/max(span, 1.e-10))


def audit(path):
    p = subprocess.run([*core.CHECK, 'model-data', str(path)],
                       stdout=subprocess.PIPE, check=False, timeout=120)
    row = json.loads(p.stdout)
    if p.returncode:
        return row
    model = row.pop('data')
    source = path.with_suffix('.idtf')
    if source.is_file():
        refs = parse(source.read_text('utf-8-sig', errors='replace'))
        row['parts'] = [compare(refs[part['Name']], part) for part in model['Parts']
                        if part['Meshes'] and part['Name'] in refs]
        row['omitted'] = sorted(set(refs)-{match['name'] for match in row['parts']})
        row['unmatched'] = [part['Name'] for part in model['Parts'] if part['Meshes'] and part['Name'] not in refs]
    return row


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('directory', type=Path)
    ap.add_argument('output', type=Path)
    args = ap.parse_args()
    rows = []
    for path in sorted(args.directory.glob("scene-*.u3d")):
        try:
            rows.append(audit(path))
        except Exception as e:
            rows.append(dict(file=str(path), error=str(e)))
    args.output.write_text(json.dumps(rows, indent=2), encoding='utf-8')
    parts = [piece for row in rows for piece in row.get('parts', [])]
    problems = [r for r in rows if any(r.get(k) for k in ('error', 'unmatched', 'omitted'))
                or any(c['extra'] or c['missing'] or c['relative'] > 1e-4 for c in r.get('parts', []))]
    print(len(rows), 'files,', len(parts), 'objects,', sum(p['items'] for p in parts), 'primitives,',
          len(problems), 'mismatches')
    if not parts or problems:
        raise SystemExit(1)
