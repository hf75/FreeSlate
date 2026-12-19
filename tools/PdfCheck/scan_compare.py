"""Independent exact-integer triangle / pixel oracle for the optional plate converter."""
import argparse
import json
import random

import test_scan_conversion as scan

UNIT = 16


def overlap(triangle,x,y):
    # Separating-axis test. The square axes and the normals of the triangle
    # suffice for convex polygons. All products use Python integers.
    square = [(x*UNIT,y*UNIT),((x+1)*UNIT,y*UNIT),((x+1)*UNIT,(y+1)*UNIT),(x*UNIT,(y+1)*UNIT)]
    axes = [(1,0),(0,1)]
    for (a,b),(c,d) in zip(triangle,triangle[1:]+triangle[:1]):
        axes.append((d-b,a-c))
    for nx,ny in axes:
        left = [nx*a+ny*b for a,b in square]
        right = [nx*a+ny*b for a,b in triangle]
        if max(left) <= min(right) or max(right) <= min(left):
            return False
    return True


def tile(rng,x,y):
    while True:
        t = [(x*UNIT+rng.randrange(12*UNIT+1),y*UNIT+rng.randrange(12*UNIT+1)) for _ in range(3)]
        (a,b),(c,d),(e,f) = t
        if (c-a)*(f-b) != (e-a)*(d-b):
            return t


def compare(count,seed):
    rng = random.Random(seed)
    hit = pixels = shapes = 0
    test = scan.TestScanConversion()
    test.setUp()
    try:
        for index in range(count):
            commands = []
            expected = set()
            sources = {}
            for x in range(0,120,12):
                for y in range(0,84,12):
                    t = tile(rng,x,y)
                    sources[x//12,y//12] = t
                    commands += [f"{a/UNIT} {b/UNIT} {op}" for (a,b),op in zip(t,"mll")]
                    commands.append("f*" if index%4 < 2 else "f")
                    expected.update((i,j) for i in range(x,x+12) for j in range(y,y+12) if overlap(t,i,j))
                    shapes += 1
            plate = test.scan(" ".join(commands).encode("ascii"),modern=bool(index%2))
            actual = scan.black(plate)
            if actual != expected:
                x,y = sorted(actual ^ expected)[0]
                raise ValueError((index,x,y,(x,y) in actual,sources.get((x//12,y//12))))
            test.pixels(plate,expected)
            hit += len(actual)
            pixels += plate.width*plate.height
    finally:
        test.doCleanups()
    return dict(seed=seed,pages=count,triangles=shapes,devicePixels=pixels,inkPixels=hit)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--count",type=int,default=32)
    parser.add_argument("--seed",type=int,default=1074)
    args = parser.parse_args()
    print(json.dumps(compare(args.count,args.seed)))
