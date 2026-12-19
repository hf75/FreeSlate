"""PDF 2.0 13.6. Original small PRC models with known coordinates."""
import base64
import json
import math
import struct
import subprocess
import unittest
import zlib

from PIL import Image

import test_pdf as core
from test_artwork import art, run, words, real, CAM


def octets(data):
    return "".join(format(x, "08b") for x in data)


def uint(value):
    assert 0 <= value <= 0xffffffff
    result = ""
    while value:
        result += "1"+format(value & 255, "08b")
        value >>= 8
    return result+"0"


def ints(*values):
    return uint(len(values))+"".join(map(uint, values))


def bytes_of(bits):
    bits += "0"*(-len(bits) % 8)
    return bytes(int(bits[i:i+8], 2) for i in range(0, len(bits), 8))


def numbers(*values):
    prefix = {0: "01", 1: "0000", .5: "11101110111", math.tau: "101011010", 180: "111010111"}
    return "".join(prefix[abs(x)]+("" if not x else str(int(x < 0))) for x in values)


def label(name=None, ids=False, graphic=False, style=None, flags=1):
    raw = name.encode("utf-8") if name else b""
    text = "1" if name is None else "01"+uint(len(raw))+octets(raw)
    key = {"Körper":0x1234, "root":1, "copy":2, "group":3}.get(name,0)
    attr = "0"+text+("00"+uint(key) if ids else "")
    if graphic:
        attr += "1" if style is None else "00"+uint(style)+octets(struct.pack("<H", flags))
    return attr


def entity(kind):
    return uint(kind)+label()


def base(kind, name, style=None, flags=1):
    return uint(kind)+label(name, True, True, style, flags)


def scene_style(texture=False):
    data = "0"+entity(303)+"0"+numbers(0, 0)+"00"
    data += uint(2)+numbers(1, 0, 0, 0, 1, 0)
    if texture:
        data += uint(1)+entity(703)+uint(3)+uint(1)+uint(2)+uint(1)
        data += uint(1)+uint(712)+label(None, True)+uint(1)+octets([2])
        data += "0000"+uint(2)+"00"+octets([0])+uint(1)+uint(2)
        data += "0" if texture is True else "1"+uint(713)+texture
        data += uint(1)+uint(711)+label(None, True)+"0"+uint(1)+"00"
    else:
        data += "000"
    data += "0"+uint(2)
    for k in (1, 4):
        data += uint(701)+label(None, True)+numbers(1)+"00"
        data += str(int(texture and k == 1))+uint(k)+"0000"
    return data+"000"


def group(index=1, geometry=False, children=(), hidden=False, prototype=0, linked=False, inherited=False):
    data = entity(304)+uint(1)+base(311, "group", 1)+numbers(-1,-1,0,1,1,1)
    data += uint(1)+base(232 if geometry else 237, "Körper", 1, 0 if hidden else 1)
    data += "00"+"1"+uint(1)+uint(1)+"0" if geometry else "0"+uint(index)+"0"
    count = 2 if children or inherited else 1
    data += "0"+"0"*6+uint(count)
    for i in range(count):
        data += base(310, "copy" if i else "root", 0)
        data += uint(0 if linked or prototype and not i else 1)
        data += uint(prototype)+"1" if prototype and not i else "0"
        data += uint(1)+"0"+uint(32)+"000" if linked else "0"
        data += (ints(*children) if i == 0 else "0")+octets([0])+"1"+numbers(1)+octets([0])+"0"
        data += "1"+uint(206)+octets([1])+numbers(1,0,0) if i or inherited else "0"
        data += "0"*10
    return data


def container(*geometries, tree=None, texture=False, body=None, enabled=True, images=None):
    if tree is None:
        tree = group(geometry=bool(body))
    if images is None:
        images = [bytes([255,0,128,255,0,0,255,120])] if texture else []
    header = b"PRC"+words(8137, 8137)+words(1,0,0,0)+bytes(16)
    preamble = header+words(len(images))+b"".join(words(len(d))+d for d in images)
    shapes = entity(305)+uint(len(geometries))+"".join(geometries)+"0"
    model = "0"+entity(301)+"1"+numbers(1)+uint(1)+uint(1)+"000"+uint(1)+str(int(enabled))+"00"
    parsed = [scene_style(texture), tree, shapes, body or entity(306)+"00", entity(307)+"00", model]
    sections = [preamble]+[zlib.compress(bytes_of(bits)) for bits in parsed]
    offsets = [107]
    for data in sections:
        offsets.append(offsets[-1]+len(data))
    directory = words(1, 1,0,0,0, 0, 6, *offsets, 0)
    return header+directory+b"".join(sections)


def face(mask=2, sizes=(1,), indices=(0,0,0,3,0,6), recalc=None, flags="", paint=(), uv=()):
    points = numbers(-1,-1,1, 0,1,1, 1,-1,1, 0,0,0)
    data = uint(172)+"1"+uint(12)+points+"00"
    data += "0"+uint(3)+numbers(0,0,-1) if recalc is None else "1"+octets([0])+numbers(recalc)+"0"
    data += "0"+ints(*indices)+uint(1)+uint(174)+ints(*paint)+"00"
    data += uint(mask)+"0"+ints(*sizes)+uint(int(bool(uv)))+(("1"+flags) if flags else "0")
    data += "0" if paint else ""
    return data+uint(len(uv))+numbers(*uv)


def wire(closed=True, colors=True):
    points = numbers(0,0,0, 1,0,0, 1,1,0)
    bits = uint(175)+"1"+uint(9)+points+ints(3+(int(closed)<<28), 0, 3, 6)
    return bits+("1110"+octets([255,0,0,255])+"1"+"0"+octets([0,255,0,100]) if colors else "0")


def compressed(stored=False, broken=False):
    def array(a, short=False):
        return "0"+uint(len(a))+octets(struct.pack("<"+("H" if short else "B")*len(a), *a))

    delta = [0,0,0, 2,0,0, 0,1,0]
    widths = [v.bit_length()+1 for v in delta]
    bits = uint(173)+"11"+numbers(1)+octets(real(-1,0,1))
    bits += array(widths)+"".join(format(v, f"0{n}b") for n,v in zip(widths, delta))
    bits += array([0])+array([1])+"0"
    bits += uint(3)+("001" if broken else "000")+"0"
    if stored:
        bits += "0"+octets([8])+uint(4)+"0100"+array([0,255], True)+"1"
    else:
        bits += "10"+numbers(0)+octets([0])
    bits += "00"+array([2], True)+"10"
    return bits


def compressed_repeat(*, packed=False, uv=False):
    """Two independent triangles sharing three indices or 96 distinct UVs."""
    def array(a):
        return "0"+uint(len(a))+octets(a)
    n = 32 if uv else 2
    delta = [0,0,0, 2,0,0, 0,1,0]*(n if uv else 1)
    widths = [v.bit_length()+1 for v in delta]
    bits = uint(173)+"11"+numbers(1)+octets(real(-1,0,1))
    bits += array(widths)+"".join(format(v,f"0{w}b") for v,w in zip(delta,widths))
    bits += array([0]*n)+array([1]+[0]*(n-1))+"0"*n
    bits += uint(n*3)
    if uv:
        bits += "0"*(n*3)+"0"
    else:
        bits += "000111"
        if packed:
            fields = [(2,7),(1,8),(0,6),(1,1),(0,1),(1,6),(1,1),(1,1),(3,32),(3,3)]
            count = sum(w for _,w in fields)
            value = used = 0
            for field,width in fields:
                value |= field<<used
                used += width
            bits += uint((count+31)//32)+octets(value.to_bytes(4*((count+31)//32),"little"))+uint(count%32)
        else:
            bits += uint(3)+octets([1,1,0])
        bits += "0"+"01"+"01"
    bits += "1"+"1"*n+numbers(0)+octets([0])+"00"+"00"
    if uv:
        bits += "0"+uint(4)+octets(bytes(16))+"00"+numbers(1)+uint(192)
        bits += octets(real(*([0,0,1,0,1,1]*32)))+"1"
    else:
        bits += "1"
    return bits+"0"


def compressed_seam():
    """Three triangles share vertex zero at a texture seam."""
    def array(a):
        return "0"+uint(len(a))+octets(a)
    direction = [2,0,0, 0,1,0]
    delta = [0,0,0]+direction*3
    widths = [v.bit_length()+1 for v in delta]
    bits = uint(173)+"11"+numbers(1)+octets(real(-1,0,1))
    bits += array(widths)+"".join(format(v,f"0{w}b") for v,w in zip(delta,widths))
    bits += array([0]*3)+array([1,0,0])+"000"
    bits += uint(9)+"000100100"+uint(2)+octets([1,0])+"00"
    bits += "1111"+numbers(0)+octets([0])+"00"+"00"
    bits += "0"+uint(1)+octets([64,0,0,0])+uint(9)
    bits += uint(1)+"000010"+numbers(1)+uint(16)
    return bits+octets(real(.25,0, 1,0, 1,1, .75,0, 1,0, 1,1, 1,0, 1,1))+"10"


def sphere():
    def pointer(kind):
        return "0"+uint(kind)+"0"

    bits = entity(306)+uint(1)+entity(141)+octets([0])+numbers(0,0)+"00"
    bits += uint(1)+uint(154)+"0"+octets([0])
    bits += uint(1)+pointer(151)+uint(1)+pointer(150)+"1"+uint(1)+pointer(149)
    bits += pointer(88)+"000"+numbers(0,-1,math.tau,1, 1,1,0,0, 1)
    return bits+"0000"+octets([1])+"000"


def vector(item):
    return [item[k] for k in ("X", "Y", "Z")]


class TestPrc(unittest.TestCase):
    setUp = core.TestImport.setUp

    def read(self, raw, error=None):
        file = self.out/"mesh.prc"
        file.write_bytes(raw)
        proc = subprocess.run([*core.CHECK, "model-data", file], capture_output=True, timeout=20)
        result = json.loads(proc.stdout)
        if error is not None:
            self.assertEqual(proc.returncode, 1)
            self.assertIn(error, result["error"])
        else:
            self.assertEqual(proc.returncode, 0, result.get("error"))
            self.assertEqual(result["Warnings"], [])
        return result

    def mesh(self, raw):
        return self.read(raw)["data"]["Parts"][-1]["Meshes"][0]

    def test_triangle_coordinates_material_and_occurrence_transform(self):
        r = self.read(container(face(), tree=group(children=[1])))
        self.assertEqual(r["triangles"], 2)
        parts = r["data"]["Parts"]
        self.assertEqual([p["Name"] for p in parts], ["root","group","Körper","copy","group","Körper"])
        self.assertEqual(vector(parts[3]["Local"]["Origin"]), [1,0,0])
        m = parts[2]["Meshes"][0]
        self.assertEqual(vector(m["Diffuse"]), [1,0,0])
        self.assertEqual([vector(q) for q in m["Positions"]], [[-1,-1,1],[0,1,1],[1,-1,1]])
        self.assertEqual([vector(q) for q in m["Normals"]], [[0,0,-1]]*3)
        self.assertFalse(self.read(container(face(), tree=group(hidden=True)))["data"]["Parts"][-1]["Visible"])

    def test_subassembly_occurrence_supersedes_prototype_and_preserves_pose(self):
        placed = self.read(container(face(), tree=group(children=[1], prototype=2)))
        self.assertEqual(placed["triangles"], 1)
        self.assertEqual([p["Name"] for p in placed["data"]["Parts"]], ["root","copy","group","Körper"])
        self.assertEqual(vector(placed["data"]["Parts"][1]["Local"]["Origin"]), [1,0,0])

    def test_prototype_is_not_an_additional_placement(self):
        tree = group(prototype=2,inherited=True)
        parts = self.read(container(face(),tree=tree))["data"]["Parts"]
        self.assertEqual([p["Name"] for p in parts], ["root","group","Körper"])
        self.assertEqual([vector(p["Local"]["Origin"]) for p in parts], [[1,0,0],[0,0,0],[0,0,0]])

    def test_prc_node_identifier_selects_the_correct_occurrence(self):
        def address(kind,key):
            return bytes_of("".join(uint(k) for k in (1,0,0,0,kind,key))).hex()
        first,second = ["Körper."+address(237,0x1234)+address(310,n) for n in (1,2)]
        model = container(face(),tree=group(children=[1]))
        parts = self.read(model)["data"]["Parts"]
        self.assertEqual([p["Identifier"] for p in parts if p["Meshes"]], [first,second])
        def view(name):
            value = (b"\xfe\xff"+name.encode("utf-16be")).hex().encode()
            return CAM+b" /NR true /NA [<< /N <"+value+b"> /V false >>] /MA [<< /Subtype /3DC /N1 <"+value+(
                b"> /A1 [0 0 1] /TP [1 0 1] /TRL (hidden) >>]"
            )
        raw = art((view(first),view(second)),data=model).replace(b"/Subtype /U3D",b"/Subtype /PRC")
        out = run(self.source,raw,"activate","view:1")
        for log,expected in zip(out["log"][1:],[[False,True],[True,False]]):
            self.assertEqual([log["poses"][i]["Visible"] for i in (2,5)], expected)
            self.assertEqual(log["measurements"],[])

    def test_single_normal_fan_strip_and_explicit_style(self):
        m = self.mesh(container(face(32, indices=(0,0,3,6), paint=(2,))))
        self.assertEqual(vector(m["Diffuse"]), [0,1,0])
        for kind, last in ((4,[0,2,3]),(8,[2,1,3])):
            m = self.mesh(container(face(kind, (1,4), (0,0,0,3,0,6,0,9))))
            self.assertEqual(m["Indices"], [0,1,2]+last)

    def test_crease_smooths_only_the_shared_edge(self):
        indices = (0,3,6, 6,3,9)
        def both(angle):
            return [vector(q) for q in self.mesh(container(face(2,(2,),indices,angle)))["Normals"]]
        hard = both(0)
        self.assertEqual(hard[0], hard[1])
        self.assertNotEqual(hard[2], hard[3])
        soft = both(180)
        self.assertEqual(soft[2], soft[3])
        self.assertEqual(soft[1], soft[4])
        self.assertEqual(soft[0], hard[0])
        self.assertEqual(soft[-1], hard[-1])

    def test_compressed_quantized_origin_normal_and_triangle_style(self):
        for stored in (True,False):
            m = self.mesh(container(compressed(stored)))
            ordered = [vector(m["Positions"][i]) for i in m["Indices"]]
            self.assertEqual(ordered, [[1,0,1],[-1,0,1],[0,1,1]])
            self.assertEqual(vector(m["Diffuse"]), [0,1,0])
            self.assertAlmostEqual(m["Normals"][0]["Z"], -1)
        self.read(container(compressed(broken=True)), "point counts")

    def test_true_color_alpha_reuse_and_closed_wire_segment_colors(self):
        rgba = "10"+octets([40,20,255,255])+"1"+"0"+octets([0,8,2,128])
        m = self.mesh(container(face(flags=rgba)))
        self.assertEqual(m["Colors"][0], m["Colors"][1])
        self.assertEqual(m["Alpha"], [1,1,128/255])
        m = self.mesh(container(wire()))
        self.assertEqual(m["Stride"], 2)
        self.assertEqual(m["Positions"][0], m["Positions"][-1])
        self.assertEqual(m["Alpha"], [1]*4+[100/255]*2)

    def test_mapped_picture_and_texture_offsets(self):
        t = face(512, indices=(0,0,0,0,2,3,0,4,6), uv=(0,0,1,0,1,1))
        m = self.mesh(container(t, texture=True))
        self.assertEqual([vector(v) for v in m["TexCoords"]], [[0,0,0],[1,0,0],[1,1,0]])
        layer, = m["Layers"]
        self.assertEqual(layer["Repeat"], 3)
        self.assertEqual(base64.b64decode(layer["Texture"]["Rgba"]), bytes([255,0,128,255,0,0,255,120]))

    def test_prc_texture_coordinate_translation_scale_inversion_and_matrix(self):
        t = face(512, indices=(0,0,0,0,2,3,0,4,6), uv=(0,0,1,0,1,1))
        for transform,expected in [
            ("001"+octets([9])+numbers(0,.5,.5), [[0,.5,0],[.5,.5,0],[.5,1,0]]),
            ("101"+octets([0]), [[1,0,0],[0,0,0],[0,1,0]]),
            ("001"+octets([2])+numbers(0,1,-1,0), [[0,0,0],[0,1,0],[-1,1,0]]),
            ("001"+octets([64])+numbers(1,0,1), [[0,0,0],[.5,0,0],[.5,.5,0]])]:
            mesh = self.mesh(container(t, texture=transform))
            self.assertEqual([vector(v) for v in mesh["Layers"][0]["Coordinates"]], expected)
        self.read(container(t, texture="001"+octets([64])+numbers(0,0,0)), "texture projection")

    def test_compressed_point_reference_boundary_and_uv_last_word(self):
        for packed in (True,False):
            m = self.mesh(container(compressed_repeat(packed=packed)))
            self.assertEqual(len(m["Indices"]),6)
            self.assertEqual(m["Positions"][:3],m["Positions"][3:])
        m = self.mesh(container(compressed_repeat(uv=True)))
        self.assertEqual([vector(x)[:2] for x in m["TexCoords"]], [[0,0],[1,0],[1,1]]*32)

    def test_uv_reference_identifies_first_mapping_at_a_seam(self):
        mesh = self.mesh(container(compressed_seam()))
        self.assertEqual([x["X"] for x in mesh["TexCoords"][::3]], [.25,.75,.25])

    def test_analytic_spherical_band(self):
        m = self.mesh(container(body=sphere()))
        self.assertGreater(len(m["Indices"]), 3000)
        points = [vector(v) for v in m["Positions"]]
        self.assertLess(max(abs(math.hypot(*p)-1) for p in points), 1e-12)
        self.assertAlmostEqual(max(p[2] for p in points), math.sin(1))
        self.assertAlmostEqual(min(p[0] for p in points), -1)

    def test_corrupt_count_reference_directory_and_stream(self):
        data = container(face())
        for raw, error in ((data[:-2],"file size"), (data[:71]+words(5)+data[75:],"directory"),
                           (container(face(indices=(0,0,0,3,0,4))), "coordinate index"),
                           (container(face(), tree=group(children=(0,))), "Cyclic"),
                           (container(face(), tree=group(index=9)), "Unknown PRC shape"),
                           (container(face(), tree=group(linked=True)), "External PRC"),
                           (container(face(), enabled=False), "No renderable"),
                           (container(), "Unknown PRC shape")):
            with self.subTest(error=error):
                self.read(raw, error)

    def test_pdf_activation_leaves_script_inert_and_changes_page_pixels(self):
        raw = art((CAM+b" /P << /Subtype /O /OB /H /OS 0.4 >>",), data=container(face()),
                  stream=b"/OnInstantiate 9 0 R", extra={9:core.stream(b"never_execute()",b"/Filter /NeverDecode")})
        raw = raw.replace(b"/Subtype /U3D",b"/Subtype /PRC")
        out = self.out/"prc.png"
        info = run(self.source,raw,"activate",f"page:{out}")
        self.assertTrue(info["log"][-1]["Active"])
        with Image.open(out) as im:
            self.assertEqual(im.getpixel((60,45))[:3], (255,0,0))
