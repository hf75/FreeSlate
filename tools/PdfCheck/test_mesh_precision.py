"""Independent parameter-space and raster checks for 8.7.4.5.5 through 8."""
import unittest

import test_pdf as core
import test_more
from test_shading import mesh, RED, GREEN, BLUE, WHITE, RGB, shading

# Columns u, rows v, enumerated in PDF stream order.
ORDER = [(0,0),(0,1),(0,2),(0,3),(1,3),(2,3),(3,3),(3,2),
         (3,1),(3,0),(2,0),(1,0),(1,1),(1,2),(2,2),(2,1)]
UV = ((0,0,0),GREEN,WHITE,RED)
M = (.7,.21,-.19,.67,22,6)


def record(kind,point,colors=UV,flag=0):
    data = bytes([flag])
    count = 12 if kind == 6 else 16
    data += b"".join(bytes(point(i,j)) for i,j in ORDER[4 if flag else 0:count])
    return data+b"".join(bytes(c) for c in colors[2 if flag else 0:])


def transformed(kind,data,func=None,matrix=M,modern=True):
    entries = (b"/ShadingType %d /BitsPerCoordinate 8 /BitsPerComponent 8 "%kind) + RGB
    entries += b"/VerticesPerRow 2 " if kind == 5 else b"/BitsPerFlag 8 "
    entries += b"/Decode [0 120 0 90 0 1" + (b"] /Function 6 0 R" if func else b" 0 1 0 1]")
    command = b"q " + " ".join(map(str,matrix)).encode() + b" cm /S sh Q"
    data = shading(core.stream(data,entries),*([func] if func else []),content=command)
    return data.replace(b"PDF-1.7",b"PDF-2.0") if modern else data


def normalized(i,j,dpi):
    a,b,c,d,e,f = M
    x = (i+.5)*72/dpi-e
    y = 90-(j+.5)*72/dpi-f
    return (x*d-y*c)/(a*d-b*c)/120, (y*a-x*b)/(a*d-b*c)/90


def cubic(values,t):
    # de Casteljau evaluation, independent of the production Bernstein form.
    q = values
    while len(q)>1:
        q = [a+(b-a)*t for a,b in zip(q,q[1:])]
    return q[0]


def root(values,target,low=0,high=1):
    for _ in range(35):
        mid = (low+high)*.5
        if cubic(values,mid) < target:
            low = mid
        else:
            high = mid
    return (low+high)*.5


ROWS = [[0,78,99,0],[85,87,137,85],[170,164,203,170],[255,201,246,255]]


def vertical(kind,u):
    values = [cubic(row,u)/255 for row in ROWS]
    if kind==6:
        return [values[0],values[3]]
    return values


def curved(kind,colors=UV):
    return record(kind,lambda i,j:(85*i,ROWS[j][i]),colors)


class TestMeshPrecision(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    custom = test_more.TestMore.custom

    def test_patch_inverse_parameters_at_high_zoom(self):
        for kind in (6,7):
            for dpi in (144,576):
                self.custom(transformed(kind,curved(kind),modern=dpi>144),dpi=dpi)
                compared = 0
                peak = 0
                for j in range(0,self.rgb.height,7):
                    for i in range(0,self.rgb.width,9):
                        u,y = normalized(i,j,dpi)
                        if not .005<u<.995:
                            continue
                        f = vertical(kind,u)
                        if not f[0]+.005 < y < f[-1]-.005:
                            continue
                        v = root(f,y)
                        expected = [round(c*255) for c in (u,v,u*v)]
                        got = self.rgb.getpixel((i,j))
                        peak = max(peak,max(abs(a-b) for a,b in zip(expected,got)))
                        compared += 1
                self.assertGreater(compared,180)
                self.assertLessEqual(peak,1,(kind,dpi,compared,peak))

    def test_patch_boundaries_follow_exact_cubic(self):
        for kind in (6,7):
            for dpi in (144,576):
                data = mesh(kind,curved(kind,colors=((0,0,0),)*4))
                self.custom(data,dpi=dpi)
                mask = self.rgb.getchannel("R")
                for x in range(1,mask.width-1,4):
                    u = (x+.5)/mask.width
                    top = mask.height*(1-cubic(ROWS[3],u)/255)
                    bottom = mask.height*(1-cubic(ROWS[0],u)/255)
                    # Allow for half a pixel of centre sampling and the
                    # 1/16-pixel chord bound. Project the latter vertically.
                    column = mask.crop((x,0,x+1,mask.height)).tobytes()
                    y0,y1 = column.find(b"\0"),column.rfind(b"\0")+1
                    self.assertLessEqual(abs(y0-top),.6,(x,y0,top))
                    self.assertLessEqual(abs(y1-bottom),.6,(x,y1,bottom))

    def test_fold_priority_v_before_u(self):
        # x = (u+v)*126/255, y folds three times about the centre.
        # At x near .5, the highest v gives the LOWEST u.
        ys = (48,255,0,207)
        for kind in (6,7):
            data = record(kind,lambda i,j:(42*(i+j),ys[j]))
            self.custom(mesh(kind,data),dpi=288)
            for x in range(229,247,3):
                for y in range(174,186):
                    v = root(ys,255*(1-(y+.5)/360),.69,1)
                    u = (x+.5)*255/480/126-v
                    expected = [round(t*255) for t in (u,v,u*v)]
                    for a,b in zip(self.rgb.getpixel((x,y)),expected):
                        self.assertAlmostEqual(a,b,delta=1,msg=(kind,x,y,v,u))

    def test_fold_tie_and_later_patch_precedence(self):
        xs = (48,255,0,207)
        for kind in (6,7):
            folded = record(kind,lambda i,j:(xs[i],85*j))
            later = record(kind,lambda i,j:(60+45*i,60+45*j),(BLUE,)*4)
            self.custom(mesh(kind,folded),dpi=144)
            for x in range(116,124):
                u = root(xs,255*(x+.5)/240,.69,1)
                self.assertAlmostEqual(self.rgb.getpixel((x,90))[0],round(255*u),delta=1)
            self.custom(mesh(kind,folded+later),dpi=144)
            self.assertEqual(self.rgb.getpixel((120,90)),BLUE)
            self.custom(mesh(kind,later+folded),dpi=144)
            self.assertGreater(self.rgb.getpixel((120,90))[0],180)

    def test_triangle_and_lattice_shared_edges_after_transform(self):
        for kind in (4,5):
            data = b""
            for flag,x,y,color in [(0,0,0,(0,0,0)),(255,255,0,RED),(3,0,255,GREEN),(253,255,255,WHITE)]:
                # The two following flags of a new triangle are ignored.
                # Only the lowest two bits of the continuation matter.
                data += bytes(([flag] if kind==4 else [])+[x,y,*color])
            for dpi in (144,576):
                self.custom(transformed(kind,data,modern=dpi>144),dpi=dpi)
                compared = 0
                for j in range(1,self.rgb.height,7):
                    for i in range(0,self.rgb.width,5):
                        u,v = normalized(i,j,dpi)
                        if not (0<u<1 and 0<v<1):
                            continue
                        expected = (u,v,max(0,u+v-1))
                        got = self.rgb.getpixel((i,j))
                        self.assertLessEqual(max(abs(round(a*255)-b) for a,b in zip(expected,got)),1)
                        compared += 1
                self.assertGreater(compared,500)

    def test_mesh_function_applied_after_parameter_interpolation(self):
        definition = core.stream(b"{ .36 gt { 1 0 0 } { 0 0 1 } ifelse }",
                                 b"/FunctionType 4 /Domain [0 1] /Range [0 1 0 1 0 1]")
        for kind in (4,5,6,7):
            if kind<6:
                data = b"".join(bytes(([f] if kind==4 else [])+[u,v,s])
                                for f,u,v,s in ((0,0,0,0),(0,255,0,0),(0,0,255,0),(1,255,255,255)))
            else:
                data = curved(kind,colors=((0,),(0,),(255,),(0,)))
            self.custom(transformed(kind,data,definition),dpi=288)
            samples = 0
            for j in range(0,self.rgb.height,9):
                for i in range(0,self.rgb.width,7):
                    u,y = normalized(i,j,288)
                    if not .01<u<.99:
                        continue
                    if kind<6:
                        if not .01<y<.99:
                            continue
                        t = max(0,u+y-1)
                    else:
                        f = vertical(kind,u)
                        if not f[0]+.01<y<f[-1]-.01:
                            continue
                        t = u*root(f,y)
                    self.assertEqual(self.rgb.getpixel((i,j)),RED if t>.36 else BLUE,(kind,i,j,t))
                    samples += 1
            self.assertGreater(samples,500)

    def test_all_patch_connections_and_reversed_shared_edges(self):
        def wave(j):
            return [126,72,174,126][j]

        def left(i,j):
            return i*wave(j)//3,85*j

        def right(i,j):
            if i==1 and j==2:
                return 194,26
            return (wave(3-j)*(3-i)+252*i)//3,255-85*j

        for kind in (6,7):
            for flag,f in enumerate((lambda i,j:(i,j),lambda i,j:(j,3-i),lambda i,j:(i,j),lambda i,j:(3-j,i))):
                first = record(kind,lambda i,j:left(*f(i,j)),tuple(GREEN if f(i,j)[0]==3 else RED for i,j in ORDER[:12:3]))
                second = record(kind,right,(GREEN,GREEN,BLUE,BLUE),flag)
                self.custom(mesh(kind,first+second),dpi=288)
                area = self.rgb.crop((0,0,473,360))
                self.assertNotIn(WHITE,{color for _,color in area.getcolors(500000)})
                for j in range(5,355,11):
                    x = round(cubic([wave(i) for i in range(4)],1-(j+.5)/360)*480/255-.5)
                    r,g,b = self.rgb.getpixel((x,j))
                    self.assertGreater(g,248,(flag,x,j,r,g,b))
                    self.assertGreater(self.rgb.getpixel((15,j))[0],225)
                    self.assertGreater(self.rgb.getpixel((463,j))[2],216)


if __name__ == "__main__":
    unittest.main()
