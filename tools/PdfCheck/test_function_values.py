"""Direct ISO 32000 function results, independent of tint and byte quantization."""
import itertools
import json
import math
import subprocess
import unittest

import test_pdf as core
import test_validation as checks
import test_function_precision as grid
import test_shading as shade


def table(values):
    return b"[" + b" ".join(str(x).encode() if not isinstance(x,bytes) else x for x in values) + b"]"


def composed(cuts,enc,domain=b"[0 1]",extra=b""):
    return (b"<< /FunctionType 3 /Domain "+domain+b" /Functions ["+b"6 0 R "*(len(cuts)+1)+
            b"] /Bounds "+table(cuts)+b" /Encode "+table(enc)+b" "+extra+b" >>")


def function(fn,modern=True):
    return checks.base(extra={5:fn,6:shade.IDENTITY},v20=modern)


class TestFunctionValues(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate

    def evaluate(self,data,rows,number=5,fail=False):
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"evaluate-function",self.source,str(number)],
                            input=json.dumps(rows,allow_nan=False).encode(),timeout=60,capture_output=True)
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(proc.returncode,2 if fail else 0,proc.stderr[:280])
        if fail:
            self.assertFalse(proc.stdout)
            return proc.stderr
        return json.loads(proc.stdout)

    def test_first_singleton_is_specific_to_pdf_20(self):
        fn=composed([0,0.5,1],[0.125,1,1,0,0,1,0.25,1])
        old=function(fn,False)
        self.validate(old,"function.stitching")
        self.evaluate(old,[[0]],fail=True)
        data=function(fn)
        self.validate(data)
        points=[-1,0,2**-40,0.25,0.5-2**-40,0.5,0.75,1-2**-40,1,2]
        self.assertEqual(self.evaluate(data,[[x] for x in points]),
            [[v] for v in (0.125,0.125,1-2**-39,0.5,2**-39,0,0.5,1-2**-39,0.25,0.25)])
        at=grid.tint(fn,b"0",b"DeviceGray",{6:shade.IDENTITY}).replace(b"%PDF-1.7",b"%PDF-2.0")
        self.assertEqual(self.render(at),(32,32,32))
        self.assertEqual(self.render(at.replace(b"0 scn",b"1 scn")),(64,64,64))
        raised=grid.tint(fn,b"0",b"DeviceGray",{6:shade.IDENTITY,1:core.CATALOG[:-2]+b"/Version /2.0 >>"})
        self.assertEqual(self.render(raised),(32,32,32))

    def test_stitch_bounds_endpoints_and_piecewise_clip(self):
        for modern in (False,True):
            for cuts in ([-1],[1.1],[0.25,0.25],[0.75,0.5],[1,1]):
                self.validate(function(composed(cuts,[0,1]*(len(cuts)+1)),modern),"function.stitching")
            self.validate(function(composed([0.5],[0,1,0,1],b"[.5 .5]"),modern),"function.stitching")
            point=function(composed([],[-1,1],b"[.5 .5]"),modern)
            self.validate(point)
            self.assertEqual(self.evaluate(point,[[0],[0.5],[1]]),[[0]]*3)
            fn=composed([0.25,0.75,1],[1,0,-0.5,1.5,0,1,0.375,0],extra=b"/Range [.25 .75]")
            data=function(fn,modern)
            self.validate(data)
            coords=[i/64 for i in range(-1,66)]
            def expected(x):
                y=1-4*x if x<0.25 else 4*x-1.5 if x<0.75 else 4*x-3 if x<1 else 0.375
                return [min(0.75,max(0.25,y))]
            self.assertEqual(self.evaluate(data,[[x] for x in coords]),[expected(x) for x in coords])

    def test_sample_table_constant_dimensions_have_no_fixed_32_axis_cutoff(self):
        # Even thousands of singleton axes consume a tiny table.
        for modern,total in itertools.product((False,True),(33,1024)):
            sizes=[1]*total
            sizes[1]=sizes[-1]=2
            values=bytes([0,128,64,255])
            fn=grid.sample(values,b"/BitsPerSample 8 /Order 3 /Size "+table(sizes),domain=b"0 1 "*total)
            data=function(fn,modern)
            self.validate(data)
            rows=[]
            for a,b in itertools.product((0,0.5,1),repeat=2):
                row=[0.35]*total
                row[1],row[-1]=a,b
                rows.append(row)
            result=self.evaluate(data,rows)
            for row,[value] in zip(rows,result,strict=True):
                x,y=row[1],row[-1]
                self.assertAlmostEqual(value,(128*x*(1-y)+(64+191*x)*y)/255,places=14)

    def test_sample_high_precision_and_reversed_decode(self):
        for modern,bits in itertools.product((False,True),(1,2,4,8,12,16,24,32)):
            maximum=(1<<bits)-1
            base=[0,maximum//3,maximum//2,maximum-1,maximum,1]
            data=shade.pack(*[(v,bits) for v in base])
            fn=grid.sample(data,b"/BitsPerSample %d /Size [3] /Encode [2 0] /Decode [3 -3 -5 5]"%bits,
                           domain=b"-2 2",limits=b"-1 2 -4 3")
            coords=[i/16 for i in range(-40,41)]
            actual=self.evaluate(function(fn,modern),[[x] for x in coords])
            for x,result in zip(coords,actual,strict=True):
                index=min(2,max(0,1-x/2))
                a,b=int(index),min(2,int(index)+1)
                f=index-a
                p,q=[((1-f)*base[a*2+j]+f*base[b*2+j])/maximum for j in (0,1)]
                self.assertAlmostEqual(result[0],max(-1,min(2,3-6*p)),places=12)
                self.assertAlmostEqual(result[1],max(-4,min(3,10*q-5)),places=12)

    def test_exponential_wide_outputs_and_both_domain_constraints(self):
        n=100
        fn=(b"<< /FunctionType 2 /Domain [.25 4] /N -.5 /C0 "+table(range(n))+
            b" /C1 "+table(range(1,n+1))+b" >>")
        for modern in (False,True):
            data=function(fn,modern)
            self.validate(data)
            rows=[[-2],[0.25],[1],[2.25],[4],[9]]
            for [x],actual in zip(rows,self.evaluate(data,rows),strict=True):
                offset=1/math.sqrt(max(0.25,min(4,x)))
                self.assertEqual(len(actual),n)
                for i,y in enumerate(actual):
                    self.assertAlmostEqual(y,i+offset,places=13)
            for domain in (b"[-2 -1]",b"[0 4]",b"[-1 1]"):
                self.validate(function(fn.replace(b"[.25 4]",domain),modern),"function.exponential")

    def test_calculator_operand_stack_capacity_and_isolation(self):
        for modern in (False,True):
            for n in (100,256):
                dom=b" /Domain ["+b"-10 10 "*n+b"]"
                bounds=b" /Range ["+b"-10 10 "*n+b"]"
                fn=core.stream(b"{ 1 1 roll }" if n<256 else b"{ }",b"/FunctionType 4"+dom+bounds)
                data=function(fn,modern)
                self.validate(data)
                rows=[[i%21-10 for i in range(n)],[9]*n,[-9]*n]
                self.assertEqual(self.evaluate(data,rows*2),rows*2)
            fn=core.stream(b"{dup pop}",b"/FunctionType 4"+dom+bounds)
            self.assertIn(b"stack overflow",self.evaluate(function(fn,modern),rows,fail=True))
            data=function(core.stream(b"{dup mul}",b"/FunctionType 4 /Domain [0 1] /Range [0 1]"),modern)
            self.assertEqual(self.evaluate(data,[[1],[0],[0.5],[0],[2]]),[[1],[0],[0.25],[0],[1]])
            for bad in ([],[[0],[1,2]],[[0],None]):
                self.evaluate(data,bad,fail=True)
            self.evaluate(data,[[0]],number=3,fail=True)
            self.evaluate(data,[[0]],number=99,fail=True)

    def test_long_stitch_path_range_order_and_shared_children(self):
        depth=4096
        for modern in (False,True):
            parts={5+depth:shade.IDENTITY}
            for i in range(depth):
                n=5+i
                bounds=(b" /Range [.75 1]" if i==1 else b" /Range [.5 .625]" if i==37 else
                        b" /Range [0 .25]" if i==depth-1 else b"")
                parts[n]=(b"<< /FunctionType 3 /Domain [0 1] /Functions [%d 0 R %d 0 R] "%(n+1,n+1)+
                          b"/Bounds [.5] /Encode [0 .5 .5 1]"+bounds+b" >>")
            data=checks.base(extra=parts,v20=modern)
            self.validate(data)
            rows=[[v] for v in (-1,0,0.125,0.5,0.75,1,7)]
            self.assertEqual(self.evaluate(data,rows),[[0.75]]*len(rows))
            self.assertEqual(self.evaluate(data,rows,number=7),[[0.5]]*len(rows))
            self.assertEqual(self.evaluate(data,rows,number=depth+4),[[min(0.25,max(0,x))] for [x] in rows])
            # A cycle at the end of one branch is invalid even when the
            # submitted input would take the other path every time.
            parts[depth+4]=parts[depth+4].replace(b"%d 0 R"%(depth+5),b"5 0 R",1)
            bad=checks.base(extra=parts,v20=modern)
            self.assertIn(b"Circular",self.evaluate(bad,[[1]],fail=True))

    def test_stitch_reclips_each_mapped_input_before_selecting_child(self):
        inner=composed([0.25],[0,1,1,0],b"[.125 .75]")
        outer=composed([],[-4,4]).replace(b"6 0 R",b"7 0 R")
        for modern in (False,True):
            data=checks.base(extra={5:outer,6:shade.IDENTITY,7:inner},v20=modern)
            self.validate(data)
            values=[-1,0,0.5,0.5234375,0.53125,0.5625,0.59375,1,2]
            self.assertEqual(self.evaluate(data,[[x] for x in values]),
                             [[x] for x in (0,0,0,0.5,1,0.5,0,0,0)])
