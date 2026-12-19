"""Independent numeric results for the type 4 language, Annex B of both editions."""
import itertools
import json
import math
import operator
import subprocess
import unittest

import test_pdf as core

ARITHMETIC="abs add atan ceiling cos cvi cvr div exp floor idiv ln log mod mul neg round sin sqrt sub truncate".split()
LOGIC="and bitshift eq false ge gt le lt ne not or true xor".split()
BRANCH="if ifelse".split()
STACK="copy dup exch index pop roll".split()


def batch(expressions):
    records=[dict(Code="{"+body+"}",Inputs=args,Outputs=n) for body,args,n in expressions]
    payload="".join(json.dumps(item,separators=(",",":"))+"\n" for item in records)
    proc=subprocess.run([*core.CHECK,"calculator"],input=payload.encode("ascii"),capture_output=True,timeout=60,check=True)
    results=[json.loads(line) for line in proc.stdout.splitlines()]
    if len(results)!=len(records):raise AssertionError((len(records),len(results)))
    return results


def signed(v):
    return (v+2**31)%2**32-2**31


class TestCalculatorAnnex(unittest.TestCase):
    def compare(self,cases,exact=False):
        actual=batch((body,args,len(expected)) for body,args,expected in cases)
        for r,(body,args,want) in zip(actual,cases,strict=True):
            self.assertIn("Values",r,(body,args,r))
            if exact:
                self.assertEqual(r["Values"],want,(body,args))
            else:
                for value,target in zip(r["Values"],want,strict=True):
                    self.assertTrue(math.isclose(value,target,rel_tol=3e-14,abs_tol=1e-13),(body,args,value,target))

    def test_arithmetic_grid_rounding_types_and_overflow_promotion(self):
        cases=[]
        for x in [-2147483648,-320.5,-4.75,-1.5,-.5,-.1,0,.1,.49,.5,1.5,23.5,2147483647]:
            for op,fn in [("abs",abs),("neg",operator.neg),("floor",math.floor),("ceiling",math.ceil),
                          ("round",lambda x:math.floor(x+.5)),("truncate",math.trunc),("cvi",math.trunc),("cvr",float)]:
                cases.append((op,[x],[fn(x)]))
        for a,b in itertools.product([-103,-9,-1,0,1,77,800],[-13,-1,1,6]):
            for op,fn in (("add",operator.add),("sub",operator.sub),("mul",operator.mul),("div",operator.truediv)):
                cases.append((op,[a,b],[fn(a,b)]))
            q=int(a/b)
            cases.extend([(f"{a} {b} idiv",[],[q]),(f"{a} {b} mod",[],[a-b*q])])
        for expr,number in [("2147483647 1 add",2**31),("-2147483648 neg",2**31),
                            ("-2147483648 abs",2**31),("-2147483648 1 sub",-2**31-1),("65536 dup mul",2**32),
                            ("-2147483648 -1 mod",0),("2147483647 -2 idiv",-1073741823)]:
            cases.append((expr,[],[number]))
        self.compare(cases,True)

    def test_degrees_quadrants_powers_and_logarithms(self):
        cases=[]
        for angle in range(-1440,1441,3):
            reduced=math.radians(angle%360)
            for op,value in (("sin",math.sin(reduced)),("cos",math.cos(reduced))):
                cases.append((op,[angle],[value]))
        for y,x in itertools.product([-100.,-1.,-.01,0.,.01,1.,100.],repeat=2):
            if x or y:cases.append(("atan",[y,x],[math.degrees(math.atan2(y,x))%360]))
        for value in (1e-10,.125,.25,.5,1,2,10,1024,1e15):
            for op,fn in (("sqrt",math.sqrt),("ln",math.log),("log",math.log10)):
                cases.append((op,[value],[fn(value)]))
        for x,y in itertools.product([-3,-1,.3,1,2.1],[-5,-2,0,2,3,7]):
            cases.append(("exp",[x,y],[x**y]))
        self.compare(cases)

    def test_relational_boolean_and_unsigned_shift_boundaries(self):
        cases=[]
        for a,b in itertools.product([False,True],repeat=2):
            for op,fn in (("and",operator.and_),("or",operator.or_),("xor",operator.xor),("ne",operator.ne),("eq",operator.eq)):
                cases.append((f"{str(a).lower()} {str(b).lower()} {op} {{1}} {{0}} ifelse",[],[int(fn(a,b))]))
        words=[-2147483648,-65537,-7,-1,0,1,7,65536,2147483647]
        for a,b in itertools.product(words,repeat=2):
            for op,fn in (("and",operator.and_),("or",operator.or_),("xor",operator.xor)):
                cases.append((f"{a} {b} {op}",[],[signed(fn(a,b))]))
            for op,fn in (("eq",operator.eq),("ne",operator.ne),("gt",operator.gt),("ge",operator.ge),
                          ("lt",operator.lt),("le",operator.le)):
                cases.append((f"{b} {op} {{1}} {{0}} ifelse",[a],[int(fn(a,b))]))
        for a in words:
            cases.append((f"{a} not",[],[signed(~a)]))
            for shift in range(-40,41):
                result=signed(a<<shift) if shift>=0 else (a & 0xffffffff)>>(-shift)
                cases.append((f"{a} {shift} bitshift",[],[result]))
        cases.extend([("false 0 ne {2} {3} ifelse",[],[2]),("true 1 eq {2} {3} ifelse",[],[3])])
        self.compare(cases,True)

    def test_conditional_jumps_skip_unexecuted_errors_and_require_booleans(self):
        body="dup 0 lt {neg 10 add} {dup 0 eq {pop 99} {2 mul} ifelse} ifelse"
        cases=[(body,[x],[10-x if x<0 else 99 if x==0 else x*2]) for x in range(-64,65)]
        cases.extend([("false {0 0 div} if 7",[],[7]),("true {9} {pop pop} ifelse",[],[9]),
                      ("true%comment { } ifelse\n{2 3 add}if",[],[5]),("false{}{}ifelse 4",[],[4])])
        self.compare(cases,True)
        values=batch([(body,[0],1),("false {} {} ifelse 0",[],1)])
        self.assertEqual([r["BraceDepth"] for r in values],[3,2])

    def test_stack_order_all_rotation_directions_and_limits(self):
        cases=[("dup",[9],[9,9]),("exch",[1,2],[2,1]),("pop",[1,2],[1]),("0 copy",[7],[7]),
               ("0 -2147483648 roll",[9],[9]),("1 2 3 2 copy",[],[1,2,3,2,3])]
        for n in range(1,21):
            source=list(range(1,n+1))
            for shift in [-2147483648,-901,-2,-1,0,1,2,192,2147483647]:
                k=shift%n
                cases.append((f"{n} {shift} roll",[777]+source,[777]+source[-k:]+source[:-k]))
            for index in range(n):
                cases.append((f"{index} index",source,source+[source[-index-1]]))
            cases.append((f"{n} copy",source,source+source))
        cases.append(("128 copy",list(range(128)),list(range(128))*2))
        self.compare(cases,True)

    def test_type_errors_undefined_operations_and_forbidden_tokens(self):
        invalid=["add","0 0 div","1 0 idiv","1 0 mod","-2147483648 -1 idiv","0 0 atan","0 ln","-1 log",
                 "-1 sqrt","-1 .5 exp","2147483648 cvi","true 1 add","true 1 and","false 1 lt","0 {} if 1",
                 "1.0 1 bitshift","2147483647 1 add 1 bitshift","0 1 roll","-1 copy","2 1 roll","1 index",
                 "1.0 not","1 cvr 2 idiv","true 2 eq","true","1 2","1.0e3","13#10","1 (a)","loop","dup exec"]
        # For a zero-length roll, an otherwise empty stack has the wrong output arity.
        rows=batch([(code,[],1) for code in invalid]+[("129 copy",[1]*129,1)])
        for body,r in zip(invalid+["overflow"],rows,strict=True):
            self.assertIn("Error",r,(body,r))
        self.assertIn("stack overflow",rows[-1]["Error"])


    def test_exact_operator_spelling_and_ec3_lowercase_if(self):
        names=ARITHMETIC+LOGIC+BRANCH+STACK
        self.assertEqual(len(set(names)),42)
        wrong=[op.title() for op in names]
        rows=batch([(code,[],1) for code in wrong]+[("true {2} If",[],1),("true {2} if",[],1)])
        self.assertEqual(rows[-1]["Values"],[2])
        for r in rows[:-1]:
            self.assertIn("syntax error",r["Error"])
