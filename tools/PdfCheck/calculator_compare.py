"""Compare synthetic Type 4 expressions with Ghostscript's PostScript operators.

Only the built-in expressions and the fixed input grid go to Ghostscript.
No arbitrary PDF or expression text is accepted by this tool.
"""
import argparse
import json
import math
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
import test_pdf as core
from test_validation import base

OPS=set("""abs add atan ceiling cos cvi cvr div exp floor idiv ln log mod mul neg round sin sqrt sub truncate
and bitshift eq false ge gt le lt ne not or true xor if ifelse copy dup exch index pop roll""".split())
EXPRESSIONS=[
    "abs","1.25 add","2 atan","2 mul ceiling","180 mul cos","31 mul cvi","17 mul cvi cvr",
    "3 div","abs 2.5 exp","3 mul floor","31 mul cvi 5 idiv","abs 0.125 add ln",
    "abs 0.125 add log","31 mul cvi 7 mod","1.25 mul","neg","32 mul round","180 mul sin",
    "abs sqrt","0.125 sub","27 mul truncate","35 mul cvi 13 and","16 mul cvi 3 bitshift",
    "abs 169 mul cvi -2 bitshift","17 mul cvi 17 or","18 mul cvi 15 xor","17 mul cvi not",
    "dup 0 lt {neg} if","dup 0.25 le {2 mul} {3 div} ifelse",
    "1 copy mul","1 exch sub","1 1 index mul add","0 2 3 -1 roll sub add","pop 42",
    *["0 "+op+" {1} {0} ifelse" for op in ("eq","ge","gt","le","lt","ne")],
    "dup 0.5 lt exch -0.5 gt and {1} {0} ifelse",
    "dup 0.5 lt exch -0.5 gt or {1} {0} ifelse",
    "0.5 lt true xor {1} {0} ifelse","0 lt false eq not {1} {0} ifelse",
    "dup 0 gt {dup 0.5 gt {pop 2} {pop 1} ifelse} {pop -1} ifelse",
]
# Preserve exact multiples of 1/1024 as well as products of two grid values.
SCALE=1<<20


def body():
    expression="{ "+" ".join("dup "+op+" exch" for op in EXPRESSIONS)+" pop }"
    included={s for s in expression.split() if s.isalpha()}
    if OPS!=included:
        raise ValueError(f"Different operator roster {OPS ^ included}")
    return expression


def oracle(gs,divisor):
    # All inputs are exactly representable. Print the answers as fixed
    # integers to avoid the default six-digit decimal conversion in '='.
    program=(f"/calc {body()} bind def\n"
             f"-{divisor} 1 {divisor} {{ {divisor} div calc\n"
             f" {len(EXPRESSIONS)} {{ {SCALE} mul round cvi =only ( ) print }} repeat (\\n) print\n"
             "} for\n")
    result=subprocess.run([str(gs),"-q","-dSAFER","-dBATCH","-dNOPAUSE","-dNODISPLAY","-"],
                          input=program.encode(),timeout=90,check=True,capture_output=True)
    return [[int(value)/SCALE for value in reversed(row.split())] for row in result.stdout.splitlines()]


def execute(modern,rows):
    stream=core.stream(body().encode(),b"/FunctionType 4 /Domain [-1 1] /Range ["+b"-1000 1000 "*len(EXPRESSIONS)+b"]")
    with TemporaryDirectory() as work:
        source=Path(work)/"functions.pdf"
        data=base(extra={5:stream},v20=modern)
        source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"evaluate-function",source,"5"],input=json.dumps(rows).encode(),
                            timeout=90,check=True,capture_output=True)
        if source.read_bytes()!=data:
            raise RuntimeError("The source changed.")
        return json.loads(proc.stdout)


def compare(gs):
    divisor=1024
    reference=oracle(gs,divisor)
    rows=[[i/divisor] for i in range(-divisor,divisor+1)]
    report=dict(operators=sorted(OPS),expressions=len(EXPRESSIONS),rows=len(rows),editions={})
    for modern in (False,True):
        actual=execute(modern,rows)
        stats=[]
        for i,op in enumerate(EXPRESSIONS):
            errors=[abs(a[i]-b[i]) for a,b in zip(actual,reference,strict=True)]
            # GS uses single precision and the fixed-point print step rounds.
            # Discrete results are checked exactly.
            tol=6e-5 if op=="2 atan" else 1.5e-6 if op in (
                "180 mul sin","180 mul cos","abs sqrt","abs 2.5 exp","abs 0.125 add ln",
                "abs 0.125 add log","3 div","dup 0.25 le {2 mul} {3 div} ifelse") else 0
            stats.append(dict(expression=op,worst=max(errors),tolerance=tol,
                              different=sum(not math.isfinite(x) or x>tol for x in errors)))
        if any(len(row)!=len(EXPRESSIONS) for row in actual+reference):
            raise ValueError("Wrong number of function outputs")
        report["editions"]["2.0" if modern else "1.7"]=stats
    report["values"]=len(rows)*len(EXPRESSIONS)*2
    report["different"]=sum(m["different"] for cases in report["editions"].values() for m in cases)
    report["worst"]=max(m["worst"] for cases in report["editions"].values() for m in cases)
    return report


if __name__=="__main__":
    p=argparse.ArgumentParser()
    p.add_argument("--gs",required=True,type=Path)
    p.add_argument("--out",required=True,type=Path)
    args=p.parse_args()
    result=compare(args.gs)
    args.out.write_text(json.dumps(result,indent=2,allow_nan=False)+"\n",encoding="utf-8")
    print({k:v for k,v in result.items() if k not in ("operators","editions")})
    raise SystemExit(int(result["different"]>0))
