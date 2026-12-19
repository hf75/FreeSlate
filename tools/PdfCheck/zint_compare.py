"""Measure rendered XFA barcode geometry against Zint 2.15 (optional zint-bindings)."""
import argparse
import json
from pathlib import Path
import re
import subprocess
import tempfile

import zint

from test_pdf import CHECK
from test_xfa_codes import label


def fixtures():
    for value in ["ORDER 1234","012345678901234567", "code", "Shipment number 7532", "A"*93]:
        yield "maxicode","MAXICODE",value,"",4
    for name,value,mode in [("standardSymbol","A1234",4),("secureSymbol","PALLET-42",5),
                            ("usCarrier","94105␝840␝001␝BOX-A99",2),
                            ("internationalCarrier","SW1A1A␝826␝001␝BOX-B",3)]:
        yield "upsMaxicode","MAXICODE",value,f'upsMode="{name}"',mode
    for value in ["[01]09506000134352","[01]09506000134352[17]271220[10]ABCD","[10]abcABC7890",
                  "[10]XYZ[21]XYZ123ABC4","[10]12345","[21]A123","[21]1234567890ABC",
                  "[21]a1=B*Z7[10]CDEFGHIJKLM", "[10]abcdefg0123456789"]:
        yield "rss14Expanded","DBAR_EXP",value,"",0
    for extra in ["[3103]000999","[3202]004599","[3203]021003","[3102]000132","[3205]099990",
                  "[3922]900","[3932]978900",
                  *[f"[{unit}2]032456[{ai}]271001" for unit in ["310","320"] for ai in (11,13,15,17)]]:
        yield "rss14Expanded","DBAR_EXP","[01]91123456789014"+extra,"",0
    for kind,ref in [("rss14","DBAR_OMN"),("rss14Limited","DBAR_LTD"),("rss14Truncated","DBAR_OMN"),
                     ("rss14Stacked","DBAR_STK"),("rss14StackedOmni","DBAR_OMNSTK")]:
        for value in ["1123456789012","0000000000000","1987654321000","09506000134352",
                      "1999999999999" if ref=="DBAR_LTD" else "9999999999999"]:
            yield kind,ref,value,"",0
    for value in ["1","FreeSlate","12345","123456789012","AB12345678BCD","~#%+$, ?>",
                  "1234567890"*8, "Q"*36, "Q"*39, "Q"*49, "Hello?"]:
        yield "code49","CODE49",value,"",0
    for kind,ref,word in [
        ("postUSStandard","POSTNET","123456789"),("postUS5Zip","POSTNET","92688"),
        ("postUSDPBC","POSTNET","01234567890"),
        ("postUKRM4SCC","RM4SCC","SN34RD1A"),("postUKRM4SCC","RM4SCC","YZ4"),
        ("postAUSStandard","AUSPOST","01234567"),("postAUSReplyPaid","AUSREPLY","654321"),
        ("postAUSCust2","AUSPOST","12345678abc #"),("postAUSCust2","AUSPOST","5432109876543210"),
        ("postAUSCust3","AUSPOST","12345678YZ09ehjkpy"),("postAUSCust3","AUSPOST","65432109876543210123456")]:
        yield kind,ref,word,"",0
    for tracker in ["01234567094987654321","94009234560000123456","00000000000000000000"]:
        for routing in ["","-01234","-152130001","-01234567891"]:
            yield "postUSIMB","USPS_IMAIL",tracker+routing,"",0
    for kind,ref,word in [
        ("upcE","UPCE","123456"),("upcE","UPCE","123450"),("upcE","UPCE","1134554"),
        ("ean13pwcd","EANX","400638133393"),("upcApwcd","UPCA","01234567890"),
        ("upcean2","EANX","01"),("upcean5","EANX","72345"),
        ("code11","CODE11","428-3452371664"),("telepen","TELEPEN","Abc-123 ._!"),
        ("code2of5industrial","C25IND","0123456789"),
        ("code2of5matrix","C25STANDARD","1234567890"),
        ("code2of5standard","C25STANDARD","0123456789"),
        ("plessey","PLESSEY","BAC0FFEE"),("msi","MSI_PLESSEY","1234567890"),
        ("logmars","LOGMARS","AB-123"),("code3of9extended","EXCODE39","Hello? @#$/%")]:
        yield kind,ref,word,'wideNarrowRatio="2"' if kind=="code3of9extended" else "",0
    for ch in "ABCD":
        yield "fim","FIM",ch,"",0
    for kind,ref,word in [("ean13","EANX","400638133393"),("ean8","EANX","9638507"),
                          ("upcA","UPCA","01234567890"),("upcE","UPCE","1123456")]:
        for suffix in ["01","27","92","58934","00005"]:
            yield kind+"add"+str(len(suffix)),ref,word+"+"+suffix,"",0
    for cs,index in [("auto",1),("1mod10",1),("2mod10",2)]:
        yield "msi","MSI_PLESSEY","4312392",f'checksum="{cs}"',index
    yield "code11","CODE11","12345","",1
    yield "code11","CODE11","78-9",'checksum="none"',2


def reference(ref,word,opt):
    sym=zint.Symbol()
    sym.symbology=getattr(zint.Symbology,ref)
    if ref=="MAXICODE":
        sym.option_1=opt
        if opt in (2,3):
            postal,country,service,word=word.split("␝",3)
            sym.primary=postal+country+service
    else:
        sym.option_2=opt
    sym.encode(word)
    matrix=sym.encoded_data
    stride=matrix.shape[1]
    raw=bytes(matrix)
    grid=["".join(f"{b:08b}"[::-1] for b in raw[y*stride:y*stride+(sym.width+7)//8])[:sym.width]
            for y in range(sym.rows)]
    weights={"DBAR_STK":[5,1,7],"DBAR_OMNSTK":[33,1,1,1,33]}.get(ref,[1]*len(grid))
    return [row for row,n in zip(grid,weights) for _ in range(n)]


def measure(path,ref):
    html=path.read_text(encoding="utf-8")
    if ref=="MAXICODE":
        # Hexagon top vertex. Recover coordinates of the centres with
        # alternating half-cell offsets and the prescribed vertical spacing.
        grid=[["0"]*30 for _ in range(33)]
        for x,y in re.findall(r"M([0-9.-]+) ([0-9.-]+)L",html):
            row=round(16-(float(y)-165-3**-.5)*2/3**.5)
            col=round(float(x)-150-(1 if row%2 else .5))
            grid[row][col]="1"
        return ["".join(row) for row in grid]
    rects=[tuple(map(float,r)) for r in re.findall(r"M([0-9.-]+) ([0-9.-]+)h([0-9.]+)v([0-9.]+)h-[0-9.]+Z",html)]
    if not rects: return []
    lower=min(y for x,y,w,h in rects)
    left=min(x for x,y,w,h in rects)
    # A DataBar scan starts with a one-module white guard.
    if ref.startswith("DBAR") and ref not in ("DBAR_STK","DBAR_OMNSTK"): left-=1
    # The centred extent also includes a prescribed trailing blank module.
    width=round(330-2*left)
    height=round(max(y+h for x,y,w,h in rects)-lower)
    result=[["0"]*width for _ in range(height)]
    for x,y,w,h in rects:
        for dy in range(round(h)):
            i=height-1-round(y-lower)-dy
            result[i][round(x-left):round(x-left+w)]="1"*round(w)
    return ["".join(row) for row in result]


def compare(work):
    results=[]
    source=work/"input.pdf"
    for i,(kind,ref,word,options,opt) in enumerate(fixtures()):
        expected=reference(ref,word,opt)
        source.write_bytes(label(kind,word,options+' moduleWidth="1pt" moduleHeight="1pt"',modern=i%2==1))
        run=subprocess.run([*CHECK,"render",source,work,"72","1"],capture_output=True,timeout=60)
        if run.returncode:
            raise RuntimeError(run.stderr[:500])
        report=json.loads(run.stdout)
        actual=measure(work/"page-1.html",ref)
        match=actual==expected
        results.append(dict(kind=kind,ref=ref,modern=i%2==1,word=word,options=options,
                            match=match,actual=actual,expected=expected,warnings=report["Warnings"]))
    return results


if __name__=="__main__":
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--out",type=Path,required=True)
    arg=cli.parse_args()
    with tempfile.TemporaryDirectory() as work:
        result=compare(Path(work))
    arg.out.write_text(json.dumps(result,indent=2)+"\n",encoding="utf-8")
    differences=[(c["kind"],c["word"]) for c in result if not c["match"]]
    print(len(result),"geometry checks,",len(differences),"differences",differences[:12])
    raise SystemExit(int(bool(differences)))
