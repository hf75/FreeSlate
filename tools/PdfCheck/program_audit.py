"""Recheck PDF font findings from a corpus run with MuPDF, FontTools and ReportLab.

Only aggregate counters and a bounded list of mismatched hashes, codes and
object numbers leave the checker. Source PDFs and fonts are read in place.
"""
from collections import Counter
import hashlib
import io
import json
from pathlib import Path
import re
import struct
import sys

import fontTools
from fontTools.pens.basePen import NullPen
from fontTools.agl import toUnicode
from fontTools.cffLib import CFFFontSet
from fontTools.ttLib import TTFont
import pymupdf as mu
import reportlab
from reportlab.pdfbase._fontdata import encodings


def u16(data,p):
    return struct.unpack_from(">H",data,p)[0]


def key(d,x,k):
    t,s = d.xref_get_key(x,k)
    if t=="xref":
        return int(s.split()[0])
    return s if t!="null" else None


def value(d,x,k):
    y = key(d,x,k)
    return d.xref_object(y) if type(y)==int else y


def array(s):
    if s is None:
        return []
    stack = [[]]
    for token in re.findall(r"\[|\]|/[^\s\[\]/]+|[+-]?(?:\d+(?:\.\d*)?|\.\d+)",s):
        if token=="[":
            stack.append([])
        elif token=="]":
            a = stack.pop()
            stack[-1].append(a)
        else:
            stack[-1].append(token[1:] if token.startswith("/") else float(token))
    return stack[0][0]


def descriptor(d,x):
    return key(d,x,"FontDescriptor")


def program(d,x):
    return next(y for k in ("FontFile2","FontFile3","FontFile") if (y:=key(d,x,k)) is not None)


def cid_width(d,x,cid,modern):
    widths = iter(array(value(d,x,"W")))
    width = float(value(d,x,"DW") or 1000)
    for start in widths:
        run = next(widths)
        if isinstance(run,list):
            if start<=cid<start+len(run):
                width = run[cid-int(start)]
                if modern:
                    return width
        else:
            advance = next(widths)
            if start<=cid<=run:
                width = advance
                if modern:
                    return width
    return width


def horizontal(data,gid):
    # Independently read the packed metric. No shaping or layout.
    directory = records(data)
    units = u16(data,directory[b"head"][0]+18)
    n = u16(data,directory[b"hhea"][0]+34)
    p = directory[b"hmtx"][0]+4*min(gid,n-1)
    return 1000*u16(data,p)/units


def records(data):
    return {tag:(p,length) for tag,_,p,length in (
        struct.unpack_from(">4sIII",data,12+16*i) for i in range(u16(data,4)))}


def glyph_name(d,x,code,builtin):
    enc = key(d,x,"Encoding")
    base = key(d,enc,"BaseEncoding") if type(enc)==int else enc
    names = list(encodings[base[1:]] if base else builtin)
    if type(enc)==int:
        next_code = None
        for item in array(value(d,enc,"Differences")):
            if type(item)==float:
                next_code = int(item)
            else:
                names[next_code] = item
                next_code += 1
    # For TrueType with an encoding dictionary fill undefined slots from StandardEncoding.
    return names[code] or (encodings["StandardEncoding"][code] if type(enc)==int else None)


def simple_width(d,x,code,data):
    if data[0]==1:
        fonts = CFFFontSet()
        src = io.BytesIO(data)
        fonts.decompile(src,None)
        face = fonts[fonts.fontNames[0]]
        name = glyph_name(d,x,code,face.Encoding)
        char = face.CharStrings[name]
        char.draw(NullPen())
        return char.width*1000*face.FontMatrix[0]
    with TTFont(io.BytesIO(data),lazy=True) as tt:
        name = glyph_name(d,x,code,encodings["StandardEncoding"])
        unicode = tt["cmap"].getcmap(3,1)
        if unicode:
            actual = unicode.cmap.get(ord(toUnicode(name)),name)
        else:
            mac = tt["cmap"].getcmap(1,0)
            code = int.from_bytes(toUnicode(name).encode("mac_roman"),"big")
            actual = mac.cmap.get(code,name)
        gid = tt.getGlyphID(actual)
        return horizontal(data,gid)


def missing_functions(data):
    # FontTools disassembles all PUSH forms and labels data independently.
    # Require positive evidence of an actual call site and no definition.
    def direct(ops):
        for op in ops:
            if op.startswith(("IF[","JMPR","JROT","JROF","FDEF","IDEF")):
                break
            if op.startswith(("CALL[","LOOPCALL[")):
                return True
        return False

    with TTFont(io.BytesIO(data),lazy=True) as tt:
        programs=[tt[tag].program.getAssembly() for tag in ("fpgm","prep") if tag in tt]
        if any(op.startswith("FDEF[") for commands in programs for op in commands):
            return False
        if any(direct(commands) for commands in programs):
            return True
        for label in tt.getGlyphOrder():
            instructions=getattr(tt["glyf"][label],"program",None)
            if instructions and direct(instructions.getAssembly()):
                return True
    return False


def bad_sfnt(data,reason):
    if "function call without a font-wide function definition" in reason:
        return missing_functions(data)
    directory = records(data)
    if "font table" in reason:
        return (len(directory)!=u16(data,4) or any(p%4 or p<12+16*len(directory) or p+n>len(data)
                                                   for p,n in directory.values()))
    if "cmap directory" in reason:
        at,n = directory[b"cmap"]
        return u16(data,at)!=0 or not 1<=u16(data,at+2)<=(n-4)//8
    if "point flags" in reason:
        base = directory[b"glyf"][0]
        with TTFont(io.BytesIO(data),lazy=True) as tt:
            offsets = tt["loca"].locations
            for first,last in zip(offsets,offsets[1:]):
                if first==last:
                    continue
                at = base+first
                n = struct.unpack_from(">h",data,at)[0]
                if n<=0:
                    continue
                p = at+10+2*n
                expected = u16(data,p-2)+1
                p += 2+u16(data,p)
                total = 0
                while total<expected:
                    flags = data[p]
                    p += 1
                    if flags&128:
                        return True
                    total += 1
                    if flags&8:
                        total += data[p]
                        p += 1
                if total!=expected:
                    return True
    return False


def ps_mismatch(d,x):
    name=value(d,x,"BaseFont").removeprefix("/")
    if " " in name:
        return True
    names=set()
    with TTFont(io.BytesIO(d.xref_stream(program(d,descriptor(d,x)))),lazy=True) as tt:
        if "name" not in tt:
            return False
        for record in tt["name"].names:
            if record.nameID==6:
                text=record.toUnicode()
                if 1<=len(text)<=63 and all(33<=ord(c)<=126 and c not in "[](){}<>/%" for c in text):
                    names.add(text)
    return bool(names) and not names.intersection((name,re.sub(r"^[A-Z]{6}\+","",name)))


def recheck(d,item,stats,modern):
    x = item["ObjectNumber"]
    code = item["Code"]
    reason = item["Message"]
    if code=="font.programWidth":
        c = int(re.search(r"\d+",reason)[0])
        declared = array(value(d,x,"Widths"))[c-int(key(d,x,"FirstChar"))]
        actual = simple_width(d,x,c,d.xref_stream(program(d,descriptor(d,x))))
        stats["simpleZeroWidth" if declared==0 else "simpleNonzeroWidth"] += 1
        return abs(declared-actual)>1.000001
    if code=="font.cidWidth":
        c = int(re.search(r"\d+",reason)[0])
        gid = c
        mapping = key(d,x,"CIDToGIDMap")
        if type(mapping)==int:
            gid = u16(d.xref_stream(mapping),2*c)
        data = d.xref_stream(program(d,descriptor(d,x)))
        declared = cid_width(d,x,c,modern)
        actual = horizontal(data,gid)
        stats["cidZeroWidth" if declared==0 else "cidNonzeroWidth"] += 1
        return abs(declared-actual)>1.000001
    if code=="font.ttCmap":
        data = d.xref_stream(program(d,descriptor(d,x)))
        return (b"cmap" in records(data))==(key(d,x,"Subtype")=="/CIDFontType2")
    if code=="font.trueTypeName":
        return not modern and ps_mismatch(d,x)
    if code=="font.descriptorMetric":
        metric=re.search(r"Invalid value for (\w+)\.",reason)[1]
        try:
            number=float(value(d,x,metric))
        except (ValueError,TypeError):
            return True
        if metric=="Descent":
            return number>0 if modern else number>=0
        return metric in ("StemV","StemH") and number<0
    if code=="font.family":
        weight=value(d,x,"FontWeight")
        if weight is not None and float(weight) not in (range(1,1001) if modern else range(100,901,100)):
            return True
        stretch=value(d,x,"FontStretch")
        if stretch and stretch[1:] not in ("Normal","Condensed","SemiCondensed","ExtraCondensed","UltraCondensed",
                                           "Expanded","SemiExpanded","ExtraExpanded","UltraExpanded"):
            return True
        return d.xref_get_key(x,"FontFamily")[0] not in ("string","xref","null")
    if code=="font.sfnt":
        return bad_sfnt(d.xref_stream(x),reason)
    if code=="font.requiredMetrics":
        return any(key(d,x,k) is None for k in ("Widths","FirstChar","LastChar","FontDescriptor"))
    if code=="font.cidSet":
        c = int(re.search(r"\d+",reason)[0])
        bits = d.xref_stream(key(d,x,"CIDSet"))
        data = d.xref_stream(program(d,x))
        with TTFont(io.BytesIO(data),lazy=True) as tt:
            loca = tt["loca"].locations
            present = c+1<len(loca) and loca[c+1]>loca[c]
        return present!=bool(c//8<len(bits) and bits[c//8] & (128>>(c%8)))
    raise ValueError(code)


def conflicts(d,items,modern):
    tags = {}
    groups = {key(d,item["ObjectNumber"],"BaseFont")[:7] for item in items}
    for ref in range(1,d.xref_length()):
        # Free entries do not identify dictionaries.
        try:
            if d.xref_is_stream(ref) or key(d,ref,"Type")!="/Font":
                continue
        except (RuntimeError,mu.mupdf.FzErrorFormat) as err:
            if "cannot find object in xref" in str(err):
                continue
            raise
        name = key(d,ref,"BaseFont")
        if not name or name[:7] not in groups or not descriptor(d,ref):
            continue
        root = name if modern else name[:7]
        desc = descriptor(d,ref)
        digest = hashlib.sha256(d.xref_stream(program(d,desc))).digest()
        tags.setdefault(root,set()).add((name,digest))
    return {k for k,v in tags.items() if len(v)>1}


CODES = {"font.programWidth","font.cidWidth","font.ttCmap","font.descriptorMetric","font.family",
         "font.sfnt","font.requiredMetrics","font.cidSet","font.subsetReuse","font.trueTypeName"}


def run(prefix):
    counts,stats = Counter(),Counter()
    problems = []
    docs = 0
    for dataset in ("spec","generated","external"):
        with Path(f"{prefix}-{dataset}.jsonl").open(encoding="utf-8-sig") as src:
            for line in src:
                row = json.loads(line)
                issues = [i for i in row["report"]["Issues"] if i["Code"] in CODES]
                if not issues:
                    continue
                root = Path("spec") if dataset=="spec" else Path("artifacts/fidelity/docx",dataset)
                with mu.open(root/row["relative"]) as d:
                    docs += 1
                    groups = None
                    for item in issues:
                        code = item["Code"]
                        counts[code] += 1
                        detail = "disagreement"
                        try:
                            if code=="font.subsetReuse":
                                modern = row["report"]["EffectiveVersion"]=="2.0"
                                if groups is None:
                                    groups = conflicts(d,[i for i in issues if i["Code"]==code],modern)
                                name = key(d,item["ObjectNumber"],"BaseFont")
                                valid = (name if modern else name[:7]) in groups
                            else:
                                valid = recheck(d,item,stats,row["report"]["EffectiveVersion"]=="2.0")
                        except Exception as exc:
                            valid,detail = False,type(exc).__name__
                        if not valid:
                            problems.append((row["hash"],item["ObjectNumber"],code,detail))
    return dict(pymupdf=mu.VersionBind,fontTools=fontTools.__version__,reportlab=reportlab.Version,
                docs=docs,checks=counts,metrics=stats,unconfirmed=len(problems),examples=problems[:20])


if __name__=="__main__":
    report = run(sys.argv[1])
    Path(sys.argv[2]).write_text(json.dumps(report,indent=2)+"\n",encoding="utf-8")
    print(report["docs"],sum(report["checks"].values()),report["metrics"],report["unconfirmed"],report["examples"][:2])
    sys.exit(bool(report["unconfirmed"]))
