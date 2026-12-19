"""Annex G byte accounting, progressive display, navigation and reuse."""
import json
import struct
import subprocess
import unittest

import pymupdf
from PIL import Image

import test_pdf as core
from test_linear_layout import layout, obj
from test_linearization_hints import column
import test_validation as diag


def article(modern=True,outline=False,depth=1):
    # First page 2 is purposely expensive to receive. A link and the two
    # beads on pages 1 and 3 can be used without opening that page.
    def page(body):
        return b"<< /Type /Page /Parent 10 0 R /MediaBox [0 0 120 90] "+body+b" >>"
    first = [
        obj(18,page(b"/Resources << >> /Contents 19 0 R")),
        obj(19,core.stream(b"0 1 1 rg 0 0 120 90 re f"+b" "*77000))]
    one = [
        obj(1,page(b"/Resources << /XObject << /Tile 6 0 R >> >> /Annots [2 0 R] /B [3 0 R] /Contents [4 0 R 5 0 R]")),
        obj(2,b"<< /Type /Annot /Subtype /Link /Rect [10 10 35 40] /Border [0 0 0] /Dest [7 0 R /Fit] >>"),
        obj(3,b"<< /Type /Bead /P 1 0 R /T 17 0 R /N 8 0 R /V 8 0 R /R [5 10 35 40] >>"),
        obj(4,core.stream(b"q 1 0 0 rg 0 0 120 90 re f")),
        obj(5,core.stream(b"0 1 0 rg 0 0 70 90 re f Q q 50 0 0 90 70 0 cm /Tile Do Q")),
        obj(6,core.stream(b"\x00\x00\xff"*50000,
              b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB /Width 500 /Height 100 /BitsPerComponent 8"))]
    three = [
        obj(7,page(b"/Resources << >> /B [8 0 R] /Contents 9 0 R")),
        obj(8,b"<< /Type /Bead /P 7 0 R /T 17 0 R /N 3 0 R /V 3 0 R /R [30 10 55 40] >>"),
        obj(9,core.stream(b"1 0 1 rg 0 0 120 90 re f"))]
    if outline:
        first += [obj(20,b"<< /Type /Outlines /First 21 0 R /Last 21 0 R >>"),
                  obj(21,b"<< /Title (Section) /Parent 20 0 R /SE 13 0 R /Dest [7 0 R /Fit] >>")]
    if outline and depth>1:
        first[2:] = [obj(20,b"<< /Type /Outlines /First 21 0 R /Last 21 0 R /Count %d >>" % depth)]
        for index in range(depth):
            number = 21+index
            rest = depth-index-1
            children = (b"/First %d 0 R /Last %d 0 R /Count %d" %
                        (number+1,number+1,rest)) if rest else b""
            first.append(obj(number,b"<< /Title (Part) /Parent %d 0 R " % (number-1) +
                             children + b" /Dest [7 0 R /Fit] >>"))
    sections = [first,one,three]
    sizes = [sum(map(len,g)) for g in sections]
    tree = obj(10,b"<< /Type /Pages /Count 3 /Kids [1 0 R 18 0 R 7 0 R] >>")
    info = obj(11,b"<< /Title (Route) >>")
    destinations = obj(12,b"<< /Names [(end) [7 0 R /Fit]] >>")
    legacy = obj(13,b"<< /middle [18 0 R /Fit] >>")
    names = b"/Dests 13 0 R /Names << /Dests 12 0 R >>"
    if outline:
        names = b"/PageMode /UseOutlines /Outlines 20 0 R /StructTreeRoot 12 0 R"
        destinations = obj(12,b"<< /Type /StructTreeRoot /K 13 0 R >>")
        legacy = obj(13,b"<< /Type /StructElem /S /Document /P 12 0 R /Pg 7 0 R >>")
    primary = 21+depth if outline else 20
    positions = [0]*(primary+1)
    total = length = main = boundary = 0
    # Numbers 1-13 are in the main index. Opening objects precede page 2.
    for _ in range(5):
        body = bytearray(core.HEADER if not modern else core.HEADER.replace(b"1.7",b"2.0"))
        def put(i,b):
            positions[i]=len(body)
            body.extend(b)
        def xref(start,count):
            return b"".join(b"%010d 00000 n \n"%n for n in positions[start:start+count])
        put(14,obj(14,b"<< /Linearized 1 /L %010d /H [%010d %010d] /O 18 /E %010d /N 3 /T %010d /P 1 >>"%
                   (total,positions[primary],length,boundary,main+9)))
        front = len(body)
        body += b"xref\n14 %d\n"%(primary-13)+xref(14,primary-13)
        body += b"trailer\n<< /Size %d /Root 15 0 R /ID [<11223344556677889900aabbccddeeff> <11223344556677889900aabbccddeeff>] /Prev %010d >>\n"%(primary+1,main)
        put(15,obj(15,b"<< /Type /Catalog /Pages 10 0 R /Threads 16 0 R /OpenAction [18 0 R /Fit] "
                    +names+b" >>"))
        put(16,obj(16,b"[17 0 R]"))
        put(17,obj(17,b"<< /Type /Thread /F 3 0 R /I 11 0 R >>"))
        at = len(body)
        tail = at+sum(sizes)
        counts = [len(g) for g in sections]
        offsets = [len(first[0]),sum(map(len,one[:3])),len(three[0])+len(three[1])]
        content = [len(first[1]),len(one[3])+len(one[4]),len(three[2])]
        width = max(3, (max(counts)-min(counts)).bit_length())
        packet = struct.pack(">IIHIHIHIHHHHH", min(counts),at,width,min(sizes),18,0,16,0,18,0,0,0,4)
        packet += column(width,[c-min(counts) for c in counts])+column(18,[s-min(sizes) for s in sizes])
        packet += column(16,offsets)+column(18,content)
        attrs = b"/S %d "%len(packet)
        packet += struct.pack(">IIIIHIH",0,0,len(first),len(first),0,0,18)+column(18,[len(x) for x in first])+column(1,[0]*len(first))
        attrs += b"/A %d "%len(packet)
        packet += struct.pack(">IIII",11,tail+len(tree),1,len(info))
        attrs += (b"/C %d " if outline else b"/E %d ")%len(packet)
        packet += struct.pack(">IIII",12,tail+len(tree)+len(info),2,len(destinations)+len(legacy))
        if outline:
            packet += struct.pack(">IH",0,0)
            attrs += b"/O %d "%len(packet)
            packet += struct.pack(">IIII",20,at+len(first[0])+len(first[1]),depth+1,sum(map(len,first[2:])))
        hint = obj(primary,core.stream(packet,attrs))
        length = len(hint)
        put(primary,hint)
        for start,g in zip((18,1,7),sections):
            for i,chunk in enumerate(g):
                put(start+i,chunk)
            if start==18:
                boundary=len(body)
        for i,b in enumerate((tree,info,destinations,legacy)):
            put(i+10,b)
        main=len(body)
        body += b"xref\n0 14\n0000000000 65535 f \n"+xref(1,13)
        body += b"trailer\n<< /Size 14 >>\nstartxref\n%d\n%%%%EOF\n"%front
        total=len(body)
    return bytes(body)


class TestLinearSession(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def session(self,data,pages,*args,offset=0,status=0):
        self.source.write_bytes(b" "*offset+data)
        out = self.out / str(len(list(self.out.glob("*"))))
        result = subprocess.run([*core.CHECK,"preview-session",self.source,out,pages,*args,f"--offset={offset}"],
                                capture_output=True,timeout=60)
        self.assertEqual(result.returncode,status,result.stderr or result.stdout[:100])
        self.assertEqual(self.source.read_bytes(),b" "*offset+data)
        if status:
            return
        r = json.loads(result.stdout)
        self.images = out
        self.assertTrue(r["Closed"])
        self.assertEqual(r["Position"],offset)
        self.assertEqual(r["BytesRead"],sum(x["Length"] for x in r["Reads"]))
        self.assertEqual(len(r["Reads"]),r["RangeRequests"])
        prev = 0
        for request in sorted(r["Reads"],key=lambda x:x["Offset"]):
            self.assertGreaterEqual(request["Offset"],prev,request)
            prev = request["Offset"]+request["Length"]
            self.assertLessEqual(prev,len(data))
        with pymupdf.open(stream=data,filetype="pdf") as control:
            self.assertFalse(control.is_repaired)
            for record in r["Results"]:
                number = record["Number"]
                with Image.open(out/record["Image"]) as im:
                    want = control[number-1].get_pixmap().samples
                    self.assertTrue(im.convert("RGB").tobytes()==want, (number,im.size))
        return r

    def test_seek_to_arbitrary_page_without_first_page_content(self):
        for modern in (False,True):
            source = article(modern)
            self.validate(source)
            report = self.session(source,"3,3",offset=517)
            self.assertLess(report["BytesRead"],2300)
            a,b = report["Results"]
            self.assertEqual(a["Plan"][0]["Purpose"],"Index")
            self.assertEqual(a["Plan"][0]["Length"],60)
            self.assertEqual(a["BytesRead"],b["BytesRead"])
            self.assertEqual(b["Plan"],[])
            # Not even one byte of page 2's lengthy content stream.
            begin,end = source.index(b"\n19 0 obj\n")+700, source.index(b"\n1 0 obj\n")
            self.assertTrue(all(x["Offset"]+x["Length"]<=begin or x["Offset"]>=end for x in report["Reads"]))

    def test_page_and_shared_ranges_only_once(self):
        for order in ["before","between","after"]:
            source = layout(large=True,order=order,marker=None)
            r = self.session(source,"1,3,1")
            a,b,again = r["Results"]
            self.assertLess(a["BytesRead"],len(source)//8)
            self.assertEqual([x["SharedGroup"] for x in a["Plan"] if x["Purpose"]=="Shared"],[2])
            self.assertFalse(any(x["SharedGroup"] is not None for x in b["Plan"]))
            self.assertEqual(b["BytesRead"],again["BytesRead"])
            self.assertEqual(again["Plan"],[])

    def test_fraction_positions_schedule_resources(self):
        source = layout(large=True)
        for page in [1,3]:
            plan = self.session(source,str(page))["Results"][0]["Plan"]
            blocks = [x for x in plan if x["Purpose"]!="Index"]
            self.assertEqual([x["Purpose"] for x in blocks],["Page","Shared","Page"])
            self.assertEqual(blocks[0]["Offset"]+blocks[0]["Length"],blocks[2]["Offset"])
            at = source.index(b"\n%d 0 obj\n"%(page+1))+1
            if page==1:
                self.assertEqual(blocks[2]["Offset"],at)
            else:
                self.assertGreater(blocks[2]["Offset"]-at,14000)

    def test_interaction_and_thread_before_images(self):
        for modern in (False,True):
            r = self.session(article(modern),"1,3,1","--navigate","--progress")
            self.assertEqual((r["Named"],r["Legacy"],r["Bead"],r["ThreadPage"]),(3,2,3,1))
            one,three,reuse = r["Results"]
            ready = one["Stages"][0]
            self.assertEqual(ready["Stage"],"Interaction")
            self.assertLess(ready["BytesRead"],2500)
            self.assertEqual(ready["Links"],[{"Rect":[10,10,35,40],"Page":3}])
            a = ready["Beads"][0]
            b = three["Stages"][0]["Beads"][0]
            self.assertEqual((a["ObjectNumber"],a["Next"],a["NextPage"]),(3,8,3))
            self.assertEqual((b["ObjectNumber"],b["Previous"],b["PreviousPage"]),(8,3,1))
            self.assertEqual(three["BytesRead"],reuse["BytesRead"])

    def test_incremental_replay_preserves_paint_order(self):
        for modern in (False,True):
            r = self.session(article(modern),"1","--progress")
            row = r["Results"][0]
            ready,a,b = row["Stages"]
            self.assertIsNone(ready["Image"])
            self.assertEqual([a["Stage"],b["Stage"]],["Content","Content"])
            self.assertLess(a["BytesRead"],b["BytesRead"])
            self.assertLess(b["BytesRead"],row["BytesRead"]-150000)
            def pair(record):
                with Image.open(self.images/record["Image"]) as image:
                    rgb = image.convert("RGB")
                    return [rgb.getpixel((x,40)) for x in (20,100)]
            red,green,blue = (255,0,0),(0,255,0),(0,0,255)
            self.assertEqual(pair(a),[red,red])
            self.assertEqual(pair(b),[green,red])
            self.assertEqual(pair(row),[green,blue])

    def test_lifetime_reentry_cancellation_and_changed_length(self):
        r = self.session(article(),"1,1","--contract",offset=105)
        self.assertTrue(all(r[k] for k in ("Cancelled","Reentry","Changed","Closed")))
        self.assertEqual(r["Results"][0]["BytesRead"],r["Results"][1]["BytesRead"])

    def test_stale_data_never_produces_preview(self):
        for source in [article()+b"\n% appended\n", layout(fault="stale"), core.pdf()]:
            self.session(source,"1",status=3)

    def test_open_outline_structure_target_belongs_to_the_logical_section(self):
        for modern in False,True:
            # F.3.7 includes the visible outline hierarchy. F.3.10 assigns
            # its SE targets to logical structure in the later section.
            data = article(modern,outline=True)
            self.validate(data)
            self.validate(layout(modern=modern,fault="dependency"),"LinearDependency")

    def test_deep_linearized_outline_checks_each_node(self):
        for modern in False, True:
            data = article(modern,outline=True,depth=512)
            self.validate(data)
            self.assertTrue(self.report["Completed"])
            # Same addresses but a closed document outline belongs in part 9.
            moved = data.replace(b"/UseOutlines", b"/UseNone    ", 1)
            self.validate(moved, "LinearOutlineOrder")
            nodes = {item["ObjectNumber"] for item in self.report["Issues"]
                     if item["Code"] == "LinearOutlineOrder"}
            self.assertIn(532, nodes)

    def test_multiple_readable_hint_placements(self):
        from test_linearization_hints import linear
        for doc in (layout(order="after",indirect=True),layout(order="before",indirect=True),
                    linear(split=True,compress=True),linear(split=False,modern=False)):
            self.session(doc,"2,1,3,2","--progress")
