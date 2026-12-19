"""Tag layout in logical axes. No dependency on a rasterizer or fonts."""
import json
import unittest

import test_pdf as core
import test_document as doc
from test_associated import version2
from test_attribute_values import document
from test_tagged_reading import simple


def structure(nodes,modern=True,root=b"",extra=None):
    """Object 6 is the Document. The given order fixes the K hierarchy."""
    objects={1:doc.catalog(b"/StructTreeRoot 5 0 R"),3:doc.page(b"/Resources << >>"),
             5:b"<< /Type /StructTreeRoot /K 6 0 R "+root+b" >>",**(extra or {})}
    for obj,(parent,role,attr) in nodes.items():
        children=b" ".join(b"%d 0 R"%n for n,(p,_,_) in nodes.items() if p==obj)
        objects[obj]=(b"<< /S /"+role+b" /P %d 0 R "%parent+attr+
                      (b" /K ["+children+b"]" if children else b"")+b" >>")
    return version2(objects,b"") if modern else core.pdf(b"",objects)


def layout(case,data,**options):
    case.source.write_bytes(data)
    path=case.out/"layout.json"
    path.write_text(json.dumps(options),encoding="utf-8")
    result=core.probe("structure-layout", case.source, path, timeout=60)
    case.assertEqual(result.returncode,0,result.stderr.decode("utf-8","replace"))
    return json.loads(result.stdout)


def attrs(value,owner=b"Layout"):
    return b"/A << /O /"+owner+b" "+value+b" >>"


def box(x,y,w,h):
    return dict(Left=x,Top=y,Width=w,Height=h)


def run(obj,i=0,b=10,**metrics):
    return dict(Object=obj,Inline=i,Block=b,**metrics)


class TestStructureLayout(unittest.TestCase):
    setUp=core.TestImport.setUp

    def test_inheritance_class_and_format_specific_export_order(self):
        for modern in False,True:
            data=document(b"/C /Base /A [<< /O /Layout /StartIndent 3 >> "
                          b"<< /O /HTML-4.01 /StartIndent 4 /Hidden true >>]",
                b"/ClassMap << /Base [<< /O /Layout /StartIndent 1 /EndIndent 6 >> "
                b"<< /O /HTML-4.01 /StartIndent 2 /EndIndent 7 >>] >>",
                parent=attrs(b"/WritingMode /RlTb /Color [1 0 0] /SpaceAfter 12 /StartIndent 8"),modern=modern)
            for fmt,start,end in ((None,3,6),("HTML-4.01",4,7),("XML-1.00",3,6)):
                item,=layout(self,data,Format=fmt,Objects=[7],Attributes=[
                    "StartIndent","EndIndent","WritingMode","Color","SpaceAfter","Hidden"])["Elements"]
                self.assertEqual(item["Values"],dict(StartIndent=start,EndIndent=end,WritingMode="RlTb",
                    Color=[1,0,0],SpaceAfter=0,Hidden=True if start==4 else None))
                self.assertIsNone(item["Sources"]["StartIndent"]["ClassName"])
                self.assertEqual(item["Sources"]["EndIndent"]["ClassName"],"Base")
        data=document(b"/A << /O /NSO /NS 8 0 R /StartIndent 21 >>",root=b"/Namespaces [8 0 R]",
                      extra={8:b"<< /NS (urn:layout) >>"})
        item,=layout(self,data,Format="urn:layout",Objects=[7])["Elements"]
        self.assertEqual(item["Values"]["StartIndent"],21)
        self.assertEqual(item["Sources"]["StartIndent"]["Namespace"],"urn:layout")

    def test_role_context_block_inline_and_implicit_content(self):
        for modern in False,True:
            data=structure({6:(5,b"Document",b""),7:(6,b"Sect",b""),8:(7,b"Figure",b""),
                            9:(7,b"P",b""),10:(9,b"Figure",b""),11:(9,b"Span",attrs(b"/Placement /Block")),
                            12:(9,b"Span",b""),13:(9,b"Table",b"")},modern)
            rows=layout(self,data)["Elements"]
            self.assertEqual([x["Category"] for x in rows],["Group","Group","Block" if modern else "Inline",
                                "Block","Inline","Block","Inline","Block"])
            content=layout(self,simple(modern=modern))["Elements"][-1]
            self.assertEqual((content["MarkedContentId"],content["Category"]),(0,"Inline"))
        ns=b"/NS 8 0 R"
        rows=layout(self,structure({6:(5,b"Document",ns),7:(6,b"P",ns),9:(7,b"Sub",ns),
                           10:(9,b"Strong",ns),11:(7,b"Em",ns)},root=b"/Namespaces [8 0 R]",
                           extra={8:b"<< /NS (http://iso.org/pdf2/ssn) >>"}))["Elements"]
        self.assertEqual([x["Category"] for x in rows[2:]],["Inline"]*3)

    def test_all_progression_directions_and_column_repetition(self):
        nodes={6:(5,b"Document",b"")}
        modes=("LrTb","RlTb","LrBt","RlBt","TbLr","TbRl","BtLr","BtRl")
        for i,mode in enumerate(modes,7):
            nodes[i]=(6,b"Sect",attrs(b"/WritingMode /"+mode.encode()+b" /ColumnCount 3 "
                                       b"/ColumnGap [3 4 99] /ColumnWidths [20 30]"))
        result=layout(self,structure(nodes),Area=box(10,20,90,120))["Elements"][1:]
        names=dict(T="Top",B="Bottom",L="Left",R="Right")
        for mode,item in zip(modes,result,strict=True):
            with self.subTest(mode=mode):
                axes=item["WritingMode"]
                self.assertEqual([axes[k] for k in ("Start","End","Before","After")],
                                 [names[c.upper()] for c in mode])
                expected=[]
                for start,width in ((0,20),(23,30),(57,30)):
                    if mode[0]=="L": expected.append(box(10+start,20,width,120))
                    if mode[0]=="R": expected.append(box(100-start-width,20,width,120))
                    if mode[0]=="T": expected.append(box(10,20+start,90,width))
                    if mode[0]=="B": expected.append(box(10,140-start-width,90,width))
                self.assertEqual(item["Columns"],expected)

    def test_content_allocation_background_and_collapsed_spacing(self):
        data=structure({
            6:(5,b"Document",attrs(b"/WritingMode /RlTb")),7:(6,b"P",attrs(b"/SpaceBefore 40 /SpaceAfter 5")),
            8:(6,b"P",attrs(b"/SpaceBefore 8 /SpaceAfter 7 /StartIndent 2 /EndIndent 9 /Padding [1 2 -1 4]")),
            9:(6,b"P",attrs(b"/SpaceBefore 3 /SpaceAfter 50"))})
        result=layout(self,data,Area=box(10,20,100,200),Parent=6,Runs=[run(7),run(8),run(9)])
        self.assertEqual(result["Stack"]["BlockSize"],45)
        a,b,c=result["Stack"]["Boxes"]
        self.assertEqual(a["Allocation"],box(10,20,100,15))
        self.assertEqual(b["Content"],box(19,38,89,10))
        self.assertEqual(b["Allocation"],box(19,30,89,25))
        self.assertEqual(b["Background"],box(15,37,92,13))
        self.assertEqual(c["Allocation"],box(10,52,100,13))

    def test_float_edges_clearance_and_illustration_dimensions(self):
        data=structure({6:(5,b"Document",b""),7:(6,b"P",attrs(b"/StartIndent 4")),
                        8:(6,b"Figure",attrs(b"/Placement /Before /Height 5")),
                        9:(6,b"Figure",attrs(b"/Placement /Start /BBox [10 10 40 30]")),
                        10:(6,b"Figure",attrs(b"/Placement /End /Width 10 /Height 16")),
                        11:(6,b"P",attrs(b"/EndIndent 2")),12:(6,b"P",b"")})
        result=layout(self,data,Area=box(0,0,100,200),Parent=6,
                      Runs=[run(7),run(8),run(9),run(10),run(11,b=20),run(12)])
        self.assertEqual([b["Content"] for b in result["Stack"]["Boxes"]],[
            box(4,5,96,10),box(0,0,100,5),box(0,15,30,20),box(90,15,10,16),
            box(30,15,60,20),box(0,35,100,10)])

    def test_inline_baselines_justification_and_decoration_boundary(self):
        data=structure({6:(5,b"Document",b""),7:(6,b"P",attrs(b"/TextIndent -4 /TextAlign /Justify "
                            b"/LineHeight 12 /TextDecorationType /Underline /Color [.25 .5 1]")),
                        8:(7,b"Span",attrs(b"/BaselineShift 2")),9:(8,b"Span",attrs(b"/BaselineShift 1")),
                        10:(7,b"Figure",attrs(b"/Width 20 /Height 14 /BaselineShift -2 /Placement /Inline")),
                        11:(8,b"P",b"")})
        args=dict(Area=box(10,10,90,70),Parent=7,Runs=[run(9,12,10,FontSize=8,Baseline=9),run(10)])
        result=layout(self,data,Last=False,**args)
        line=result["Line"]
        self.assertEqual((line["BlockSize"],line["Baseline"]),(14,12))
        self.assertEqual([b["Content"] for b in line["Boxes"]],[box(6,10,12,12),box(80,10,20,14)])
        self.assertEqual(line["Boxes"][0]["Content"],line["Boxes"][0]["Allocation"])
        by_id={item["ObjectNumber"]:item for item in result["Elements"]}
        nested,inner=by_id[9],by_id[11]
        self.assertEqual(nested["Values"]["TextDecorationType"],"Underline")
        self.assertEqual(nested["Values"]["TextDecorationColor"],[.25,.5,1])
        self.assertEqual(inner["Values"]["TextDecorationType"],"None")
        self.assertEqual(inner["Values"]["LineHeight"],"Normal")
        self.assertEqual(layout(self,data,**args)["Line"]["Boxes"][1]["Content"],box(18,10,20,14))

    def test_table_overrides_borders_padding_and_child_alignment(self):
        data=structure({6:(5,b"Document",attrs(b"/TBorderStyle /Double /TPadding 4 /BorderThickness 2 "
                        b"/BorderColor [[0 .5 1] null [0 0 0] [1 0 0]]")),
                        7:(6,b"TD",attrs(b"/BlockAlign /Justify /InlineAlign /Center /Padding -1 "
                            b"/BorderStyle [/Solid /Dashed /None null]")),
                        8:(7,b"P",b""),9:(7,b"P",b""),10:(6,b"TH",b"")})
        result=layout(self,data,Area=box(0,0,100,100),Parent=7,Runs=[run(8,40),run(9,60)])
        cell=result["Elements"][1]
        self.assertEqual([(e["Style"],e["Padding"],e["Thickness"]) for e in cell["Edges"]],
            [("Solid",-1,2),("Dashed",-1,0),("None",-1,0),("None",-1,0)])
        last=result["Elements"][-1]
        self.assertEqual(last["Edges"][0],dict(Edge="Top",Style="Double",Padding=4,Thickness=2,Color=[0,.5,1]))
        self.assertEqual([x["Content"] for x in result["Stack"]["Boxes"]],[box(30,0,40,10),box(20,90,60,10)])

    def test_vertical_auto_and_explicit_glyph_rotation(self):
        data=structure({6:(5,b"Document",attrs(b"/WritingMode /TbRl")),7:(6,b"Span",b""),
                        8:(6,b"Span",attrs(b"/GlyphOrientationVertical -90")),
                        9:(6,b"Figure",attrs(b"/BBox [10 10 40 60]"))})
        _,a,b,c=layout(self,data)["Elements"]
        self.assertEqual(a["Orientation"],dict(Narrow=[90,0],Full=[0,0],Alternate=[0,1]))
        self.assertEqual(b["Orientation"],dict(Narrow=[-90,0],Full=[-90,0],Alternate=[-90,0]))
        self.assertEqual(c["Size"],dict(Inline=50,Block=30))
