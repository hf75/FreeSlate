"""Independent application examples for both editions, including the EC3 corrections."""
import json
import unittest

import test_document as doc
import test_fonts as fonts
import test_pdf as core
import test_tagged as tags
import test_validation as diag
from test_pdf_metadata import packet
from test_structure_layout import layout
from test_structure_lists import numbering
from test_tagged_reading import simple


def outlines(modern=True, closed=True):
    # With one closed child branch the root has five visible descendants.
    return diag.base(b"0 0 1 rg 0 0 60 60 re f", {
        1:doc.catalog(b"/Outlines 7 0 R /PageMode /UseOutlines"),
        2:b"<< /Type /Pages /Count 2 /Kids [3 0 R 5 0 R] /MediaBox [0 0 510 760] /Resources << >> >>",
        3:core.PAGE,
        5:core.PAGE.replace(b"4 0 R",b"6 0 R"),
        6:core.stream(b"1 0 0 rg 0 0 70 70 re f"),
        7:b"<< /Type /Outlines /First 8 0 R /Last 13 0 R /Count %d >>" % (5 if closed else 6),
        8:b"<< /Title (Topics) /Parent 7 0 R /First 9 0 R /Last 12 0 R /Next 13 0 R /Count %d >>" %
          (3 if closed else 4),
        9:b"<< /Title (Introduction) /Parent 8 0 R /Next 10 0 R /Dest [3 0 R /Fit] >>",
        10:b"<< /Title (Details) /Parent 8 0 R /Prev 9 0 R /Next 12 0 R /First 11 0 R /Last 11 0 R "
           b"/F 3 /C [.2 .4 .6] /Count %d /Dest [3 0 R /Fit] >>" % (-1 if closed else 1),
        11:b"<< /Title (Diagram) /Parent 10 0 R /Dest [5 0 R /Fit] >>",
        12:b"<< /Title (Notes) /Parent 8 0 R /Prev 10 0 R /Dest [3 0 R /Fit] >>",
        13:b"<< /Title (Credits) /Parent 7 0 R /Prev 8 0 R /Dest [5 0 R /Fit] >>"}, modern)


class TestAnnexExamples(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = fonts.FontTests.render
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate
    diagnostics = tags.TestTagged.diagnostics

    def test_six_outline_items_and_partial_expansion(self):
        for modern in False, True:
            for closed in True, False:
                data = outlines(modern,closed)
                self.validate(data)
                items = self.inspect(data)["Bookmarks"]
                self.assertEqual([x["Level"] for x in items],[0,1,1,2,1,0])
                self.assertEqual([x["Page"] for x in items],[None,1,1,2,1,2])
                self.assertEqual([x["ParentIndex"] for x in items],[None,0,0,2,0,None])
                self.assertEqual([x["HasChildren"] for x in items],[True,False,True,False,False,False])
                self.assertEqual([x["InitiallyOpen"] for x in items],[True,False,not closed,False,False,False])
                self.assertEqual([x["InitiallyVisible"] for x in items],[True,True,True,not closed,True,True])
                self.assertTrue(items[2]["Bold"] and items[2]["Italic"])
                self.assertEqual(items[2]["Color"],0x336699)
                self.assertEqual([x["Title"] for x in items],
                                 ["Topics","Introduction","Details","Diagram","Notes","Credits"])

    def test_minimal_page_with_empty_content(self):
        for modern in False, True:
            if modern:
                extra = {1:doc.catalog(b"/Metadata 5 0 R"),
                         5:core.stream(packet(attrs=b'xmp:CreatorTool="Example writer"'),
                                       b"/Type /Metadata /Subtype /XML")}
            else:
                # The informative 2008 example uses Count 0. Both normative
                # outline tables require omission for an empty root.
                extra = {1:doc.catalog(b"/Outlines 5 0 R"), 5:b"<< /Type /Outlines >>"}
                self.validate(diag.base(b"",extra | {5:b"<< /Type /Outlines /Count 0 >>"}),
                              "OutlineCount")
            data = diag.base(b"",extra,modern)
            self.validate(data)
            info = self.inspect(data)
            self.assertEqual(info["PageCount"],1)
            self.assertEqual(info["Bookmarks"],[])
            if modern:
                self.assertEqual(info["Creator"],"Example writer")
            self.assertEqual(self.render(data),"")
            self.assertEqual(self.pixels.getcolors(),[(120*90,(255,255,255))])

    def test_text_faces_and_corrected_underline(self):
        for modern in False, True:
            objects = {3:doc.page(b"/Resources << /Font << /A 5 0 R /B 6 0 R >> >>")}
            if modern:
                objects.update({1:doc.catalog(b"/Metadata 7 0 R"),
                                7:core.stream(packet(),b"/Type /Metadata /Subtype /XML")})
            for index,face in enumerate((b"Helvetica",b"Helvetica-Oblique")):
                options = b"/Encoding /MacRomanEncoding"
                if modern:
                    options = (b"/Encoding /WinAnsiEncoding /FirstChar 65 /LastChar 68 /Widths [667 667 722 722] "
                               b"/FontDescriptor %d 0 R" % (8+index))
                    objects[8+index] = (b"<< /Type /FontDescriptor /FontName /"+face+
                        b" /Flags %d /ItalicAngle %d /StemV 88 /CapHeight 718 /Ascent 718 /Descent -207 "
                        b"/FontBBox [-170 -225 1117 931] >>" % ((96,-12) if index else (32,0)))
                objects[5+index] = b"<< /Type /Font /Subtype /Type1 /BaseFont /"+face+b" "+options+b" >>"
            show = b"BT /A 24 Tf 12 35 Td (AB) Tj /B 24 Tf (CD) Tj ET"
            # EC3 #563 places the line width before the first path segment.
            underline = b" 1.2 w 44 31 m 78 31 l S" if modern else b""
            data = diag.base(show+underline,objects,modern)
            self.source.write_bytes(data)
            check = core.probe("validate", self.source, timeout=30)
            issues = json.loads(check.stdout)["Issues"]
            # Readers without these exact non-embedded fonts report substitution.
            self.assertIn(check.returncode,(0,3),issues)
            for issue in issues:
                self.assertEqual((issue["Code"],issue["Severity"]),("ReaderWarning","Limitation"))
                self.assertIn("Substituted font Helvetica",issue["Message"])
            self.assertEqual(self.render(data),"ABCD")
            self.assertEqual(len(self.page["Glyphs"]),4)
            self.assertAlmostEqual(self.page["Glyphs"][2]["X"],44.016,delta=.1)
            if modern:
                self.assertLess(min(self.pixels.getpixel((55,y))[0] for y in [58,59]),200)
                self.validate(diag.base(show+b" 44 31 m 78 31 l 1.2 w S",objects,True),"content.path.interrupted")
            else:
                self.assertEqual(self.pixels.getpixel((55,59)),(255,255,255))

    def test_graphic_paths_against_independent_raster(self):
        import pymupdf
        commands = (b"2 w 10 80 m 110 80 l S 6 w [10 10] 0 d 10 65 m 110 65 l S "
                    b"[] 0 d 4 w 1 0 0 RG 0 1 0 rg 10 10 40 40 re B "
                    b"0 0 1 RG 1 1 0 rg 60 10 m 60 65 110 65 110 10 c b")
        samples = {(15,10):(0,0,0),(15,25):(0,0,0),(26,25):(255,255,255),
                   (25,70):(0,255,0),(50,70):(255,0,0),(85,70):(255,255,0),
                   (85,80):(0,0,255),(85,33):(255,255,255)}
        for modern in False, True:
            data = diag.base(commands,v20=modern)
            self.validate(data)
            self.assertEqual(self.render(data),"")
            with pymupdf.open(stream=data,filetype="pdf") as reference:
                raster = reference[0].get_pixmap()
                for point,expected in samples.items():
                    self.assertEqual(raster.pixel(*point),expected,point)
                    self.assertEqual(self.pixels.getpixel(point),expected,point)

    def test_sixty_two_page_tree_counts_and_inheritance(self):
        # The two subtrees contain 36 and 26 pages. The last of the eleven
        # lower groups has just two children. Inherit boxes from each group.
        def children(indices):
            return b"/Kids ["+b" ".join(b"%d 0 R"%n for n in indices)+b"]"
        nodes = {2:b"<< /Type /Pages /Count 62 /Resources << >> /Kids [3 0 R 5 0 R] >>",
                 3:b"<< /Type /Pages /Count 36 /Parent 2 0 R "+children(range(6,12))+b" >>",
                 5:b"<< /Type /Pages /Count 26 /Parent 2 0 R "+children(range(12,17))+b" >>"}
        for n in range(6,17):
            start = 17 + 6*(n-6)
            kids = range(start,min(79,start+6))
            nodes[n] = (b"<< /Type /Pages /Parent %d 0 R /Count %d /MediaBox [0 0 %d 90] " %
                        (3 if n<12 else 5,len(kids),120+n) + children(kids) + b" >>")
            for p in kids:
                nodes[p] = b"<< /Type /Page /Parent %d 0 R /Contents 4 0 R >>" % n
        for modern in False, True:
            data = diag.base(b"",nodes,modern)
            self.validate(data)
            self.assertEqual(self.report["PagesExamined"],62)
            for page in [1,6,7,36,37,60,61,62]:
                info = self.inspect(data,str(page))
                self.assertEqual(info["Page"]["MediaBox"],[0,0,126+(page-1)//6,90])
            self.validate(data.replace(b"/Count 26",b"/Count 25"),"PageCount")

    @staticmethod
    def hierarchy(modern, table):
        # The six entries use siblings for nested groups, with captions,
        # explicit labels, and separate reference strings and leaders.
        group, item = (b"TOC",b"TOCI") if table else (b"L",b"LI")
        nodes = {6:(5,b"Document",b""),7:(6,group,b"" if table else numbering()),
                 8:(7,b"Caption",b""),9:(8,b"P",b"")}
        content = {9:b"Topics"}
        def entry(parent,label,name):
            n = max(nodes)+1
            nodes[n] = (parent,item,b"")
            nodes[n+1] = (n,b"Lbl",b"")
            content[n+1] = label
            for i,text in enumerate((name,b"...",b"8") if table else (name,)):
                nodes[n+2+i] = (n,b"Reference" if table else b"LBody",b"")
                content[n+2+i] = text
        def nested(parent):
            n = max(nodes)+1
            nodes[n] = (parent,group,b"" if table else numbering(b"LowerAlpha"))
            return n
        entry(7,b"1.",b"Orchard")
        a = nested(7)
        entry(a,b"a.",b"Apple")
        entry(a,b"b.",b"Pear")
        entry(7,b"2.",b"Wood")
        entry(7,b"3.",b"Meadow")
        entry(nested(7),b"a.",b"Flowers")
        refs = b" ".join(b"%d 0 R" % n for n in content)
        body = b""
        for mcid,(n,text) in enumerate(content.items()):
            parent,role,attr = nodes[n]
            nodes[n] = (parent,role,attr+b"/Pg 3 0 R /K %d"%mcid)
            body += (b"/"+role+b" << /MCID %d /ActualText ("%mcid+text+
                     b") >> BDC 1 %d 1 1 re f EMC\n" % (2*mcid))
        root = b"/ParentTree << /Nums [0 ["+refs+b"]] >>"
        entries = {1:doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >>"),
                   3:doc.page(b"/Resources << >> /StructParents 0"),
                   5:b"<< /Type /StructTreeRoot /K 6 0 R "+root+b" >>"}
        for n,(parent,role,attrs) in nodes.items():
            refs = b" ".join(b"%d 0 R"%c for c,(p,_,_) in nodes.items() if p == n)
            edges = b" /K ["+refs+b"]" if refs else b""
            entries[n] = b"<< /S /"+role+b" /P %d 0 R "%parent+attrs+edges+b" >>"
        return diag.base(body,entries,modern)

    def test_table_of_contents_in_the_default_namespace(self):
        for modern in False, True:
            data = self.hierarchy(modern,True)
            self.assertEqual(self.diagnostics(data),set())
            info = self.inspect(data)
            toc = info["Structure"][0]["Children"][0]
            self.assertEqual((toc["Role"],toc["Namespace"]),("TOC","http://iso.org/pdf/ssn"))
            self.assertEqual([x["Role"] for x in toc["Children"]],["Caption","TOCI","TOC","TOCI","TOCI","TOC"])
            nested = toc["Children"][2]["Children"]
            self.assertEqual(len(nested),2)
            self.assertEqual([x["Role"] for x in nested[0]["Children"]],["Lbl","Reference","Reference","Reference"])
            entries = info["LogicalText"].splitlines()
            self.assertEqual(len(entries),7,entries)
            for name,line in zip(["Topics","Orchard","Apple","Pear","Wood","Meadow","Flowers"],entries):
                self.assertIn(name,line)

    def test_explicit_parent_links_for_nested_lists(self):
        for modern in False, True:
            data = self.hierarchy(modern,False)
            self.assertEqual(self.diagnostics(data),set())
            groups = layout(self,data)["Lists"]
            self.assertEqual([(x["Level"],x["ParentList"],len(x["Items"])) for x in groups],
                             [(1,None,3),(2,7,2),(2,7,1)])
            for group in groups:
                for entry in group["Items"]:
                    self.assertEqual((len(entry["Labels"]),len(entry["Bodies"])),(1,1))
                    self.assertIsNone(entry["FallbackLabel"])
            changed = data.replace(b"/S /LI /P 7 0 R",b"/S /LI /P 8 0 R",1)
            self.assertIn("structure.parent",self.diagnostics(changed))

    def test_subdivision_lines_in_inline_context(self):
        labels = [b"Notes",b"North",b"East",b"South",b"West"]
        body = b""
        objects = {
            5:b"<< /Type /StructTreeRoot /K 6 0 R /Namespaces [13 0 R] "
              b"/ParentTree << /Nums [0 [7 0 R 9 0 R 10 0 R 11 0 R 12 0 R]] >> >>",
            6:b"<< /S /Document /NS 13 0 R /P 5 0 R /K [7 0 R 8 0 R] >>",
            7:b"<< /S /H1 /NS 13 0 R /Pg 3 0 R /P 6 0 R /K 0 >>",
            8:b"<< /S /P /NS 13 0 R /P 6 0 R /K [9 0 R 10 0 R 11 0 R 12 0 R] >>",
            13:b"<< /Type /Namespace /NS (http://iso.org/pdf2/ssn) >>"}
        for n,text in enumerate(labels):
            if n:
                objects[8+n] = b"<< /S /Sub /NS 13 0 R /P 8 0 R /Pg 3 0 R /K %d >>" % n
            body += ((b"/Sub" if n else b"/H1")+b" << /MCID %d /ActualText ("%n+text+
                     b") >> BDC 1 %d 2 2 re f EMC\n" % (80-n*10))
        data = simple(body,more=objects)
        self.assertEqual(self.diagnostics(data),set())
        info = self.inspect(data,"1","--assistive")
        self.assertEqual([x["Role"] for x in info["Structure"][0]["Children"][1]["Children"]],["Sub"]*4)
        for text in info["LogicalText"],info["AssistiveContent"]["Text"]:
            self.assertEqual(text.splitlines(),[s.decode() for s in labels])
