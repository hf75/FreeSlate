"""Logical table geometry and header resolution in tagged documents."""
import unittest
import test_pdf as core
import test_tagged as tags
from test_structure_layout import attrs,box,layout,run,structure


def grid(rows,mode=b"LrTb",modern=True,table=b""):
    """Build a table with arbitrary binary IDs and optional explicit groups."""
    nodes={6:(5,b"Document",b""),7:(6,b"Table",attrs(b"/WritingMode /"+mode)+table)}
    ids=[]
    fresh=1+max(spec[0] for line in rows for spec in (line[1] if isinstance(line,tuple) else line))
    for line in rows:
        if isinstance(line,tuple):
            group,line=line
            parent=fresh
            fresh+=1
            nodes[parent]=(7,group,b"")
        else: parent=7
        r=fresh
        fresh+=1
        nodes[r]=(parent,b"TR",b"")
        for spec in line:
            obj,role,ident,values,*extra=spec
            named=b""
            if ident is not None:
                key=b"<"+ident.hex().encode()+b">"
                named=b"/ID "+key+b" "
                ids.append((ident,key+b" %d 0 R"%obj))
            attribute=attrs(values,b"Table") if values else b""
            nodes[obj]=(r,role,named+attribute+b" ".join(extra))
    idtree=(b"/IDTree << /Names ["+b" ".join(pair for _,pair in sorted(ids))+b"] >>") if ids else b""
    return structure(nodes,modern,idtree)


def th(n,id=None,value=b""):
    return n,b"TH",id,value


def td(n,value=b""):
    return n,b"TD",None,value


def headers(table):
    return {entry["ObjectNumber"]:[ref["ObjectNumber"] for ref in entry["Headers"]]
            for entry in table["Cells"]}


class TestStructureTable(unittest.TestCase):
    setUp=core.TestImport.setUp
    diagnostics=tags.TestTagged.diagnostics

    def table(self,data):
        return layout(self,data,Objects=[7])["Elements"][0]["Table"]

    def test_scoped_search_continues_past_incompatible_explicit_header(self):
        # The intervening row-only header 11 refers to 10. Neither may
        # enter, or stop, a search up the second column (EC3 issue 200).
        rows=[(b"THead",[th(8),th(9,None,b"/Short (FY)")]),
              (b"TBody",[th(10,b"\x00R"),th(11,None,b"/Scope /Row /Headers [<0052>]")]),
              (b"TFoot",[th(12),td(13)])]
        for mode in b"LrTb",b"RlTb",b"TbRl",b"BtLr":
            data=grid(rows,mode,table=b" /C /Info")
            table=self.table(data)
            self.assertEqual(headers(table)[13],[12,9])
            self.assertEqual(headers(table)[11],[10])
            self.assertEqual([x["Scope"] for x in table["Cells"]],["Both","Column","Row","Row","Row",None])
            self.assertEqual(table["Cells"][-1]["Headers"][-1]["Short"],"FY")
            self.assertEqual(self.diagnostics(data),set())

    def test_explicit_headers_transitive_and_lossless_binary_ids(self):
        a,b,c=b"\0\xff",b"\x80\x00",b"\x01"
        rows=[[th(8,a,b"/Scope /Row"),th(9,b,b"/Scope /Column /Headers [<01>]"),
               th(10,c,b"/Scope /Column")],
              [td(11),td(12,b"/Headers [<00ff> <8000>]"),td(13,b"/Headers []")]]
        for modern in False,True:
            data=grid(rows,modern=modern)
            self.assertEqual(self.diagnostics(data),set())
            table=self.table(data)
            self.assertEqual(headers(table)[12],[8,9,10])
            self.assertEqual(headers(table)[13],[])
            self.assertEqual([x["IdHex"] for x in table["Cells"][4]["Headers"]],["00FF","8000","01"])

    def test_bad_header_targets_order_and_cycles(self):
        for modern in False,True:
            row=[th(8,b"R",b"/Scope /Row"),th(9,b"C",b"/Scope /Column")]
            data=grid([row,[td(10,b"/Headers [(C) (R)]")]],modern=modern)
            self.assertEqual("structure.tableHeaderOrder" in self.diagnostics(data),modern)
            for ref in b"(absent)",b"(data)":
                data=grid([row,[(10,b"TD",b"data",b"/Headers ["+ref+b"]")]],modern=modern)
                self.assertIn("structure.tableHeader",self.diagnostics(data))
            cycle=grid([[th(8,b"A",b"/Headers [(B)]"),th(9,b"B",b"/Headers [(A)]")]],modern=modern)
            self.assertIn("structure.tableHeaderCycle",self.diagnostics(cycle))
            self.assertEqual(headers(self.table(cycle)),{8:[9],9:[8]})

    def test_spanning_cells_track_maxima_and_axis_transform(self):
        rows=[[th(8,None,b"/RowSpan 2"),th(9,None,b"/ColSpan 2")],
              [td(10),td(11)],[th(12),td(13),td(14)]]
        for modern in False,True:
            data=grid(rows,b"TbRl",modern)
            self.assertEqual(self.diagnostics(data),set())
            result,=layout(self,data,Objects=[7],Area=box(10,20,100,150),Runs=[
                run(8,12,16),run(9,60,10),run(10,10,8),run(11,30,7),
                run(12,13,5),run(13,20,7),run(14,20,9)])["Elements"]
            table=result["Table"]
            self.assertEqual((table["Rows"],table["Columns"]),(3,3))
            self.assertEqual([(x["Row"],x["Column"]) for x in table["Cells"]],
                             [(1,1),(1,2),(2,2),(2,3),(3,1),(3,2),(3,3)])
            self.assertEqual(headers(table)[10],[8,9])
            self.assertEqual(headers(table)[14],[12,9])
            self.assertEqual(result["Grid"],[box(92,20,18,13),box(100,33,10,60),
                box(92,33,8,25),box(92,58,8,35),box(83,20,9,13),box(83,33,9,25),box(83,58,9,35)])
        self.assertIn("structure.tableSpan",self.diagnostics(grid([[td(8,b"/RowSpan 2")]])))

    def test_header_stop_at_data_after_first_header_and_duplicate_elision(self):
        rows=[[th(8,b"A"),th(9,b"B"),td(10),th(11,b"C"),td(12),td(13)]]
        data=grid([[(o,r,i,v+b" /Scope /Row" if r==b"TH" else v) for o,r,i,v in rows[0]]])
        self.assertEqual(headers(self.table(data))[13],[11])
        data=grid([[th(8,b"A",b"/Scope /Row"),th(9,b"B",b"/Scope /Row /Headers [(A)]"),
                    td(10,b"/Headers [(B) (A)]")]])
        self.assertEqual(headers(self.table(data))[10],[9,8])
