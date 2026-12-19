"""Rebuild local navigation without retaining the source object graph."""
from io import BytesIO
import json
import subprocess
import unittest

import pypdf
from pypdf.generic import IndirectObject,NullObject
import pymupdf as mu

import test_pdf as core
import test_document as doc


def as_pdf(parts,modern=False):
    data = core.pdf(b"q Q",parts)
    if modern:
        ident = b"<00112233445566778899aabbccddeeff>"
        data = data.replace(b"%PDF-1.7",b"%PDF-2.0").replace(
            b"/Root 1 0 R >>",b"/Root 1 0 R /ID ["+ident+ident+b"] >>")
    return data


def pages(numbers):
    return b"<< /Type /Pages /Kids ["+b" ".join(b"%d 0 R"%n for n in numbers)+(
        b"] /Count %d /MediaBox [0 0 120 90] >>"%len(numbers))


def link(dest,more=b"",box=b"10 10 30 30"):
    return b"<< /Subtype /Link /Rect ["+box+b"] /Border [0 0 0] "+dest+b" "+more+b" >>"


def leaf(*items,more=b""):
    return doc.page(b"/Resources << >> /Annots ["+b" ".join(items)+b"] "+more)


def resolved(read,view):
    view = view.get_object()
    index = {p.indirect_reference.idnum:i for i,p in enumerate(read.pages,1)}
    return [index[view[0].idnum],view[1].removeprefix("/"),
            *(None if isinstance(x,NullObject) else float(x) for x in view[2:])]


class TestNavigationCopy(unittest.TestCase):
    setUp = core.TestImport.setUp

    def export(self,source,order=None,modern=False,navigation=True,refuse=False):
        self.source.write_bytes(source)
        target = self.out / f"nav-{len(list(self.out.glob('nav-*.pdf')))}.pdf"
        args = [*core.CHECK,"static-copy",self.source,target]
        if modern:
            args.append("--pdf20")
        if navigation:
            args.append("--navigation")
        if order:
            args.extend(["--pages",",".join(map(str,order))])
        run = subprocess.run(args,capture_output=True,timeout=90)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertEqual(run.returncode,2 if refuse else 0,run.stderr[:300])
        if refuse:
            self.assertFalse(target.exists())
            return
        self.last_copy = target
        data = target.read_bytes()
        for marker in (b"/JavaScript",b"/OpenAction",b"/SubmitForm",b"/Launch",b"/GoToR",b"/URI ",b"DO_NOT_EXPORT"):
            self.assertNotIn(marker,data)
        report = core.probe("validate", target, timeout=90)
        self.assertEqual(report.returncode,0,report.stdout[:670])
        self.assertTrue(json.loads(report.stdout)["Completed"])
        with mu.open(target) as copy:
            self.assertFalse(copy.is_repaired)
        from navigation_audit import inspect_navigation
        read = pypdf.PdfReader(BytesIO(data),strict=True)
        inspect_navigation(read)
        return read

    def test_keep_both_name_spaces_and_only_selected_local_targets(self):
        names = (b"<< /Dests << /Names [<0041> [5 0 R /Fit] (A) [3 0 R /FitB] (Gone) [6 0 R /Fit] "
                 b"(Other) << /S /GoToR /D [3 0 R /Fit] /F (DO_NOT_EXPORT) >> "
                 b"<FEFF0041> << /S /GoTo /D [5 0 R /XYZ 1 4 null] /Next << /S /Launch /F (DO_NOT_EXPORT) >> >>"
                 b"] >> /JavaScript << /Names [(Startup) << /S /JavaScript /JS (DO_NOT_EXPORT) >>] >> >>")
        source = as_pdf({1:doc.catalog(b"/Names "+names+b" /Dests 7 0 R"),2:pages([3,5,6]),
            3:leaf(*(link(b"/Dest "+key) for key in (b"/A",b"(A)",b"<0041>",b"<FEFF0041>",b"(Gone)",b"(Other)",b"/Gone"))),
            5:leaf(),6:leaf(),7:b"<< /A [5 0 R /FitH null] /Gone [6 0 R /Fit] /X#20Y [3 0 R /FitV 23] >>"})
        for modern in (False,True):
            read = self.export(source,[2,1],modern)
            root = read.root_object
            self.assertEqual(root["/Names"].keys(),{"/Dests"})
            self.assertEqual(root["/Dests"].keys(),{"/A","/X Y"})
            self.assertEqual(resolved(read,root["/Dests"]["/A"]),[1,"FitH",None])
            self.assertEqual(resolved(read,root["/Dests"]["/X Y"]),[2,"FitV",23])
            values = root["/Names"]["/Dests"]["/Names"]
            self.assertEqual([x.original_bytes for x in values[::2]],[b"\0A",b"A",b"\xfe\xff\0A"])
            self.assertTrue(all(isinstance(ref,IndirectObject) for ref in values[1::2]))
            named = [[1,"Fit"],[2,"FitB"],[1,"XYZ",1,4,None]]
            self.assertEqual([resolved(read,x) for x in values[1::2]],named)
            page = read.pages[1]
            links = [x.get_object() for x in page["/Annots"]]
            self.assertEqual([resolved(read,x["/Dest"]) for x in links],[[1,"FitH",None],named[1],named[0],named[2]])
            self.assertTrue(all(x.raw_get("/P")==page.indirect_reference for x in links))
        bare = self.export(source,navigation=False)
        self.assertNotIn("/Names",bare.root_object)
        self.assertNotIn("/Dests",bare.root_object)
        self.assertTrue(all("/Annots" not in p for p in bare.pages))

    def test_preserve_label_styles_start_and_blank_prefix_across_selection(self):
        ids = [3]+list(range(5,14))
        roman = b"<< /S /r /St 3 /P <FEFF00A70020> >>"
        labels = (b"/PageLabels << /Nums [0 "+roman+b" 4 << /S /A /St 25 >> 7 << /P (Plate) >> 9 << >>] >>")
        parts = {1:doc.catalog(labels),2:pages(ids)}
        parts.update({i:leaf() for i in ids})
        source = as_pdf(parts)
        for modern in (False,True):
            read = self.export(source,[7,5,6,9,10,2,3,1],modern)
            tree = read.root_object["/PageLabels"]
            entries = tree["/Nums"]
            self.assertEqual([int(n) for n in entries[::2]],[0,1,3,4,5,7])
            self.assertEqual([e.get("/S") for e in entries[1::2]],["/A","/A",None,None,"/r","/r"])
            self.assertEqual([int(e.get("/St",1)) for e in entries[1::2]],[27,25,1,1,4,3])
            self.assertEqual(entries[5]["/P"],"Plate")
            self.assertTrue(all(isinstance(ref,IndirectObject) for ref in entries[1::2]))
            self.assertEqual(entries[7].get_object(),{})
            self.assertEqual(entries[9]["/P"],"§ ")
            self.assertNotIn("/Limits",tree)
            self.assertEqual(read.page_labels[:4],["AA","Y","Z","Plate"])
        self.assertNotIn("/PageLabels",self.export(source,navigation=False).root_object)

    def test_duplicate_keys_ambiguous_destinations_and_foreign_owner_are_dropped(self):
        source = as_pdf({1:doc.catalog(b"/Names << /Dests << /Names [(x) [3 0 R /Fit] (x) [5 0 R /Fit]] >> >>"),
            2:pages([3,5]),5:leaf(),3:leaf(
            link(b"/Dest (x)"),link(b"/Dest [3 0 R /Fit]",b"/P 5 0 R"),
            link(b"/Dest [3 0 R /Fit]",b"/A << /S /Launch /F (DO_NOT_EXPORT) >>"),
            link(b"/A << /S /GoTo /D [3 0 R /Fit] /F (DO_NOT_EXPORT) >>"),
            link(b"/Dest [3 0 R /XYZ 2 null]"),link(b"/Dest [3 0 R /XYZ (a) null 2]"),
            link(b"/Dest [3 0 R /XYZ null null -1]"),link(b"/Dest [3 0 R /FitR 1 0 1 2]"),
            link(b"/Dest [3 0 R /FitH 99 0 R]"),link(b"/Dest [3 0 R /FitV 4 5]"),
            link(b"/Dest [3 0 R /FitB]",b"/P 3 0 R"))})
        read = self.export(source)
        self.assertNotIn("/Names",read.root_object)
        ok, = read.pages[0]["/Annots"]
        self.assertEqual(resolved(read,ok.get_object()["/Dest"]),[1,"FitB"])

    def test_multi_level_trees_have_exact_bounds_and_selected_destinations(self):
        count = 4100
        pairs = b" ".join(b"(%05d) [%d 0 R /Fit]"%(i,3 if i%2 else 5) for i in range(count))
        ids = [3]+list(range(5,138))
        numbers = b" ".join(b"%d << /P (p-%03d) >>"%(i,i+1) for i in range(len(ids)))
        parts = {1:doc.catalog(b"/Names << /Dests << /Names ["+pairs+b"] >> >> /PageLabels << /Nums ["+numbers+b"] >>"),
                 2:pages(ids)}
        parts.update({i:leaf() for i in ids})
        read = self.export(as_pdf(parts),list(reversed(range(1,len(ids)+1))),True)
        def walk(node,field,depth=0):
            if depth==0:
                self.assertNotIn("/Limits",node)
            if "/Kids" in node:
                self.assertNotIn(field,node)
                rows = []
                for child in node["/Kids"]:
                    self.assertIsInstance(child,IndirectObject)
                    rows.extend(walk(child.get_object(),field,depth+1))
            else:
                pairs = node[field]
                self.assertLessEqual(len(pairs),128)
                self.assertTrue(all(isinstance(ref,IndirectObject) for ref in pairs[1::2]))
                rows = [(key,ref.get_object()) for key,ref in zip(pairs[::2],pairs[1::2],strict=True)]
            if depth:
                self.assertEqual(list(node["/Limits"]),[rows[0][0],rows[-1][0]])
            return rows

        tree = read.root_object["/Names"]["/Dests"]
        self.assertIn("/Kids",tree["/Kids"][0].get_object())
        items = walk(tree,"/Names")
        self.assertEqual([x[0] for x in items],[f"{i:05d}" for i in range(count)])
        a,b = read.pages[-1].indirect_reference,read.pages[-2].indirect_reference
        self.assertTrue(all(v[0]==(a if i%2 else b) and v[1]=="/Fit" for i,(_,v) in enumerate(items)))
        labels = walk(read.root_object["/PageLabels"],"/Nums")
        self.assertEqual([key for key,v in labels],list(range(len(ids))))
        self.assertEqual([v["/P"] for key,v in labels],[f"p-{i:03d}" for i in range(len(ids),0,-1)])

    def test_rebuild_nested_outline_beyond_the_old_48_level_cutoff(self):
        def deep(count):
            parts = {1:doc.catalog(b"/Outlines 5 0 R"),3:leaf(),5:b"<< /Type /Outlines /First 6 0 R /Last 6 0 R /Count %d >>"%count}
            for i in range(count):
                next_id = 7+i
                child = (b"/First %d 0 R /Last %d 0 R /Count %d"%(next_id,next_id,count-i-1)
                         if i+1<count else b"/Dest [3 0 R /FitH null]")
                parts[i+6] = b"<< /Parent %d 0 R /Title (Part-%d) "%(5+i,i)+child+b" >>"
            return as_pdf(parts)
        read = self.export(deep(73),modern=True)
        head = read.root_object["/Outlines"]
        for i in range(73):
            self.assertEqual(head["/Count"],73-i)
            self.assertEqual(head.raw_get("/First"),head.raw_get("/Last"))
            parent = head.indirect_reference
            head = head["/First"]
            self.assertEqual(head.raw_get("/Parent"),parent)
            self.assertEqual(head["/Title"],f"Part-{i}")
            self.assertNotIn("/Prev",head)
            self.assertNotIn("/Next",head)
        self.assertNotIn("/Count",head)
        self.assertEqual(resolved(read,head["/Dest"]),[1,"FitH",None])
        # A long ancestry is valid, including the first depth an older exporter refused.
        tail = self.export(deep(100),modern=True).root_object["/Outlines"]
        for _ in range(100):
            tail = tail["/First"]
        self.assertEqual(tail["/Title"],"Part-99")

    def test_clockwise_concave_z_order_and_rect_fallback(self):
        normal = [10,10,30,10,30,30,10,30]
        concave = [10,10,30,10,16,16,10,30]
        choices = [
            (normal,normal),
            ([30,10,10,10,10,30,30,30],normal),
            ([10,30,30,30,10,10,30,10],normal),
            ([10,10,30,10,10,30,30,30],normal),
            (concave,concave),
            ([10,30,16,16,30,10,10,10],[16,16,10,30,10,10,30,10]),
            (normal+[10,10,12,10,23,10,12,20],None),
            ([10,10,30,10,30,10,10,30],None),
            ([10,10,30,30,10,30,30,10],None),
            (["null",10,30,10,30,30,10,30],None),
            ([0,10,30,10,30,30,10,30],None),
            (normal+normal,normal+normal)]
        source = as_pdf({3:leaf(*(link(b"/Dest [3 0 R /Fit]",b"/QuadPoints ["+
            b" ".join(str(x).encode() for x in coords)+b"]") for coords,_ in choices))})
        for modern in (False,True):
            read = self.export(source,modern=modern)
            for ref,(_,wanted) in zip(read.pages[0]["/Annots"],choices,strict=True):
                item = ref.get_object()
                self.assertEqual(item["/Rect"],[10,10,30,30])
                self.assertEqual(item.get("/QuadPoints"),wanted)

    def test_remap_named_actions_using_source_order_without_executing_follow_ups(self):
        def step(name):
            return link(b"/A << /S /Named /N /"+name+
                        b" /Next << /S /JavaScript /JS (DO_NOT_EXPORT) >> >>")
        source = as_pdf({2:pages([3,5,6,7]),3:leaf(step(b"PrevPage")),5:leaf(
            *(step(x) for x in (b"NextPage",b"PrevPage",b"FirstPage",b"LastPage",b"Print",b"Find"))),
            6:leaf(),7:leaf(step(b"NextPage"))})
        for order,shown in [([4,3,1,2],[2,3,3,1]),([2,4,3],[3,2]),([2],[])]:
            read = self.export(source,order)
            for i,page in enumerate(read.pages):
                actual = [resolved(read,x.get_object()["/Dest"]) for x in page.get("/Annots",[])]
                expected = [[n,"XYZ",None,None,None] for n in shown] if order[i]==2 else []
                self.assertEqual(actual,expected)

    def test_document_parts_are_reduced_to_selected_start_pages(self):
        from test_part_actions import data
        links = b" ".join(link(b"/A << /S /GoToDp /Dp %d 0 R >>"%i) for i in [9,10,11,3])
        source = data([(5,b"/DPart 9 0 R",b"/DPart 9 0 R /Annots ["+links+b"]")])
        for order,shown in [([3,2,1],[3,1]),([3,2],[1]),([2],[])]:
            read = self.export(source,order)
            self.assertNotIn("/DPartRoot",read.root_object)
            page = read.pages[order.index(2)]
            self.assertNotIn("/DPart",page)
            self.assertEqual([resolved(read,r.get_object()["/Dest"]) for r in page.get("/Annots",[])],
                             [[n,"XYZ",None,None,None] for n in shown])

    def test_structure_preference_and_rejection_of_unowned_structure(self):
        source = as_pdf({1:doc.catalog(b"/StructTreeRoot 6 0 R /MarkInfo << /Marked true >>"),
            2:pages([3,5]),5:leaf(),3:leaf(*(link(
                b"/A << /S /GoTo /D [3 0 R /Fit] /SD [%d 0 R /FitH 80] >>"%i) for i in [7,8,5])),
            6:b"<< /Type /StructTreeRoot /K [7 0 R] >>",
            7:b"<< /Type /StructElem /S /P /P 6 0 R /Pg 5 0 R /K 0 >>",
            8:b"<< /Type /StructElem /S /P /P 6 0 R /Pg 5 0 R /K 0 >>"},modern=True)
        for order,shown in [([2,1],[[1,"FitH",80],[2,"Fit"],[2,"Fit"]]),([1],[[1,"Fit"],[1,"Fit"]])]:
            read = self.export(source,order)
            self.assertNotIn("/StructTreeRoot",read.root_object)
            self.assertEqual([resolved(read,r.get_object()["/Dest"]) for r in read.pages[-1]["/Annots"]],shown)

    def test_tiny_coordinates_and_zoom_are_not_rounded_to_zero(self):
        source = as_pdf({3:leaf(link(b"/Dest [3 0 R /XYZ .00000000000001 -.00000000000002 .00000000000003]"))})
        for modern in (False,True):
            read = self.export(source,modern=modern)
            ref, = read.pages[0]["/Annots"]
            self.assertEqual(resolved(read,ref.get_object()["/Dest"]),[1,"XYZ",1e-14,-2e-14,3e-14])

    def test_all_destination_modes_and_axes(self):
        from navigation_copy_compare import generate,validate,VIEWS
        order = [2,0,3,1]
        for modern,unit in [(False,1.375),(True,192)]:
            data,items = generate(unit,not modern)
            read = self.export(data,[n+1 for n in order],modern)
            stats,worst = validate(self.last_copy,order,unit,items)
            self.assertEqual(stats["links"],16*len(VIEWS))
            self.assertEqual(stats["quads"],stats["links"])
            self.assertEqual(stats["destinations"],3*stats["links"])
            self.assertEqual(worst,0)
            self.assertTrue(all(float(p.get("/UserUnit",1))>1 for p in read.pages) if modern
                            else all(float(p.get("/UserUnit",1))==1 for p in read.pages))
