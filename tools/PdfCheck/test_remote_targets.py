"""12.6.4.3–7. Bind inert action data to a second, explicitly supplied document."""
import base64
import unittest

import test_pdf as core
import test_document as doc
import test_navigation_validation as nav
import test_validation as checks
import test_view_events as events
from test_part_actions import article
from test_appearance_iso import paint

REMOTE=b"/S /GoToR /F (PRIVATE) "
EMBED=b"/S /GoToE /D [0 /Fit] "


def target():
    return nav.pdf(b"/StructTreeRoot 6 0 R /Names << /Dests << /Names [<41> [3 0 R /FitH 5] "
        b"<feff0041> [5 0 R /FitV 43]] >> >> /Dests << /A [3 0 R /FitB] >>",
        extra={
            2:b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 120 90] >>",
            5:doc.page(b"/Resources << >>"),
            6:b"<< /Type /StructTreeRoot /K 7 0 R /IDTree << /Names [<fe0071> 8 0 R] >> >>",
            7:b"<< /Type /StructElem /S /Document /P 6 0 R /K 8 0 R >>",
            8:b"<< /Type /StructElem /S /P /ID <fe0071> /P 7 0 R /Pg 5 0 R /K 0 >>"},v20=True)


def members(modern):
    def spec(i):
        return b"<< /Type /Filespec /F (item.bin) /UF (item.bin) /EF << /F %d 0 R /UF %d 0 R >> >>"%(i,i)
    return nav.pdf(b"/Names << /EmbeddedFiles << /Names [<41> 6 0 R <feff0041> 7 0 R] >> "
        b"/Dests << /Names [<feff0041> [3 0 R /Fit]] >> >>",b"/Annots [5 0 R 11 0 R]",{
        5:b"<< /Subtype /Text /Rect [1 1 4 4] /NM (other) /AP << /N 10 0 R >> >>",
        6:spec(8),7:spec(9),
        8:core.stream(b"first",b"/Type /EmbeddedFile /Subtype /application#2Foctet-stream"),
        9:core.stream(b"second",b"/Type /EmbeddedFile /Subtype /application#2Foctet-stream"),
        10:paint(b"1 0 0"),
        11:b"<< /Subtype /FileAttachment /Rect [0 0 10 10] /FS 7 0 R /NM (Z) /AP << /N 10 0 R >> >>"},modern)


def actions(a,b,c,modern=True):
    return nav.pdf(b"/OpenAction << "+a+b" >>",b"/AA << /O << "+b+b" >> /C << "+c+b" >> >>",v20=modern)


class TestActionTargets(unittest.TestCase):
    setUp=core.TestImport.setUp
    replay=events.TestActivity.replay
    validate=checks.TestValidation.validate

    def choose(self,source,other,*steps,allow="GoToR,GoToE,Thread"):
        path=self.source.with_name("caller-selected.pdf")
        path.write_bytes(other)
        result=self.replay(source,"--target",str(path),*steps,allow=allow)
        self.assertEqual(path.read_bytes(),other)
        return result

    def test_remote_structure_view_and_page_fallback(self):
        main=REMOTE+b"/D [0 /Fit] /SD [<fe0071> /XYZ 13 null 1.5]"
        src=actions(main,REMOTE+b"/D [1 /FitV 4] /SD [(missing) /FitB]",REMOTE+b"/D [2 /Fit]")
        self.validate(src)
        _,selected,_,fallback,_,absent=self.choose(src,target(),"doc:OpenAction","resolve",
            "act:1:-:O","resolve","act:1:-:C","resolve")
        self.assertEqual([selected[k] for k in ("StructureObjectNumber","Page","Mode","Left","Top","Zoom")],
            [8,2,"XYZ",13,None,1.5])
        self.assertEqual([fallback[k] for k in ("Page","Mode","Left")],[2,"FitV",4])
        self.assertIsNone(absent)
        for alt in (nav.action(main,v20=False),nav.action(main.replace(b"1.5",b"-1"),v20=True)):
            _,fallback=self.choose(alt,target(),"doc:OpenAction","resolve")
            self.assertEqual((fallback["Page"],fallback["Mode"]),(1,"Fit"))

    def test_remote_name_keys_survive_text_collisions(self):
        for modern in (False,True):
            source=actions(REMOTE+b"/D (A)",REMOTE+b"/D <feff0041>",REMOTE+b"/D /A",modern)
            self.validate(source)
            _,ascii_view,_,utf_view,_,name=self.choose(source,target(),"doc:OpenAction","resolve",
                "act:1:-:O","resolve","act:1:-:C","resolve")
            self.assertEqual([(x["Page"],x["Mode"]) for x in (ascii_view,utf_view,name)],
                             [(1,"FitH"),(2,"FitV"),(1,"FitB")])
            self.assertEqual([x["DestinationName"] for x in self.received],["A"]*3)
            self.assertEqual([x["DestinationKey"] for x in self.received],["QQ==","/v8AQQ==",None])

    def test_embedded_selection_uses_byte_keys_and_annotation_index(self):
        for modern in (False,True):
            src=actions(EMBED+b"/T << /R /C /N <feff0041> >>",EMBED+b"/T << /R /C /P 0 /A 1 >>",
                EMBED+b"/T << /R /C /P <feff0041> /A <feff005a> >>",modern)
            self.validate(src)
            results=self.choose(src,members(modern),"doc:OpenAction","child:0","act:1:-:O","child:0","act:1:-:C","child:0")
            self.assertEqual(results[1::2],[[1],[1],[1]])
            a,b,c=(row["Targets"][0] for row in self.received)
            self.assertEqual(a["NameKey"],c["PageKey"])
            self.assertEqual(base64.b64decode(a["NameKey"]),bytes.fromhex("feff0041"))
            self.assertEqual((b["AnnotationIndex"],c["AnnotationName"]),(1,"Z"))

    def test_embedded_long_path_null_and_invalid_target(self):
        steps={i:b"<< /R /P /T %d 0 R >>"%(i+1) for i in range(5,261)}
        steps[261]=b"<< /R /C /N (A) /T 262 0 R >>"
        steps[262]=b"null"
        for modern in (False,True):
            source=nav.action(EMBED+b"/T 5 0 R",steps,modern)
            self.validate(source)
            _,parent,last=self.choose(source,members(modern),"doc:OpenAction","child:0","child:256")
            self.assertEqual((parent,last),([],[0]))
            self.assertEqual(len(self.received[0]["Targets"]),257)
            self.validate(nav.action(EMBED+b"/F (other.pdf) /T 5 0 R",{5:b"null"},modern))
            broken=nav.action(EMBED+b"/T << /R /C /P /A /A 0 >>",v20=modern)
            self.validate(broken,"EmbeddedTarget")
            blocked,=self.replay(broken,"doc:OpenAction",allow="GoToE")
            self.assertEqual(blocked["Blocked"],["GoToE"])
            self.assertEqual(self.received,[])

    def test_thread_resolution_on_authorised_file(self):
        thread=b"/S /Thread /F (PRIVATE) /D "
        for modern in (False,True):
            src=actions(thread+b"(A) /B 1",thread+b"0",thread+b"(missing)",modern)
            self.validate(src)
            _,second,_,first,_,missing=self.choose(src,article(modern=modern),
                "doc:OpenAction","resolve","act:1:-:O","resolve","act:1:-:C","resolve")
            self.assertEqual((second["Mode"],second["Left"],second["Top"]),("FitR",10,40))
            self.assertEqual((first["Page"],first["Bottom"]),(1,2))
            self.assertIsNone(missing)

    def test_launch_parameter_projection_never_launches(self):
        win=b"/S /Launch /NewWindow true /Win << /F (PRIVATE) /D <0081> /O (print) /P <00ff00> >>"
        for modern in (False,True):
            src=actions(win,win+b" /F (doc.pdf)",b"/S /Launch /Win << /F (PRIVATE) >>",modern)
            _,app,pdf,other,absent,_,one,two,_,ordinary=self.replay(src,"doc:OpenAction","launch:Win:Application",
                "launch:Win:Pdf","launch:Win:Document","launch:Mac:Pdf","act:1:-:O","launch:Win:Pdf","launch:Unix:Pdf",
                "act:1:-:C","launch:Win:Document",allow="Launch")
            self.assertEqual((app["Operation"],app["DirectoryBytes"],app["ParameterBytes"],app["NewWindow"]),
                ("launch",2,3,None))
            self.assertEqual((pdf["Operation"],pdf["NewWindow"],pdf["ParameterBytes"]),("print",True,None))
            self.assertIsNone(other["NewWindow"])
            self.assertIsNone(absent)
            self.assertEqual((one["Platform"],two["Platform"]),("F" if modern else "Win","F"))
            self.assertEqual((ordinary["Operation"],ordinary["ParameterBytes"]),("open",None))
