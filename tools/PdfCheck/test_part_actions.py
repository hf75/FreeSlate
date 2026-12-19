"""Document part trees, navigation owners and trigger dependencies."""
import json
import unittest

import test_pdf as core
import test_document as doc
from test_navigation_validation import pdf,action,outlines
import test_validation as checks


APPEARANCE=core.stream(b"",b"/Subtype /Form /BBox [0 0 1 1] /Resources << >>")


def data(modifications=(),modern=True):
    entries={
        1:doc.catalog(b"/DPartRoot 7 0 R /OpenAction << /S /GoToDp /Dp 10 0 R >>"),
        2:b"<< /Type /Pages /Kids [3 0 R 5 0 R 6 0 R] /Count 3 /MediaBox [0 0 120 90] >>",
        3:doc.page(b"/Resources << >> /DPart 9 0 R"),
        5:doc.page(b"/Resources << >> /DPart 9 0 R"),
        6:doc.page(b"/Resources << >> /DPart 10 0 R"),
        7:b"<< /Type /DPartRoot /DPartRootNode 8 0 R /RecordLevel 1 /NodeNameList [/Root /Record] >>",
        8:b"<< /Type /DPart /Parent 7 0 R /DParts [[9 0 R] [10 0 R]] /DPM << /Label (top) >> >>",
        9:b"<< /Type /DPart /Parent 8 0 R /Start 3 0 R /End 5 0 R /DPM 11 0 R >>",
        10:b"<< /Type /DPart /Parent 8 0 R /Start 6 0 R >>",
        11:b"<< /#C3#84rea [1.5 true << /Date (D:20250101) >>] >>"}
    for index,old,new in modifications:
        assert old in entries[index]
        entries[index]=entries[index].replace(old,new,1)
    return pdf(extra=entries,v20=modern)


def article(changes=(),modern=False):
    items={
        1:doc.catalog(b"/Threads 5 0 R /OpenAction << /S /Thread /D (A) /B 1 >>"),
        3:doc.page(b"/Resources << >> /B [7 0 R 8 0 R]"),
        5:b"[6 0 R]",
        6:b"<< /F 7 0 R /I << /Title (A) >> >>",
        7:b"<< /Type /Bead /T 6 0 R /N 8 0 R /V 8 0 R /P 3 0 R /R [1 2 3 4] >>",
        8:b"<< /N 7 0 R /V 7 0 R /P 3 0 R /R [10 20 30 40] >>"}
    for index,old,new in changes:
        assert old in items[index]
        items[index]=items[index].replace(old,new,1)
    return pdf(extra=items,v20=modern)


class TestPartActions(unittest.TestCase):
    setUp=core.TestImport.setUp
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate

    def test_document_parts_ranges_and_go_to_dp(self):
        self.validate(data())
        info=self.inspect(data(),"--event","1","document","OpenAction")
        self.assertEqual(info["OpenAction"]["Destination"]["Page"],3)
        self.assertEqual(info["ActionResults"][0]["Destination"]["Page"],3)
        root,first,last=info["DocumentParts"]
        self.assertEqual([x["ObjectNumber"] for x in (root,first,last)],[8,9,10])
        self.assertEqual((root["LevelName"],root["Record"],root["Start"]),("Root",False,None))
        self.assertEqual((first["Start"],first["End"],first["Group"],first["Record"]),(1,2,0,True))
        self.assertEqual((last["Start"],last["End"],last["Group"],last["Record"]),(3,3,1,True))
        self.assertIsNone(last["Metadata"])
        self.assertNotIn("Label",first["Metadata"])
        values=first["Metadata"]["\u00c4rea"]["Items"]
        self.assertEqual((values[0]["Number"],values[1]["Boolean"],values[2]["Properties"]["Date"]["Text"]),
                         (1.5,True,"D:20250101"))
        self.assertIsNone(self.inspect(data(modern=False))["OpenAction"]["Destination"])
        self.validate(data([(1,b"/Dp 10",b"/Dp 8")]),"ActionParameter")
        self.validate(data([(1,b"/Dp 10",b"/Dp 3")]),"ActionParameter")


    def test_part_target_must_be_an_indirect_reachable_part(self):
        for target in (b"",b"/Dp null",b"/Dp 3 0 R",b"/Dp 11 0 R",
                       b"/Dp << /Type /DPart /Parent 8 0 R /Start 6 0 R >>"):
            raw=data([(1,b"/Dp 10 0 R",target)])
            self.validate(raw,"ActionParameter")
            self.assertIsNone(self.inspect(raw)["OpenAction"]["Destination"])
        raw=data([(1,b"/Dp 10 0 R",b"/Dp 9 0 R")])
        self.assertEqual(self.inspect(raw)["OpenAction"]["Destination"]["Page"],1)

    def test_document_part_inverse_links_and_range_coverage(self):
        for index,old,new,code in [
            (3,b"/DPart 9",b"/DPart 10","page"),(5,b"/DPart 9 0 R",b"","page"),
            (7,b"/DPartRootNode 8 0 R",b"/DPartRootNode << >>","node"),
            (8,b"/Parent 7",b"/Parent 8","parent"),(8,b"[[9 0 R] [10 0 R]]",b"[9 0 R]","children"),
            (8,b"[[9 0 R] [10 0 R]]",b"[[9 0 R 8 0 R]]","repeated"),
            (8,b"[[9 0 R] [10 0 R]]",b"[[9 0 R 9 0 R]]","repeated"),
            (8,b"[[9 0 R] [10 0 R]]",b"[[10 0 R 9 0 R]]","order"),
            (8,b" [10 0 R]",b"","coverage"),(8,b"/DParts",b"/Start 3 0 R /DParts","range"),
            (10,b"/Start 6",b"/Start 5","order"),(9,b"/End 5",b"/End 3","range"),
            (9,b"/End 5",b"/End 8","range"),(9,b"/End 5 0 R",b"","order")]:
            with self.subTest(index=index,new=new):
                self.validate(data([(index,old,new)]),"part."+code)

    def test_document_part_xml_names_and_recursive_values(self):
        for index,old,new,code in [
            (7,b"/RecordLevel 1",b"/RecordLevel 1.0","recordLevel"),
            (7,b"/RecordLevel 1",b"/RecordLevel 2","recordLevel"),
            (7,b"/Root /Record",b"/Root","levels"),
            (7,b"/Root /Record",b"/Root /01","name"),(11,b"/Date",b"/Bad#20Name","name"),
            (11,b"1.5",b"11 0 R","metadataCycle"),(11,b"true",b"/#FF","metadataValue"),
            (11,b"true",b"4 0 R","metadataValue"),(11,b"true",b"null","metadataValue"),
            (9,b"/DPM 11 0 R",b"/DPM []","metadata"),(9,b"/DPM",b"/Metadata 8 0 R /DPM","stream")]:
            with self.subTest(index=index,new=new):
                self.validate(data([(index,old,new)]),"part."+code)

    def test_article_bidirectional_reading_and_drawing_order(self):
        for modern in (False,True):
            self.validate(article(modern=modern))
            self.validate(article([(1,b"/D (A) /B 1",b"/D 6 0 R /B 7 0 R")],modern))
            self.validate(article([(1,b"/D (A) /B 1",b"/D 0 /B 0")],modern))
        for index,old,new,code in [
            (1,b"/Threads 5 0 R",b"/Threads [6 0 R]","ThreadArray"),
            (1,b"/D (A)",b"/D (B)","ThreadTarget"),(1,b"/B 1",b"/B 2","ThreadBead"),
            (3,b" 8 0 R]",b"]","BeadPage"),(3,b" 8 0 R]",b" 7 0 R]","PageBeads"),
            (6,b"/F 7 0 R",b"/F 3","ThreadFirst"),(6,b"/Title (A)",b"/Title /A","ThreadInfo"),
            (7,b"/T 6 0 R",b"","BeadThread"),(7,b"/V 8",b"/V 7","BeadChain"),
            (8,b"/N 7",b"/N 8","BeadChain"),(8,b"/V 7",b"/V 8","BeadChain"),
            (8,b"/R [10 20 30 40]",b"/R [0 1 2]","BeadBox")]:
            with self.subTest(index=index,new=new):
                self.validate(article([(index,old,new)]),code)

    def test_preferences_and_enforced_print_scaling(self):
        def source(p,modern=True):
            return pdf(b"/ViewerPreferences << "+p+b" >>",v20=modern)
        self.validate(source(b"/NumCopies 1 /PrintPageRange [1 1] /Enforce [/PrintScaling] /PrintScaling /None"))
        for modern in (False,True):
            info=self.inspect(source(b"/Enforce [/PrintScaling] /PrintScaling /None",modern))
            self.assertEqual(info["ViewerPreferences"]["EnforcePrintScaling"],modern)
            for preset,issue in [(b"/NumCopies 2.0","CopyCount"),(b"/PrintPageRange [0 1]","PrintRange"),
                (b"/PrintPageRange [1 2]","PrintRange"),(b"/PrintPageRange [1]","PrintRange"),
                (b"/Direction /Forward","PreferenceName"),(b"/ViewArea /Empty","PreferenceBox"),
                (b"/FitWindow /True","PreferenceFlag")]:
                self.validate(source(preset,modern),issue)
        self.validate(source(b"/Enforce [/Duplex]"),"PreferenceEnforce")
        self.validate(source(b"/Enforce [/PrintScaling] /PrintScaling /AppDefault"),"PreferenceEnforce")

    def test_transition_parameters_on_page_and_in_action(self):
        for style in [b"/S /R",b"/S /Wipe /Di 180",b"/S /Glitter /Di 315",b"/S /Cover /Di 270",
                      b"/S /Fly /Di /None /SS .25 /B true /M /O",b"/S /Blinds /Dm /V",b"/S /Split /M /I /Dm /H"]:
            self.validate(action(b"/S /Trans /Trans << "+style+b" >>"))
        for style,expected in [(b"/S /Bad","Style"),(b"/S /Glitter /Di 90","Direction"),
                (b"/S /Cover /Di 315","Direction"),(b"/S /Fade /B false","Fly"),
                (b"/S /Blinds /M /O","Motion"),(b"/S /Fly /SS -1","Fly"),(b"/D -2","Duration")]:
            for modern in (True,False):
                self.validate(pdf(page=b"/Trans << "+style+b" >>",v20=modern),"Transition"+expected)
        self.validate(pdf(page=b"/Dur -1"),"PageDuration")

    def test_native_script_requirement_by_owner_and_shared_dictionary(self):
        js=b"<< /S /JavaScript /JS (PRIVATE) >>"
        named=b"<< /S /Named /N /LastPage >>"
        for modern in (False,True):
            self.validate(pdf(b"/AA << /WC "+js+b" >>",b"/AA << /C "+named+b" >>",v20=modern))
            self.validate(pdf(b"/AA << /WS "+named+b" >>",v20=modern),"ActionScript")
            self.validate(pdf(b"/AA 5 0 R",b"/AA 5 0 R",{5:b"<< /WP "+js+b" >>"},modern),"ActionTrigger")
            self.assertNotIn("PRIVATE",json.dumps(self.report))
        a=b"<< /Subtype /Link /Rect [5 5 40 20] /AA << /Fo "+named+b" >> >>"
        self.validate(pdf(page=b"/Annots [5 0 R]",extra={5:a}),"ActionTrigger")
        for t,aa,issue in [(b"Tx",b"/F "+js,None),(b"Tx",b"/V "+named,"ActionScript"),
                           (b"Btn",b"/K "+js,"ActionTrigger"),(b"Tx",b"/Fo "+named,"ActionTrigger")]:
            raw=pdf(b"/AcroForm << /Fields [5 0 R] /DA (/F1 10 Tf 0 g) /DR << /Font << /F1 6 0 R >> >> >>",
                    extra={5:b"<< /FT /"+t+b" /T (name) /AA << "+aa+b" >> >>",
                           6:b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"})
            self.validate(raw,*([issue] if issue else []))

    def test_structural_identity_and_byte_string_remote_target(self):
        self.validate(action(b"/S /GoTo /D [3 0 R /Fit] /SD [5 0 R /Fit]",
                             {5:b"<< /Type /StructElem /S /P /P 6 0 R >>"},True),"StructureAssociation")
        self.validate(outlines([(7,b"/F 3",b"/F 3 /SE 3 0 R")]),"OutlineStructure")
        self.validate(action(b"/S /GoToR /D [0 /Fit] /F (b) /SD [/id /Fit]",v20=True),"StructureDestination")

    def test_form_submission_flags_and_target_membership(self):
        submit=b"/S /SubmitForm /F << /FS /URL /F (https://example.invalid/) >> /Flags "
        for flags in (0,1,2,4,12,28,32,36,64,128,256,260,268,512,1152,2048,8192):
            self.validate(action(submit+str(flags).encode()))
        for flags in (8,16,68,132,264,288,1024,4096,10240,16384):
            self.validate(action(submit+str(flags).encode()),"ActionParameter")
        for a in (b"/S /ResetForm /Flags 2",b"/S /SubmitForm /F (ordinary.pdf)",b"/S /Hide /T 3 0 R",
                  b"/S /ResetForm /Fields [3 0 R]",b"/S /ResetForm /Fields [(missing)]"):
            self.validate(action(a),"ActionParameter")
        aa=b"/AcroForm << /Fields [5 0 R] >> /OpenAction << /S /ResetForm /Fields [(outer.inner) 6 0 R] >>"
        self.validate(pdf(aa,extra={5:b"<< /T (outer) /Kids [6 0 R] >>",
                                    6:b"<< /Parent 5 0 R /T (inner) /FT /Btn >>"}))

    def test_platform_launch_and_movie_arguments_are_inert(self):
        self.validate(action(b"/S /Launch /Win << /F (abc.exe) /O (open) /P (PRIVATE) >>"))
        for bad in (b"/O (run)",b"/D /bad",b"/P 0"):
            self.validate(action(b"/S /Launch /Win << /F (PRIVATE) "+bad+b" >>"),"ActionParameter")
            self.assertNotIn("PRIVATE",json.dumps(self.report))
        movie=b"<< /Subtype /Movie /Rect [0 0 20 20] /T (title) /Movie << /F (a.mov) >> >>"
        for operand in (b"/Annotation 5 0 R",b"/T (title)"):
            self.validate(pdf(b"/OpenAction << /S /Movie "+operand+b" >>",b"/Annots [5 0 R]",{5:movie}))
        self.validate(pdf(b"/OpenAction << /S /Movie /T (title) /Annotation 5 0 R >>",
                          b"/Annots [5 0 R]",{5:movie}),"ActionParameter")
        self.validate(action(b"/S /Rendition /OP 8"),"ActionParameter")
        self.validate(action(b"/S /Rendition /OP 8 /JS (PRIVATE)"))

    def test_rich_media_instance_and_command_arguments(self):
        def rich(cmd,instance=6):
            return pdf(b"/OpenAction << /S /RichMediaExecute /TA 5 0 R /TI %d 0 R /CMD << "%instance+cmd+b" >> >>",
                       b"/Annots [5 0 R]",{5:b"<< /Subtype /RichMedia /Rect [0 0 0 0] /RichMediaContent 7 0 R /AP << /N 10 0 R >> >>",
                       6:b"<< /Type /RichMediaInstance /Subtype /Video /Asset 8 0 R >>",
                       7:b"<< /Configurations [9 0 R] >>",
                       8:b"<< /Type /Filespec /F (a) >>",9:b"<< /Instances [6 0 R] >>",10:APPEARANCE},True)
        self.validate(rich(b"/C (Play) /A [1 .5 true (x)]"))
        for bad in (b"/C /Play",b"/C (Test) /A /Name",b"/C (X) /A [1 [2]]",b"/Type /Other /C (Y)"):
            self.validate(rich(bad),"ActionParameter")
        self.validate(rich(b"/C (X)",7),"ActionParameter")

    def test_go_to_three_d_view_resolves_indices_and_internal_names(self):
        def source(v):
            return pdf(b"/OpenAction << /S /GoTo3DView /TA 5 0 R /V "+v+b" >>",
                       b"/Annots [5 0 R]",{5:b"<< /Subtype /3D /Rect [0 0 0 0] /3DD 6 0 R /AP << /N 7 0 R >> >>",
                       6:core.stream(b"",b"/Type /3D /Subtype /U3D /VA [<< /XN (Front) /IN (id) >>]"),7:APPEARANCE})
        for v in (b"(id)",b"0",b"/N",b"/D",b"<< /XN (New) >>"):
            self.validate(source(v))
        for v in (b"(Front)",b"1",b"0.0",b"<< /IN (id) >>"):
            self.validate(source(v),"ActionParameter")


    def test_corrected_document_parts_allow_names_and_exclude_xmp(self):
        src=data([(11,b"true",b"/#C3#84rea")])
        self.validate(src)
        item=self.inspect(src)["DocumentParts"][1]["Metadata"]["\u00c4rea"]["Items"][1]
        self.assertEqual(item["Name"],"\u00c4rea")
        self.validate(data([(9,b"/DPM",b"/Metadata 4 0 R /DPM")]),"part.stream")
        self.validate(data([(8,b"[[9 0 R]",b"[[] [9 0 R]")]),"part.children")

    def test_corrected_bead_order_and_direction_integer(self):
        reversed_order=[(3,b"[7 0 R 8 0 R]",b"[8 0 R 7 0 R]")]
        self.validate(article(reversed_order))
        self.validate(article(reversed_order,True),"BeadOrder")
        self.validate(pdf(page=b"/Trans << /S /Wipe /Di 90.0 >>"))
        self.validate(pdf(page=b"/Trans << /S /Wipe /Di 90.0 >>",v20=True),"TransitionDirection")
        prefs=b"/PageMode /FullScreen /ViewerPreferences << /NonFullScreenPageMode /UseAttachments >>"
        self.validate(pdf(prefs,v20=True))
        self.assertEqual(self.inspect(pdf(prefs,v20=True))["ViewerPreferences"]["NonFullScreenPageMode"],"UseAttachments")
        self.validate(pdf(prefs),"PreferenceName")

    def test_presentation_primary_middle_node_and_both_chains(self):
        def show(before=b"/Next 6 0 R",after=b"/Prev 6 0 R",primary=b"/Dur 1.5"):
            return pdf(page=b"/PresSteps 6 0 R",extra={
                5:b"<< /Type /NavNode /PA << /S /Named /N /PrevPage >> "+before+b" >>",
                6:b"<< /Type /NavNode /Prev 5 0 R /Next 7 0 R "+primary+b" >>",
                7:b"<< /NA << /S /Named /N /NextPage >> "+after+b" >>"})
        self.validate(show())
        self.validate(show(before=b""),"PresentationLink")
        self.validate(show(after=b"/Prev 5 0 R /PA false"),"PresentationLink","ActionDictionary")
        self.validate(show(primary=b"/Dur -1 /NA << /S /GoTo /D [0 /Fit] >>"),"PresentationNode","DestinationPage")
        self.validate(pdf(page=b"/PresSteps 5"),"PresentationNode")

    def test_rich_media_views_and_default_internal_name(self):
        def source(v):
            return pdf(b"/OpenAction << /S /GoTo3DView /TA 5 0 R /V "+v+b" >>",
                       b"/Annots [5 0 R]",{5:b"<< /Subtype /RichMedia /Rect [0 0 0 0] /RichMediaContent 6 0 R /AP << /N 10 0 R >> >>",
                       6:b"<< /Views [7 0 R 8 0 R] /Configurations [9 0 R] >>",
                       7:b"<< /XN (Front) >>",8:b"<< /XN (Top) /IN (id) >>",9:b"<< >>",10:APPEARANCE},True)
        for v in (b"(Front)",b"(id)",b"1",b"/N"):
            self.validate(source(v))
        for v in (b"(Top)",b"2"):
            self.validate(source(v),"ActionParameter")


if __name__ == "__main__":
    unittest.main()
