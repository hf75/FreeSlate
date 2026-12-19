"""ISO 32000 clauses 13.2-13.7. Validate inert multimedia object graphs."""
import json
import unittest

import test_pdf as core
import test_validation as checks
from test_document import page, catalog
from test_associated import version2, spec, attachment
from test_navigation_validation import pdf, action
from test_playback import mr, selector, clip, section, sec
from test_media_resources import rich
from test_artwork import art, DEFAULT, NORMAL

AP = core.stream(b"", NORMAL+b" /Resources << >>")
ID = b"<< /Type /SoftwareIdentifier /U (vnd.adobe.swname:EXMP_Reader) /OS [(win)] /L [2] /LI true /H [] >>"
PLAYERS = b"/PL << /MU [<< /PID "+ID+b" >>] >>"
PREF = (b"/N <feff0041> /MH << /C << /A false /C true /R 30 /D << /V 8 /M 2 >> "
        b"/Z << /V [100 80] >> /V ["+ID+b"] /P [/1.7 /2.0] /L [(fr-CA)] >> >>")
PLAY = (b"/P << /BE << /V 180 /C true /F 4 /D << /S /T /T << /S /S /V 1.5 >> >> /RC .5 >> >>")
WIN = (b"/SP << /MH << /W 0 /B [.5 .1 0] /M 2 /O .8 >> /BE << /F << /D [120 90] /RT 3 /P 8 "
       b"/O 2 /R 2 /TT [(de) (Titel) () (Title)] >> >> >>")
DATA = (b"/Alt [(fr-CH) (titre) () (Title)] /P << /Type /MediaPermissions /TF (TEMPNEVER) >> "
        b"/MH << /BU (https://example.invalid/media/) >>")
MR = mr(section(clip(extra=DATA),b"/B "+sec(0),b"/E << /S /M /M (end) >>"),PREF+PLAY+WIN)


def named(rendition,modern=True):
    return pdf(b"/Names << /Renditions << /Names [<FEFF006900740065006D> 5 0 R] >> >>",
               extra={5:rendition,6:spec(b"hello",7),7:attachment(b"raw")},v20=modern)


def movie(movie=b"",activation=b"<< >>",modern=True):
    return pdf(page=b"/Annots [5 0 R]",v20=modern,extra={
        5:b"<< /Subtype /Movie /Rect [0 0 0 0] /Movie << /F (opaque) "+movie+b" >> /A "+activation+b" >>"})


def artwork(views=(DEFAULT,),entries=b"",stream=b"",extra=None,other=b"",modern=True):
    return art(views,entries,stream,{7:AP,**(extra or {})},other,modern)


def presentation(key=b"<c3bc>",name=b"<c3bc>",resource=b"/Type /Filespec /F (external)",modern=True):
    return pdf(b"/Names << /AlternatePresentations << /Names [(Deck) 5 0 R] >> >>",v20=modern,
               extra={5:b"<< /Type /SlideShow /Subtype /Embedded /StartResource "+name+
                        b" /Resources << /Names ["+key+b" 6 0 R] >> >>",6:b"<< "+resource+b" >>"})


def media(settings=b"",other=None):
    return rich(settings,extra={12:core.stream(b"opaque",b"/Type /EmbeddedFile /Subtype /application#2Fjavascript"),
                                21:AP,**(other or {})})


class TestMediaValidation(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def parameter(self,data,key):
        self.validate(data,"media.parameter")
        self.assertTrue(any(i["Code"]=="media.parameter" and "/"+key+" " in i["Message"]
                            for i in self.report["Issues"]), self.report)

    def test_multimedia_rendition_criteria_and_software(self):
        for modern in (False,True):
            self.validate(named(selector(MR,mr(b"",b"/P << "+PLAYERS+b" >>")),modern))
            for token,replacement,key in [
                (b"<feff0041>",b"(Title)","N"),(b"/R 30",b"/R 30.0","R"),
                (b"/M 2",b"/M 7","M"),(b"/V 8",b"/V -1","V"),(b"100 80",b"0 -1","V"),
                (b"/1.7",b"(1.7)","P"),(b"fr-CA",b"-CA","L"),(b"swname",b"private","U"),
                (b"/L [2]",b"/L [-2]","L"),(b"/OS [(win)]",b"/OS [/win]","OS")]:
                with self.subTest(token=token,modern=modern):
                    self.parameter(named(MR.replace(token,replacement),modern),key)
            self.validate(named(mr(b"",b"/P << /PL << /A [] >> >>"),modern),"media.player")
            self.validate(named(mr(b"",b"/P << /PL << /MU [<< >>] >> >>"),modern),"media.parameter")

    def test_multimedia_clip_data_and_offset_types(self):
        self.validate(named(mr(clip(content=b"audio/basic; rate=8000"))))
        self.validate(named(mr(clip(extra=PLAYERS,content=b""))))
        self.validate(named(mr(clip(content=b""))),"media.player")
        self.validate(named(mr(clip(content=b"audio")),False))
        self.parameter(named(mr(clip(content=b"audio"))),"CT")
        self.validate(named(MR.replace(b"TEMPNEVER",b"FUTURE")))
        for old,new,key in [(b"/V 0 ",b"/V -1 ","V"),(b"/M (end)",b"/M 0","M"),
                            (b"/S /M /M (end)",b"/S /F /F -1","F"),
                            (b"(titre)",b"42","Alt"),(b"fr-CH",b"","Alt"),
                            (b"(TEMPNEVER)",b"/TEMPALWAYS","TF"),(b"https:",b"","BU")]:
            with self.subTest(key=key):
                self.assertIn(old,MR)
                self.parameter(named(MR.replace(old,new)),key)

    def test_multimedia_play_duration_and_floating_window(self):
        for old,new,key in [(b"180",b"1.0","V"),(b"/F 4",b"/F 6","F"),
            (b"/RC .5",b"/RC -.5","RC"),(b"1.5",b"-1","V"),(b"1.5",b"(1)","V"),
            (b"/W 0",b"/W 4","W"),(b".1 0",b"1.1 0","B"),(b"/O .8",b"/O 2","O"),
            (b"/P 8",b"/P 9","P"),(b"120 90",b"100","D"),(b"/RT 3",b"/RT 4","RT"),
            (b"() (Title)",b"()","TT")]:
            with self.subTest(key=key):
                self.assertIn(old,MR)
                self.parameter(named(MR.replace(old,new)),key)
        self.parameter(named(mr(extra=b"/SP << /MH << /W 0 >> >>")),"F")

    def test_multimedia_sound_metadata_and_movie_times(self):
        good = b"/Aspect [120 80] /Rotate -90 /Poster false"
        times = (b"<< /Start [<0000000080000000> 2000] /Duration 44 /Rate -1 /Volume -1 "
                 b"/Mode /Palindrome /ShowControls true /FWScale [1 2] /FWPosition [0 1] >>")
        for modern in (False,True):
            self.validate(movie(good,times,modern))
            self.validate(movie(activation=b"true",modern=modern))
            for bad,key in [(b"/Rotate 95","Rotate"),(b"/Aspect [12]","Aspect"),(b"/Poster /Yes","Poster")]:
                self.parameter(movie(bad,modern=modern),key)
            for bad,key in [(b"/Start <0000000000000123>","Start"),(b"/Start 2.0","Start"),
                (b"/Duration <ffffffffffffffff>","Duration"),(b"/Duration [1 0]","Duration"),
                (b"/Volume 1.1","Volume"),(b"/Mode /Restart","Mode"),(b"/FWScale [2 0]","FWScale"),
                (b"/FWPosition [-1 .7]","FWPosition")]:
                self.parameter(movie(good,b"<< "+bad+b" >>",modern),key)
            def sound(args):
                return action(b"/S /Sound /Sound 5 0 R",{5:core.stream(b"",b"/R 44100 "+args)},modern)
            self.validate(sound(b"/CO /EXMP_Local /CP 42"))
            self.parameter(sound(b"/CP 42"),"CO")
            self.parameter(sound(b"/F 42"),"F")

    def test_multimedia_slideshow_names_and_start_item(self):
        for modern in (False,True):
            self.validate(presentation(modern=modern))
            self.parameter(presentation(name=b"(missing)",modern=modern),"StartResource")
            self.validate(presentation(b"<ff>",b"<ff>",modern=modern),"media.resourceName")
            self.validate(presentation(resource=b"/F (external)",modern=modern),"media.resourceType")

    def test_artwork_selector_camera_and_activation_rules(self):
        for modern in (False,True):
            self.validate(artwork(entries=b"/3DV /F /3DB [-50 -40 50 40] /3DA << /A /PO /D /PC >>",
                                  stream=b"/DV 0 /AN << /Subtype /Oscillating /PC 2 >>",modern=modern))
            for bad,key in [(b"/3DB [-55 -40 50 40]","3DB"),(b"/3DA << /AIS /Z >>","AIS")]:
                self.parameter(artwork(entries=bad,modern=modern),key)
            for bad in (b"0.0",b"/N",b"1",b"(missing)"):
                self.validate(artwork(entries=b"/3DV "+bad,modern=modern),"media.selector")
            self.validate(artwork(stream=b"/DV /D",modern=modern),"media.selector")
            for bad,key in [(b"/MS /M","C2W"),(b"/MS /U3D /U3DPath [42]","U3DPath"),
                    (b"/P << /Subtype /P >>","FOV"),
                    (b"/P << /Subtype /P /FOV 30 /CS /XNF /N 4 /F 1 >>","F"),
                    (b"/BG << /C [.5 2 .3] >>","C"),(b"/LS << /Subtype /Invalid >>","Subtype"),
                    (b"/RM << /Subtype /Solid /O 5 >>","O"),(b"/O 7 0 R","O")]:
                self.parameter(artwork((bad,),modern=modern),key)
        self.validate(artwork(entries=b"/3DV (V0)"))
        self.validate(artwork(entries=b"/3DV (V0)",modern=False),"media.selector")
        self.parameter(artwork(entries=b"/3DU << /USm 2 >>"),"USm")
        self.parameter(artwork(stream=b"/ColorSpace /DeviceCMYK"),"ColorSpace")

    def test_artwork_prc_requires_pdf_two_in_the_core_standard(self):
        for shared in (False,True):
            def document(modern):
                extra = {6:core.stream(b"",b"/Type /3D /Subtype /PRC")}
                if shared:
                    extra[8]=b"<< /Type /3DRef /3DD 6 0 R >>"
                return artwork((),b"/3DD 8 0 R" if shared else b"",extra=extra,modern=modern)
            self.validate(document(True))
            self.validate(document(False),"FeatureVersion")
            self.assertFalse(any(i["Code"]=="media.format" for i in self.report["Issues"]))

    def test_artwork_sections_nodes_actions_and_fallback(self):
        view = (b"/SA [<< /O [null 10 20] /PO .4 /PC [/DeviceRGB .1 0 1] >>] "
                b"/NA [[<< /N (face) /O .5 /V false >>]]")
        for modern in (False,True):
            self.validate(artwork((view,),modern=modern))
            for old,new,key in [(b"null",b"20","O"),(b"10",b"null","O"),(b".1 0 1",b".1 0 2","PC"),
                                (b"(face)",b"42","N"),(b"false",b"/Yes","V")]:
                self.parameter(artwork((view.replace(old,new),),modern=modern),key)
            self.validate(artwork((b"/NA 9 0 R",),extra={9:b"[9 0 R]"},modern=modern),"media.nodeCycle")
            self.parameter(artwork(extra={1:catalog(b"/OpenAction << /S /GoTo3DView /TA 5 0 R "
                                      b"/V << /XN (Direct) /MS /M >> >>")},modern=modern),"C2W")
        data = artwork(extra={6:core.stream(b"",b"/Type /3D /Subtype /EXMP_Future")})
        self.source.write_bytes(data)
        p = core.probe("validate", self.source, timeout=20)
        result = json.loads(p.stdout)
        self.assertEqual(p.returncode,3,result)
        self.assertEqual([(i["Code"],i["Severity"]) for i in result["Issues"]],[("media.format","Limitation")])

    def test_artwork_measurements_and_projection_links(self):
        obj = b"<< /Type /3DMeasure /Subtype /3DC /TP [1 2 3] /A1 [4 5 6] /TB [12 8] /S 10 0 R >>"
        projection = (b"<< /Type /Annot /Subtype /Projection /Rect [0 0 0 0] "
                      b"/ExData << /Type /ExData /Subtype /3DM /M3DREF 9 0 R >> >>")
        def linked(view=b"/MA [9 0 R]",element=obj,ref=projection,other=b"10 0 R"):
            return artwork((view,),extra={9:element,10:ref},other=other)
        self.validate(linked())
        self.validate(linked(view=b""),"media.target")
        self.validate(linked(other=b""),"media.target")
        self.validate(linked(ref=projection.replace(b"/ExData <<",b"/Ignore <<")),"media.projection")
        self.parameter(linked(element=obj.replace(b"12 8",b"12 0")),"TB")
        detail = b"/AP [0 0 0] /A2 [0 0 1] /TY [1 0 0] /V 1 /U (mm) "
        linear = obj.replace(b"/3DC",b"/LD3 "+detail)
        self.validate(linked(element=linear))
        self.parameter(linked(element=linear.replace(b"/LD3",b"/PD3")),"D1")
        self.parameter(linked(element=linear.replace(b"/LD3",b"/AD3")),"D2")
        self.parameter(linked(element=linear.replace(b"/LD3",b"/RD3 /A3 [0 0 0]")),"A4")

    def test_rich_media_appearance_configuration_and_private_settings(self):
        self.validate(media())
        self.validate(media(other={6:b"<< /Configurations [] >>"}),"media.empty")
        self.validate(media(other={6:b"<< /Configurations [<< >>] >>"}),"media.reference")
        self.validate(media(other={5:b"<< /Subtype /RichMedia /Rect [0 0 0 0] /RichMediaContent 6 0 R >>"}),
                      "media.normal")
        self.validate(media(other={14:b"<< /Name (mix) >>"}),"media.configurationName")
        a = (b"<< /Subtype /RichMedia /Rect [1 2 50 50] /RichMediaContent 6 0 R "
             b"/AP << /N 21 0 R >> /RichMediaSettings 23 0 R >>")
        objects = {3:page(b"/Resources << >> /Annots [5 0 R 22 0 R]"),5:a,22:a,23:b"<< >>"}
        self.validate(media(other=objects),"media.sharedSettings")
        objects[22] = a.replace(b"23 0 R",b"<< >>")
        self.validate(media(other=objects))

    def test_rich_media_assets_scripts_and_view_instance_identity(self):
        self.validate(media(b"/Activation << /Configuration 13 0 R /View 17 0 R /Scripts [11 0 R] >>"))
        self.parameter(media(b"/Activation << /Configuration 17 0 R >>"),"Configuration")
        self.validate(media(other={7:spec(b"a",8,b"/UF (b)")}),"media.assetName")
        self.validate(media(other={7:b"<< /F (a) /UF (a) >>"}),"media.assetStream")
        self.validate(media(other={15:b"<< /Subtype /Sound /Asset 7 0 R >>"}),"media.assetKind")
        outside = {15:b"<< /Subtype /Video /Asset 22 0 R >>",22:spec(b"outside",8,b"/UF (outside)")}
        self.validate(media(other=outside))
        self.validate(media(b"/Activation << /Scripts [22 0 R] >>",outside),"media.script")
        self.validate(media(other={17:b"<< /XN (V) /Params [<< /Instance 22 0 R /Data (state) >>] >>",
                                  22:b"<< /Subtype /Sound /Asset 9 0 R >>"}),"media.instance")
        self.parameter(media(b"/Activation << /Presentation << /Window << /Position << /VAlign /Bad >> >> >> >>"),
                       "VAlign")


if __name__ == "__main__":
    unittest.main()
