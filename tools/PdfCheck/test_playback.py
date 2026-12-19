"""Local media planner, source clocks and control actions. No real playback."""
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
from test_associated import version2, attachment, spec

PLAY = b"/S /Rendition /OP 0 /AN 5 0 R /R "
MEDIA = {6: spec(b"voice.wav",7), 7: attachment(b"sound"),
         8: spec(b"second.wav",9), 9: attachment(b"alternative")}


def clip(id=6, extra=b"", content=b"audio/wav"):
    ctype = b"" if not content else b"/CT ("+content+b")"
    return b"<< /S /MCD /D %d 0 R " % id + ctype + b" " + extra + b" >>"


def mr(data=None, extra=b""):
    source = clip() if data is None else data
    return b"<< /S /MR " + (b"/C "+source if source else b"") + b" "+extra+b" >>"


def selector(*items, extra=b""):
    return b"<< /S /SR /R [" + b" ".join(items) + b"] "+extra+b" >>"


def screen(choice, objects=None, extra=b"", origin=b"/P 3 0 R ", controls=b"", catalog=None):
    item = b"<< /Subtype /Screen /Rect [1 2 80 63] "+origin+b" /A << "+PLAY+choice+b" >> "+extra+b" >>"
    return version2({3: doc.page(b"/Resources << >> /Annots [5 0 R "+controls+b"]"), 5: item,
                     **MEDIA, **(objects or {}), **({1:catalog} if catalog else {})})


def sec(at):
    return b"<< /S /T /T << /S /S /V "+str(at).encode()+b" >> >>"


def section(inner,mh=b"",be=b""):
    return b"<< /S /MCS /D "+inner+b" /MH << "+mh+b" >> /BE << "+be+b" >> >>"


def window(left, top, width, height):
    return dict(Left=left,Top=top,Width=width,Height=height)


MONITORS = dict(Document=window(70,0,180,90), Application=window(50,0,200,100), Monitors=[
    dict(Bounds=window(0,0,100,100), Depth=32, Primary=True),
    dict(Bounds=window(100,0,200,90), Depth=24),
    dict(Bounds=window(310,0,80,150), Depth=16)])


def inspect(self, data, *steps, index=0, fail=False, **settings):
    self.source.write_bytes(data)
    profile = self.out / "profile.json"
    profile.write_text(json.dumps(settings))
    proc = subprocess.run([*core.CHECK,"media-plan",self.source,str(index),profile,*steps],
                          capture_output=True, timeout=30)
    self.assertEqual(self.source.read_bytes(),data)
    self.assertEqual(proc.returncode, 2 if fail else 0, proc.stderr)
    if not fail:
        return json.loads(proc.stdout)


class TestPlayback(unittest.TestCase):
    setUp = core.TestImport.setUp
    check = inspect

    def test_media_selector_first_viable_nested_and_cycle(self):
        bad = selector(mr(),extra=b"/MH << /Unknown 1 >>")
        inner = selector(b"10 0 R",mr(clip(8),b"/BE << /Unknown 2 >>"),mr())
        data = screen(selector(bad, b"10 0 R"), {10:inner})
        report = self.check(data)
        self.assertEqual(len(report["alternatives"]),4)
        self.assertEqual(report["probed"],[1])
        self.assertEqual(report["timeline"]["Plan"]["AssetIndex"],1)
        self.assertEqual(self.check(data,Reject=[1])["probed"],[1,0])

    def test_media_known_criteria_in_best_effort_and_override(self):
        bad = mr(extra=b"/BE << /C << /L [(en)] /S true /Unknown false >> >>")
        good = mr(clip(8), b"/MH << /C << /S false /C true >> >> /BE << /C << /S true /L [(de-CH)] /X 0 >> >>")
        data = screen(selector(bad,good))
        a = self.check(data,Environment={"Language":"de","Captions":True})
        self.assertEqual(a["probed"],[1])
        for env in [dict(Language="de-AT",Captions=True), dict(Language="de"), dict(Language="en")]:
            self.assertIsNone(self.check(data,Environment=env)["timeline"])
        self.assertEqual(self.check(data,Environment=dict(Language="en",Subtitles=True))["probed"],[0])

    def test_media_bandwidth_version_depth_and_monitors(self):
        required = (b"/MH << /C << /D << /M 2 /V 32 >> /Z << /M 0 /V [200 90] >> "
                    b"/P [/1.7 /2.0] /R 2048 /A true /O false >> >>")
        data = screen(mr(extra=required))
        env = dict(**MONITORS, AudioDescriptions=True, Bandwidth=2048)
        matched = self.check(data,Environment=env)
        self.assertEqual(matched["monitors"],[1,0,0,0,1,2,1])
        self.assertIsNotNone(matched["timeline"])
        for attr in [dict(Version="1.6"),dict(Version="2.1"),dict(Bandwidth=2047),dict(Overdubs=True)]:
            self.assertIsNone(self.check(data,Environment=env|attr)["timeline"])

    def test_media_software_utf8_case_bounds_and_os(self):
        pid = b"<< /U (VND.Adobe.SwName:EXMP_T%C3%B6ne) /L [1 2] /H [1 3 0] /HI false /OS [(win32) (linux)] >>"
        data = screen(mr(extra=b"/MH << /C << /V ["+pid+b"] >> >>"))
        app = dict(Name="EXMP_Töne",Version=[1,2,0,0],OperatingSystem="win32")
        self.assertEqual(self.check(data,Environment={"Viewer":app})["probed"],[0])
        for change in [dict(Name="EXMP_töne"),dict(OperatingSystem="Win32"),dict(Version=[1,3]),
                       dict(Version=[1,1,3]),dict(Version=[])]:
            self.assertEqual(self.check(data,Environment={"Viewer":app|change})["probed"],[])

    def test_media_player_intersection_exclusions_and_unknown_type(self):
        def info(player, fields=b""):
            return b"<< /PID << /U (vnd.adobe.swname:EXMP_"+player+b") >> "+fields+b" >>"
        def pl(fields):
            return b"/PL << "+fields+b" >>"
        a,b = info(b"A"),info(b"B")
        env = dict(Players=[dict(Software=dict(Name="EXMP_"+k,Version=[1],OperatingSystem="macos"),
                                 Types=["audio/*"]) for k in ("A","B")])
        def pick(data,play,content=b"audio/wav"):
            source = screen(mr(clip(extra=pl(data),content=content),b"/P << "+pl(play)+b" >>"))
            t = self.check(source,Environment=env)["timeline"]
            return t["Plan"]["Player"] if t else None
        self.assertEqual(pick(b"/MU ["+a+b"]",b"/MU ["+b+b"]"),None)
        self.assertEqual(pick(b"/MU ["+a+b+b"]",b"/NU ["+a+b"]"),"EXMP_B")
        self.assertEqual(pick(b"/MU ["+a+b"]",b"/NU ["+a+b"] /A ["+b+b"]"),None)
        self.assertEqual(pick(b"/A ["+info(b"A",b"/MH << /Future true >>")+b"]",b""),"EXMP_B")
        self.assertEqual(pick(b"",b"/A ["+b+b"]",b""),"EXMP_B")
        self.assertIsNone(pick(b"",b"",b""))
        self.assertIsNone(pick(b"/MU ["+a+b"]",b"",b"video/mp4"))

    def test_media_no_input_requires_explicit_player_capability(self):
        params = b"/P << /PL << /MU [<< /PID << /U (vnd.adobe.swname:EXMP_Clock) >> >>] >> >>"
        data = screen(mr(b"",params))
        self.assertIsNone(self.check(data)["timeline"])
        software = dict(Name="EXMP_Clock",Version=[1],OperatingSystem="win32")
        env = dict(Players=[dict(Software=software,Types=[],CanPlayWithoutInput=True)])
        response = self.check(data,Environment=env)
        self.assertIsNone(response["timeline"]["Plan"]["AssetIndex"])
        self.assertEqual(response["probed"],[None])

    def test_media_temporary_permission_and_mandatory_base(self):
        def choose(fields, **flags):
            app = dict(Name="EXMP_Player", Version=[1], OperatingSystem="linux")
            player = dict(Software=app, Types=["audio/wav"], **flags)
            return self.check(screen(mr(clip(extra=fields))),Environment=dict(Players=[player]))["timeline"]
        for fields in [b"",b"/P << /TF (TEMPNEVER) >>", b"/P << /TF (UNKNOWN) >>", b"/P << /Private false >>"]:
            self.assertIsNone(choose(fields,RequiresTemporaryFile=True))
        memory = choose(b"/P << /TF (UNKNOWN) >>")["Plan"]
        self.assertEqual(memory["TemporaryFile"], "TEMPNEVER")
        self.assertFalse(memory["CanUseTemporaryFile"])
        self.assertIsNone(choose(b"/P << /Private false >>"))
        self.assertIsNone(choose(b"/P << /TF /TEMPALWAYS >>"))
        for mode in [b"TEMPALWAYS",b"TEMPEXTRACT",b"TEMPACCESS"]:
            result = choose(b"/P << /TF ("+mode+b") >>",RequiresTemporaryFile=True)
            self.assertTrue(result["Plan"]["CanUseTemporaryFile"])
        url = b"/MH << /BU (https://example.invalid/never) >>"
        self.assertIsNone(choose(url))
        self.assertEqual(choose(url,SupportsBaseUrl=True)["Plan"]["BaseUrl"],"https://example.invalid/never")
        self.assertIsNone(choose(url.replace(b"MH",b"BE"))["Plan"]["BaseUrl"])

    def test_media_exact_prefix_and_default_alternatives(self):
        text = b"/Alt [(en-GB) (one) (en-US) (two) (En) (exact) () (fallback)]"
        data = screen(mr(clip(extra=text)))
        for tag,value in [("en","exact"),("EN-us","two"),("en-AU","fallback"),("de","fallback")]:
            self.assertEqual(self.check(data,Environment={"Language":tag})["timeline"]["Plan"]["Alternative"],value)
        outer = section(clip(extra=text)).replace(b"/S /MCS",b"/S /MCS /Alt [(en-GB) (first) (en-US) (other)]")
        data = screen(mr(outer))
        self.assertEqual(self.check(data,Environment={"Language":"EN"})["timeline"]["Plan"]["Alternative"],"first")

    def test_media_mixed_nested_offsets_markers_and_overrun(self):
        inner = section(clip(), b"/B "+sec(2)+b" /E "+sec(9))
        outer = section(inner, b"/B << /S /F /F 6 >> /E << /S /M /M (intro) >>")
        settings = dict(Duration=10,FrameRate=3,Markers={"intro":7.5})
        time = self.check(screen(mr(outer)),Timing=settings)["timeline"]
        self.assertEqual((time["Begin"],time["End"],time["SimpleDuration"]),(4,7.5,3.5))
        for markers in [{}, {"intro":.2},{"intro":11}]:
            time = self.check(screen(mr(outer)),Timing=settings|dict(Markers=markers))["timeline"]
            self.assertEqual(time["End"],9)
        same = section(inner, b"/B "+sec(4)+b" /E "+sec(22))
        time = self.check(screen(mr(same)))["timeline"]
        self.assertEqual((time["Begin"],time["End"]),(6,9))
        empty = section(clip(), b"/B "+sec(4)+b" /E "+sec(2))
        time = self.check(screen(mr(empty)),"activate")
        self.assertEqual(time["timeline"]["ActiveDuration"],0)
        self.assertEqual(time["history"][0]["items"][0]["State"],"Ended")

    def test_media_mandatory_begin_propagates_only_to_begin(self):
        frame = b"<< /S /F /F 5 >>"
        inner = section(clip(),be=b"/B "+frame)
        forced = mr(section(inner,b"/B "+sec(1)))
        preferred = mr(section(inner,b"/E "+sec(7)))
        supported = self.check(screen(selector(forced,preferred)))
        self.assertEqual(supported["probed"],[0,0])
        self.assertEqual((supported["timeline"]["Begin"],supported["timeline"]["End"]),(0,7))
        timed = self.check(screen(selector(forced,preferred)),Timing=dict(Duration=8,FrameRate=2))
        self.assertEqual((timed["probed"],timed["timeline"]["Begin"]),([0],3.5))
        variable = self.check(screen(mr(inner)),Timing=dict(Duration=10,FrameStarts=[0,.1,.4,.5,.75,1.3,1.9]))
        self.assertEqual(variable["timeline"]["Begin"],1.3)
        still = mr(section(clip(content=b"image/png"),b"/B << /S /Unknown >>"))
        self.assertIsNone(self.check(screen(still),Timing=dict(Duration=None))["timeline"]["End"])

    def test_media_freeze_silence_fractional_repeat_and_controls(self):
        data = screen(mr(section(clip(),b"/B "+sec(3)+b" /E "+sec(5)), b"/P << /MH << /D "+sec(4)+
            b" /A false /C true /RC 2.5 /V 75 >> /BE << /V 0 /A true >> >>"))
        report = self.check(data,"activate","play","wait:2.5","pause","wait:10","play","wait:2",
                            "volume:0","seek:5","wait:6","play","stop","close")
        plan = report["timeline"]["Plan"]
        self.assertEqual((plan["Volume"],plan["UserControls"],plan["AutoPlay"]),(.75,True,False))
        self.assertEqual(report["timeline"]["ActiveDuration"],10)
        states = [row["items"][0] for row in report["history"]]
        self.assertEqual([s["State"] for s in states],["Paused","Playing","Playing","Paused","Paused","Playing",
                         "Playing","Playing","Playing","Ended","Playing","Stopped","Closed"])
        self.assertEqual([s["Position"]["SourceTime"] for s in states],[3,3,5,5,5,5,3.5,3.5,4,5,3,3,3])
        self.assertEqual([n for n,s in enumerate(states) if s["Audible"]],[1,6])
        self.assertTrue(states[2]["Position"]["Frozen"])

    def test_media_forever_and_zero_duration(self):
        for fields,elapsed,source,frozen in [(b"/RC 0",112.25,2.25,False),
                (b"/D << /S /F >> /RC 2",13,10,True), (b"/D "+sec(0)+b" /RC 0",10,0,False)]:
            data = screen(mr(extra=b"/P << /MH << "+fields+b" >> >>"))
            report = self.check(data,"activate","wait:"+str(elapsed))
            state = report["history"][-1]["items"][0]
            self.assertEqual((state["Position"]["SourceTime"],state["Position"]["Frozen"]),(source,frozen))
            self.assertEqual(state["State"],"Ended" if source == 0 else "Playing")

    def test_media_floating_windows_mh_be_keys_and_fit(self):
        for fit,box in enumerate([window(0,25,100,50),window(-50,0,200,100),window(0,0,100,100),
                                  window(0,0,200,100), window(-50,0,200,100), window(0,25,100,50)]):
            data = screen(mr(extra=b"/P << /MH << /F %d >> >> " % fit +
               b"/SP << /MH << /W 0 /B [0.2 0.3 0.4] /O 0.7 /F << /RT 3 /P 8 >> >> "
               b"/BE << /M 2 /F << /P 1 /R 2 /TT [() (player)] /D [80 40] >> >> >>"))
            result = self.check(data,Environment=MONITORS,Geometry=[200,100,100,100])
            self.assertEqual(result["geometry"],box)
            win = result["timeline"]["Plan"]["Window"]
            self.assertEqual(win["Bounds"],window(20,60,80,40))
            self.assertEqual((win["Title"],win["Background"],win["Opacity"],win["Resize"]),
                             ("player",[.2,.3,.4],.7,2))

    def test_media_offscreen_and_fallbacks(self):
        for policy in [0,1,2]:
            data = screen(mr(extra=b"/SP << /MH << /W 0 /F << /D [600 400] /O %d >> >> >>" % policy))
            result = self.check(data,Environment=MONITORS)
            if policy == 2:
                self.assertIsNone(result["timeline"])
            else:
                win = result["timeline"]["Plan"]["Window"]["Bounds"]
                self.assertEqual((win["Width"],win["Height"]), (200,90) if policy else (600,400))
        for key in [b"MH", b"BE"]:
            data = screen(mr(extra=b"/P << /"+key+b" << /F 99 /V 101 >> >> /SP << /"+key+b" << /W 8 >> >>"))
            result = self.check(data)
            if key == b"MH": self.assertIsNone(result["timeline"])
            else: self.assertEqual(result["timeline"]["Plan"]["Fit"],5)

    def test_media_movie_ticks_reverse_palindrome_and_window(self):
        def movie(start, duration=b"[8 4]", fields=b""):
            return version2({3: doc.page(b"/Resources << >> /Annots [5 0 R]"),
                5: b"<< /Subtype /Movie /Rect [2 3 55 80] /Movie << /F 6 0 R /Rotate -90 /Aspect [150 100] >> "
                   b"/A << /Mode /Palindrome /Volume -0.5 /Rate -2 /ShowControls true /Start "+start+
                   b" /Duration "+duration+b" "+fields+b" >> >>", **MEDIA})
        data = movie(b"[<0000000100000000> 1073741824]", fields=b"/FWScale [2 5] /FWPosition [0.25 0.1]")
        result = self.check(data,"activate","wait:0.25","wait:1","wait:1.5",Environment=MONITORS)
        plan = result["timeline"]["Plan"]
        self.assertEqual((plan["Rotation"],plan["Volume"],plan["Rate"],plan["Start"]["Units"]),(270,0,-2,2**32))
        self.assertEqual(plan["Window"]["Bounds"],window(135,5,60,40))
        self.assertEqual([x["items"][0]["Position"]["SourceTime"] for x in result["history"]],[6,5.5,4.5,4.5])
        self.assertIsNone(self.check(movie(b"25"))["timeline"])
        scaled = self.check(movie(b"25"),Timing=dict(Duration=10,TimeScale=10))
        self.assertEqual((scaled["timeline"]["Begin"],scaled["timeline"]["End"]),(2.5,4.5))
        for bad in [b"[-1 1]", b"12.5", b"[1 0]",b"<0000>",b"<ff00000000000001>"]:
            self.assertIsNone(self.check(movie(bad))["timeline"])

    def test_media_rendition_action_four_resumes_or_leaves_running(self):
        controls = (b"/AA << /D << /S /Rendition /OP 2 /AN 5 0 R >> "
            b"/U << /S /Rendition /OP 4 /AN 5 0 R /R "+mr(clip(8))+b" >> "
            b"/X << /S /Rendition /OP 1 /AN 5 0 R >> "
            b"/E << /S /Rendition /OP 3 /AN 5 0 R >> >>")
        data = screen(mr(),extra=controls)
        report = self.check(data,"act:1:0:A","wait:2","act:1:0:U","act:1:0:D","wait:1","act:1:0:U",
            "wait:3","act:1:0:D","act:1:0:E","act:1:0:A","act:1:0:X","act:1:0:U")
        self.assertEqual(report["operations"],["Play","PlayOrResume","Pause","PlayOrResume",
                                              "Pause","Resume","Play","Stop","PlayOrResume"])
        states = report["history"]
        self.assertEqual([s["which"] for s in states],[0]*9+[1,-1,2])
        self.assertEqual([s["items"][0]["Position"]["SourceTime"] for s in states[:9]], [0,2,2,2,2,2,5,5,5])
        self.assertEqual([s["State"] for s in states[-1]["items"]],["Stopped","Stopped","Playing"])
        self.assertEqual(report["probed"],[0,0,0,1])

    def test_media_action_requires_page_membership_and_external_trigger(self):
        bad = self.check(screen(mr(),origin=b""),"act:1:0:A")
        self.assertEqual(bad["history"][0]["which"],-1)
        data = version2({3:doc.page(b"/Resources << >> /Annots [5 0 R 10 0 R]"), **MEDIA,
            5:b"<< /Subtype /Screen /F 2 /Rect [1 2 80 63] /P 3 0 R >>",
            10:b"<< /Subtype /Link /Rect [1 2 3 4] /A << "+PLAY+mr()+b" >> >>"})
        report = self.check(data,"act:1:1:A","wait:1")
        self.assertEqual(report["history"][-1]["items"][0]["Position"]["SourceTime"],1)

    def test_media_sound_mixing_flags_and_stop(self):
        def link(extra):
            return b"<< /Subtype /Link /Rect [1 2 3 4] /A << /S /Sound /Sound 8 0 R "+extra+b" >> >>"
        data = version2({3: doc.page(b"/Resources << >> /Annots [5 0 R 6 0 R 7 0 R]"),
            5:link(b"/Repeat true /Synchronous true /Volume 0.25"),6:link(b"/Mix true"),7:link(b""),
            8:core.stream(b"\x00\x80",b"/R 8000")})
        report = self.check(data,"act:1:0:A","act:1:1:A","wait:3","act:1:2:A")
        plan = report["timeline"]["Plan"]
        self.assertEqual((plan["Volume"], plan["Repeats"], plan["Synchronous"]),(.25,0,False))
        prior, final = report["history"][-2:]
        self.assertEqual([x["State"] for x in prior["items"]],["Playing","Playing"])
        self.assertEqual([x["State"] for x in final["items"]],["Stopped","Stopped","Playing"])
