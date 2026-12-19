"""ISO 32000, both editions. Physical windows and deterministic player time."""
import unittest
import test_pdf as core
import test_validation as checks
from test_playback import inspect, clip, mr, selector, sec, section, MONITORS, window
from test_rendition_graph import display


FRAME=dict(Left=1,Top=2,Right=3,Bottom=4)
ENV=MONITORS|dict(FloatingFrame=FRAME,Language="de-AT")


def screen(must=b"",prefer=b""):
    return mr(extra=b"/SP << /MH << "+must+b" >> /BE << "+prefer+b" >> >>")


def floating(fields=b"",preferred=b"",position=b""):
    return screen(b"/W 0 /M 2 /F << /D [40 20] "+position+b" "+fields+b" >>",b"/F << "+preferred+b" >>")


def play(must=b"",prefer=b""):
    return mr(extra=b"/P << /MH << "+must+b" >> /BE << "+prefer+b" >> >>")


class TestMediaFrames(unittest.TestCase):
    setUp=core.TestImport.setUp
    check=inspect
    validate=checks.TestValidation.validate

    def windows(self,choice,modern,env=ENV):
        result=self.check(display(choice,modern=modern),Environment=env)
        return [r["Plan"]["Window"] if r["Plan"] else None for r in result["alternatives"]]

    def test_outer_edges_and_playback_area(self):
        references=[(70,0,180,90),(50,0,200,100),(0,0,390,150),(0,0,100,100)]
        choices=[]
        expected=[]
        for index,(x,y,w,h) in enumerate(references):
            for anchor in range(9):
                choices.append(floating(b"/RT %d /P %d /O 0" % (index,anchor)))
                left=x+(w-44)*(anchor%3)/2
                top=y+(h-26)*(anchor//3)/2
                expected.append((window(left,top,44,26),window(left+1,top+2,40,20)))
        for modern in (False,True):
            source=display(selector(*choices),modern=modern)
            # D is required once after merging MH.F and BE.F.
            self.validate(source)
            report=self.check(source,Environment=ENV)
            actual=[row["Plan"]["Window"] for row in report["alternatives"]]
            self.assertEqual([(w["Bounds"],w["PlaybackBounds"]) for w in actual],expected)
            self.check(source,Environment=ENV|dict(FloatingFrame=FRAME|dict(Top=-1)),fail=True)

    def test_frame_in_monitor_gap_and_offscreen_modes(self):
        # The media alone would fit. The right edge of the surrounding
        # window falls into a ten-pixel gap between two physical monitors.
        env=ENV|dict(Document=window(260,5,40,20))
        options=selector(*(floating(b"/P 0 /O %d" % v) for v in range(3)))
        for modern in (False,True):
            shown,moved,rejected=self.windows(options,modern,env)
            self.assertEqual(shown["Bounds"],window(260,5,44,26))
            self.assertEqual(moved["Bounds"],window(256,5,44,26))
            self.assertIsNone(rejected)
            self.assertTrue(all(self.windows(options,modern,env|dict(FloatingFrame={}))))
            duplicate=env["Monitors"]+[env["Monitors"][1]]
            self.assertIsNone(self.windows(options,modern,env|dict(Monitors=duplicate))[2])

    def test_resize_policy_and_content_ratio(self):
        for modern in (False,True):
            for mode,outer in enumerate([window(28,37,44,26),window(2,7,84,46),window(2,7,84,28)]):
                source=display(floating(b"/RT 3 /R %d" % mode),modern=modern)
                response=self.check(source,Environment=ENV,Resize=window(2,7,84,28))
                self.assertEqual(response["resized"],outer)
            source=display(floating(b"/R 1"),modern=modern)
            response=self.check(source,Environment=ENV,Resize=window(0,0,40,36))
            self.assertEqual(response["resized"],window(0,0,64,36))

    def test_independent_window_fields_and_local_title(self):
        options=selector(
            screen(b"/W 0 /F << /P 8 /R 1 /UC false >>",
                   b"/F << /P 0 /R 2 /RT 3 /TT [(de-AT) (Film) () (Movie)] /D [40 20] >> /M 2"),
            floating(b"/T false /UC true /TT [() (No title)]"),
            screen(b"/W 3 /O 0 /B /irrelevant /M 9 /F /unused"),
            screen(b"/W 2 /B /unused /O /unused /M 9 /F /unused"),
            screen(b"/W 1 /O /unused /M 2 /B [.25 .5 .75]"))
        for modern in (False,True):
            main,bare,clear,hidden,full=self.windows(options,modern)
            self.assertEqual((main["TitleBar"],main["Title"],main["UserClose"]),(True,"Film",False))
            self.assertEqual((main["Resize"],main["Bounds"]),(1,window(56,74,44,26)))
            self.assertEqual((bare["TitleBar"],bare["Title"],bare["UserClose"]),(False,None,False))
            self.assertEqual((clear["MonitorIndex"],clear["Opacity"]),(None,0))
            self.assertEqual((hidden["MonitorIndex"],hidden["Background"],hidden["Opacity"]),(None,[0,0,0],1))
            self.assertEqual((full["Bounds"],full["Background"],full["Opacity"]),(window(0,0,100,100),[.25,.5,.75],1))
            self.validate(display(screen(b"/W 0 /F << /P 7 >>",b"/F << /D [3 5] >>"),modern=modern))
            self.validate(display(screen(b"/W 0 /F << /P 7 >>"),modern=modern),"media.parameter")

    def test_mandatory_vs_preferred_window_options(self):
        invalid=[b"/RT 4",b"/P 9",b"/O 3",b"/R 3",b"/Future 1"]
        cases=[floating(value) for value in invalid]+[floating(preferred=value) for value in invalid]
        cases += [screen(b"/W 1 /M 7"),screen(b"/W 1",b"/M 7"),screen(b"/W 1"),screen(b"",b"/W 1")]
        for modern in (False,True):
            windows=self.windows(selector(*cases),modern)
            self.assertEqual(windows[:5],[None]*5)
            for win in windows[5:10]:
                self.assertEqual((win["RelativeTo"],win["Position"],win["Offscreen"],win["Resize"]),(0,4,1,0))
            self.assertIsNone(windows[10])
            self.assertEqual(windows[11]["MonitorIndex"],1)
            mandatory,preferred=self.windows(selector(*cases[-2:]),modern,ENV|dict(Windows=[3]))
            self.assertIsNone(mandatory)
            self.assertEqual(preferred["Kind"],3)

    def test_volume_controller_and_playback_defaults(self):
        player=dict(Software=dict(Name="EXMP_A",Version=[1],OperatingSystem="win32"),
                    Types=["audio/wav"],MaxVolume=1.5)
        options=selector(play(b"/V 0 /A false /C true"),play(b"/V 150"),play(b"/V 151"),
                         play(prefer=b"/V 180"),play(b"/V 1.0"),play())
        for modern in (False,True):
            report=self.check(display(options,modern=modern),"activate","play","close",Environment=dict(Players=[player]))
            plans=[e["Plan"] for e in report["alternatives"]]
            self.assertEqual([p["Volume"] if p else None for p in plans],[0,1.5,None,1.5,None,1])
            self.assertEqual([(p["UserControls"],p["AutoPlay"]) for p in (plans[0],plans[-1])],
                             [(True,False),(False,True)])
            states=[h["items"][0] for h in report["history"]]
            self.assertEqual([s["State"] for s in states],["Paused","Playing","Closed"])
            self.assertFalse(any(s["Audible"] for s in states))

    def test_timespan_context_and_frame_zero(self):
        for modern in (False,True):
            for invalid in [mr(section(clip(),b"/B "+sec(-.5))),
                            mr(section(clip(),b"/E << /S /F /F -1 >>")),
                            play(b"/D "+sec(-.5))]:
                self.validate(display(invalid,modern=modern),"media.parameter")
            edges=b"/B << /S /F /F 0 >> /E "+sec(1.25)
            choice=selector(play(b"/D << /S /T /T << /S /Future >> >>"),mr(section(clip(),edges)))
            report=self.check(display(choice,modern=modern),
                              Timing=dict(Duration=5,FrameStarts=[0,.5,1.1,2]))
            self.assertIsNone(report["alternatives"][0]["Plan"])
            timeline=report["timeline"]
            self.assertEqual((timeline["Begin"],timeline["End"],timeline["SimpleDuration"]),(0,1.25,1.25))
            still=play(b"/D << /S /I /T false >>")
            self.assertIsNone(self.check(display(still,modern=modern),Timing=dict(Duration=None))
                              ["timeline"]["SimpleDuration"])
