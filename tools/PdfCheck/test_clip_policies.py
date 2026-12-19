"""13.2.4 to 13.2.7. Declarative host behaviour without fetching any URL."""
from urllib.parse import urljoin
import unittest
import test_pdf as core
import test_validation as checks
import test_document as doc
from test_playback import inspect, clip, mr, selector, sec, section
from test_rendition_graph import display


def product(name=b"FSLT_Player",extra=b""):
    return b"<< /U (vnd.adobe.swname:"+name+b") "+extra+b" >>"


def member(name=b"FSLT_Player",extra=b"",fields=b""):
    return b"<< /PID "+product(name,extra)+b" "+fields+b" >>"


def limit(key,fields):
    return b"/PL << /"+key+b" ["+fields+b"] >>"


VIEWER=dict(Name="FSLT_Player",Version=[1],OperatingSystem="win32")
PLAYER=dict(Software=VIEWER,Types=["audio/wav"],SupportsBaseUrl=True)
ENV=dict(Players=[PLAYER],Viewer=VIEWER)
DOC="https://project.invalid/doc/leaf/file.pdf?revision=2"
CLIP="https://clip.invalid/parts/base.avi"


class TestClipPolicies(unittest.TestCase):
    setUp=core.TestImport.setUp
    describe=doc.TestDocument.inspect
    check=inspect
    validate=checks.TestValidation.validate

    def test_content_type_recommendations_and_typed_source(self):
        for modern in (False,True):
            def advice(item):
                self.validate(display(mr(item),modern=modern))
                return {entry["Code"] for entry in self.report["PortabilityAdvice"]}
            self.assertIn("MediaPlayerList",advice(clip()))
            self.assertNotIn("MediaPlayerList",advice(clip(extra=limit(b"A",member()))))
            if not modern:
                self.assertIn("MediaContentType",advice(clip(content=b"audio/wav; flag")))
            wrong=mr(b"<< /S /MCD /D << /F (name) >> /CT (audio/wav) >>")
            report=self.check(display(selector(wrong,mr()),modern=modern))
            self.assertIn("typed",report["alternatives"][0]["Reason"])
            self.assertEqual(report["probed"],[0])

    def test_ct_wins_over_embedded_subtype(self):
        for modern in (False,True):
            source=display(selector(mr(clip()),mr(clip(8,extra=limit(b"MU",member()),content=b""))),
                           modern=modern)
            # Both embedded streams claim application/octet-stream. The first
            # clip supplies a type. The second relies solely on its player.
            metadata=self.describe(source)["Media"][0]["Assets"]
            self.assertEqual([x["Format"]for x in metadata],["audio/wav",""])
            report=self.check(source,Environment=ENV,Reject=[0])
            self.assertEqual(report["probed"],[0,1])
            self.assertEqual(report["timeline"]["Plan"]["ContentType"],"")

    def test_media_url_base_order(self):
        refs=["index.htm","../a/b?key=1#h","/absolute/file","./file%20name.html","?blue=2",
              "#anchor","//other.invalid/path","https://ABS.invalid/%2f?q=%41#fragment","mailto:person@example.invalid"]
        bu=b"/MH << /BU ("+CLIP.encode()+b") >>"
        catalog=doc.catalog(b"/URI << /Base (https://unrelated.invalid/) >>")
        for modern in (False,True):
            for value,mediaBase in [(b"",None),(bu,None),(bu,"https://inside.invalid/other/"),
                                    (bu,"../embedded/root.html")]:
                source=display(mr(clip(extra=value)),{1:catalog},modern)
                response=self.check(source,Environment=ENV|dict(DocumentUrl=DOC),
                    References=refs+["in valid","bad%z","x\nother"],MediaBase=mediaBase)
                base=CLIP if value else DOC
                self.assertEqual(response["timeline"]["Plan"]["BaseUrl"],base)
                if mediaBase: base=urljoin(base,mediaBase)
                expected=[urljoin(base,r) if ":" not in r else r for r in refs]
                self.assertEqual(response["addresses"],expected+[None]*3)
            # An absent host location must never be replaced with a local
            # working directory or the catalog base.
            response=self.check(display(mr(),{1:catalog},modern),Environment=ENV,References=["x","https://a.invalid/"])
            self.assertEqual(response["addresses"],[None,"https://a.invalid/"])

    def test_permission_nulls_and_temporary_file_policy(self):
        def item(values): return mr(clip(extra=b"/P << "+values+b" >>"))
        choice=selector(item(b"/EXMP_New false"),item(b"/EXMP_New null /TF (TEMPALWAYS)"),
                        item(b"/TF null"),item(b"/TF (notKnown)"),item(b"/TF (TEMPEXTRACT)"),
                        item(b"/TF (TEMPACCESS)"))
        for modern in (False,True):
            source=display(choice,modern=modern)
            for needed in (False,True):
                report=self.check(source,Environment=dict(Players=[PLAYER|dict(RequiresTemporaryFile=needed)]))
                plans=[r["Plan"] for r in report["alternatives"]]
                self.assertEqual([p["TemporaryFile"] if p else None for p in plans],
                    [None,"TEMPALWAYS",None if needed else "TEMPNEVER",None if needed else "TEMPNEVER",
                     "TEMPEXTRACT","TEMPACCESS"])

    def test_unavailable_marker_support_vs_missing_marker(self):
        marker=b"/B << /S /M /M (start) >>"
        inner=section(clip(),be=marker)
        required=mr(section(inner,b"/B "+sec(1)))
        preferred=mr(section(inner,b"/E "+sec(9)))
        for modern in (False,True):
            source=display(selector(required,preferred),modern=modern)
            for markers,probed,begin in [(None,[0,0],0),({},[0],1),({"start":2.5},[0],3.5),({"start":45},[0],1)]:
                report=self.check(source,Timing=dict(Duration=10,Markers=markers))
                self.assertEqual(report["probed"],probed)
                self.assertEqual(report["timeline"]["Begin"],begin)

    def test_implicit_form_player_still_obeys_restrictions(self):
        form=core.stream(b"",b"/Type /XObject /Subtype /Form /BBox [0 0 12 20] /Resources << >>")
        def candidate(key=b"",options=b""):
            return mr(b"<< /S /MCD /D 11 0 R "+key+b" >>",b"/P << "+options+b" >>")
        for modern in (False,True):
            forbidden=limit(b"NU",member())
            choice=selector(candidate(forbidden),candidate(options=forbidden),
                            candidate(limit(b"MU",member(b"EXMP_Other"))),candidate(limit(b"MU",member())))
            source=display(choice,{11:form},modern)
            report=self.check(source,Environment=ENV)
            self.assertEqual([r["Plan"] is not None for r in report["alternatives"]],[False,False,False,True])
            self.assertEqual(report["timeline"]["Plan"]["Player"],VIEWER["Name"])

    def test_player_partial_identifiers_become_exclusions(self):
        # Remove a partially understood entry from the MU list even for
        # players other than the one identified by the recognised portion.
        def choices(extra=b"",fields=b""):
            return mr(clip(extra=limit(b"MU",member(extra=extra,fields=fields))))
        selection=selector(choices(b"/EXMP_New true"),choices(fields=b"/MH << /Unknown 1 >>"),
                           choices(b"/EXMP_New null"),choices(fields=b"/MH << /Unknown null >>"),
                           choices(b"/EXMP_New 1 /H [0]"))
        other=PLAYER|dict(Software=VIEWER|dict(Name="EXMP_Other"))
        for modern in (False,True):
            for player,expected in [(PLAYER,[False,False,True,True,True]),(other,[True,True,False,False,True])]:
                result=self.check(display(selection,modern=modern),Environment={"Players":[player]})
                self.assertEqual([r["Plan"] is not None for r in result["alternatives"]],expected)

    def test_software_uri_edition_and_single_decoding(self):
        def match(name): return mr(extra=b"/MH << /C << /V ["+product(name)+b"] >> >>")
        for modern in (False,True):
            cases=[(b"EXMP_A:B@C","EXMP_A:B@C",not modern),(b"EXMP_A%3AB%40C","EXMP_A:B@C",True),
                   (b"EXMP_App%2520Name","EXMP_App%20Name",True),(b"EXMP_App%2520Name","EXMP_App Name",False)]
            for invalid in [b"private",b"XXDB_App",b"EXMP_%00"]:
                self.validate(display(match(invalid),modern=modern),"media.parameter")
            self.validate(display(match(b"EXMP_%F0%90%80%80"),modern=modern))
            for name,installed,expected in cases:
                source=display(match(name),modern=modern)
                if b"@" in name:
                    self.validate(source,*(("media.parameter",) if modern else ()))
                result=self.check(source,Environment=dict(Viewer=VIEWER|dict(Name=installed)))
                self.assertEqual(result["probed"],[0] if expected else [])

    def test_version_ranges_and_unique_systems(self):
        def predicate(extra):
            return mr(extra=b"/MH << /C << /V ["+product(extra=extra)+b"] >> >>")
        zeros=b" 0"*1229
        valid=[b"/L [1"+zeros+b"] /H [1]",b"/L [1] /H [9007199254740993]",b"/L [] /H []",
               b"/L [1] /H [1 0 0] /HI false",b"/OS [(win32) (Win32)] /L [1] /H []"]
        bad=[b"/L [2] /H [1 0 0]",b"/L [] /H [999]",b"/L [9007199254740993] /H [9007199254740992]",
             b"/OS [(win32) <77696e3332>]",b"/H [1.0]"]
        for modern in (False,True):
            source=display(selector(*map(predicate,valid)),modern=modern)
            self.validate(source)
            report=self.check(source,Environment=ENV)
            self.assertEqual([r["Plan"] is not None for r in report["alternatives"]],[True,True,False,False,True])
            for value in bad:
                with self.subTest(value=value,modern=modern):
                    self.validate(display(predicate(value),modern=modern),"media.parameter")
