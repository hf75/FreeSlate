"""13.2.2-13.2.4. Ordered selectors, typed criteria and named objects."""
import unittest
import test_pdf as core
import test_validation as checks
from test_playback import inspect, clip, mr, selector, sec, section, MEDIA, PLAY, MONITORS
from test_navigation_validation import pdf


def reference(n):
    return b"%d 0 R" % n


def display(choice, more=None, modern=True, replace=None):
    action = b"<< "+PLAY+choice+b" >>"
    annotation = (b"<< /Type /Annot /Subtype /Screen /P 3 0 R /Rect [1 2 80 63] "
                  b"/AP << /N 10 0 R >> /A "+(replace or action)+b" >>")
    appearance = core.stream(b"", b"/Type /XObject /Subtype /Form /BBox [0 0 79 61] /Resources << >>")
    return pdf(page=b"/Annots [5 0 R]",v20=modern,extra={5:annotation,10:appearance,**MEDIA,**(more or {})})


def directory(items,extra=None,modern=True):
    return pdf(b"/Names << /Renditions << /Names [" + items + b"] >> >>",
               extra={5:b"null",**MEDIA,**(extra or {})}, v20=modern)


class TestRenditionGraph(unittest.TestCase):
    setUp=core.TestImport.setUp
    check=inspect
    validate=checks.TestValidation.validate

    def test_selectors_and_sections_beyond_recursive_depth(self):
        levels=1025
        # The innermost and outermost intervals shift the start by one and
        # two seconds. Other layers extend to the end of their parent.
        first=11
        stop=first+levels
        last=stop+levels+1
        table={i:selector(reference(i+1)) for i in range(first,stop)}
        table[stop]=mr(reference(stop+1),b"/N <FEFF0041>")
        for n in range(stop+1,last):
            begin=b"/B "+sec(1 if n==last-1 else 2) if n in [stop+1,last-1] else b""
            table[n]=section(reference(n+1),begin)
        table[last]=clip(8,b"/Alt [() (Deep)]")
        for modern in (False,True):
            source=display(selector(reference(first),mr(),reference(first)),table,modern)
            self.validate(source)
            report=self.check(source,Reject=[0])
            self.assertEqual(report["probed"],[0,1])
            self.assertEqual(len(report["alternatives"]),3)
            for i in (0,2):
                plan=report["alternatives"][i]["Plan"]
                self.assertEqual(len(plan["Sections"]),levels)
                self.assertEqual((plan["Name"],plan["Alternative"],plan["AssetIndex"]),("A","Deep",0))
            self.assertEqual(self.check(source)["timeline"]["Begin"],3)
            self.assertEqual(self.source.read_bytes(),source)

    def test_section_cycle_rejection_keeps_alternative(self):
        for modern in (False,True):
            table={i:section(reference(i+1)) for i in range(11,253)}
            table[253]=section(reference(11))
            data=display(selector(mr(reference(11)),mr()),table,modern)
            report=self.check(data)
            self.assertIn("circular",report["alternatives"][0]["Reason"].lower())
            self.assertEqual(report["probed"],[0])
            self.assertEqual(report["timeline"]["Plan"]["AssetIndex"],0)

    def test_deep_action_selection_and_termination(self):
        table={i:b"<< /S /Named /N /NextPage /Next ["+reference(i+1)+b"] >>" for i in range(11,254)}
        table[254]=b"<< "+PLAY+mr()+b" /Next 11 0 R >>"
        for modern in (False,True):
            data=display(b"",table,modern,replace=reference(11))
            info=self.check(data)
            self.assertEqual(len(info["alternatives"]),1)
            self.assertEqual(info["probed"],[0])

    def test_minimum_depth_zero_in_legacy_only(self):
        for modern in (False,True):
            for depth in (b"0",b"1",b"1.0",b"-1",b"2.5"):
                data=display(selector(mr(extra=b"/MH << /C << /D << /V "+depth+
                    b" >> /Z << /V [0 0] >> >> >>"),mr(clip(8))),modern=modern)
                valid=depth==b"1" or not modern and depth==b"0"
                with self.subTest(modern=modern,depth=depth):
                    self.validate(data,*(() if valid else ("media.parameter",)))
                    self.assertEqual(self.check(data,Environment=MONITORS)["probed"],[0 if valid else 1])

    def test_rendition_directory_names_and_identity(self):
        key=b"<FEFF0041>"
        a=mr(extra=b"/N "+key)
        for modern in (False,True):
            def advice(items,extra):
                self.validate(directory(items,extra,modern))
                return {entry["Code"] for entry in self.report["PortabilityAdvice"]}
            ordinary=advice(key+b" 5 0 R",{5:a})
            self.assertNotIn("RenditionName",ordinary)
            self.assertNotIn("RenditionDuplicateName",ordinary)
            repeat=advice(key+b" 5 0 R <FEFF0042> 5 0 R",{5:a})
            self.assertIn("RenditionName",repeat)
            self.assertNotIn("RenditionDuplicateName",repeat)
            duplicate=advice(key+b" 5 0 R <FEFF0042> 10 0 R",{5:a,10:a})
            self.assertIn("RenditionDuplicateName",duplicate)
            self.validate(directory(key+b" "+a,modern=modern),"media.renditionReference")
