"""13.2.6.1. Host permission for floating and full-screen presentations."""
import unittest
import test_pdf as core
from test_media_frames import ENV, floating, screen
from test_playback import inspect, selector
from test_rendition_graph import display


class TestMediaConsent(unittest.TestCase):
    setUp=core.TestImport.setUp
    check=inspect

    def test_media_window_grants_mandatory_and_preferred(self):
        for modern in (False,True):
            source=display(selector(floating(b"/T false /UC false"),screen(b"/W 1"),
                                    screen(prefer=b"/W 1"),screen()),modern=modern)
            def choices(windows):
                result=self.check(source,Environment={**ENV,"Windows":windows})
                return [item["Plan"]["Window"]["Kind"] if item["Plan"] else None
                        for item in result["alternatives"]]
            self.assertEqual(choices([3]),[None,None,3,3])
            self.assertEqual(choices([0,3]),[0,None,3,3])
            self.assertEqual(choices([1,3]),[None,1,1,3])
            self.assertEqual(choices([0,1,3]),[0,1,1,3])
