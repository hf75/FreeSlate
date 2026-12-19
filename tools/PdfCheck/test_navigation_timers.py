"""Sub-page navigation at a document boundary. ISO 32000-2 EC3, issue 304."""
import unittest
import test_navigation_copy as copies
import test_view_events as events
import test_pdf as core
import test_validation as checks
import test_document as doc


def show(modern,*,toggle=False):
    a=b"/NA << /S /Named /N /NextPage >> " if toggle else b""
    b=b"/PA << /S /Named /N /PrevPage >> " if toggle else b""
    return copies.as_pdf({
        2:copies.pages([3,5]),3:copies.leaf(more=b"/PresSteps 6 0 R /Dur 7"),
        5:copies.leaf(more=b"/PresSteps 9 0 R /Dur 1"),
        6:b"<< /Type /NavNode /Next 7 0 R /Dur 4 "+a+b">>",
        7:b"<< /Prev 6 0 R >>",8:b"<< /Next 9 0 R /Dur 3 >>",
        9:b"<< /Prev 8 0 R "+b+b">>"},modern)


class TestNavigationTimers(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate
    replay = events.TestActivity.replay

    def test_enter_terminal_node_and_reverse(self):
        for modern in (False,True):
            source=show(modern)
            self.validate(source)
            frames=self.replay(source,"start:2","forward","back","back","back","forward","forward","back")
            self.assertEqual([x and x["NodeObjectNumber"] for x in frames],[9,None,8,6,None,7,9,8])
            self.assertEqual([x and x["Page"] for x in frames],[2,None,2,1,None,1,2,2])

    def test_blocked_manual_step_does_not_cancel_clocks(self):
        for modern in (False,True):
            # The page clock expires at the last page while a separate
            # navigation-node clock still has two seconds to run.
            frames=self.replay(show(modern),"start:2","back","wait:1","wait:1.75","wait:.25","back","back",
                               "wait:1.25","back","wait:2.75","wait:3","wait:1","wait:50")
            self.assertEqual([x and x["NodeObjectNumber"] for x in frames],
                             [9,8,None,None,9,8,6,None,None,7,9,None,None])
            self.assertEqual(frames[9]["AdvanceAfterSeconds"],3)

    def test_redundant_navigation_edge_is_advice(self):
        for modern in (False,True):
            self.validate(show(modern))
            self.assertFalse(any(i["Code"] in ("PresentationNext","PresentationPrev")
                                 for i in self.report["PortabilityAdvice"]))
            self.validate(show(modern,toggle=True))
            hints={a["Code"] for a in self.report["PortabilityAdvice"] if a["Clause"]=="12.4.4.2"}
            self.assertEqual(hints,{"PresentationNext","PresentationPrev"})
            frames=self.replay(show(modern,toggle=True),"start:1","back")
            self.assertEqual([(i["Page"],i["NodeObjectNumber"])for i in frames],[(2,9),(1,6)])
