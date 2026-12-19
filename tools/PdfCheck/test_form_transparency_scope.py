"""11.6.6. Distinguish the Do operator on grouped and ordinary forms."""
import unittest

import test_pdf as core
import test_groups as groups
import test_validation as checks
from test_mask_sources import version

WHOLE=b"0 0 120 90 re f "
BODY=b"1 0 0 rg "+WHOLE+b"0 0 1 rg "+WHOLE


def document(program,controls=b"",**objects):
    resources=b"/XObject << /F 5 0 R /G 6 0 R >> "+controls
    return core.pdf(program,{
        3:core.PAGE[:-2]+b"/Resources << "+resources+b" >> >>",
        **{int(k[1:]):v for k,v in objects.items()}})


def separate_forms():
    ordinary=core.stream(BODY,b"/Type /XObject /Subtype /Form /Resources << >> /BBox [0 0 40 90]")
    group=groups.form(BODY,b"/I true",box=b"0 0 40 90")
    return document(b"/H gs /F Do 1 0 0 1 40 0 cm /G Do 1 0 0 1 40 0 cm /F Do",
                    groups.STATES,x5=ordinary,x6=group)


def repeated():
    group=groups.form(b"/M gs 1 .5 0 rg "+WHOLE,b"/I false",groups.STATES,b"0 0 40 90")
    # The second form has no transparency group. Inside it, the inherited
    # state and the page's actual backdrop both remain available to G.
    wrapper=core.stream(b"/G Do",b"/Type /XObject /Subtype /Form /BBox [0 0 40 90] "
                        b"/Resources << /XObject << /G 6 0 R >> >>")
    prior=(b"1 1 0 rg 0 0 40 90 re f 0 1 1 rg 40 0 40 90 re f 0 0 1 rg 80 0 40 90 re f ")
    return document(prior+b"/G Do 1 0 0 1 40 0 cm /H gs /F Do 1 0 0 1 40 0 cm /G Do",
                    groups.STATES,x5=wrapper,x6=group)


class TestFormTransparencyScope(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate
    check=groups.TestGroups.check
    assertNear=groups.TestGroups.assertNear

    def test_group_wraps_once_ordinary_form_paints_individually(self):
        for modern in (False,True):
            source=version(separate_forms(),modern)
            separate=(127,64,191)
            self.check(source,[separate,(127,127,255),separate])
            self.validate(source)

    def test_each_call_recomputes_colour_against_its_backdrop(self):
        for modern in (False,True):
            source=version(repeated(),modern)
            self.check(source,[(255,128,0),(0,191,127),(0,0,127)],source_renderers=())
            self.validate(source)
