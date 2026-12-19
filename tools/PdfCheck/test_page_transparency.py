"""ISO 32000-2 Annex Q. Content-sensitive transparency inspection without rendering."""
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks


def program(content, resources=b"", objects=None, extra=b""):
    return checks.base(content, {3: doc.page(b"/Resources << " + resources + b" >> " + extra), **(objects or {})}, True)


def form(data, fields=b""):
    return core.stream(data, b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] " + fields)


BOX = b" 0 0 5 5 re f"
GROUP = b"/Group << /S /Transparency >>"
XOBJECT = b"/XObject << /F 5 0 R >>"
GS = b"/ExtGState << /A << /ca .5 >> /B << /ca 1 /BM /Normal /SMask /None >> >>"


class TestPageTransparency(unittest.TestCase):
    setUp = core.TestImport.setUp

    def check(self, data, expected):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "transparency", self.source, "1"], capture_output=True, timeout=20)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIs(json.loads(proc.stdout), expected)
        self.assertEqual(self.source.read_bytes(), data)

    def test_annex_q_graphics_state_at_paint(self):
        for state in (b"/ca .99", b"/CA 0", b"/BM /Multiply", b"/SMask << /S /Alpha /G 5 0 R >>"):
            resources = b"/ExtGState << /A << " + state + b" >> >>"
            self.check(program(b"/A gs" + BOX, resources, {5: form(BOX, GROUP)}), True)
        for content in (BOX, b"q /A gs Q" + BOX, b"/A gs /B gs" + BOX, b"/A gs 0 0 1 1 re W n",
                        b"% /A gs\n /Span << /ActualText (/A gs) >> BDC EMC " + BOX):
            self.check(program(content, GS), False)

    def test_annex_q_joined_streams_and_inline_boundaries(self):
        page = doc.page(b"/Resources << " + GS + b" >>").replace(b"4 0 R", b"[4 0 R 5 0 R]")
        self.check(checks.base(b"/A", {3: page, 5: core.stream(b"gs" + BOX)}, True), True)
        self.check(program(b"BI /W 5 /H 1 /BPC 8 /CS /G ID /A gs EI " + BOX, GS), False)

    def test_annex_q_forms_and_resource_aliases(self):
        self.check(program(BOX, XOBJECT, {5: form(BOX, GROUP)}), False)
        self.check(program(b"/F Do", XOBJECT, {5: form(BOX, GROUP)}), True)
        def outer(settings,apply):
            return form((b"/A gs " if apply else b"")+b"/Inner Do",
                        b"/Resources << /XObject << /Inner 7 0 R >> "+settings+b" >>")
        both = b"/XObject << /F 5 0 R /G 6 0 R >> "
        opaque = GS.replace(b".5", b"1")
        # A shared form inherits the graphics state actually installed by
        # each caller. Neither caller can supply a dictionary of names.
        objects = {5:outer(opaque,True),6:outer(GS,True),7:form(BOX,b"/Resources << >>")}
        self.check(program(b"/F Do /G Do",both,objects), True)
        self.check(program(b"/F Do",XOBJECT,objects), False)
        # Its own /A shadows the parent definitions on both calls.
        objects[7]=form(b"/A gs"+BOX,b"/Resources << "+opaque+b" >>")
        # Q.2 checks the Do itself before the child can reset alpha.
        self.check(program(b"/F Do /G Do",both+GS,objects), True)
        objects[6]=outer(GS,False)
        self.check(program(b"/F Do /G Do",both+GS,objects), False)
        objects[7]=form(b"/A gs"+BOX,b"/Resources << "+GS+b" >>")
        self.check(program(b"/F Do",XOBJECT+opaque,objects), True)
        # In a file without local form resources, recover only from the page.
        objects={5:outer(opaque,False),6:outer(GS,False),7:form(b"/A gs"+BOX)}
        for names,expected in [(GS,True),(opaque,False)]:
            data=program(b"/F Do /G Do",both+names,objects)
            self.check(data,expected)
            self.check(data.replace(b"%PDF-2.0",b"%PDF-1.7",1),expected)

    def test_annex_q_patterns(self):
        tile = core.stream(b"/A gs" + BOX, b"/PatternType 1 /PaintType 1 /TilingType 1 /XStep 8 /YStep 8 "
                           b"/BBox [0 0 8 8] /Resources << " + GS + b" >>")
        resources = b"/Pattern << /P 5 0 R >>"
        self.check(program(b"/Pattern cs /P scn" + BOX, resources, {5: tile}), True)
        self.check(program(b"/Pattern cs /P scn 0 g" + BOX, resources, {5: tile}), False)

    def test_annex_q_all_annotation_appearances(self):
        normal = form(BOX)
        rollover = form(b"/A gs" + BOX, b"/Resources << " + GS + b" >>")
        annotation = b"<< /Subtype /Stamp /Rect [0 0 10 10] /AP << /N 6 0 R /R << /Off 6 0 R /On 7 0 R >> >> >>"
        for stream, expected in ((normal, False), (rollover, True)):
            self.check(program(BOX, objects={5: annotation, 6: normal, 7: stream}, extra=b"/Annots [5 0 R]"), expected)

    def test_annex_q_image_mask_sources(self):
        for keys, expected in ((b"/SMask 6 0 R", True), (b"/SMaskInData 1", True), (b"/SMaskInData 2", True),
                               (b"/SMaskInData 0", False), (b"/Mask [0 1]", False)):
            image = core.stream(b"\x00", b"/Subtype /Image /Width 1 /Height 1 /BitsPerComponent 8 "
                                b"/ColorSpace /DeviceGray " + keys)
            self.check(program(b"/F Do", XOBJECT, {5: image, 6: core.stream(b"\x80")}), expected)

    def test_annex_q_all_procedures_of_used_type_three_font(self):
        resources = b"/Font << /F 5 0 R >>"
        font = (b"<< /Type /Font /Subtype /Type3 /CharProcs << /A 6 0 R /B 7 0 R >> /Resources << " +
                GS + b" >> >>")
        objects = {5: font, 6: core.stream(b"500 0 d0" + BOX), 7: core.stream(b"500 0 d0 /A gs" + BOX)}
        self.check(program(b"BT /F 10 Tf ET", resources, objects), False)
        self.check(program(b"BT /F 10 Tf (A) Tj ET", resources, objects), True)
        objects[7] = objects[6]
        self.check(program(b"BT /F 10 Tf [(A)] TJ ET", resources, objects), False)
