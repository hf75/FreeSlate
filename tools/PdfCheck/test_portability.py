"""Annex C guidance stays separate from invalid inputs and resource exhaustion."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks


class TestPortability(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate
    render = core.TestImport.render

    def advice(self, data, *expected):
        self.assertFalse(self.validate(data))
        notes = self.report["PortabilityAdvice"]
        self.assertCountEqual([issue["Code"] for issue in notes], expected)
        for issue in notes:
            self.assertEqual(issue["Severity"], "Advice")
            self.assertEqual(issue["Clause"], "7.8.3" if issue["Code"]=="UnusedPageResource" else "C.2")
        return {issue["Code"]: issue for issue in notes}

    def test_numeric_and_decoded_name_guidance(self):
        for modern in (False, True):
            def values(name, numbers):
                return checks.base(extra={5: b"[/" + name + b" " + numbers + b"]"}, v20=modern)
            self.advice(values(b"#41" * 127, b"-2147483648 +2147483647 2147483648.0 .0 -0.00000"))
            notes = self.advice(values(b"#41" * 128, b"-2147483649 2147483648 2147483648"), "LongName", "WideInteger")
            self.assertEqual(notes["LongName"]["ObjectNumber"], 5)
            for value in (b"4" + 38 * b"0" + b".", b"-." + 38 * b"0" + b"1", b"." + 350 * b"0" + b"1"):
                self.advice(values(b"Fraction", value), "RealPrecision")

    def test_content_strings_and_graphics_stack(self):
        for modern in (False, True):
            def tagged(text, n):
                content = b"q " * n + b"/Span << /ActualText " + text + b" >> BDC EMC " + b"Q " * n
                return checks.base(content, extra={5: b"(" + 32768 * b"A" + b")"}, v20=modern)
            self.advice(tagged(b"(" + 32767 * b"\\101" + b")", 28))
            self.advice(tagged(b"<" + 65534 * b"A" + b">", 28))
            for text in (b"(" + 32768 * b"A" + b")", b"<" + 65535 * b"A" + b">"):
                self.advice(tagged(text, 29), "DeepGraphicsState", "LongContentString")

    def test_effective_media_box_and_view_limits(self):
        def sample(box, zoom, override=b"", modern=False):
            return checks.base(extra={
                1: doc.catalog(b"/OpenAction [3 0 R /XYZ null null " + zoom + b"]"),
                2: core.PAGES.replace(b"0 0 120 90", box),
                3: doc.page(b"/Resources << >> /UserUnit 2 " + override)}, v20=modern)
        for zoom in (b"0", b"null", b".08", b"64"):
            self.advice(sample(b"7 4 4 14404", zoom))
        self.advice(sample(b"0 0 2 50", b".079"), "PageExtent", "ViewZoom")
        self.advice(sample(b"0 0 50 14401", b"64.1"), "PageExtent", "ViewZoom")
        self.advice(sample(b"0 0 2 50", b"1", b"/MediaBox [0 0 50 30]"))
        self.advice(sample(b"0 0 50 14401", b"64.1", modern=True))

    def test_thumbnail_extent_by_edition(self):
        for modern in (False, True):
            for width in (106, 107):
                data = checks.base(extra={3: doc.page(b"/Resources << >> /Thumb 5 0 R"),
                    5: core.stream(bytes(width), b"/Width %d /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8" % width)},
                    v20=modern)
                notes = self.advice(data, *([] if modern or width <= 106 else ["ThumbnailExtent"]))
                if notes:
                    self.assertEqual(notes["ThumbnailExtent"]["ObjectNumber"], 5)

    def test_devicen_component_count_guidance(self):
        for modern in (False, True):
            for count in (32, 33, 64):
                names = b" ".join(b"/Ink%d" % index for index in range(count))
                spaces = b"/ColorSpace << /C [/DeviceN [" + names + b"] /DeviceRGB 5 0 R] >>"
                function = core.stream(b"{ " + b"pop " * count + b"1 0 0 }",
                    b"/FunctionType 4 /Domain [" + b"0 1 " * count + b"] /Range [0 1 0 1 0 1]")
                data = checks.base(extra={3: doc.page(b"/Resources << " + spaces + b" >>"), 5: function}, v20=modern)
                expected=[] if count==32 else ["DeviceNChannels"]
                if modern:expected.append("UnusedPageResource")
                self.advice(data,*expected)

                painted = checks.base(b"/C cs " + b"0 " * count + b"scn 0 0 120 90 re f",
                    extra={3: doc.page(b"/Resources << " + spaces + b" >>"), 5: function}, v20=modern)
                self.assertEqual(self.render(painted), (255, 0, 0))
                self.advice(painted, *([] if count == 32 else ["DeviceNChannels"]))

    def test_unused_color_entries_and_default_spaces(self):
        for modern in (False, True):
            def resource(entry):
                return checks.base(extra={3: doc.page(b"/Resources << /ColorSpace 5 0 R >>"),
                    5: b"<< " + entry + b" >>"}, v20=modern)
            self.advice(resource(b"/DefaultGray /DeviceGray /DefaultRGB /DeviceRGB /DefaultCMYK /DeviceCMYK"))
            self.advice(resource(b"/Unused [/CalGray << /WhitePoint [.95 1 1.09] >>]"),
                        *(["UnusedPageResource"] if modern else []))
            for entry in (b"/DefaultGray /DeviceRGB", b"/DefaultRGB [/Lab << /WhitePoint [1 1 1] >>]",
                          b"/DefaultCMYK /DeviceGray", b"/DefaultGray [/Indexed /DeviceRGB 0 <000000>]"):
                self.validate(resource(entry), "color.default")
                self.assertTrue(any(i["ObjectNumber"] == 5 and i["Code"] == "color.default" for i in self.report["Issues"]))
            self.validate(resource(b"/Unused /RGB"), "color.abbreviation")
            self.validate(resource(b"/Unused 42"), "color.definition")
            form = core.stream(b"", b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] "
                                b"/Resources << /ColorSpace << /NeverPainted 6 0 R >> >>")
            bad = checks.base(extra={5: form, 6: b"[/CalRGB << /WhitePoint [1 0 1] >>]"}, v20=modern)
            self.assertEqual(self.validate(bad, "color.white")["color.white"]["ObjectNumber"], 6)

    def test_annex_c_object_and_stream_line_starts(self):
        for modern in (False,True):
            source = checks.base(extra={5:core.stream(b"payload")},v20=modern)
            short = source.replace(b"\n5 0 obj\n",b" 5 0 obj\n")
            short = short.replace(b"payload\nendstream\nendobj",b"payload endstream endobj")
            # Remove a separator by including it among the stored bytes.
            short = short.replace(b"/Length 7 ",b"/Length 8 ")
            self.assertFalse(self.validate(short))
            notes = {n["Code"]:n for n in self.report["PortabilityAdvice"]}
            self.assertEqual(set(notes),{"ObjectLine","EndObjectLine","EndStreamLine"})
            for code,keyword in [("ObjectLine",b"5 0 obj"),("EndStreamLine",b"endstream"),("EndObjectLine",b"endobj")]:
                note = notes[code]
                self.assertEqual(note["Severity"],"Advice")
                self.assertEqual(note["Clause"],"C.4" if modern else "C.2")
                self.assertEqual(note["ObjectNumber"],5)
                self.assertEqual(note["ByteOffset"],short.rindex(keyword))
            self.advice(source)
            self.advice(source.replace(b"payload\nendstream\nendobj",b"payload\rendstream\rendobj"))

    def test_only_stored_stream_lines_are_recovery_candidates(self):
        from io import BytesIO
        import pypdf
        import pymupdf as mu
        import zlib
        for modern in (False,True):
            for eol in (b"",b"head\n",b"head\r\n",b"head\r"):
                payload = eol+b"endstream\nendobj\n99 0 obj\nnot-an-object\nendstream"
                data = checks.base(extra={5:core.stream(payload)},v20=modern)
                self.assertFalse(self.validate(data))
                note, = self.report["PortabilityAdvice"]
                self.assertEqual((note["Code"],note["ObjectNumber"]),("EndStreamInData",5))
                self.assertEqual(note["ByteOffset"],data.index(payload)+len(eol))
                self.assertFalse(self.report["Recovered"])
                self.assertEqual(self.report["ObjectsExamined"],5)
                strict = pypdf.PdfReader(BytesIO(data),strict=True)
                self.assertEqual(strict.get_object(5).get_data(),payload)
                self.assertNotIn(99,strict.xref[0])
                with mu.open(stream=data,filetype="pdf") as src:
                    self.assertFalse(src.is_repaired)
                    self.assertEqual(src.xref_stream_raw(5),payload)
                    self.assertEqual(src.xref_length(),6)
            self.advice(checks.base(extra={5:core.stream(b"% endstream\nendstreams\nendstream-1")},v20=modern))
            self.advice(checks.base(extra={5:core.stream(zlib.compress(payload),b"/Filter /FlateDecode")},v20=modern))

    def test_catalog_upgrade_reassigns_early_advice_to_the_effective_edition(self):
        data = checks.base(extra={1:doc.catalog(b"/Version /2.0")},v20=True).replace(
            b"%PDF-2.0",b"%PDF-1.7")
        # Removing the EOL after the binary comment would swallow the first
        # header. That is a file error as well as a reconstruction hazard.
        self.validate(data.replace(b"\n1 0 obj",b" 1 0 obj"),"CommentOverlap")
        data = data.replace(b">>\nendobj",b">> endobj",1)
        self.assertFalse(self.validate(data))
        self.assertEqual(self.report["EffectiveVersion"],"2.0")
        note, = self.report["PortabilityAdvice"]
        self.assertEqual((note["Clause"],note["Code"],note["ObjectNumber"]),("C.4","EndObjectLine",1))

    def test_letter_and_a4_thumbnail_scale_checks_each_page_owner(self):
        def sample(width,height,papers,modern=False):
            ids = [3,*range(6,5+len(papers))]
            parts = {2:b"<< /Type /Pages /Kids ["+b" ".join(b"%d 0 R"%i for i in ids)+
                       b"] /Count %d >>"%len(ids),
                     5:core.stream(bytes(width*height),b"/Width %d /Height %d /ColorSpace /DeviceGray /BitsPerComponent 8"%(width,height))}
            for i,box in zip(ids,papers,strict=True):
                parts[i] = doc.page(b"/Resources << >> /Thumb 5 0 R /MediaBox "+box)
            return checks.base(extra=parts,v20=modern)
        letter = b"[0 0 612 792]"
        a4 = b"[0 0 595 842]"
        self.advice(sample(76,99,[letter]))
        self.advice(sample(99,77,[letter+b" /Rotate 90"]))
        self.advice(sample(74,105,[a4]))
        self.advice(sample(106,75,[b"[0 0 841.89 595.28]"]))
        self.advice(sample(76,99,[b"[0 0 306 396] /UserUnit 2"]))
        self.advice(sample(32,32,[letter+b" /CropBox [0 0 300 300]"]))
        self.advice(sample(32,32,[letter,a4],modern=True))
        self.advice(sample(32,32,[b"[0 0 300 300]"]))
        for paper in (letter,a4):
            self.advice(sample(54,99,[paper]),"ThumbnailScale")
            self.advice(sample(107,107,[paper]),"ThumbnailScale","ThumbnailExtent")
        notes = self.advice(sample(76,99,[letter,a4]),"ThumbnailScale")
        self.assertEqual((notes["ThumbnailScale"]["Page"],notes["ThumbnailScale"]["ObjectNumber"]),(2,5))
