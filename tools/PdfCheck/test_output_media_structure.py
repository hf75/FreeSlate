"""ISO 32000 chapters 10-14. Independent small documents and paired controls."""
import json
import unittest

import test_pdf as core
import test_document as doc
import test_navigation_validation as navigation
import test_validation as checks
import test_tagged as tagged
from test_path_semantics import state
from test_devicen_attributes import GRAY_FN, RGB_FN


SCREEN = b"<< /Type /Annot /Subtype /Screen /P 3 0 R /Rect [0 0 0 0] >>"
PLAY = b"/S /Rendition /OP 0 /AN 5 0 R /R "
MEDIA = b"<< /S /MR /C << /Type /MediaClip /S /MCD /D << /F (local.bin) >> /CT (audio/basic) >> >>"


def screen_action(contents, objects, modern=False):
    return navigation.pdf(b"/OpenAction << " + contents + b" >>", b"/Annots [5 0 R]", objects, modern)


class TestOutputMediaStructure(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def test_device_parameter_clause_numbers(self):
        for modern in (False, True):
            controls = state(b"/FL 0 /SM 1 /SA false", b"100 i", modern)
            self.validate(controls)
            data = state(b"/FL -1 /SM 2 /SA 0", b"101 i", modern)
            codes = ["content.flatness", "graphics.flatness", "graphics.smoothness", "graphics.adjustment"]
            result = self.validate(data, *codes)
            for code, suffix in zip(codes, (2, 2, 3, 5)):
                self.assertEqual(result[code]["Clause"], f"10.{7 if modern else 6}.{suffix}")

    def test_black_generation_and_transfer_function_arity(self):
        for modern in (False, True):
            self.validate(state(b"/BG " + GRAY_FN + b" /UCR2 /Default /TR2 [/Identity /Identity " +
                                GRAY_FN + b" /Identity]", b"q Q", modern))
            result = self.validate(state(b"/BG2 " + RGB_FN + b" /TR [/Identity /Identity /Identity " +
                                         RGB_FN + b"]", b"q Q", modern), "graphics.black", "graphics.transfer")
            self.assertEqual(result["graphics.transfer"]["Clause"], "10.5" if modern else "10.4")

    def test_halftone_integer_fields_and_transfer_output(self):
        for modern in (False, True):
            def screen(definition):
                return state(b"/HT 5 0 R", b"q Q", modern, {5: core.stream(b"\x00\xff", definition)})
            ht = b"/HalftoneType 6 /Width 2 /Height 1"
            self.validate(screen(ht))
            self.validate(screen(ht.replace(b"Type 6", b"Type 6.0")), "halftone.type")
            self.validate(screen(ht.replace(b"Width 2", b"Width 2.0")), "halftone.dimensions")
            self.validate(screen(ht + b" /TransferFunction " + RGB_FN), "halftone.transfer")

    def test_unpainted_soft_mask_definition(self):
        form = core.stream(b"", b"/Subtype /Form /BBox [0 0 10 10] /Resources << >> "
                           b"/Group << /S /Transparency /I true /CS /DeviceGray >>")
        for modern in (False, True):
            def mask(fn):
                return state(b"/SMask << /S /Alpha /G 5 0 R /TR " + fn + b" >>", b"q Q", modern, {5: form})
            self.validate(mask(GRAY_FN))
            self.validate(mask(RGB_FN), "smask.transfer")
            self.validate(state(b"/SMask << /Type /Other /S /Other >>", b"q Q", modern),
                          "smask.type", "smask.subtype", "smask.group")

    def test_rendition_screen_target_and_selector(self):
        for modern in (False, True):
            def action(rendition, target=SCREEN):
                return screen_action(PLAY + rendition, {5: target}, modern)
            self.validate(action(b"<< /Type /Rendition /S /SR /R [" + MEDIA + b" << /S /MR /P << /PL << "
                                 b"/A [<< /PID << /U (vnd.adobe.swname:EXMP_Test) >> >>] >> >> >>] >>"))
            self.validate(action(MEDIA, SCREEN.replace(b"/Screen", b"/Text")), "ActionParameter")
            self.validate(action(MEDIA, SCREEN.replace(b"/P 3 0 R", b"")), "annotation.screenPage")
            self.validate(navigation.action(PLAY + MEDIA, {5: SCREEN}, modern), "annotation.screenPage")
            self.validate(action(b"<< /S /SR /R [42] >>"), "MediaDictionary")
            self.validate(action(b"<< /S /MR /SP 12 >>"), "MediaParameter")

    def test_rendition_sections_media_source_and_type(self):
        for modern in (False, True):
            def nested(inner, extra=None):
                wrapper = b"<< /S /MR /C << /S /MCS /D " + inner + b" >> >>"
                return screen_action(PLAY + wrapper, {5: SCREEN, **(extra or {})}, modern)
            form = core.stream(b"", b"/Subtype /Form /BBox [0 0 10 10] /Resources << >>")
            self.validate(nested(b"<< /S /MCD /D 6 0 R >>", {6: form}))
            self.validate(nested(b"<< /S /MCD /D 6 0 R /CT (audio/basic) >>", {6: form}), "MediaParameter")
            self.validate(nested(b"<< /S /MCD /D << /FS /URL /F (bad) >> >>"), "attachment.url")
            self.validate(nested(b"<< /S /MCD /D << /F (x) >> /CT <80> >>"), "MediaParameter")

    def test_shared_renditions_and_cycles(self):
        shared = b"<< /S /SR /R [7 0 R 7 0 R] >>"
        self.validate(screen_action(PLAY + b"6 0 R", {5: SCREEN, 6: shared, 7: MEDIA}))
        self.source.write_bytes(screen_action(PLAY + b"6 0 R", {5: SCREEN, 6: shared, 7: b"<< /S /SR /R [6 0 R] >>"}))
        result = core.probe("validate", self.source, timeout=20)
        report = json.loads(result.stdout)
        self.assertEqual(result.returncode, 3, report)
        self.assertEqual([(i["Code"], i["Severity"]) for i in report["Issues"]], [("MediaCycle", "Limitation")])

    def test_structure_integer_lexemes(self):
        for key, old, bad, code in ((5, b"/ParentTreeNextKey 9", b"/ParentTreeNextKey 9.0", "structure.parentNext"),
                                    (7, b"/K 0", b"/K 0.0", "structure.mcid"),
                                    (8, b"/MCID 2", b"/MCID 2.0", "structure.mcid")):
            self.validate(tagged.tagged([(key, old, bad)]), code)

    def test_structure_text_types_and_encoding(self):
        for modern in (False, True):
            def data(text):
                return checks.base(extra={1: doc.catalog(b"/StructTreeRoot 5 0 R"),
                    5: b"<< /Type /StructTreeRoot /K 6 0 R >>",
                    6: b"<< /Type /StructElem /S /Document /P 5 0 R " + text + b" >>"}, v20=modern)
            self.validate(data(b"/T (Title) /Alt <FEFF0041>"))
            self.validate(data(b"/T /Title /ActualText 4"), "structure.text")
            self.validate(data(b"/Alt <FEFFD800>"), "TextEncoding")

    def test_structure_text_errors_keep_object_numbers(self):
        data = tagged.tagged([(7, b"/E (Full name)", b"/Alt <4100>"),
                              (8, b"/Phoneme (test)", b"/Alt <4200>")])
        self.validate(data, "UndefinedPdfDocEncoding")
        self.assertEqual(sorted(i["ObjectNumber"] for i in self.report["Issues"]
                                if i["Code"] == "UndefinedPdfDocEncoding"), [7, 8])
