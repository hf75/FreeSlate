"""Trap network proofs for the two revision policies and selectable appearances."""
import unittest
import test_pdf as core
import test_document as doc
import test_annotation_validation as annotations
from test_dss import append
from test_plates import TestPlateRendering as _Rendering
from test_validation import base

plate = _Rendering.plate
del _Rendering

VERSION = b"/Version [4 0 R] /AnnotStates []"
DATE = b"/LastModified (D:20261217120500+01'00')"
ALT = b"/AS /Light /F 68 /AP << /N << /Light 6 0 R /Dark 7 0 R >> >> "
PARAMS = b"/PCM /DeviceCMYK /TrapRegions [8 0 R] /SeparationColorNames [/Varnish /Silver] /TrapStyles (Thin)"


def stream(paint, extra):
    return core.stream(paint + b" 0 0 120 90 re f", b"/Subtype /Form /BBox [0 0 120 90] " + extra)


def example(version=VERSION, page=b"", more=None, alt=ALT, props=PARAMS, other=False, modern=False):
    annot = annotations.annot(b"TrapNet", alt + version, b"0 0 120 90")
    ids = b"9 0 R 5 0 R" if other else b"5 0 R"
    return base(b"", {3: doc.page(page + b"/Annots [" + ids + b"]"),
                      5: annot, 6: stream(b".25 0 0 0 k", props),
                      7: stream(b".75 0 0 0 k", b"/PCM /DeviceCMYK"),
                      8: b"<< /Type /TrapRegion >>", **(more or {})}, v20=modern)


class TestTrapNetworks(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    audit = annotations.TestAnnotationValidation.audit
    plate = plate

    def read(self, data, status):
        result, = self.inspect(data)["TrapNetworks"]
        self.assertEqual(result["Status"], status, result)
        return result

    def test_select_printed_trap_without_changing_normal_appearance(self):
        for modern in (False, True):
            data = example(modern=modern)
            traps = self.read(data, "Matched")
            self.assertEqual((traps["AnnotationIndex"], traps["State"], traps["Revision"]), (0, "Light", 1))
            a, b = traps["Alternatives"]
            self.assertEqual(a, dict(State="Light", ProcessColorModel="DeviceCMYK",
                                      Colorants=["Varnish", "Silver"], Regions=[8], Styles="Thin", Selected=True))
            self.assertFalse(b["Selected"])
            for args, lightness in [((),191), (("--trap-state", "Dark"),64), (("--omit-traps",),255)]:
                self.assertEqual(self.plate(data, "Cyan", *args).getpixel((12,12)), lightness)
            self.plate(data, "Cyan", "--trap-state", "Missing", reject="appearance state")
            self.plate(data, "Cyan", "--trap-state", "Dark", "--omit-traps", reject="appearance state")
            self.assertEqual(self.read(data, "Matched"), traps)

    def test_date_comparison_normalizes_offsets(self):
        alt = b"/AS /One /F 68 /AP << /N 6 0 R >> "
        for when in (b"20261217110459Z", b"20261217110500Z"):
            data = example(DATE, b"/LastModified (D:" + when + b")", alt=alt)
            self.read(data, "DateOnly")
            self.audit(data)
        stale = example(DATE, b"/LastModified (D:20261217110501Z)", alt=alt)
        self.read(stale, "Stale")
        self.audit(stale, "trapObsolete")
        self.plate(stale, "Cyan", reject="out of date")
        self.assertEqual(self.plate(stale, "Cyan", "--omit-traps").getextrema(), (255,255))
        self.audit(example(b"/LastModified (not a date)"), "trapDate")

    def test_version_catches_reused_object_number(self):
        data = example()
        self.read(append(data, {9: b"(unrelated)"}), "Matched")
        stale = append(data, {4: core.stream(b"0 0 1 1 re f")})
        self.read(stale, "Stale")
        self.audit(stale, "trapObsolete")
        self.plate(stale, "Cyan", reject="out of date")
        self.plate(stale, "Cyan", "--omit-traps")

    def test_trap_resource_closure_includes_nested_forms_and_opi(self):
        objects = {9: core.stream(b"", b"/Subtype /Form /BBox [0 0 2 2] /OPI 10 0 R "
                                  b"/Resources << /ExtGState << /G 11 0 R >> >>"),
                   10: b"<< >>", 11: b"<< /LW 1 >>"}
        page = b"/Resources << /XObject << /F 9 0 R >> /ProcSet [/PDF] /ColorSpace << /C /DeviceRGB >> >>"
        all_items = b"/Version [11 0 R /DeviceRGB 9 0 R 4 0 R 10 0 R] /AnnotStates []"
        data = example(all_items, page, objects)
        self.read(data, "Matched")
        self.read(append(data, {11: b"<< /LW 2 >>"}), "Stale")
        for missing in (b"11 0 R", b"9 0 R", b"/DeviceRGB", b"10 0 R", b"4 0 R"):
            self.read(example(all_items.replace(missing, b""), page, objects), "Stale")

    def test_trap_annotation_states_follow_annots_order(self):
        for state, value in [(b"/Yes",b"/AS /Yes"), (b"null",b"")]:
            data = example(b"/Version [4 0 R] /AnnotStates [" + state + b"]",
                           more={9: annotations.annot(data=value)}, other=True)
            self.read(data, "Matched")
            self.read(append(data, {9: annotations.annot(data=b"/AS /No")}), "Stale")

    def test_trap_data_validates_every_alternate(self):
        for key, prop in [("trapProcess", b"/PCM /Bad"),
                          ("trapColorants", b"/PCM /DeviceN /SeparationColorNames [(Ink)]"),
                          ("trapRegion", b"/PCM /DeviceRGB /TrapRegions [<< >>]"),
                          ("trapStyles", b"/PCM /DeviceCMY /TrapStyles /Name")]:
            data = example(props=prop, alt=ALT.replace(b"/AS /Light", b"/AS /Dark"))
            self.audit(data, key)
            self.read(data,"Invalid")
        self.audit(example(VERSION + b" /FontFauxing [8 0 R]"), "trapFont")
        self.audit(example(more={7: b"42"}), "trapAppearance")
