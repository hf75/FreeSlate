"""ISO 32000-1/-2, 14.11.6. Trap forms generated from external tickets."""
import json
import os
import subprocess
import unittest

import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_incremental_copy as incremental
import test_plates as printing
import test_preseparated as separated
import test_trap_networks as stored
import test_trapping as local
import test_validation as diag
from test_access_rights import encrypted
from test_dss import append
from check_session import probe

DRAW = b"0 0 1 0 k 0 0 60 90 re f 1 0 0 0 k 60 0 60 90 re f"


def preset(state="Fine", width=1, **options):
    return dict(State=state, Job=dict(Width=width, **options), Style=state + " proof")


def ticket(*presets, dpi=72, **options):
    return dict(Presets=list(presets), Dpi=dpi, **options)


class TestTrapRevision(unittest.TestCase):
    setUp = core.TestImport.setUp
    read = incremental.TestIncrementalCopy.read

    plate = printing.TestPlateRendering.plate
    inspect = doc.TestDocument.inspect

    def validate(self, data):
        # The unprofiled CMYK input may also be previewed as RGB. Keep
        # that single colour conversion warning separate from file errors.
        self.source.write_bytes(data)
        proc = probe(core.CHECK, "validate", self.source, timeout=30)
        report = json.loads(proc.stdout)
        self.assertIn(proc.returncode, {0, 3}, report)
        self.assertEqual(report["PagesExamined"], report["PageCount"])
        self.assertEqual(report["OmittedIssues"], 0)
        for finding in report["Issues"]:
            self.assertEqual((finding["Severity"], finding["Code"], finding["Message"]),
                             ("Limitation", "ReaderWarning", "DeviceCMYK converted without output profile"))

    def write(self, source, options, *args, fail=False, password=""):
        self.source.write_bytes(source)
        target = self.out / "press.pdf"
        target.unlink(missing_ok=True)
        request = self.out / "ticket.json"
        request.write_text(json.dumps(options), encoding="utf-8")
        proc = subprocess.run([*core.CHECK, "press-traps", self.source, "1", target, request, *args],
                              env=dict(os.environ, FREESLATE_PDF_PASSWORD=password), capture_output=True, timeout=90)
        self.assertEqual(self.source.read_bytes(), source)
        if fail:
            self.assertNotEqual(proc.returncode, 0)
            self.assertFalse(target.exists())
            return
        self.assertEqual(proc.returncode, 0, proc.stderr)
        output = target.read_bytes()
        if "--separate" not in args:
            self.assertTrue(output.startswith(source))
        with mu.open(stream=output, filetype="pdf") as handle:
            if handle.needs_pass:
                self.assertTrue(handle.authenticate(password))
            self.assertFalse(handle.is_repaired)
        return output

    def test_external_ticket_creates_last_annotation_with_ordered_states(self):
        for modern in (False, True):
            source = printing.proof(DRAW, modern=modern)
            options = ticket(preset(), preset("Broad", 3, InkFraction=.5), State="Broad")
            output = self.write(source, options, "--compress")
            self.validate(output)
            reader = self.read(output)
            page = reader.pages[0]
            item, = page["/Annots"]
            trap = item.get_object()
            self.assertEqual((trap["/Subtype"], trap["/F"], trap["/AS"]), ("/TrapNet", 68, "/Broad"))
            normal = trap["/AP"]["/N"]
            self.assertEqual(set(normal), {"/Broad", "/Fine"})
            for state in normal:
                form = normal[state]
                self.assertEqual((form["/Subtype"], form["/PCM"]), ("/Form", "/DeviceCMYK"))
                self.assertEqual(form["/TrapStyles"], state[1:] + " proof")
                self.assertNotIn("/TrapRegions", form)
                self.assertIn(b" re f", form.get_data())
            if modern:
                self.assertEqual(trap["/LastModified"], page["/LastModified"])
                self.assertNotIn("/Version", trap)
                self.assertNotIn("/AnnotStates", trap)
            else:
                self.assertNotIn("/LastModified", trap)
                self.assertEqual([r.idnum for r in trap["/Version"]], [4])
                self.assertEqual(trap["/AnnotStates"], [])
            net, = self.inspect(output)["TrapNetworks"]
            self.assertEqual(net["Status"], "DateOnly" if modern else "Matched")
            self.assertEqual(net["Alternatives"][0]["Colorants"], list(printing.PROCESS))
            self.assertEqual(self.plate(output, "Cyan").tobytes(), self.plate(source, "Cyan").tobytes())
            expected = self.plate(source, "Yellow", *local.job(3, InkFraction=.5))
            self.assertEqual(self.plate(output, "Yellow").tobytes(), expected.tobytes())
            fine = self.plate(output, "Yellow", "--trap-state", "Fine")
            self.assertEqual(fine.tobytes(), self.plate(source, "Yellow", *local.job()).tobytes())

    def test_stale_replacement_rebuilds_dependencies_and_other_annotation_states(self):
        stale = append(stored.example(more={9: stored.annotations.annot(data=b"/AS /On")}, other=True), {4: core.stream(DRAW)})
        net, = self.inspect(stale)["TrapNetworks"]
        self.assertEqual(net["Status"], "Stale")
        self.write(stale, ticket(), "--separate", "1.7", fail=True)
        output = self.write(stale, ticket(preset("New", 2)))
        trap, = self.inspect(output)["TrapNetworks"]
        self.assertEqual((trap["AnnotationIndex"], trap["Status"], trap["State"]), (1, "Matched", "New"))
        reader = self.read(output)
        self.assertEqual([r.idnum for r in reader.pages[0]["/Annots"]], [9, 5])
        self.assertEqual(reader.get_object(5)["/AnnotStates"], ["/On"])
        self.assertEqual(list(reader.get_object(5)["/AP"]["/N"]), ["/New"])
        self.assertEqual(self.plate(output, "Yellow").getpixel((61, 10)), 0)
        changed = append(output, {4: core.stream(b"")})
        self.assertEqual(self.inspect(changed)["TrapNetworks"][0]["Status"], "Stale")

    def test_nested_resources_and_opi_are_tracked_once_without_procsets(self):
        extra = {5: core.stream(b"", b"/Subtype /Form /BBox [0 0 1 1] /OPI 6 0 R "
                                 b"/Resources << /ExtGState << /G 7 0 R >> >>"),
                 6: b"<< >>", 7: b"<< /LW 1 >>"}
        resources = b"/ProcSet [/PDF] /XObject << /F 5 0 R /Again 5 0 R >> /ColorSpace << /C /DeviceRGB >>"
        source = printing.proof(DRAW, extra=resources, objects=extra, modern=False)
        output = self.write(source, ticket(preset()))
        trap = self.read(output).pages[0]["/Annots"][-1].get_object()
        self.assertCountEqual([getattr(v, "idnum", v) for v in trap["/Version"]], [4, 5, 6, 7, "/DeviceRGB"])
        self.assertEqual(self.inspect(output)["TrapNetworks"][0]["Status"], "Matched")
        self.assertEqual(self.inspect(append(output, {7: b"<< /LW 2 >>"}))["TrapNetworks"][0]["Status"], "Stale")
        data = stored.example(stored.VERSION + b" /FontFauxing [9 0 R]", more={
            9: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"})
        self.assertEqual(self.inspect(data)["TrapNetworks"][0]["SubstitutedFonts"], ["Helvetica"])

    def test_rotated_scaled_frame_zone_and_spot_ink(self):
        page = doc.page(b"/Resources << >> /Rotate 90 /UserUnit 2 /CropBox [10 10 110 80]")
        source = diag.base(DRAW, {3: page}, True)
        zone = dict(Left=0, Top=60, Width=70, Height=80)
        output = self.write(source, ticket(preset(Zones=[zone]), dpi=144))
        self.validate(output)
        expected = self.plate(source, "Yellow", *local.job(Zones=[zone]), dpi=144)
        self.assertEqual(expected.getpixel((40, 200)), 0)
        self.assertEqual(self.plate(output, "Yellow", dpi=144).tobytes(), expected.tobytes())
        spot = printing.proof(b"1 0 0 0 k 0 0 60 90 re f /Spot cs .85 scn 60 0 60 90 re f", extra=printing.SPOT)
        options = dict(Densities={"RedInk": .1})
        saved = self.write(spot, ticket(preset(**options)))
        self.validate(saved)
        net, = self.inspect(saved)["TrapNetworks"]
        self.assertEqual(net["Alternatives"][0]["Colorants"], ["RedInk"])
        self.assertEqual(self.plate(saved, "RedInk").tobytes(), self.plate(spot, "RedInk", *local.job(**options)).tobytes())

    def test_preseparation_follows_trapping_and_rebuilds_each_version(self):
        for edition in ("1.7", "2.0"):
            source = printing.proof(DRAW, modern=edition == "2.0")
            output = self.write(source, ticket(preset()), "--separate", edition, "--compress")
            self.validate(output)
            reader = self.read(output)
            self.assertEqual(len(reader.pages), 4)
            pages = [p.indirect_reference.idnum for p in reader.pages]
            for page, ink in zip(reader.pages, printing.PROCESS, strict=True):
                info = page["/SeparationInfo"]
                self.assertEqual(info["/DeviceColorant"], "/" + ink)
                self.assertEqual([r.idnum for r in info["/Pages"]], pages)
                trap = page["/Annots"][-1].get_object()
                deps = [page.raw_get("/Contents").idnum, page["/Resources"]["/XObject"].raw_get("/Plane").idnum]
                self.assertEqual([r.idnum for r in trap["/Version"]], deps)
            for ink in ["Cyan", "Yellow"]:
                expected = self.plate(source, ink, *local.job())
                self.assertEqual(self.plate(output, ink).tobytes(), expected.tobytes())
            self.plate(output, "Yellow", *local.job(), reject="before preseparation")
            self.write(output, ticket(preset()), fail=True)

    def test_export_preserves_existing_alternatives_without_retrapping(self):
        source = stored.example()
        output = self.write(source, ticket(), "--separate", "1.7")
        self.validate(output)
        for args in [(), ("--trap-state", "Dark"), ("--omit-traps",)]:
            self.assertEqual(self.plate(output, "Cyan", *args).tobytes(), self.plate(source, "Cyan", *args).tobytes())
        plain = self.write(local.PROOF, ticket(), "--separate", "1.7")
        self.assertTrue(all("/Annots" not in page for page in self.read(plain).pages))

    def test_bad_tickets_and_protected_histories_leave_no_output(self):
        for options in (ticket(), ticket(preset(), preset()), ticket(preset(), State="Missing"), ticket(preset(width=-1))):
            self.write(local.PROOF, options, fail=True)
        self.write(separated.separated(), ticket(preset()), fail=True)
        blocked = diag.base(DRAW, {1: doc.catalog(b"/AcroForm << /SigFlags 1 /Fields [] >>")})
        self.write(blocked, ticket(preset()), fail=True)
        restricted = encrypted(mu.PDF_ENCRYPT_AES_128, 0, local.PROOF)
        self.write(restricted, ticket(preset()), fail=True, password="reader")
        output = self.write(restricted, ticket(preset()), password="owner")
        self.assertEqual(self.read(output, "owner").pages[0]["/Annots"][0].get_object()["/F"], 68)
