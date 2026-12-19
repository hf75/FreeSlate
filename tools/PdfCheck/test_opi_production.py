"""ISO 32000-1/-2 14.11.7, passive OPI metadata and caller-supplied pixels."""
from base64 import b64decode, b64encode
import json
import os
import subprocess
import unittest

import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_validation as diag
import test_prepress_proxies as opi
import test_image_samples as samples
import test_incremental_copy as incremental
from test_access_rights import encrypted


def b64(data):
    return b64encode(data).decode("ascii")


def bitmap(width, height, data, bits=8, components=1):
    return dict(Width=width, Height=height, Components=components, BitsPerSample=bits, Data=b64(data))


def fixture(modern=False, form=False, extra=b"", signed=False):
    node = (core.stream(b"0 0 1 1 re f", b"/Subtype /Form /Type /XObject /BBox [0 0 1 1] /Resources << >> " + extra)
            if form else samples.image(b"\x9c", extra=extra, compress=True))
    parents = core.PAGES[:-2] + b"/Resources << /XObject << /Ref 5 0 R /Other 5 0 R >> >> >>"
    objects = {2: parents, 3: core.PAGE, 5: node}
    if signed:
        objects[1] = doc.catalog(b"/AcroForm << /SigFlags 1 /Fields [] >>")
    return diag.base(b"q 60 0 0 40 10 5 cm /Ref Do Q", objects, modern)


LEGACY = dict(Version="1.3", File=b64(b"../unavailable.tif"), Size=[4, 2], CropRect=[0, 0, 4, 2],
              Position=[20, 2, 22, 7, 26, 8, 24, 3])
MODERN = dict(Version="2.0", File=b64(b"proxy.tif"), MainImage=b64(b"\x80original\xff"))


class TestOpiProduction(unittest.TestCase):
    setUp = core.TestImport.setUp
    read = incremental.TestIncrementalCopy.read
    validate = diag.TestValidation.validate

    def request(self, data, args, fail=False, password=""):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "press-opi", self.source, *args], capture_output=True,
                              env=dict(os.environ, FREESLATE_PDF_PASSWORD=password), timeout=45)
        self.assertEqual(self.source.read_bytes(), data)
        if fail:
            self.assertNotEqual(proc.returncode, 0)
            return
        self.assertEqual(proc.returncode, 0, proc.stderr)
        if proc.stdout:
            return json.loads(proc.stdout)

    def update(self, data, attributes, fail=False, password=""):
        request, output = self.out / "opi.json", self.out / "update.pdf"
        output.unlink(missing_ok=True)
        edit = dict(Page=1, Resource="Ref", Attributes=attributes)
        request.write_text(json.dumps(edit), encoding="utf-8")
        self.request(data, ["--edit", request, output, "--compress"], fail, password)
        if fail:
            self.assertFalse(output.exists())
            return
        saved = output.read_bytes()
        self.assertTrue(saved.startswith(data))
        with mu.open(stream=saved, filetype="pdf") as handle:
            if handle.needs_pass:
                self.assertTrue(handle.authenticate(password))
            self.assertFalse(handle.is_repaired)
        before = self.read(data, password).pages[0]["/Resources"]["/XObject"]
        after = self.read(saved, password).pages[0]["/Resources"]["/XObject"]
        self.assertEqual(after.raw_get("/Other").idnum, 5)
        self.assertEqual(after["/Ref"].get_data(), before["/Ref"].get_data())
        self.assertNotEqual(after.raw_get("/Ref").idnum, before.raw_get("/Ref").idnum)
        return saved, after.raw_get("/Ref").idnum, after["/Ref"]

    def proof(self, data, number, raster, fail=False):
        path = self.out / "pixels.json"
        path.write_text(json.dumps(raster), encoding="utf-8")
        return self.request(data, [str(number), "--proof", path], fail)

    def test_dictionary_reference_legacy_defaults_and_white_samples(self):
        for modern in (False, True):
            info = opi.MINIMAL.replace(b"(external-source.tif)", b"<< /Type /Filespec /F (source.tif) /UF (unicode) >>")
            data = opi.proxy(modern, b"1.3", info)
            item = self.request(data, ["5"])
            self.assertEqual(item["Subtype"], "Image")
            self.assertEqual(item["Specification"]["UnicodeName"], "unicode")
            a = item["Attributes"]
            self.assertEqual((a["File"], a["CropFixed"]), (b64(b"source.tif"), a["CropRect"]))
            self.assertEqual((a["Tint"], a["ColorType"], a["Transparency"], a["Overprint"]), (1, "Spot", True, False))
            self.assertEqual(a["Color"], dict(Cyan=0, Magenta=0, Yellow=0, Black=1, Name=b64(b"Black")))
            proof = self.proof(data, 5, bitmap(3, 1, bytes([255, 0, 127])))
            self.assertEqual(proof["Colorants"], [b64(b"Black")])
            self.assertEqual(b64decode(proof["Samples"]), bytes([0, 255, 128]))
            self.assertEqual(b64decode(proof["Alpha"]), bytes([0, 255, 255]))

    def test_comment_order_copy_on_write_and_gray_transfer(self):
        options = dict(LEGACY, Id=b64(b"\x00\xff"), Comments="Épreuve", CropFixed=[1, 0, 3, 2],
                       Resolution=[300, 240], ColorType="Process", Tint=.5, Overprint=True,
                       Color=dict(Cyan=1, Magenta=0, Yellow=.5, Black=0, Name=b64(b"ink")),
                       ImageType=[1, 2], GrayMap=[0, 16384, 32768, 65535], Transparency=False,
                       Tags=[dict(Number=271, Values=["scanner"])])
        for modern in (False, True):
            data, number, owner = self.update(fixture(modern), options)
            self.validate(data)
            fields = owner["/OPI"]["/1.3"]
            names = "Type Version F ID Comments Size CropRect CropFixed Position Resolution ColorType Color Tint Overprint ImageType GrayMap Transparency Tags"
            self.assertEqual(list(fields), ["/" + name for name in names.split()])
            a = self.request(data, [str(number)])["Attributes"]
            self.assertEqual({key:a[key] for key in options}, options)
            proof = self.proof(data, number, bitmap(4, 2, bytes([0b00001111, 0b11011000]), bits=2))
            self.assertEqual((proof["Width"], proof["Height"], proof["Position"]), (2, 2, options["Position"]))
            self.assertEqual(proof["ColorSpace"], "DeviceCMYK")
            self.assertEqual(b64decode(proof["Samples"]), bytes([128, 0, 64, 0, 0, 0, 0, 0, 96, 0, 48, 0, 64, 0, 32, 0]))
            self.assertTrue(proof["Overprint"])
            self.assertEqual(b64decode(proof["Alpha"]), b"\xff" * 4)
            cleared, _, fresh = self.update(data, None)
            self.validate(cleared)
            self.assertNotIn("/OPI", fresh)

    def test_main_image_cropped_ink_channels_integer_and_fractional_tints(self):
        options = dict(MODERN, Tags=[dict(Number=272, Values=["A", "B"])], Size=[2, 1], CropRect=[.5, 0, 2, 1],
                       Overprint=True, InkMode="monochrome", IncludedImageDimensions=[2, 1], IncludedImageQuality=2,
                       Inks=[dict(Name=b64(b"Cyan"), Tint=1), dict(Name=b64(b"Plate"), Tint=.5)])
        for modern in (False, True):
            data, number, owner = self.update(fixture(modern, True), options)
            self.validate(data)
            names = "Type Version F MainImage Tags Size CropRect Overprint Inks IncludedImageDimensions IncludedImageQuality"
            self.assertEqual(list(owner["/OPI"]["/2.0"]), ["/" + name for name in names.split()])
            a = self.request(data, [str(number)])["Attributes"]
            self.assertEqual({key:a[key] for key in options}, options)
            proof = self.proof(data, number, bitmap(4, 1, bytes([31, 0, 127, 255])))
            self.assertEqual((proof["Width"], proof["Height"], proof["Position"]), (3, 1, None))
            self.assertEqual(proof["Colorants"], [ink["Name"] for ink in options["Inks"]])
            self.assertEqual(b64decode(proof["Samples"]), bytes([255, 128, 128, 64, 0, 0]))
            self.assertEqual(b64decode(proof["Alpha"]), b"\xff" * 3)

    def test_registration_and_full_color_local_pixels(self):
        data = opi.proxy(True, b"2.0", opi.SECOND+b" /Inks /registration", True)
        proof = self.proof(data, 5, bitmap(1, 1, b"\x7f\xff", bits=16))
        self.assertEqual((proof["Colorants"], b64decode(proof["Samples"])), ([b64(b"All")], b"\x80"))
        rgb = bitmap(1, 1, b"\xff\x01\x33", components=3)
        self.proof(data, 5, rgb, True)
        full = opi.proxy(True, b"2.0", opi.SECOND+b" /Inks /full_color", True)
        proof = self.proof(full, 5, rgb)
        self.assertEqual((proof["ColorSpace"], proof["Samples"]), ("DeviceRGB", rgb["Data"]))
        self.proof(full, 5, dict(rgb, Width=2), True)

    def test_malformed_edits_and_restricted_histories(self):
        for options in [MODERN, dict(LEGACY, GrayMap=[1, 2, 3]), dict(LEGACY, MainImage=b64(b"x")),
                        dict(LEGACY, Position=[0]*7), dict(LEGACY, Tags=[dict(Number=1, Values=["Ä"])])]:
            self.update(fixture(), options, True)
        self.update(fixture(signed=True), LEGACY, True)
        self.update(fixture(extra=b"/StructParent 2"), LEGACY, True)
        protected = encrypted(mu.PDF_ENCRYPT_AES_128, 0, fixture())
        self.update(protected, LEGACY, True, password="reader")
        data, number, _ = self.update(protected, LEGACY, password="owner")
        self.request(data, [str(number)], True, password="reader")
        self.assertEqual(self.request(data, [str(number)], password="owner")["Attributes"]["File"], LEGACY["File"])

    def test_postscript_owner_and_ignored_stencil_data(self):
        opidata = b"/OPI << /1.3 << " + opi.MINIMAL + b" >> >>"
        unsupported = core.stream(b"", b"/Type /XObject /Subtype /PS " + opidata)
        self.validate(samples.hidden(False, unsupported), "opi.owner")
        self.request(samples.hidden(False, unsupported), ["5"], True)
        mask = samples.image(b"\x80", space=None, depth=1, extra=b"/ImageMask true /OPI << /bad 42 >>")
        for modern in (False, True):
            data = samples.hidden(modern, mask)
            self.validate(data)
            self.request(data, ["5"], True)
