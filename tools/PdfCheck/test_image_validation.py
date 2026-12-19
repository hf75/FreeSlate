"""Image dictionaries and masks not reached by a painted Do operator."""
import unittest
import test_pdf as core
import test_validation as checks


def image(extra=b"", dimensions=b"/Width 1 /Height 1", color=b"/ColorSpace /DeviceRGB", bits=b"/BitsPerComponent 8"):
    width = 2 if dimensions == b"/Width 2 /Height 1" else 1
    components = 3 if color == b"/ColorSpace /DeviceRGB" else 1
    data = bytes(width*components)
    return core.stream(data, b"/Subtype /Image " + b" ".join((dimensions, color, bits, extra)))


def example(main, *objects, v20=False):
    return checks.base(extra={i: obj for i, obj in enumerate((main, *objects), 5)}, v20=v20)


class TestImageDictionaries(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate

    def test_unused_image_dictionary(self):
        self.validate(example(image(b"/Type /XObject /Interpolate false /Intent /Perceptual")))
        invalid = image(b"/Type /Annot /ImageMask 0 /Intent 2", b"/Width 1.5 /Height 0", b"/ColorSpace /Pattern", b"")
        issues = self.validate(example(invalid), "image.dimensions", "image.type", "image.space", "image.flags",
                               "image.intent", "image.bits")
        self.assertEqual(issues["image.flags"]["ObjectNumber"], 5)

    def test_masks_and_decode_pairs(self):
        parent = image(b"/Mask 6 0 R")
        self.validate(example(parent, image(b"/ImageMask true /Decode [1 0]", color=b"", bits=b"")))
        self.validate(example(parent, image(b"/ImageMask true /Mask [0 0] /Decode [0 2]")),
                      "image.stencil", "image.stencilDecode")
        self.validate(example(parent, image()), "image.mask")
        self.validate(example(image(b"/Decode [0 1 1 0]")), "image.decode")
        self.validate(example(image(b"/Decode [0 1 1 0 0 (bad)]")), "image.decode")

    def test_colour_key_bounds(self):
        self.validate(example(image(b"/Mask [0 0 255 255 12 13]")))
        self.validate(example(image(b"/Mask [0 0]")), "image.keyCount")
        for value in (b"0.1 1", b"-1 2", b"40 20", b"0 256"):
            self.validate(example(image(b"/Mask [0 0 0 0 " + value + b"]")), "image.keyRange")

    def test_soft_mask_matte_uses_parent_space_and_grid(self):
        parent = image(b"/SMask 6 0 R")
        gray = b"/ColorSpace /DeviceGray"
        double_width = b"/Width 2 /Height 1"
        self.validate(example(parent, image(color=gray, dimensions=double_width)))
        self.validate(example(parent, image(b"/Matte [0 0 0]", color=gray), v20=True))
        self.validate(example(parent, image(b"/Matte [0 0 0]", color=gray, dimensions=double_width)), "image.matte")
        self.validate(example(parent, image(b"/Matte [0]", color=gray)), "image.matte")
        self.validate(example(parent, image()), "image.softMask")
        self.validate(example(parent, image(b"/SMask 5 0 R", color=gray)), "image.softMask")

    def test_jpx_embedded_mask_and_alternates(self):
        gray = image(color=b"/ColorSpace /DeviceGray")
        self.validate(example(image(b"/Filter /JPXDecode /SMaskInData 1 /SMask 6 0 R"), gray), "image.embeddedMask")
        main = image(b"/Alternates [<< /Image 6 0 R /DefaultForPrinting true >>]")
        self.validate(example(main, gray))
        self.validate(example(main, image(b"/Alternates [<< /Image 5 0 R >>]")), "image.alternate")
        self.validate(example(image(b"/Alternates 6 0 R"), gray), "image.alternates")
