"""Independent paired controls for ISO 32000-1 §§7.3.8.2 and 7.4.2 to 7.4.5."""
import base64
import json
import unittest
import zlib

import test_pdf as core
import test_validation as checks


def encoded(name, data, params=None):
    entries = b"/Filter /" + name
    if params is not None:
        entries += b" /DecodeParms << " + params + b" >>"
    return checks.base(extra={5: core.stream(data, entries)})


def lzw(codes, early=1):
    """Pack a known sequence of LZW code words, including explicit clears."""
    fields = []
    count = 0
    for code in codes:
        width = 9 + sum(count >= n - early for n in (255, 767, 1791))
        fields.append(f"{code:0{width}b}")
        count = 0 if code == 256 else count + 1
    bits = "".join(fields)
    bits += "0" * (-len(bits) % 8)
    return int(bits, 2).to_bytes(len(bits) // 8, "big")


class TestFilterValidation(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def test_hex_odd_nibble_whitespace_and_invalid_digits(self):
        self.validate(encoded(b"ASCIIHexDecode", b"\x00 1A\tc\r\nF\x0c3>"))
        self.validate(encoded(b"ASCIIHexDecode", b">"))
        for raw, code in [(b"1234", "ASCIIHexEOD"), (b"FEG>", "ASCIIHexDigit"),
                          (b"00>>", "FilterTrailingData")]:
            with self.subTest(data=raw):
                issue = self.validate(encoded(b"ASCIIHexDecode", raw), code)[code]
                self.assertEqual(issue["ObjectNumber"], 5)
                self.assertIsNone(issue["Page"])

    def test_ascii85_termination_and_tuples(self):
        self.validate(encoded(b"ASCII85Decode", b"z \t!!!!#\r\n!!~>"))
        for raw, code in [(b"z~", "ASCII85EOD"), (b"z~ >", "ASCII85EOD"), (b"z", "ASCII85EOD"),
                          (b"!z~>", "ASCII85Digit"), (b"!~>", "ASCII85Tuple"), (b"uuuuu~>", "ASCII85Tuple"),
                          (b"!!!!!~>", "ASCII85Zero"), (b"z~>0", "FilterTrailingData")]:
            with self.subTest(data=raw):
                self.validate(encoded(b"ASCII85Decode", raw), code)

    def test_run_length_end_must_be_a_control_byte(self):
        self.validate(encoded(b"RunLengthDecode", b"\0\x80\x81\x80\x80"))
        for raw, code in [(b"\x00\x80", "RunLengthEOD"), (b"\x02\x80", "RunLengthData"),
                          (b"\xff", "RunLengthData"), (b"\x80x", "FilterTrailingData")]:
            with self.subTest(data=raw):
                self.validate(encoded(b"RunLengthDecode", raw), code)

    def test_lzw_code_structure_and_padding(self):
        valid = lzw([256, 65, 258, 256, 66, 257])
        self.validate(encoded(b"LZWDecode", valid))
        for raw, code in [(lzw([65, 257]), "LZWInitialClear"), (lzw([256, 65]), "LZWEOD"),
                          (lzw([256, 258, 257]), "LZWCode"), (valid + b"\x00", "FilterTrailingData"),
                          (valid[:-1] + bytes([valid[-1] | 1]), "LZWPadding")]:
            with self.subTest(data=raw):
                self.validate(encoded(b"LZWDecode", raw), code)

    def test_lzw_clear_and_code_width_boundaries(self):
        for early in (0, 1):
            params = b"/EarlyChange %d" % early
            full = [256] + [n % 254 for n in range(3839)]
            with self.subTest(early=early):
                self.validate(encoded(b"LZWDecode", lzw(full + [256, 65, 257], early), params))
                self.validate(encoded(b"LZWDecode", lzw(full + [65, 257], early), params), "LZWTableFull")

    def test_flate_complete_members_only(self):
        for samples in (b"", bytes(8192), bytes(range(256)) * 129):
            raw = zlib.compress(samples)
            with self.subTest(length=len(samples)):
                self.validate(encoded(b"FlateDecode", raw))
                self.validate(encoded(b"FlateDecode", raw[:-1]), "FlateData")
                self.validate(encoded(b"FlateDecode", raw[:-1] + bytes([raw[-1] ^ 1])), "FlateData")
                self.validate(encoded(b"FlateDecode", raw + b"\0"), "FilterTrailingData")

    def test_chained_unused_filters(self):
        def source(payload):
            body = base64.a85encode(payload) + b"~>"
            entries = b"/Filter [/ASCII85Decode /FlateDecode] /DecodeParms [null << /Predictor 12 /Columns 2 >>]"
            return checks.base(extra={5: core.stream(body, entries)})
        self.validate(source(zlib.compress(b"\x04\xff\0")))
        self.validate(source(zlib.compress(b"\x05\xff\0")), "PredictorTag")
        self.validate(source(zlib.compress(b"\x01\xff")), "PredictorRows")
        self.validate(source(zlib.compress(b"\x01\xff\0")[:-2]), "FlateData")

    def test_predictor_parameter_ranges_and_dependencies(self):
        for param, issue in [(b"/Predictor 7", "PredictorValue"), (b"/Predictor 2.5", "PredictorValue"),
                             (b"/Columns 4", "PredictorParameters"), (b"/EarlyChange 1", "EarlyChange"),
                             (b"/Predictor 2 /Columns 0", "PredictorColumns"),
                             (b"/Predictor 2 /Colors 1.5", "PredictorColors"),
                             (b"/Predictor 2 /BitsPerComponent 3", "PredictorBits")]:
            with self.subTest(param=param):
                self.validate(encoded(b"FlateDecode", zlib.compress(b"aa"), param), issue)
        self.validate(encoded(b"LZWDecode", lzw([256, 257]), b"/EarlyChange 2"), "EarlyChange")

    def test_predictor_tiff_rows_and_versions(self):
        self.validate(encoded(b"FlateDecode", zlib.compress(b"a"), b"/Predictor 2 /Columns 2"), "PredictorRows")
        sixteen = encoded(b"FlateDecode", zlib.compress(b"ab"), b"/Predictor 2 /BitsPerComponent 16")
        self.validate(sixteen.replace(b"1.7", b"1.4", 1), "PredictorBitsVersion")
        self.validate(sixteen.replace(b"1.7", b"1.5", 1))
        five = encoded(b"FlateDecode", zlib.compress(b"abcde"), b"/Predictor 2 /Colors 5")
        self.validate(five.replace(b"1.7", b"1.2", 1), "PredictorColors")
        self.validate(five.replace(b"1.7", b"1.3", 1))

    def test_predictor_resource_limits_are_not_syntax_errors(self):
        self.source.write_bytes(encoded(b"FlateDecode", zlib.compress(bytes(33)), b"/Predictor 2 /Colors 33"))
        proc = core.probe("validate", self.source, timeout=20)
        result = json.loads(proc.stdout)
        self.assertEqual((proc.returncode, result["Outcome"]), (3, "Incomplete"), result)
        self.assertEqual({i["Code"] for i in result["Issues"]}, {"ProcessingLimit"})

    def test_diagnostics_do_not_disable_tolerant_page_reads(self):
        for entries, payload, code in [(b"/ASCIIHexDecode", core.RED.hex().encode(), "ASCIIHexEOD"),
                                       (b"/ASCII85Decode", base64.a85encode(core.RED) + b"~", "ASCII85EOD"),
                                       (b"/RunLengthDecode", bytes([len(core.RED)-1]) + core.RED, "RunLengthEOD"),
                                       (b"/LZWDecode", lzw([256, *core.RED]), "LZWEOD")]:
            with self.subTest(filter=entries):
                source = checks.base(extra={4: core.stream(payload, b"/Filter " + entries)})
                issue = self.validate(source, code)[code]
                self.assertEqual((issue["Page"], issue["ObjectNumber"]), (1, 4))
                self.assertEqual(self.render(source), (255, 0, 0))

    def test_inline_abbreviations_and_marker_validation(self):
        source = b"BI /W 1 /H 1 /BPC 8 /CS /G /F /AHx ID ff> EI"
        self.validate(checks.base(source))
        self.validate(checks.base(source.replace(b"ff>", b"ff")), "ASCIIHexEOD")
