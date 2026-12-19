"""Catalog-controlled XFA rendering with a recording host and no script evaluator."""
import json
import os
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
from test_access_rights import encrypted
from test_associated import version2
from test_document import page
from test_xfa import form, compressed
from test_xfa_layout import xdp

ORIGINAL = b"BT /F 10 Tf 4 25 Td (Stored) Tj ET"
FONT = b"/Resources << /Font << /F << /Subtype /Type1 /BaseFont /Helvetica >> >> >> "
SCRIPT = b'<script contentType="application/x-javascript">never_execute()</script>'
CALCULATE = b"<calculate>" + SCRIPT + b"</calculate>"
INITIALIZE = b'<event activity="initialize">' + SCRIPT + b"</event>"
BASIC = b'<subform name="form" layout="tb"><field name="name" h="18pt">' + CALCULATE + INITIALIZE + b'</field></subform>'
VALUES = b"<form><name>A</name></form>"


def opening(modern=True, flag=b"true", template=BASIC, data=VALUES, config=None, widget=False, original=ORIGINAL):
    catalog = form(b"5 0 R", b"6 0 R" if widget else b"")
    if flag is not None:
        catalog = catalog.replace(b"/AcroForm", b"/NeedsRendering " + flag + b" /AcroForm")
    xml = xdp(template, data)
    if config is not None:
        settings = (b'<config xmlns="http://www.xfa.org/schema/xci/3.0/"><present><script>' +
                    config + b"</script></present></config>")
        xml = xml.replace(b"<template ", settings + b"<template ", 1)
    entries = {1: catalog, 3: page(FONT + (b"/Annots [6 0 R]" if widget else b"")), 5: compressed(xml)}
    if widget:
        entries[6] = b"<< /Subtype /Widget /Rect [5 50 90 75] /FT /Tx /T (town) /V (Paris) >>"
    return version2(entries, original) if modern else core.pdf(original, entries)


class TestXfaRegeneration(unittest.TestCase):
    setUp = core.TestImport.setUp

    def request(self, data, mode="record", password=None):
        self.source.write_bytes(data)
        env = os.environ.copy()
        if password is not None:
            env["FREESLATE_PDF_PASSWORD"] = password
        process = subprocess.run([*core.CHECK, "xfa-open", self.source, mode],
                                 capture_output=True, timeout=30, env=env)
        self.assertEqual(self.source.read_bytes(), data)
        self.assertNotIn(b"never_execute", process.stdout + process.stderr)
        self.assertNotIn(b"private-secret", process.stdout + process.stderr)
        self.assertEqual(process.returncode, 3 if mode == "cancel" else 0, process.stderr)
        if mode != "cancel":
            return json.loads(process.stdout)

    def test_xfa_rendering_flag_precedes_template_and_policy(self):
        for modern in (False, True):
            for flag in (None, b"false", b"null", b"7"):
                result = self.request(opening(modern, flag, original=b""))
                self.assertEqual(result["status"], "InvalidFlag" if flag == b"7" else "NotRequested")
                self.assertFalse(result["UsesXfaLayout"])
                self.assertIsNone(result["notice"])
                self.assertEqual(result["Calls"], [])

    def test_xfa_rendering_approval_and_independent_program_grants(self):
        for modern in (False, True):
            raw = opening(modern, widget=True)
            kept = self.request(raw, "decline")
            self.assertEqual(kept["status"], "Declined")
            self.assertTrue(kept["notice"]["HasAnnotations"] and kept["notice"]["HasContent"])
            self.assertIn("Stored", kept["pages"][0]["Text"])
            self.assertEqual(kept["Calls"], [])
            static = self.request(raw, "render")
            self.assertEqual((static["status"], static["pages"][0]["Text"], static["Calls"]),
                             ("Rendered", "A", []))
            result = self.request(raw)
            self.assertTrue(result["UsesXfaLayout"])
            self.assertEqual(result["pages"][0]["Text"], "A-calc-init")
            self.assertEqual([x["Activity"] for x in result["Calls"]], ["calculate", "initialize"])
            self.assertEqual(result["Received"], 2)

    def test_xfa_rendering_per_occurrence_break_visibility_and_box_size(self):
        template = (b'<subform name="form" layout="tb"><pageSet><pageArea>'
                    b'<medium short="160pt" long="220pt"/><contentArea w="150pt" h="200pt"/>'
                    b'</pageArea></pageSet><field name="hide" h="12pt">' + INITIALIZE +
                    b'</field><subform name="row" layout="tb"><occur min="1" max="-1"/>'
                    b'<breakBefore targetType="pageArea" startNew="1">' + SCRIPT +
                    b'</breakBefore><field name="name" h="18pt">' + INITIALIZE + b'</field></subform></subform>')
        data = b"<form><hide>hidden</hide><row><name>Alpha</name></row><row><name>Beta</name></row></form>"
        for modern in (False, True):
            raw = opening(modern, template=template, data=data)
            passive = self.request(raw, "render")
            self.assertEqual(passive["PageCount"], 1)
            self.assertIn("hidden", passive["pages"][0]["Text"])
            result = self.request(raw)
            self.assertEqual([(p["width"], p["height"], p["Text"]) for p in result["pages"]],
                             [(160, 220, "Alpha-init"), (160, 220, "Beta-init")])
            self.assertEqual([(c["Activity"], c["Instance"]) for c in result["Calls"][-2:]],
                             [("breakBefore", 0), ("breakBefore", 1)])

    def test_xfa_rendering_denial_bad_result_validation_and_cancellation(self):
        raw = opening()
        for policy, status in (("refuse-script", "ScriptDeclined"), ("invalid", "InvalidLayout")):
            result = self.request(raw, policy)
            self.assertEqual(result["status"], status)
            self.assertFalse(result["UsesXfaLayout"])
            self.assertEqual(result["pages"][0]["Text"], "Stored")
            self.assertEqual(result["Received"], 1 if policy == "refuse-script" else 2)
        self.request(raw, "cancel")
        # A missing PDF field value must stay empty, even when a deferred
        # widget lookup can find a matching XFA dataset entry after rollback.
        for mode, flag in [("record", b"false"), ("decline", b"true"),
                           ("refuse-script", b"true"), ("invalid", b"true")]:
            original = b"/T (town) /V (Paris)"
            widget = opening(widget=True, flag=flag).replace(original, b"/T (name)".ljust(len(original)))
            result = self.request(widget, mode)
            self.assertEqual(result["pages"][0]["Annotations"][0]["Value"], "")
        failed = BASIC.replace(INITIALIZE, b'<validate scriptTest="error">' + SCRIPT + b"</validate>" + INITIALIZE)
        rejected = self.request(opening(template=failed), "reject")
        self.assertEqual(rejected["status"], "InvalidLayout")
        self.assertEqual([notice["Activity"] for notice in rejected["Calls"]], ["calculate", "validate"])
        self.assertEqual(rejected["pages"][0]["Text"], "Stored")

    def test_xfa_rendering_excludes_secrets_scripts_and_server_requests(self):
        template = (b'<subform name="form" layout="tb"><field name="name" h="18pt">' +
                    CALCULATE.replace(b"<script ", b'<script runAt="server" ') + INITIALIZE +
                    b'</field><field name="secret" h="18pt"><ui><passwordEdit/></ui>' +
                    INITIALIZE + b'</field></subform>')
        data = b"<form><name>A</name><secret>private-secret</secret></form>"
        for setting, text, count in [(b"<runScripts>none</runScripts>", "A", 0),
                                     (b"<runScripts>client</runScripts>", "A-init", 1),
                                     (b"<exclude>initialize</exclude>", "A-calc", 1)]:
            result = self.request(opening(template=template, data=data, config=setting))
            self.assertEqual(result["status"], "Rendered")
            self.assertEqual(result["Received"], count)
            self.assertEqual(result["pages"][0]["Text"], text)
            self.assertTrue(all("secret" not in event["Path"] for event in result["Calls"]))

    def test_xfa_rendering_aliases_share_validated_results(self):
        draw = b'<draw name="copy" h="18pt"><bind match="dataRef" ref="$record.name"/></draw>'
        alias = BASIC.replace(b"</subform>", draw + b"</subform>")
        good = self.request(opening(template=alias))
        self.assertEqual(good["status"], "Rendered")
        self.assertEqual(good["pages"][0]["Text"].split(), ["A-calc-init", "A-calc-init"])
        for template in [alias.replace(b"</draw>", b'<value><integer>1</integer></value></draw>'),
                         BASIC.replace(CALCULATE, b'<ui><numericEdit/></ui>' + CALCULATE)]:
            bad = self.request(opening(template=template, data=b"<form><name>1</name></form>"))
            self.assertEqual((bad["status"], bad["Received"], bad["pages"][0]["Text"]),
                             ("InvalidLayout", 1, "Stored"))

    def test_xfa_rendering_script_size_and_configuration_limits(self):
        oversized = BASIC.replace(b"never_execute()", b"x" * 32769)
        for arguments, received in [({"template": oversized}, 1),
                                    ({"config": 2 * b"<runScripts>both</runScripts>"}, 0),
                                    ({"template": BASIC.replace(b"<script ", b'<script usehref="remote" ')}, 0),
                                    ({"template": BASIC[:-3]}, 0)]:
            result = self.request(opening(**arguments))
            self.assertEqual((result["status"], result["Received"], result["pages"][0]["Text"]),
                             ("InvalidLayout", received, "Stored"))

    def test_xfa_rendering_script_delivery_requires_copy_permission(self):
        raw = encrypted(mu.PDF_ENCRYPT_AES_256, mu.PDF_PERM_PRINT, opening())
        refused = self.request(raw, password="reader")
        self.assertEqual((refused["status"], refused["Calls"], refused["pages"]), ("Restricted", [], []))
        accepted = self.request(raw, password="owner")
        self.assertEqual(accepted["pages"][0]["Text"], "A-calc-init")
