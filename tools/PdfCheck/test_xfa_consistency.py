"""Annex K controls with anonymous, local, static XML packets."""
import json
import unittest

import test_pdf as core
import test_xfa as xfa
from test_form_validation import form


def hybrid(modern, value=b"same", action=b"", binding=b"", name=b"entry", xml=None):
    if xml is None:
        xml = (xfa.BEGIN + b'<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/"><subform name="root"><field name="' + name + b'">' + binding +
               b'<event activity="click"><script>doNotExecute()</script></event></field></subform></template>' +
               xfa.DATA + b"<root><entry>same</entry></root>" + xfa.CLOSE + xfa.END)
    return form(
        b"/T (root[0]) /Kids [6 0 R]", {
            6: b"<< /T (entry[0]) /Parent 5 0 R /FT /Tx /V (" + value + b") /Kids [7 0 R] >>",
            7: b"<< /Subtype /Widget /Parent 6 0 R /Rect [0 0 0 0] /P 3 0 R " + action + b" >>",
            8: xfa.compressed(xml)
        }, defaults=b"/XFA 8 0 R /DA (/F0 9 Tf) ", annots=b"[7 0 R]", modern=modern)


class TestXfaConsistency(unittest.TestCase):
    setUp = core.TestImport.setUp

    def audit(self, source):
        self.source.write_bytes(source)
        result = core.probe("validate", self.source, timeout=30)
        report = json.loads(result.stdout)
        self.assertEqual(report["PagesExamined"], 1)
        self.assertFalse(report["Recovered"])
        for secret in (b"doNotExecute", b"private-field-value", b"entry[0]", b"secret.xml"):
            self.assertNotIn(secret, result.stdout)
        return {item["Code"]: item for item in report["Issues"] if item["Code"].startswith("xfa.")}

    def test_xfa_static_som_matches_and_mismatches(self):
        for modern, clause in [(False, "12.7.8"), (True, "K.2")]:
            self.assertEqual(self.audit(hybrid(modern)), {})
            issue = self.audit(hybrid(modern, value=b"private-field-value"))["xfa.fieldValue"]
            self.assertEqual((issue["Clause"], issue["ObjectNumber"]), (clause, 6))
            self.assertIn("xfa.missingField", self.audit(hybrid(modern, name=b"different")))
            self.assertEqual(self.audit(hybrid(modern,binding=b'<bind match="dataRef" ref="entry"/>')), {})
            issues = self.audit(hybrid(modern,binding=b'<bind match="dataRef" ref="entry.[run()]"/>'))
            self.assertEqual(issues["xfa.dynamicBinding"]["Severity"], "Limitation")

    def test_xfa_no_double_dispatch(self):
        for action in (b"/A << /S /Named /N /NextPage >>", b"/AA << /U << /S /Named /N /PrevPage >> >>"):
            issue = self.audit(hybrid(True, action=action))["xfa.widgetAction"]
            self.assertEqual((issue["Clause"], issue["ObjectNumber"]), ("K.2", 7))

    def test_xfa_invalid_resource_diagnostics(self):
        for xml in (b"<xdp>", b'<!DOCTYPE xdp SYSTEM "file:///secret.xml"><xdp/>'):
            self.assertIn("xfa.xml", self.audit(hybrid(True, xml=xml)))
