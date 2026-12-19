"""Edition-aware widget selection and isolated AcroForm events."""
import json
import unittest

import test_pdf as core
import test_document as basic
import test_more as more


def script(program,following=b""):
    return b"<< /S /JavaScript /JS <"+program.encode().hex().encode()+b"> "+following+b" >>"


def field(name,value,opts=b"",**events):
    aa = b" ".join(b"/"+k.encode()+b" "+(v if isinstance(v,bytes) else script(v)) for k,v in events.items())
    return b"<< /FT /Tx /T ("+name.encode()+b") /V ("+value.encode()+b") "+opts+b" /AA << "+aa+b" >> >>"


def forms(fields,order=b"",widgets=b"",other=None,modern=False):
    refs = b" ".join(b"%d 0 R"%n for n in range(5,5+len(fields)))
    raw = core.pdf(b"",{
        1: basic.catalog(b"/AcroForm << /Fields ["+refs+b"] /CO ["+order+b"] /DA (/Helv 12 Tf 0 g) >>"),
        3: basic.page(b"/Annots ["+widgets+b"]"),
        **dict(enumerate(fields,5)),**(other or {})})
    return raw.replace(b"%PDF-1.7",b"%PDF-2.0") if modern else raw


NUMBER = 'AFNumber_Keystroke(2, 0, 0, 0, "", true);'


def invoice(modern=False,last="SUM",max_length=100):
    return forms([
        field("qty","2",b"/Subtype /Widget /Rect [0 60 120 90]",K=NUMBER,
              V='AFRange_Validate(true,1,true,500)',F='AFNumber_Format(0,0,0,0," units",false)'),
        field("price","20"),
        field("charge","10",b"/Ff 1 /Subtype /Widget /Rect [0 30 120 60]",
              C='AFSimple_Calculate("PRD", new Array ("qty","price"));', F='AFNumber_Format(2,0,0,0,"$",true)'),
        field("total","13",b"/Ff 1 /Subtype /Widget /Rect [0 0 120 30] /MaxLen %d"%max_length,
              C='AFSimple_Calculate("'+last+'", ["charge","tax"]);', F='AFNumber_Format(2,2,0,0," EUR",false)'),
        field("tax","3")],b"7 0 R 8 0 R",b"5 0 R 7 0 R 8 0 R",modern=modern)


def choice(value=b"/V (East) /I [0]",flags=131072,modern=False):
    data=b"<< /FT /Ch /T (area) /Ff %d /Subtype /Widget /Rect [0 0 120 90] "%flags
    return forms([data+b"/Opt [[(A)(West)] [(A)(East)] [(C)(North)]] "+value+b" >>"],widgets=b"5 0 R",modern=modern)


class TestFieldEvents(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = basic.TestDocument.inspect
    custom = more.TestMore.custom

    def edits(self, data, *steps):
        result = self.inspect(data,*steps)
        self.assertEqual(self.source.read_bytes(),data)
        self.assertNotIn("PRIVATE",str(result.get("FormResults")))
        return ({f["Name"]:f for f in result["Fields"]},result["FormResults"])

    def test_choice_indices_disambiguate_only_matching_values(self):
        for modern in [False,True]:
            for value,index in [(b"/V (East) /I [0]",1),(b"/V (A) /I [1]",1),
                                (b"/V (C) /I [1]",2),(b"/V (West) /I [2]",0)]:
                fields,_ = self.edits(choice(value,modern=modern))
                self.assertEqual(fields["area"]["SelectedIndices"],[index])
                self.assertEqual(fields["area"]["Values"],["C" if index == 2 else "A"])

    def test_choice_selection_by_position_and_duplicates(self):
        data = choice(flags=2097152,modern=True)
        for option in ["--edit-selection","--select"]:
            fields,_ = self.edits(data,option,"area","2,1,0")
            self.assertEqual(fields["area"]["Values"],["A","A","C"])
            self.assertEqual(fields["area"]["SelectedIndices"],[0,1,2])
        for sel in ["1,1","3","-1"]:
            self.custom(data,"--select","area",sel,error="selection")

    def test_radio_duplicate_exports_respect_widget_state(self):
        fields = [b"<< /FT /Btn /Ff 32768 /T (pick) /Opt [(Same)(Same)] /V /0 /Kids [6 0 R 7 0 R] >>"]
        kids = {6:b"<< /Parent 5 0 R /Subtype /Widget /AS /0 /Rect [2 2 45 45] >>",
                7:b"<< /Parent 5 0 R /Subtype /Widget /AS /Off /Rect [47 2 90 45] >>"}
        data = forms(fields,widgets=b"6 0 R 7 0 R",other=kids)
        for args in [["--select","pick","1"],["--input","Activate","1","1"]]:
            f,_ = self.edits(data,*args)
            self.assertEqual(f["pick"]["SelectedIndices"],[1])
            self.assertEqual(f["pick"]["Values"],["Same"])

    def test_atomic_edit_calculation_order_and_display_only_format(self):
        for modern in [False,True]:
            f,[r] = self.edits(invoice(modern),"--edit","qty","100")
            self.assertTrue(r["Accepted"])
            self.assertEqual(r["Changed"],["qty","charge","total"])
            self.assertEqual([x["Trigger"] for x in r["Applied"]],list("KVCCFFF"))
            self.assertFalse(r["Blocked"])
            for key,raw,display in [("qty","100","100 units"),("charge","2000","$2,000.00"),("total","2003","2.003,00 EUR")]:
                self.assertEqual(f[key]["Values"],[raw])
                self.assertEqual(f[key]["FormattedValue"],display)
            self.custom(invoice(modern),"--set","charge","99",error="read-only")

    def test_preview_keystroke_and_validate_reject_without_side_effects(self):
        data = invoice()
        f,[p,k,v] = self.edits(data,"--preview-edit","qty","-","--edit","qty","abc","--edit","qty","0")
        self.assertTrue(p["Accepted"])
        self.assertFalse(p["Applied"][0]["WillCommit"])
        self.assertFalse(k["Accepted"] or v["Accepted"])
        self.assertEqual([x["Trigger"] for x in v["Applied"]],["K","V"])
        self.assertEqual([f[name]["Values"] for name in ("qty","charge","total")],[["2"],["10"],["13"]])

    def test_calculations_cannot_read_passwords(self):
        data = forms([field("x","1"),field("secret","9742",b"/Ff 8192",K=NUMBER),
                      field("sum","0",C='AFSimple_Calculate("SUM","x,secret")')],b"7 0 R")
        f,[first,second] = self.edits(data,"--edit","secret","7591","--edit","x","10")
        self.assertEqual(first["Proposed"],[])
        self.assertNotIn("7591",json.dumps([f,first,second]))
        self.assertEqual(f["secret"]["Values"],[])
        self.assertEqual(f["sum"]["Values"],["10"])

    def test_rejected_late_calculation_restores_earlier_values(self):
        data = forms([field("x","2"),field("twice","4",C='AFSimple_Calculate("SUM",["x","x"])'),
                      field("large","8",C='AFSimple_Calculate("PRD",["twice","twice","twice"])')],b"6 0 R 7 0 R")
        f,[r] = self.edits(data,"--edit","x","10000000000")
        self.assertFalse(r["Accepted"])
        self.assertEqual(r["Changed"],[])
        self.assertEqual([f[k]["Values"] for k in ("x","twice","large")],[["2"],["4"],["8"]])

    def test_no_general_code_execution_or_descendant_after_denial(self):
        for action in ['AFNumber_Format(2,0,0,0,"$",true); alert("PRIVATE")',
                       'AFNumber_Format(2, 0, 0, 0, this.path, true)', 'while(true){}']:
            data = forms([field("x","test",F=script(action,b"/Next "+script('AFPercent_Format(2,1)')))])
            f,[r] = self.edits(data,"--edit","x","2")
            self.assertTrue(r["Accepted"])
            self.assertFalse(r["Applied"])
            self.assertEqual(len(r["Blocked"]),1)
            self.assertIsNone(f["x"]["FormattedValue"])

    def test_number_percent_time_and_postal_code(self):
        data = forms([field("x","",K=NUMBER,F='AFNumber_Format(2,0,3,0,"$",true)'),
                      field("p","",K="AFPercent_Keystroke(2,1)",F="AFPercent_Format(1,1)"),
                      field("t","",K="AFTime_Keystroke(0)",F="AFTime_Format(0)"),
                      field("zip","",K="AFSpecial_Keystroke(1)",F="AFSpecial_Format(1)"),
                      field("day","",K='AFDate_KeystrokeEx("dd.mm.yyyy")',F='AFDate_FormatEx("dd.mm.yyyy")')])
        f,events = self.edits(data,"--edit","x","-2000","--edit","p","0.125","--edit","t","14:57",
                              "--edit","zip","123459876","--edit","day","29.02.2024","--edit","day","29.02.2023")
        self.assertEqual([f[key]["FormattedValue"] for key in ["x","p","t","zip","day"]],
                         ["($2,000.00)","12.5%","14:57","12345-9876","29.02.2024"])
        self.assertFalse(events[-1]["Accepted"])

    def test_aggregate_operations_and_field_order(self):
        for op,expected in [("MIN","3"),("MAX","200"),("PRD","600"),("AVG","101.5")]:
            fields,_ = self.edits(invoice(last=op),"--edit","qty","10")
            self.assertEqual(fields["total"]["Values"],[expected])
