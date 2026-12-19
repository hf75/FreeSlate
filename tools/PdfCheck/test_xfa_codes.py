"""XFA barcode rendering and error-handling tests."""
from xml.sax.saxutils import escape
import unittest

import test_pdf as core
from test_xfa_layout import dynamic


def label(kind,word,options="",modern=False):
    template=f'''<subform>
      <pageSet><pageArea><medium short="330pt" long="330pt"/><contentArea w="330pt" h="330pt"/></pageArea></pageSet>
      <field name="key" x="30pt" y="30pt" w="270pt" h="270pt">
        <ui><barcode type="{kind}" textLocation="none" {options}/></ui><para hAlign="center" vAlign="middle"/>
      </field></subform>'''.encode()
    xml=("<form><key>"+escape(word)+"</key></form>").encode()
    pdf=dynamic(template,xml)
    return pdf.replace(b"%PDF-1.7",b"%PDF-2.0") if modern else pdf


BAD="Skipped unsupported or invalid XFA barcode"


class TestXfaCodes(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render

    def symbol(self,kind,value,options="",modern=False):
        self.render(label(kind,value,options,modern))
        self.assertNotIn(BAD,self.info["Warnings"])
        self.assertGreater(self.rgb.convert("L").histogram()[0],20)
        self.assertEqual(value,self.page["Annotations"][0]["Value"])

    def rejects(self,kind,value,options=""):
        self.render(label(kind,value,options))
        self.assertIn(BAD,self.info["Warnings"])
        self.assertEqual(self.rgb.convert("L").getextrema(),(255,255))

    def test_xfa_qr_size_encoding_and_orientation(self):
        self.symbol("qRCode","München 東京",'charEncoding="UTF-8" dataRowCount="33" dataColumnCount="33"'
                    ' moduleWidth="6pt" errorCorrectionLevel="H"',True)
        for x,y in [(66,66),(222,66),(66,222)]:
            pattern=["".join("1" if self.rgb.getpixel((x+3+6*u,y+3+6*v))[0]<128 else "0" for u in range(7)) for v in range(7)]
            self.assertEqual(pattern,["1111111","1000001","1011101","1011101","1011101","1000001","1111111"])

    def test_xfa_matrix_payload_preparation(self):
        for kind in ("dataMatrix","Aztec","PDF417","QRCode"):
            with self.subTest(kind=kind):
                self.symbol(kind,"Notiz ÄÖÜ|"*300,'dataPrep="flateCompress" charEncoding="ISO-8859-1"')
                self.rejects(kind,"東京",'charEncoding="US-ASCII"')

    def test_xfa_fixed_grid_limits(self):
        for kind,params in [("QRCode",'dataRowCount="40" dataColumnCount="40"'),("Aztec",'dataColumnCount="15"'),
                            ("PDF417",'dataRowCount="90" dataColumnCount="30"'),("DataMatrix",'dataRowCount="0" dataColumnCount="1"'),
                            ("QRCode",'errorCorrectionLevel="UNKNOWN"'),("PDF417",'rowColumnRatio="2:0"'),
                            ("QRCode",'charEncoding="not-an-encoding"'),("Aztec",'errorCorrectionLevel="990"'),
                            ("DataMatrix",'dataPrep="other"')]:
            with self.subTest(kind=kind,params=params): self.rejects(kind,"Invalid",params)

    def test_xfa_macro_segments(self):
        self.symbol("PDF417Macro","0123456789"*145,'errorCorrectionLevel="2"')
        # More than one physical symbol, with a white separator between them.
        occupied=[any(self.rgb.getpixel((x,y))[0]<128 for x in range(330)) for y in range(330)]
        self.assertEqual(sum(v and not u for u,v in zip(occupied,occupied[1:])),3)
        self.rejects("PDF417Macro","x"*8193)

    def test_xfa_retail_extensions(self):
        for kind,data in [("upcE","123456"),("ean8add5","9638507+81234"),("ean13add2","400638133393+17"),
                          ("upcAadd5","01234567890500005"),("upcean2","05"),("upcean5","12345")]:
            with self.subTest(kind=kind): self.symbol(kind,data)
        for kind,data in [("upcE","01234560"),("upcE","2345678"),("upcE","120003"),("ean13add2","4006381333930+88"),
                          ("upcean2","4006381333931"),("ean8add5","9638507+54")]:
            with self.subTest(kind=kind,data=data): self.rejects(kind,data)

    def test_xfa_industrial_symbols(self):
        for kind,data,opts in [
                ("codabar","12838",'startChar="B" endChar="D"'),("code93","ABC-93",""),("code11","123-45",""),
                ("code3Of9extended","Hello?$%",""),("code2of5industrial","12345",""),("code2Of5Matrix","0123",""),
                ("code2of5standard","123",'checksum="1mod10"'),("logmars","M45",""),("telepen","a C",""),
                ("msi","1234567",'checksum="1mod10_1mod11"'),("plessey","FF045C",""),
                ("ucc128","(01)09506000134352",""),("ucc128sscc","00123456789012345","")]:
            with self.subTest(kind=kind): self.symbol(kind,data,opts,True)
        for kind,data in [("ucc128sscc","001234567890123456789"),("msi","a"),("plessey","CZ"),
                          ("code11","0A"),("code49","A"*50),("code3of9extended","Φ")]:
            with self.subTest(kind=kind): self.rejects(kind,data)

    def test_xfa_postal_codes(self):
        for kind,data in [("postus5zip","12345"),("postusstandard","12345-1234"),("postusdpbc","12345678901"),
                          ("postusimb","01234567094987654321-01234567891"),("postukrm4scc","SN34RD1A"),
                          ("postauscust3","12345678YZ09ehjkpy"),("postauscust2","12345678abc #"),
                          ("postausreplypaid","12345678"),("postausstandard","01234567"),("fim","A")]:
            with self.subTest(kind=kind): self.symbol(kind,data)
        for kind,value in [("postus5zip","123456"),("postusimb","99999999999999999999"),
                           ("postauscust2","12345678a0012@"),("postausstandard","1234567A"),("fim","E")]:
            with self.subTest(kind=kind): self.rejects(kind,value)

    def test_xfa_stack_and_databar_products(self):
        self.symbol("code49","ABC0123456789")
        for kind in ("rss14","rss14Stacked","rss14StackedOmni","rss14Truncated","rss14Limited"):
            with self.subTest(kind=kind):
                self.symbol(kind,"11234567890125")
                self.rejects(kind,"11234567890126")
        self.rejects("rss14Limited","2000000000000")

    def test_xfa_expanded_gs1(self):
        for value in ("[01]91123456789014[3102]000132[17]271001","(01)09506000134352(10)xyz(21)2345",
                      "[01]91123456789014[3932]978900","[10]abXY02"):
            with self.subTest(value=value): self.symbol("rss14Expanded",value)
        for bad in ["[01]09506000134351","[00]01","[ABC]01","[17]20261201","[21]invalid😊"]:
            with self.subTest(bad=bad): self.rejects("rss14Expanded",bad)

    def test_xfa_maxicode_carriers(self):
        for name,value in [("standardSymbol","SHIPMENT"),("secureSymbol","High integrity 2026"),
                           ("usCarrier","94105␝840␝001␝BOX-A99"),("internationalCarrier","SW1A1A␝826␝001␝BOX-B")]:
            with self.subTest(name=name): self.symbol("upsMaxicode",value,f'upsMode="{name}"')
        self.symbol("maxicode","123456789012345678")
        self.rejects("upsMaxicode","WRONG",'upsMode="usCarrier"')
        self.rejects("upsMaxicode","A"*78,'upsMode="secureSymbol"')
        self.rejects("maxicode","A"*94)


if __name__=="__main__":
    unittest.main()
