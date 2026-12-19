"""Static XDP grammar and data description checks. No external files or actions."""

import json
import unittest

import test_pdf as core
import test_validation as checks
from test_xfa import form, compressed, BEGIN, END, DATA, CLOSE

TEMPLATE=b'<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/">'
CONFIG=b'<config xmlns="http://www.xfa.org/schema/xci/3.1/">'
LOCALE=b'<localeSet xmlns="http://www.xfa.org/schema/xfa-locale-set/2.7/">'
CONNECTION=b'<connectionSet xmlns="http://www.xfa.org/schema/xfa-connection-set/2.8/">'
SOURCE=b'<sourceSet xmlns="http://www.xfa.org/schema/xfa-source-set/2.8/">'
DESCRIPTION=b'<dd:dataDescription xmlns:dd="http://ns.adobe.com/data-description/" name="root">'
SIGNATURE=b'<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>'
PDF=b'<pdf xmlns="http://ns.adobe.com/xdp/pdf/">'
UNTRUSTED=b"private-marker"


def template(content):
    return TEMPLATE+content+b'</template>'


def pdf(xml,modern=False):
    return checks.base(extra={1:form(b"5 0 R"),5:compressed(xml)},v20=modern)


def packets(data,modern=False):
    extra={}
    entries=[]
    for i,(name,body) in enumerate(data,5):
        entries.append(b"("+name+b") %d 0 R"%i)
        extra[i]=compressed(body)
    return checks.base(extra={1:form(b"["+b" ".join(entries)+b"]"),**extra},v20=modern)


def dataset(schema,rows,names=b"",other=b""):
    return (b"<xfa:datasets "+names+b">"+DESCRIPTION+schema+b"</dd:dataDescription>"+
            other+b"<xfa:data>"+rows+b"</xfa:data></xfa:datasets>")


class TestXfaSchema(unittest.TestCase):
    setUp=core.TestImport.setUp

    def audit(self,source,*expect,limits=()):
        self.source.write_bytes(source)
        result=core.probe("validate", self.source, timeout=30)
        self.assertIn(result.returncode,(0,1,3),result.stderr)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertNotIn(UNTRUSTED,result.stdout+result.stderr)
        r=json.loads(result.stdout)
        self.assertEqual(r["PagesExamined"],1)
        self.assertFalse(r["Recovered"])
        self.assertEqual(r["OmittedIssues"],0)
        self.report=r
        self.counts=r["Xfa"]
        issues={x["Code"][4:]:x for x in r["Issues"] if x["Code"].startswith("xfa.")}
        self.assertEqual({k for k,x in issues.items() if x["Severity"]=="Error"},set(expect),issues)
        self.assertEqual({k for k,x in issues.items() if x["Severity"]=="Limitation"},set(limits),issues)
        for issue in issues.values():
            self.assertEqual(issue["Clause"],"K.2" if source.startswith(b"%PDF-2.0") else "12.7.8")
        return issues

    def xml(self,contents,*expected,**options):
        return self.audit(pdf(BEGIN+contents+END),*expected,**options)

    def test_xdp_wrappers_and_namespace(self):
        for modern in (False,True):
            self.audit(pdf(BEGIN+template(b"")+END,modern))
            self.assertEqual(self.counts["GrammarElements"],1)
            self.audit(pdf(b'<xdp/>',modern),"xdp")
            self.audit(pdf(BEGIN+b'<template xmlns="urn:bad"/>'+END,modern),"packetNamespace")
            self.audit(pdf(BEGIN+template(b"")*2+END,modern),"duplicate")
            self.audit(pdf(BEGIN+b'bad'+END,modern),"xdpText")
            self.audit(pdf(BEGIN.replace(b"<xdp:xdp",b'<xdp:xdp timeStamp="not-a-date"')+END,modern),"timestamp")
            self.audit(pdf(BEGIN.replace(b"<xdp:xdp",b'<xdp:xdp timeStamp="2025-11-06T10:20:30+01:00"')+END,modern))
            self.audit(pdf(BEGIN+template(b'').replace(b"/3.3/",b"/4.0/")+END,modern),limits={"newVersion"})

    def test_array_boundaries_and_labels(self):
        for modern in (False,True):
            front=(b"xdp:xdp",BEGIN)
            back=(b"/xdp:xdp",END)
            data=(b"datasets",DATA+b'<item><![CDATA[</xdp:xdp>]]></item>'+CLOSE)
            temp=(b"template",template(b""))
            self.audit(packets([front,temp,data,back],modern))
            self.assertEqual(self.counts["DataElements"],1)
            self.audit(packets([(b"preamble",BEGIN),temp,data,(b"postamble",END)],modern))
            self.audit(packets([temp],modern),"wrappers")
            self.audit(packets([temp,data],modern),"wrappers","xml")
            issue=self.audit(packets([front,(b"config",temp[1]),data,back],modern),"packetName")
            self.assertEqual(issue["packetName"]["ObjectNumber"],6)
            self.audit(packets([front,(b"template",temp[1]+data[1]),back],modern),"packetBoundary","packetName")
            self.audit(packets([front,(b"template",TEMPLATE),(b"template",b"</template>"),back],modern),
                       "packetBoundary")
            self.audit(packets([front,(b"template",b"<temp"),(b"template",temp[1][5:]),back],modern),
                       "packetBoundary")

    def test_packet_encoding_and_xml_safety(self):
        for encoding,bom in [("utf-16-le",b"\xff\xfe"),("utf-16-be",b"\xfe\xff")]:
            def part(data):return data.decode("utf8").encode(encoding)
            self.audit(packets([(b"xdp:xdp",bom+part(BEGIN)),(b"template",part(template(b""))),
                                (b"/xdp:xdp",part(END))]))
        self.audit(pdf(b'<!DOCTYPE xdp SYSTEM "file:///private-marker">'+BEGIN+END),"xml")
        issue=self.audit(pdf(BEGIN+b'<unbound:invalid/>'+END),"xml")
        self.assertEqual(issue["xml"]["ObjectNumber"],5)
        self.audit(pdf(BEGIN+b'<x>'*70+b'</x>'*70+END),limits={"xmlLimit"})
        self.assertFalse(self.report["Completed"])

    def test_template_exclusive_and_maximum_children(self):
        good=b'<subform><draw><value><text>Visual</text></value><ui><textEdit/></ui></draw></subform>'
        self.xml(template(good))
        self.assertEqual(self.counts["GrammarElements"],7)
        self.xml(template(good.replace(b"<textEdit/>",b"<textEdit/><button/>")),"choice")
        self.xml(template(good.replace(b"</text>",b"</text><boolean>1</boolean>")),"choice")
        self.xml(template(b'<subform><border>'+4*b"<edge/>"+b'</border></subform>'))
        self.xml(template(b'<subform><border>'+5*b"<edge/>"+b'</border></subform>'),"cardinality")
        self.xml(template(b'<subform>unexpected</subform>'),"characters")
        self.xml(template(b'<subform><monthNames/></subform>'),"child")
        self.xml(template(b'<subform><event><script/><submit/></event></subform>'),"choice")

    def test_attributes_binding_and_external_prototype(self):
        self.xml(template(b'<subform layout="tb" h="20mm" w="8.5in" x="-4pt"><draw rotate="90"/></subform>'))
        self.assertEqual(self.counts["GrammarAttributes"],5)
        for attr in [b'layout="bad"',b'w="twenty"',b'h="123foo"',b'colSpan="2.5"',b'allowMacro="no"']:
            self.xml(template(b'<subform '+attr+b'/>'),"attributeValue")
        self.xml(template(b'<subform private-marker="hidden"/>'),"attribute")
        self.xml(template(b'<subform id="private-marker"><draw id="private-marker"/></subform>'),"identifier")
        self.xml(template(b'<subform><draw rotate="15"/></subform>'),"rotation")
        self.xml(template(b'<subform colSpan="0"/>'),"columns")
        self.xml(template(b'<subform><bind match="dataRef"/></subform>'),"binding")
        self.xml(template(b'<subform usehref="file:///private-marker#id"/>'),limits={"external"})
        self.assertEqual(self.counts["ExternalReferences"],1)

    def test_occur_initial_and_digit_limits(self):
        self.xml(template(b'<subform><occur min="0" max="-1" initial="2"/></subform>'))
        for attr in [b'min="-1"',b'min="2" max="1"',b'min="1" initial="0"',b'max="-3"']:
            self.xml(template(b'<subform><occur '+attr+b'/></subform>'),"occurrences")
        def value(s):
            return template(b'<subform><draw><value>'+s+b'</value></draw></subform>')
        self.xml(value(b'<decimal fracDigits="-1" leadDigits="2">-12.3456</decimal>'))
        self.xml(value(b'<decimal>12.345</decimal>'),"digits")
        self.xml(value(b'<decimal leadDigits="2">123</decimal>'),"digits")
        self.xml(value(b'<text maxChars="1">\xf0\x9f\x8c\x8d</text>'))
        self.xml(value(b'<text maxChars="1">ab</text>'),"textLength")
        self.xml(value(b'<image>invalid!</image>'),"imageData")
        for good,bad in [(b"<boolean>0</boolean>", b"<boolean>2</boolean>"),
                         (b"<date>2024-02-29</date>", b"<date>2023-02-29</date>"),
                         (b"<time>23:59:58Z</time>", b"<time>25:59:58Z</time>"),
                         (b"<integer>-2</integer>", b"<integer>2.5</integer>"),
                         (b"<float>1.5e3</float>", b"<float>NaN</float>")]:
            self.xml(value(good))
            self.xml(value(bad),"scalar")

    def test_xci_configuration_and_script_boundaries(self):
        def config(body):
            return CONFIG+b'<acrobat>'+body+b'</acrobat></config>'
        good=b'<acrobat7><dynamicRender>required</dynamicRender></acrobat7>'
        self.xml(config(good+b'<validate>preSubmit prePrint preSave</validate>'))
        self.xml(config(good*2),"cardinality")
        self.xml(config(good.replace(b"required",b"always")),"configuration")
        self.xml(config(b'<validate>preSubmit wrong</validate>'),"configuration")
        self.xml(config(b'<validateApprovalSignatures>docReady postSign</validateApprovalSignatures>'))
        self.xml(CONFIG+b'<agent name="local"><common><data><transform><whitespace>trim</whitespace>'
                 b'</transform></data></common><private/></agent></config>',limits={"customConfiguration"})
        self.xml(CONFIG+b'<agent/></config>',limits={"agent"})
        self.xml(template(b'<subform><event><script>private-marker();</script></event></subform>'))
        self.assertEqual(self.counts["InactiveScripts"],1)
        self.assertFalse(self.report["Completed"])

    def test_locale_connection_and_source(self):
        def weekdays(n):
            return (LOCALE+b'<locale name="fr_FR"><calendarSymbols><dayNames>'+b'<day>Dim</day>'*n+
                    b'</dayNames></calendarSymbols></locale></localeSet>')
        self.xml(weekdays(7))
        self.xml(weekdays(8),"cardinality")
        self.xml(CONNECTION+b'<xmlConnection name="input"><uri>file:///private-marker</uri>'
                 b'</xmlConnection></connectionSet>',limits={"external"})
        self.xml(CONNECTION+b'<sql/></connectionSet>',"child")
        self.xml(SOURCE+b'<source name="sample"><connect><connectString>private-marker</connectString>'
                 b'</connect></source></sourceSet>',limits={"external"})
        self.xml(SOURCE+b'<source><connect/><connect/></source></sourceSet>',"cardinality")

    def test_private_packets_and_inactive_payloads(self):
        self.xml(b'<private xmlns="urn:custom"><anything/></private>'*2,limits={"custom"})
        self.assertEqual(self.counts["CustomPackets"],2)
        self.xml(PDF+b'<document><chunk>JVBERi0xLjc=</chunk></document></pdf>',limits={"embeddedPdf"})
        self.xml(PDF+b'<document><chunk>JVBERi0=</chunk><chunk>AAAA</chunk></document></pdf>',"pdfChunk")
        self.xml(PDF+b'<document><chunk>abcd</chunk></document></pdf>',"pdfChunk")
        self.xml(PDF[:-1]+b' href="file:///private-marker"/>',limits={"external"})
        self.xml(b'<xfa:datasets>'+SIGNATURE+b'</xfa:datasets>',"xmlSignature",limits={"xmlTrust"})
        xslt=b'<xsl:stylesheet xmlns:xsl="http://www.w3.org/1999/XSL/Transform" version="1.0"/>'
        self.xml(xslt*2,limits={"inactiveTransform"})
        self.xml(xslt.replace(b' version="1.0"',b''),"stylesheet",limits={"inactiveTransform"})

    def test_dataset_containers_and_type_hints(self):
        self.xml(DATA+b'<root><value xfa:dataNode="dataValue"/><group xfa:dataNode="dataGroup"/></root>'+CLOSE)
        self.assertEqual(self.counts["DataElements"],3)
        self.xml(DATA+b'<root xfa:dataNode="private-marker"/>'+CLOSE,"dataNode")
        self.xml(DATA+b'<root xmlns:i="http://www.w3.org/2001/XMLSchema-instance" i:nil="sometimes"/>'+CLOSE,"nil")
        self.xml(DATA+b'private-marker'+CLOSE,"dataText")
        self.xml(b'<xfa:datasets><xfa:data/><xfa:data/></xfa:datasets>',"dataRepeat")
        self.xml(b'<xfa:datasets><data/></xfa:datasets>',"dataPacket")

    def test_description_names_attributes_and_bounds(self):
        shape=b'<root id="" dd:reqAttrs="id"><id/></root>'
        self.xml(dataset(shape,b'<root id=""><id/></root>'))
        self.xml(dataset(shape,b'<root><id/></root>'),"instanceAttribute")
        self.xml(dataset(shape.replace(b'dd:reqAttrs="id"',b'dd:reqAttrs="other"'),b''),"requiredAttribute")
        self.xml(dataset(shape,b'',other=DESCRIPTION+shape+b"</dd:dataDescription>"),"descriptionName")
        self.xml(dataset(b"<a/><b/>",b""),"dataDescription")
        for value in (b'dd:minOccur="-1"',b'dd:maxOccur="0"',b'dd:maxOccur="-2"',b'dd:minOccur="2" dd:maxOccur="1"'):
            self.xml(dataset(b'<a><b '+value+b'/></a>',b''),"dataOccurrence")
        self.xml(dataset(b'<root dd:nullType="exclude"/>',b''),"nullType")
        self.xml(dataset(b'<root dd:model="unknown"/>',b''),"dataModel")
        self.xml(dataset(b'<root dd:model="unordered"><a dd:maxOccur="2"/></root>',b''),"dataUnordered")
        self.xml(dataset(b'<root dd:additions="$template(root @a)" a=""/>',b'<root/>'))
        self.xml(dataset(b'<root dd:additions="$template(@unknown)"/>',b'<root/>'),"additions")

    def test_data_description_models_and_namespaces(self):
        dims=b'<x/><y dd:minOccur="0"/>'
        vertex=b'<dd:group dd:model="choice"><r/><dd:group>'+dims+b'</dd:group></dd:group>'
        root=b'<doc><dd:group dd:minOccur="2" dd:maxOccur="-1">'+vertex+b'</dd:group></doc>'
        for good in (b'<x/><r/>',b'<r/><x/><y/><r/>',b'<x/><y/><x/>'):
            self.xml(dataset(root,b'<doc>'+good+b'</doc>'))
        for bad in (b'<x/>',b'<x/><y/>',b'<r/><y/><x/>'):
            self.xml(dataset(root,b'<doc>'+bad+b'</doc>'),"instanceModel")
        unordered=b'<r dd:model="unordered"><a/><b/><c dd:minOccur="0"/></r>'
        self.xml(dataset(unordered,b'<r><b/><a/></r>'))
        self.xml(dataset(unordered,b'<r><c/><a/><b/></r>'))
        self.xml(dataset(unordered,b'<r><b/><b/></r>'),"instanceModel")
        schema=b'<m:doc m:a="" dd:reqAttrs="m:a"><m:child/></m:doc>'
        aliases=b'xmlns:m="urn:example" xmlns:z="urn:example"'
        self.xml(dataset(schema,b'<z:doc z:a=""><z:child/></z:doc>',aliases))
        self.xml(dataset(schema,b'<z:doc a=""><child/></z:doc>',aliases),"instanceAttribute","instanceModel")

    def test_relational_keys_and_missing_rows(self):
        root=(b'<root><line dd:maxOccur="-1" product="">'
              b'<dd:association dd:name="info" dd:target="product" dd:key="@product"/></line>'
              b'<product dd:maxOccur="-1" dd:primaryKey="@id" id="">'
              b'<dd:association dd:name="rows" dd:target="line" dd:mappedBy="info"/></product></root>')
        data=b'<root><line product="private-marker"/><product id="private-marker"/></root>'
        self.xml(dataset(root,data))
        self.xml(dataset(root,data.replace(b'id="private-marker"',b'id="other"')),"foreignKey")
        self.xml(dataset(root,data.replace(b'</root>',b'<product id="private-marker"/></root>')),"primaryKey")
        self.xml(dataset(root.replace(b'dd:mappedBy="info"',b'dd:mappedBy="missing"'),data),"reverseKey")
        self.xml(dataset(root.replace(b'dd:target="line"',b'dd:target="absent"'),b''),"associationTarget")
        self.xml(dataset(root.replace(b'dd:key="@product"',b'dd:key="@product" dd:mappedBy="rows"'),b''),
                 "association","reverseKey")

    def test_nullable_repeated_groups(self):
        # A nullable group cannot force billions of empty iterations.
        shape=(b'<r><dd:group dd:minOccur="2147483647" dd:maxOccur="-1">'
               b'<x dd:minOccur="0"/></dd:group></r>')
        self.xml(dataset(shape,b'<r/>'))
        self.xml(dataset(shape,b'<r><x/><x/></r>'))
        self.xml(dataset(shape,b'<r><y/></r>'),"instanceModel")

    def test_wide_attributes_are_a_processing_limit(self):
        for modern in (False,True):
            def sample(count):
                attrs = b"".join(b' a%d="private-marker"' % i for i in range(count))
                return pdf(BEGIN+b'<xfa:datasets><xfa:data><row'+attrs+
                           b'/></xfa:data></xfa:datasets>'+END, modern)
            self.audit(sample(512))
            self.audit(sample(513), limits={"xmlLimit"})
