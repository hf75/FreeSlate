"""XFA 3.3 chapters 3 and 4, ISO 32000-1 12.7.8 and ISO 32000-2 Annex K."""
import json
import os
import subprocess
import unittest
from xml.etree import ElementTree as ET

import pymupdf as mu
import test_document as basic
import test_pdf as core
from test_form_validation import form
from test_xfa import form as acro, compressed, BEGIN, END, DATA, CLOSE
from test_xfa_layout import dynamic, xdp
from test_xfa_consistency import TestXfaConsistency as _Base

audit = _Base.audit
del _Base

REPEAT = b"""<subform name="form" layout="tb">
 <subform name="line" layout="tb"><occur min="1" max="-1"/>
  <bind match="dataRef" ref="$record.orders.item[*]"/>
  <field name="label" h="14pt"><bind match="dataRef" ref="product.title"/></field>
  <field name="number" h="14pt"><bind match="dataRef" ref="$.@id"/></field>
 </subform>
 <field name="first" h="14pt"><bind match="dataRef" ref="xfa.datasets.data.invoice.orders.item[0].product.title"/></field>
</subform>"""
RECORD = b"""<invoice><orders>
 <item id="A4"><product><title>Apples</title></product></item>
 <item id="B1"><product><title>Chips</title></product></item>
</orders></invoice>"""


def linked(modern=True,second=b"Chips",script=False):
    xml=xdp(REPEAT, RECORD)
    return form(b"/T (form[0]) /Kids [6 0 R 7 0 R 14 0 R]", {
        6: b"<< /T (line[0]) /Parent 5 0 R /Kids [9 0 R 10 0 R] >>",
        7: b"<< /T (line[1]) /Parent 5 0 R /Kids [11 0 R 12 0 R] >>",
        8: compressed(xml),
        9: b"<< /T (label[0]) /Parent 6 0 R /FT /Tx /V (Apples) >>",
        10:b"<< /T (number[0]) /Parent 6 0 R /FT /Tx /V (A4) >>",
        11:b"<< /T (label[0]) /Parent 7 0 R /FT /Tx /V ("+second+b") /Kids [13 0 R] >>",
        12:b"<< /T (number[0]) /Parent 7 0 R /FT /Tx /V (B1) >>",
        13:b"<< /Parent 11 0 R /Subtype /Widget /Rect [0 0 120 90] /P 3 0 R >>",
        14:b"<< /T (first[0]) /Parent 5 0 R /FT /Tx /V (Apples) >>"
    },defaults=b"/XFA 8 0 R /DA (/F0 9 Tf)",annots=b"[13 0 R]",modern=modern)


class TestXfaBinding(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = basic.TestDocument.inspect
    audit = audit

    def fields(self,source,*args):
        self.info = self.inspect(source,*args)
        return {f["Name"]:f["Values"] for f in self.info["Fields"]}

    def reject(self,source,*args):
        self.source.write_bytes(source)
        response=subprocess.run([*core.CHECK,"inspect",self.source,*args],capture_output=True,timeout=60)
        self.assertNotEqual(response.returncode,0,response.stdout[:96])
        return response.stderr

    def test_explicit_repeated_groups_and_custom_widget_paths(self):
        for modern in [False,True]:
            src=linked(modern)
            self.assertEqual(self.audit(src),{})
            self.assertEqual(self.audit(linked(modern,b"other"))["xfa.fieldValue"]["ObjectNumber"],11)
            fields=self.fields(src,"--set","form[0].line[1].label[0]","Pears")
            self.assertEqual(fields["form[0].line[1].label[0]"],["Pears"])
            self.assertEqual(fields["form[0].line[0].label[0]"],["Apples"])
            self.assertEqual(self.info["Text"],"Pears")
            values={i["Name"]:i["Value"] for i in self.info["XfaValues"]}
            self.assertEqual(values["invoice.orders.item[1].product.title"],"Pears")

    def test_dynamic_shared_data_updates_and_undo(self):
        src = dynamic(REPEAT,RECORD)
        field = "form[0].line[0].label[0]"
        alias = "form[0].first[0]"
        changes = ["--set",alias,"Kiwis","--set","form[0].line[1].number[0]","C3"]
        fields = self.fields(src,*changes)
        self.assertTrue(self.info["UsesXfaLayout"])
        self.assertEqual(fields[field],fields[alias])
        self.assertEqual(self.info["Text"].splitlines(),["Kiwis","A4","Chips","C3","Kiwis"])
        fields = self.fields(src,*changes,"--reset",field)
        self.assertEqual(fields[alias],["Apples"])
        self.assertEqual(self.info["Text"].splitlines(),["Apples","A4","Chips","C3","Apples"])
        self.assertTrue(any(v["Name"].endswith("item[1].@id") and v["Value"]=="C3" for v in self.info["XfaValues"]))

    def test_consume_and_match_template_modes(self):
        for mode,expected in [(b"consumeData",["Data","Default"]),(b"matchTemplate",["Data","Data"])]:
            xml=b"""<subform name="form" layout="tb" mergeMode="%s">
              <subform name="a" layout="tb"><bind match="dataRef" ref="$record.body"/>
                <field name="part" h="14pt"/></subform>
              <subform name="b" layout="tb"><bind match="dataRef" ref="$record.body"/>
                <field name="part" h="14pt"><value><text>Default</text></value></field></subform>
             </subform>"""%mode
            self.render(dynamic(xml,b"<form><body><part>Data</part></body></form>"))
            self.assertEqual(self.page["Text"].splitlines(),expected)

    def test_relative_global_escape_wildcard_and_unbound(self):
        xml=b"""<subform name="master" layout="tb">
          <subform name="row" layout="tb"><occur max="-1"/>
            <field name="a" h="12pt"><bind match="dataRef" ref="$record.items.v[+0]"/></field>
            <field name="token" h="12pt"><bind match="global"/></field>
          </subform>
          <field name="x" h="12pt"><bind match="dataRef" ref="!.data..first\\.name"/></field>
          <field name="skip" h="12pt"><bind match="none"/><value><text>Fallback</text></value></field>
          <field name="expr" h="12pt"><bind match="dataRef" ref="$record.unsafe.[run()]"/></field>
        </subform>"""
        record=b"""<master><row/><row/><items><v>AA</v><v>BB</v><first.name>Eva</first.name><token>ZZ</token></items>
         <skip>Ignore</skip><unsafe>Ignore</unsafe></master>"""
        result=self.inspect(dynamic(xml,record))
        self.assertEqual(result["Text"].splitlines(),["AA","ZZ","BB","ZZ","Eva","Fallback"])
        self.assertNotIn("master[0].expr[0]",result["EditableFields"])

    def test_typed_input_validation_and_unavailable_bindings(self):
        src=dynamic(b"""<subform name="form" layout="tb">
          <field name="qty" h="14pt"><ui><numericEdit/></ui><value><decimal fracDigits="2" leadDigits="2"/></value></field>
          <field name="day" h="14pt"><ui><dateTimeEdit/></ui><value><date/></value><validate nullTest="error"/></field>
          <field name="locked" h="14pt" access="readOnly"/>
        </subform>""",b"<form><qty>3</qty><day>2020-03-04</day><locked>XX</locked></form>")
        args=["--set","form[0].qty[0]","-12.31","--set","form[0].day[0]","2024-02-29"]
        self.assertEqual(self.inspect(src,*args)["Text"].splitlines(),["-12.31","2024-02-29","XX"])
        for name,value in [("qty","123.0"),("qty","0.008"),("qty","x"),("day","2023-02-29"),("day",""),("locked","AA")]:
            self.reject(src,"--set",f"form[0].{name}[0]",value)

    def save(self,data,*args,password=None,error=None):
        self.source.write_bytes(data)
        target=self.out/("revision-%d.pdf" % len(list(self.out.glob("revision-*.pdf"))))
        env = os.environ.copy()
        if password: env["FREESLATE_PDF_PASSWORD"]=password
        process=subprocess.run([*core.CHECK,"save-form",self.source,target,*args],
                               capture_output=True,env=env,timeout=60)
        self.assertEqual(self.source.read_bytes(),data)
        if error is not None:
            self.assertNotEqual(process.returncode,0)
            self.assertIn(error,process.stderr)
            self.assertFalse(target.exists())
            return
        self.assertEqual(process.returncode,0,process.stderr)
        raw=target.read_bytes()
        self.assertTrue(raw.startswith(data))
        return raw

    def test_dynamic_shadow_hierarchy_and_second_revision(self):
        for modern in [False,True]:
            src=dynamic(REPEAT,RECORD)
            if modern: src=src.replace(b"%PDF-1.7",b"%PDF-2.0")
            fields=["form[0].line[0].label[0]","form[0].line[1].number[0]"]
            updated=self.save(src,"--set",fields[0],"Fruit & veg","--set",fields[1],"23")
            view=self.fields(updated)
            self.assertEqual(view[fields[0]],["Fruit & veg"])
            self.assertEqual(view[fields[1]],["23"])
            self.assertEqual(self.info["Text"].splitlines(),["Fruit & veg","A4","Chips","23","Fruit & veg"])
            self.assertEqual(self.audit(updated),{})
            with mu.open(stream=updated,filetype="pdf") as doc:
                cat=doc.pdf_catalog()
                kind,ref=doc.xref_get_key(cat,"AcroForm/XFA")
                self.assertEqual(kind,"xref")
                xdp_root=ET.fromstring(doc.xref_stream(int(ref.split()[0])))
                self.assertEqual(xdp_root.find(".//invoice/orders/item/product/title").text,"Fruit & veg")
                self.assertEqual(xdp_root.findall(".//invoice/orders/item")[1].get("id"),"23")
                self.assertEqual(doc.version_count,2)
                self.assertNotEqual(doc.xref_get_key(cat,"AcroForm/Fields")[1],"[]")
            last=self.save(updated,"--set","form[0].first[0]","Salad")
            self.assertEqual(self.fields(last)[fields[0]],["Salad"])
            self.assertEqual(self.audit(last),{})

    def test_shared_field_edit_updates_all_static_copies(self):
        for modern in [False,True]:
            src=linked(modern)
            data=self.save(src,"--set","form[0].first[0]","AAA","--set","form[0].line[1].label[0]","BBB")
            with mu.open(stream=data,filetype="pdf") as doc:
                self.assertEqual(doc.xref_get_key(9,"V"),("string","AAA"))
                self.assertEqual(doc.xref_get_key(11,"V"),("string","BBB"))
                self.assertEqual(doc.xref_get_key(14,"V"),("string","AAA"))
                self.assertEqual(doc.xref_get_key(13,"AP/N")[0],"xref")
            self.assertEqual(self.inspect(data)["Text"],"BBB")
            self.assertEqual(self.audit(data),{})

    def test_separate_dataset_packet_preserves_template_and_foreign_packets(self):
        template=b'<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/"><subform name="form" layout="tb"><field name="a" h="22pt"/><field name="b" h="22pt"/></subform></template>'
        extra=b'<extra xmlns="urn:tests"><payload>preserve</payload></extra>'
        root=acro(b"[(xdp:xdp) 5 0 R (template) 6 0 R (extra) 7 0 R (datasets) 8 0 R (/xdp:xdp) 9 0 R]")
        data=core.pdf(b"q Q",{1:root,5:compressed(BEGIN),6:compressed(template),7:compressed(extra),
                             8:compressed(DATA+b"<form><a>Before</a></form>"+CLOSE),9:compressed(END)})
        revised=self.save(data,"--set","form[0].a[0]","After","--set","form[0].b[0]","New")
        with mu.open(stream=revised,filetype="pdf") as doc:
            self.assertEqual(doc.xref_stream(6),template)
            self.assertEqual(doc.xref_stream(7),extra)
            arr=doc.xref_get_key(doc.pdf_catalog(),"AcroForm/XFA")[1]
            self.assertIn("(extra)7 0 R",arr)
        self.assertEqual(self.inspect(revised)["Text"].splitlines(),["After","New"])
        reports=self.audit(revised)
        self.assertEqual(set(reports),{"xfa.custom"})
        self.assertEqual((reports["xfa.custom"]["Severity"],reports["xfa.custom"]["ObjectNumber"]),
                         ("Limitation",7))

    def test_signed_xml_or_denied_form_definition_rights_write_nothing(self):
        from test_access_rights import encrypted
        xml=xdp(REPEAT,RECORD).replace(END,b'<ds:Signature xmlns:ds="http://www.w3.org/2000/09/xmldsig#"/>'+END)
        args=["--set","form[0].first[0]","New"]
        self.save(core.pdf(b"q Q",{1:acro(b"5 0 R"),5:compressed(xml)}),*args,error=b"signed XML")
        data=core.pdf(b"q Q",{1:acro(b"5 0 R"),5:compressed(xdp(REPEAT,RECORD))})
        enc=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_FORM,data)
        self.save(enc,*args,password="reader",error=b"editing permission")
        changed=self.save(enc,*args,password="owner")
        with mu.open(stream=changed,filetype="pdf") as doc:
            self.assertTrue(doc.authenticate("owner"))
            _,ref=doc.xref_get_key(doc.pdf_catalog(),"AcroForm/XFA")
            self.assertIn(b"<title>New</title>",doc.xref_stream(int(ref.split()[0])))

    def test_dynamic_input_uses_active_box_positions_and_rejects_missed_release(self):
        src=dynamic(b"""<subform name="form" layout="tb">
          <field name="on" w="28pt" h="22pt"><ui><checkButton/></ui>
            <items><text>Y</text><text>N</text></items></field>
          <field name="hide" presence="hidden"/>
          <field name="locked" access="readOnly" h="14pt"/>
          <field name="zip" w="100pt" h="20pt"/>
        </subform>""",b"<form><on>N</on><hide>ignored</hide><locked>Only</locked><zip>90210</zip></form>")
        key="form[0].on[0]"
        before=self.fields(src,"--areas","1","--input","Press","1","10,12","--input","Release","1","80,5")
        self.assertEqual(before[key],["Off"])
        self.assertEqual([a["TabIndex"] for a in self.info["Areas"]],[0,1])
        self.assertEqual(len(self.info["Areas"]),2)
        for args in [["Press","1","10,12","--input","Release","1","10,12"],
                     ["Focus","1","0","--input","Activate","1","-"]]:
            fields=self.fields(src,"--input",*args)
            self.assertEqual(fields[key],["Y"])
            self.assertEqual(self.info["XfaValues"][0]["Value"],"Y")
        updated=self.save(src,"--select",key,"0")
        self.assertEqual(self.fields(updated)[key],["Y"])
        self.assertEqual(self.fields(updated,"--input","Activate","1","10,12")[key],["Off"])

    def test_exclusive_choice_uses_member_export_and_reopens(self):
        src=dynamic(b"""<subform name="form" layout="tb">
          <exclGroup name="radio" h="22pt">
            <field name="left" w="22pt" h="22pt"><ui><checkButton/></ui>
             <items><text>A</text><text>N</text></items></field>
            <field name="right" x="30pt" w="22pt" h="22pt"><ui><checkButton/></ui>
             <items><text>B</text><text>N</text></items></field>
          </exclGroup></subform>""",b"<form><radio>A</radio></form>")
        key="form[0].radio[0]"
        self.assertEqual(self.fields(src,"--input","Activate","1","40,10")[key],["B"])
        doc=self.save(src,"--select",key,"1")
        self.assertEqual(self.fields(doc)[key],["B"])
        self.assertEqual(self.info["Fields"][0]["SelectedIndices"],[1])
        self.assertEqual(self.audit(doc),{})
        doc=self.save(doc,"--select",key,"0")
        self.assertEqual(self.fields(doc)[key],["A"])

    def test_multiselect_lists_and_value_pairs(self):
        src=dynamic(b"""<subform name="form" layout="tb"><field name="colors" h="64pt">
          <ui><choiceList open="multiSelect"/></ui>
          <items><text>Red</text><text>Green</text><text>Blue</text></items>
          <items save="1"><text>R</text><text>G</text><text>B</text></items>
        </field></subform>""",b"<form><colors><value>R</value><value>G</value></colors></form>")
        key="form[0].colors[0]"
        self.assertEqual(self.fields(src)[key],["R","G"])
        revised=self.save(src,"--select",key,"0,2")
        self.assertEqual(self.fields(revised)[key],["R","B"])
        self.assertEqual(self.info["Fields"][0]["SelectedIndices"],[0,2])
        self.assertEqual(self.audit(revised),{})
        self.assertEqual([v["Value"] for v in self.info["XfaValues"]],["R","B"])
        self.assertEqual(self.fields(self.save(revised,"--select",key,""))[key],[])

    def test_password_wildcard_excludes_aliases_and_draws(self):
        src=dynamic(b"""<subform name="form" layout="tb">
          <field name="pin" h="12pt"><ui><passwordEdit/></ui><bind match="dataRef" ref="$record.user.*[0]"/></field>
          <field name="alias" h="12pt"><bind match="dataRef" ref="$record.user.id"/></field>
          <draw h="12pt"><bind match="dataRef" ref="$record.user.id"/></draw>
          <field name="note" h="12pt"/></subform>""",b"<form><user><id>ephemeral-seal</id></user><note>Test</note></form>")
        for doc in (src,self.save(src,"--set","form[0].note[0]","Safe")):
            result=self.inspect(doc)
            self.assertNotIn("ephemeral-seal",str(result))
            self.assertEqual(len(result["XfaValues"]),1)
            self.assertEqual(result["EditableFields"],["form[0].note[0]"])

    def test_empty_repeated_row_hierarchy(self):
        src=dynamic(b"""<subform name="form" layout="tb"><subform name="row" layout="tb">
            <occur min="2" max="4"/><field name="item" h="16pt"/></subform></subform>""")
        name="form[0].row[1].item[0]"
        args=["--set",name,"Second"]
        before=self.inspect(src,*args)
        doc=self.save(src,*args)
        after=self.inspect(doc)
        self.assertEqual(before["XfaValues"],after["XfaValues"])
        self.assertEqual(after["XfaValues"],[dict(Name="form.row[1].item",Value="Second")])
        self.assertEqual(after["Fields"][1]["Pages"],[1])
        self.assertEqual(after["Fields"][1]["Values"],["Second"])
        first="form[0].row[0].item[0]"
        again=self.save(doc,"--set",first,"First")
        self.assertEqual(self.inspect(again)["Text"].splitlines(),["First","Second"])

    def test_create_shared_missing_path_and_attribute(self):
        src=dynamic(b"""<subform name="form" layout="tb">
            <field name="person" h="14pt"><bind match="dataRef" ref="$record.customer.address.city"/></field>
            <field name="alias" h="14pt"><bind match="dataRef" ref="$record.customer.address.city"/></field>
            <field name="country" h="14pt"><bind match="dataRef" ref="$record.customer.address.@country"/></field>
        </subform>""",b"<form/>")
        args=["--set","form[0].person[0]","Saarbrücken","--set","form[0].country[0]","DE"]
        before=self.inspect(src,*args)
        self.assertEqual(before["Text"].splitlines(),["Saarbrücken","Saarbrücken","DE"])
        final=self.inspect(self.save(src,*args))
        self.assertEqual(final["XfaValues"],before["XfaValues"])
        self.assertEqual([x["Name"] for x in final["XfaValues"]],["form.customer.address.@country","form.customer.address.city"])

    def test_current_multiselect_dataset_matches_saved(self):
        src=dynamic(b"""<subform name="form"><field name="colors" h="64pt">
          <ui><choiceList open="multiSelect"/></ui>
          <items><text>Red</text><text>Green</text><text>Blue</text></items>
          <items save="1"><text>R</text><text>G</text><text>B</text></items>
        </field></subform>""",b"<form><colors><value>R</value><value>G</value></colors></form>")
        for positions in ("1","1,2",""):
            args=["--select","form[0].colors[0]",positions]
            before=self.inspect(src,*args)["XfaValues"]
            self.assertEqual(before,self.inspect(self.save(src,*args))["XfaValues"])

    def test_dataset_items_follow_edits_and_shadow_choices(self):
        src=dynamic(b"""<subform name="form" layout="tb">
          <field name="color" h="16pt"><ui><choiceList/></ui>
            <bindItems ref="$record.catalog.entry[*]" labelRef="display" valueRef="code"/></field>
          <field name="rename" h="16pt"><bind match="dataRef" ref="$record.catalog.entry[1].display"/></field>
          </subform>""",b"""<form><color>G</color><catalog>
          <entry code="R" display="Red"/><entry code="G" display="Green"/></catalog></form>""")
        color="form[0].color[0]"
        edit=["--set","form[0].rename[0]"]
        for n,word in enumerate(["Olive","Lime"]):
            before=self.inspect(src,*edit,word)
            self.assertEqual(before["Text"].splitlines(),[word,word])
            self.assertEqual(before["Fields"][0]["Choices"],["Red",word])
            self.assertEqual(before["Fields"][0]["ExportValues"],["R","G"])
            src=self.save(src,*edit,word)
            after=self.inspect(src)
            self.assertEqual(after["Fields"][0]["Choices"],["Red",word])
            self.assertEqual(after["Fields"][0]["SelectedIndices"],[1])
            self.assertEqual(after["Text"],before["Text"])
            self.assertEqual(self.audit(src),{})
        self.assertEqual(self.inspect(src,"--select",color,"0")["Text"].splitlines(),["Red","Lime"])

    def test_bound_items_never_copy_secrets_or_fetch_connections(self):
        src=dynamic(b"""<subform name="form" layout="tb">
          <field name="pin" h="12pt"><ui><passwordEdit/></ui><bind match="dataRef" ref="$record.list.item[1].*"/></field>
          <field name="pick" h="34pt"><ui><choiceList open="always"/></ui>
            <bindItems ref="$record.list.item[*]" valueRef="code"/></field>
          <field name="foreign" h="16pt"><ui><choiceList/></ui>
            <bindItems ref="remote" connection="https://invalid.example" valueRef="$"/></field></subform>""",
          b"<form><pick>One</pick><list><item><code>One</code></item><item><code>Secret-Value</code></item></list></form>")
        result=self.inspect(src)
        self.assertNotIn("Secret-Value",str(result))
        self.assertEqual(result["Fields"][0]["Choices"],["One"])
        self.assertNotIn("form[0].foreign[0]",result["EditableFields"])

    def test_always_open_multiselect_shows_active_rows(self):
        src=dynamic(b"""<subform name="form"><field name="v" h="40pt" w="100pt">
          <ui><choiceList open="multiSelect"/></ui>
          <items><text>Red</text><text>Green</text><text>Blue</text></items>
          <items save="1"><text>R</text><text>G</text><text>B</text></items></field></subform>""",
          b"<form><v><option>R</option><option>B</option></v></form>")
        self.render(src)
        self.assertEqual(self.page["Text"].splitlines(),["Red","Green","Blue"])
        self.assertEqual([self.rgb.getpixel((85,y)) for y in [6,18,30]],[(189,216,242),(255,255,255),(189,216,242)])

    def test_existing_unaffected_conflicts_and_explicit_repair(self):
        for modern in (False,True):
            source=linked(modern,b"Wrong")
            self.save(source,"--set","form[0].first[0]","Other",error=b"Inconsistent XFA field value")
            fixed=self.save(source,"--set","form[0].line[1].label[0]","Corrected")
            self.assertEqual(self.audit(fixed),{})
            self.assertEqual(self.inspect(fixed)["Text"],"Corrected")

    def test_double_dispatch_prevents_revision(self):
        from test_xfa_consistency import hybrid
        for modern in (False,True):
            source=hybrid(modern,action=b"/AA << /U << /S /Named /N /NextPage >> >>")
            self.save(source,"--set","root[0].entry[0]","Changed",error=b"Conflicting XFA and PDF widget actions")

    def test_point_widget_does_not_need_a_fabricated_appearance(self):
        from test_xfa_consistency import hybrid
        for modern in (False,True):
            source=hybrid(modern)
            updated=self.save(source,"--set","root[0].entry[0]","Revised")
            self.assertEqual(self.inspect(updated)["XfaValues"][0]["Value"],"Revised")
            with mu.open(stream=updated,filetype="pdf") as doc:
                self.assertEqual(doc.xref_get_key(7,"AP")[0],"null")
                self.assertEqual(doc.xref_get_key(6,"V"),("string","Revised"))
            self.assertEqual(self.audit(updated),{})

    def test_xfa_interaction_signal_does_not_depend_on_page_substitution(self):
        for modern in (False,True):
            source=dynamic(REPEAT,RECORD)
            if modern:
                source=source.replace(b"%PDF-1.7",b"%PDF-2.0")
            for doc,pages in ((source,True),(linked(modern),False)):
                current=self.inspect(doc)
                self.assertTrue(current["HasXfa"])
                self.assertEqual(current["UsesXfaLayout"],pages)
                self.assertTrue(current["EditableFields"])
        self.assertFalse(self.inspect(core.pdf())["HasXfa"])
