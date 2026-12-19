"""Local XML templates, occurrence ordering and XFA 3.3 pagination."""
import unittest

from test_xfa_layout import dynamic
import test_xfa_binding as binding
import test_document as basic
import test_pdf as core


class TestXfaTemplate(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=basic.TestDocument.inspect
    save=binding.TestXfaBinding.save

    def test_chained_prototypes_local_overrides_and_omissions(self):
        src=dynamic(b"""<subform name="form" layout="tb"><proto>
           <font id="text" size="11pt"><fill><color value="255,0,0"/></fill></font>
           <font id="heading" use="#text" weight="bold"/>
           <field id="sample" name="notInherited" w="74pt" h="22pt">
             <font use="#heading"/><value><text>Default</text></value>
             <border><edge thickness="2pt"/><edge thickness="3pt"/></border>
           </field></proto>
           <field name="a" use="#sample"><font size="9pt"/><border><edge thickness="1pt"/></border></field>
           <field name="b" use="#missing" usehref="#sample"><value><text>Other</text></value></field>
        </subform>""",b"<form/>")
        self.render(src)
        self.assertEqual(self.page["Text"].splitlines(),["Default","Other"])
        self.assertIn("#ff0000",self.html.lower())
        self.assertNotIn("notInherited",str(self.page["Annotations"]))
        result=self.inspect(self.save(src,"--set","form[0].a[0]","Edited"))
        self.assertEqual(result["Text"].splitlines(),["Edited","Other"])
        self.assertEqual(result["XfaValues"],[dict(Name="form.a",Value="Edited")])

    def test_local_som_and_unavailable_prototype(self):
        src=dynamic(b"""<subform name="form" layout="tb">
          <proto><field name="pattern" h="20pt"><ui><textEdit/></ui><value><text>Inherited</text></value></field></proto>
          <field name="x" use="$template.form.#proto.pattern"/>
          <field name="remote" usehref="file:///absent#pattern"><value><text>Local</text></value></field></subform>""",b"<form/>")
        result=self.inspect(src)
        self.assertEqual(result["Text"].splitlines(),["Inherited","Local"])
        self.assertNotIn("form[0].remote[0]",result["EditableFields"])
        self.assertTrue(any("prototype" in s for s in result["Warnings"]))

    def test_recursive_prototype_stops_before_layout(self):
        src=dynamic(b"""<subform><proto><field id="a" use="#b"/><field id="b" use="#a"/></proto>
          <field use="#a" name="bad"/></subform>""")
        result=self.inspect(src)
        self.assertFalse(result["UsesXfaLayout"])
        self.assertEqual(result["Text"],"")
        self.assertIn("Cyclic or oversized XFA prototype, retained PDF pages",result["Warnings"])

    def test_choice_unordered_and_template_order(self):
        for relation,want in [("choice",["B"]),("unordered",["B","A","C"]),("ordered",["A","B","C"])]:
            xml=f"""<subform name="form" layout="tb"><subformSet relation="{relation}">
              <subform name="a" h="19pt"><draw h="14pt"><value><text>A</text></value></draw></subform>
              <subform name="b" h="19pt"><draw h="14pt"><value><text>B</text></value></draw></subform>
              <subform name="c" h="19pt"><draw h="14pt"><value><text>C</text></value></draw></subform>
            </subformSet></subform>""".encode()
            self.render(dynamic(xml,b"<form><b/><a/></form>"))
            self.assertEqual(self.page["Text"].splitlines(),want)
        self.render(dynamic(xml.replace(b"ordered",b"choice")))
        self.assertEqual(self.page["Text"],"A")

    def paginated(self,defs,count,mode="simplexPaginated",gap=""):
        areas="".join(f"""<pageArea {qualifier}><medium short="140pt" long="100pt"/>
          <contentArea y="26pt" w="140pt" h="{height}pt"/>
          <draw w="130pt" h="15pt"><value><text>{name}</text></value></draw></pageArea>"""
          for name,qualifier,height in defs)
        body="".join(f"""<subform h="30pt">{gap if i==1 else ""}
            <draw h="14pt"><value><text>{i}</text></value></draw></subform>""" for i in range(count))
        return dynamic(f"""<subform layout="tb"><pageSet relation="{mode}">{areas}</pageSet>{body}</subform>""".encode())

    def test_first_rest_last_or_only(self):
        areas=[("Middle",'pagePosition="rest"',60),("First",'pagePosition="first"',60),
               ("Last",'pagePosition="last"',60),("Only",'pagePosition="only"',60)]
        for count,panels in [(1,[["Only","0"]]),(3,[["First","0","1"],["Last","2"]]),
                             (5,[["First","0","1"],["Middle","2","3"],["Last","4"]])]:
            doc=self.paginated(areas,count)
            for i,expected in enumerate(panels):
                self.render(doc,page=i+1)
                self.assertEqual(self.page["Text"].splitlines(),expected)
                self.assertEqual(self.info["PageCount"],len(panels))

    def test_last_page_that_cannot_fit_is_emitted_separately(self):
        doc=self.paginated([("Base","",60),("End",'pagePosition="last"',32)],4)
        self.render(doc,page=2)
        self.assertEqual(self.info["PageCount"],3)
        self.assertEqual(self.page["Text"].splitlines(),["Base","2","3"])
        self.render(doc,page=3)
        self.assertEqual(self.page["Text"],"End")

    def test_duplex_blanks_and_odd_breaks(self):
        doc=self.paginated([("Empty",'blankOrNotBlank="blank"',60),("Back",'oddOrEven="even"',60),
                            ("Front",'oddOrEven="odd"',60)],2,"duplexPaginated",
                            '<breakBefore targetType="pageOdd" startNew="1"/>')
        for i,expected in enumerate([["Front","0"],["Empty"],["Front","1"],["Empty"]]):
            self.render(doc,page=i+1)
            self.assertEqual(self.info["PageCount"],4)
            self.assertEqual(self.page["Text"].splitlines(),expected)

    def test_auto_height_wrap_and_edit_spans_pages_without_splitting_value(self):
        src=dynamic(b"""<subform name="form" layout="tb">
          <pageSet><pageArea><medium short="100pt" long="80pt"/><contentArea w="90pt" h="36pt"/></pageArea></pageSet>
          <field name="body" w="30pt"><ui><textEdit multiLine="1"/></ui><font typeface="Courier" size="10pt"/>
            <para lineHeight="12pt" widows="2" orphans="2"/>
          </field><draw h="12pt"><value><text>End</text></value></draw>
          </subform>""",b"<form><body>Short</body></form>")
        key="form[0].body[0]"
        text="A1234B2345C3456D4567"
        updated=self.save(src,"--set",key,text)
        view=self.inspect(updated)
        self.assertEqual(view["Fields"][0]["Pages"],[1,2])
        self.assertEqual(view["Fields"][0]["Values"],[text])
        self.assertEqual(view["XfaValues"][0]["Value"],text)
        for page,want in [(1,["A1234","B2345"]),(2,["C3456","D4567","End"])]:
            self.render(updated,page=page)
            self.assertEqual(self.info["PageCount"],2)
            self.assertEqual(self.page["Annotations"][0]["Value"],text)
            self.assertEqual(self.page["Text"].splitlines(),want)
        shorter=self.save(updated,"--set",key,"A")
        self.render(shorter)
        self.assertEqual(self.info["PageCount"],1)
        self.assertEqual(self.page["Text"].splitlines(),["A","End"])

    def test_explicit_newlines_in_autoheight_draw(self):
        src=dynamic(b"""<subform layout="tb">
            <pageSet><pageArea><contentArea h="24pt"/></pageArea></pageSet>
            <draw><value><text>A&#10;B&#10;C&#10;D&#10;E</text></value></draw></subform>""")
        for page,want in enumerate([["A","B"],["C","D"],["E"]],1):
            self.render(src,page=page)
            self.assertEqual(self.page["Text"].splitlines(),want)
            self.assertEqual(self.info["PageCount"],3)

    def test_overflow_reserves_trailers_and_reuses_leaders(self):
        src=dynamic(b"""<subform layout="tb">
          <pageSet><pageArea><medium short="100pt" long="110pt"/>
            <contentArea w="100pt" h="48pt"/></pageArea></pageSet>
          <subform layout="tb"><overflow leader="#top" trailer="#foot #next"/>
            <draw><value><text>A&#10;B&#10;C&#10;D&#10;E&#10;F&#10;G</text></value></draw>
          </subform>
          <proto>
            <subform id="top" h="12pt"><occur max="2"/><draw h="12pt"><value><text>More</text></value></draw></subform>
            <subform id="foot" h="12pt"><occur max="1"/><draw h="12pt"><value><text>Next</text></value></draw></subform>
            <subform id="next" h="12pt"><occur max="1"/><draw h="12pt"><value><text>Turn</text></value></draw></subform>
          </proto></subform>""")
        for i,expected in enumerate([["A","B","C","Next"],["More","D","E","Turn"],["More","F","G"]]):
            self.render(src,page=i+1)
            self.assertEqual(self.info["PageCount"],3)
            self.assertEqual(self.page["Text"].splitlines(),expected)

    def test_overflow_jumps_to_named_area(self):
        src=dynamic(b"""<subform layout="tb">
          <pageSet><pageArea><medium short="180pt" long="110pt"/>
            <contentArea x="2pt" w="40pt" h="24pt"/>
            <contentArea x="60pt" w="40pt" h="24pt"/>
            <contentArea id="last" x="125pt" w="40pt" h="24pt"/>
          </pageArea></pageSet>
          <subform layout="tb"><overflow target="#last"/>
            <draw h="24pt"><value><text>A</text></value></draw>
            <draw h="24pt"><value><text>B</text></value></draw>
          </subform></subform>""")
        self.render(src)
        self.assertEqual([round(g["X"]) for g in self.page["Glyphs"]],[2,125])
