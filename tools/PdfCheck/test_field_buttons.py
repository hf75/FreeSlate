"""Separate widget states, exports and visible choice identities across editions."""
import unittest

import pymupdf as mu
import test_pdf as core
import test_fdf as fdf
import test_fdf_templates as templates
import test_document as doc
import test_form_save as revision
import test_form_validation as validation
from test_form_validation import WIDGET, form
from test_appearance_iso import paint, RED, GREEN, BLUE


def checkboxes(modern,*,flags=0,keys=(b"0",b"1"),states=(b"Off",b"Off"),value=b"Off",
               options=b"[(X) (X)]",off=False):
    items={8:paint(b"0 1 0"),9:paint(b"0 0 1"),10:paint(b"1 1 1")}
    for i,(key,state) in enumerate(zip(keys,states)):
        rect=b"10 10 55 80" if i==0 else b"65 10 110 80"
        ap=b"" if key is None else b"/"+key+b" %d 0 R "%(8+i)
        items[6+i]=(b"<< "+WIDGET.replace(b"0 0 0 0",rect)+b"/Parent 5 0 R "+
                    (b"/AS /"+state if state is not None else b"")+b" /AP << /N << "+ap+
                    (b"/Off 10 0 R" if off else b"")+b" >> >> >>")
    field=b"/FT /Btn /T (pick) /Ff %d /Kids [6 0 R 7 0 R] "%flags
    if options is not None:
        field+=b"/Opt "+options+b" "
    if value is not None:
        field+=b"/V /"+value
    return form(field,items,annots=b"[6 0 R 7 0 R]",modern=modern)


class TestFieldButtons(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    inspect=doc.TestDocument.inspect
    save=revision.TestFormSave.save
    send=fdf.TestFdf.send
    check=validation.TestFormValidation.check
    append=templates.TestFdfTemplates.append

    def states(self,data,expected,values,*args):
        f,=self.inspect(data,*args)["Fields"]
        self.assertEqual((f["SelectedIndices"],f["Values"]),(expected,values))
        return f

    def colours(self,data,a,b):
        self.render(data)
        self.assertEqual((self.rgb.getpixel((32,45)),self.rgb.getpixel((83,45))),(a,b))

    def test_numeric_states_and_repeated_unicode_exports(self):
        for modern in (False,True):
            source=checkboxes(modern,options=b"[<FEFF6771> <FEFF6771>]")
            self.check(source)
            self.colours(source,RED,RED)
            self.states(source,[1],["東"],"--input","Activate","1","1")
            copy=self.save(source,"--select","pick","1")
            self.states(copy,[1],["東"])
            self.check(copy)
            with mu.open(stream=copy,filetype="pdf") as out:
                self.assertEqual(out.xref_get_key(5,"V"),("name","/1"))
                self.assertEqual(out.xref_get_key(6,"AS"),("name","/Off"))
                self.assertEqual(out.xref_get_key(7,"AS"),("name","/1"))
            self.colours(copy,RED,BLUE)

    def test_button_unison_and_mandatory_radio_input(self):
        for modern in (False,True):
            for flags,same in ((0,True),(32768,False),(32768|33554432,True)):
                data=checkboxes(modern,keys=(b"Yes",b"Yes"),flags=flags)
                self.states(data,[0,1] if same else [1],["X"],"--input","Activate","1","1")
            chosen=checkboxes(modern,flags=49152,states=(b"0",b"Off"),value=b"0")
            self.states(chosen,[0],["X"],"--input","Activate","1","0")
            self.states(chosen,[1],["X"],"--input","Activate","1","1")
            self.save(chosen,"--select","pick","",error=b"cannot be deselected")

    def test_button_off_appearance_and_export_are_independent(self):
        for modern in (False,True):
            opts=b"[(Off) (Yes)]"
            source=checkboxes(modern,flags=2,options=opts,states=(b"0",b"Off"),value=b"0")
            self.assertEqual(self.send(source,4),b"pick=Off")
            self.send(checkboxes(modern,flags=2,options=opts),4,error=b"required")
            self.check(checkboxes(modern,keys=(None,b"1"),off=True),"buttonOnAppearance")
            # An empty PDF name is distinct from an absent value or from /Off.
            item=checkboxes(modern,keys=(b"",b"1"),states=(b"",b"Off"),value=b"")
            self.states(item,[0],["X"])
            self.check(item)
            self.colours(item,GREEN,RED)
            self.colours(checkboxes(modern,keys=(b"",b"1"),states=(None,None),value=None),RED,RED)

    def test_field_value_and_appearance_state_priority(self):
        for modern in (False,True):
            source=checkboxes(modern,value=b"1",states=(None,None))
            self.states(source,[1],["X"])
            self.colours(source,RED,BLUE)
        for flags in (0,32768):
            source=checkboxes(True,flags=flags,value=b"1",states=(b"0",b"Off"))
            self.check(source,"buttonMismatch")
            self.colours(source,GREEN,RED)
            self.states(source,[0],["X"])

    def test_selected_name_beats_colliding_export_and_stale_index(self):
        for modern in (False,True):
            def choice(selection):
                return form(b"/FT /Ch /T (pick) /Ff 2621440 /Opt [[(B)(Z)] [(x)(B)] [(y)(A)] [(v)(A)]] "+
                            selection,modern=modern)
            field=self.states(choice(b"/V (B) /I [0]"),[1],["x"])
            self.assertEqual(field["Choices"],["Z","B","A","A"])
            self.states(choice(b"/V [(A)(B)] /I [1 3]"),[1,3],["x","v"])
            self.states(choice(b"/V (Z) /I [0]"),[0],["B"])
            self.states(choice(b"/I [0]"),[],[])
            self.states(choice(b"/V (B) /I [1]"),[0],["B"],"--set","pick","B")

    def test_terminal_choice_position_and_widget_owner(self):
        for modern in (False,True):
            def choice(extra,parent):
                return form(b"/FT /Ch /T (group) /Kids [6 0 R] "+parent,{
                    6:b"<< /Parent 5 0 R /Kids [7 0 R] /T (list) /Opt [(Z)(A)(B)] /DA (/F0 13 Tf) /V (Z) "+extra+b" >>",
                    7:b"<< "+WIDGET.replace(b"0 0 0 0",b"5 5 115 25")+b"/Parent 6 0 R >>"},
                    annots=b"[7 0 R]",modern=modern)
            def highlight(data):
                self.render(data)
                return self.rgb.getpixel((75,76))
            self.assertEqual(highlight(choice(b"",b"/TI 2 /I [2]")),(0,51,153))
            self.assertEqual(highlight(choice(b"/TI 2",b"")),RED)

    def test_template_author_sorts_new_options_only(self):
        for modern in (False,True):
            src=templates.source(modern,hidden=b"/Ff 524288")
            # Retain exact xref offsets when turning the hidden template into a choice.
            src=src.replace(b"/FT /Tx /T (given)",b"/FT /Ch /T (given)")
            for flags,expected in [(524288,["Alpha","Beta","Zulu"]),(0,["Zulu","Beta","Alpha"])]:
                request=templates.template(b"Beta",attrs=b"/Ff %d /Opt [(Zulu)(Beta)(Alpha)]"%flags)
                out=self.append(src,templates.pages(templates.page(request)))
                f=self.inspect(out)["Fields"][-1]
                self.assertEqual(f["Choices"],expected)
                self.assertEqual(f["SelectedIndices"],[1])
                self.assertEqual(f["Values"],["Beta"])

    def test_choice_commit_validation_and_roll_back(self):
        from test_field_events import field, forms, NUMBER
        for modern in (False,True):
            source=forms([
                field("pick","1",b"/Ff 67108864 /Opt [(1)(2)(9)]", K=NUMBER,
                      V='AFRange_Validate(true,1,true,2)').replace(b"/FT /Tx",b"/FT /Ch"),
                field("total","1",b"/Ff 1",C='AFSimple_Calculate("SUM","pick")')],
                order=b"6 0 R",modern=modern)
            info=self.inspect(source,"--edit-selection","pick","1","--edit-selection","pick","2")
            accepted,rejected=info["FormResults"]
            self.assertTrue(accepted["Accepted"])
            self.assertFalse(rejected["Accepted"])
            self.assertEqual([x["Trigger"] for x in accepted["Applied"]],["K","V","C"])
            self.assertTrue(accepted["Applied"][0]["WillCommit"])
            self.assertEqual([x["Trigger"] for x in rejected["Applied"]],["K","V"])
            self.assertEqual(info["Fields"][0]["SelectedIndices"],[1])
            self.assertEqual([f["Values"] for f in info["Fields"]],[["2"],["2"]])
