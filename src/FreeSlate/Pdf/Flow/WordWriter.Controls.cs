using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Pdf;

/// <summary>ISO/IEC 29500-1, 17.5.2. Fields of a form.</summary>
sealed partial class WordWriter
{
    int controls;

    // Word has no buttons of which only one can be chosen, and no list that shows several rows. They become boxes to tick and a list that opens.
    XElement Controlled(FlowField field,FlowLook look,FlowLook style)
    {
        var control = field.Control;
        string name = Clean(control.Name), title = control.Description.Length != 0 ? Clean(control.Description) : name;
        if (control is PdfCheckBox or PdfRadioButton) look = look with { Font = "MS Gothic",Size = Math.Max(1,Math.Round(field.Sign*2)/2),Bold = false,Italic = false,Below = false };
        var letters = Letters(look,style);
        var said = new XElement(W+"sdtPr",letters,title.Length != 0 ? Said("alias",title) : null,name.Length != 0 ? Said("tag",name) : null,Said("id",Number(++controls)),control.ReadOnly ? Said("lock","contentLocked") : null);
        if (field.Blanks > 0) said.Add(new XElement(W+"showingPlcHdr"));
        XElement run;
        switch (control)
        {
            case PdfCheckBox { Checked: var on, Mark: var mark }: run = Ticked(on,mark == PdfCheckMark.Check ? "2611" : "2612","2610"); break;
            case PdfRadioButton { Selected: var on }: run = Ticked(on,"25CF","25CB"); break;
            default:
                said.Add(control switch
                {
                    PdfComboBox combo => Items(combo.Editable ? "comboBox" : "dropDownList",combo.Choices), PdfListBox list => Items(list.Several ? "comboBox" : "dropDownList",list.Choices),
                    PdfTextField { Multiline:true } => new XElement(W+"text",At("multiLine","1")), _ => new XElement(W+"text")
                });
                run = Run(field.Blanks > 0 ? new('\u00a0',field.Blanks) : FlowRemark.Clean(field.Shown),look,style);
                break;
        }
        return new(W+"sdt",said,new XElement(W+"sdtContent",run));

        // [MS-DOCX] 2.6.1.10.
        XElement Ticked(bool on,string yes,string no)
        {
            foreach (var fonts in said.Descendants(W+"rFonts")) fonts.Add(At("hint","eastAsia"));
            said.Add(new XElement(W14+"checkbox",new XElement(W14+"checked",new XAttribute(W14+"val",on ? "1" : "0")),State("checkedState",yes),State("uncheckedState",no)));
            return new(W+"r",said.Element(W+"rPr") is { } own ? new XElement(own) : null,new XElement(W+"t",((char)int.Parse(on ? yes : no,NumberStyles.HexNumber,CultureInfo.InvariantCulture)).ToString()));

            static XElement State(string name,string sign) => new(W14+name,new XAttribute(W14+"val",sign),new XAttribute(W14+"font","MS Gothic"));
        }

        // Word opens no document with an item that has no value, or an empty one.
        static XElement Items(string kind,IReadOnlyList<PdfChoice> choices)
        {
            var list = new XElement(W+kind);
            var (labels,values) = (new HashSet<string>(),new HashSet<string>());
            foreach (var choice in choices)
            {
                string label = Clean(choice.Label), value = Clean(choice.Export ?? choice.Label);
                if (label.Length == 0 || !labels.Add(label)) continue;
                if (value.Length == 0 || !values.Add(value)) values.Add(value = label);
                list.Add(new XElement(W+"listItem",At("displayText",label),At("value",value)));
            }
            return list;
        }

        static string Clean(string text) => FlowRemark.Clean(text).ReplaceLineEndings(" ").Trim();
    }
}
