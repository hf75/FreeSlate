using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    int controls;

    sealed partial class XlsxSheet
    {
        /// <param name="Kind">What it is called in its part.</param>
        /// <param name="OldKind">What it is called in the older drawing.</param>
        /// <param name="Properties">The attributes of its part.</param>
        /// <param name="Data">What the older drawing says of it alone.</param>
        readonly record struct FormControl(string Kind, string OldKind, string Properties, string Data);

        /// <summary>
        /// A control with its state, from the parts of its object ([MS-XLS] 2.5.140 to 2.5.156). The attributes stand in the
        /// order of the alphabet, as Excel writes them.
        /// </summary>
        FormControl? Control(ArtShape shape, ShapeMarkup shapes)
        {
            var o = shape.Object!;
            var (kind, old) = o.Kind switch
            {
                XlsObject.Button => ("Button", "Button"),
                XlsObject.CheckBox => ("CheckBox", "Checkbox"),
                XlsObject.RadioButton => ("Radio", "Radio"),
                XlsObject.EditBox => ("EditBox", "Edit"),
                XlsObject.Label => ("Label", "Label"),
                XlsObject.DialogBox => ("Dialog", "Dialog"),
                XlsObject.Spinner => ("Spin", "Spin"),
                XlsObject.ScrollBar => ("Scroll", "Scroll"),
                XlsObject.ListBox => ("List", "List"),
                XlsObject.GroupBox => ("GBox", "GBox"),
                XlsObject.DropDown => ("Drop", "Drop"),
                _ => ("", ""),
            };
            if (kind.Length == 0)
                return null;
            var own = new SortedDictionary<string, string>(StringComparer.Ordinal);
            var data = new StringBuilder();
            void Say(string name, string value, string? element = null)
            {
                own[name] = value;
                if (element != null)
                    Tell(element, value);
            }
            void Tell(string element, string? value = null)
            {
                if (value == null)
                    data.Append("<x:").Append(element).Append("/>");
                else
                    data.Append("<x:").Append(element).Append('>').Append(XmlOut.Escape(value, attribute: false)).Append("</x:").Append(element).Append('>');
            }
            static int At(ReadOnlySpan<byte> part, int at) => at + 2 <= part.Length ? BinaryPrimitives.ReadUInt16LittleEndian(part[at..]) : 0;
            static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);
            static string Key(int value) => value is >= 0x20 and < 0xFFFE ? ((char)value).ToString() : "";

            if (shape.Text is { Locked: true } && o.Kind != XlsObject.GroupBox)
                own["lockText"] = "1";
            if (o.Kind is XlsObject.Button or XlsObject.Label && shape.Text is { } caption)
            {
                for (var i = 0; i < 4 && o.Kind == XlsObject.Button; i++)
                {
                    if ((caption.Pressed >> i & 1) != 0)
                        Tell(i switch { 0 => "Default", 1 => "Help", 2 => "Cancel", _ => "Dismiss" });
                }
                if (Key(caption.Key) is { Length: > 0 } pressing)
                    Tell("Accel", Number(pressing[0]));
            }
            if (o.Part(0x12) is { } check)
            {
                if (At(check, 0) is var state and (1 or 2))
                {
                    own["checked"] = state == 1 ? "Checked" : "Mixed";
                    Tell("Checked", Number(state));
                }
                if (Key(At(check, 2)) is { Length: > 0 } key)
                    Tell("Accel", Number(key[0]));
            }
            // The cell the state is written into: of a check box or a radio button in a part of its own, of the others in another.
            if (shapes.Formula(o.Part(0x14) ?? o.Part(0x0E)) is { } link)
                Say("fmlaLink", link, "FmlaLink");
            if (o.Part(0x0C) is { Length: >= 20 } bar)
            {
                int value = (short)At(bar, 4), least = (short)At(bar, 6), most = (short)At(bar, 8), step = (short)At(bar, 10), page = (short)At(bar, 12);
                Say("val", Number(value), "Val");
                Tell("Min", Number(least));
                Tell("Max", Number(most));
                Tell("Inc", Number(step));
                Tell("Page", Number(page));
                if (o.Kind is XlsObject.ScrollBar or XlsObject.Spinner)
                {
                    if (least != 0)
                        own["min"] = Number(least);
                    own["max"] = Number(most);
                    if (step != 1)
                        own["inc"] = Number(step);
                    own["page"] = Number(page);
                    if (At(bar, 14) != 0)
                    {
                        own["horiz"] = "1";
                        Tell("Horiz");
                    }
                }
                // The bar of a list is as wide as Excel 16 has it, whatever the file says (measured).
                Say("dx", o.Kind is XlsObject.ListBox or XlsObject.DropDown ? "22" : Number(At(bar, 16)), "Dx");
            }
            if (o.Part(0x13) is { } list)
                List(list);
            else if ((o.Part(0x12) is { } flat && (At(flat, 6) & 1) != 0) || (o.Part(0x0F) is { } group && (At(group, 4) & 1) != 0) || (o.Part(0x0C) is { } flatBar && (At(flatBar, 18) & 8) != 0))
            {
                own["noThreeD"] = "1";
                Tell("NoThreeD");
            }
            if (o.Part(0x11) is { } radio && At(radio, 2) != 0)
            {
                own["firstButton"] = "1";
                Tell("FirstButton");
            }
            if (o.Part(0x10) is { } edit)
            {
                if (At(edit, 0) is >= 1 and <= 4 and var what)
                {
                    own["editVal"] = what switch { 1 => "integer", 2 => "number", 3 => "reference", _ => "formula" };
                    Tell("VTEdit", Number(what));
                }
                if (At(edit, 2) != 0)
                {
                    own["multiLine"] = "1";
                    Tell("MultiLine");
                }
                if (At(edit, 4) != 0)
                {
                    own["verticalBar"] = "1";
                    Tell("VScroll");
                }
            }
            if (o.Part(0x0F) is { } box && Key(At(box, 0)) is { Length: > 0 } letter)
                Tell("Accel", Number(letter[0]));

            var attributes = new StringBuilder();
            foreach (var (name, value) in own)
                attributes.Append(' ').Append(name).Append("=\"").Append(XmlOut.Escape(value, attribute: true)).Append('"');
            return new FormControl(kind, old, attributes + (items.Length > 0 ? "><itemLst>" + items + "</itemLst></formControlPr>" : "/>"), data.ToString());

            // The lines of a list ([MS-XLS] 2.5.147): where they come from, how many there are, the chosen one, how many may be chosen.
            void List(ReadOnlySpan<byte> part)
            {
                items.Clear();
                var size = At(part, 0);
                var at = 2 + size;
                if (size > 0 && at <= part.Length && shapes.Formula(part[2..at]) is { } range)
                    Say("fmlaRange", range, "FmlaRange");
                int lines = At(part, at), chosen = At(part, at + 2), flags = At(part, at + 4);
                at += 8;
                Say("sel", Number(chosen), "Sel");
                if ((flags & 8) != 0)
                {
                    own["noThreeD"] = "1";
                    Tell("NoThreeD2");
                }
                if (o.Kind == XlsObject.DropDown)
                {
                    var style = At(part, at) & 3;
                    own["dropStyle"] = style switch { 1 => "comboedit", 2 => "simple", _ => "combo" };
                    Tell("SelType", "Single");
                    Tell("LCT", "Normal");
                    Tell("DropStyle", style switch { 1 => "ComboEdit", 2 => "Simple", _ => "Combo" });
                    if (At(part, at + 2) is > 0 and var shown)
                    {
                        if (shown != 8)
                            own["dropLines"] = Number(shown);
                        Tell("DropLines", Number(shown));
                    }
                    if (At(part, at + 4) is > 0 and var least)
                    {
                        own["widthMin"] = Number(least);
                        Tell("WidthMin", Number(least));
                    }
                    at += 6;
                    // The text typed into it: characters, with one more byte where their number is odd.
                    var length = At(part, at);
                    if (length > 0 && at + 3 <= part.Length)
                    {
                        var bytes = 1 + ((part[at + 2] & 1) != 0 ? length * 2 : length);
                        at += 2 + bytes + (bytes & 1);
                    }
                    else
                        at += length > 0 ? 3 : 2;
                }
                else
                {
                    var several = flags >> 4 & 3;
                    if (several != 0)
                        own["seltype"] = several == 1 ? "multi" : "extended";
                    Tell("SelType", several switch { 1 => "Multi", 2 => "Extend", _ => "Single" });
                    if ((flags & 2) != 0)
                        Lines(part, lines, ref at);
                    if (several != 0)
                    {
                        var marked = new List<int>();
                        for (var i = 0; i < lines && at + i < part.Length; i++)
                        {
                            if (part[at + i] != 0)
                                marked.Add(i + 1);
                        }
                        if (marked.Count > 0)
                            Say("multiSel", string.Join(",", marked), "MultiSel");
                    }
                    Tell("LCT", "Normal");
                }
            }

            void Lines(ReadOnlySpan<byte> part, int count, ref int at)
            {
                for (var i = 0; i < count && at + 3 <= part.Length; i++)
                {
                    var length = At(part, at);
                    var wide = (part[at + 2] & 1) != 0;
                    at += 3;
                    var bytes = Math.Min(wide ? length * 2 : length, part.Length - at);
                    var text = wide ? Encoding.Unicode.GetString(part.Slice(at, bytes & ~1)) : Encoding.Latin1.GetString(part.Slice(at, bytes));
                    at += bytes;
                    items.Append("<item val=\"").Append(XmlOut.Escape(XString.Encode(text), attribute: true)).Append("\"/>");
                    Tell("ListItem", text);
                }
            }
        }

        readonly StringBuilder items = new();

        /// <summary>The controls of the sheet, each with a part of its own; the element of the sheet's part, or nothing.</summary>
        string Controls()
        {
            // Those of a dialog stand in the older drawing alone (measured).
            if (sheet.Dialog)
                return "";
            var actives = ActiveControls();
            var markup = new StringBuilder();
            ShapeMarkup? shapes = null;
            foreach (var shape in Shapes)
            {
                if (shape.Anchor is not { } anchor || RoleOf(shape) != Role.Control)
                    continue;
                shapes ??= new ShapeMarkup(owner, index, "xdr", (_, _, _) => "");
                items.Clear();
                if (Control(shape, shapes) is not { } control)
                    continue;
                var name = "ctrlProp" + (++owner.controls).ToString(CultureInfo.InvariantCulture) + ".xml";
                owner.Entry("xl/ctrlProps/" + name, XmlOut.Declaration + "<formControlPr xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" objectType=\"" + control.Kind + "\"" + control.Properties);
                owner.Override("/xl/ctrlProps/" + name, "application/vnd.ms-excel.controlproperties+xml");
                var id = Relationship(OfficeRelationships + "/ctrlProp", "../ctrlProps/" + name);
                var o = shape.Object!;
                var macro = shapes.Macro(shape);
                markup.Append("<mc:AlternateContent><mc:Choice Requires=\"x14\"><control shapeId=\"").Append(shape.Id)
                    .Append("\" r:id=\"").Append(id).Append("\" name=\"").Append(XmlOut.Escape(ShapeMarkup.NameOf(shape), attribute: true)).Append("\"><controlPr").Append(ObjectFlags(o)).Append(" autoPict=\"0\"")
                    .Append(macro.Length > 0 ? " macro=\"" + macro + "\"" : "").Append(Described(shape)).Append('>').Append(Placed(anchor)).Append("</controlPr></control></mc:Choice></mc:AlternateContent>");
            }
            // With an ActiveX control among them, which versions before Excel 2010 know too, the list stands for all to read.
            if (actives.Length > 0)
                return "<controls" + ObjectNamespaces + ">" + actives + markup + "</controls>";
            return markup.Length == 0 ? "" : "<mc:AlternateContent" + ObjectNamespaces + "><mc:Choice Requires=\"x14\"><controls>" + markup + "</controls></mc:Choice></mc:AlternateContent>";
        }
    }
}
