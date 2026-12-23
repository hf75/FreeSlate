using System.Globalization;
using FreeSlate.Vba.Storage;
using static FreeSlate.Vba.VbaControlKind;

namespace FreeSlate.Vba.Forms;

/// <summary>A property of controls, by its name in their object model.</summary>
/// <param name="Name">"BackColor".</param>
/// <param name="Get">Its value (<see cref="VbaControl"/> says of which types they are).</param>
/// <param name="Set">Gives it another one, or refuses it.</param>
sealed record FormProperty(string Name, Func<VbaControl, object?> Get, Action<VbaControl, object?> Set);

/// <summary>
/// Which properties each kind of control has, and which value of which structure of the file each of them is ([MS-OFORMS] 2.5; the names and
/// numbers are those of the type library of Microsoft Forms). Measured with dialogs of the engine's own that Excel loaded: a program in VBA was told these
/// values, and had errors (438, 394) for the properties a kind does not have here.
/// </summary>
static class FormProperties
{
    /// <summary>The file measures in hundredths of a millimeter, 2540 an inch.</summary>
    const double PerPoint = 2540 / 72.0;

    static readonly Dictionary<(VbaControlKind Kind, bool Alone), (FormProperty[] All, string[] Names)> tables = [];

    static (FormProperty[] All, string[] Names) Of(VbaControl control)
    {
        var key = (control.Kind, control.IsAlone);
        lock (tables)
        {
            if (!tables.TryGetValue(key, out var table))
            {
                var all = List(control.Kind, control.IsAlone).OrderBy(p => p.Name, StringComparer.Ordinal).ToArray();
                tables[key] = table = (all, [.. all.Select(p => p.Name)]);
            }
            return table;
        }
    }

    /// <summary>The names of the properties of a control, in their order.</summary>
    public static string[] Names(VbaControl control) => Of(control).Names;

    public static FormProperty? Find(VbaControl control, string name)
    {
        foreach (var property in Of(control).All)
        {
            if (property.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                return property;
        }
        return null;
    }

    static IEnumerable<FormProperty> List(VbaControlKind kind, bool alone)
    {
        if (!alone)
        {
            yield return new("Name", c => c.Name, (c, v) => c.Name = Text(v));
            foreach (var property in kind switch { Form => Window(), Page => OfPage(), _ => OfSite(kind) })
                yield return property;
        }
        if (kind == Other)
            yield break;
        if (kind is not (Page or Image))
            yield return Color("ForeColor", Data);
        if (kind != Page)
            yield return Color("BackColor", Data);
        if (kind is not (Page or MultiPage))
        {
            yield return Picture("MouseIcon");
            yield return Number("MousePointer", Data, 0, 99);
        }
        foreach (var property in kind switch
                 {
                     Form or VbaControlKind.Frame or Page => Surface(kind),
                     Image => OfImage(),
                     ScrollBar or SpinButton => OfBar(kind),
                     TabStrip or MultiPage => OfTabs(),
                     Label => Lettered(kind).Concat(Labelled()).Concat(Bordered()),
                     CommandButton => Lettered(kind).Concat(Labelled()).Concat(OfButton()),
                     CheckBox or OptionButton or ToggleButton => Lettered(kind).Concat(Labelled()).Concat(OfChoice(kind)),
                     ListBox => Lettered(kind).Concat(Bordered()).Concat(OfText(kind)).Concat(OfList(kind)),
                     ComboBox => Lettered(kind).Concat(Bordered()).Concat(OfText(kind)).Concat(OfField()).Concat(OfList(kind)),
                     _ => Lettered(kind).Concat(Bordered()).Concat(OfText(kind)).Concat(OfField()).Concat(OfTextBox()),
                 })
            yield return property;
    }

    /// <summary>What every control in a dialog has, and the dialog keeps for it.</summary>
    static IEnumerable<FormProperty> OfSite(VbaControlKind kind)
    {
        yield return Words("ControlTipText", Site);
        yield return Words("Tag", Site);
        yield return Bit("Visible", Site, "BitFlags", 1);
        // What the user cannot go to has no topic of help and no stop of the Tab key; a label has a place in its order, for its letter.
        if (kind is not (Label or Image))
        {
            yield return Number("HelpContextID", Site);
            yield return Bit("TabStop", Site, "BitFlags", 0);
        }
        if (kind != Image)
            yield return new("TabIndex", c => c.TabIndex, (c, v) => c.TabIndex = Whole("TabIndex", v));
        yield return new("Left", c => c.Left, (c, v) => c.Left = Real("Left", v));
        yield return new("Top", c => c.Top, (c, v) => c.Top = Real("Top", v));
        yield return new("Width", c => c.Width, (c, v) => c.Width = Real("Width", v));
        yield return new("Height", c => c.Height, (c, v) => c.Height = Real("Height", v));
        if (kind is TextBox or ListBox or ComboBox or CheckBox or OptionButton or ToggleButton or ScrollBar or SpinButton)
            yield return Words("ControlSource", Site);
        if (kind is ListBox or ComboBox)
            yield return Words("RowSource", Site);
        if (kind == CommandButton)
        {
            yield return Only("Default", 2);
            yield return Only("Cancel", 3);
        }
    }

    /// <summary>What a page has beside its surface: most of it is its tab's; of the two texts of a program's own the file has, that of the page counts.</summary>
    static IEnumerable<FormProperty> OfPage()
    {
        yield return new("Accelerator", c => c.Tab.Accelerator, (c, v) => c.Tab.Accelerator = Text(v));
        yield return new("Caption", c => c.Tab.Caption, (c, v) => c.Tab.Caption = Text(v));
        yield return new("ControlTipText", c => c.Tab.ControlTipText, (c, v) => c.Tab.ControlTipText = Text(v));
        yield return Words("Tag", Site);
        yield return new("Enabled", c => c.Tab.Enabled, (c, v) => c.Tab.Enabled = Yes("Enabled", v));
        yield return new("Visible", c => c.Tab.Visible, (c, v) => c.Tab.Visible = Yes("Visible", v));
        yield return Number("TransitionEffect", Transition, 0, 12);
        yield return Number("TransitionPeriod", Transition, 0, 10000);
        static FormRecord Transition(VbaControl page) => page.Transition ??= new FormRecord(FormLayouts.Page);
    }

    /// <summary>What a dialog, a frame and a page have as holders of controls.</summary>
    static IEnumerable<FormProperty> Surface(VbaControlKind kind)
    {
        if (kind != Page)
        {
            // One that names none has the font of new controls.
            yield return new("Font", c => c.Data.Font("Font", c.Encoding) ?? VbaControlFont.Standard, (c, v) => c.Data.SetFont("Font", AsFont(v), c.Encoding));
            foreach (var property in Bordered())
                yield return property;
        }
        if (kind == VbaControlKind.Frame)
        {
            yield return Words("Caption", Data);
            yield return Bit("Enabled", Data, "BooleanProperties", 2);
        }
        yield return Among("Cycle", Data, 0, 2);
        yield return Bits("ScrollBars", Data, "ScrollBars", 0, 3);
        yield return Bits("KeepScrollBarsVisible", Data, "ScrollBars", 2, 3);
        yield return Bits("VerticalScrollBarSide", Data, "ScrollBars", 4, 1);
        foreach (var (field, x, y) in new[] { ("LogicalSize", "ScrollWidth", "ScrollHeight"), ("ScrollPosition", "ScrollLeft", "ScrollTop") })
        {
            yield return new(x, c => Points(c.Data.Pair(field).X), (c, v) => c.Data[field] = (Length(Real(x, v)), c.Data.Pair(field).Y));
            yield return new(y, c => Points(c.Data.Pair(field).Y), (c, v) => c.Data[field] = (c.Data.Pair(field).X, Length(Real(y, v))));
        }
        yield return Number("Zoom", Data, 10, 400);
        foreach (var property in Filled())
            yield return property;
    }

    /// <summary>What a dialog has as a window; most of it stands in a text of its own.</summary>
    static IEnumerable<FormProperty> Window()
    {
        yield return new("Caption", c => Told(c, "Caption"), (c, v) => Of(c)["Caption"] = VbaSource.Quoted(Text(v)));
        yield return new("Tag", c => Told(c, "Tag"), (c, v) => Of(c)["Tag"] = Text(v) is { Length: > 0 } text ? VbaSource.Quoted(text) : null);
        // The form has a bit for being enabled too, as a frame does; for a dialog the text alone counts.
        foreach (var (name, standard) in new[] { ("Enabled", true), ("ShowModal", true), ("RightToLeft", false), ("WhatsThisButton", false), ("WhatsThisHelp", false) })
            yield return new(name, c => Said(c, name, standard), (c, v) => Say(c, name, Yes(name, v), standard));
        yield return new("HelpContextID", c => Counted(c, "HelpContextID"), (c, v) => Of(c)["HelpContextID"] = Whole("HelpContextID", v) is not 0 and var topic ? Written(topic) : null);
        yield return new("StartUpPosition", c => Counted(c, "StartUpPosition"), (c, v) =>
            Of(c)["StartUpPosition"] = Within("StartUpPosition", v, 0, 3) switch { 1 => "1  'CenterOwner", 2 => "2  'CenterScreen", 3 => "3  'Windows Default", _ => null });
        yield return new("Left", c => Counted(c, "ClientLeft") / 20.0, (c, v) => Of(c)["ClientLeft"] = Written((int)Math.Round(Real("Left", v) * 20)));
        yield return new("Top", c => Counted(c, "ClientTop") / 20.0, (c, v) => Of(c)["ClientTop"] = Written((int)Math.Round(Real("Top", v) * 20)));
        yield return new("InsideWidth", c => c.Width, (c, v) => c.Width = Real("InsideWidth", v));
        yield return new("InsideHeight", c => c.Height, (c, v) => c.Height = Real("InsideHeight", v));
        yield return Number("DrawBuffer", Data, 16000, 1048576);

        static VbaFrame Of(VbaControl dialog) => ((VbaForm)dialog).Frame;
        static string Told(VbaControl dialog, string name) => Of(dialog)[name] is { } text ? VbaSource.Unquoted(text) : "";
        static int Counted(VbaControl dialog, string name) => int.TryParse(Of(dialog)[name], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number) ? number : 0;
        static bool Said(VbaControl dialog, string name, bool standard) => Of(dialog)[name] is { } text ? text.Equals("True", StringComparison.OrdinalIgnoreCase) || Counted(dialog, name) != 0 : standard;
        static void Say(VbaControl dialog, string name, bool yes, bool standard) => Of(dialog)[name] = yes == standard ? null : yes ? "-1  'True" : "0   'False";
        static string Written(int number) => number.ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>The picture on a surface.</summary>
    static IEnumerable<FormProperty> Filled()
    {
        yield return Picture("Picture");
        yield return Number("PictureAlignment", Data, 0, 4);
        yield return Among("PictureSizeMode", Data, 0, 1, 3);
        yield return Mark("PictureTiling", "PictureTiling", true);
    }

    static IEnumerable<FormProperty> Bordered()
    {
        yield return Color("BorderColor", Data);
        yield return Number("BorderStyle", Data, 0, 1);
        yield return Among("SpecialEffect", Data, 0, 1, 2, 3, 6);
    }

    static IEnumerable<FormProperty> OfImage()
    {
        yield return Mark("AutoSize", "AutoSize", true);
        yield return Style("BackStyle", 3);
        yield return Switch("Enabled", 1);
        foreach (var property in Bordered().Concat(Filled()))
            yield return property;
    }

    static IEnumerable<FormProperty> OfBar(VbaControlKind kind)
    {
        yield return new("Enabled", c => c.Data.Bit(Many, 1), (c, v) =>
        {
            var on = Yes("Enabled", v);
            c.Data.Set(Many, 1, on);
            c.Data["PrevEnabled"] = c.Data["NextEnabled"] = on ? 1L : 0L;
        });
        yield return Number("Min", Data);
        yield return Number("Max", Data);
        yield return new("Value", c => (int)c.Data.Number("Position"), (c, v) =>
        {
            var (first, last) = ((int)c.Data.Number("Min"), (int)c.Data.Number("Max"));
            c.Data["Position"] = (long)(uint)Within("Value", v, Math.Min(first, last), Math.Max(first, last));
        });
        yield return Number("SmallChange", Data);
        yield return Number("Delay", Data, 0);
        yield return Among("Orientation", Data, -1, 0, 1);
        if (kind == ScrollBar)
        {
            yield return Number("LargeChange", Data);
            yield return new("ProportionalThumb", c => c.Data.Number("ProportionalThumb") != 0, (c, v) => c.Data["ProportionalThumb"] = Yes("ProportionalThumb", v) ? 0xFFFFL : 0L);
        }
    }

    static IEnumerable<FormProperty> OfTabs()
    {
        foreach (var property in Fonts())
            yield return property;
        // For a multipage the bit of its tabs does not count.
        yield return new("Enabled", c => c.PagesRecord != null ? c.PagesRecord["Flags"] == null : c.Data.Bit(Many, 1), (c, v) =>
        {
            if (c.PagesRecord != null)
                c.PagesRecord["Flags"] = Yes("Enabled", v) ? null : true;
            else
                c.Data.Set(Many, 1, Yes("Enabled", v));
        });
        yield return Mark("MultiRow", "MultiRow", true);
        yield return Number("Style", Data, 0, 2);
        yield return Number("TabOrientation", Data, 0, 3);
        yield return Extent("TabFixedWidth");
        yield return Extent("TabFixedHeight");
        yield return new("Value", c => (int)c.Data.Number("ListIndex"), (c, v) =>
        {
            c.Data["ListIndex"] = (long)(uint)Within("Value", v, c.TabList.Count == 0 ? -1 : 0, c.TabList.Count - 1);
            c.ShowFront();
        });
    }

    /// <summary>What all controls with a text of their own have.</summary>
    static IEnumerable<FormProperty> Lettered(VbaControlKind kind)
    {
        foreach (var property in Fonts())
            yield return property;
        yield return Switch("Enabled", 1);
        if (kind != ListBox)
            yield return Style("BackStyle", 3);
        // The object model counts left, center, right; the file left, right, center. The text of a button always stands in its middle.
        if (kind != CommandButton)
            yield return new("TextAlign", c => c.Look!.Number("ParagraphAlign") switch { 2 => 3, 3 => 2, _ => 1 }, (c, v) => c.Look!["ParagraphAlign"] = Within("TextAlign", v, 1, 3) switch { 2 => 3L, 3 => 2L, _ => 1L });
    }

    static IEnumerable<FormProperty> Labelled()
    {
        yield return Words("Caption", Data);
        yield return Letter("Accelerator");
        yield return Picture("Picture");
        yield return new("PicturePosition", c => Math.Max(0, Array.IndexOf(places, c.Data.Number("PicturePosition"))), (c, v) => c.Data["PicturePosition"] = places[Within("PicturePosition", v, 0, places.Length - 1)]);
        yield return Switch("WordWrap", 23);
        yield return Switch("AutoSize", 28);
    }

    /// <summary>What the file has for the places of a picture beside a text, in the order the object model counts them.</summary>
    static readonly long[] places = [0x00020000, 0x00050003, 0x00080006, 0x00000002, 0x00030005, 0x00060008, 0x00060000, 0x00070001, 0x00080002, 0x00000006, 0x00010007, 0x00020008, 0x00040004];

    static IEnumerable<FormProperty> OfButton()
    {
        yield return Switch("Locked", 2);
        yield return Mark("TakeFocusOnClick", "TakeFocusOnClick", false);
    }

    /// <summary>Check boxes, option buttons and toggle buttons.</summary>
    static IEnumerable<FormProperty> OfChoice(VbaControlKind kind)
    {
        yield return Switch("Locked", 2);
        yield return new("Value", c => c.Data.Text("Value") switch { "1" => true, "0" => false, _ => null }, (c, v) => c.Data["Value"] = v == null ? null : Yes("Value", v) ? "1" : "0");
        // The specification says nowhere where this is; it is the number that says of a list how many of its rows may be chosen.
        yield return new("TripleState", c => c.Data.Number("MultiSelect") != 0, (c, v) => c.Data["MultiSelect"] = Yes("TripleState", v) ? 1L : 0L);
        if (kind == ToggleButton)
            yield break;
        yield return new("Alignment", c => c.Data.Bit(Many, 13) ? 0 : 1, (c, v) => c.Data.Set(Many, 13, Within("Alignment", v, 0, 1) == 0));
        yield return Words("GroupName", Data);
        yield return Among("SpecialEffect", Data, 0, 2);
    }

    /// <summary>What a text box, a list box and a combo box share.</summary>
    static IEnumerable<FormProperty> OfText(VbaControlKind kind)
    {
        yield return Switch("Locked", 2);
        if (kind != ComboBox)
            yield return Switch("IntegralHeight", 11);
        yield return Bits("IMEMode", Data, Many, 15, 15, 12);
        // A list in which nothing is chosen has no value.
        yield return new("Value", c => c.Data.Text("Value") is var text && text.Length == 0 && kind == ListBox ? null : text, (c, v) => c.Data["Value"] = Text(v));
        yield return new("Text", c => c.Data.Text("Value"), (c, v) => c.Data["Value"] = Text(v));
        if (kind != TextBox)
            yield break;
        yield return Switch("EnterKeyBehavior", 20);
        yield return Switch("TabKeyBehavior", 22);
    }

    /// <summary>What a text box and a combo box have to write in.</summary>
    static IEnumerable<FormProperty> OfField()
    {
        yield return Switch("AutoSize", 28);
        yield return Switch("AutoTab", 30);
        yield return Switch("AutoWordSelect", 27);
        yield return Style("DragBehavior", 19);
        yield return Style("EnterFieldBehavior", 21);
        yield return Switch("HideSelection", 29);
        yield return Switch("SelectionMargin", 26);
        yield return Number("MaxLength", Data, 0);
        yield return Number("DropButtonStyle", Data, 0, 3);
        yield return Number("ShowDropButtonWhen", Data, 0, 2);
    }

    static IEnumerable<FormProperty> OfTextBox()
    {
        yield return Switch("MultiLine", 31);
        yield return Switch("WordWrap", 23);
        yield return Number("ScrollBars", Data, 0, 3);
        yield return Letter("PasswordChar");
    }

    static IEnumerable<FormProperty> OfList(VbaControlKind kind)
    {
        yield return Short("BoundColumn", 0);
        yield return Short("TextColumn", -1);
        yield return Short("ColumnCount", -1);
        yield return Switch("ColumnHeads", 10);
        yield return new("ColumnWidths", c => c.ColumnWidths, (c, v) => c.ColumnWidths = Text(v));
        yield return Number("ListStyle", Data, 0, 1);
        yield return Number("MatchEntry", Data, 0, 2);
        if (kind == ListBox)
        {
            yield return Number("MultiSelect", Data, 0, 2);
            yield break;
        }
        yield return Extent("ListWidth");
        yield return Short("ListRows", 0);
        yield return Switch("MatchRequired", 12);
        yield return new("Style", c => c.Data.Number("DisplayStyle") == 7 ? 2 : 0, (c, v) => c.Data["DisplayStyle"] = Whole("Style", v) switch { 0 => 3L, 2 => 7L, _ => throw Refused("Style", v) });
    }

    static IEnumerable<FormProperty> Fonts()
    {
        yield return new("Font", c => VbaControlFont.Of(c.Look!), (c, v) => (AsFont(v) ?? throw Refused("Font", null)).Put(c.Look!));
        yield return Part("FontName", f => f.Name, (f, v) => f with { Name = Text(v) });
        yield return Part("FontSize", f => f.Size, (f, v) => f with { Size = Real("FontSize", v) });
        yield return Part("FontWeight", f => f.Weight, (f, v) => f with { Weight = Within("FontWeight", v, 0, 1000) });
        yield return Part("FontBold", f => f.Bold, (f, v) => f with { Bold = Yes("FontBold", v) });
        yield return Part("FontItalic", f => f.Italic, (f, v) => f with { Italic = Yes("FontItalic", v) });
        yield return Part("FontUnderline", f => f.Underline, (f, v) => f with { Underline = Yes("FontUnderline", v) });
        yield return Part("FontStrikethru", f => f.Strikethrough, (f, v) => f with { Strikethrough = Yes("FontStrikethru", v) });
        static FormProperty Part(string name, Func<VbaControlFont, object> get, Func<VbaControlFont, object?, VbaControlFont> with) => new(name, c => get(VbaControlFont.Of(c.Look!)), (c, v) => with(VbaControlFont.Of(c.Look!), v).Put(c.Look!));
    }

    static VbaControlFont? AsFont(object? value) => value as VbaControlFont ?? (value == null ? null : throw Refused("Font", value));

    // ---------------------------------------------------------------- how properties are kept

    /// <summary>The number of a control whose bits are many of its properties.</summary>
    const string Many = "VariousPropertyBits";

    static FormRecord Data(VbaControl control) => control.Data;

    static FormRecord Site(VbaControl control) => control.Site!;

    static FormProperty Color(string name, Func<VbaControl, FormRecord> of) => new(name, c => (int)(uint)of(c).Number(name), (c, v) => of(c)[name] = (long)(uint)Whole(name, v));

    static FormProperty Number(string name, Func<VbaControl, FormRecord> of, int least = int.MinValue, int most = int.MaxValue) =>
        new(name, c => (int)(uint)of(c).Number(name), (c, v) => of(c)[name] = (long)(uint)Within(name, v, least, most));

    /// <summary>A number of 16 bits, less than zero for some.</summary>
    static FormProperty Short(string name, int least) => new(name, c => (int)(short)c.Data.Number(name), (c, v) => c.Data[name] = (long)(ushort)Within(name, v, least, short.MaxValue));

    static FormProperty Among(string name, Func<VbaControl, FormRecord> of, params int[] values) =>
        new(name, c => (int)(uint)of(c).Number(name), (c, v) => of(c)[name] = Array.IndexOf(values, Whole(name, v)) >= 0 ? (long)(uint)Whole(name, v) : throw Refused(name, v));

    static FormProperty Words(string name, Func<VbaControl, FormRecord> of) => new(name, c => of(c).Text(name), (c, v) => of(c)[name] = Text(v));

    static FormProperty Bit(string name, Func<VbaControl, FormRecord> of, string field, int bit) => new(name, c => of(c).Bit(field, bit), (c, v) => of(c).Set(field, bit, Yes(name, v)));

    /// <summary>A number in some bits of another one.</summary>
    static FormProperty Bits(string name, Func<VbaControl, FormRecord> of, string field, int bit, int mask, int most = -1) => new(name, c => (int)(of(c).Number(field) >> bit & mask),
        (c, v) => of(c)[field] = of(c).Number(field) & ~((long)mask << bit) | (long)Within(name, v, 0, most < 0 ? mask : most) << bit);

    /// <summary>One of the control's many bits.</summary>
    static FormProperty Switch(string name, int bit) => Bit(name, Data, Many, bit);

    /// <summary>One of the control's many bits that is told as 0 and 1.</summary>
    static FormProperty Style(string name, int bit) => new(name, c => c.Data.Bit(Many, bit) ? 1 : 0, (c, v) => c.Data.Set(Many, bit, Within(name, v, 0, 1) == 1));

    /// <summary>A bit only one button of a dialog has: the one the Enter key presses, and the one Esc does.</summary>
    static FormProperty Only(string name, int bit) => new(name, c => c.Site!.Bit("BitFlags", bit), (c, v) =>
    {
        if (Yes(name, v) && c.Form is { } dialog)
        {
            foreach (var other in dialog.All.Where(o => o != c && o.Kind == CommandButton))
                other.Site!.Set("BitFlags", bit, false);
        }
        c.Site!.Set("BitFlags", bit, Yes(name, v));
    });

    /// <summary>Something the file says by having it, or by not having it.</summary>
    static FormProperty Mark(string name, string field, bool there) => new(name, c => c.Data[field] != null == there, (c, v) => c.Data[field] = Yes(name, v) == there ? true : null);

    static FormProperty Extent(string name) => new(name, c => Points((int)(uint)c.Data.Number(name)), (c, v) => c.Data[name] = (long)Length(Real(name, v)));

    static FormProperty Picture(string name) => new(name, c => c.Data.Picture(name), (c, v) => c.Data.SetPicture(name, v switch { null => null, byte[] file => file, _ => throw Refused(name, v) }));

    static FormProperty Letter(string name) => new(name, c => c.Data.Number(name) is > 0 and var sign ? ((char)sign).ToString() : "", (c, v) => c.Data[name] = Text(v) is { Length: > 0 } sign ? (long)sign[0] : null);

    // ---------------------------------------------------------------- values

    /// <summary>A measure of the file in points, to the twentieth as Excel tells them: the 1429 that is made of 40.5 points as 40.5 again, the inside of a frame as 161.65.</summary>
    public static double Points(int measure) => Math.Round(measure / PerPoint * 20) / 20;

    public static int Measure(double points) => double.IsFinite(points) && Math.Abs(points) <= 1E6 ? (int)Math.Round(points * PerPoint) : throw new InvalidOperationException("No place in a dialog is that far away.");

    public static int Length(double points) => points >= 0 ? Measure(points) : throw new InvalidOperationException("Nothing in a dialog is smaller than zero.");

    static double Real(string name, object? value) => value switch
    {
        double number => number,
        int number => number,
        float number => number,
        long number => number,
        decimal number => (double)number,
        short number => number,
        byte number => number,
        bool yes => yes ? -1 : 0,
        _ => throw Refused(name, value),
    };

    static int Whole(string name, object? value)
    {
        var number = Math.Round(Real(name, value));
        // Colors of the system are above the largest number of 32 bits with a sign, and programs give them either way.
        return number is >= int.MinValue and <= int.MaxValue ? (int)number : number is > int.MaxValue and <= uint.MaxValue ? (int)(uint)number : throw Refused(name, value);
    }

    static int Within(string name, object? value, int least, int most) => Whole(name, value) is var number && number >= least && number <= most ? number : throw Refused(name, value);

    static bool Yes(string name, object? value) => value is bool yes ? yes : Real(name, value) != 0;

    static string Text(object? value) => value switch
    {
        null => "",
        string text => text,
        IFormattable number => number.ToString(null, CultureInfo.InvariantCulture),
        _ => throw new InvalidOperationException("The property is a text."),
    };

    static InvalidOperationException Refused(string name, object? value) => new($"The property {name} cannot be {(value is IFormattable number ? number.ToString(null, CultureInfo.InvariantCulture) : value ?? "nothing")}.");
}
