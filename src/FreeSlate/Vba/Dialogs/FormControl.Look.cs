using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

// What a control looks like, and how it begins from the one that was designed.
sealed partial class FormControl
{
    /// <summary>Colors of the system by their numbers with the highest bit, others as 0x00BBGGRR.</summary>
    internal const int ButtonFace = unchecked((int)0x8000000F), ButtonText = unchecked((int)0x80000012), WindowColor = unchecked((int)0x80000005), WindowText = unchecked((int)0x80000008), WindowFrame = unchecked((int)0x80000006);

    internal int BackColor = ButtonFace, ForeColor = ButtonText, BorderColor = WindowFrame;
    internal int BorderStyle, SpecialEffect, BackStyle = 1, TextAlign = 1, PicturePosition = 7, MousePointer;
    internal bool WordWrap = true, AutoSize, IsLocked, TakesFocusOnClick = true;

    /// <summary>Whether the text of a check box stands behind its box (1) or before it (0).</summary>
    internal int Alignment = 1;

    internal string Caption = "", Accelerator = "", GroupName = "";
    internal VbaPicture? Picture, MouseIcon;
    internal int PictureAlignment = 2, PictureSizeMode;
    internal bool PictureTiling;

    // Those the object model has and nothing is seen of.
    internal bool BordersSuppress;
    internal int ImeMode, DragBehavior, EnterFieldBehavior, HiddenMultiSelect;

    /// <summary>The font of its texts. Programs change it in place, which the control hears.</summary>
    internal VbaFont Font { get; private set; }

    void Listen(VbaFont font) => font.Changed += FontChanged;

    void FontChanged(string property)
    {
        Fitted();
        Show();
    }

    internal void SetBorder(int style, int effect)
    {
        (BorderStyle, SpecialEffect) = (style, effect);
        if (Rows != null && Edit == null)
            (OwnWidth, OwnHeight, IsFitted) = (Width, Height, false);
        // A label with a line around it grows by the line, with an effect it does not (measured).
        if (Kind == VbaControlKind.Label && style != 0)
            Fitted();
    }

    /// <summary>Takes another font: "Set Label1.Font = f" makes its own font like the other, which stay two (measured: changing f later changes nothing here).</summary>
    internal void TakeFont(VbaValue value)
    {
        var font = value.As<VbaFont>() ?? throw VbaErrors.Mismatch();
        ChangeFont(own =>
        {
            (own.Name, own.Size, own.Weight, own.Charset) = (font.Name, font.Size, font.Weight, font.Charset);
            (own.IsItalic, own.IsUnderlined, own.IsStruckThrough) = (font.IsItalic, font.IsUnderlined, font.IsStruckThrough);
        });
    }

    /// <summary>The letter that goes to it together with Alt, as the property gives it: the first of a text.</summary>
    internal static string Letter(string text) => text.Length > 0 ? text[..1] : "";

    /// <summary>
    /// A color as programs give it: 24 bits, one of a palette, or one of the 31 of the system; error 380 for others (measured: -1 and &amp;H80000099 are
    /// refused, &amp;H1000000 is not).
    /// </summary>
    internal static int Color(int value) => value >= 0 && value <= 0x2FFFFFF || (uint)value - 0x80000000u <= 0x1E ? value : throw FormErrors.Refused();

    /// <summary>One of the numbers a property can have; error 380 for others.</summary>
    internal static int Among(int value, params ReadOnlySpan<int> values) => values.Contains(value) ? value : throw FormErrors.Refused();

    /// <summary>A number from 0 to a highest one; error 380 for others.</summary>
    internal static int UpTo(int value, int most) => value >= 0 && value <= most ? value : throw FormErrors.Refused();

    // ---------------------------------------------------------------- from the design

    /// <summary>Takes over what was designed, with all it holds. Nothing is raised.</summary>
    internal void Begin(VbaControl design)
    {
        var from = new Values(design);
        if (Dialog is { Design: not null })
            Designed = design;
        Name = design.Name;
        // A dialog's own texts and places stand with its window.
        if (Kind != VbaControlKind.Form && !design.IsAlone)
        {
            (X, Y) = design.Site!.Pair("Position");
            (Tip, TabStop, IsDefault, IsCancel) = (from.Text("ControlTipText"), from.Yes("TabStop", true), from.Yes("Default"), from.Yes("Cancel"));
            CellSource = from.Text("ControlSource");
            if (Rows != null)
                Rows.Source = from.Text("RowSource");
            TabIndex = design.TabIndex;
        }
        (Tag, HelpTopic) = (from.Text("Tag"), from.Number("HelpContextID"));
        (Width, Height) = design.Kind == VbaControlKind.Other ? (0, 0) : design.Extent;
        Before = (X, Y, Width, Height);
        (OwnWidth, OwnHeight) = (Width, Height);
        IsVisible = Kind == VbaControlKind.Form || design.Visible;
        IsEnabled = design.Enabled;
        (BackColor, ForeColor, BorderColor) = (from.Number("BackColor", BackColor), from.Number("ForeColor", ForeColor), from.Number("BorderColor", BorderColor));
        (BorderStyle, SpecialEffect, BackStyle) = (from.Number("BorderStyle"), from.Number("SpecialEffect"), from.Number("BackStyle", 1));
        (TextAlign, PicturePosition, MousePointer) = (from.Number("TextAlign", Kind == VbaControlKind.CommandButton ? 2 : 1), from.Number("PicturePosition", 7), from.Number("MousePointer"));
        (WordWrap, AutoSize, IsLocked, TakesFocusOnClick, Alignment) = (from.Yes("WordWrap"), from.Yes("AutoSize"), from.Yes("Locked"), from.Yes("TakeFocusOnClick", true), from.Number("Alignment", 1));
        (Caption, Accelerator, GroupName) = (from.Text("Caption"), from.Text("Accelerator"), from.Text("GroupName"));
        (Picture, MouseIcon) = (from.Picture("Picture"), from.Picture("MouseIcon"));
        (PictureAlignment, PictureSizeMode, PictureTiling) = (from.Number("PictureAlignment", 2), from.Number("PictureSizeMode"), from.Yes("PictureTiling"));
        (ImeMode, DragBehavior, EnterFieldBehavior) = (from.Number("IMEMode"), from.Number("DragBehavior"), from.Number("EnterFieldBehavior"));
        if (design.Font is { } font)
        {
            (Font.Name, Font.Size, Font.Weight) = (font.Name, font.Size, font.Weight);
            (Font.IsItalic, Font.IsUnderlined, Font.IsStruckThrough, Font.Charset) = (font.Italic, font.Underline, font.Strikethrough, font.Charset);
        }
        if (Kind is VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.ToggleButton)
            (state, IsTripleState) = (design.Value as bool?, from.Yes("TripleState"));
        Edit?.Begin(from);
        Rows?.Begin(from);
        Bar?.Begin(from);
        View?.Begin(from);
        Tabs?.Begin(design, from);
        foreach (var inner in design.Controls)
        {
            if (inner.Kind != VbaControlKind.Other)
                Take(inner, inner.Kind == VbaControlKind.Page ? Tabs!.Items[Controls.Count] : null, Controls.Count);
        }
    }

    /// <summary>Takes over a control that was designed in this one; a page with its tab.</summary>
    internal FormControl Take(VbaControl design, FormTab? tab = null, int at = -1)
    {
        var control = new FormControl(Site, design.Kind) { Holder = this, Tab = tab };
        Controls.Insert(at < 0 ? Controls.Count : at, control);
        if (Site is Dialog dialog)
            control.Number = dialog.NextNumber();
        control.Begin(design);
        if (tab != null)
            tab.Page = control;
        return control;
    }

    /// <summary>The properties of a designed control with the values it has where the kind has no such property.</summary>
    internal readonly struct Values(VbaControl design)
    {
        public int Number(string name, int other = 0) => design.HasProperty(name) && design[name] is int value ? value : other;

        public double Points(string name) => design.HasProperty(name) && design[name] is double value ? value : 0;

        public bool Yes(string name, bool other = false) => design.HasProperty(name) && design[name] is bool value ? value : other;

        public string Text(string name) => design.HasProperty(name) ? design[name] as string ?? "" : "";

        public VbaPicture? Picture(string name) => design.HasProperty(name) && design[name] is byte[] file && new VbaPicture(file) is { Kind: not 0 } picture ? picture : null;
    }
}
