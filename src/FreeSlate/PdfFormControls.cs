namespace FreeSlate;

/// <summary>What the edge of a box in a form looks like.</summary>
public enum PdfFieldBorder { Solid, Dashed, Beveled, Inset, Underline }

/// <summary>Where a box of a form can be seen.</summary>
public enum PdfFieldVisibility { Everywhere, Hidden, ScreenOnly, PrintOnly }

/// <summary>What stands in a box that is checked.</summary>
public enum PdfCheckMark { Check, Circle, Cross, Diamond, Square, Star }

/// <summary>How the caption and the picture of a push button stand to each other.</summary>
public enum PdfButtonLayout { CaptionOnly, PictureOnly, CaptionBelow, CaptionAbove, CaptionRight, CaptionLeft, CaptionOver }

/// <summary>A box on a page that belongs to a field of the form: the place where a value is entered. Boxes with the same
/// name belong to the same field and show the same value. All places are in points from the upper left corner of the page
/// as it is displayed.</summary>
/// <param name="Name">The name of the field. Dots divide it into groups: <c>address.street</c>.</param>
/// <param name="Area">Where the box is on the page.</param>
public abstract record PdfFormControl(string Name,PdfViewBox Area)
{
    private protected PdfFormControl(string name,PdfViewBox area,uint? color,uint? fill,PdfFieldBorder border = PdfFieldBorder.Solid) : this(name,area) =>
        (Color,Fill,Border) = (color,fill,border);

    /// <summary>What the field is for. Programs show it beside the pointer and read it aloud.</summary>
    public string Description { get; init; } = "";

    /// <summary>Whether nobody can change the value. Scripts still can.</summary>
    public bool ReadOnly { get; init; }

    /// <summary>Whether the form is not to be sent without a value.</summary>
    public bool Required { get; init; }

    /// <summary>Whether the value goes along when the form is sent.</summary>
    public bool Exported { get; init; } = true;

    /// <summary>What the text looks like. With a size of zero it is as large as fits. Font, size, bold, italic, color and
    /// the alignment left, center or right count here.</summary>
    public PdfTextFormat Format { get; init; } = new() { Size = 0 };

    /// <summary>The color behind the value as 0xRRGGBB, none without one.</summary>
    public uint? Fill { get; init; }

    /// <summary>The color of the edge as 0xRRGGBB, no edge without one.</summary>
    public uint? Color { get; init; }

    /// <summary>The width of the edge.</summary>
    public double Width { get; init; } = 1;
    public PdfFieldBorder Border { get; init; }

    /// <summary>The lengths of the dashes and gaps of a dashed edge, 3 points each without a list.</summary>
    public IReadOnlyList<double>? Dashes { get; init; }

    /// <summary>How far the value is turned clockwise: 0, 90, 180 or 270 degrees.</summary>
    public int Rotation { get; init; }
    public PdfFieldVisibility Visibility { get; init; }

    /// <summary>Whether programs keep people from moving or deleting the box.</summary>
    public bool Locked { get; init; }

    /// <summary>The page the box is on, zero if it is not in a document yet.</summary>
    public int Page { get; internal init; }

    // The place in the list of annotations of the page.
    internal int Index { get; init; } = -1;

    /// <summary>The box as the document has it.</summary>
    internal PdfViewBox Bounds { get; init; }
}

/// <summary>A field for text.</summary>
/// <inheritdoc/>
public sealed record PdfTextField(string Name,PdfViewBox Area) : PdfFormControl(Name,Area)
{
    public string Value { get; init; } = "";

    /// <summary>What the field gets when the form is reset.</summary>
    public string Default { get; init; } = "";

    /// <summary>Whether the text can have several lines.</summary>
    public bool Multiline { get; init; }

    /// <summary>Whether what is typed is not shown. The value of such a field is never saved.</summary>
    public bool Password { get; init; }

    /// <summary>How many characters the text can have at most, any number without one.</summary>
    public int? MaxLength { get; init; }

    /// <summary>Whether every character stands in a cell of its own. There are as many as <see cref="MaxLength"/> says.</summary>
    public bool Comb { get; init; }

    /// <summary>Whether more can be typed than the box can show.</summary>
    public bool Scrolls { get; init; } = true;
    public bool SpellChecked { get; init; } = true;

    /// <summary>What is done with the value: a number format, a sum of other fields and the like.</summary>
    public PdfFieldScripts Scripts { get; init; } = new();
}

/// <summary>A box that can be checked. Several with the same name and different values for <see cref="Export"/> exclude
/// each other.</summary>
/// <inheritdoc/>
public sealed record PdfCheckBox(string Name,PdfViewBox Area) : PdfFormControl(Name,Area,0,null)
{
    public bool Checked { get; init; }

    /// <summary>Whether it is checked once the form is reset.</summary>
    public bool CheckedByDefault { get; init; }

    /// <summary>The value of the field when this box is checked. It is "Off" when none is.</summary>
    public string Export { get; init; } = "Yes";
    public PdfCheckMark Mark { get; init; }
}

/// <summary>One of the buttons of a field of which only one can be selected.</summary>
/// <param name="Export">The value of the field when this button is selected. It is "Off" when none is.</param>
/// <inheritdoc/>
public sealed record PdfRadioButton(string Name,PdfViewBox Area,string Export) : PdfFormControl(Name,Area,0,null)
{
    public bool Selected { get; init; }

    /// <summary>Whether it is selected once the form is reset.</summary>
    public bool SelectedByDefault { get; init; }
    public PdfCheckMark Mark { get; init; } = PdfCheckMark.Circle;

    /// <summary>Whether clicking the selected button leaves it selected. One of the buttons has to be from the start.</summary>
    public bool AlwaysOne { get; init; }

    /// <summary>Whether buttons with the same value go on and off together.</summary>
    public bool InUnison { get; init; }
}

/// <summary>One of the things to choose from in a list.</summary>
/// <param name="Label">What is shown.</param>
/// <param name="Export">What the value of the field is then, the label without one.</param>
public sealed record PdfChoice(string Label,string? Export = null)
{
    public static implicit operator PdfChoice(string label) => new(label);

    internal string Value => Export ?? Label;
}

/// <summary>A field with a list that opens.</summary>
/// <inheritdoc/>
public sealed record PdfComboBox(string Name,PdfViewBox Area,IReadOnlyList<PdfChoice> Choices) : PdfFormControl(Name,Area)
{
    /// <summary>What is chosen, as <see cref="PdfChoice.Export"/> says it, or what was typed. Empty without a choice.</summary>
    public string Value { get; init; } = "";

    /// <summary>What is chosen once the form is reset.</summary>
    public string Default { get; init; } = "";

    /// <summary>Whether something else can be typed.</summary>
    public bool Editable { get; init; }

    /// <summary>Whether the choices stand in the order of the alphabet.</summary>
    public bool Sorted { get; init; }

    /// <summary>Whether a choice holds at once, not only when the field is left.</summary>
    public bool CommitsAtOnce { get; init; }
    public bool SpellChecked { get; init; } = true;

    /// <inheritdoc cref="PdfTextField.Scripts"/>
    public PdfFieldScripts Scripts { get; init; } = new();
}

/// <summary>A field with a list that is always open.</summary>
/// <inheritdoc/>
public sealed record PdfListBox(string Name,PdfViewBox Area,IReadOnlyList<PdfChoice> Choices) : PdfFormControl(Name,Area)
{
    /// <summary>What is chosen, as <see cref="PdfChoice.Export"/> says it.</summary>
    public IReadOnlyList<string> Values { get; init; } = [];

    /// <summary>What is chosen once the form is reset.</summary>
    public IReadOnlyList<string> Defaults { get; init; } = [];

    /// <summary>Whether several can be chosen.</summary>
    public bool Several { get; init; }

    /// <inheritdoc cref="PdfComboBox.Sorted"/>
    public bool Sorted { get; init; }

    /// <inheritdoc cref="PdfComboBox.CommitsAtOnce"/>
    public bool CommitsAtOnce { get; init; }
}

/// <summary>A button that does something.</summary>
/// <inheritdoc/>
public sealed record PdfPushButton(string Name,PdfViewBox Area) : PdfFormControl(Name,Area,0x808080,0xd4d0c8,PdfFieldBorder.Beveled)
{
    public string Caption { get; init; } = "";

    /// <summary>What happens on a click.</summary>
    public PdfTarget? Target { get; init; }

    /// <summary>A picture on the button (PNG, JPEG, GIF, BMP, TIFF or the first page of a PDF). It is not read back: null for a button of a
    /// document, and null leaves the one that is there. <see cref="Layout"/> decides whether it is shown.</summary>
    public byte[]? Picture { get; init; }
    public PdfButtonLayout Layout { get; init; }
}

/// <summary>A place for a digital signature. It can have an area of the size zero, the signature is not seen then.</summary>
/// <inheritdoc/>
public sealed record PdfSignatureField(string Name,PdfViewBox Area) : PdfFormControl(Name,Area)
{
    /// <summary>Whether somebody has signed there.</summary>
    public bool Signed { get; internal init; }

    /// <summary>The fields nobody can change any more after a signature there: these, or all but these with
    /// <see cref="LocksOthers"/>. Null for none.</summary>
    public IReadOnlyList<string>? Locks { get; init; }

    /// <summary>Whether <see cref="Locks"/> names the fields that can still be changed. With an empty list a signature
    /// locks all fields.</summary>
    public bool LocksOthers { get; init; }
}

/// <summary>A box of a kind this library does not know. It can be moved and deleted.</summary>
public sealed record PdfOtherControl : PdfFormControl
{
    internal PdfOtherControl(string name,PdfViewBox area,string type) : base(name,area) => Type = type;

    /// <summary>What the file calls the type of the field, empty without one.</summary>
    public string Type { get; }
}
