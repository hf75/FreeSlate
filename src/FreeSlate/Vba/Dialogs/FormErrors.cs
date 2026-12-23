namespace FreeSlate.Vba.Dialogs;

/// <summary>The errors of the forms library beside those of the language, by the numbers Excel's programs are told (measured).</summary>
static class FormErrors
{
    /// <summary>A value a property cannot have: "Invalid property value".</summary>
    public const int BadValue = 380;

    /// <summary>A row that is not there.</summary>
    public const int BadIndex = 381;

    /// <summary>A property the control has no use for is set or read: that of a toggle button for the side of its text.</summary>
    public const int NotSettable = 387, NotReadable = 394;

    /// <summary>What only the control with the focus can say.</summary>
    public const int NeedsFocus = 2185;

    /// <summary>The control cannot have the focus.</summary>
    public const int CannotFocus = 2110;

    /// <summary>An argument that means nothing: a name no control has, a place no row can have.</summary>
    public const int BadArgument = unchecked((int)0x80070057);

    /// <summary>A value of a kind a list cannot take.</summary>
    public const int BadType = unchecked((int)0x80020005);

    /// <summary>A class of controls nobody knows.</summary>
    public const int NoClass = unchecked((int)0x800401F3);

    /// <summary>A list that is filled from cells cannot be changed.</summary>
    public const int Bound = 70, BoundTo = unchecked((int)0x80004005);

    /// <summary>The dialog was unloaded.</summary>
    public const int Gone = unchecked((int)0x80010007);

    public static VbaException Refused() => new(BadValue, "Invalid property value.");

    public static VbaException Raise(int number) => new(number, number switch
    {
        BadValue => "Invalid property value.",
        BadIndex => "Invalid property array index.",
        NeedsFocus => "The control must have the focus to tell this: set it by the SetFocus method first.",
        CannotFocus => "The focus cannot go to the control: it is hidden, cannot be used, or is of a type that has none.",
        BadArgument => "Invalid argument.",
        BadType => "Type mismatch.",
        NoClass => "Invalid class string.",
        Bound => "Permission denied.",
        BoundTo => "Unspecified error.",
        Gone => "Automation error: the dialog is unloaded.",
        _ => null,
    });
}
