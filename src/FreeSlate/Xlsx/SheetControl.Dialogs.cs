using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx;

// What controls say on dialog sheets, whose macros the program runs that shows them as dialogs.
public sealed partial class SheetControl
{
    /// <summary>Whether the button is the one the Enter key presses.</summary>
    public bool IsDefault { get => Says("Default"); set => Say("Default", value, ControlKind.Button); }

    /// <summary>Whether the button is the one the Esc key presses, which ends the dialog without its result.</summary>
    public bool IsCancel { get => Says("Cancel"); set => Say("Cancel", value, ControlKind.Button); }

    /// <summary>Whether the button ends the dialog.</summary>
    public bool Dismisses { get => Says("Dismiss"); set => Say("Dismiss", value, ControlKind.Button); }

    /// <summary>Whether the button is the one the F1 key presses.</summary>
    public bool IsHelp { get => Says("Help"); set => Say("Help", value, ControlKind.Button); }

    /// <summary>Whether an edit box takes more than one line.</summary>
    public bool MultiLine { get => Says("MultiLine"); set => Say("MultiLine", value, ControlKind.EditBox); }

    /// <summary>Whether an edit box has a scroll bar at its right.</summary>
    public bool HasScrollBar { get => Says("VScroll"); set => Say("VScroll", value, ControlKind.EditBox); }

    /// <summary>Whether an edit box shows a sign for each letter that is typed, as one for a password does.</summary>
    public bool HidesText { get => Says("SecretEdit"); set => Say("SecretEdit", value, ControlKind.EditBox); }

    /// <summary>The letter that leads to the control together with the Alt key; null for none.</summary>
    public char? Accelerator
    {
        get => int.TryParse(Kept.Shape?.Field("Accel"), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var code) && code is > 0 and <= char.MaxValue ? (char)code : null;
        set => Change(kept =>
        {
            kept.Shape?.Set("Accel", value is { } letter ? [Int(letter)] : null);
            kept.Changed("legacy");
        });
    }

    bool Says(string name) => Kept.Shape is { } shape && shape.Field(name) != null && shape.Flag(name, true);

    void Say(string name, bool value, ControlKind kind)
    {
        Only("such setting", kind);
        Change(kept =>
        {
            kept.Shape?.Set(name, value ? [""] : null);
            kept.Changed("legacy");
        });
    }
}
