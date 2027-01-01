namespace FreeSlate;

// Whether there is anything to save.
public sealed partial class Workbook
{
    (int Changes, int Revision, int Sheets, int Writes, int Styles)? savedAt = (0, 0, 0, 0, 0);

    /// <summary>Counts what changes beside cells: names, settings, the workbook's part.</summary>
    int changes;

    /// <summary>
    /// Whether nothing was changed since the workbook was read, made or saved: a program asks its user before it closes one of which this is false. <see cref="Save(string, string?)"/> sets it; a program that writes the bytes of
    /// <see cref="ToArray(string?)"/> to a file sets it itself. Another sheet in front, other cells selected and the results of a calculation are no change (measured), another look of the window (its grid lines) is.
    /// </summary>
    public bool Saved
    {
        get => savedAt == Stamp;
        set
        {
            // Saved with a change, it is another workbook than the one that was opened.
            isOther |= value && !Saved;
            savedAt = value ? Stamp : null;
        }
    }

    bool isOther;

    /// <summary>Whether the workbook is still the one that was opened, as its signatures have it.</summary>
    internal bool IsAsOpened => Saved && !isOther;

    /// <summary>What counts on with every change.</summary>
    internal (int, int, int, int, int) Stamp => (changes, Revision, SheetsVersion, Parts.Writes, styles?.Version ?? 0);

    /// <summary>Does something that is no change to whoever asks whether the workbook was saved.</summary>
    internal void Quietly(Action change)
    {
        var saved = Saved;
        change();
        if (saved)
            savedAt = Stamp;
    }
}
