using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

// The texts of notes, whose pieces have fonts of their own as those of cells do.
public sealed partial class Worksheet
{
    /// <summary>
    /// The font Excel gives the text of a new note that a program or a macro makes: bold, as the name of the author, which Excel itself puts before the text people
    /// enter (measured in a hidden Excel; one on a desktop of its own does not know the fonts of Windows' windows and leaves the letters light).
    /// </summary>
    internal static readonly CellFont NoteFont = new() { Name = "Segoe UI", Size = 9, Bold = true, Color = new StyleColor(ColorKind.Indexed, 81), Family = 2 };

    /// <summary>The pieces of the text of a cell's note, each in its font; none for a cell without a note.</summary>
    public IReadOnlyList<RichTextRun> NoteRuns(int row, int column)
    {
        Check(row, column);
        Load();
        if (CommentEdits.Notes(this, new RangeRef(row, column, row, column)) is not [{ Comment: var comment }, ..] || comment.Elements().FirstOrDefault(e => e.Name.LocalName == "text") is not { } text)
            return [];
        return new RichText(CommentEdits.Text(comment), string.Concat(text.Elements().Select(e => e.ToString(SaveOptions.DisableFormatting)))).Runs(NoteFont, Workbook.Styles.DefaultFont);
    }

    /// <summary>Gives a cell's note, or a new one, a text made of pieces, each in its font.</summary>
    public void SetNoteRuns(int row, int column, IReadOnlyList<RichTextRun> runs)
    {
        ArgumentNullException.ThrowIfNull(runs);
        Check(row, column);
        Formattable("objects");
        CommentEdits.Set(this, new CellRef(row, column), runs);
        Touch();
    }

    /// <summary>Puts characters in the place of others in the text of a cell's note: all others keep their fonts, the new ones have that of the first they replace or of the one before them.</summary>
    /// <param name="start">Where the new characters go, from 0.</param>
    /// <param name="length">How many characters they replace.</param>
    public void ReplaceNoteText(int row, int column, int start, int length, string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        var runs = Noted(row, column);
        var all = runs.Sum(run => run.Text.Length);
        ArgumentOutOfRangeException.ThrowIfNegative(start);
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(start, all);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(length, all - start);
        SetNoteRuns(row, column, all == 0 ? [new RichTextRun(text, runs.Count > 0 ? runs[0].Font : NoteFont)] : Replaced(runs, start, length, text));
    }

    /// <summary>Changes the font of some characters of the text of a cell's note.</summary>
    /// <param name="start">The first of the characters, from 0.</param>
    /// <param name="length">How many they are; those beyond the text's end do not count.</param>
    /// <param name="change">What of the font changes; a change of anything else is refused (<see cref="ArgumentException"/>).</param>
    public void FormatNoteText(int row, int column, int start, int length, FormatChange change)
    {
        ArgumentNullException.ThrowIfNull(change);
        ArgumentOutOfRangeException.ThrowIfNegative(start);
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        change.Check();
        if ((change.Parts & ~FormatParts.Font) != 0)
            throw new ArgumentException("Characters of a text have a font of their own, but no number format, fill, lines, alignment or protection.", nameof(change));
        var runs = Noted(row, column);
        var end = Math.Min((long)start + length, runs.Sum(run => (long)run.Text.Length));
        if (start < end && change.Parts != FormatParts.None)
            SetNoteRuns(row, column, Pieces(runs, start, (int)(end - start), run => [run with { Font = Workbook.Styles.WithChange(run.Font, change) }]));
    }

    IReadOnlyList<RichTextRun> Noted(int row, int column) =>
        Note(row, column) != null ? NoteRuns(row, column) : throw new InvalidOperationException($"The cell {new CellRef(row, column)} has no note.");
}
