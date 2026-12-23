namespace FreeSlate.Xlsx;

/// <summary>
/// What stands before the pieces of the notes Excel prints at the end of a sheet, and before the numbers of its pages in
/// the preview of the page breaks. German: measured. English: as Microsoft's articles name them (a note, a comment, a
/// reply; Page 1), not measured. The other languages say them in English.
/// </summary>
/// <param name="Cell">Before the cell's name.</param>
/// <param name="Note">Before a note's text.</param>
/// <param name="Comment">Before the first comment of a thread.</param>
/// <param name="Reply">Before the others.</param>
sealed record NoteWords(string Cell, string Note, string Comment, string Reply);

sealed partial class Language
{
    static readonly NoteWords englishNotes = new("Cell:", "Note:", "Comment:", "Reply:"), germanNotes = new("Zelle:", "Hinweis:", "Kommentar:", "Antwort:");

    /// <summary>What Excel says before notes it prints on pages of their own.</summary>
    public NoteWords NotesPrinted => Name == "de" ? germanNotes : englishNotes;
}
