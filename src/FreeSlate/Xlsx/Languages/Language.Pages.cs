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

    /// <summary>A page's name in the preview of the page breaks. German measured; the others are the languages' words for a page.</summary>
    public string PageNumbered(int number) => Name switch
    {
        "de" => "Seite ", "es" or "pt" or "pt-BR" => "P\u00E1gina ", "it" or "nl" => "Pagina ", "sv" => "Sida ", "da" or "nb" => "Side ", "fi" => "Sivu ", "pl" => "Strona ",
        "ru" => "\u0421\u0442\u0440\u0430\u043D\u0438\u0446\u0430 ", "tr" => "Sayfa ", _ => "Page ",
    } + number.ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>The gray words of the page layout: where a page has no header, where it has no footer, and where no cell is. German measured, English after Microsoft's articles.</summary>
    public (string Header, string Footer, string Data) PageHints => Name == "de"
        ? ("Kopfzeile hinzuf\u00FCgen", "Fu\u00DFzeile hinzuf\u00FCgen", "Klicken Sie hier, um Daten hinzuzuf\u00FCgen") : ("Add header", "Add footer", "Click to add data");

    /// <summary>What Excel says before notes it prints on pages of their own.</summary>
    public NoteWords NotesPrinted => Name == "de" ? germanNotes : englishNotes;
}
