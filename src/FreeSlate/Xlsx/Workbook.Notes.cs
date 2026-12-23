namespace FreeSlate;

// Notes of old turned into threads of comments.
public sealed partial class Workbook
{
    /// <summary>
    /// Makes a thread of comments of every note, as Excel's command "Convert to Comments" does it for the whole workbook: its text begins the thread, who wrote it is the thread's author. A picture or a
    /// format of the note is lost.
    /// </summary>
    public void ConvertNotes()
    {
        foreach (var sheet in sheets.Where(s => s.HasCells))
        {
            var there = sheet.Comments.Select(t => t.Cell).ToHashSet();
            foreach (var note in sheet.Notes.Where(n => !there.Contains(n.Cell)).ToArray())
            {
                sheet.RemoveNote(note.Cell.Row, note.Cell.Column);
                var text = note.Text.Trim();
                // The name of the author stands in most notes as their first line.
                if (note.Author is { Length: > 0 } author && text.StartsWith(author + ":", StringComparison.Ordinal))
                    text = text[(author.Length + 1)..].Trim();
                if (text.Length > 0)
                    sheet.AddComment(note.Cell.Row, note.Cell.Column, text, note.Author is { Length: > 0 } name ? name : "Author");
            }
        }
    }
}
