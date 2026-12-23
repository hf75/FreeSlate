using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// What lies on the cells of a range: notes, threads of comments, links, rules for what they may be given and for how they look, sparklines, phonetic guides, the marks of the error checking.
sealed partial class RangeObject
{
    static void DescribeAttached(VbaTypeBuilder<RangeObject> t)
    {
        t.Method("AddComment([Text]) As Comment", (o, a) =>
        {
            var cell = o.Alone;
            if (a.Has(0) && !a[0].IsText)
                throw ExcelErrors.Failed();
            if (o.NoteHere != null || o.ThreadHere != null)
                throw ExcelErrors.Failed();
            o.Sheet.SetNote(cell.Row, cell.Column, a.Text(0, ""), "");
            return new CommentObject(new RangeObject(o.Sheet, new RangeRef(cell)));
        });
        t.Get("Comment As Comment", o => o.NoteHere is { } note ? CommentObject.Of(o.Sheet, note) : VbaValue.Nothing);
        t.Method("NoteText([Text], [Start], [Length]) As String", (o, a) => o.NoteText(a));
        t.Method("AddCommentThreaded(Text As String) As CommentThreaded", (o, a) =>
        {
            var cell = o.Alone;
            if (o.NoteHere != null || o.ThreadHere != null)
                throw ExcelErrors.Failed();
            return new ThreadObject(o.Sheet.AddComment(cell.Row, cell.Column, a[0].ToText(), o.Excel.UserName), null);
        });
        t.Get("CommentThreaded As CommentThreaded", o => o.ThreadHere is { } thread ? new ThreadObject(thread, null) : VbaValue.Nothing);

        t.Get("Hyperlinks As Hyperlinks", o => new HyperlinksObject(o.Sheet, o));
        t.Get("Validation As Validation", o => new ValidationObject(o));
        t.Get("FormatConditions As FormatConditions", o => new FormatConditionsObject(o));
        t.Get("SparklineGroups As SparklineGroups", o => new SparklineGroupsObject(o));
        t.Get("Errors As Errors", o => new ErrorsObject(o));

        t.Get("Phonetic As Phonetic", o => new PhoneticObject(o));
        t.Get("Phonetics As Phonetics", o => o.Book.DrawsPhonetics ? new PhoneticsObject(o, null) : VbaValue.Nothing);
        // Excel asks the input method for the reading of the texts, of which there is none here.
        t.Method("SetPhonetic", _ => { });
        t.Harmless("SetPhonetic");
    }

    /// <summary>The one cell the range is, a merged one too.</summary>
    /// <exception cref="VbaException">Error 5: it has several (measured).</exception>
    CellRef Alone => Reached is [var area] && (area.IsSingleCell || Sheet.MergedRange(area.Row, area.Column) == area) ? area.First : throw ExcelErrors.Invalid();

    CellNote? NoteHere => Excel.NotesOf(Sheet) is { Count: > 0 } notes && Area.First is var cell ? notes.FirstOrDefault(n => n.Cell == cell) : null;

    CommentThread? ThreadHere => Excel.ThreadsOf(Sheet) is { Count: > 0 } threads && Area.First is var cell ? threads.FirstOrDefault(t => t.Cell == cell) : null;

    /// <summary>
    /// The note's text or a part of it, from a character on and so many: nothing where there is no note. A text given takes the place of these characters, or of all; a cell without a note gets
    /// one, and what is given back is the length of the whole text as a text (all measured).
    /// </summary>
    VbaValue NoteText(VbaArguments a)
    {
        var note = NoteHere;
        var now = note?.Text ?? "";
        var start = Math.Clamp((a.Has(1) ? a[1].ToInt32() : 1) - 1, 0, now.Length);
        var length = Math.Clamp(a.Has(2) ? a[2].ToInt32() : now.Length, 0, now.Length - start);
        if (!a.Has(0))
            return now.Substring(start, length);
        var (cell, text) = (Area.First, a[0].ToText());
        if (note == null)
            Sheet.SetNote(cell.Row, cell.Column, text, "");
        else if (a.Has(1) || a.Has(2))
            Sheet.ReplaceNoteText(cell.Row, cell.Column, start, length, text);
        else
            Sheet.SetNote(cell.Row, cell.Column, text);
        return (NoteHere?.Text ?? "").Length.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }
}
