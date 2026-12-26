using FreeSlate.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The notes and comments of a sheet that prints them after its cells (pageSetup cellComments="atEnd"), on pages of their
/// own (measured with n-notes-end):
/// <list type="bullet">
/// <item>They stand cell by cell, row after row, those of hidden cells and far outside the used ones too; where the sheet
/// has a print area, only those of the cells in it. A sheet that holds nothing else prints them alone.</item>
/// <item>The cell's name comes first, then the note's text or a thread's comments with who wrote each and when; a blank
/// line parts them from the next cell's. The words before them share a column as wide as the widest, at its right end, and the lines of
/// a text break at the right margin.</item>
/// <item>Everything is in the workbook's default font, at the scale the sheet prints at. A page takes the lines that begin
/// above its bottom margin; a blank line does not begin a page.</item>
/// <item>The pages are the sheet's: they are numbered on, with its headers and footers, but have neither headings nor lines
/// nor a place in the middle.</item>
/// <item>Of a text those lines print that begin within its first 10,000 pixels, nearly two pages: 83 in Calibri of 11
/// points, 134 at 60 percent, 44 at 200.</item>
/// </list>
/// </summary>
static class NotePages
{
    /// <summary>How many pixels of a text print.</summary>
    const int LongestText = 10000;

    /// <summary>A line of a page: the word before it, or none, and its text.</summary>
    public readonly record struct Line(string Label, string Text)
    {
        public bool IsBlank => Label.Length == 0 && Text.Length == 0;
    }

    /// <summary>Adds the pages of a sheet's notes to those of its cells.</summary>
    public static void Add(SheetPrint print)
    {
        if (print.Settings.Notes != PrintedNotes.AtEnd)
            return;
        var sheet = print.Sheet;
        var words = sheet.Workbook.Culture.Language.NotesPrinted;
        var pieces = new List<(CellRef Cell, List<(string Label, string Text)> Lines)>();
        bool Printed(CellRef cell) => print.Settings.Areas.Count == 0 || print.Settings.Areas.Exists(a => a.Contains(cell.Row, cell.Column));
        foreach (var note in sheet.Notes)
        {
            if (Printed(note.Cell))
                pieces.Add((note.Cell, [(words.Note, Plain(note.Text))]));
        }
        foreach (var (id, cell) in CommentThreads.All(sheet))
        {
            if (Printed(cell) && CommentThreads.Read(sheet, id) is { } thread)
                pieces.Add((cell, [.. thread.Comments.Select((c, k) => (k == 0 ? words.Comment : words.Reply, $"{c.Author}\n{Plain(c.Text)}\n{When(sheet.Workbook.Culture, c.Date)}"))]));
        }
        if (pieces.Count == 0)
            return;
        var labels = Column(print, words);
        var room = print.PageWidth - print.Left - print.Right - labels;
        var pitch = Pitch(print);
        var lines = new List<Line>();
        foreach (var (cell, texts) in pieces.OrderBy(p => p.Cell))
        {
            lines.Add(new Line(words.Cell, cell.ToString()));
            foreach (var (label, text) in texts)
            {
                var broken = Broken(print, text, room);
                for (var k = 0; k < broken.Count && k * pitch < LongestText; k++)
                    lines.Add(new Line(k == 0 ? label : "", broken[k]));
            }
            lines.Add(new Line("", ""));
        }
        var most = Math.Max(1, (int)Math.Ceiling((print.PageHeight - print.Top - print.Bottom) / (double)pitch));
        for (var at = 0; at < lines.Count;)
        {
            if (lines[at].IsBlank)
            {
                at++;
                continue;
            }
            var count = Math.Min(most, lines.Count - at);
            print.Pages.Add(new PrintPage(print, 0, new Span(0, -1, false), new Span(0, -1, false)) { Notes = lines.GetRange(at, count) });
            at += count;
        }
    }

    /// <summary>A text as its lines are printed: a tab takes no room.</summary>
    static string Plain(string text) => text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Replace("\t", "", StringComparison.Ordinal);

    /// <summary>The date and the time of a comment, as headers show both.</summary>
    static string When(Culture culture, DateTime date)
    {
        var job = new PrintJob("", "", date, culture);
        return job.Date() + " " + job.Time();
    }

    static CellFont Font(SheetPrint print) => print.Sheet.Workbook.Styles.DefaultFont;

    /// <summary>How far the lines are apart: a line of the default font in the size it prints in.</summary>
    public static int Pitch(SheetPrint print)
    {
        var font = Font(print);
        return PrintMetrics.PrinterLine(print.Sheet.Workbook.Faces.Font(print.FontName, font.Family, font.Bold, font.Italic).Data, print.FontPixels(font.Size));
    }

    /// <summary>How wide the column of the words before the texts is, a blank behind each: as the widest of those a sheet's pages may have.</summary>
    static int Column(SheetPrint print, NoteWords words)
    {
        var threads = CommentThreads.All(print.Sheet).Count > 0;
        string[] all = threads ? print.Sheet.Notes.Count > 0 ? [words.Cell, words.Note, words.Comment, words.Reply] : [words.Cell, words.Comment, words.Reply] : [words.Cell, words.Note];
        return all.Max(w => Width(print, w + " "));
    }

    public static int Column(SheetPrint print) => Column(print, print.Sheet.Workbook.Culture.Language.NotesPrinted);

    /// <summary>How wide the blank behind the words before the texts is.</summary>
    public static int Blank(SheetPrint print) => Width(print, " ");

    static int Width(SheetPrint print, string text) => Spans(print, text).Sum(s => s.Width);

    /// <summary>A text in the default font at the sheet's scale, in pieces of one font each where that lacks some of its characters.</summary>
    static List<TextSpan> Spans(SheetPrint print, string text)
    {
        var (font, faces) = (Font(print), print.Sheet.Workbook.Faces);
        var pixels = print.FontPixels(font.Size);
        TextSpan Span(string part, string family)
        {
            var widths = print.Widths(family, font.Family, pixels, font.Bold, font.Italic);
            return new TextSpan(part, widths, 0, ShapedWidths.Of(part, faces.Font(family, font.Family, font.Bold, font.Italic).Data, widths, pixels));
        }
        var data = faces.Font(print.FontName, font.Family, font.Bold, font.Italic).Data;
        return MissingGlyphs.Pieces(text, data, font.Bold, font.Italic, faces) is { } pieces
            ? [.. pieces.Select(p => Span(text.Substring(p.Start, p.Length), p.Family ?? print.FontName))] : [Span(text, print.FontName)];
    }

    static List<string> Broken(SheetPrint print, string text, int room)
    {
        if (text.Length == 0)
            return [""];
        var spans = Spans(print, text);
        return TextLines.Break(spans, Math.Max(1, room)).ConvertAll(l => string.Concat(l.Pieces.Select(p => spans[p.Run].Text.Substring(p.Start, p.Length))));
    }
}
