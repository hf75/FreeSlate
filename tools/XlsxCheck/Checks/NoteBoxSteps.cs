using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>The boxes of notes: outlines, fills, margins and the way of their letters, kept by the formats and by copies (what Excel says of the same see vbaexcel3/30-noteboxes).</summary>
sealed class NoteBoxSteps : SmallSteps
{
    public override string Name => "noteboxes";

    static string Told(NoteBox? box)
    {
        if (box == null)
            return "none";
        var look = box.Look;
        var fill = look.Gradient is { } gradient ? "gradient of " + gradient.Stops.Count : look.Pattern is { } pattern ? pattern.Pattern.ToString() : look.Picture is { } picture ? "picture of " + picture.Length
            : box.Fill is { } color ? FormattableString.Invariant($"{(int)Math.Round(color.R * 255):X2}{(int)Math.Round(color.G * 255):X2}{(int)Math.Round(color.B * 255):X2}") : "no fill";
        var margins = box.Margins is var (left, top, right, bottom) ? FormattableString.Invariant($" margins {left} {top} {right} {bottom}") : "";
        return FormattableString.Invariant($"{box.Outline} {fill} {box.LineWidth} {box.Direction}{(box.HasShadow ? " shadow" : "")}{(box.Prints ? "" : " unprinted")}{(box.FitsText ? " fitted" : "")}{margins}");
    }

    static string Order(Worksheet sheet) => string.Join(" ", sheet.Notes.Select(n => (n.Text, Box: sheet.NoteBox(n.Cell.Row, n.Cell.Column)!)).Select(n => n.Text + "=" + n.Box.Name));

    public override void Run(string folder)
    {
        var sign = File.ReadAllBytes(Path.Combine(Repo.Corpus, "questions/dialogs/_sign.bmp"));
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        sheet.SetNote(1, 1, "plain");
        Is("at first", "rect FFFFE1 0.75 Across", Told(sheet.NoteBox("B2")));
        NoteBox Box(int row, string text)
        {
            sheet.SetNote(row, 1, text);
            sheet.ShowNote(row, 1, true);
            return sheet.NoteBox(row, 1)!;
        }
        var arrow = Box(5, "arrow");
        arrow.Outline = "rightArrow";
        arrow.Look.Gradient = new GradientFill { Degree = 90, Stops = [new GradientStop(0, StyleColor.FromRgb(0xFF0000)), new GradientStop(1, StyleColor.FromRgb(0xFFFF00))] };
        arrow.LineWidth = 2.25;
        Is("arrow", "rightArrow gradient of 2 2.25 Across", Told(arrow));
        var pattern = Box(9, "pattern");
        pattern.Look.Pattern = new PatternFill(ShapePattern.LargeGrid, StyleColor.FromRgb(0xFF0000), StyleColor.FromRgb(0xFFFFCC));
        pattern.Direction = NoteDirection.Upward;
        pattern.Margins = (20, 3.6, 7.2, 0);
        Is("pattern", "rect LargeGrid 0.75 Upward margins 20 3.6 7.2 0", Told(pattern));
        var picture = Box(13, "picture");
        picture.Look.SetPicture(sign);
        picture.HasShadow = true;
        picture.Prints = false;
        Is("picture", $"rect picture of {sign.Length} 0.75 Across shadow unprinted", Told(picture));
        var fitted = Box(17, "words that need some room");
        fitted.FitsText = true;
        var width = fitted.Width;
        sheet.SetNote(17, 1, "words that need some room and some more than that");
        Is("wider with its text", true, fitted.Width > width + 50);
        fitted.Outline = "ellipse";
        Is("fitted", "ellipse FFFFE1 0.75 Across fitted", Told(fitted));
        Refused<ArgumentException>("an outline of later", () => fitted.Outline = "chord");
        Refused<ArgumentOutOfRangeException>("no margin below nothing", () => pattern.Margins = (-1, 0, 0, 0));
        pattern.BringToFront();
        Is("names", "plain=Comment 1 arrow=Comment 2 pattern=Comment 3 picture=Comment 4 words that need some room and some more than that=Comment 5", Order(sheet));

        // What the formats keep of them.
        foreach (var (kind, bytes) in new[] { ("xlsx", book.ToArray()), ("xlsb", book.ToArray(WorkbookFormat.Binary)), ("xls", book.ToArray(WorkbookFormat.Excel97)) })
        {
            using var again = Workbook.Open(bytes);
            var there = again.Sheets[0];
            Is(kind + " plain", "rect FFFFE1 0.75 Across", Told(there.NoteBox("B2")));
            Is(kind + " arrow", "rightArrow gradient of 2 2.25 Across", Told(there.NoteBox("B6")));
            Is(kind + " pattern", "rect LargeGrid 0.75 Upward margins 20 3.6 7.2 0", Told(there.NoteBox("B10")));
            Is(kind + " picture", true, Told(there.NoteBox("B14")).StartsWith("rect picture of ", StringComparison.Ordinal) && Told(there.NoteBox("B14")).EndsWith(" 0.75 Across shadow unprinted", StringComparison.Ordinal));
            Is(kind + " fitted", "ellipse FFFFE1 0.75 Across fitted", Told(there.NoteBox("B18")));
        }

        // Copies: of cells, to another sheet, of the sheet, and to another workbook.
        sheet.CopyCells(new RangeRef(5, 1, 17, 1), sheet, new CellRef(5, 6));
        Is("copied beside", Told(arrow) + " | " + Told(pattern) + " | " + Told(picture), Told(sheet.NoteBox("G6")) + " | " + Told(sheet.NoteBox("G10")) + " | " + Told(sheet.NoteBox("G14")));
        var other = book.AddSheet("Other");
        sheet.CopyCells(new RangeRef(5, 1, 17, 1), other, new CellRef(5, 1));
        Is("copied to a sheet", Told(arrow) + " | " + Told(pattern) + " | " + Told(picture), Told(other.NoteBox("B6")) + " | " + Told(other.NoteBox("B10")) + " | " + Told(other.NoteBox("B14")));
        var copy = book.CopySheet(sheet, null);
        Is("on the copy of the sheet", Told(arrow) + " | " + Told(pattern) + " | " + Told(picture), Told(copy.NoteBox("B6")) + " | " + Told(copy.NoteBox("B10")) + " | " + Told(copy.NoteBox("B14")));
        using var saved = Workbook.Open(book.ToArray());
        Is("on the copy, saved", Told(arrow) + " | " + Told(pattern) + " | " + Told(picture),
            Told(saved.Sheets[^1].NoteBox("B6")) + " | " + Told(saved.Sheets[^1].NoteBox("B10")) + " | " + Told(saved.Sheets[^1].NoteBox("B14")));

        // What is undone.
        book.History.Begin("Outline");
        arrow.Outline = "cloudCallout";
        Is("another outline", "cloudCallout gradient of 2 2.25 Across", Told(sheet.NoteBox("B6")));
        book.History.Undo();
        Is("undone", "rightArrow gradient of 2 2.25 Across", Told(sheet.NoteBox("B6")));
    }
}
