using System.Collections.Concurrent;
using System.Globalization;
using System.Security.Cryptography;
using FreeSlate;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using XlsxCheck.View;

namespace XlsxCheck.Xls.Draw;

/// <summary>
/// The workbooks with drawings written as .xls and read again, both by the engine: every object of a sheet has to be there again,
/// of the same kind, name, place, words, picture and chart, every note too; and the windows drawn of both have to look alike
/// where the objects lie. What Excel leaves out of the format does not count as lost.
/// </summary>
static class DrawBack
{
    sealed class Tally
    {
        public int Objects, Alike, Tiles, Right;
        public readonly SortedDictionary<string, List<string>> Notes = new(StringComparer.Ordinal);

        public void Add(string kind, string note)
        {
            if (!Notes.TryGetValue(kind, out var had))
                Notes[kind] = had = [];
            had.Add(note);
        }
    }

    public static int Run(List<string> filters, List<string> options)
    {
        var most = options.Where(o => o.StartsWith("--most=", StringComparison.Ordinal)).Select(o => int.Parse(o[7..], CultureInfo.InvariantCulture)).FirstOrDefault(4);
        var all = new ConcurrentDictionary<string, Tally>();
        var pictures = options.Contains("--windows");
        Parallel.ForEach(DrawTruth.Books(filters), new ParallelOptions { MaxDegreeOfParallelism = 4 }, name =>
        {
            var tally = new Tally();
            try
            {
                using var book = Workbook.Open(DrawTruth.FileOf(name));
                using var old = Workbook.Open(book.ToArray(WorkbookFormat.Excel97));
                for (var i = 0; i < Math.Min(book.Sheets.Count, old.Sheets.Count); i++)
                {
                    Compare(name, book.Sheets[i], old.Sheets[i], tally);
                    if (pictures)
                        Windows(name, book.Sheets[i], old.Sheets[i], tally, options.Contains("--keep"));
                }
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                tally.Add("failed", $"{name}: {e.GetType().Name}: {e.Message.ReplaceLineEndings(" ")} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}");
            }
            all[name] = tally;
        });
        foreach (var kind in all.OrderBy(t => t.Key, StringComparer.Ordinal).SelectMany(t => t.Value.Notes).GroupBy(n => n.Key).OrderBy(g => g.Key, StringComparer.Ordinal))
        {
            var notes = kind.SelectMany(k => k.Value).ToList();
            Console.WriteLine($"{kind.Key}: {notes.Count}");
            foreach (var note in notes.Take(most))
                Console.WriteLine("  " + note);
        }
        Console.WriteLine($"xlsdraw back: {all.Count} workbooks, {all.Values.Sum(t => t.Alike)} of {all.Values.Sum(t => t.Objects)} objects and notes alike"
            + (pictures ? $", {all.Values.Sum(t => t.Right)} of {all.Values.Sum(t => t.Tiles)} tiles" : ""));
        return 0;
    }

    static void Compare(string name, Worksheet sheet, Worksheet old, Tally tally)
    {
        var where = $"{name} [{sheet.Name}]";
        var (mine, theirs) = (sheet.Drawings, old.Drawings.ToList());
        foreach (var drawing in mine)
        {
            // The newer charts and what stands for them are left out, as Excel does.
            if (drawing.Chart is { Extended: true })
            {
                if (theirs.Exists(d => d.Name == drawing.Name && Close(d, drawing)))
                    tally.Add("newer chart kept", $"{where} {drawing.Name}");
                continue;
            }
            tally.Objects++;
            var found = theirs.Find(d => d.Name == drawing.Name && Close(d, drawing)) ?? theirs.Find(d => Close(d, drawing)) ?? theirs.Find(d => d.Name == drawing.Name);
            if (found == null)
            {
                tally.Add($"{drawing.Kind} missing", $"{where} {drawing.Name} {drawing.Cells}");
                continue;
            }
            theirs.Remove(found);
            var before = tally.Notes.Values.Sum(n => n.Count);
            if (found.Kind != drawing.Kind)
                tally.Add($"{drawing.Kind} as {found.Kind}", $"{where} {drawing.Name}");
            if (found.Name != drawing.Name)
                tally.Add($"{drawing.Kind} name", $"{where} {drawing.Name}: {found.Name}");
            if (!Close(found, drawing))
                tally.Add($"{drawing.Kind} place", string.Create(CultureInfo.InvariantCulture, $"{where} {drawing.Name}: {found.Left:0.0} {found.Top:0.0} {found.Width:0.0} {found.Height:0.0} for {drawing.Left:0.0} {drawing.Top:0.0} {drawing.Width:0.0} {drawing.Height:0.0}"));
            if (found.Placement != drawing.Placement)
                tally.Add($"{drawing.Kind} moves with cells", $"{where} {drawing.Name}: {found.Placement} for {drawing.Placement}");
            if (Math.Abs(Math.IEEERemainder(found.Rotation - drawing.Rotation, 360)) > 0.01)
                tally.Add($"{drawing.Kind} turned", string.Create(CultureInfo.InvariantCulture, $"{where} {drawing.Name}: {found.Rotation:0.##} for {drawing.Rotation:0.##}"));
            if (drawing.Kind is not (DrawingKind.Chart or DrawingKind.Picture) && (found.Text ?? "").ReplaceLineEndings("\n") != (drawing.Text ?? "").ReplaceLineEndings("\n"))
                tally.Add($"{drawing.Kind} words", $"{where} {drawing.Name}: {Cut(found.Text)} for {Cut(drawing.Text)}");
            if (found.Hidden != drawing.Hidden || found.Prints != drawing.Prints || found.Locked != drawing.Locked || found.Description != drawing.Description)
                tally.Add($"{drawing.Kind} settings", $"{where} {drawing.Name}: hidden {found.Hidden} prints {found.Prints} locked {found.Locked} {Cut(found.Description)} for {drawing.Hidden} {drawing.Prints} {drawing.Locked} {Cut(drawing.Description)}");
            if (drawing.Kind == DrawingKind.Picture && Hash(found.Picture) != Hash(drawing.Picture))
                tally.Add("Picture data", $"{where} {drawing.Name}: {Hash(found.Picture)} for {Hash(drawing.Picture)}");
            if (drawing.Chart is { } chart)
                Charts($"{where} {drawing.Name}", chart, found.Chart, tally);
            if (tally.Notes.Values.Sum(n => n.Count) == before)
                tally.Alike++;
        }
        foreach (var more in theirs)
            tally.Add($"{more.Kind} more", $"{where} {more.Name} {more.Cells}");
        var notes = old.Notes.GroupBy(n => n.Cell).ToDictionary(n => n.Key, n => n.First());
        foreach (var note in sheet.Notes)
        {
            tally.Objects++;
            if (!notes.TryGetValue(note.Cell, out var other))
                tally.Add("note missing", $"{where} {note.Cell}");
            else if (other.Text.ReplaceLineEndings("\n") != note.Text.ReplaceLineEndings("\n") || (other.Author ?? "") != (note.Author ?? "") || other.Visible != note.Visible)
                tally.Add("note otherwise", $"{where} {note.Cell}: {Cut(other.Text)} by {other.Author} {other.Visible} for {Cut(note.Text)} by {note.Author} {note.Visible}");
            else
                tally.Alike++;
        }
    }

    static void Charts(string where, Chart chart, Chart? other, Tally tally)
    {
        if (other == null)
        {
            tally.Add("chart unread", where);
            return;
        }
        string Of(Func<Chart, string?> what, Chart of)
        {
            try { return what(of) ?? "none"; }
            catch (Exception e) when (e is InvalidOperationException or NotSupportedException) { return e.GetType().Name; }
        }
        foreach (var (what, read) in ((string, Func<Chart, string?>)[])
        [
            ("kinds", c => string.Join(", ", c.Groups.Select(g => $"{g.Kind} {g.Series.Count}{(g.OnSecondAxis ? " second" : "")}"))),
            ("title", c => c.Title),
            ("legend", c => c.Legend?.ToString()),
            ("names", c => string.Join(" | ", c.Series.Select(s => s.Name))),
            ("values", c => string.Join(" | ", c.Series.Select(s => Plain(s.Values)))),
            ("categories", c => string.Join(" | ", c.Series.Select(s => Plain(s.Categories)))),
        ])
        {
            var (a, b) = (Of(read, chart), Of(read, other));
            if (a != b)
                tally.Add($"chart {what}", $"{where}: {Cut(b, 90)} for {Cut(a, 90)}");
        }
    }

    /// <summary>A reference without the marks that need not be there.</summary>
    static string? Plain(string? reference) => reference?.Replace("'", "", StringComparison.Ordinal).Replace("$", "", StringComparison.Ordinal).Trim('(', ')');

    /// <summary>Whether two objects lie at the same place, as exactly as the format can say it.</summary>
    static bool Close(SheetDrawing a, SheetDrawing b) =>
        Math.Abs(a.Left - b.Left) < 1.2 && Math.Abs(a.Top - b.Top) < 1.2 && Math.Abs(a.Left + a.Width - b.Left - b.Width) < 1.2 && Math.Abs(a.Top + a.Height - b.Top - b.Height) < 1.2;

    static string Hash(byte[]? data) => data == null ? "none" : $"{data.Length}:{Convert.ToHexString(SHA256.HashData(data))[..8]}";

    static string Cut(string? text, int most = 40) => text == null ? "none" : $"\"{(text.Length > most ? text[..most] + "…" : text).ReplaceLineEndings("/")}\"";

    /// <summary>The windows of both at the objects, and how many of the tiles these lie on look the same.</summary>
    static void Windows(string name, Worksheet sheet, Worksheet old, Tally tally, bool keep)
    {
        var left = sheet.Drawings.Where(d => !d.Hidden && d.Chart is not { Extended: true }).ToList();
        for (var turn = 0; turn < 4 && left.Count > 0; turn++)
        {
            var at = left[0].Cells;
            byte[] Shown(Worksheet one)
            {
                var window = new SheetWindow(one, ViewCheck.Width, ViewCheck.Height) { Zoom = 100, ShowSelection = false };
                window.ScrollTo(at.Row, at.Column);
                return SkiaScene.Png(window.Paint());
            }
            var seen = new SheetWindow(sheet, ViewCheck.Width, ViewCheck.Height) { Zoom = 100 };
            seen.ScrollTo(at.Row, at.Column);
            var places = left.Select(d => (Drawing: d, Place: seen.Bounds(d))).Where(p => p.Place is { } b && b.X < ViewCheck.Width && b.Y < ViewCheck.Height && b.Right > 0 && b.Bottom > 0).ToList();
            left.RemoveAll(d => d == left[0] || places.Exists(p => p.Drawing == d));
            var (a, b) = (Shown(sheet), Shown(old));
            var (count, right, off) = ViewCheck.Compare(ViewCheck.Gray(a), ViewCheck.Gray(b), [.. places.Select(p => p.Place!.Value)]);
            tally.Tiles += count;
            tally.Right += right;
            if (right < count)
                tally.Add("window", string.Create(CultureInfo.InvariantCulture, $"{(count - right) * 100 / count,3} % {name} [{sheet.Name}] at {at}: {right} of {count}; {string.Join(", ", off.Take(3))}"));
            if (keep)
            {
                var file = Path.Combine(DrawTruth.Folder, "windows", $"{name.Replace('/', '~')}-{sheet.Index + 1}-{turn + 1}");
                Directory.CreateDirectory(Path.GetDirectoryName(file)!);
                File.WriteAllBytes(file + "-xlsx.png", a);
                File.WriteAllBytes(file + "-xls.png", b);
            }
        }
    }
}
