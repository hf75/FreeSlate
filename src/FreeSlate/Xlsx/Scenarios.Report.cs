using System.Globalization;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

// The report on scenarios (Excel's Scenarios.CreateSummary): what they put into the cells and what comes of it.
public sealed partial class Scenarios
{
    /// <summary>
    /// Makes a report on the scenarios (Excel's Scenarios.CreateSummary): a new sheet before this one, in front of the
    /// others then, with a column for the values of now and one for each scenario, a row for each changing cell and each
    /// result, named by the defined name of the cell or its address. The values are put down as they are, those a
    /// scenario changes on gray; the comments stand in a row that is folded away. A workbook that is calculated only when
    /// asked shows the results of its last calculation, as Excel does. The cells of the scenarios are what they were
    /// before; Excel leaves them the number formats the values brought along, and values for formulas (measured), which is not repeated here.
    /// </summary>
    /// <param name="results">Cells of this sheet whose values under each scenario are shown; none are needed.</param>
    /// <returns>The sheet with the report.</returns>
    /// <exception cref="InvalidOperationException">The sheet has no scenarios, or the workbook's structure is protected.</exception>
    public Worksheet CreateSummary(params IReadOnlyList<RangeRef> results)
    {
        ArgumentNullException.ThrowIfNull(results);
        RangeEditor.Ready(sheet);
        var book = sheet.Workbook;
        var all = this.ToList();
        if (all.Count == 0)
            throw new InvalidOperationException("The sheet has no scenarios.");
        if (results.Sum(r => (long)r.Count) > 4096)
            throw new InvalidOperationException("The results are too many for a report.");
        var shown = new List<CellRef>();
        foreach (var range in results)
        {
            for (var r = range.Row; r <= range.LastRow; r++)
            {
                for (var c = range.Column; c <= range.LastColumn; c++)
                    shown.Add(new CellRef(r, c));
            }
        }
        var changing = all.SelectMany(s => s.Cells).Distinct().ToList();
        var watched = changing.Concat(shown).ToList();
        if (book.CalculationMode != CalculationMode.Manual)
            book.Recalculate();
        // The values stand in the number formats the cells have now, whatever format a scenario's value brings along; an
        // empty cell says none (measured: "5%" is 0.05 in the row of an empty cell, even of one with a format of percentages).
        var formats = watched.Select(c => sheet[c].IsEmpty ? "General" : sheet.Style(c.Row, c.Column).NumberFormatCode).ToList();
        List<CellValue> Read() => [.. watched.Select(c => sheet[c])];
        var columns = new List<List<CellValue>> { Read() };
        foreach (var scenario in all)
        {
            var inputs = Inputs(Find(scenario.Name)!);
            book.Attempt(() =>
            {
                foreach (var (cell, text, _) in inputs)
                    sheet.Take(cell.Row, cell.Column, text);
                if (book.CalculationMode != CalculationMode.Manual)
                    book.Recalculate();
                columns.Add(Read());
            });
        }
        // The formulas hold what the last scenario gave: back to what the cells say themselves.
        if (book.CalculationMode != CalculationMode.Manual)
            book.Recalculate();
        var words = book.Culture.Language.Scenarios;
        var report = book.AddSheet(Free(words.Summary), before: sheet);
        Write(report, words, all, changing, shown, columns, formats);
        if (shown.Count > 0)
            SheetSections.Change(sheet, Section, e => e.SetAttributeValue("sqref", string.Join(' ', results.Select(r => r.ToMarkup()))));
        report.Activate();
        return report;
    }

    /// <summary><inheritdoc cref="CreateSummary(IReadOnlyList{RangeRef})" path="/summary"/></summary>
    /// <param name="results">The result cells in A1 notation ("B7", "B6:B7,D2").</param>
    /// <returns>The sheet with the report.</returns>
    public Worksheet CreateSummary(string results) => CreateSummary([.. Worksheet.Ranges(results)]);

    /// <summary>The name of a report no sheet has yet: "Scenario Summary", then "Scenario Summary 2".</summary>
    string Free(string word)
    {
        var name = word;
        for (var n = 2; sheet.Workbook.Sheet(name) != null; n++)
            name = $"{word} {n.ToString(CultureInfo.InvariantCulture)}";
        return name;
    }

    /// <summary>A cell as the report calls it: by a name that stands for it alone, whatever cell uses it, the first of them by the alphabet; else by its address (measured).</summary>
    string Called(CellRef cell)
    {
        var place = new RangeRef(cell);
        string? called = null;
        foreach (var name in sheet.Workbook.Names)
        {
            if (!name.Hidden && (name.Sheet == null || name.Sheet == sheet) && name.Parts?.Root is RefNode { Kind: RefKind.Cell, RowAbsolute1: true, ColumnAbsolute1: true, Sheet: { Book: null, First: { } owner, Last: null } } node
                && node.Resolve(0, 0) == place && sheet.Workbook.Sheet(owner) == sheet && (called == null || sheet.Workbook.Culture.Compare(name.Name, called) < 0))
                called = name.Name;
        }
        return called ?? $"${CellRef.ColumnName(cell.Column)}${(cell.Row + 1).ToString(CultureInfo.InvariantCulture)}";
    }

    /// <summary>
    /// The report as Excel lays it out (measured): from B2 on, the title and the scenarios' names white on the color 20 of
    /// the palette, the labels on gray, lines in medium strength above and below, the rows of the comments, the changing
    /// cells and the results one step deep in the outline, whose totals stand above, and so the columns of the values.
    /// </summary>
    void Write(Worksheet report, ScenarioWords words, List<Scenario> all, List<CellRef> changing, List<CellRef> shown, List<List<CellValue>> columns, List<string> formats)
    {
        const int label = 1, first = 3;
        var last = first + all.Count;
        static StyleColor Ink(int index) => StyleColor.FromPalette(index);
        static CellFill Ground(int fore, int back) => CellFill.Patterned(FillPattern.Solid, Ink(fore), Ink(back));
        RangeRef Labels(int row, int to) => new(row, label, to, label + 1);
        RangeRef Values(int row, int to) => new(row, first, to, last);
        void Put(int row, int column, string text) => report.SetValue(row, column, CellValue.From(text));
        void Line(RangeRef range, BorderSides side, BorderStyle style) => report.SetBorder(range, side, style);

        // The title and the names.
        Put(1, label, words.Summary);
        report.Format(Labels(1, 2), new FormatChange { Bold = true, FontSize = 12, FontColor = Ink(9), Fill = Ground(20, 24), Horizontal = HorizontalAlignment.Left });
        report.Format(Values(1, 2), new FormatChange { FontSize = 10, FontColor = Ink(9), Fill = Ground(20, 24), Horizontal = HorizontalAlignment.Right });
        Put(2, first, words.Current);
        for (var i = 0; i < all.Count; i++)
        {
            Put(2, first + 1 + i, all[i].Name);
            Put(3, first + 1 + i, all[i].Comment);
        }
        report.Format(new RangeRef(3, first + 1, 3, last), new FormatChange { FontSize = 8, Vertical = VerticalAlignment.Top, WrapText = true });

        void Head(int row, string text)
        {
            if (text.Length > 0)
                Put(row, label, text);
            report.Format(Labels(row, row), new FormatChange { Bold = true, FontColor = Ink(18), Fill = Ground(22, 24), Horizontal = HorizontalAlignment.Left });
        }
        void Detail(int row) => report.Format(Labels(row, row), new FormatChange { Bold = true, FontColor = Ink(8), Fill = Ground(22, 24), Horizontal = HorizontalAlignment.Left });
        void Row(int row, int which)
        {
            for (var c = 0; c < columns.Count; c++)
            {
                if (columns[c][which].IsEmpty)
                    continue;
                report.SetValue(row, first + c, columns[c][which]);
                if (formats[which] != "General")
                    report.SetNumberFormat(row, first + c, formats[which]);
            }
        }

        Detail(3);
        var next = 4;
        Head(next, words.Cells);
        var heads = new List<int> { next++ };
        for (var i = 0; i < changing.Count; i++, next++)
        {
            Detail(next);
            Put(next, label + 1, Called(changing[i]));
            Row(next, i);
            for (var c = 0; c < all.Count; c++)
            {
                if (all[c].Cells.Contains(changing[i]))
                    report.Format(new RangeRef(next, first + 1 + c, next, first + 1 + c), new FormatChange { Fill = Ground(22, 7) });
            }
        }
        Head(next, shown.Count > 0 ? words.Results : "");
        heads.Add(next);
        for (var i = 0; i < shown.Count; i++)
        {
            Detail(++next);
            Put(next, label + 1, Called(shown[i]));
            Row(next, changing.Count + i);
        }
        foreach (var row in heads)
        {
            foreach (var band in new[] { Labels(row, row), Values(row, row) })
            {
                Line(band, BorderSides.Top, BorderStyle.Thin);
                if (row != next)
                    Line(band, BorderSides.Bottom, BorderStyle.Thin);
            }
        }
        foreach (var band in new[] { Labels(1, 2), Values(1, 2) })
        {
            Line(band, BorderSides.Top, BorderStyle.Medium);
            Line(band, BorderSides.Bottom, BorderStyle.Thin);
        }
        Line(Labels(next, next), BorderSides.Bottom, BorderStyle.Medium);
        Line(Values(next, next), BorderSides.Bottom, BorderStyle.Medium);

        // The labels as wide as they need, the values all as wide as the widest of them; then the notes, which run on beside the report.
        report.AutoFitColumns(label + 1, label + 1);
        report.AutoFitColumns(first, last);
        var list = ColumnList.Read(report);
        var width = Enumerable.Range(first, last - first + 1).Select(c => list[c].Width ?? 0).Max();
        list.Change(first, last, look => look with { Width = width > 0 ? width : look.Width, Custom = width > 0, BestFit = width > 0, Level = 1 });
        list.Write();
        foreach (var note in words.Notes)
            Put(++next, label, note);

        report.SummaryBelow = false;
        for (var row = 3; row <= next - words.Notes.Length; row++)
        {
            if (!heads.Contains(row))
                report.Cells.EnsureRow(row).OutlineLevel = 1;
        }
        report.SetRowDetails(2, false);
        SheetSections.OutlineDepth(report, rows: true);
        SheetSections.OutlineDepth(report, rows: false);
        report.View = report.View with { GridLines = false };
        var margin = report.Workbook.Culture.Words.PageMargin;
        report.PageSetup = report.PageSetup with { Margins = report.PageSetup.Margins with { Top = margin, Bottom = margin } };
    }
}
