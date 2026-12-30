using System.Globalization;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Ods;

// What a workbook has of the tools beside its cells: the arrows and circles of the auditing, the scenarios of its sheets, the last consolidation.
sealed partial class OdsWriter
{
    // ---------------------------------------------------------------- arrows and circles

    /// <summary>Hangs the arrows on the cells of their formulas, those to other sheets on the cell they lead from, and the circles on theirs.</summary>
    static void Marks(Sheet sheet)
    {
        if (sheet.Of.Marks is not { } marks)
            return;
        foreach (var arrow in marks.Arrows)
        {
            var cell = arrow.Direction == TraceDirection.ToOtherSheets ? arrow.From.First : arrow.To;
            sheet.At(cell.Row, cell.Column).Arrows.Add(arrow);
        }
        foreach (var circle in marks.Circles)
            sheet.At(circle.Row, circle.Column).Circled = true;
    }

    void Marks(Sheet sheet, Special? special)
    {
        if (special is not { Circled: true } and not { Arrows.Count: > 0 })
            return;
        line.Start("table:detective");
        foreach (var arrow in special.Arrows)
        {
            line.Start("table:highlighted-range");
            if (arrow.Direction != TraceDirection.FromOtherSheets)
                line.Attr("table:cell-range-address", OdsFormulaWriter.Address(sheet.Of, arrow.From));
            line.Attr("table:direction", arrow.Direction switch
            {
                TraceDirection.FromOtherSheets => "from-another-table",
                TraceDirection.ToOtherSheets => "to-another-table",
                _ => "from-same-table",
            }).Attr("table:contains-error", arrow.IsError ? "true" : null).End();
        }
        if (special.Circled)
            line.Start("table:highlighted-range").Attr("table:marked-invalid", "true").End();
        line.End();
    }

    // ---------------------------------------------------------------- scenarios

    /// <summary>The names of the tables so far, those of all sheets among them from the start.</summary>
    HashSet<string>? tables;

    /// <summary>
    /// The scenarios of a sheet: tables of their own behind it, not shown, whose cells hold the values. In a workbook a scenario has no border, and what is typed
    /// while it is shown does not go back into it.
    /// </summary>
    void Scenarios(Worksheet of, string style)
    {
        var scenarios = of.Scenarios;
        if (scenarios.Count == 0)
            return;
        tables ??= new HashSet<string>(book.Sheets.Select(s => s.Name), StringComparer.OrdinalIgnoreCase);
        foreach (var scenario in scenarios)
        {
            var name = Free(scenario.Name);
            var cells = scenario.Cells.Zip(scenarios.Held(scenario.Name)).OrderBy(c => c.First.Row).ThenBy(c => c.First.Column).ToList();
            var quoted = OdsFormulaWriter.Quoted(name);
            string At(CellRef cell) => $"{quoted}.{cell}";
            body.Start("table:table").Attr("table:name", name).Attr("table:style-name", style);
            body.Start("table:scenario").Attr("table:scenario-ranges", string.Join(" ", Areas([.. cells.Select(c => c.First)]).Select(a => At(a.First) + ":" + At(a.Last))))
                .Attr("table:is-active", "false").Attr("table:display-border", "false").Attr("table:copy-back", "false").Attr("table:copy-styles", "false")
                .Attr("table:protected", scenario.Locked ? "true" : "false").Attr("table:comment", scenario.Comment is { Length: > 0 } comment ? Clean(comment) : null);
            if (name != scenario.Name || scenario.Hidden)
            {
                body.Attr("xmlns:fs", told != null ? null : Docx.Wml.Own.NamespaceName).Attr("fs:name", name != scenario.Name ? Clean(scenario.Name) : null)
                    .Attr("fs:hidden", scenario.Hidden ? "true" : null);
            }
            body.End().Start("table:table-column").Attr("table:number-columns-repeated", cells.Max(c => c.First.Column) + 1, 1).End();
            Filled(cells);
            body.End();
        }
    }

    /// <summary>The rows of a table of which nothing but values is told, in the order of rows and columns.</summary>
    /// <param name="said">Whether texts stand in attributes as well.</param>
    void Filled(List<(CellRef At, CellValue Value)> cells, bool said = false)
    {
        var row = 0;
        foreach (var line in cells.GroupBy(c => c.At.Row))
        {
            if (line.Key > row)
                body.Start("table:table-row").Attr("table:number-rows-repeated", line.Key - row, 1).Start("table:table-cell").End().End();
            row = line.Key + 1;
            body.Start("table:table-row");
            var column = 0;
            foreach (var (cell, value) in line)
            {
                if (cell.Column > column)
                    body.Start("table:table-cell").Attr("table:number-columns-repeated", cell.Column - column, 1).End();
                column = cell.Column + 1;
                Valued(value, said);
            }
            body.End();
        }
    }

    /// <summary>A cell of a scenario or of another file, with its value as the cells of sheets have theirs.</summary>
    void Valued(CellValue value, bool said)
    {
        body.Start("table:table-cell");
        switch (value.Kind)
        {
            case ValueKind.Number:
                body.Attr("office:value-type", "float").Attr("office:value", value.Number.ToString("R", CultureInfo.InvariantCulture));
                break;
            case ValueKind.Logical:
                body.Attr("office:value-type", "boolean").Attr("office:boolean-value", value.Logical ? "true" : "false");
                break;
            case ValueKind.Error:
                body.Attr("table:formula", "of:=" + value.Error.Text()).Attr("office:value-type", "error").Attr("office:string-value", value.Error.Text()).Attr("calcext:value-type", "error");
                break;
            case ValueKind.Text:
                body.Attr("office:value-type", "string").Attr("office:string-value", said ? Clean(value.Text) : null);
                break;
        }
        if (value.Kind == ValueKind.Text)
        {
            foreach (var each in value.Text.ReplaceLineEndings("\n").Split('\n'))
            {
                body.Start("text:p");
                Characters(body, each);
                body.End();
            }
        }
        else if (value.Kind != ValueKind.Empty)
            body.Start("text:p").Text(value.Kind switch { ValueKind.Number => culture.General(value.Number), ValueKind.Logical => culture.Logical(value.Logical), _ => culture.ErrorText(value.Error) }).End();
        body.End();
    }

    /// <summary>A name for a table that no other has, made of a text that may hold what names of tables cannot.</summary>
    string Free(string text)
    {
        var plain = string.Concat(Clean(text).Select(c => c is '[' or ']' or '*' or '?' or ':' or '/' or '\\' || char.IsControl(c) ? '_' : c)).Trim('\'');
        if (plain.Length == 0)
            plain = "_";
        var name = plain;
        for (var n = 2; !tables!.Add(name); n++)
            name = $"{plain}_{n.ToString(CultureInfo.InvariantCulture)}";
        return name;
    }

    /// <summary>Cells in few areas: those next to each other in a row together, and rows alike below one another.</summary>
    static List<RangeRef> Areas(List<CellRef> cells)
    {
        var areas = new List<RangeRef>();
        foreach (var cell in cells)
        {
            if (areas.Count > 0 && areas[^1] is { Rows: 1 } last && last.Row == cell.Row && last.LastColumn == cell.Column - 1)
                areas[^1] = last with { LastColumn = cell.Column };
            else
                areas.Add(new RangeRef(cell));
        }
        for (var i = 0; i < areas.Count; i++)
        {
            while (areas.FindIndex(i + 1, a => a.Row == areas[i].LastRow + 1 && a.Column == areas[i].Column && a.LastColumn == areas[i].LastColumn) is >= 0 and var next)
            {
                areas[i] = areas[i] with { LastRow = areas[next].LastRow };
                areas.RemoveAt(next);
            }
        }
        return areas;
    }

    // ---------------------------------------------------------------- the last consolidation

    /// <summary>The last consolidation: the format keeps one for all tables, a workbook one for each sheet.</summary>
    void Consolidation()
    {
        static bool Keeps(Worksheet sheet) => Consolidator.Kept(sheet) != null;
        var last = book.Consolidated;
        if (last is not var (sheet, target) || !book.Sheets.Contains(sheet) || !Keeps(sheet))
        {
            if (book.Sheets.FirstOrDefault(Keeps) is not { } first)
                return;
            // Where a workbook puts the result is what is selected.
            (sheet, target) = (first, first.ActiveCell);
        }
        var kept = Consolidator.Kept(sheet)!;
        // A sheet of the file by its place there, whatever it is called now.
        static string Print(Worksheet sheet, RangeRef range) => $"{(sheet.Origin is { Copied: false } origin ? origin.Table.ToString(CultureInfo.InvariantCulture) : sheet.Name)}!{range}";
        var (sources, prints) = (new List<string>(), new List<string> { Print(sheet, new RangeRef(target)), kept.Function.ToString(), kept.Links.ToString() });
        foreach (var text in kept.Sources)
        {
            try
            {
                var source = Consolidator.Named(sheet, text);
                if (source.Sheet.Workbook != book)
                    continue;
                sources.Add(OdsFormulaWriter.Address(source.Sheet, source.Range));
                prints.Add(Print(source.Sheet, source.Range));
            }
            catch (ArgumentException)
            {
                // Of another workbook, or of a sheet that is gone.
            }
        }
        if (sources.Count == 0)
            return;
        var by = (kept.TopLabels, kept.LeftLabels) switch { (true, true) => "both", (true, false) => "column", (false, true) => "row", _ => null };
        // LibreOffice reads the attribute only by the name it had in its drafts.
        body.Start("table:consolidation").Attr("table:function", Function(kept.Function)).Attr("table:source-cell-range-addresses", string.Join(" ", sources))
            .Attr("table:target-cell-address", OdsFormulaWriter.Address(sheet, new RangeRef(target))).Attr("table:use-labels", by).Attr("table:use-label", by)
            .Attr("table:link-to-source-data", kept.Links ? "true" : null).Attr("fs:called", told == null ? null : by + " " + string.Join(" ", prints)).End();
    }
}
