using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

// What the format cannot hold, told to those who ask before they save (Workbook.CompatibilityIssues). What the writer
// itself decides it tells where it does; the rest is looked for here, only for a report.
sealed partial class BookWriter
{
    /// <summary>Where losses are told; null where nobody asks.</summary>
    readonly CompatibilityReport? report;

    void Lost(CompatibilityProblem problem, CompatibilityLoss loss, Worksheet? sheet, RangeRef? cells = null, int count = 1) => report?.Add(problem, loss, sheet, cells, count);

    /// <summary>What of a formula is lost, or is not there for older versions.</summary>
    [Flags]
    enum FormulaLoss
    {
        None = 0,
        Beyond = 1,
        Replaced = 2,
        Later = 4,
        AddIn = 8,
        Tables = 16,
    }

    /// <summary>What was lost of the formula the tokens were written of last.</summary>
    FormulaLoss Losses(ParsedFormula formula)
    {
        if (report == null)
            return FormulaLoss.None;
        if (tokens.Replaced)
            return FormulaLoss.Replaced;
        var losses = tokens.Clipped ? FormulaLoss.Beyond : FormulaLoss.None;
        foreach (var node in SheetRecords.Nodes(formula.Root))
        {
            if (node is TableRefNode)
                losses |= FormulaLoss.Tables;
            else if (node is FunctionNode function)
            {
                var known = TokenFunction.Of(function.Name, TokenFormat.Xls);
                if (known.AddIn)
                    losses |= FormulaLoss.AddIn;
                else if (known.Number == TokenFunction.ByName && known.Name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase))
                    losses |= FormulaLoss.Later;
            }
        }
        return losses;
    }

    void Lost(FormulaLoss losses, Worksheet? sheet, RangeRef? cells)
    {
        if (losses == FormulaLoss.None)
            return;
        void Tell(FormulaLoss loss, CompatibilityProblem problem, CompatibilityLoss kind)
        {
            if ((losses & loss) != 0)
                Lost(problem, kind, sheet, cells);
        }
        Tell(FormulaLoss.Beyond, CompatibilityProblem.ReferencesBeyondSheet, CompatibilityLoss.Content);
        Tell(FormulaLoss.Replaced, CompatibilityProblem.Formulas, CompatibilityLoss.Content);
        Tell(FormulaLoss.Tables, CompatibilityProblem.TableReferences, CompatibilityLoss.Content);
        Tell(FormulaLoss.Later, CompatibilityProblem.LaterFunctions, CompatibilityLoss.OtherPrograms);
        Tell(FormulaLoss.AddIn, CompatibilityProblem.AddInFunctions, CompatibilityLoss.OtherPrograms);
    }

    /// <summary>What the workbook as a whole loses.</summary>
    void BookLosses()
    {
        if (report == null)
            return;
        if (styles.Count > 4000)
            Lost(CompatibilityProblem.ManyCellFormats, CompatibilityLoss.OtherPrograms, null, null, styles.Count);
        if (styles.Gradients > 0)
            Lost(CompatibilityProblem.Gradients, CompatibilityLoss.OtherPrograms, null, null, styles.Gradients);
        if (styles.InexactColors > 0)
            Lost(CompatibilityProblem.Colors, CompatibilityLoss.OtherPrograms, null, null, styles.InexactColors);
        var model = Children(Related(book.Part, "connections") is { } part ? Root(part) : null, "connection").Count(c => !Connections.Exists(k => Text(k, "id") == Text(c, "id")));
        if (model > 0 || Related(book.Part, "powerPivotData") != null)
            Lost(CompatibilityProblem.DataModel, CompatibilityLoss.Content, null, null, Math.Max(1, model));
        if (HasHashOnly(Child(root, "workbookProtection"), "workbookPassword", "workbookHashValue") || HasHashOnly(Child(root, "fileSharing"), "reservationPassword", "hashValue"))
            Lost(CompatibilityProblem.Passwords, CompatibilityLoss.Content, null);
    }

    /// <summary>Whether a password is known by the hash of later versions alone, for which the format has no place.</summary>
    static bool HasHashOnly(XElement? element, string password = "password", string hash = "hashValue") =>
        SheetRecords.Verifier(element, password) == 0 && Text(element, hash) is { Length: > 0 };

    sealed partial class SheetRecords
    {
        const string SparklineGroups = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

        void Lost(CompatibilityProblem problem, CompatibilityLoss loss, RangeRef? cells = null, int count = 1) => owner.Lost(problem, loss, sheet, cells, count);

        /// <summary>A text as long as the format takes it.</summary>
        string Kept(string text, int most, RangeRef? cells = null)
        {
            if (text.Length > most)
                Lost(CompatibilityProblem.LongTexts, CompatibilityLoss.Content, cells);
            return Cut(text, most);
        }

        /// <summary>What a sheet loses that nothing is written of.</summary>
        void Losses()
        {
            if (owner.report == null)
                return;
            for (var r = 0; r < sheet.Cells.RowCount; r++)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                foreach (ref readonly var cell in row.Cells)
                {
                    var place = new RangeRef(new CellRef(r, cell.Column));
                    if (r >= BookWriter.Rows || cell.Column >= BookWriter.Columns)
                    {
                        if (cell.Kind != ValueKind.Empty || cell.HasFormula)
                            Lost(CompatibilityProblem.CellsBeyondSheet, CompatibilityLoss.Content, place);
                    }
                    else if (cell.Rich != null || cell.Kind == ValueKind.Error && (CellError)(byte)cell.Number > CellError.GettingData
                        || (cell.Flags & CellFlags.Extra) != 0 && sheet.Extras.TryGetValue(Grid.Key(r, cell.Column), out var extra) && extra.ValueMetadata != 0)
                        Lost(CompatibilityProblem.LaterValues, CompatibilityLoss.Content, place);
                }
            }
            foreach (var line in SheetExtension(SparklineGroups)?.Descendants().Where(e => e.Name.LocalName == "sparkline") ?? [])
                Lost(CompatibilityProblem.Sparklines, CompatibilityLoss.Content, RangeRef.TryParse(Child(line, "sqref")?.Value ?? "", out var place) ? place : null);
            if (HasHashOnly(Section("sheetProtection")))
                Lost(CompatibilityProblem.Passwords, CompatibilityLoss.Content);
            foreach (var range in Children(Section("protectedRanges"), "protectedRange"))
            {
                if (HasHashOnly(range))
                    Lost(CompatibilityProblem.Passwords, CompatibilityLoss.Content, Ranges(Text(range, "sqref")).FirstOrDefault());
            }
            if (sheet.Part == null)
                return;
            foreach (var relationship in sheet.Workbook.Package.Relationships(sheet.Part))
            {
                if (relationship.External || owner.Exists(relationship.Target) is false)
                    continue;
                var kind = relationship.Type[(relationship.Type.LastIndexOf('/') + 1)..];
                if (kind is "slicer" or "timeline" && owner.Root(relationship.Target) is { } shown)
                    Lost(CompatibilityProblem.Slicers, CompatibilityLoss.Content, null, Math.Max(1, shown.Elements().Count()));
                else if (kind == "table" && owner.Root(relationship.Target) is { } table && RangeRef.TryParse(Text(table, "ref") ?? "", out var range) && Within(range) != range)
                    Lost(CompatibilityProblem.CellsBeyondSheet, CompatibilityLoss.Content, range);
            }
        }
    }
}
