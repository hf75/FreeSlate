using System.Globalization;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xls;

namespace FreeSlate.Xlsx
{
    /// <summary>What becomes of something another kind of file cannot hold as the workbook has it.</summary>
    public enum CompatibilityLoss
    {
        /// <summary>It looks different: a color goes to the nearest the format has.</summary>
        Look,

        /// <summary>
        /// The file keeps it, and this engine and later versions of Excel read it again; the versions the format is from, or
        /// a program in another language, do not know it.
        /// </summary>
        OtherPrograms,

        /// <summary>It is gone from the file, or something else stands in its place.</summary>
        Content,
    }

    /// <summary>Something of a workbook another kind of file cannot hold as it is.</summary>
    public enum CompatibilityProblem
    {
        /// <summary>Cells, notes and drawings beyond the last row or column of the format's sheets (65,536 rows and 256 columns in .xls), and ranges of filters and tables that reach beyond.</summary>
        CellsBeyondSheet,

        /// <summary>References to cells beyond the last row or column, which become #REF!.</summary>
        ReferencesBeyondSheet,

        /// <summary>Formulas the format has no tokens for: LET and LAMBDA, more than seven levels, more than 30 arguments. They are #VALUE! there, and the cells show their last values.</summary>
        Formulas,

        /// <summary>Functions later versions brought (XLOOKUP): older ones show the values and, once they calculate, #NAME?.</summary>
        LaterFunctions,

        /// <summary>Functions of the former Analysis ToolPak (EDATE), which such files name in the language of the program: in another language Excel does not find them.</summary>
        AddInFunctions,

        /// <summary>Formulas that spill, which become array formulas of the cells they fill now.</summary>
        SpillingFormulas,

        /// <summary>References to parts of tables (Sales[Amount]), which become references to cells.</summary>
        TableReferences,

        /// <summary>Conditional formats the format does not have: rules that look at other sheets, icons of one's own, the later look of data bars.</summary>
        ConditionalFormats,

        /// <summary>Conditional formats older versions do not show: more than three for some cells, colors by value, bars, icons.</summary>
        LaterConditionalFormats,

        /// <summary>Rules for what may be typed that look at other sheets.</summary>
        Validations,

        /// <summary>Filters and sorts by colors, icons, dates or more than two conditions, which older versions do not know.</summary>
        LaterFilters,

        /// <summary>Tables: older versions know lists without styles and formulas of columns.</summary>
        Tables,

        /// <summary>Pivot tables of the data model, of a server for analysis, with more than 256 fields, or of a program that does not say which lines they show: only their cells stay.</summary>
        PivotTables,

        /// <summary>Values of pivot tables shown as ranks or as shares of a parent, which become plain ones.</summary>
        PivotCalculations,

        /// <summary>Slicers and timelines.</summary>
        Slicers,

        /// <summary>Sparklines.</summary>
        Sparklines,

        /// <summary>Pictures in cells, values with parts (stocks) and the errors of later versions (#SPILL!): what older versions show for them stays.</summary>
        LaterValues,

        /// <summary>The data model, and the connections it is made of.</summary>
        DataModel,

        /// <summary>Texts longer than the format takes, which are cut: headers and footers of more than 255 characters, the messages of validations.</summary>
        LongTexts,

        /// <summary>Passwords of sheets, ranges and the workbook that are known only as the hashes of later versions: the protection stays, without a password.</summary>
        Passwords,

        /// <summary>More formats of cells than Excel 97 to 2003 open (4,000).</summary>
        ManyCellFormats,

        /// <summary>Colors that are not among the 56 of the palette, instead of which older versions show the nearest ones.</summary>
        Colors,

        /// <summary>Gradients in cells, which older versions show as one color.</summary>
        Gradients,

        /// <summary>Charts of the kinds Excel 2016 brought (waterfall, treemap, maps), which are left out, as Excel does.</summary>
        LaterCharts,

        /// <summary>
        /// Shapes with outlines, effects, texts or colors of later versions, SmartArt among them: older versions show the nearest
        /// they have; the original stays beside it, where later versions find it.
        /// </summary>
        LaterShapes,

        /// <summary>Comments with answers, which become notes with the names and words of all.</summary>
        CommentThreads,

        /// <summary>
        /// Embedded objects and ActiveX controls of which only the picture is saved: contents of a kind the file does not
        /// take, controls whose properties are texts, and all of them in a file with a password.
        /// </summary>
        ObjectContents,
    }

    /// <summary>What a workbook loses in another kind of file, as Excel's "Check Compatibility" tells it.</summary>
    /// <param name="Problem">What it is about.</param>
    /// <param name="Loss">What becomes of it.</param>
    /// <param name="Sheet">The sheet it is on; null for the workbook as a whole.</param>
    /// <param name="Cells">Where on the sheet, the first hundred places; empty where it has none.</param>
    /// <param name="Count">How often: so many cells, formulas, rules, tables or colors.</param>
    public sealed record CompatibilityIssue(CompatibilityProblem Problem, CompatibilityLoss Loss, Worksheet? Sheet, IReadOnlyList<RangeRef> Cells, int Count)
    {
        /// <summary>What happens, in a sentence.</summary>
        public string Message => CompatibilityReport.Sentence(Problem);

        public override string ToString()
        {
            var place = Sheet == null ? "" : Sheet.Name + (Cells.Count == 0 ? "" : "!" + Cells[0] + (Cells.Count > 1 ? ", …" : "")) + ": ";
            return $"{Loss}: {place}{Message} ({Count.ToString(CultureInfo.InvariantCulture)})";
        }
    }

    /// <summary>What a writer tells of its losses as it comes upon them.</summary>
    sealed class CompatibilityReport
    {
        /// <summary>So many places are kept of each.</summary>
        const int Places = 100;

        sealed class Entry
        {
            public int Count;
            public readonly List<RangeRef> Cells = [];
        }

        readonly Dictionary<(CompatibilityProblem Problem, CompatibilityLoss Loss, Worksheet? Sheet), Entry> entries = [];

        public void Add(CompatibilityProblem problem, CompatibilityLoss loss, Worksheet? sheet, RangeRef? cells, int count)
        {
            var key = (problem, loss, sheet);
            if (!entries.TryGetValue(key, out var entry))
                entries.Add(key, entry = new Entry());
            entry.Count = (int)Math.Min(int.MaxValue, (long)entry.Count + count);
            if (cells is not { } place)
                return;
            // A cell below or beside the last place goes with it.
            if (entry.Cells.Count > 0 && entry.Cells[^1] is var last)
            {
                if (place.Column == last.Column && place.LastColumn == last.LastColumn && place.Row == last.LastRow + 1)
                {
                    entry.Cells[^1] = last with { LastRow = place.LastRow };
                    return;
                }
                if (place.Row == last.Row && place.LastRow == last.LastRow && place.Column == last.LastColumn + 1)
                {
                    entry.Cells[^1] = last with { LastColumn = place.LastColumn };
                    return;
                }
            }
            if (entry.Cells.Count < Places && !entry.Cells.Contains(place))
                entry.Cells.Add(place);
        }

        /// <summary>What was told: the heaviest losses first, each kind by the order of the sheets.</summary>
        public List<CompatibilityIssue> Issues(Workbook book) =>
            [.. entries.Select(e => new CompatibilityIssue(e.Key.Problem, e.Key.Loss, e.Key.Sheet, e.Value.Cells, e.Value.Count))
                .OrderByDescending(i => i.Loss).ThenBy(i => i.Problem).ThenBy(i => i.Sheet == null ? -1 : book.IndexOf(i.Sheet))];

        public static string Sentence(CompatibilityProblem problem) => problem switch
        {
            CompatibilityProblem.CellsBeyondSheet => "What lies beyond row 65,536 or column IV is not saved.",
            CompatibilityProblem.ReferencesBeyondSheet => "References to cells beyond row 65,536 or column IV become #REF!.",
            CompatibilityProblem.Formulas => "Formulas the format has no room for become #VALUE!; the cells show their last values.",
            CompatibilityProblem.LaterFunctions => "Functions of later versions become #NAME? when an older version calculates them.",
            CompatibilityProblem.AddInFunctions => "Functions of the former Analysis ToolPak are found only by a program in the workbook's language.",
            CompatibilityProblem.SpillingFormulas => "Formulas that spill become array formulas of a fixed size.",
            CompatibilityProblem.TableReferences => "References to parts of tables become references to cells.",
            CompatibilityProblem.ConditionalFormats => "Conditional formats, or parts of their look, are not saved.",
            CompatibilityProblem.LaterConditionalFormats => "Conditional formats are not shown by older versions.",
            CompatibilityProblem.Validations => "Rules for what may be typed that look at other sheets are not saved.",
            CompatibilityProblem.LaterFilters => "Filters or sorts are not known to older versions.",
            CompatibilityProblem.Tables => "Tables are lists without styles and formulas of columns to older versions.",
            CompatibilityProblem.PivotTables => "Pivot tables are saved as the cells they show.",
            CompatibilityProblem.PivotCalculations => "Values of pivot tables shown as ranks or shares of a parent become plain ones.",
            CompatibilityProblem.Slicers => "Slicers and timelines are not saved.",
            CompatibilityProblem.Sparklines => "Sparklines are not saved.",
            CompatibilityProblem.LaterValues => "Pictures in cells, values with parts and later errors are saved as what older versions show for them.",
            CompatibilityProblem.DataModel => "The data model and its connections are not saved.",
            CompatibilityProblem.LongTexts => "Texts longer than the format takes are cut.",
            CompatibilityProblem.Passwords => "Passwords kept as hashes of later versions are lost; the protection stays without them.",
            CompatibilityProblem.ManyCellFormats => "Versions before Excel 2007 do not open files with more than 4,000 formats of cells.",
            CompatibilityProblem.Colors => "Colors that are not in the palette are shown as the nearest ones by older versions.",
            CompatibilityProblem.Gradients => "Gradients in cells are shown as one color by older versions.",
            CompatibilityProblem.LaterCharts => "Charts of the newer kinds are not saved.",
            CompatibilityProblem.LaterShapes => "Shapes and SmartArt are shown by older versions with the nearest they have.",
            CompatibilityProblem.CommentThreads => "Comments with answers become notes.",
            CompatibilityProblem.ObjectContents => "Embedded objects or controls are saved as pictures of them.",
            _ => problem.ToString(),
        };
    }
}

namespace FreeSlate
{
    public sealed partial class Workbook
    {
        /// <summary>
        /// What the workbook would lose saved as another kind of file, and where: for .xls (<see cref="WorkbookFormat.Excel97"/>)
        /// what Excel's "Check Compatibility" tells, the heaviest losses first. Nothing is saved, and nothing changes. The
        /// kinds that hold all of a workbook (.xlsx, .xlsb) lose nothing.
        /// </summary>
        /// <exception cref="NotSupportedException">The kind of file is one the engine cannot tell the losses of.</exception>
        public IReadOnlyList<CompatibilityIssue> CompatibilityIssues(WorkbookFormat format = WorkbookFormat.Excel97)
        {
            if (format is WorkbookFormat.OpenXml or WorkbookFormat.Binary)
                return [];
            if (format != WorkbookFormat.Excel97)
                throw new NotSupportedException($"What a workbook loses as {format} is not known.");
            var report = new CompatibilityReport();
            new BookWriter(this, null, template: false, report).Write();
            return report.Issues(this);
        }
    }
}
