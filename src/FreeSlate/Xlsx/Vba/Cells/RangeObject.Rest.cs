using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

// Names of cells, pages and printing, and what has no other place.
sealed partial class RangeObject
{
    const string Arguments = "([From], [To], [Copies], [Preview], [ActivePrinter], [PrintToFile], [Collate]";
    const string FixedFormat = "ExportAsFixedFormat(Type As XlFixedFormatType, [Filename], [Quality], [IncludeDocProperties], [IgnorePrintAreas], [From], [To], [OpenAfterPublish], [FixedFormatExtClassPtr]";

    static void DescribeRest(VbaTypeBuilder<RangeObject> t)
    {
        // ---------------------------------------------------------------- names

        t.Method("CreateNames([Top], [Left], [Bottom], [Right])", async (o, a) =>
        {
            var area = o.HasSeveral ? throw ExcelErrors.MethodFailed("CreateNames", "Range") : o.Area;
            // Nothing told: texts above numbers and beside them are the labels.
            var (top, left) = a.Has(0) || a.Has(1) || a.Has(2) || a.Has(3) ? (a.Flag(0, false), a.Flag(1, false)) : o.Labeled(area);
            o.Sheet.CreateNames(area, top, left, a.Flag(2, false), a.Flag(3, false));
            await o.Excel.Affected(o.Book);
            return true;
        });

        // ---------------------------------------------------------------- pages

        t.Property("PageBreak As Long", PageBreaks.Of, PageBreaks.Give);
        t.Method("PrintOut" + Arguments + ", [PrToFileName])", (o, a) => o.Excel.PrintAsync([o.Sheet], a, o.Printed));
        t.Method("_PrintOut" + Arguments + ", [PrToFileName])", (o, a) => o.Excel.PrintAsync([o.Sheet], a, o.Printed));
        t.Method("__PrintOut" + Arguments + ")", (o, a) => o.Excel.PrintAsync([o.Sheet], a, o.Printed));
        t.Method("PrintPreview([EnableChanges])", (o, _) => o.Excel.PreviewAsync([o.Sheet], o.Printed));
        t.Method(FixedFormat + ", [WorkIdentity])", (o, a) => o.Excel.ExportAsync([o.Sheet], a, o.Printed));
        t.Method("_" + FixedFormat + ")", (o, a) => o.Excel.ExportAsync([o.Sheet], a, o.Printed));

        // ---------------------------------------------------------------- several sources in one table

        t.Method("Consolidate([Sources], [Function], [TopRow], [LeftColumn], [CreateLinks])", (o, a) => o.ConsolidateAsync(a));

        // ---------------------------------------------------------------- small things

        // A text of the cell for web pages, kept while the application runs.
        t.Property("ID As String", o => o.Excel.KeptOf((o.sheet, "ID", o.Area.First)) is var kept && kept.TryGetValue("ID", out var id) ? id : "",
            (o, value) => o.Excel.KeptOf((o.sheet, "ID", o.Area.First))["ID"] = value.ToText());
        t.Get("AllowEdit As Boolean", o => o.Areas.All(o.Sheet.CanEdit));
        t.Get("ListHeaderRows As Long", _ => 0);
        t.Get("MDX As String", _ => "");

        // The words are the user's to look through; to a macro all are right.
        t.Method("CheckSpelling([CustomDictionary], [IgnoreUppercase], [AlwaysSuggest], [SpellLang])", _ => (VbaValue)true);
        t.Method("Speak([SpeakDirection], [SpeakFormulas])", _ => { });
        t.Harmless("Speak");

        // What needs something cells do not have here raises Excel's error (all measured without it).
        foreach (var member in new[] { "ServerActions As Actions", "FormulaLabel As XlFormulaLabel" })
            t.Get(member, _ => throw ExcelErrors.CannotGet(member.Split(' ')[0], "Range"));
        foreach (var member in new[] { "AllocateChanges", "DiscardChanges", "ShowCard", "DialogBox" })
            t.Method(member, new Action<RangeObject>(_ => throw ExcelErrors.MethodFailed(member, "Range")));
        t.Method("AutoFormat([Format], [Number], [Font], [Alignment], [Border], [Pattern], [Width])", (o, a) => o.AutoFormat(a));
        t.Get("SmartTags As SmartTags", o => new SmartTagsObject(o));
        t.Get("SoundNote As SoundNote", o => new SoundNoteObject(o));
        t.Method($"Run({Descriptions.Numbered("Arg", 1, 30)})", async (o, a) => await o.Excel.RunCellsAsync(o, a.From(0)) ?? throw ExcelErrors.CannotGet("Run", "Range"));
        t.Refused("FunctionWizard", "Excel's command is not done here");
        t.Unsupported("""
            CreatePublisher([Edition], [Appearance], [ContainsPICT], [ContainsBIFF], [ContainsRTF], [ContainsVALU])
            EditionOptions(Type, Option, [Name], [Reference], [Appearance], [ChartSize], [Format])
            SubscribeTo(Edition As String, [Format])
            TogglePythonMarshalMode([MarshalMode])
            """, "It takes a program of the system's");
        t.Method("CopyFromRecordset(Data As Object, [MaxRows], [MaxColumns]) As Long", (o, a) => o.CopyRecordsAsync(a));
        DescribeCommands(t);
        AddTables(t);
        AddDrawings(t);
        AddRichValues(t);
        AddXml(t);
    }

    /// <summary>What pivot tables and queries give their cells: PivotTable, PivotCell, PivotField, PivotItem, LocationInTable, QueryTable.</summary>
    static partial void AddTables(VbaTypeBuilder<RangeObject> t);

    /// <summary>What drawings have of cells: CopyPicture.</summary>
    static partial void AddDrawings(VbaTypeBuilder<RangeObject> t);

    /// <summary>What XML is bound to cells: XPath.</summary>
    static partial void AddXml(VbaTypeBuilder<RangeObject> t);

    /// <summary>Pictures in cells, check boxes and data types.</summary>
    static partial void AddRichValues(VbaTypeBuilder<RangeObject> t);

    /// <summary>The ready-made looks by Excel's numbers; those of its other lists look as the simple one does, and those for writing systems from right to left are none here (measured).</summary>
    static RangeDesign Design(int number) => number switch
    {
        -4142 or 0 => RangeDesign.None,
        1 => RangeDesign.Classic1,
        2 => RangeDesign.Classic2,
        3 => RangeDesign.Classic3,
        4 => RangeDesign.Accounting1,
        5 => RangeDesign.Accounting2,
        6 => RangeDesign.Accounting3,
        17 => RangeDesign.Accounting4,
        7 => RangeDesign.Color1,
        8 => RangeDesign.Color2,
        9 => RangeDesign.Color3,
        10 => RangeDesign.List1,
        11 => RangeDesign.List2,
        12 => RangeDesign.List3,
        13 => RangeDesign.Raised1,
        14 => RangeDesign.Raised2,
        15 or 16 or 19 or 20 or < 0 and not -4154 => throw ExcelErrors.MethodFailed("AutoFormat", "Range"),
        _ => RangeDesign.Simple,
    };

    VbaValue AutoFormat(VbaArguments a)
    {
        if (HasSeveral)
            throw ExcelErrors.MethodFailed("AutoFormat", "Range");
        var design = Design(a.Has(0) ? a[0].ToInt32() : -4154);
        // One cell stands for the table around it; an empty one alone for none.
        var area = Area.IsSingleCell ? Sheet.CurrentRegion(Area.Row, Area.Column) : Area;
        if (area.IsSingleCell && !Sheet.Holds(area.Row, area.Column))
            throw ExcelErrors.MethodFailed("AutoFormat", "Range");
        FormatParts Part(int place, FormatParts part) => a.Flag(place, true) ? part : FormatParts.None;
        Sheet.AutoFormat(area, design, Part(1, FormatParts.Number) | Part(2, FormatParts.Font) | Part(3, FormatParts.Alignment) | Part(4, FormatParts.Border) | Part(5, FormatParts.Fill), a.Flag(6, true));
        return true;
    }

    /// <summary>The cells that are printed; several areas are no page of their own here.</summary>
    RangeRef? Printed => HasSeveral ? throw ExcelErrors.NotDone("Several areas are not printed together here") : Area;

    /// <summary>Whether a range has labels above and beside its cells: texts in the first row or column where others hold numbers or formulas.</summary>
    (bool Top, bool Left) Labeled(RangeRef area)
    {
        bool IsText(int r, int c) => Sheet[r, c].Kind == ValueKind.Text && !Sheet.HasFormula(r, c);
        var (row, column) = (area.Row, area.Column);
        var top = area.Rows > 1 && Enumerable.Range(Math.Min(column + 1, area.LastColumn), Math.Min(area.Columns, 64)).TakeWhile(c => c <= area.LastColumn).All(c => IsText(row, c));
        var left = area.Columns > 1 && Enumerable.Range(Math.Min(row + 1, area.LastRow), Math.Min(area.Rows, 64)).TakeWhile(r => r <= area.LastRow).All(r => IsText(r, column));
        return top || left ? (top, left) : throw ExcelErrors.MethodFailed("CreateNames", "Range");
    }

    /// <summary>
    /// Puts sources together from this cell on: they are named by texts in R1C1 notation (measured: those in A1 notation raise error 1004); without any the sheet's own of the time before count.
    /// </summary>
    async ValueTask<VbaValue> ConsolidateAsync(VbaArguments a)
    {
        var known = Sheet.Consolidation;
        List<SheetRange> sources = [];
        if (a.Has(0))
        {
            foreach (var source in a[0].AsArray is { } many ? Elements(many) : [a[0]])
            {
                var cells = source.AsObject as RangeObject ?? Numbered(source.ToText());
                sources.Add(new SheetRange(cells.Sheet, cells.Area));
            }
        }
        else if (known is { Sources.Count: > 0 })
        {
            foreach (var source in known.Sources)
                sources.Add(Excel.CellsOf(Sheet, source) is { HasSeveral: false } cells ? new SheetRange(cells.Sheet, cells.Area) : throw ExcelErrors.MethodFailed("Consolidate", "Range"));
        }
        else
            throw ExcelErrors.MethodFailed("Consolidate", "Range");
        var function = !a.Has(1) ? PivotFunction.Sum : Functions.TryGet(a[1], out var told) ? told : throw ExcelErrors.MethodFailed("Consolidate", "Range");
        Excel.Settle(Book);
        var written = Sheet.Consolidate(Area, sources, function, a.Flag(2, false), a.Flag(3, false), a.Flag(4, false));
        await Excel.Placed(Sheet, written);
        return true;
    }

    /// <summary>The cells of a text in R1C1 notation, with or without a sheet before them.</summary>
    RangeObject Numbered(string text)
    {
        try
        {
            var formula = Sheet.ConvertFormula("=" + text, ReferenceStyle.R1C1, ReferenceStyle.A1);
            if (Excel.CellsOf(Sheet, formula[1..]) is { HasSeveral: false } cells)
                return cells;
        }
        catch (FormatException)
        {
        }
        throw ExcelErrors.MethodFailed("Consolidate", "Range");
    }
}
