using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate;

public sealed partial class Workbook
{
    Calculator? calculator;
    Culture culture = Culture.EnUS;
    DefinedNames? names;
    Tables? tables;
    ExternalLinks? links;
    bool namesChanged;

    /// <summary>The workbook's calculation.</summary>
    internal Calculator Calculator => calculator ??= new Calculator(this);

    /// <summary>
    /// The language and country the workbook is calculated for: how texts read as numbers and dates, what the logical
    /// values are called, the order of texts. Excel takes this from the user's settings; the engine calculates for
    /// English (United States) unless told otherwise.
    /// </summary>
    public Culture Culture
    {
        get => culture;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var before = culture;
            culture = value;
            if (Valued && !ReferenceEquals(before, value))
            {
                foreach (var sheet in Sheets.Where(s => s.HasCells))
                    sheet.Scenarios.Retype(before);
            }
            // The file says nothing of it: there is nothing more to save than before.
            Quietly(Edited);
        }
    }

    /// <summary>Whether scenarios were made of values, not of texts someone typed: they are said in the language of the workbook, whichever it gets.</summary>
    internal bool Valued { get; set; }

    /// <summary>
    /// The clock of the calculation: what NOW and TODAY give, and the year of a date written without one. Null for the
    /// machine's clock; a host that wants the same results on every run gives its own.
    /// </summary>
    public Func<DateTime>? Clock { get; set; }

    /// <summary>Counts what changes in the sheets and their formats: what is worked out from them holds as long as it stays.</summary>
    internal int Revision { get; set; }

    /// <summary>Counts up when sheets are added, removed or renamed: what formulas found out about sheets holds no longer.</summary>
    internal int SheetsVersion { get; private set; }

    /// <summary>Something formulas read beside cells changed (names, sheets, tables, settings): the next calculation starts from the beginning.</summary>
    internal void Edited()
    {
        changes++;
        if (calculator != null)
            calculator.Stale = true;
    }

    /// <summary>Cells changed, or what they show: a calculation that follows the changes finds them itself, another starts from the beginning.</summary>
    internal void Touched()
    {
        changes++;
        if (calculator is { Follows: false })
            calculator.Stale = true;
    }

    /// <summary>Rows were hidden or shown by a filter, or it filters otherwise: what leaves out hidden rows is to be calculated.</summary>
    internal void Filtered()
    {
        Touched();
        if (calculator != null)
            calculator.Hid = true;
    }

    /// <summary>The defined names: names for ranges, constants and formulas.</summary>
    public DefinedNames Names
    {
        get
        {
            if (names != null)
                return names;
            names = new DefinedNames(this);
            var root = markup.Root!;
            var main = root.Name.Namespace;
            var written = root.Element(main + "definedNames")?.Elements(main + "definedName").ToList() ?? [];
            HashSet<(string, string?)>? said = null;
            foreach (var element in written)
            {
                if ((string?)element.Attribute("name") is not { Length: > 0 } name)
                    continue;
                var sheet = (string?)element.Attribute("localSheetId") is { } local && int.TryParse(local, out var index) && (uint)index < (uint)sheets.Count
                    ? sheets[index] : null;
                // A name that would read as a cell has a prefix in the file alone; one that is there without it as well keeps it.
                if (DefinedNames.Plain(name) is var plain && plain.Length < name.Length)
                {
                    said ??= written.Select(e => (((string?)e.Attribute("name") ?? "").ToUpperInvariant(), (string?)e.Attribute("localSheetId"))).ToHashSet();
                    if (!said.Contains((plain.ToUpperInvariant(), (string?)element.Attribute("localSheetId"))))
                        name = plain;
                }
                names.Load(new DefinedName(name, sheet, XString.Decode(element.Value)) { Hidden = Flag(element.Attribute("hidden")), Markup = element });
            }
            return names;
        }
    }

    internal void NamesChanged()
    {
        namesChanged = true;
        Edited();
    }

    /// <summary>The tables: ranges with named columns that formulas refer to by name.</summary>
    public Tables Tables => tables ??= new Tables(this, knownTables);

    readonly Dictionary<string, Table> knownTables = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Reads the tables from their parts where these changed since.</summary>
    internal void ReadTables()
    {
        if (tables is not { IsRead: true })
            _ = Tables.Count;
    }

    /// <summary>A cell being typed into that a table is about to take, for formulas that name the table's columns by themselves.</summary>
    internal (Worksheet Sheet, int Row, int Column, Table Table)? Taking;

    /// <summary>A part is a new table's: what a table had that was in a part of its name is not the new one's.</summary>
    internal void NewTable(string part) => knownTables.Remove(part);

    /// <summary>The highest id a table got that was made since the workbook was opened.</summary>
    internal int HighestTable;

    /// <summary>
    /// Whether a table takes a row or a column that is typed right below or beside it (<see cref="Worksheet.Enter(int, int, string)"/>),
    /// as Excel's AutoCorrect has it unless told otherwise.
    /// </summary>
    public bool ExtendTables { get; set; } = true;

    /// <summary>
    /// Whether a formula typed into a cell of a table's column (<see cref="Worksheet.Enter(int, int, string)"/>) becomes
    /// that of the whole column, where the others are empty or have the column's formula, as Excel's AutoCorrect has it
    /// unless told otherwise.
    /// </summary>
    public bool FillTableFormulas { get; set; } = true;

    /// <summary>
    /// Which of Excel's error checks are made (File, Options, Formulas: error checking rules), the usual ones unless told
    /// otherwise. It is a choice of the program for its user, as in Excel, and no file keeps it.
    /// </summary>
    public ErrorCheck ErrorChecks { get; set; } = ErrorCheck.Usual;

    /// <summary>
    /// Whether windows mark the cells that fail a check with a green corner (Excel's "Enable background error
    /// checking"); <see cref="Worksheet.ErrorMarks(int, int)"/> and <see cref="Worksheet.NextError"/> tell of them either way.
    /// </summary>
    public bool BackgroundChecking { get; set; } = true;

    /// <summary>Counts the calculations: what is worked out from the cells' values holds until the next.</summary>
    internal int Calculations { get; private set; }

    /// <summary>The other workbooks formulas refer to, with the values the file keeps of their cells.</summary>
    internal ExternalLinks Links => links ??= new ExternalLinks(this, part, markup, linkStories);

    /// <summary>What is known of the links beside their parts, while these are not read again after the workbook was given an earlier state.</summary>
    Dictionary<string, ExternalBook.Story>? linkStories;

    /// <summary>
    /// Calculates every formula of the workbook anew. A formula the engine cannot calculate (a function it does not
    /// have yet, a macro's function, data from outside) keeps the value the file gives it.
    /// </summary>
    public void Calculate()
    {
        awaited = false;
        Calculator.AskAgain();
        Calculator.CalculateAll();
        Finish();
        Calculations++;
        WidenTyped();
    }

    /// <summary>
    /// Calculates what changed since the last calculation: the formulas that read changed cells, those that read these,
    /// and the ones with functions calculated every time (NOW, RAND, OFFSET, INDIRECT). The first call calculates the
    /// whole workbook and follows from then on what changes; the whole is calculated, too, after changes of names,
    /// sheets, tables and settings, after rows were put in or taken out, where a data table reads what changed, and in
    /// workbooks with circular references. The results are those <see cref="Calculate"/> gives, but for the data tables of a
    /// workbook calculated but for these (<see cref="FreeSlate.CalculationMode"/>), which keep theirs.
    /// </summary>
    public void Recalculate()
    {
        if (awaited)
        {
            awaited = false;
            Edited();
        }
        Calculator.Recalculate();
        Finish();
        Calculations++;
        WidenTyped();
    }

    /// <summary>After a calculation: what code of cells gave at once is calculated with, until none is left that does.</summary>
    void Finish()
    {
        while (Calculator.Settled())
            Calculator.Recalculate();
    }

    /// <summary>The cells formulas were typed into since the last calculation: their columns are made wide enough once their values are there.</summary>
    List<(Worksheet Sheet, int Row, int Column)>? typed;

    internal void Typed(Worksheet sheet, int row, int column) => (typed ??= []).Add((sheet, row, column));

    void WidenTyped()
    {
        if (typed == null)
            return;
        var cells = typed;
        typed = null;
        foreach (var (sheet, row, column) in cells)
        {
            if (sheets.Contains(sheet) && sheet.HasFormula(row, column))
                sheet.Widen(new RangeRef(row, column, row, column));
        }
    }

    /// <summary>
    /// Calculates a formula as if it stood in a cell, without putting it there, the way today's Excel calculates
    /// (nothing is cut to one value unless the formula says so). Of a result of several values the first is given;
    /// <see cref="EvaluateArray"/> gives all. The formula is written as files write it ("=SUM(A1:A3)*2"); the prefixes files give
    /// newer functions (_xlfn.) may be left out.
    /// </summary>
    /// <exception cref="FormatException">The text is no formula.</exception>
    /// <exception cref="NotSupportedException">The formula uses something the engine cannot calculate.</exception>
    public CellValue Evaluate(string formula, Worksheet? sheet = null, int row = 0, int column = 0)
    {
        var value = Evaluated(formula, sheet, row, column);
        return (value.IsArray ? Evaluator.Finish(value.Array.First) : value).ToCell();
    }

    /// <summary>Calculates a formula as <see cref="Evaluate"/> does and gives all values of its result, by row and column.</summary>
    public CellValue[,] EvaluateArray(string formula, Worksheet? sheet = null, int row = 0, int column = 0)
    {
        var value = Evaluated(formula, sheet, row, column);
        if (!value.IsArray)
            return new[,] { { value.ToCell() } };
        var array = value.Array;
        var result = new CellValue[array.Rows, array.Columns];
        for (var r = 0; r < array.Rows; r++)
        {
            for (var c = 0; c < array.Columns; c++)
                result[r, c] = Evaluator.Finish(array[r, c]).ToCell();
        }
        return result;
    }

    Value Evaluated(string formula, Worksheet? sheet, int row, int column)
    {
        ArgumentNullException.ThrowIfNull(formula);
        sheet ??= sheets.Find(s => s.HasCells) ?? throw new InvalidOperationException("The workbook has no sheet of cells.");
        var text = formula.StartsWith('=') ? formula[1..] : formula;
        var parts = FormulaParser.Parse(Completed(text, sheet, row, column, alone: true), row, column);
        return Calculator.Evaluate(parts, sheet, row, column, FormulaKind.Dynamic, null, out var missing)
               ?? throw new NotSupportedException($"The formula uses what the engine cannot calculate: {missing}.");
    }

    /// <summary>Writes the defined names back into the workbook part's markup where they changed.</summary>
    bool WriteNames()
    {
        if (!namesChanged || names == null)
            return false;
        var root = markup.Root!;
        var main = root.Name.Namespace;
        var element = root.Element(main + "definedNames");
        if (names.Count == 0)
        {
            element?.Remove();
            return true;
        }
        if (element == null)
        {
            element = new XElement(main + "definedNames");
            // The schema's place for the names: behind the sheets, the function groups and the external references.
            var before = root.Element(main + "externalReferences") ?? root.Element(main + "functionGroups") ?? root.Element(main + "sheets");
            if (before != null)
                before.AddAfterSelf(element);
            else
                root.AddFirst(element);
        }
        element.RemoveNodes();
        foreach (var name in names)
        {
            // A name read from the file keeps what else it said (a comment, a function group).
            var written = name.Markup != null ? new XElement(name.Markup) : new XElement(main + "definedName");
            written.RemoveNodes();
            // A name is written as the file had it, for its formulas have it so, and with a prefix where it would read as a cell.
            written.SetAttributeValue("name", (string?)name.Markup?.Attribute("name") is { } said && said.Length > name.Name.Length && DefinedNames.Plain(said) == name.Name
                ? said : name.IsBuiltIn ? name.Name : FormulaParser.Filed(name.Name, german: false));
            written.SetAttributeValue("localSheetId", name.Sheet == null ? null : name.Sheet.Index);
            if (name.Hidden != Flag(written.Attribute("hidden")))
                written.SetAttributeValue("hidden", name.Hidden ? "1" : null);
            written.SetAttributeValue("comment", name.Comment is { Length: > 0 } comment ? comment : null);
            name.WriteMacro(written);
            var text = Xlsx.Model.ModelParts.IsPlace(name) ? Xlsx.Model.ModelParts.Written(this, name) : name.Text;
            written.Add(XString.NeedsEncoding(text) ? XString.Encode(text) : text);
            element.Add(written);
        }
        return true;
    }

    /// <summary>The workbook part as it is to be saved, where its markup changed.</summary>
    byte[] WorkbookPart() => WorkbookPart(markup);

    static byte[] WorkbookPart(XDocument markup)
    {
        using var buffer = new MemoryStream();
        using (var writer = System.Xml.XmlWriter.Create(buffer, new System.Xml.XmlWriterSettings { Encoding = new UTF8Encoding(false) }))
            markup.Save(writer);
        return buffer.ToArray();
    }

    // ----------------------------------------------------------------------------------------------------------
    // A new workbook

    /// <summary>
    /// The theme of a new workbook: Calibri, the colors Office had from 2013 to 2022, and plain fills, lines and effects.
    /// A workbook without a theme is shown by each Excel in the theme that Excel begins with, in other fonts and colors.
    /// </summary>
    internal const string BlankTheme = "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"FreeSlate\"><a:themeElements><a:clrScheme name=\"Office\">"
        + "<a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>"
        + "<a:dk2><a:srgbClr val=\"44546A\"/></a:dk2><a:lt2><a:srgbClr val=\"E7E6E6\"/></a:lt2>"
        + "<a:accent1><a:srgbClr val=\"4472C4\"/></a:accent1><a:accent2><a:srgbClr val=\"ED7D31\"/></a:accent2><a:accent3><a:srgbClr val=\"A5A5A5\"/></a:accent3>"
        + "<a:accent4><a:srgbClr val=\"FFC000\"/></a:accent4><a:accent5><a:srgbClr val=\"5B9BD5\"/></a:accent5><a:accent6><a:srgbClr val=\"70AD47\"/></a:accent6>"
        + "<a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink><a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink></a:clrScheme>"
        + "<a:fontScheme name=\"FreeSlate\"><a:majorFont><a:latin typeface=\"Calibri Light\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>"
        + "<a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont></a:fontScheme>"
        + "<a:fmtScheme name=\"FreeSlate\"><a:fillStyleLst>" + PlainFill + PlainFill + PlainFill + "</a:fillStyleLst>"
        + "<a:lnStyleLst><a:ln w=\"6350\">" + PlainFill + "</a:ln><a:ln w=\"12700\">" + PlainFill + "</a:ln><a:ln w=\"19050\">" + PlainFill + "</a:ln></a:lnStyleLst>"
        + "<a:effectStyleLst>" + PlainEffect + PlainEffect + PlainEffect + "</a:effectStyleLst><a:bgFillStyleLst>" + PlainFill + PlainFill + PlainFill + "</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>";

    const string PlainFill = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>";
    const string PlainEffect = "<a:effectStyle><a:effectLst/></a:effectStyle>";

    /// <summary>A new workbook with one empty sheet.</summary>
    public static Workbook Create() => Create("Sheet1");

    /// <summary>A new workbook with empty sheets of the names given.</summary>
    public static Workbook Create(params string[] sheetNames)
    {
        ArgumentNullException.ThrowIfNull(sheetNames);
        if (sheetNames.Length == 0)
            throw new ArgumentException("A workbook has at least one sheet.", nameof(sheetNames));
        for (var i = 0; i < sheetNames.Length; i++)
        {
            CheckSheetName(sheetNames[i]);
            for (var j = 0; j < i; j++)
            {
                if (string.Equals(sheetNames[i], sheetNames[j], StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException($"Two sheets are called {sheetNames[i]}.", nameof(sheetNames));
            }
        }
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string package = "http://schemas.openxmlformats.org/package/2006/relationships";
        const string head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";
        var types = new StringBuilder(head)
            .Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">")
            .Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>")
            .Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>")
            .Append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>")
            .Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>")
            .Append("<Override PartName=\"/xl/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>");
        var book = new StringBuilder(head)
            .Append($"<workbook xmlns=\"{main}\" xmlns:r=\"{relationships}\"><bookViews><workbookView/></bookViews><sheets>");
        var bookRelationships = new StringBuilder(head).Append($"<Relationships xmlns=\"{package}\">");
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            for (var i = 0; i < sheetNames.Length; i++)
            {
                var number = i + 1;
                types.Append($"<Override PartName=\"/xl/worksheets/sheet{number}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                book.Append($"<sheet name=\"{Escape(sheetNames[i])}\" sheetId=\"{number}\" r:id=\"rId{number}\"/>");
                bookRelationships.Append($"<Relationship Id=\"rId{number}\" Type=\"{relationships}/worksheet\" Target=\"worksheets/sheet{number}.xml\"/>");
                Entry(zip, $"xl/worksheets/sheet{number}.xml", $"{head}<worksheet xmlns=\"{main}\"><sheetViews><sheetView{(i == 0 ? " tabSelected=\"1\"" : "")} workbookViewId=\"0\"/></sheetViews>"
                    + "<sheetData/><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></worksheet>");
            }
            types.Append("</Types>");
            // A workbook of the newest kind the engine calculates, as Excel makes its new ones.
            book.Append("</sheets><extLst>")
                .Append($"<ext uri=\"{CompatibilityExtension}\" xmlns:xlwcv=\"http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion\">")
                .Append("<xlwcv:version warnBelowVersion=\"2\" setVersion=\"2\"/></ext></extLst></workbook>");
            bookRelationships.Append($"<Relationship Id=\"rId{sheetNames.Length + 1}\" Type=\"{relationships}/styles\" Target=\"styles.xml\"/>")
                .Append($"<Relationship Id=\"rId{sheetNames.Length + 2}\" Type=\"{relationships}/theme\" Target=\"theme/theme1.xml\"/></Relationships>");
            Entry(zip, "[Content_Types].xml", types.ToString());
            Entry(zip, "_rels/.rels", $"{head}<Relationships xmlns=\"{package}\"><Relationship Id=\"rId1\" Type=\"{relationships}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Entry(zip, "xl/workbook.xml", book.ToString());
            Entry(zip, "xl/_rels/workbook.xml.rels", bookRelationships.ToString());
            Entry(zip, "xl/theme/theme1.xml", head + BlankTheme);
            // The least a workbook's formats are: one font, the two fills every workbook has, no border, the default cell format.
            Entry(zip, "xl/styles.xml", $"{head}<styleSheet xmlns=\"{main}\">"
                + "<fonts count=\"1\"><font><sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/></font></fonts>"
                + "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>"
                + "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
                + "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
                + "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>"
                + "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>"
                + "</styleSheet>");
        }
        var created = Open(buffer.ToArray());
        created.New = true;
        created.begunWith = sheetNames.Length;
        return created;

        static void Entry(ZipArchive zip, string name, string content)
        {
            using var stream = zip.CreateEntry(name, CompressionLevel.Optimal).Open();
            stream.Write(Encoding.UTF8.GetBytes(content));
        }

        static string Escape(string text) => text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
    }

    /// <summary>A sheet's name has 1 to 31 characters, none of : \ / ? * [ ], and no apostrophe at either end.</summary>
    static void CheckSheetName(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (name.Length > 31 || name.AsSpan().IndexOfAny(":\\/?*[]") >= 0 || name[0] == '\'' || name[^1] == '\'')
            throw new ArgumentException($"'{name}' cannot be a sheet's name.", nameof(name));
    }
}
