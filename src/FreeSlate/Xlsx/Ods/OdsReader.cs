using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// Turns an OpenDocument spreadsheet into the workbook package Excel makes of it opening the file: the sheets with
/// their cells (values, formulas, formats), columns and rows, merged cells, hyperlinks, notes, validations, the
/// defined names, the window's settings and the document's properties. What Excel takes from the file and how it
/// takes it is measured (XlsxCheck ods): Excel opens the file and saves it as .xlsx, and the engine is held against that.
/// </summary>
sealed partial class OdsReader
{
    /// <summary>The most cells a file may give the workbook: a hostile file repeats rows and cells to no end.</summary>
    const long MaxCells = 20_000_000;

    readonly OdfPackage package;
    readonly BookFonts fonts;
    readonly OdsStyles styles;
    readonly XlsxStyles xlsx = new();
    readonly OdsCellFormats formats;
    readonly XlsxStrings strings = new();
    readonly List<OdsSheet> sheets = [];
    readonly List<OdsName> names = [];
    readonly Dictionary<string, OdsValidation> validations = new(StringComparer.Ordinal);
    readonly List<OdsRange> databaseRanges = [];

    /// <summary>The sheets the workbook names otherwise than the file, by the file's names.</summary>
    readonly Dictionary<string, string> renamed = new(StringComparer.Ordinal);
    long cells;

    /// <summary>The texts of cells that formulas name others by.</summary>
    readonly OdsLabels labels;

    /// <summary>The day the file counts dates from (table:null-date): 30 December 1899 unless it says otherwise.</summary>
    DateTime nullDate = new(1899, 12, 30);

    OdsReader(OdfPackage package, BookFonts fonts)
    {
        (this.package, this.fonts) = (package, fonts);
        styles = new() { ByFamily = !ByExcel, ByOthers = !ByExcel && !Ours };
        labels = new OdsLabels(sheets);
        formats = new OdsCellFormats(styles, xlsx) { Sizes = ByExcel || Ours ? null : onPaper };
    }

    /// <summary>The bytes of the workbook package the spreadsheet becomes: its cells, columns and rows; what more there is <see cref="Complete"/> adds.</summary>
    byte[] Read()
    {
        if (package.TryRead("styles.xml") is { } stylesPart)
        {
            using var reader = OdfPackage.Reader(stylesPart);
            var document = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
            if (document.Root != null)
                styles.Read(commonLooks = document.Root, content: false);
        }
        ReadContent(package.Read("content.xml"));
        var settings = package.TryRead("settings.xml") is { } settingsPart ? OdsSettings.Read(settingsPart) : new OdsSettings();
        historyLocked = settings.Document.GetValueOrDefault("TrackedChangesProtectionKey") is { Length: > 0 };
        if (sheets.Count == 0)
            sheets.Add(new OdsSheet("Sheet1"));
        Rename();
        return Package(settings);
    }

    /// <summary>Gives the sheets names a workbook takes: no longer than 31 characters (measured: cut there), without those that part references, each once.</summary>
    void Rename()
    {
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in sheets)
        {
            var valid = string.Concat(sheet.Source.Select(c => c is ':' or '\\' or '/' or '?' or '*' or '[' or ']' || char.IsControl(c) ? '_' : c)).Trim('\'');
            if (valid.Length == 0)
                valid = "Sheet";
            var name = valid.Length > 31 ? valid[..31] : valid;
            for (var n = 2; !taken.Add(name); n++)
            {
                var number = $" ({n.ToString(CultureInfo.InvariantCulture)})";
                name = valid[..Math.Min(valid.Length, 31 - number.Length)] + number;
            }
            sheet.Name = name;
            if (name != sheet.Source)
                renamed.TryAdd(sheet.Source, name);
        }
    }

    void ReadContent(byte[] content)
    {
        using var reader = OdfPackage.Reader(content);
        reader.MoveToContent();
        if (reader.LocalName != "document-content" || reader.NamespaceURI != OdsNs.Office)
            throw new InvalidDataException("The file's content.xml holds no document.");
        if (reader.IsEmptyElement)
            return;
        var depth = reader.Depth;
        reader.Read();
        var head = new XElement("head");
        var started = false;
        while (!reader.EOF && reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }
            if (reader.NamespaceURI == OdsNs.Office && reader.LocalName is "font-face-decls" or "automatic-styles")
            {
                var part = (XElement)XNode.ReadFrom(reader);
                head.Add(part);
                looks.Add(part);
                continue;
            }
            if (reader.NamespaceURI == OdsNs.Office && reader.LocalName == "body")
            {
                if (!started)
                {
                    styles.Read(head, content: true);
                    formats.Start();
                    started = true;
                }
                Body(reader);
                continue;
            }
            reader.Skip();
        }
        if (!started)
        {
            styles.Read(head, content: true);
            formats.Start();
        }
    }

    void Body(XmlReader reader)
    {
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return;
        }
        var depth = reader.Depth;
        reader.Read();
        while (!reader.EOF && reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }
            if (reader.NamespaceURI == OdsNs.Office && reader.LocalName == "spreadsheet")
                Spreadsheet(reader);
            else
                reader.Skip();
        }
        if (reader.NodeType == XmlNodeType.EndElement)
            reader.Read();
    }

    /// <summary>Whether the structure of the spreadsheet is protected, and what the file says of the password.</summary>
    bool structured;
    OdsKey? structureKey;

    void Spreadsheet(XmlReader reader)
    {
        structured = reader.GetAttribute("structure-protected", OdsNs.Table) == "true";
        structureKey = OdsKey.Read(reader);
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return;
        }
        var depth = reader.Depth;
        reader.Read();
        while (!reader.EOF && reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }
            if (reader.NamespaceURI != OdsNs.Table)
            {
                reader.Skip();
                continue;
            }
            switch (reader.LocalName)
            {
                case "calculation-settings":
                    CalculationSettings((XElement)XNode.ReadFrom(reader));
                    break;
                case "tracked-changes":
                    changes = (XElement)XNode.ReadFrom(reader);
                    break;
                case "content-validations":
                    Validations((XElement)XNode.ReadFrom(reader));
                    break;
                case "table":
                    Table(reader);
                    break;
                case "named-expressions":
                    Names((XElement)XNode.ReadFrom(reader), null);
                    break;
                case "database-ranges":
                    DatabaseRanges((XElement)XNode.ReadFrom(reader));
                    break;
                case "data-pilot-tables":
                    pivots.AddRange(((XElement)XNode.ReadFrom(reader)).Elements(Pilot));
                    break;
                case "label-ranges":
                    labels.Take((XElement)XNode.ReadFrom(reader));
                    break;
                case "consolidation":
                    consolidation = (XElement)XNode.ReadFrom(reader);
                    break;
                default:
                    reader.Skip();
                    break;
            }
        }
        if (reader.NodeType == XmlNodeType.EndElement)
            reader.Read();
    }

    void CalculationSettings(XElement settings)
    {
        if ((string?)settings.Element(OdsNs.XTable + "null-date")?.Attribute(OdsNs.XTable + "date-value") is { } date
            && DateTime.TryParse(date, CultureInfo.InvariantCulture, DateTimeStyles.None, out var day))
            nullDate = day.Date;
        labels.Finds = (string?)settings.Attribute(OdsNs.XTable + "automatic-find-labels") != "false";
        iteration = settings.Element(OdsNs.XTable + "iteration");
        asShown = (string?)settings.Attribute(OdsNs.XTable + "precision-as-shown") == "true";
        wholeCells = (string?)settings.Attribute(OdsNs.XTable + "search-criteria-must-apply-to-whole-cell") != "false";
    }

    /// <summary>Whether what filters look for has to be the whole text of a cell, not a part of it.</summary>
    bool wholeCells = true;

    /// <summary>Whether formulas count with what the cells show instead of what they hold.</summary>
    bool asShown;

    /// <summary>How often formulas that lead back to themselves are calculated, where the file says it.</summary>
    XElement? iteration;

    /// <summary>The workbook's date system: 1904 where the file counts from 1 January 1904.</summary>
    bool Date1904 => nullDate == new DateTime(1904, 1, 1);

    /// <summary>A date and time of the file as the number of a day of the workbook.</summary>
    double? Serial(string text)
    {
        if (!DateTime.TryParse(text.Trim(), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind | DateTimeStyles.AllowWhiteSpaces, out var date))
            return null;
        date = DateTime.SpecifyKind(date, DateTimeKind.Unspecified);
        // The days of January and February 1900 have a number less in Excel than in the program that wrote the file, whose day 0, 30 December 1899, has a time
        // of day alone here as there; older ones have no number in Excel and keep that of the file. Excel itself reads 31 December 1899 as 0 and no day before it.
        var first = new DateTime(1899, 12, 30);
        return !Date1904 && date < first.AddDays(1) ? (date - first).TotalDays : DateSerial.FromDateTime(date, Date1904);
    }

    /// <summary>A duration (PT12H30M15S, P1DT2H) in days.</summary>
    static double? Duration(string text)
    {
        var value = text.Trim();
        var negative = value.StartsWith('-');
        if (negative)
            value = value[1..];
        if (!value.StartsWith('P'))
            return null;
        double days = 0;
        var number = new StringBuilder();
        var time = false;
        foreach (var c in value.AsSpan(1))
        {
            if (char.IsAsciiDigit(c) || c is '.' or ',')
            {
                number.Append(c == ',' ? '.' : c);
                continue;
            }
            if (c == 'T')
            {
                time = true;
                continue;
            }
            if (!double.TryParse(number.ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, out var amount))
                return null;
            number.Clear();
            days += (c, time) switch
            {
                ('Y', false) => amount * 365,
                ('M', false) => amount * 30,
                ('W', false) => amount * 7,
                ('D', false) => amount,
                ('H', true) => amount / 24,
                ('M', true) => amount / 1440,
                ('S', true) => amount / 86400,
                _ => double.NaN,
            };
        }
        if (number.Length > 0 || double.IsNaN(days))
            return null;
        return negative ? -days : days;
    }

    void Validations(XElement element)
    {
        foreach (var validation in element.Elements(OdsNs.XTable + "content-validation"))
        {
            if ((string?)validation.Attribute(OdsNs.XTable + "name") is { } name)
                validations.TryAdd(name, OdsValidation.Read(validation));
        }
    }

    void Names(XElement element, OdsSheet? sheet)
    {
        foreach (var child in element.Elements())
        {
            var name = (string?)child.Attribute(OdsNs.XTable + "name");
            if (name == null)
                continue;
            string? formula = null;
            if (child.Name == OdsNs.XTable + "named-range")
            {
                var range = (string?)child.Attribute(OdsNs.XTable + "cell-range-address");
                formula = range == null ? null : "of:=[" + range.Trim() + "]";
            }
            else if (child.Name == OdsNs.XTable + "named-expression")
            {
                var expression = (string?)child.Attribute(OdsNs.XTable + "expression");
                formula = expression == null || expression.Contains(':') && expression.IndexOf(':') < expression.IndexOf('=') ? expression : "of:=" + expression.TrimStart('=');
            }
            // How LibreOffice says it, which has one word for ranges and one for expressions.
            var hidden = (string?)child.Attribute(OdsNs.XLoext + "hidden") == "true" || ((string?)child.Attribute(OdsNs.XTable + "range-usable-as"))?.Split(' ').Contains("hidden") == true;
            if (formula != null)
                names.Add(new OdsName(name, sheet, formula, hidden, Base((string?)child.Attribute(OdsNs.XTable + "base-cell-address"), default)));
        }
    }

    void DatabaseRanges(XElement element)
    {
        foreach (var range in element.Elements(OdsNs.XTable + "database-range"))
        {
            var name = (string?)range.Attribute(OdsNs.XTable + "name") ?? "";
            if (OdsReferences.Address((string?)range.Attribute(OdsNs.XTable + "target-range-address")) is not var (sheet, area))
                continue;
            var buttons = (string?)range.Attribute(OdsNs.XTable + "display-filter-buttons") == "true";
            // One sorted from left to right Excel takes for one that was not sorted (measured).
            var sort = (string?)range.Attribute(OdsNs.XTable + "orientation") == "column" ? null : range.Element(OdsNs.XTable + "sort");
            databaseRanges.Add(new OdsRange(name, sheet, area, buttons, (string?)range.Attribute(OdsNs.XTable + "contains-header") != "false",
                (string?)range.Attribute(OdsNs.XCalcext + "contains-footer") == "true", range.Element(OdsNs.XTable + "filter"), sort));
        }
    }

    /// <summary>How many tables the file has so far, with those that become no sheets.</summary>
    int tables;

    /// <summary>A table: a sheet with its columns, rows and cells.</summary>
    void Table(XmlReader reader)
    {
        var name = reader.GetAttribute("name", OdsNs.Table) ?? $"Sheet{sheets.Count + 1}";
        var place = tables++;
        // What the file keeps of another file's cells is no sheet of this one ('file:///C:/book.xlsx'#Sheet1).
        var elsewhere = Kept(name);
        var sheet = new OdsSheet(name)
        {
            StyleName = reader.GetAttribute("style-name", OdsNs.Table),
            Protected = reader.GetAttribute("protected", OdsNs.Table) == "true",
            Key = OdsKey.Read(reader),
            PrintRanges = reader.GetAttribute("print-ranges", OdsNs.Table),
            Prints = reader.GetAttribute("print", OdsNs.Table) != "false",
            Table = place,
        };
        var tableStyle = styles.Find(sheet.StyleName, "table");
        if (tableStyle != null)
        {
            var properties = styles.Resolved(tableStyle, "table");
            sheet.Hidden = properties.GetValueOrDefault("table:display") == "false";
            sheet.TabColor = OdsCellFormats.Color(properties.GetValueOrDefault("tableooo:tab-color") ?? properties.GetValueOrDefault("table:tab-color"));
            sheet.RightToLeft = properties.GetValueOrDefault("style:writing-mode") is "rl-tb" or "rl";
        }
        if (elsewhere is var (address, held))
            kept.Add((address, held, sheet));
        else
            sheets.Add(sheet);
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return;
        }
        var depth = reader.Depth;
        reader.Read();
        var state = new TableState(sheet);
        while (!reader.EOF && reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }
            TableChild(reader, state, 0);
        }
        if (reader.NodeType == XmlNodeType.EndElement)
            reader.Read();
        sheet.Traced.AddRange(traced);
        traced.Clear();
        if (state.Scenario is { } scenario)
        {
            // Another set of values for cells of the table before it, no sheet of its own (measured: Excel leaves it out).
            sheets.Remove(sheet);
            names.RemoveAll(n => n.Sheet == sheet);
            if (sheets.Count > 0)
                sheets[^1].Scenarios.Add((scenario, sheet));
        }
    }

    /// <summary>Where the reading of a table stands: the next column and row, the columns read.</summary>
    sealed class TableState(OdsSheet sheet)
    {
        public readonly OdsSheet Sheet = sheet;
        public int Column, Row;
        public XElement? Scenario;
    }

    void TableChild(XmlReader reader, TableState state, int level)
    {
        if (reader.NamespaceURI != OdsNs.Table)
        {
            if (reader.NamespaceURI == OdsNs.Calcext && reader.LocalName == "conditional-formats")
            {
                state.Sheet.ConditionalFormats = (XElement)XNode.ReadFrom(reader);
                return;
            }
            if (reader.NamespaceURI == OdsNs.Calcext && reader.LocalName == "sparkline-groups")
            {
                state.Sheet.Sparklines = (XElement)XNode.ReadFrom(reader);
                return;
            }
            if (reader.NamespaceURI == OdsNs.Loext && reader.LocalName == "table-protection")
            {
                var allowed = OdsWriter.Allowed.Where(a => reader.GetAttribute(a.Word, a.Own ? Docx.Wml.Own.NamespaceName : OdsNs.Loext) == "true");
                state.Sheet.Allowed = allowed.Aggregate(SheetAllowances.None, (all, a) => all | a.Allowance);
                reader.Skip();
                return;
            }
            if (reader.NamespaceURI == OdsNs.Office && reader.LocalName == "forms")
            {
                Forms((XElement)XNode.ReadFrom(reader));
                return;
            }
            reader.Skip();
            return;
        }
        switch (reader.LocalName)
        {
            case "table-column":
                Column(reader, state, level);
                break;
            case "table-row":
                Row(reader, state, level);
                break;
            case "table-column-group" or "table-row-group":
                {
                    var collapsed = reader.GetAttribute("display", OdsNs.Table) == "false";
                    Group(reader, state, level + 1, collapsed);
                    break;
                }
            case "table-header-columns":
                {
                    var first = state.Column;
                    Group(reader, state, level, false);
                    if (state.Column > first)
                        state.Sheet.HeaderColumns ??= (first, state.Column - 1);
                    break;
                }
            case "table-header-rows":
                {
                    var first = state.Row;
                    Group(reader, state, level, false);
                    if (state.Row > first)
                        state.Sheet.HeaderRows ??= (first, state.Row - 1);
                    break;
                }
            case "table-columns" or "table-rows":
                Group(reader, state, level, false);
                break;
            case "named-expressions":
                Names((XElement)XNode.ReadFrom(reader), state.Sheet);
                break;
            case "shapes":
                state.Sheet.Shapes = Numbered(reader);
                break;
            case "scenario":
                state.Scenario = (XElement)XNode.ReadFrom(reader);
                break;
            default:
                reader.Skip();
                break;
        }
    }

    void Group(XmlReader reader, TableState state, int level, bool collapsed)
    {
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return;
        }
        var depth = reader.Depth;
        reader.Read();
        while (!reader.EOF && reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }
            TableChild(reader, state, level);
        }
        if (reader.NodeType == XmlNodeType.EndElement)
            reader.Read();
    }

    void Column(XmlReader reader, TableState state, int level)
    {
        var repeated = Count(reader.GetAttribute("number-columns-repeated", OdsNs.Table));
        var first = state.Column;
        var count = (int)Math.Min(repeated, Grid.Columns - first);
        if (count > 0)
        {
            state.Sheet.Columns.Add(new OdsColumn(first, count, reader.GetAttribute("style-name", OdsNs.Table),
                reader.GetAttribute("default-cell-style-name", OdsNs.Table), reader.GetAttribute("visibility", OdsNs.Table) ?? "visible", level));
            state.Column += count;
        }
        reader.Skip();
    }

    /// <summary>A repetition count: 1 where none is given or it is not a positive number.</summary>
    static long Count(string? text) =>
        long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) && value > 0 ? value : 1;

    /// <summary>A row, repeated as often as it says, with its cells.</summary>
    void Row(XmlReader reader, TableState state, int level)
    {
        var sheet = state.Sheet;
        // A row said to repeat more often than a sheet has rows stands once (measured: 5,000,000 times).
        var repeated = Count(reader.GetAttribute("number-rows-repeated", OdsNs.Table));
        if (repeated > Grid.Rows)
            repeated = 1;
        var first = state.Row;
        var count = (int)Math.Min(repeated, Grid.Rows - first);
        var row = new OdsRow(first, Math.Max(count, 0), reader.GetAttribute("style-name", OdsNs.Table), reader.GetAttribute("default-cell-style-name", OdsNs.Table),
            reader.GetAttribute("visibility", OdsNs.Table) ?? "visible", level);
        state.Row += Math.Max(count, 0);
        if (reader.IsEmptyElement || count <= 0)
        {
            if (count > 0)
                sheet.Rows.Add(row);
            reader.Skip();
            return;
        }
        var depth = reader.Depth;
        reader.Read();
        var column = 0;
        while (!reader.EOF && reader.Depth > depth)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }
            if (reader.NamespaceURI == OdsNs.Table && reader.LocalName is "table-cell" or "covered-table-cell")
                Cell(reader, row, ref column, reader.LocalName == "covered-table-cell");
            else
                reader.Skip();
        }
        if (reader.NodeType == XmlNodeType.EndElement)
            reader.Read();
        cells += row.Cells.Count(c => c.HasContent) * (long)row.Count;
        if (cells > MaxCells)
            throw new InvalidDataException("The file has more cells than the engine reads.");
        sheet.Rows.Add(row);
    }

    void Cell(XmlReader reader, OdsRow row, ref int column, bool covered)
    {
        var repeated = Count(reader.GetAttribute("number-columns-repeated", OdsNs.Table));
        var first = column;
        var count = (int)Math.Min(repeated, Grid.Columns - first);
        column = (int)Math.Min(first + repeated, Grid.Columns);
        if (count <= 0)
        {
            reader.Skip();
            return;
        }
        var cell = new OdsCell(first, count)
        {
            Covered = covered,
            Style = reader.GetAttribute("style-name", OdsNs.Table),
            ValueType = reader.GetAttribute("value-type", OdsNs.Office),
            Value = reader.GetAttribute("value", OdsNs.Office),
            DateValue = reader.GetAttribute("date-value", OdsNs.Office),
            TimeValue = reader.GetAttribute("time-value", OdsNs.Office),
            BooleanValue = reader.GetAttribute("boolean-value", OdsNs.Office),
            StringValue = reader.GetAttribute("string-value", OdsNs.Office),
            Formula = reader.GetAttribute("formula", OdsNs.Table),
            Validation = reader.GetAttribute("content-validation-name", OdsNs.Table),
            ExtType = reader.GetAttribute("value-type", OdsNs.Calcext),
            ColumnsSpanned = (int)Math.Min(Count(reader.GetAttribute("number-columns-spanned", OdsNs.Table)), Grid.Columns),
            RowsSpanned = (int)Math.Min(Count(reader.GetAttribute("number-rows-spanned", OdsNs.Table)), Grid.Rows),
            MatrixColumns = (int)Math.Min(Count(reader.GetAttribute("number-matrix-columns-spanned", OdsNs.Table)), Grid.Columns),
            MatrixRows = (int)Math.Min(Count(reader.GetAttribute("number-matrix-rows-spanned", OdsNs.Table)), Grid.Rows),
            Matrix = reader.GetAttribute("number-matrix-columns-spanned", OdsNs.Table) != null || reader.GetAttribute("number-matrix-rows-spanned", OdsNs.Table) != null,
        };
        if (!reader.IsEmptyElement)
        {
            var depth = reader.Depth;
            reader.Read();
            var paragraphs = new List<OdsParagraph>();
            while (!reader.EOF && reader.Depth > depth)
            {
                if (reader.NodeType != XmlNodeType.Element)
                {
                    reader.Read();
                    continue;
                }
                if (reader.NamespaceURI == OdsNs.Text && reader.LocalName is "p" or "h")
                    paragraphs.Add(OdsText.Paragraph(reader, asWritten: !ByExcel && !Ours));
                else if (reader.NamespaceURI == OdsNs.Office && reader.LocalName == "annotation")
                    cell.Annotation = (XElement)XNode.ReadFrom(reader);
                else if (reader.NamespaceURI == OdsNs.Draw)
                    (cell.Shapes ??= []).Add(Numbered(reader));
                else if (reader.NamespaceURI == OdsNs.Table && reader.LocalName == "detective")
                    Trace((XElement)XNode.ReadFrom(reader), row, first, count);
                else
                    reader.Skip();
            }
            if (reader.NodeType == XmlNodeType.EndElement)
                reader.Read();
            cell.Paragraphs = paragraphs;
        }
        else
            reader.Read();
        row.Cells.Add(cell);
    }
}
