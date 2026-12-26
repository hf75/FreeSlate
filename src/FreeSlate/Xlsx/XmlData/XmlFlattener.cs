using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.XmlData;

/// <summary>
/// Lays an XML document of any kind out as one sheet, as Excel opens one it has no schema for (Workbooks.Open, and Workbooks.OpenXML with the
/// document alone; measured with some 80 documents). The root element's name stands in A1, the paths of what the document holds in the second
/// row, in the order of their names, and beneath them a row for each element that comes several times. What comes once is said again in every row
/// that belongs to it; where that is a number, a second column (/path/#agg) has it once, for sums to be right. An element that comes several
/// times and has several rows of its own gets a number (/path/#id).
/// </summary>
sealed class XmlFlattener
{
    /// <summary>Elements that stand at the same path.</summary>
    sealed class Node(string header)
    {
        /// <summary>The path as the sheet says it; empty for the root element.</summary>
        public readonly string Header = header;

        public readonly Dictionary<XName, Node> Elements = [];
        public readonly Dictionary<XName, Column> Attributes = [];

        /// <summary>The elements in the order of their names, the order rows come in.</summary>
        public (XName Name, Node Node)[] Sorted = [];

        /// <summary>Whether it comes more than once within one element, whether its own text does, and whether it is flat: nothing in it comes more than once.</summary>
        public bool Repeats, TextRepeats, IsFlat;

        public Column? Text, Number;

        /// <summary>The number given last to an element that has rows of its own.</summary>
        public int Last;
    }

    /// <summary>A path that has a value, or an element's number.</summary>
    sealed class Column(string header, bool isId = false)
    {
        public readonly string Header = header;
        public readonly bool IsId = isId;

        /// <summary>What the columns are ordered by: a number of an element comes before the element's own text.</summary>
        public string Order => IsId ? Header[..^"#id".Length] : Header + "/";
        public int Place;

        /// <summary>The column that has the number once, where there is one.</summary>
        public Column? Once;

        /// <summary>Whether what it holds comes once in the element around it, and whether all of it reads as numbers.</summary>
        public bool ComesOnce, HasValue, IsNumeric = true;
    }

    readonly Worksheet sheet;
    readonly Culture culture;
    readonly int year;
    readonly List<Column> columns = [];
    readonly Dictionary<string, (CellValue Value, string? Format, bool IsQuoted, bool IsNumber)> known = new(StringComparer.Ordinal);

    XmlFlattener(Worksheet sheet)
    {
        this.sheet = sheet;
        culture = sheet.Workbook.Culture;
        year = (sheet.Workbook.Clock?.Invoke() ?? DateTime.Now).Year;
    }

    /// <summary>Lays a document out on an empty sheet.</summary>
    /// <exception cref="InvalidDataException">It has more rows or columns than a sheet.</exception>
    public static void Lay(Worksheet sheet, XElement root) => new XmlFlattener(sheet).Lay(root);

    void Lay(XElement root)
    {
        var top = new Node("");
        Learn(root, top);
        Settle(top, root.Name);
        columns.Sort(Order);
        for (var i = 0; i < columns.Count; i++)
            columns[i].Place = i;

        var rows = new List<string?[]>();
        Rows(root, top, rows);
        rows.RemoveAll(r => Array.TrueForAll(r, static v => v == null));
        if (rows.Count > Grid.Rows - 2)
            throw new InvalidDataException("The document has more rows than a sheet.");

        // A number that comes once is said a second time, in the first of its rows, where there is more than one row and more than that one column.
        var given = new List<(Column? From, Column Column)>();
        foreach (var column in columns)
        {
            given.Add((null, column));
            if (column is { ComesOnce: true, HasValue: true, IsNumeric: true } && rows.Count > 1 && columns.Count(c => !c.IsId) > 1)
                given.Add((column, new Column(column.Header + "/#agg")));
        }
        given.Sort((a, b) => Order(a.Column, b.Column));
        if (given.Count > Grid.Columns)
            throw new InvalidDataException("The document has more columns than a sheet.");

        sheet.PutValue(0, 0, CellValue.From("/" + Said(root, root.Name)));
        for (var i = 0; i < given.Count; i++)
            sheet.PutValue(1, i, CellValue.From(given[i].Column.Header));
        sheet.Format(new RangeRef(0, 0, 0, 0), new FormatChange { Bold = true });
        if (given.Count > 0)
            sheet.Format(new RangeRef(1, 0, 1, given.Count - 1), new FormatChange { Bold = true });

        for (var i = 0; i < given.Count; i++)
        {
            var (from, column) = given[i];
            for (var row = 0; row < rows.Count; row++)
            {
                if ((from == null ? rows[row][column.Place] : firsts.Contains((from.Place, rows[row])) ? rows[row][from.Place] : null) is { } text)
                    Put(row + 2, i, column.IsId ? (CellValue.From(double.Parse(text, CultureInfo.InvariantCulture)), null, false, true) : Read(text));
            }
        }
    }

    void Put(int row, int column, (CellValue Value, string? Format, bool IsQuoted, bool IsNumber) read)
    {
        sheet.PutValue(row, column, read.Value);
        if (read.Format != null)
            sheet.PutNumberFormat(row, column, read.Format);
        if (read.IsQuoted)
            sheet.Quote(row, column, read.Value.Text ?? "");
    }

    // ---------------------------------------------------------------- what the document holds

    /// <summary>The order of the names of columns: Excel's own of texts, a path before those that go on from it.</summary>
    int Order(Column a, Column b) => culture.Compare(a.Order, b.Order, matchCase: true) is var order && order != 0 ? order : b.IsId.CompareTo(a.IsId);

    static string Said(XElement at, XName name) => name.Namespace != XNamespace.None && at.GetPrefixOfNamespace(name.Namespace) is { Length: > 0 } prefix ? prefix + ":" + name.LocalName : name.LocalName;

    /// <summary>What stands between blanks and line ends is the text; one that says xml:space="preserve" keeps them.</summary>
    static string? TextOf(XNode node, bool preserves) =>
        node is XText { Value: var value } && value.Trim(' ', '\t', '\r', '\n') is { Length: > 0 } text ? preserves ? value : text : null;

    static IEnumerable<string> TextsOf(XElement element)
    {
        var preserves = (string?)element.AncestorsAndSelf().Attributes(XNamespace.Xml + "space").FirstOrDefault() == "preserve";
        return element.Nodes().Select(n => TextOf(n, preserves)).OfType<string>();
    }

    void Learn(XElement element, Node node)
    {
        var texts = 0;
        foreach (var text in TextsOf(element))
        {
            texts++;
            node.Text ??= new Column(node.Header.Length == 0 ? "/#text" : node.Header);
            Learn(node.Text, text);
        }
        node.TextRepeats |= texts > 1;
        foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration))
        {
            if (!node.Attributes.TryGetValue(attribute.Name, out var column))
                node.Attributes.Add(attribute.Name, column = new Column(node.Header + "/@" + Said(element, attribute.Name)));
            Learn(column, attribute.Value);
        }
        var seen = new HashSet<XName>();
        foreach (var child in element.Elements())
        {
            if (!node.Elements.TryGetValue(child.Name, out var inner))
                node.Elements.Add(child.Name, inner = new Node(node.Header + "/" + Said(child, child.Name)));
            inner.Repeats |= !seen.Add(child.Name);
            Learn(child, inner);
        }
    }

    void Learn(Column column, string text)
    {
        if (text.Length == 0)
            return;
        column.HasValue = true;
        column.IsNumeric = column.IsNumeric && Read(text).IsNumber;
    }

    /// <summary>What can be said of a path once the whole document is known: its columns, and whether it has rows of its own.</summary>
    void Settle(Node node, XName name)
    {
        node.Sorted = [.. node.Elements.Select(e => (e.Key, e.Value))];
        Array.Sort(node.Sorted, (a, b) => culture.Compare(a.Node.Header + "/", b.Node.Header + "/", matchCase: true));
        foreach (var (inner, child) in node.Sorted)
            Settle(child, inner);
        node.IsFlat = !node.TextRepeats && Array.TrueForAll(node.Sorted, static c => c.Node is { Repeats: false, IsFlat: true });
        // An element that is empty everywhere is there all the same; the root element has its name in A1.
        if (node.Text == null && node.Attributes.Count == 0 && node.Elements.Count == 0 && node.Header.Length > 0)
            node.Text = new Column(node.Header);
        if (node.Text is { } text)
        {
            text.ComesOnce = !node.Repeats && !node.TextRepeats;
            columns.Add(text);
        }
        foreach (var attribute in node.Attributes.Values)
        {
            attribute.ComesOnce = !node.Repeats;
            columns.Add(attribute);
        }
        if (node.Repeats && !node.IsFlat)
            columns.Add(node.Number = new Column(node.Header + "/#id", isId: true));
    }

    // ---------------------------------------------------------------- its rows

    /// <summary>The rows whose value in a column is the first of an element's: they have the number once more.</summary>
    readonly HashSet<(int Column, string?[] Row)> firsts = [];

    void Rows(XElement element, Node node, List<string?[]> rows)
    {
        var first = rows.Count;
        foreach (var (name, child) in node.Sorted)
        {
            if (child is { Repeats: false, IsFlat: true })
                continue;
            foreach (var inner in element.Elements(name))
                Rows(inner, child, rows);
        }
        if (node.TextRepeats)
        {
            foreach (var text in TextsOf(element))
            {
                rows.Add(new string?[columns.Count]);
                rows[^1][node.Text!.Place] = text;
            }
        }
        if (rows.Count == first)
            rows.Add(new string?[columns.Count]);
        if (node.Number != null)
            Fill(node.Number, (++node.Last).ToString(CultureInfo.InvariantCulture), rows, first);
        Fill(element, node, rows, first);
    }

    /// <summary>Says in all rows of an element what comes once in it.</summary>
    void Fill(XElement element, Node node, List<string?[]> rows, int first)
    {
        if (!node.TextRepeats && node.Text != null && TextsOf(element).FirstOrDefault() is { } text)
            Fill(node.Text, text, rows, first);
        foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Value.Length > 0))
            Fill(node.Attributes[attribute.Name], attribute.Value, rows, first);
        foreach (var child in element.Elements())
        {
            if (node.Elements[child.Name] is { Repeats: false, IsFlat: true } inner)
                Fill(child, inner, rows, first);
        }
    }

    void Fill(Column column, string text, List<string?[]> rows, int first)
    {
        for (var i = first; i < rows.Count; i++)
            rows[i][column.Place] = text;
        if (column.ComesOnce)
            firsts.Add((column.Place, rows[first]));
    }

    // ---------------------------------------------------------------- its values

    /// <summary>
    /// What a text of the document is in a cell: a day or a time as XML writes them, a number as XML or as English writes it, then what the
    /// workbook's language takes it for; a day in its notation stays a text.
    /// </summary>
    (CellValue Value, string? Format, bool IsQuoted, bool IsNumber) Read(string text)
    {
        if (known.TryGetValue(text, out var read))
            return read;
        read = ReadNew(text);
        if (known.Count < 100_000)
            known.Add(text, read);
        return read;
    }

    (CellValue Value, string? Format, bool IsQuoted, bool IsNumber) ReadNew(string text)
    {
        if (Day(text, sheet.Workbook.Date1904, out var serial, out var hasTime))
            return (CellValue.From(serial), hasTime ? "m/d/yyyy h:mm" : "m/d/yyyy", false, false);
        if (IsNumber(text) && double.TryParse(text, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number))
            return (CellValue.From(number), null, false, true);
        var value = culture.ReadEntry(text, sheet.Workbook.Date1904, year, true, out var shape, file: true);
        if (value.IsNumber)
        {
            // Days, times and fractions of the workbook's language stay what they are.
            if (shape is not (EntryShape.None or EntryShape.Grouped or EntryShape.GroupedDecimals or EntryShape.Percent or EntryShape.PercentDecimals or EntryShape.Scientific
                or >= EntryShape.Currency and <= EntryShape.EuroAfterDecimals))
                return (CellValue.From(text), "@", false, false);
            return (value, culture.EntryFormat(shape, file: true), false, true);
        }
        if (value.IsText)
            return (value, shape == EntryShape.Scientific ? culture.EntryFormat(shape, file: true) : null, text[0] is '=' or '\'', false);
        return (value, null, false, false);
    }

    /// <summary>A number with a point for its decimals and commas between groups of three, if any, as "1,234.5" and "-5e+3".</summary>
    static bool IsNumber(string text)
    {
        var span = text.AsSpan().Trim(' ');
        if (span.Length > 0 && span[0] is '+' or '-')
            span = span[1..];
        var digits = 0;
        while (digits < span.Length && char.IsAsciiDigit(span[digits]))
            digits++;
        var i = digits;
        if (digits is > 0 and <= 3)
        {
            while (i + 3 < span.Length && span[i] == ',' && char.IsAsciiDigit(span[i + 1]) && char.IsAsciiDigit(span[i + 2]) && char.IsAsciiDigit(span[i + 3]))
                i += 4;
        }
        var has = digits > 0;
        if (i < span.Length && span[i] == '.')
        {
            i++;
            while (i < span.Length && char.IsAsciiDigit(span[i]))
                (i, has) = (i + 1, true);
        }
        if (!has)
            return false;
        if (i < span.Length && span[i] is 'e' or 'E')
        {
            i++;
            if (i < span.Length && span[i] is '+' or '-')
                i++;
            var from = i;
            while (i < span.Length && char.IsAsciiDigit(span[i]))
                i++;
            if (i == from)
                return false;
        }
        return i == span.Length;
    }

    /// <summary>"2024-03-01", with a time after a T, with a Z at its end; one that says another zone stays a text.</summary>
    static bool Day(string text, bool date1904, out double serial, out bool hasTime)
    {
        (serial, hasTime) = (0, false);
        var span = text.AsSpan();
        if (span.EndsWith("Z"))
            span = span[..^1];
        if (span.Length < 10 || span[4] != '-' || span[7] != '-' || !int.TryParse(span[..4], NumberStyles.None, CultureInfo.InvariantCulture, out var year)
            || !int.TryParse(span[5..7], NumberStyles.None, CultureInfo.InvariantCulture, out var month) || !int.TryParse(span[8..10], NumberStyles.None, CultureInfo.InvariantCulture, out var day))
            return false;
        if (span.Length > 10)
        {
            if (span[10] != 'T' || !TimeSpan.TryParseExact(span[11..], ["hh\\:mm", "hh\\:mm\\:ss", "hh\\:mm\\:ss\\.FFFFFFF"], CultureInfo.InvariantCulture, out var time))
                return false;
            (serial, hasTime) = (time.TotalDays, true);
        }
        // The day that never was counts in Excel's calendar.
        if (!date1904 && (year, month, day) == (1900, 2, 29))
        {
            serial += 60;
            return true;
        }
        if (year < (date1904 ? 1904 : 1900) || month is 0 or > 12 || day == 0 || day > DateTime.DaysInMonth(year, month))
            return false;
        serial += DateSerial.FromDateTime(new DateTime(year, month, day), date1904);
        return true;
    }
}
