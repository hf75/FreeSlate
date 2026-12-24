using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// What formulas refer to beyond the cells of their own sheet, as the records of a BIFF8 file hold it: the workbook itself,
/// others, servers of data and the functions of add-ins (SupBook with ExternName and the values kept of cells), the sheets
/// references name (ExternSheet) and the names (Lbl), among them, hidden, those that stand for the functions Excel got
/// after 2003. The numbers formulas have for them come from <see cref="FormulaTables"/>.
/// </summary>
sealed class LinkTable
{
    /// <summary>What the file keeps of another workbook or of a server of data.</summary>
    sealed class Support(string target)
    {
        /// <summary>The encoded path of a workbook, or the name of a server's data.</summary>
        public readonly string Target = target;
        public bool Server;

        /// <summary>The items of a server's data with the values they had, in the order of the link's names.</summary>
        public readonly List<(string Name, byte[] Body)> Items = [];
        public readonly SortedDictionary<int, Dictionary<long, Value>> Cells = [];
        public readonly HashSet<int> Failed = [];
    }

    readonly Workbook book;

    /// <summary>The links of the workbook part, by their numbers in formulas; null for one the package does not have.</summary>
    readonly List<Support?> books = [];

    /// <summary>The sheets, workbooks and names formulas refer to, by the numbers they get as formulas are written.</summary>
    public readonly FormulaTables Tables;

    public LinkTable(Workbook book, string part, XElement root)
    {
        this.book = book;
        Tables = new FormulaTables(book, TokenFormat.Xls);
        foreach (var reference in Of(root, "externalReferences")?.Elements() ?? [])
        {
            var id = reference.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
            var relationship = id == null ? null : book.Package.Relationship(part, id);
            books.Add(relationship is { External: false } && book.Package.Exists(relationship.Target) ? Read(relationship.Target) : null);
        }
        // The items of servers are names formulas use; those of workbooks the tables know already.
        foreach (var link in Tables.Links)
        {
            if (Kept(link) is { Server: true } server)
                link.Names.AddRange(server.Items.Select(i => (i.Name, -1)));
        }
    }

    static XElement? Of(XElement? element, string name) => element?.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>What the file keeps of a workbook formulas refer to.</summary>
    Support? Kept(FormulaTables.Link link) => link.Kind == FormulaTables.LinkKind.Other && link.Number <= books.Count ? books[link.Number - 1] : null;

    static string Short(string text) => text.Length > 255 ? text[..255] : text;

    // ------------------------------------------------------------------------------------------------------------
    // Other workbooks

    Support? Read(string part)
    {
        XElement root;
        try
        {
            root = book.Package.ReadXml(part).Root!;
        }
        catch (System.Xml.XmlException)
        {
            return null;
        }
        var link = root.Elements().FirstOrDefault();
        switch (link?.Name.LocalName)
        {
            case "externalBook":
                var support = new Support(Encoded(book.Package.Relationships(part).FirstOrDefault(r => r.External)?.Target ?? ""));
                External(support, link);
                return support;
            case "ddeLink":
                support = new Support(Short(((string?)link.Attribute("ddeService") ?? " ") + "\u0003" + (string?)link.Attribute("ddeTopic"))) { Server = true };
                Items(support, link, dde: true);
                return support;
            case "oleLink":
                var target = book.Package.Relationships(part).FirstOrDefault(r => r.External)?.Target ?? "";
                support = new Support(Short(((string?)link.Attribute("progId") ?? " ") + "\u0003" + Plain(target))) { Server = true };
                Items(support, link, dde: false);
                return support;
            default:
                return null;
        }
    }

    /// <summary>Reads the values kept of another workbook's cells, by the places of its sheets.</summary>
    static void External(Support support, XElement link)
    {
        var sheets = Of(link, "sheetNames")?.Elements().Count() ?? 0;
        foreach (var data in Of(link, "sheetDataSet")?.Elements() ?? [])
        {
            if (!int.TryParse((string?)data.Attribute("sheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out var sheet) || sheet >= sheets)
                continue;
            if ((string?)data.Attribute("refreshError") is "1" or "true")
                support.Failed.Add(sheet);
            if (!support.Cells.TryGetValue(sheet, out var cells))
                support.Cells[sheet] = cells = [];
            foreach (var cell in data.Elements().Elements())
            {
                if ((string?)cell.Attribute("r") is { } at && CellRef.TryParse(at, out var place) && place.Row <= 0xFFFF && place.Column <= 0xFF && Of(cell, "v") is { } v)
                    cells[Grid.Key(place.Row, place.Column)] = Kept((string?)cell.Attribute("t"), v.Value);
            }
        }
    }

    static Value Kept(string? type, string text) => type switch
    {
        "b" => Value.Of(text is "1" or "true"),
        "e" => CellErrors.TryParse(text, out var error) ? Value.Fail(error) : Value.BadValue,
        "str" or "s" or "inlineStr" => Value.Of(XString.Decode(text)),
        "nil" => Value.Empty,
        _ => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? Value.Raw(number) : Value.Of(XString.Decode(text)),
    };

    /// <summary>A name of another workbook: what it stands for is not known to this one, so that its formula is #REF!, as Excel writes it.</summary>
    static void ExternalName(BiffWriter output, string name, int sheet) =>
        output.Begin(Rt.ExternName).U16(0).U16(sheet).U16(0).ShortText(Short(name)).U16(2).U8(0x1C).U8(0x17).End();

    /// <summary>The items of a link to a server's data with the values they had ([MS-XLS] 2.4.105, 2.5.107).</summary>
    static void Items(Support support, XElement link, bool dde)
    {
        // An item with values that is new in Excel 2010 stands beside the one of before.
        static XElement Newest(XElement item) => item.Name.LocalName == "AlternateContent" ? item.Elements().FirstOrDefault()?.Elements().FirstOrDefault() ?? item : item;
        foreach (var item in link.Elements().Where(e => e.Name.LocalName is "ddeItems" or "oleItems").Elements().Select(Newest))
        {
            bool Has(string attribute) => (string?)item.Attribute(attribute) is "1" or "true";
            var name = XString.Decode((string?)item.Attribute("name") ?? "0");
            var document = dde && Has("ole");
            var body = new BiffWriter();
            // The format the data came in is not known: all ten bits, as Excel has them.
            body.U16((Has("advise") ? 2 : 0) | (Has("preferPic") ? 4 : 0) | (document ? 8 : 0) | (dde ? 0 : 0x10) | 0x3FF << 5 | (Has("icon") ? 0x8000 : 0));
            body.U32(0).ShortText(Short(name));
            // Of a picture the values are not kept, nor are those that say nothing (measured).
            if (!document && !Has("preferPic") && Of(item, "values") is { } values && values.Elements().Any(v => (string?)v.Attribute("t") != "nil"))
            {
                var rows = Whole(values, "rows") ?? 1;
                var columns = Whole(values, "cols") ?? 1;
                var kept = values.Elements().Select(v => Kept((string?)v.Attribute("t") ?? "n", Of(v, "val")?.Value ?? "")).ToList();
                if (rows is >= 1 and <= 65_536 && columns is >= 1 and <= 256 && (long)rows * columns == kept.Count)
                {
                    body.U8(columns - 1).U16(rows - 1);
                    foreach (var value in kept)
                        Serial(body, value);
                }
            }
            support.Items.Add((name, body.ToArray()));
        }
    }

    static int? Whole(XElement element, string name) =>
        int.TryParse((string?)element.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value : null;

    /// <summary>A value kept of a cell ([MS-XLS] 2.5.198.112 SerAr): its kind, then eight bytes, or a text.</summary>
    public static void Serial(BiffWriter output, Value value)
    {
        if (value.IsNumber)
            output.U8(1).F64(value.Number);
        else if (value.IsText)
            output.U8(2).Text(Short(value.Text));
        else if (value.IsLogical)
            output.U8(4).U8(value.Logical ? 1 : 0).Zeros(7);
        else if (value.IsError)
            output.U8(0x10).U8(BoolErr(value.Error)).Zeros(7);
        else
            output.Zeros(9);
    }

    /// <summary>The number of an error in a cell of the format; those Excel got later are #VALUE!, as it writes them.</summary>
    public static int BoolErr(CellError error) => error switch
    {
        CellError.Null => 0x00,
        CellError.DivisionByZero => 0x07,
        CellError.Value => 0x0F,
        CellError.Reference => 0x17,
        CellError.Name => 0x1D,
        CellError.Number => 0x24,
        CellError.NotAvailable => 0x2A,
        CellError.GettingData => 0x2B,
        _ => 0x0F,
    };

    /// <summary>The address of a file as a path of the system: without the scheme, with folders parted by \.</summary>
    static string Plain(string target)
    {
        var path = target.StartsWith("file:///", StringComparison.OrdinalIgnoreCase) ? target[8..] : target;
        if (path.Contains('%'))
            path = Uri.UnescapeDataString(path);
        return path.Contains("://", StringComparison.Ordinal) ? path : path.Replace('/', '\\');
    }

    /// <summary>
    /// The path of another workbook as the format has it ([MS-XLS] 2.5.277): characters below a blank say how it begins
    /// (a drive, a server, an address) and part its folders. A path beside the workbook stays one.
    /// </summary>
    static string Encoded(string target)
    {
        var path = Plain(target);
        string encoded;
        if (path.Contains("://", StringComparison.Ordinal))
            encoded = "\u0001\u0005" + (char)Math.Min(path.Length, 255) + path;
        else if (path.StartsWith(@"\\", StringComparison.Ordinal))
            encoded = "\u0001\u0001@" + path[2..].Replace('\\', '\u0003');
        else if (path.Length > 2 && path[1] == ':')
            encoded = "\u0001\u0001" + path[0] + path[2..].TrimStart('\\').Replace('\\', '\u0003');
        else if (path.StartsWith('\\'))
            encoded = "\u0001\u0002" + path[1..].Replace('\\', '\u0003');
        else
        {
            encoded = "\u0001";
            while (path.StartsWith(@"..\", StringComparison.Ordinal))
                (encoded, path) = (encoded + '\u0004', path[3..]);
            encoded += path.Replace('\\', '\u0003');
        }
        return Short(encoded);
    }

    /// <summary>The path of another workbook with a sheet of it, as ranges and names say where they are from: the file's name in brackets, the sheet's behind it.</summary>
    public static string Encoded(string target, string? sheet)
    {
        if (sheet is not { Length: > 0 })
            return Encoded(target);
        var path = Plain(target);
        var file = path.LastIndexOfAny(['\\', '/']) + 1;
        return Encoded(path[..file] + "[" + path[file..] + "]" + sheet);
    }

    // ------------------------------------------------------------------------------------------------------------
    // The records

    /// <summary>Writes the links with the values kept of other workbooks' cells, and the sheets formulas name.</summary>
    public void WriteLinks(BiffWriter output)
    {
        if (Tables.Places.Count == 0 && books.Count == 0)
            return;
        for (var i = 0; i < Tables.Links.Count; i++)
        {
            var link = Tables.Links[i];
            switch (link.Kind)
            {
                case FormulaTables.LinkKind.Own:
                    output.Begin(Rt.SupBook).U16(book.Sheets.Count).U16(0x0401).End();
                    break;
                case FormulaTables.LinkKind.Same:
                    output.Begin(Rt.SupBook).U16(0).U16(1).U16(0).End();
                    break;
                case FormulaTables.LinkKind.AddIn:
                    output.Begin(Rt.SupBook).U16(1).U16(0x3A01).End();
                    // The functions of the analysis add-in, built in since Excel 2007, stand under the names they have in
                    // the language of the program: a German Excel knows WEEKNUM only as KALENDERWOCHE there (measured).
                    foreach (var (name, _) in link.Names)
                        ExternalName(output, book.Culture.FunctionName(name), 0);
                    break;
                default:
                    Other(output, link, Tables.Places.Exists(p => p.Link == i));
                    break;
            }
        }
        output.Begin(Rt.ExternSheet).U16(Tables.Places.Count);
        foreach (var (link, first, last) in Tables.Places)
            output.U16(link).U16(first).U16(last);
        output.End();
    }

    /// <summary>
    /// The records of another workbook or a server. One the package has nothing of keeps its number: as a link nobody uses,
    /// or, where formulas do, as a workbook that is called like the number.
    /// </summary>
    void Other(BiffWriter output, FormulaTables.Link link, bool used)
    {
        var kept = Kept(link);
        var target = kept?.Target ?? (used ? Encoded(link.Number.ToString(CultureInfo.InvariantCulture)) : " ");
        output.Begin(Rt.SupBook).U16(kept is { Server: true } ? 0 : link.Sheets.Count).U16(target.Length).Uncounted(target);
        foreach (var sheet in link.Sheets)
            output.Text(Short(sheet));
        output.End();
        for (var i = 0; i < link.Names.Count; i++)
        {
            var (name, sheet) = link.Names[i];
            if (kept is { Server: true } && i < kept.Items.Count)
                output.Begin(Rt.ExternName).Bytes(kept.Items[i].Body).End();
            else if (kept is { Server: true })
                output.Begin(Rt.ExternName).U16(0x7FE2).U32(0).ShortText(Short(name)).End();
            else
                ExternalName(output, name, sheet < link.Sheets.Count ? sheet + 1 : 0);
        }
        foreach (var (sheet, cells) in kept?.Cells ?? [])
            Cache(output, sheet, cells, kept!.Failed.Contains(sheet));
    }

    /// <summary>The values kept of a sheet of another workbook, one record for those beside each other in a row.</summary>
    static void Cache(BiffWriter output, int sheet, Dictionary<long, Value> cells, bool failed)
    {
        var records = new BiffWriter();
        var count = 0;
        var row = -1;
        var last = -1;
        var held = new List<Value>();
        void Flush()
        {
            if (held.Count == 0)
                return;
            records.Begin(Rt.Crn).U8(last).U8(last - held.Count + 1).U16(row);
            foreach (var value in held)
                Serial(records, value);
            records.End();
            count++;
            held.Clear();
        }
        var size = 0;
        foreach (var (key, value) in cells.OrderBy(c => c.Key))
        {
            var (r, c) = Grid.Cell(key);
            var takes = value.IsText ? 4 + 2 * Math.Min(value.Text.Length, 255) : 9;
            if (r != row || c != last + 1 || size + takes > BiffWriter.Largest - 8)
            {
                Flush();
                size = 0;
            }
            (row, last) = (r, c);
            size += takes;
            held.Add(value);
        }
        Flush();
        output.Begin(Rt.Xct).U16(failed ? -count : count).U16(sheet).End();
        output.Append(records.Written);
    }

    /// <summary>A hidden name for a range of a sheet, where the workbook lacks it: the format says nowhere else what range a filter or a query is about.</summary>
    /// <param name="sheet">The sheet with the range.</param>
    /// <param name="name">The name.</param>
    /// <param name="range">The range.</param>
    /// <param name="shared">Whether one of the whole workbook serves, too: each sheet has a filter of its own.</param>
    public void Hidden(Worksheet sheet, string name, in RangeRef range, bool shared)
    {
        var scope = book.IndexOf(sheet);
        if (Tables.Names.Exists(n => (n.Scope == scope || shared && n.Scope < 0) && n.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
            return;
        var text = string.Create(CultureInfo.InvariantCulture, $"{Culture.EnUS.SheetName(sheet.Name)}!${CellRef.ColumnName(range.Column)}${range.Row + 1}:${CellRef.ColumnName(range.LastColumn)}${range.LastRow + 1}");
        Tables.Names.Add(new FormulaTables.Named(name, scope, new DefinedName(name, sheet, text) { Hidden = true }, FormulaTables.NameKind.Defined));
    }

    /// <summary>The numbers of Excel's own names, which the format has instead of the names themselves.</summary>
    static int BuiltIn(string name) => Array.FindIndex(XlsReader.BuiltInNames, n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>Writes the names. What a name's formula is made of comes from <paramref name="encode"/>, which may ask for further entries and names.</summary>
    /// <param name="output">The stream.</param>
    /// <param name="encode">Gives a name's formula as tokens.</param>
    public void WriteNames(BiffWriter output, Func<DefinedName, FormulaTokens> encode)
    {
        for (var i = 0; i < Tables.Names.Count; i++)
        {
            var name = Tables.Names[i];
            var builtIn = BuiltIn(name.Name);
            var (tokens, extra) = name.Kind switch
            {
                FormulaTables.NameKind.Defined => encode(name.Defined!),
                FormulaTables.NameKind.Undefined => new([], []),
                _ => new FormulaTokens([0x1C, 0x1D], []),
            };
            var markup = name.Defined?.Said();
            bool Has(string attribute) => (string?)markup?.Attribute(attribute) is "1" or "true";
            var flags = name.Kind switch { FormulaTables.NameKind.Future => 0x0B, FormulaTables.NameKind.Parameter => 0x09, _ => 0 };
            flags |= (name.Defined is { Hidden: true } ? 0x0001 : 0) | (builtIn >= 0 ? 0x0020 : 0)
                | (Has("function") ? 0x0002 : 0) | (Has("vbProcedure") ? 0x0004 : 0) | (Has("xlm") ? 0x0008 : 0)
                | (Has("publishToServer") ? 0x2000 : 0) | (Has("workbookParameter") ? 0x4000 : 0);
            var group = markup == null ? 0 : Whole(markup, "functionGroupId") ?? 0;
            var text = builtIn >= 0 ? ((char)builtIn).ToString() : Short(name.Name);
            output.Begin(Rt.Lbl).U16(flags | (group & 0x1F) << 6);
            output.U8((string?)markup?.Attribute("shortcutKey") is { Length: 1 } key && key[0] < 0x80 ? key[0] : 0);
            output.U8(text.Length).U16(tokens.Length).U16(0).U16(name.Scope + 1).U32(0).Uncounted(text).Bytes(tokens).Bytes(extra).End();
            if (name.Defined?.Comment is { Length: > 0 } comment)
            {
                // The comment names the name it is about, one of Excel's own as well.
                var about = builtIn >= 0 ? name.Name[6..] : text;
                comment = Short(comment);
                output.BeginFuture(Rt.NameCmt).U16(about.Length).U16(comment.Length).Uncounted(about).Uncounted(comment).End();
            }
        }
    }
}
