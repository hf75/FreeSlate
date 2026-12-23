using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// What formulas refer to beyond the cells of their own sheet, by the numbers a BIFF8 file gives it: sheets of the
/// workbook and of others (ExternSheet, whose entries say which book and which sheets), the names of other workbooks and
/// the functions of add-ins (ExternName), and the workbook's own names (Lbl), among them, hidden, those that stand for the
/// functions Excel got after 2003.
/// </summary>
sealed class LinkTable
{
    /// <summary>The scope of an entry that is about a whole book, and that of a sheet that is no more.</summary>
    const int WholeBook = -2, NoSheet = -1;

    /// <summary>A supporting link: the workbook itself, its add-ins, another workbook, a server of data.</summary>
    sealed class Support(string? target)
    {
        /// <summary>The encoded path of another workbook or the name of a server's data; null for the workbook itself and for add-ins.</summary>
        public readonly string? Target = target;
        public bool AddIns;
        public bool Server;
        public readonly List<string> Sheets = [];
        public readonly List<byte[]> Names = [];
        public readonly Dictionary<string, int> NamePlaces = new(StringComparer.OrdinalIgnoreCase);
        public readonly SortedDictionary<int, Dictionary<long, Value>> Cells = [];
        public readonly HashSet<int> Failed = [];
    }

    /// <summary>A name to be written: one of the workbook's, or one that only formulas use.</summary>
    sealed class Named(string name, DefinedName? defined, int sheet)
    {
        public readonly string Name = name;
        public readonly DefinedName? Defined = defined;

        /// <summary>The number of its sheet, counted from one; 0 for the workbook's.</summary>
        public readonly int Sheet = sheet;

        /// <summary>The flags of one that no name of the workbook stands behind.</summary>
        public int Flags;
    }

    readonly Workbook book;
    readonly List<Support> supports = [];
    readonly Support own = new(null);
    readonly List<(int Support, int First, int Last)> references = [];
    readonly Dictionary<(int Support, int First, int Last), int> referencePlaces = [];
    readonly List<Named> names = [];
    readonly Dictionary<(string Name, int Sheet), int> namePlaces = [];

    /// <summary>The links of the workbook part, by their numbers in formulas.</summary>
    readonly List<Support?> books = [];
    Support? addIns;

    public LinkTable(Workbook book, string part, XElement root)
    {
        this.book = book;
        supports.Add(own);
        foreach (var reference in Of(root, "externalReferences")?.Elements() ?? [])
        {
            var id = reference.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
            var relationship = id == null ? null : book.Package.Relationship(part, id);
            var support = relationship is { External: false } && book.Package.Exists(relationship.Target) ? Read(relationship.Target) : null;
            books.Add(support);
            if (support != null)
                supports.Add(support);
        }
        // Excel writes the names in the order of the alphabet, one of the workbook before those of sheets.
        foreach (var name in book.Names.OrderBy(n => Sorted(n.Name), StringComparer.Ordinal)
                     .ThenBy(n => n.Sheet == null ? 0 : book.IndexOf(n.Sheet) + 1))
        {
            Add(new Named(name.Name, name, name.Sheet == null ? 0 : book.IndexOf(name.Sheet) + 1));
        }
    }

    /// <summary>A name as it is compared with others: capitals and small letters alike, what is neither letter nor digit before them.</summary>
    static string Sorted(string name) =>
        string.Concat((name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) ? name[6..] : name).Select(c => char.IsLetterOrDigit(c) ? char.ToUpperInvariant(c) : c == '_' ? '\u0001' : '\u0002'));

    static XElement? Of(XElement? element, string name) => element?.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    int Add(Named name)
    {
        names.Add(name);
        namePlaces.TryAdd((name.Name.ToUpperInvariant(), name.Sheet), names.Count);
        return names.Count;
    }

    // ------------------------------------------------------------------------------------------------------------
    // What formulas ask for

    int Reference(Support support, int first, int last)
    {
        var key = (supports.IndexOf(support), first, last);
        if (referencePlaces.TryGetValue(key, out var place))
            return place;
        referencePlaces[key] = place = references.Count;
        references.Add(key);
        return place;
    }

    /// <summary>The entry (ixti) of sheets of the workbook from one to another by their places; -1 for one that is no more.</summary>
    public int Sheets(int first, int last) => Reference(own, first < 0 ? NoSheet : first, last < 0 ? NoSheet : last);

    /// <summary>The entry of the workbook as a whole, which a name of it is asked with.</summary>
    public int OwnBook => Reference(own, WholeBook, WholeBook);

    /// <summary>The entry of sheets of another workbook, by its number in formulas ([1] is the first); -1 where the workbook has no such link.</summary>
    /// <param name="number">The number between the brackets.</param>
    /// <param name="first">The sheet's name; null for the workbook as a whole.</param>
    /// <param name="last">The last sheet's name; null where it is one sheet.</param>
    public int Sheets(string number, string? first, string? last)
    {
        if (Book(number) is not { } support)
            return -1;
        if (first == null)
            return Reference(support, WholeBook, WholeBook);
        var from = Sheet(support, first);
        return Reference(support, from, last == null ? from : Sheet(support, last));
    }

    Support? Book(string number) =>
        int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index >= 1 && index <= books.Count ? books[index - 1] : null;

    static int Sheet(Support support, string name)
    {
        var place = support.Sheets.FindIndex(s => string.Equals(s, name, StringComparison.OrdinalIgnoreCase));
        if (place < 0)
        {
            // A sheet the link does not know: Excel adds it to the link when it reads such a formula.
            support.Sheets.Add(name);
            place = support.Sheets.Count - 1;
        }
        return place;
    }

    /// <summary>A name of another workbook, or an item of a server's data: the entry of the book and the name's number, counted from one; an entry of -1 where there is no such link.</summary>
    public (int Entry, int Name) ExternalName(string number, string? sheet, string name)
    {
        if (Book(number) is not { } support)
            return (-1, 0);
        var scope = sheet == null || support.Server ? WholeBook : Sheet(support, sheet);
        var key = scope >= 0 ? scope + "!" + name : name;
        if (!support.NamePlaces.TryGetValue(key, out var place) && !(scope >= 0 && support.NamePlaces.TryGetValue(name, out place)))
        {
            support.Names.Add(ExternalName(name, 0));
            support.NamePlaces[key] = place = support.Names.Count;
        }
        return (Reference(support, WholeBook, WholeBook), place);
    }

    /// <summary>A function that is neither Excel's nor the workbook's, as an add-in's.</summary>
    public (int Entry, int Name) AddIn(string function)
    {
        if (addIns == null)
            supports.Add(addIns = new Support(null) { AddIns = true });
        if (!addIns.NamePlaces.TryGetValue(function, out var place))
        {
            // The number of a function of an add-in: no scope, its name, and a formula of #REF! that says nothing.
            var body = new BiffWriter();
            body.U16(0).U32(0).ShortText(Short(function)).U16(2).U8(0x1C).U8(0x17);
            addIns.Names.Add(body.ToArray());
            addIns.NamePlaces[function] = place = addIns.Names.Count;
        }
        return (Reference(addIns, WholeBook, WholeBook), place);
    }

    /// <summary>
    /// The number, counted from one, of the name a formula of a sheet means: the sheet's own, the workbook's, or one that
    /// is not defined, which the file then has without a formula, as Excel writes it.
    /// </summary>
    /// <param name="name">The name.</param>
    /// <param name="sheet">The place of the sheet, -1 for the workbook as a whole.</param>
    /// <param name="only">Whether only the sheet's own name is meant (Sheet1!name).</param>
    public int Name(string name, int sheet, bool only = false)
    {
        var key = name.ToUpperInvariant();
        if (sheet >= 0 && namePlaces.TryGetValue((key, sheet + 1), out var place))
            return place;
        if (!only && namePlaces.TryGetValue((key, 0), out place))
            return place;
        return Add(new Named(name, null, only ? sheet + 1 : 0));
    }

    /// <summary>
    /// The number of the hidden name that stands for a function Excel got after 2003 ("_xlfn.IFERROR") or for a name inside
    /// a formula ("_xlpm.x"): what an older Excel shows #NAME? for, and a newer one reads as the function.
    /// </summary>
    public int Future(string name)
    {
        if (namePlaces.TryGetValue((name.ToUpperInvariant(), 0), out var place))
            return place;
        return Add(new Named(name, null, 0) { Flags = name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) ? 0x09 : 0x0B });
    }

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

    static void External(Support support, XElement link)
    {
        foreach (var sheet in Of(link, "sheetNames")?.Elements() ?? [])
            support.Sheets.Add(XString.Decode((string?)sheet.Attribute("val") ?? ""));
        foreach (var name in Of(link, "definedNames")?.Elements() ?? [])
        {
            if ((string?)name.Attribute("name") is not { Length: > 0 } text)
                continue;
            var sheet = (string?)name.Attribute("sheetId") is { } s && int.TryParse(s, NumberStyles.None, CultureInfo.InvariantCulture, out var scope) && scope < support.Sheets.Count ? scope : -1;
            support.Names.Add(ExternalName(XString.Decode(text), sheet + 1));
            support.NamePlaces.TryAdd(sheet >= 0 ? sheet + "!" + text : text, support.Names.Count);
        }
        foreach (var data in Of(link, "sheetDataSet")?.Elements() ?? [])
        {
            if (!int.TryParse((string?)data.Attribute("sheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out var sheet) || sheet >= support.Sheets.Count)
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
    static byte[] ExternalName(string name, int sheet)
    {
        var body = new BiffWriter();
        body.U16(0).U16(sheet).U16(0).ShortText(Short(name)).U16(2).U8(0x1C).U8(0x17);
        return body.ToArray();
    }

    /// <summary>The items of a link to a server's data with the values they had ([MS-XLS] 2.4.105, 2.5.107).</summary>
    static void Items(Support support, XElement link, bool dde)
    {
        foreach (var item in link.Elements().Where(e => e.Name.LocalName is "ddeItems" or "oleItems").Elements())
        {
            bool Has(string attribute) => (string?)item.Attribute(attribute) is "1" or "true";
            var name = XString.Decode((string?)item.Attribute("name") ?? "0");
            var document = dde && Has("ole");
            var body = new BiffWriter();
            // The format of the data kept: 0x1FF (all ten bits) for none that is known.
            var format = document || !dde || Of(item, "values") == null ? 0x3FF : 0;
            body.U16((Has("advise") ? 2 : 0) | (Has("preferPic") ? 4 : 0) | (document ? 8 : 0) | (dde ? 0 : 0x10) | format << 5 | (Has("icon") ? 0x8000 : 0));
            body.U32(0).ShortText(Short(name));
            if (!document && Of(item, "values") is { } values)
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
            support.Names.Add(body.ToArray());
            support.NamePlaces.TryAdd(name, support.Names.Count);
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

    /// <summary>Writes the links with the values kept of other workbooks' cells, and the entries formulas use.</summary>
    public void WriteLinks(BiffWriter output)
    {
        if (references.Count == 0 && supports.Count == 1)
            return;
        foreach (var support in supports)
        {
            if (support.AddIns)
                output.Begin(Rt.SupBook).U16(1).U16(0x3A01).End();
            else if (support.Target == null)
                output.Begin(Rt.SupBook).U16(book.Sheets.Count).U16(0x0401).End();
            else
            {
                output.Begin(Rt.SupBook).U16(support.Sheets.Count).U16(support.Target.Length).Uncounted(support.Target);
                foreach (var sheet in support.Sheets)
                    output.Text(sheet);
                output.End();
            }
            foreach (var name in support.Names)
                output.Begin(Rt.ExternName).Bytes(name).End();
            foreach (var (sheet, cells) in support.Cells)
                Cache(output, sheet, cells, support.Failed.Contains(sheet));
        }
        output.Begin(Rt.ExternSheet).U16(references.Count);
        foreach (var (support, first, last) in references)
            output.U16(support).U16(first).U16(last);
        output.End();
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

    /// <summary>The numbers of Excel's own names, which the format has instead of the names themselves.</summary>
    static int BuiltIn(string name) => Array.FindIndex(XlsReader.BuiltInNames, n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>Writes the names. What a name's formula is made of comes from <paramref name="encode"/>, which may ask for further entries and names.</summary>
    /// <param name="output">The stream.</param>
    /// <param name="encode">Gives a name's formula as tokens.</param>
    public void WriteNames(BiffWriter output, Func<DefinedName, FormulaTokens> encode)
    {
        for (var i = 0; i < names.Count; i++)
        {
            var name = names[i];
            var builtIn = BuiltIn(name.Name);
            var (tokens, extra) = name.Defined != null ? encode(name.Defined) : name.Flags != 0 ? new FormulaTokens([0x1C, 0x1D], []) : new FormulaTokens([], []);
            var markup = name.Defined?.Markup;
            bool Has(string attribute) => (string?)markup?.Attribute(attribute) is "1" or "true";
            var flags = name.Flags | (name.Defined is { Hidden: true } ? 0x0001 : 0) | (builtIn >= 0 ? 0x0020 : 0)
                | (Has("function") ? Has("xlm") || !Has("vbProcedure") ? 0x000A : 0x0002 : 0) | (Has("vbProcedure") ? 0x000C : 0) | (Has("xlm") ? 0x0008 : 0)
                | (Has("publishToServer") ? 0x2000 : 0) | (Has("workbookParameter") ? 0x4000 : 0);
            var group = markup == null ? 0 : Whole(markup, "functionGroupId") ?? 0;
            var text = builtIn >= 0 ? ((char)builtIn).ToString() : Short(name.Name);
            output.Begin(Rt.Lbl).U16(flags | (group & 0x1F) << 6);
            output.U8((string?)markup?.Attribute("shortcutKey") is { Length: 1 } key && key[0] < 0x80 ? key[0] : 0);
            output.U8(text.Length).U16(tokens.Length).U16(0).U16(name.Sheet).U32(0).Uncounted(text).Bytes(tokens).Bytes(extra).End();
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
