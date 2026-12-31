using System.Globalization;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The workbook part ([MS-XLSB] 2.1.7.61) as the workbook.xml Excel writes for it: its names, and what the formulas of
/// the whole workbook refer to by number; the rest is read by the shapes that describe it.
/// </summary>
static class WorkbookPart
{
    /// <summary>
    /// Reads what formulas refer to by number: the sheets, the supporting links with the sheet ranges, the defined names;
    /// the relationships of the external links, by their places among the links.
    /// </summary>
    public static void Gather(byte[] part, Book book)
    {
        var reader = new RecordReader(part);
        while (reader.Read())
        {
            switch (reader.Type)
            {
                case Brt.WbProp:
                    book.Date1904 = reader.Length >= 4 && (reader.Data.U32() & 1) != 0;
                    break;
                case Brt.BundleSh:
                    {
                        var data = reader.Data;
                        data.Skip(4);
                        book.SheetIds.Add(data.I32());
                        book.SheetRelationships.Add(data.NullableText());
                        book.Sheets.Add(data.Text());
                        break;
                    }
                case Brt.SupSelf:
                    book.Links.Add(new SupportingLink(LinkKind.Self));
                    break;
                case Brt.SupSame:
                    book.Links.Add(new SupportingLink(LinkKind.Same));
                    break;
                case Brt.SupAddin:
                    book.Links.Add(new SupportingLink(LinkKind.Addin));
                    break;
                case Brt.PlaceholderName:
                    // The functions of add-ins, and names every sheet may have of its own (!Rate).
                    if (book.Links.Count > 0 && book.Links[^1].Kind is LinkKind.Addin or LinkKind.Same)
                        book.Links[^1].Names.Add(new ExternalName(reader.Data.Text(), -1));
                    break;
                case Brt.SupBookSrc:
                    {
                        var link = new SupportingLink(LinkKind.External) { RelId = reader.Data.NullableText() };
                        link.Number = book.Links.Count(l => l.Kind == LinkKind.External) + 1;
                        book.Links.Add(link);
                        break;
                    }
                case Brt.ExternSheet:
                    {
                        var data = reader.Data;
                        var count = data.Count(12);
                        for (var i = 0; i < count; i++)
                            book.Xtis.Add(new Xti(data.I32(), data.I32(), data.I32()));
                        break;
                    }
                case Brt.Name:
                    {
                        var name = ReadName(reader.Data);
                        book.Names.Add(new DefinedName(name.Name, name.Scope, name.Future));
                        break;
                    }
            }
        }
    }

    /// <summary>A defined name's record: flags, shortcut, scope, name, formula and its texts.</summary>
    ref struct NameRecord
    {
        public uint Flags;
        public int Key;
        public int Scope;
        public string Name;
        public ReadOnlySpan<byte> Rgce, Extra;
        public string? Comment, Menu, Description, Help, Status;

        public readonly bool Future => (Flags & 0x20000) != 0;
    }

    static NameRecord ReadName(Fields data)
    {
        var name = new NameRecord { Flags = data.U32(), Key = data.U8(), Scope = data.I32(), Name = data.Text() };
        // Excel's own names stand without what marks them in markup, and are told by a flag.
        if ((name.Flags & 0x20) != 0 && !name.Name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
            name.Name = "_xlnm." + name.Name;
        else if ((name.Flags & 0x20) == 0)
            name.Name = Formulas.FormulaParser.Filed(DefinedNames.Plain(Openable.Name(name.Name)));
        name.Rgce = data.Bytes(data.Count());
        name.Extra = data.Left >= 4 ? data.Bytes(data.Count()) : [];
        name.Comment = data.Left >= 4 ? data.NullableText() : null;
        if ((name.Flags & 0x8) == 0 || data.Left == 0)
            return name;
        name.Menu = data.NullableText();
        name.Description = data.NullableText();
        name.Help = data.NullableText();
        name.Status = data.NullableText();
        return name;
    }

    /// <summary>
    /// The defined names, from the first of their records on, in the order Excel writes them in: that of their names,
    /// its own among the others by what they are called without their mark (Print_Area among those with P); of the same
    /// name the workbook's first, then those of sheets in the order of the sheets' names (measured).
    /// </summary>
    public static void ReadNames(RecordReader reader, Markup xml, ExchangeContext context)
    {
        var names = new List<(string Name, string Sheet, byte[] Markup)>();
        int next;
        do
        {
            if (Defined(ReadName(reader.Data), context) is { } markup)
                names.Add(markup);
            next = reader.Next;
        }
        while (reader.Read() && reader.Type == Brt.Name);
        reader.Seek(next);
        if (names.Count == 0)
            return;
        xml.Start("definedNames");
        var order = Comparer<string>.Create(Culture.EnUS.Compare);
        foreach (var (_, _, markup) in names.OrderBy(n => n.Name, order).ThenBy(n => n.Sheet, order))
            xml.Raw(markup);
        xml.End();
    }

    /// <summary>The element of a name with what it is sorted by; null for one that only stands for a function of a newer version, or for one that formulas use though nothing defines it.</summary>
    static (string Name, string Sheet, byte[] Markup)? Defined(NameRecord name, ExchangeContext context)
    {
        if (name.Future || name.Rgce.Length == 0 && (name.Flags & 0x8) == 0)
            return null;
        var book = context.Book!;
        var text = "";
        if (name.Rgce.Length > 0)
        {
            book.Sheet = name.Scope;
            text = context.Read(name.Rgce, name.Extra, TokenPlace.Name, 0, 0);
            book.Sheet = -1;
        }
        var markup = Markup.Piece();
        markup.Start("definedName").Escaped("name", name.Name).Escaped("comment", name.Comment).Escaped("customMenu", name.Menu)
            .Escaped("description", name.Description).Escaped("help", name.Help).Escaped("statusBar", name.Status);
        if (name.Scope >= 0)
            markup.Attr("localSheetId", name.Scope);
        var flags = name.Flags;
        // fFunc: a macro that is a function, fOB: one of VBA, fProc: a macro (measured with names of macro sheets).
        markup.Flag("hidden", (flags & 1) != 0).Flag("function", (flags & 2) != 0).Flag("vbProcedure", (flags & 4) != 0)
            .Flag("xlm", (flags & 8) != 0)
            .Attr("functionGroupId", (int)((flags >> 6) & 0x1FF), 0);
        if (name.Key != 0)
            markup.Escaped("shortcutKey", ((char)name.Key).ToString());
        markup.Flag("publishToServer", (flags & 0x8000) != 0).Flag("workbookParameter", (flags & 0x10000) != 0);
        if (text.Length > 0)
            markup.Text(Strings.XString.Encode(text));
        var plain = name.Name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) ? name.Name[6..] : name.Name;
        return (plain, name.Scope >= 0 && name.Scope < book.Sheets.Count ? book.Sheets[name.Scope] : "", markup.ToArray());
    }

    /// <summary>
    /// The end of a start tag and a formula's text as the element's content: ST_Xstring's escapes, then the markup's;
    /// blanks at either end are kept by name, as Excel writes them.
    /// </summary>
    internal static string FormulaContent(string text) =>
        (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1])) ? " xml:space=\"preserve\">" : ">") + XmlOut.Escape(Strings.XString.Encode(text), attribute: false);

    /// <summary>The cells between two rows and two columns as a reference.</summary>
    internal static string Range(int r1, int c1, int r2, int c2)
    {
        var first = Exchange.Place(r1, c1);
        if (r1 == r2 && c1 == c2)
            return first.ToString();
        var last = Exchange.Place(r2, c2);
        return new RangeRef(first.Row, first.Column, last.Row, last.Column).ToMarkup();
    }
}
