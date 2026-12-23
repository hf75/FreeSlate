using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>The small parts of a workbook as records, from their markup: notes, the order formulas are calculated in, and what is kept of other workbooks.</summary>
static class SmallRecords
{
    static XElement? Child(XElement? element, string name) => element?.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    static IEnumerable<XElement> Items(XElement? element, string name) => element?.Elements().Where(e => e.Name.LocalName == name) ?? [];

    static int Whole(XElement? element, string name, int otherwise = 0) =>
        int.TryParse((string?)element?.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : otherwise;

    static bool Flag(XElement element, string name) => (string?)element.Attribute(name) is { } text && Exchange.Truth(text);

    // ----------------------------------------------------------------------------------------------------------------
    // Notes

    /// <summary>The notes of a sheet ([MS-XLSB] 2.1.7.8): the authors, then each note with its text.</summary>
    public static byte[] Comments(XElement root, TextRecords texts, CellFormat plain, ExchangeContext context)
    {
        var records = new RecordWriter();
        records.Empty(Brt.BeginComments);
        records.Empty(Brt.BeginCommentAuthors);
        foreach (var author in Items(Child(root, "authors"), "author"))
            records.Begin(Brt.CommentAuthor).Text(XString.Decode(author.Value)).End();
        records.Empty(Brt.EndCommentAuthors);
        records.Empty(Brt.BeginCommentList);
        foreach (var comment in Items(Child(root, "commentList"), "comment"))
        {
            Shape.WriteMark(records, comment, context, 0x1102, "xr:uid");
            var fields = new Exchange(records.Begin(Brt.BeginComment), comment, context);
            fields.U32("authorId");
            fields.Area("ref");
            fields.Guid("guid");
            records.End();
            // A note without a word has no text at all.
            var text = Child(comment, "text");
            if (text != null && text.DescendantsAndSelf().Any(e => e.Name.LocalName == "t" && e.Value.Length > 0))
            {
                records.Begin(Brt.CommentText);
                texts.Put(records, [.. text.Elements()], null, plain);
                records.End();
            }
            records.Empty(Brt.EndComment);
        }
        records.Empty(Brt.EndCommentList);
        records.Empty(Brt.EndComments);
        return records.ToArray();
    }

    // ----------------------------------------------------------------------------------------------------------------
    // The calculation chain

    /// <summary>The order formulas were calculated in (2.1.7.4): cells by their sheet's number, which markup says only where it is another than before.</summary>
    public static byte[] CalculationChain(XElement root)
    {
        var records = new RecordWriter();
        records.Empty(Brt.BeginCalcChain);
        var sheet = 0;
        foreach (var cell in Items(root, "c"))
        {
            sheet = Whole(cell, "i", sheet);
            if (!CellRef.TryParse((string?)cell.Attribute("r"), out var place))
                continue;
            records.Begin(Brt.CalcChainItem).I32(sheet).I32(place.Row).I32(place.Column)
                .U8((Flag(cell, "s") ? 1 : 0) | (Flag(cell, "l") ? 2 : 0) | (Flag(cell, "t") ? 4 : 0) | (Flag(cell, "a") ? 8 : 0)).End();
        }
        records.Empty(Brt.EndCalcChain);
        return records.ToArray();
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Other workbooks

    /// <summary>
    /// What is kept of another workbook, or of a program that gives data (2.1.7.25). The sheets and names that only
    /// formulas know stand behind the ones the file knew.
    /// </summary>
    public static byte[] ExternalLink(XElement root, FormulaTables.Link? link, ExchangeContext context)
    {
        var records = new RecordWriter();
        if (Child(root, "externalBook") is { } book)
            Book(records, book, link, context);
        else if (Child(root, "ddeLink") is { } dde)
        {
            records.Begin(Brt.BeginSupBook).U16(1);
            var fields = new Exchange(records, dde, context);
            fields.Text("ddeService");
            fields.Text("ddeTopic");
            records.End();
            Data(records, Items(Child(dde, "ddeItems"), "ddeItem"), "- advise preferPic ole -28 -16", 1ul << 48, context);
            records.Empty(Brt.EndSupBook);
        }
        else if (Child(root, "oleLink") is { } ole)
        {
            records.Begin(Brt.BeginSupBook).U16(2);
            var fields = new Exchange(records, ole, context);
            fields.Text("r:id");
            fields.Text("progId");
            records.End();
            Data(records, Items(Child(ole, "oleItems"), "oleItem"), "- advise preferPic -1 +1 icon -26 -16", 1ul << 48, context);
            records.Empty(Brt.EndSupBook);
        }
        return records.ToArray();
    }

    static void Book(RecordWriter records, XElement book, FormulaTables.Link? link, ExchangeContext context)
    {
        records.Begin(Brt.BeginSupBook).U16(0);
        new Exchange(records, book, context).Text("r:id");
        records.NullableText(null);
        records.End();
        if (Child(book, "alternateUrls") is { } others)
        {
            Shape.Alternate(records, 0x1106);
            records.Begin(Brt.ExternalLinksAlternateUrls);
            var fields = new Exchange(records, others, context);
            fields.Text("driveId", "");
            fields.Text("itemId", "");
            foreach (var kind in (ReadOnlySpan<string>)["absoluteUrl", "relativeUrl"])
                records.Text(Child(others, kind) is { } url ? Exchange.Attribute(url, "r:id") ?? "" : "");
            records.End();
            records.Empty(Brt.ACEnd);
        }
        List<string> sheets = link?.Sheets ?? [.. Items(Child(book, "sheetNames"), "sheetName").Select(s => XString.Decode((string?)s.Attribute("val") ?? ""))];
        records.Begin(Brt.SupTabs).I32(sheets.Count);
        foreach (var sheet in sheets)
            records.Text(sheet);
        records.End();
        var names = Items(Child(book, "definedNames"), "definedName").ToList();
        foreach (var name in names)
            Name(records, XString.Decode((string?)name.Attribute("name") ?? ""), Whole(name, "sheetId", -1), (string?)name.Attribute("refersTo"), sheets);
        for (var i = names.Count; i < (link?.Names.Count ?? 0); i++)
            Name(records, link!.Names[i].Name, link.Names[i].Sheet, null, sheets);
        foreach (var table in Items(Child(book, "sheetDataSet"), "sheetData"))
        {
            records.Begin(Brt.ExternTableStart).I32(Whole(table, "sheetId")).U8(Flag(table, "refreshError") ? 1 : 0).End();
            var row = -1;
            foreach (var line in Items(table, "row"))
            {
                row = Whole(line, "r", row + 2) - 1;
                records.Begin(Brt.ExternRowHdr).I32(row).End();
                var column = -1;
                foreach (var cell in Items(line, "cell"))
                {
                    column = CellRef.TryParse((string?)cell.Attribute("r"), out var place) ? place.Column : column + 1;
                    if (Whole(cell, "vm") is > 0 and var metadata)
                        records.Begin(Brt.ExternValueMeta).I32(metadata).End();
                    Kept(records, cell, column);
                }
            }
            records.Empty(Brt.ExternTableEnd);
        }
        records.Empty(Brt.EndSupBook);
    }

    static void Kept(RecordWriter records, XElement cell, int column)
    {
        var value = Child(cell, "v")?.Value;
        switch (value == null ? "" : (string?)cell.Attribute("t") ?? "n")
        {
            case "":
                records.Begin(Brt.ExternCellBlank).I32(column).End();
                break;
            case "b":
                records.Begin(Brt.ExternCellBool).I32(column).U8(Exchange.Truth(value!) ? 1 : 0).End();
                break;
            case "e":
                records.Begin(Brt.ExternCellError).I32(column).U8(CellErrors.TryParse(value!, out var error) ? SheetRecords.Code(error) : (int)CellError.Value).End();
                break;
            case "n" when double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number):
                records.Begin(Brt.ExternCellReal).I32(column).F64(number).End();
                break;
            default:
                records.Begin(Brt.ExternCellString).I32(column).Text(XString.Decode(value!)).End();
                break;
        }
    }

    /// <summary>A name of another workbook; what it stands for is a range of one of that workbook's sheets, or nothing the format can say.</summary>
    static void Name(RecordWriter records, string name, int sheet, string? formula, List<string> sheets)
    {
        records.Begin(Brt.SupNameStart).Text(name).End();
        records.Begin(Brt.SupNameFmla);
        if (string.IsNullOrEmpty(formula))
            records.I32(0);
        else
            Range(records, XString.Decode(formula), sheets);
        records.End();
        records.Begin(Brt.SupNameBits).U16(name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) ? 0x41 : 0x40).I32(sheet + 1).U8(0).End();
        records.Empty(Brt.SupNameEnd);
    }

    /// <summary>The tokens names of other workbooks are kept with: a range in the first 256 columns and 65,536 rows, else #REF!.</summary>
    static void Range(RecordWriter records, string formula, List<string> sheets)
    {
        if (FormulaParser.TryParse(formula.TrimStart('='), 0, 0)?.Root is RefNode { Sheet.First: { } first } reference
            && sheets.FindIndex(s => s.Equals(first, StringComparison.OrdinalIgnoreCase)) is >= 0 and var from)
        {
            var to = reference.Sheet!.Last is { } last ? sheets.FindIndex(s => s.Equals(last, StringComparison.OrdinalIgnoreCase)) : from;
            var area = reference.Resolve(0, 0);
            if (to >= from && area.LastRow < 0x10000 && area.LastColumn < 0x100)
            {
                var single = reference.Kind == RefKind.Cell;
                records.I32(single ? 9 : 13).U8(single ? 0x3A : 0x3B).U16(from).U16(to).U16(area.Row);
                if (!single)
                    records.U16(area.LastRow);
                records.U16(area.Column | (reference.ColumnAbsolute1 ? 0 : 0x4000) | (reference.RowAbsolute1 ? 0 : 0x8000));
                if (!single)
                    records.U16(area.LastColumn | (reference.ColumnAbsolute2 ? 0 : 0x4000) | (reference.RowAbsolute2 ? 0 : 0x8000));
                return;
            }
        }
        records.I32(2).U8(0x1C).U8((int)CellError.Reference);
    }

    /// <summary>What a program gave, by its names: how it is kept, and the values it had last.</summary>
    static void Data(RecordWriter records, IEnumerable<XElement> items, string flags, ulong always, ExchangeContext context)
    {
        foreach (var item in items)
        {
            records.Begin(Brt.SupNameStart).Text(XString.Decode((string?)item.Attribute("name") ?? "0")).End();
            records.Begin(Brt.SupNameBits);
            new Exchange(records, item, context).Put(7, Exchange.Gather(item, flags) | always);
            records.End();
            if (Child(item, "values") is { } values)
            {
                records.Begin(Brt.SupNameValueStart).I32(Whole(values, "rows", 1)).I32(Whole(values, "cols", 1)).End();
                foreach (var one in Items(values, "value"))
                {
                    var text = Child(one, "val")?.Value ?? "";
                    switch ((string?)one.Attribute("t") ?? "n")
                    {
                        case "b":
                            records.Begin(Brt.SupNameBool).U8(Exchange.Truth(text) ? 1 : 0).End();
                            break;
                        case "e":
                            records.Begin(Brt.SupNameErr).U8(CellErrors.TryParse(text, out var error) ? SheetRecords.Code(error) : (int)CellError.Value).End();
                            break;
                        case "str":
                            records.Begin(Brt.SupNameSt).Text(XString.Decode(text)).End();
                            break;
                        case "n" when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number):
                            records.Begin(Brt.SupNameNum).F64(number).End();
                            break;
                        default:
                            records.Empty(Brt.SupNameNil);
                            break;
                    }
                }
                records.Empty(Brt.SupNameValueEnd);
            }
            records.Empty(Brt.SupNameEnd);
        }
    }
}
