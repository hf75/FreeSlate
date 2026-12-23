using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sharing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The history of a shared workbook: who saved it when and which sheets it had then (revisionHeaders.bin, [MS-XLSB]
/// 2.1.7.43), what was changed up to each save (revisionLogN.bin, 2.1.7.44), and who has it open (userNames.bin,
/// 2.1.7.55). Every change is a record that begins alike: its number, its kind, what became of it, its sheet; what
/// lines that went or cells that moved held stands behind theirs as changes of its own. All measured with the logs
/// Excel wrote for some eighty shared workbooks and saved again in both formats, and with one of every attribute.
/// Excel drops in these files what cells an array formula fills and formulas that name other workbooks: it does not
/// save a history that has one.
/// </summary>
static class RevisionShapes
{
    /// <summary>
    /// What every change begins with: four bytes that say nothing, its number, its kind, what became of it (looked at,
    /// which markup says with the save it was done in; undone, refused, at the edge of the sheet), its sheet, 0xFFFF for none.
    /// </summary>
    /// <param name="x">The record.</param>
    /// <param name="kind">Its kind (REVT).</param>
    /// <param name="sheet">The attribute that names its sheet; null where it has none.</param>
    /// <param name="number">The attribute that has its number; null for changes nobody can accept or refuse, which have none.</param>
    /// <returns>The kind the record says.</returns>
    static int Change(Exchange x, int kind, string? sheet, string? number = "rId")
    {
        x.Skip(4);
        if (number == null)
            x.Skip(4);
        else
            x.U32(number, null);
        if (x.Writes)
            x.Records.U16(kind);
        else
            kind = x.U16(null);
        if (x.Writes)
            x.Put(2, Exchange.Gather(x.Element, ChangeFlags) | (number != null && x.Context.Reviewed.Contains(x.Whole(number)) ? 1u : 0));
        else
            x.Flags(2, ChangeFlags);
        x.U16(sheet, 0xFFFF);
        return kind;
    }

    const string ChangeFlags = "- ua ra edge -12";

    static readonly string[] Lines = ["insertRow", "insertCol", "deleteRow", "deleteCol"];

    /// <summary>A format as a list of one, and what it is called.</summary>
    static Shape Format(string element) => new(element, Brt.BeginDXFs, Brt.EndDXFs, x =>
    {
        if (x.Writes)
            x.Records.I32(1);
        else
            x.I32(null);
    }, new Shape("", Brt.DXF, 0, x =>
    {
        var data = new Fields(x.Bytes(x.Left));
        StylesPart.DxfContent(x.Markup, ref data);
    })) { Inside = x => StyleRecords.Differential(x.Records, x.Element, x.Context) };

    static readonly Shape OldFormat = Format("odxf"), NewFormat = Format("ndxf");

    static readonly Shape Formatted = new("rfmt", Brt.RRFormat, Brt.RREndFormat, x =>
    {
        Change(x, 0x0B, "sheetId", null);
        // The second bit says that no format follows.
        if (x.Writes)
            x.Records.U8((int)Exchange.Gather(x.Element, "xfDxf - s") | (x.Child("dxf") == null ? 2 : 0));
        else
            x.Flags(1, "xfDxf - s -5");
        x.U32("start", uint.MaxValue);
        x.U32("length", uint.MaxValue);
        // The areas behind the number of their bytes.
        if (x.Writes)
        {
            var areas = Exchange.Listed(x.Attribute("sqref"));
            x.Records.I32(areas.Count * 16);
            foreach (var area in areas)
                Exchange.Put(x.Records, area);
            return;
        }
        var count = Math.Min(x.U32(null), (uint)x.Left) / 16;
        var listed = new List<string>();
        for (var i = 0; i < count; i++)
            listed.Add(x.Area(null).ToMarkup());
        x.Markup.Attr("sqref", string.Join(' ', listed));
    }, Format("dxf"));

    static readonly string[] Tokens = ["", "", "", "", "ref", "area", "computedArea", "", "", "", "refError", "areaError"];

    /// <summary>What a formula or a name referred to before the change took it away: which token of it, of which kind and class, its cells with their dollar signs, the formula's cell or the name.</summary>
    static readonly Shape Undone = new("undo", Brt.UCR, 0, x =>
    {
        x.U16("index", null);
        if (x.Writes)
        {
            var kind = Math.Max(Array.IndexOf(Tokens, x.Attribute("exp")), 4);
            // The token as it stands in the formula: 0x24 for a cell, 0x3A for one with its sheet, 0x2C for one kept as a distance.
            var token = x.Truth("ref3D", false) && kind != 6 ? (kind < 8 ? 0x36 : 0x32) + kind : x.Truth("nf", false) && kind < 6 ? 0x28 + kind : 0x20 + kind;
            var name = x.Attribute("dn");
            x.Records.U8(token + (x.Truth("array", false) ? 0x40 : x.Truth("v", false) ? 0x20 : 0)).U8((name != null ? 1 : 0) | (x.Truth("cs", false) ? 2 : 0)).I32(0);
            var cells = FormulaParser.TryParse(x.Attribute("dr") ?? "", 0, 0)?.Root as RefNode;
            var area = cells?.Resolve(0, 0) ?? default;
            x.Records.I32(area.Row).I32(area.LastRow)
                .I32(area.Column | (cells is { ColumnAbsolute1: false } ? 0x4000 : 0) | (cells is { RowAbsolute1: false } ? 0x8000 : 0))
                .I32(area.LastColumn | (cells is { ColumnAbsolute2: false } ? 0x4000 : 0) | (cells is { RowAbsolute2: false } ? 0x8000 : 0));
            if (CellRef.TryParse(x.Attribute("r"), out var cell))
                x.Records.I32(cell.Row).I32(cell.Column);
            else
                x.Records.I32(-1).I32(-1);
            x.U16("sId", 0xFFFF);
            if (name != null)
                x.Text("dn");
            return;
        }
        var read = x.U8(null);
        var flags = x.U8(null);
        x.Skip(4);
        var number = read & 0x1F;
        var third = number is 0x1A or 0x1B or 0x1C or 0x1D;
        var distances = number is 0x0C or 0x0D;
        var place = third ? number < 0x1C ? number - 0x16 : number - 0x12 : distances ? number - 8 : number;
        x.Markup.Attr("exp", place < Tokens.Length ? Tokens[place] : "").Flag("ref3D", third).Flag("array", read >> 5 == 3).Flag("v", read >> 5 == 2).Flag("nf", distances).Flag("cs", (flags & 2) != 0);
        var (first, last, left, right) = (x.I32(null), x.I32(null), x.I32(null), x.I32(null));
        x.Markup.Attr("dr", Corner(first, left) + (first == last && (left & 0x3FFF) == (right & 0x3FFF) ? "" : ":" + Corner(last, right)));
        var (row, column) = (x.I32(null), x.I32(null));
        if (row >= 0 && column >= 0)
            x.Markup.Attr("r", Exchange.Place(row, column).ToString());
        x.U16("sId", 0xFFFF);
        if ((flags & 1) != 0)
            x.Text("dn");

        static string Corner(int row, int column)
        {
            var cell = Exchange.Place(row, column & 0x3FFF);
            return ((column & 0x4000) != 0 ? "" : "$") + CellRef.ColumnName(cell.Column) + ((column & 0x8000) != 0 ? "" : "$") + (cell.Row + 1).ToString(CultureInfo.InvariantCulture);
        }
    });

    static readonly Shape Cell = new("rcc", Brt.RRChgCell, Brt.RREndChgCell) { Writing = WriteCell, Reading = ReadCell };

    /// <summary>What lines that went or cells that moved held stands behind what referred to them, the last of it first.</summary>
    static readonly Shape[] Held = [Undone, Cell, Formatted];

    static readonly Shape Log = new("revisions", 0, Brt.EOF)
    {
        Declares = "r|x14ac",
        Children =
        [
            new("rrc", Brt.RRInsDel, Brt.RREndInsDel, x =>
            {
                var kind = Change(x, Math.Max(Array.IndexOf(Lines, x.Attribute("action")), 0), "sId");
                x.Flags(1, "eol -7");
                x.Area("ref");
                if (!x.Writes)
                    x.Markup.Attr("action", kind < Lines.Length ? Lines[kind] : Lines[0]);
            }, Held) { Backwards = "undo" },
            new("rm", Brt.RRMove, Brt.RREndMove, x =>
            {
                Change(x, 4, "sheetId");
                x.Area("source");
                x.Area("destination");
                x.U16("sourceSheetId", 0);
            }, Held) { Backwards = "undo" },
            new("rcv", Brt.RRUserView, 0, x =>
            {
                var kind = Change(x, x.Attribute("action") == "delete" ? 0x2C : 0x2B, null, null);
                x.Guid("guid", always: true);
                if (!x.Writes)
                    x.Markup.Attr("action", kind == 0x2C ? "delete" : "add");
            }),
            new("rsnm", Brt.RRRenSheet, 0, x =>
            {
                Change(x, 9, "sheetId");
                x.Text("oldName");
                x.Text("newName");
            }),
            new("ris", Brt.RRInsertSh, 0, x =>
            {
                Change(x, 5, "sheetId");
                x.U16("sheetPosition", null);
                x.Text("name");
            }),
            Cell,
            Formatted,
            new("raf", Brt.RRAutoFmt, 0, x =>
            {
                Change(x, 0x0C, "sheetId", null);
                x.U32("autoFormatId", null);
                x.Flags(4, "applyNumberFormats applyFontFormats applyAlignmentFormats applyBorderFormats applyPatternFormats applyWidthHeightFormats -26");
                x.Area("ref");
            }),
            new("rdn", Brt.RRDefName, 0, Name),
            new("rcmt", Brt.RRNote, 0, x =>
            {
                Change(x, 0x0D, "sheetId", null);
                x.Cell("cell", always: true);
                if (x.Writes)
                    x.Put(4, (x.Attribute("action") == "delete" ? 1u : 2u) | Exchange.Gather(x.Element, NoteFlags));
                else if ((x.Flags(4, NoteFlags) & 1) != 0)
                    x.Markup.Attr("action", "delete");
                x.Guid("guid", always: true);
                x.U32("oldLength");
                x.U32("newLength");
                x.Text("author");
            }),
            new("rqt", Brt.RRTQSIF, 0, x =>
            {
                Change(x, 0x2E, "sheetId", null);
                x.Area("ref");
                x.U32("fieldId", null);
            }),
            new("rcft", Brt.RRConflict, 0, x => Change(x, 0x25, "sheetId")),
        ],
    };

    const string NoteFlags = "-17 alwaysShow old -4 hiddenRow hiddenColumn -7";

    // ----------------------------------------------------------------------------------------------------------------
    // Cells

    /// <summary>What a cell's record can hold, as the change counts it.</summary>
    const int Rk = 1, Real = 2, Characters = 3, Truth = 4, Calculated = 5;

    const string FormatFlags = "odxf - xfDxf s dxf -3", MoreFlags = "ph oldPh endOfListFormulaUpdate -5";

    static XElement? Child(XElement element, string name) => Exchange.Children(element).FirstOrDefault(e => e.Name.LocalName == name);

    static void WriteCell(RecordWriter records, XElement element, ExchangeContext context)
    {
        var x = new Exchange(records, element, context);
        var (before, after) = (Child(element, "oc"), Child(element, "nc"));
        var (old, now) = (LoggedCell.Read(before, context.Workbook!), LoggedCell.Read(after, context.Workbook!));
        context.Tables!.Stand((int)x.Whole("sId"));
        // The cells first: the change says before them of what kind they are and which fonts their runs have.
        var (cells, fonts) = (new RecordWriter(256), new RecordWriter(256));
        var (was, kind) = (before == null ? 0 : Put(cells, old, fonts, context), Put(cells, now, fonts, context));
        var place = (now ?? old)?.Cell ?? default;
        records.Begin(Brt.RRChgCell);
        Change(x, 8, "sId");
        records.I32(place.Row).I32(place.Column).U8(kind | was << 3 | (x.Truth("quotePrefix", false) ? 0x40 : 0) | (x.Truth("oldQuotePrefix", false) ? 0x80 : 0));
        // The bits behind those for the formats say that there is none after all.
        var (oldFormat, newFormat) = (x.Truth("odxf", false) ? Child(element, "odxf") : null, x.Truth("dxf", false) ? Child(element, "ndxf") : null);
        records.U8((int)Exchange.Gather(element, FormatFlags) | (x.Truth("odxf", false) && oldFormat == null ? 2 : 0) | (x.Truth("dxf", false) && newFormat == null ? 0x20 : 0));
        records.U8((int)Math.Clamp(x.Whole("numFmtId"), 0, 255)).U8((int)Exchange.Gather(element, MoreFlags) | (before != null ? 8 : 0));
        records.I32(0).I32(fonts.Count).Bytes(fonts.Written).End();
        records.Bytes(cells.Written);
        if (oldFormat != null)
            OldFormat.Write(records, oldFormat, context);
        if (newFormat != null)
            NewFormat.Write(records, newFormat, context);
        records.Empty(Brt.RREndChgCell);
    }

    /// <summary>The record of what a cell held, a formula without its result; its kind is given back.</summary>
    static int Put(RecordWriter records, LoggedCell? cell, RecordWriter fonts, ExchangeContext context)
    {
        var column = cell?.Cell.Column ?? 0;
        RecordWriter Begin(int type) => records.Begin(type).I32(column).I32(0);
        if (cell?.Formula is { } formula)
        {
            Begin(Brt.FmlaNum).F64(0).U16(0);
            context.Put(records, formula, TokenPlace.Cell, cell.Cell.Row, column);
            records.End();
            return Calculated;
        }
        switch (cell?.Value.Kind)
        {
            case ValueKind.Number when RkNumber.TryPack(cell.Value.Number, out var packed):
                Begin(Brt.CellRk).U32(packed).End();
                return Rk;
            case ValueKind.Number:
                Begin(Brt.CellReal).F64(cell.Value.Number).End();
                return Real;
            case ValueKind.Logical:
                Begin(Brt.CellBool).U8(cell.Value.Logical ? 1 : 0).End();
                return Truth;
            case ValueKind.Error:
                Begin(Brt.CellError).U8(SheetRecords.Code(cell.Value.Error)).End();
                return Truth;
            case ValueKind.Text:
                Begin(Brt.CellRString);
                context.Texts!.Put(records, (object?)cell.Rich ?? cell.Value.Text, context.Workbook!.Styles.CellFormat(0), run => Font(fonts, run));
                records.End();
                return Characters;
            default:
                Begin(Brt.CellBlank).End();
                return 0;
        }
    }

    const int FontBytes = 104, NameBytes = 62;

    /// <summary>
    /// Adds the font of a run, 104 bytes each ([MS-XLSB] 2.5.42 Etxp, which has the height four bytes too early): the
    /// name in 62 bytes behind its length, the height in twentieths of a point, italic and struck, the weight, raised
    /// or lowered, the line below, the family, the character set, the theme's font it is, the color. Its number is given back.
    /// </summary>
    static int Font(RecordWriter fonts, XElement? run)
    {
        var number = fonts.Count / FontBytes;
        string? Said(string property) => run == null ? null : (string?)Child(run, property)?.Attribute("val");
        bool On(string property) => run != null && Child(run, property) is { } said && ((string?)said.Attribute("val") is not { } text || Exchange.Truth(text));
        int Number(string property) => int.TryParse(Said(property), NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value : 0;
        var name = XString.Decode(Said("rFont") ?? "Calibri");
        if (name.Length > NameBytes / 2)
            name = name[..(NameBytes / 2)];
        fonts.U16(name.Length).Characters(name).Zeros(NameBytes - name.Length * 2 + 4);
        var size = double.TryParse(Said("sz"), NumberStyles.Float, CultureInfo.InvariantCulture, out var points) ? points : 11;
        fonts.I32((int)Math.Clamp(Math.Round(size * 20), 20, 8191)).I32((On("i") ? 2 : 0) | (On("strike") ? 0x80 : 0)).U16(On("b") ? 700 : 400)
            .U16(Said("vertAlign") switch { "superscript" => 1, "subscript" => 2, _ => 0 })
            .U8(run == null || Child(run, "u") == null ? 0 : StyleRecords.UnderlineNumber(Said("u"))).U8(Number("family") & 0xFF).U8(Number("charset") & 0xFF).U8(0)
            .Zeros(8).I32(Said("scheme") switch { "major" => 1, "minor" => 2, _ => 0 });
        Exchange.PutColor(fonts, run == null ? null : Child(run, "color"), null, Exchange.NoColor);
        return number;
    }

    /// <summary>The fonts of the runs of a change's texts, as runs write them.</summary>
    static List<string> Fonts(ref Fields data)
    {
        var fonts = new List<string>();
        for (var left = Math.Min(data.U32(), (uint)data.Left); left >= FontBytes; left -= FontBytes)
        {
            var length = data.U16();
            var letters = data.Bytes(NameBytes + 4);
            var height = data.I32();
            var look = data.I32();
            // The record of a font among the styles has the same, in another order.
            var font = new RecordWriter(128).U16(height).U16(look & 2 | ((look & 0x80) != 0 ? 8 : 0));
            font.Bytes(data.Bytes(8));
            data.Skip(8);
            var scheme = data.I32();
            font.Bytes(data.Bytes(8)).U8(scheme).Text(Wide.Read(letters[..(Math.Min((int)length, NameBytes / 2) * 2)]));
            var piece = Markup.Piece();
            StylesPart.Font(piece, new Fields(font.Written), "rFont");
            fonts.Add(Encoding.UTF8.GetString(piece.Written));
        }
        return fonts;
    }

    static void ReadCell(RecordReader reader, Markup markup, ExchangeContext context)
    {
        markup.Start("rcc");
        var x = new Exchange(reader.Part, reader.Start, reader.Length, markup, context);
        Change(x, 8, null);
        var data = reader.Data;
        data.Skip(12);
        var sheet = data.U16();
        markup.Attr("sId", sheet, 0xFFFF);
        var book = context.Book!;
        book.Sheet = book.SheetIds.IndexOf(sheet);
        var (row, _, kinds, formats, number, more) = (data.I32(), data.I32(), data.U8(), data.U8(), data.U8(), data.U8());
        Exchange.Say(markup, kinds, "-6 quotePrefix oldQuotePrefix");
        Exchange.Say(markup, formats, FormatFlags);
        markup.Attr("numFmtId", number, 0);
        Exchange.Say(markup, more, MoreFlags);
        data.Skip(4);
        var fonts = Fonts(ref data);
        var (old, before) = ((more & 8) != 0, (formats & 3) == 1);
        while (reader.Read() && reader.Type != Brt.RREndChgCell)
        {
            if (reader.Type == Brt.BeginDXFs)
            {
                (before ? OldFormat : NewFormat).Read(reader, markup, context);
                before = false;
                continue;
            }
            var cell = reader.Data;
            markup.Start(old ? "oc" : "nc");
            old = false;
            if (!Content(ref cell, reader.Type, row, markup, fonts, context))
                context.Diagnostics.Skipped("rcc", reader.Type);
            markup.End();
        }
        book.Sheet = -1;
        markup.End();
    }

    /// <summary>What stands in the element of a cell; false for a record that is none.</summary>
    static bool Content(ref Fields data, int type, int row, Markup markup, List<string> fonts, ExchangeContext context)
    {
        var place = Exchange.Place(row, data.I32());
        data.Skip(4);
        markup.Attr("r", place.ToString());
        switch (type)
        {
            case Brt.CellBlank:
                return true;
            case Brt.CellRk:
                markup.TextElement("v", Markup.Number(SheetPart.Rk(data.U32())));
                return true;
            case Brt.CellReal:
                markup.TextElement("v", Markup.Number(data.F64()));
                return true;
            case Brt.CellBool:
                markup.Attr("t", "b").TextElement("v", data.U8() != 0 ? "1" : "0");
                return true;
            case Brt.CellError:
                markup.Attr("t", "e").TextElement("v", FormulaReader.Error(data.U8()));
                return true;
            case Brt.CellRString:
                markup.Attr("t", "inlineStr").Start("is");
                StringsPart.RichText(markup, ref data, fonts);
                markup.End();
                return true;
            case Brt.CellSt:
                markup.Attr("t", "inlineStr").Start("is").TextElement("t", data.Text()).End();
                return true;
            case Brt.FmlaString:
                data.Text();
                break;
            case Brt.FmlaNum:
                data.Skip(8);
                break;
            case Brt.FmlaBool or Brt.FmlaError:
                data.Skip(1);
                break;
            default:
                return false;
        }
        data.Skip(2);
        var tokens = data.Bytes(data.Count());
        markup.Formula("f", context.Read(tokens, data.Left >= 4 ? data.Bytes(data.Count()) : [], TokenPlace.Cell, place.Row, place.Column));
        return true;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Names

    static readonly string[] Texts = ["customMenu", "description", "help", "statusBar"];

    static string Old(string attribute, bool old) => old ? "old" + char.ToUpperInvariant(attribute[0]) + attribute[1..] : attribute;

    /// <summary>
    /// A name that was made, changed or deleted: whose it is, for a custom view (1) and Excel's own (2), the state of
    /// the new one and of the old one, their function groups, the name, then for each its formula and its texts. A
    /// state is the length of the formula's tokens, whether it is a function or has texts for one (1), a function (2)
    /// and its group from the third bit on, the key, whether it is hidden (1) and which texts it has.
    /// </summary>
    static void Name(Exchange x)
    {
        Change(x, 0x0A, null);
        x.U16("localSheetId", 0xFFFF);
        if (x.Writes)
        {
            var name = XString.Decode(x.Attribute("name") ?? "");
            var own = name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase);
            x.Records.U8((x.Truth("customView", false) ? 1 : 0) | (own ? 2 : 0));
            x.Context.Tables!.Stand((int)x.Whole("localSheetId", -1));
            var formulas = new RecordWriter[2];
            for (var i = 0; i < 2; i++)
            {
                formulas[i] = new RecordWriter(64);
                x.Context.Put(formulas[i], x.Child(i == 0 ? "formula" : "oldFormula") is { Value.Length: > 0 } formula ? XString.Decode(formula.Value) : null, TokenPlace.Name, 0, 0);
                var function = x.Truth(Old("function", i > 0), false);
                var there = 0;
                for (var text = 0; text < Texts.Length; text++)
                    there |= x.Attribute(Old(Texts[text], i > 0)) != null ? 2 << text : 0;
                x.Records.U16(formulas[i].Get32(0)).U8((function || there != 0 ? 1 : 0) | (function ? 2 : 0) | ((int)x.Whole(Old("functionGroupId", i > 0)) & 0x3F) << 2)
                    .U8((int)x.Whole(Old("shortcutKey", i > 0)) & 0xFF).U16((x.Truth(Old("hidden", i > 0), false) ? 1 : 0) | there);
            }
            x.U32("functionGroupId");
            x.U32("oldFunctionGroupId");
            x.Records.Text(own ? name[6..] : name);
            for (var i = 0; i < 2; i++)
            {
                x.Records.Bytes(formulas[i].Written);
                foreach (var text in Texts)
                    x.NullableText(Old(text, i > 0));
                x.NullableText(Old("comment", i > 0));
            }
            return;
        }
        var flags = x.U8(null);
        x.Markup.Flag("customView", (flags & 1) != 0);
        for (var i = 0; i < 2; i++)
        {
            x.Skip(2);
            x.Markup.Flag(Old("function", i > 0), (x.U8(null) & 2) != 0);
            x.Markup.Attr(Old("shortcutKey", i > 0), x.U8(null), 0);
            x.Markup.Flag(Old("hidden", i > 0), (x.U16(null) & 1) != 0);
        }
        x.U32("functionGroupId");
        x.U32("oldFunctionGroupId");
        x.Markup.Escaped("name", ((flags & 2) != 0 ? "_xlnm." : "") + x.Text(null));
        for (var i = 0; i < 2; i++)
        {
            if (x.ReadFormula(TokenPlace.Name, 0, 0) is { } formula)
            {
                var called = i == 0 ? "formula" : "oldFormula";
                x.Later(markup => markup.Formula(called, formula));
            }
            foreach (var text in Texts)
                x.NullableText(Old(text, i > 0));
            x.NullableText(Old("comment", i > 0));
        }
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Saves and users

    /// <summary>A moment as its parts: the year, the month, the day, the hour, the minute, the second, the weekday from Monday on (measured: "EA07 0C 04 08 1E 00 05" is Friday, 2026-12-04T08:30).</summary>
    static void Moment(Exchange x, string attribute)
    {
        if (x.Writes)
        {
            var time = DateTime.TryParse(x.Attribute(attribute), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var read) ? read : new DateTime(1900, 1, 1);
            x.Records.U16(time.Year).U8(time.Month).U8(time.Day).U8(time.Hour).U8(time.Minute).U8(time.Second).U8(time.DayOfWeek == DayOfWeek.Sunday ? 7 : (int)time.DayOfWeek);
            return;
        }
        var year = x.U16(null);
        var parts = x.Bytes(6).ToArray();
        if (year is >= 1 and <= 9999 && parts[0] is >= 1 and <= 12 && parts[1] >= 1 && parts[1] <= DateTime.DaysInMonth(year, parts[0]) && parts[2] < 24 && parts[3] < 60 && parts[4] < 60)
            x.Markup.Attr(attribute, new DateTime(year, parts[0], parts[1], parts[2], parts[3], parts[4]).ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture));
    }

    const string HistoryFlags = "!shared diskRevisions !history !trackRevisions exclusive -11";

    static readonly Shape Headers = new("headers", Brt.Info, Brt.EOF, x =>
    {
        if (x.Writes)
        {
            x.Put(2, Exchange.Gather(x.Element, HistoryFlags));
            x.Guid("guid");
            // Where nothing was saved since, the last save is this one.
            x.Guid(x.Attribute("lastGuid") != null ? "lastGuid" : "guid");
        }
        else
        {
            var flags = x.Bits(2);
            var (now, last) = (new Guid(x.Bytes(16)), new Guid(x.Bytes(16)));
            x.Markup.Attr("guid", now.ToString("B").ToUpperInvariant());
            if (last != now)
                x.Markup.Attr("lastGuid", last.ToString("B").ToUpperInvariant());
            Exchange.Say(x.Markup, flags, HistoryFlags);
        }
        x.U32("revisionId");
        x.U32("version", 1);
        x.Flags(2, "^!keepChangeHistory protected -14");
        x.U16("preserveHistory", 30);
    }, new Shape("header", Brt.RRHeader, 0, x =>
    {
        if (x.Writes)
            x.Records.U32(uint.MaxValue).I32(0).U16(0x20).U16(0).U16(0xFFFF);
        else
            x.Skip(14);
        x.Guid("guid", always: true);
        Moment(x, "dateTime");
        x.U16("maxSheetId", null);
        // The first and the last change; markup leaves out the last where it is the first.
        var first = x.U32(x.Writes ? "minRId" : null);
        var latest = x.U32(x.Writes ? "maxRId" : null, first);
        x.Text("userName");
        x.Text("r:id");
        if (x.Writes)
        {
            var (sheets, reviewed) = (Numbers(x, "sheetIdMap", "val"), Numbers(x, "reviewedList", "rId"));
            x.Records.I32(sheets.Count);
            foreach (var sheet in sheets)
                x.Records.U16(sheet);
            x.Records.I32(reviewed.Count);
            foreach (var change in reviewed)
                x.Records.I32(change);
            return;
        }
        x.Markup.Attr("minRId", first, 0u).Attr("maxRId", latest, first);
        List("sheetIdMap", "sheetId", "val", 2, always: true);
        List("reviewedList", "reviewed", "rId", 4, always: false);

        void List(string list, string item, string attribute, int size, bool always)
        {
            var numbers = new uint[Math.Min(x.U32(null), (uint)(x.Left / size))];
            for (var i = 0; i < numbers.Length; i++)
                numbers[i] = size == 2 ? (uint)x.U16(null) : x.U32(null);
            if (numbers.Length == 0 && !always)
                return;
            x.Later(markup =>
            {
                markup.Start(list).Attr("count", numbers.Length);
                foreach (var number in numbers)
                    markup.Start(item).Attr(attribute, number).End();
                markup.End();
            });
        }
    })) { Declares = "r|x14ac" };

    static List<int> Numbers(Exchange x, string list, string attribute) =>
        [.. x.Child(list)?.Elements().Select(e => int.TryParse((string?)e.Attribute(attribute), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0) ?? []];

    static readonly Shape Users = new("users", Brt.CUsr, Brt.EOF, x =>
    {
        if (x.Writes)
            x.Records.U16(x.Element.Elements().Count(e => e.Name.LocalName == "userInfo"));
        else
            x.U16("count", null);
    }, new Shape("", Brt.BeginUsers), new Shape("userInfo", Brt.Usr, 0, x =>
    {
        x.I32("id", null);
        x.Guid("guid", always: true);
        Moment(x, "dateTime");
        x.Text("name");
    })) { Declares = "r|x14ac", Inside = x => x.Records.Empty(Brt.BeginUsers) };

    // ----------------------------------------------------------------------------------------------------------------

    /// <summary>The numbers of the changes the list of saves says were looked at.</summary>
    public static HashSet<long> Reviewed(XElement? headers) =>
        [.. headers?.Descendants().Where(e => e.Name.LocalName == "reviewed").Select(e => long.TryParse((string?)e.Attribute("rId"), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : -1) ?? []];

    /// <summary>The records of a part by its kind; null for one that is none of these.</summary>
    public static byte[]? Write(string kind, XElement root, ExchangeContext context)
    {
        var records = new RecordWriter();
        switch (kind.ToLowerInvariant())
        {
            case "revisionheaders":
                Headers.Write(records, root, context);
                break;
            case "usernames":
                Users.Write(records, root, context);
                break;
            case "revisionlog":
                Log.Write(records, root, context);
                records.Empty(Brt.EOF);
                break;
            default:
                return null;
        }
        return records.ToArray();
    }

    /// <summary>The markup of a part by its kind.</summary>
    public static byte[] Read(string kind, byte[] part, ExchangeContext context)
    {
        if (kind != "revisionlog")
            return (kind == "usernames" ? Users : Headers).ReadPart(part, context);
        var markup = new Markup();
        Log.Root(markup);
        context.Book!.Logged = true;
        Log.ReadChildren(new RecordReader(part), markup, context);
        context.Book.Logged = false;
        return markup.ToArray();
    }
}
